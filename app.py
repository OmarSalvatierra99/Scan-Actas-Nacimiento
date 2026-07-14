import re
import os
import sys

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass
import base64
import tempfile
import sqlite3
from functools import wraps
from io import BytesIO
from threading import RLock
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for, session
from werkzeug.security import check_password_hash, generate_password_hash
import cv2
import numpy as np
import fitz  # PyMuPDF

app = Flask(__name__)

# ===== Config =====
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
DB_PATH = os.path.join(DATA_DIR, 'actas.db')
WORKSPACE_ROOT = Path(__file__).resolve().parent.parent
if str(WORKSPACE_ROOT) not in sys.path:
    sys.path.insert(0, str(WORKSPACE_ROOT))

from shared_user_catalog import build_user_map, get_display_name, ordered_users
from sso import clear_sso_cookie, read_sso_username, set_sso_cookie

PROJECT_KEY = "12-scan-actas-nacimiento"
app.secret_key = os.getenv('SECRET_KEY')


def _build_users() -> dict:
    users: dict = {}
    for username, payload in build_user_map(PROJECT_KEY).items():
        users[username] = {
            'password_hash': generate_password_hash(payload["password"]),
            'display_name': payload["display_name"],
            'role': payload["role"] or 'viewer',
        }
    return users


USERS = _build_users()

ENCABEZADOS = [
    'Tomo', 'Libro', 'Foja', 'Acta', 'Entidad', 'Municipio',
    'CURP', 'Registrado', 'Padre', 'Madre', 'FechaNacimiento',
    'Sexo', 'FechaRegistro', 'Oficial', 'Folio', 'FechaEscaneo'
]

_LOCK = RLock()
_COLUMN_MAP = {
    'Tomo': 'tomo',
    'Libro': 'libro',
    'Foja': 'foja',
    'Acta': 'acta',
    'Entidad': 'entidad',
    'Municipio': 'municipio',
    'CURP': 'curp',
    'Registrado': 'registrado',
    'Padre': 'padre',
    'Madre': 'madre',
    'FechaNacimiento': 'fecha_nacimiento',
    'Sexo': 'sexo',
    'FechaRegistro': 'fecha_registro',
    'Oficial': 'oficial',
    'Folio': 'folio',
    'FechaEscaneo': 'fecha_escaneo',
}


def _get_db_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    os.makedirs(DATA_DIR, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS actas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tomo TEXT,
                libro TEXT,
                foja TEXT,
                acta TEXT,
                entidad TEXT,
                municipio TEXT,
                curp TEXT UNIQUE,
                registrado TEXT,
                padre TEXT,
                madre TEXT,
                fecha_nacimiento TEXT,
                sexo TEXT,
                fecha_registro TEXT,
                oficial TEXT,
                folio TEXT UNIQUE,
                fecha_escaneo TEXT
            )
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_actas_fecha_escaneo ON actas(fecha_escaneo)"
        )


# ===== Utilidades =====
def normalizar_clave(raw_key):
    mapeo_claves = {
        'padre1': 'Padre',
        'padre2': 'Madre',
        'registrado': 'Registrado',
        'curp': 'CURP',
        'tomo': 'Tomo',
        'libro': 'Libro',
        'foja': 'Foja',
        'acta': 'Acta',
        'entidad': 'Entidad',
        'municipio': 'Municipio',
        'fechanacimiento': 'FechaNacimiento',
        'sexo': 'Sexo',
        'fechaimpresion': 'FechaRegistro',
        'impreso en': 'Oficial',
        'cadena': 'Folio'
    }
    return mapeo_claves.get(
        raw_key.lower().replace(' ', '').replace('í', 'i'),
        raw_key
    )


def parsear_qr(data):
    data = re.sub(r'([^,])CURP', r'\1,CURP', data, flags=re.IGNORECASE)
    data = re.sub(r'([^,])Padre', r'\1,Padre', data, flags=re.IGNORECASE)
    patron = re.compile(r'(\b[\w\s]+?):(.+?)(?=\s*[\w\s]+:|$)', re.IGNORECASE)
    matches = patron.findall(data)
    registro = {}
    for k, v in matches:
        clave_normalizada = normalizar_clave(k.strip())
        registro[clave_normalizada] = v.strip(' ,;')
    registro['FechaEscaneo'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    return registro


def _clave_registro(registro):
    return registro.get('Folio') or registro.get('CURP')


def _value_or_none(value):
    value = (value or '').strip()
    return value if value else None


def _buscar_duplicado(conn, registro):
    folio = _value_or_none(registro.get('Folio'))
    curp = _value_or_none(registro.get('CURP'))
    if folio:
        row = conn.execute(
            "SELECT folio FROM actas WHERE folio = ?",
            (folio,)
        ).fetchone()
        if row:
            return 'Folio', folio
    if curp:
        row = conn.execute(
            "SELECT curp FROM actas WHERE curp = ?",
            (curp,)
        ).fetchone()
        if row:
            return 'CURP', curp
    return None


def guardar_registro(registro):
    """Guarda en base de datos. Evita duplicados por Folio o CURP."""
    try:
        clave = _clave_registro(registro)
        if not clave:
            return False, "Error: No se encontró Folio ni CURP en el código QR."

        if registro.get('CURP'):
            registro['CURP'] = registro.get('CURP', '').strip().upper()
        if registro.get('Folio'):
            registro['Folio'] = registro.get('Folio', '').strip()

        registro['FechaEscaneo'] = registro.get(
            'FechaEscaneo',
            datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        )
        fila = {h: registro.get(h, '') for h in ENCABEZADOS}

        with _LOCK:
            with _get_db_connection() as conn:
                duplicado = _buscar_duplicado(conn, fila)
                if duplicado:
                    campo, valor = duplicado
                    return False, f"Acta DUPLICADA. Ya existe {campo}: {valor}."

                columnas = [_COLUMN_MAP[h] for h in ENCABEZADOS]
                placeholders = ','.join(['?'] * len(columnas))
                valores = [_value_or_none(fila.get(h)) for h in ENCABEZADOS]
                conn.execute(
                    f"INSERT INTO actas ({','.join(columnas)}) VALUES ({placeholders})",
                    valores
                )
                conn.commit()

        return True, f"Acta registrada ({'Folio' if fila.get('Folio') else 'CURP'}: {clave}) exitosamente"
    except Exception as e:
        return False, f"Error al guardar: {str(e)}"


def _normalizar_filtros(raw):
    filtros = {
        'q': '',
        'municipio': '',
        'fecha_desde': '',
        'fecha_hasta': '',
    }
    if not raw:
        return filtros
    for key in filtros:
        value = raw.get(key, '')
        filtros[key] = value.strip() if isinstance(value, str) else value
    return filtros


def _build_where_clause(filtros):
    filtros = filtros or {}
    condiciones = []
    valores = []

    q = (filtros.get('q') or '').strip()
    if q:
        like = f"%{q}%"
        condiciones.append(
            """
            (registrado LIKE ? OR curp LIKE ? OR folio LIKE ? OR acta LIKE ?
             OR municipio LIKE ? OR entidad LIKE ? OR padre LIKE ? OR madre LIKE ?)
            """
        )
        valores.extend([like] * 8)

    municipio = (filtros.get('municipio') or '').strip()
    if municipio:
        condiciones.append("municipio LIKE ?")
        valores.append(f"%{municipio}%")

    fecha_desde = (filtros.get('fecha_desde') or '').strip()
    if fecha_desde:
        condiciones.append("date(fecha_escaneo) >= date(?)")
        valores.append(fecha_desde)

    fecha_hasta = (filtros.get('fecha_hasta') or '').strip()
    if fecha_hasta:
        condiciones.append("date(fecha_escaneo) <= date(?)")
        valores.append(fecha_hasta)

    if not condiciones:
        return "", []
    return "WHERE " + " AND ".join(condiciones), valores


def obtener_registros(filtros=None):
    where_sql, valores = _build_where_clause(filtros)
    with _LOCK:
        with _get_db_connection() as conn:
            rows = conn.execute(
                f"""
                SELECT tomo, libro, foja, acta, entidad, municipio, curp,
                       registrado, padre, madre, fecha_nacimiento, sexo,
                       fecha_registro, oficial, folio, fecha_escaneo
                FROM actas
                {where_sql}
                ORDER BY fecha_escaneo DESC
                """,
                valores
            ).fetchall()
        registros = []
        for row in rows:
            registros.append({
                h: row[_COLUMN_MAP[h]] or ''
                for h in ENCABEZADOS
            })
        return registros


def contar_registros(filtros=None):
    where_sql, valores = _build_where_clause(filtros)
    with _LOCK:
        with _get_db_connection() as conn:
            row = conn.execute(
                f"SELECT COUNT(1) AS total FROM actas {where_sql}",
                valores
            ).fetchone()
            return row['total'] if row else 0


def procesar_imagen_qr(image_data):
    try:
        if 'base64,' in image_data:
            image_data = image_data.split('base64,')[1]
        image_bytes = base64.b64decode(image_data)
        np_array = np.frombuffer(image_bytes, np.uint8)
        img = cv2.imdecode(np_array, cv2.IMREAD_COLOR)
        if img is None:
            return None
        qr_detector = cv2.QRCodeDetector()
        data, bbox, _ = qr_detector.detectAndDecode(img)
        return data.strip() if data else None
    except Exception:
        return None


def extraer_qr_desde_pdf(pdf_bytes):
    """Usa archivo temporal y lo borra inmediatamente."""
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as temp_file:
            temp_file.write(pdf_bytes)
            temp_path = temp_file.name

        qr_codes = []
        pdf_document = fitz.open(temp_path)

        for page_num in range(len(pdf_document)):
            page = pdf_document.load_page(page_num)
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
            img_data = pix.tobytes("png")
            np_array = np.frombuffer(img_data, np.uint8)
            img = cv2.imdecode(np_array, cv2.IMREAD_COLOR)
            if img is not None:
                qr_detector = cv2.QRCodeDetector()
                data, bbox, _ = qr_detector.detectAndDecode(img)
                if data and data.strip():
                    qr_codes.append(data.strip())

        pdf_document.close()
        os.unlink(temp_path)
        return qr_codes
    except Exception:
        return []


def convertir_fecha(fecha_str):
    try:
        if '/' in fecha_str:
            d, m, a = fecha_str.split('/')
            return f"{a}-{m}-{d}"
        return fecha_str
    except Exception:
        return fecha_str


def parsear_texto_acta(texto):
    registro = {}
    try:
        patrones = {
            'CURP': r'Clave Única de Registro de Población\s*([A-Z0-9]{18})',
            'Folio': r'Identificador Electrónico\s*(\d+)',
            'Entidad': r'Entidad de Registro\s*([A-ZÁÉÍÓÚÜÑ\s]+)',
            'Municipio': r'Municipio de Registro\s*([A-ZÁÉÍÓÚÜÑ\s]+)',
            'Oficial': r'Oficialía\s*(\d+)',
            'FechaRegistro': r'Fecha de Registro\s*(\d{2}/\d{2}/\d{4})',
            'Libro': r'Libro\s*(\d+)',
            'Acta': r'Número de Acta\s*(\d+)',
            'Registrado': r'Nombre\(s\):\s*([^\n]+)\s*Primer Apellido:\s*([^\n]+)\s*Segundo Apellido:\s*([^\n]+)',
            'Sexo': r'Sexo:\s*([^\n]+)',
            'FechaNacimiento': r'Fecha de Nacimiento:\s*(\d{2}/\d{2}/\d{4})',
        }

        m = re.search(patrones['CURP'], texto)
        if m: registro['CURP'] = m.group(1)

        m = re.search(patrones['Folio'], texto)
        if m: registro['Folio'] = m.group(1)

        m = re.search(patrones['Entidad'], texto)
        if m: registro['Entidad'] = m.group(1).strip()

        m = re.search(patrones['Municipio'], texto)
        if m: registro['Municipio'] = m.group(1).strip()

        m = re.search(patrones['Oficial'], texto)
        if m: registro['Oficial'] = m.group(1)

        m = re.search(patrones['FechaRegistro'], texto)
        if m: registro['FechaRegistro'] = convertir_fecha(m.group(1))

        m = re.search(patrones['Libro'], texto)
        if m: registro['Libro'] = m.group(1)

        m = re.search(patrones['Acta'], texto)
        if m: registro['Acta'] = m.group(1)

        m = re.search(patrones['Registrado'], texto, re.DOTALL)
        if m:
            registro['Registrado'] = f"{m.group(1).strip()} {m.group(2).strip()} {m.group(3).strip()}"

        m = re.search(patrones['Sexo'], texto)
        if m:
            sexo = m.group(1).strip().upper()
            registro['Sexo'] = 'H' if 'HOMB' in sexo else 'M' if 'MUJ' in sexo else sexo

        m = re.search(patrones['FechaNacimiento'], texto)
        if m: registro['FechaNacimiento'] = convertir_fecha(m.group(1))

        registro['Padre'] = registro.get('Padre', '')
        registro['Madre'] = registro.get('Madre', '')
        registro['Tomo'] = registro.get('Tomo', '')
        registro['Foja'] = registro.get('Foja', '')
        registro['FechaEscaneo'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        return registro
    except Exception:
        return None


def extraer_datos_desde_texto_pdf(pdf_bytes):
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix='.pdf') as temp_file:
            temp_file.write(pdf_bytes)
            temp_path = temp_file.name

        pdf_document = fitz.open(temp_path)
        texto = ""
        for page_num in range(len(pdf_document)):
            page = pdf_document.load_page(page_num)
            texto += page.get_text()
        pdf_document.close()
        os.unlink(temp_path)
        return parsear_texto_acta(texto)
    except Exception:
        return None


def procesar_pdf_con_fallback(pdf_bytes):
    qr_codes = extraer_qr_desde_pdf(pdf_bytes)
    if qr_codes:
        return qr_codes, 'qr'
    registro = extraer_datos_desde_texto_pdf(pdf_bytes)
    if registro:
        return [registro], 'texto'
    return [], 'fallo'


# Inicializar base de datos al arrancar
init_db()


def get_current_user():
    username = session.get('user')
    if not username:
        return None
    user = USERS.get(username)
    if not user:
        return None
    return {
        'username': username,
        'display_name': user['display_name'],
        'role': user['role'],
    }


def hydrate_session_from_sso():
    username = read_sso_username()
    user = USERS.get(username)
    if not user:
        return False
    session.permanent = True
    session['user'] = username
    session['role'] = user['role']
    return True


def _resolve_next_url(raw_next):
    next_url = (raw_next or '').strip()
    if next_url.startswith('/') and not next_url.startswith('//'):
        return next_url
    return ''


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if get_current_user() is None:
            hydrate_session_from_sso()
        if get_current_user() is None:
            login_url = url_for('login', next=request.path)
            if request.path.startswith('/procesar_'):
                return jsonify({
                    'success': False,
                    'message': 'La sesión expiró. Inicia sesión nuevamente.',
                    'login_required': True,
                    'redirect_url': login_url,
                }), 401
            return redirect(login_url)
        return view(*args, **kwargs)

    return wrapped


@app.context_processor
def inject_template_globals():
    return {'current_user': get_current_user()}


# ===== Rutas =====
@app.route('/login', methods=['GET', 'POST'])
def login():
    if get_current_user() is None:
        hydrate_session_from_sso()
    current_user = get_current_user()
    if request.method == 'GET' and current_user is not None:
        return set_sso_cookie(redirect(url_for('index')), current_user['username'])

    error = None
    next_url = _resolve_next_url(request.values.get('next', ''))
    submitted_username = (request.form.get('username') or '').strip().lower()

    if request.method == 'POST':
        password = request.form.get('password', '').strip()
        user = USERS.get(submitted_username)
        if not user or not check_password_hash(user['password_hash'], password):
            error = 'Usuario o contraseña incorrectos.'
        else:
            session.clear()
            session.permanent = True
            session['user'] = submitted_username
            session['role'] = user['role']
            return set_sso_cookie(redirect(next_url or url_for('index')), submitted_username)

    usuarios_activos = ordered_users(PROJECT_KEY, priority={"luis": 0, "gabo": 1})
    return render_template(
        'login.html',
        error=error,
        next_url=next_url,
        usuarios_activos=usuarios_activos,
        submitted_username=submitted_username,
        selected_display=get_display_name(submitted_username, fallback='usuario'),
    )


@app.route('/api/health')
@app.route('/health')
def health_check():
    return jsonify({'status': 'ok', 'service': 'scan-actas'}), 200


@app.get('/logout')
def logout():
    session.clear()
    return clear_sso_cookie(redirect(url_for('login')))


@app.route('/')
@login_required
def index():
    filtros = _normalizar_filtros(request.args)
    registros = obtener_registros(filtros)
    return render_template(
        'index.html',
        registros=registros,
        total=contar_registros(filtros),
        current_year=datetime.now().year,
        filtros=filtros
    )


@app.route('/procesar_qr', methods=['POST'])
@login_required
def procesar_qr():
    try:
        payload = request.json or {}
        data = payload.get('qr_data', '').strip()
        if not data:
            return jsonify({'success': False, 'message': 'Datos QR vacíos'})
        registro = parsear_qr(data)
        success, message = guardar_registro(registro)
        filtros = _normalizar_filtros(payload.get('filtros', {}))
        tabla_html = render_template('_tabla_registros.html', registros=obtener_registros(filtros))
        return jsonify({
            'success': success,
            'message': message,
            'total_registros': contar_registros(filtros),
            'tabla_html': tabla_html
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error interno: {str(e)}'}), 500


@app.route('/procesar_imagen_qr', methods=['POST'])
@login_required
def procesar_imagen_qr_route():
    try:
        payload = request.json or {}
        image_data = payload.get('image_data', '')
        if not image_data:
            return jsonify({'success': False, 'message': 'No se recibió imagen'})
        qr_text = procesar_imagen_qr(image_data)
        if qr_text:
            registro = parsear_qr(qr_text)
            success, message = guardar_registro(registro)
            filtros = _normalizar_filtros(payload.get('filtros', {}))
            tabla_html = render_template('_tabla_registros.html', registros=obtener_registros(filtros))
            return jsonify({
                'success': success,
                'message': message,
                'qr_data': qr_text,
                'total_registros': contar_registros(filtros),
                'tabla_html': tabla_html
            })
        return jsonify({'success': False, 'message': 'No se detectó QR'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error procesando imagen: {str(e)}'}), 500


@app.route('/procesar_pdf', methods=['POST'])
@login_required
def procesar_pdf():
    try:
        if 'pdf_file' not in request.files:
            return jsonify({'success': False, 'message': 'No se recibió archivo PDF'})
        pdf_file = request.files['pdf_file']
        if not pdf_file.filename.lower().endswith('.pdf'):
            return jsonify({'success': False, 'message': 'El archivo debe ser un PDF'})

        pdf_bytes = pdf_file.read()
        hallados, metodo = procesar_pdf_con_fallback(pdf_bytes)
        if not hallados:
            return jsonify({'success': False, 'message': 'Sin QR y sin texto útil'})

        resultados = []
        ok = 0
        for item in hallados:
            if metodo == 'qr':
                registro = parsear_qr(item)
            else:
                registro = item
            success, message = guardar_registro(registro)
            resultados.append({'metodo': metodo, 'success': success, 'message': message})
            if success:
                ok += 1

        filtros = _normalizar_filtros(request.form)
        tabla_html = render_template('_tabla_registros.html', registros=obtener_registros(filtros))
        return jsonify({
            'success': True,
            'message': f'Procesados {ok}/{len(hallados)} usando {metodo}',
            'metodo_utilizado': metodo,
            'resultados': resultados,
            'total_registros': contar_registros(filtros),
            'tabla_html': tabla_html
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error procesando PDF: {str(e)}'}), 500


@app.route('/procesar_manual', methods=['POST'])
@login_required
def procesar_manual():
    try:
        payload = request.json or {}
        registro = payload.get('registro') or {}
        if not isinstance(registro, dict):
            return jsonify({'success': False, 'message': 'Formato inválido'}), 400

        limpio = {
            h: (registro.get(h, '') or '').strip()
            for h in ENCABEZADOS
            if h != 'FechaEscaneo'
        }

        success, message = guardar_registro(limpio)
        filtros = _normalizar_filtros(payload.get('filtros', {}))
        tabla_html = render_template('_tabla_registros.html', registros=obtener_registros(filtros))
        return jsonify({
            'success': success,
            'message': message,
            'total_registros': contar_registros(filtros),
            'tabla_html': tabla_html
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error guardando manual: {str(e)}'}), 500


@app.route('/descargar_excel')
@login_required
def descargar_excel():
    """Genera Excel en memoria. No escribe a disco."""
    try:
        filtros = _normalizar_filtros(request.args)
        wb = Workbook()
        ws = wb.active
        ws.title = "Actas Escaneadas"
        for col, encabezado in enumerate(ENCABEZADOS, 1):
            c = ws.cell(row=1, column=col, value=encabezado)
            c.font = openpyxl.styles.Font(bold=True)

        for r in obtener_registros(filtros):
            ws.append([r.get(h, '') for h in ENCABEZADOS])

        bio = BytesIO()
        wb.save(bio)
        bio.seek(0)

        nombre = f"actas_escaneadas_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        return send_file(
            bio,
            as_attachment=True,
            download_name=nombre,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    except Exception as e:
        return jsonify({'success': False, 'message': f'Error al descargar: {str(e)}'}), 500


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5012))
    app.run(host='0.0.0.0', port=port, debug=os.environ.get('FLASK_DEBUG', 'False').lower() == 'true')

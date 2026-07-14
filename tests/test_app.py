"""Tests para Scan Actas de Nacimiento (12-scan-actas-nacimiento)."""
import os
import pytest

os.environ.setdefault("SECRET_KEY", "test-secret-key-for-testing-only")


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    with app.test_client() as c:
        yield c


def test_health_check(client):
    """GET /api/health debe retornar 200."""
    r = client.get("/api/health")
    assert r.status_code == 200
    data = r.get_json()
    assert data["status"] == "ok"
    assert data["service"] == "scan-actas"


def test_index_redirects_to_login(client):
    """GET / sin sesión debe redirigir al login."""
    r = client.get("/")
    assert r.status_code == 302
    assert "/login" in r.headers["Location"]


def test_login_page_loads(client):
    """GET /login debe cargar la página."""
    r = client.get("/login")
    assert r.status_code == 200


def test_login_invalid_credentials(client):
    """POST /login con credenciales incorrectas debe retornar 200 con error."""
    r = client.post("/login", data={"username": "noexiste", "password": "wrong"})
    assert r.status_code == 200


def test_login_valid_credentials(client):
    """POST /login con credenciales válidas debe redirigir."""
    r = client.post("/login", data={"username": "luis", "password": "luis2025"})
    assert r.status_code == 302

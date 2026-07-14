# AGENTS.md — Scan Actas de Nacimiento

## Identidad del proyecto
**Slug:** scan-actas | **Puerto:** 5012 | **Stack:** Flask 3  
**Servicio:** `portfolio-scan-actas`

## Descripción
Escaneo y registro de actas de nacimiento mediante QR, imagen o PDF.
Almacena datos en SQLite (`data/actas.db`). Exporta a Excel.

## Auth
`auth_mode: shared_login` — `USER_CREDENTIALS=usuario:contraseña:rol`

## Roles
- `viewer` — acceso de lectura y escaneo

## Healthcheck
`GET /api/health` → `{"status": "ok", "service": "scan-actas"}`

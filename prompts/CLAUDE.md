# CLAUDE.md — Scan Actas de Nacimiento

## Contexto
App Flask para escanear actas de nacimiento con QR/imagen/PDF. SQLite en data/. Puerto 5012.

## Reglas
- `SECRET_KEY` sin default hardcodeado
- `USER_CREDENTIALS` en env — formato `usuario:contraseña:rol`
- No hardcodear contraseñas en código

## Testing
```bash
venv/bin/pytest tests/ -v
```

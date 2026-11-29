# TMS Control Flota & Art. 25 bis (Chile) — Coolify + PostgreSQL

Aplicación web multiusuario en **Python (Flask) + PostgreSQL** para la programación de **11 Tríos (33 choferes activos)**, control de patentes de tracto y semirremolque, retornos con carga/vacío y cumplimiento legal del **Art. 25 bis del Código del Trabajo de Chile**.

## Despliegue Rápido en Coolify (vía GitHub)

1. **Subir a GitHub:**
   ```bash
   git init
   git add .
   git commit -m "TMS Flota 11 Trios + Art 25 bis inicial"
   git branch -M main
   git remote add origin https://github.com/TU_USUARIO/tms-flota-coolify.git
   git push -u origin main
   ```

2. **Crear PostgreSQL en Coolify:**
   - En tu proyecto de Coolify: **+ Add Resource → Database → PostgreSQL**.
   - Inicia la base de datos y copia la **Internal URL** (`postgresql://...`).

3. **Desplegar la App en Coolify:**
   - En el mismo proyecto: **+ Add Resource → GitHub Repository**.
   - Selecciona tu repositorio y elige **Build Pack: Dockerfile**.
   - En **Environment Variables**, agrega:
     - `DATABASE_URL` = *(pega aquí la Internal URL de PostgreSQL)*
     - `SECRET_KEY` = *(una clave aleatoria)*
   - En **Network / Ports Exposes**, asegúrate de indicar `5000`.
   - Asigna tu dominio (ej. DuckDNS) y presiona **Deploy**.

Al arrancar por primera vez, `app.py` crea automáticamente las 4 tablas en PostgreSQL y precarga los **33 choferes activos, sus patentes reales, los inactivos/reservas y el calendario de diciembre 2026**.

## Ejecución Local (Sin PostgreSQL)
```bash
pip install -r requirements.txt
python app.py
```
Por defecto usa SQLite local (`tms_local.db`) en `http://localhost:5000`.

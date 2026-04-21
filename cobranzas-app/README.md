# Cobranzas 2026 — Dashboard Web

App Flask que lee el Excel de despachos y muestra el dashboard actualizado.

## Deploy en Render.com (gratis, link permanente)

### Paso 1 — Subir a GitHub
```bash
git init
git add .
git commit -m "cobranzas app"
git branch -M main
git remote add origin https://github.com/TU_USUARIO/cobranzas-2026.git
git push -u origin main
```

### Paso 2 — Deploy en Render
1. Ir a **render.com** → Sign up (gratis con GitHub)
2. New → **Web Service**
3. Conectar el repositorio `cobranzas-2026`
4. Render detecta automáticamente el `render.yaml`
5. Click **Deploy** → en ~2 minutos tenés el link

### Paso 3 — Compartir
El link queda así: `https://cobranzas-2026.onrender.com`

Compartilo con tu equipo. Cada uno puede subir un nuevo Excel y el dashboard se actualiza al instante.

## Uso diario
- Entrar al link
- Click **↑ Actualizar Excel** (o arrastrar el archivo)
- El dashboard se refresca solo

## Desarrollo local
```bash
pip install -r requirements.txt
python app.py
# → http://localhost:5000
```

## Notas
- El archivo subido queda guardado en el servidor hasta la próxima actualización
- Render free tier: la app "duerme" tras 15 min sin uso, tarda ~30s en despertar
- Para evitar eso: Render Starter ($7/mes) mantiene la app siempre activa

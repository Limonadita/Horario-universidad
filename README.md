# Armador de horario UdeA

App en Streamlit para armar el horario universitario con los grupos, profesores y cupos
de la página de cupos de la Universidad de Antioquia.

- Se sincroniza con la página (un navegador automático elige facultad, programa y semestre).
- También acepta un archivo HTML o PDF con las materias.
- Evita cruces, tiene buscador, colores por materia y horario automático.
- Descarga el horario en PNG, PDF y Excel (fuente Montserrat).

## Estructura

    app.py               la aplicación
    sincronizador.py     robot que consulta la página de cupos (Playwright)
    requirements.txt     librerías de Python
    packages.txt         librerías del sistema para el navegador (Streamlit Cloud)
    fonts/               Montserrat (licencia SIL OFL)
    .streamlit/          tema claro
    iniciar.bat          arranque con doble clic en Windows

## Usarla en tu computador (Windows)
1. Instala Python desde https://www.python.org/downloads/ (marca "Add Python to PATH").
2. Descarga este repositorio (botón verde **Code → Download ZIP**) y descomprímelo.
3. Doble clic en `iniciar.bat`.

Mac/Linux: `pip install -r requirements.txt` y luego `streamlit run app.py`.

La primera sincronización descarga un navegador (unos 150 MB). Es automático.

## Cómo sincronizar
1. Barra lateral → **Sincronizar con la página**.
2. Elige facultad(es) → **1 · Buscar programas**.
3. Elige tu programa → **2 · Descargar horarios y cupos**.

Al terminar, la dirección de la app queda con tus programas (`?p=40:123`). Guarda esa dirección
en favoritos: cada vez que la abras, la app vuelve a sincronizar sola (recuerda el resultado 10 minutos
para no saturar la página). El botón **Actualizar ahora** fuerza una descarga nueva.

## Subirlo a GitHub (sin usar la terminal)
1. Entra a https://github.com y crea una cuenta si no tienes.
2. **New repository** → nombre `horario-udea` → **Public** → *Create repository*.
3. En el repositorio nuevo: **uploading an existing file**.
4. Arrastra TODO el contenido de la carpeta (incluidas `fonts` y `.streamlit`) → **Commit changes**.

Con git:

    git init
    git add .
    git commit -m "Armador de horario UdeA"
    git branch -M main
    git remote add origin https://github.com/TU_USUARIO/horario-udea.git
    git push -u origin main

## Publicarlo en Streamlit Community Cloud
1. Entra a https://share.streamlit.io con tu cuenta de GitHub.
2. **Create app** → elige el repositorio `horario-udea`, rama `main`, archivo principal `app.py`.
3. **Deploy**. El primer arranque tarda varios minutos (instala el navegador).

## Cosas a tener en cuenta
- La página de la universidad podría rechazar las consultas que vienen de servidores fuera de
  Colombia (Streamlit Cloud). Si ocurre, la pestaña **Diagnóstico** muestra el error; en ese caso usa la app
  en tu computador o sube el archivo HTML.
- Streamlit Cloud borra los archivos al reiniciar; por eso la selección de programas se guarda en la
  dirección (URL) y no en un archivo.
- La app consulta la página a un ritmo suave. No cambies eso para evitar bloqueos.

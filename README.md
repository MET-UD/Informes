# Informe final de asistencia (Teams)

Página web donde se sueltan los informes de asistencia de Teams (.csv) y se descarga un Excel
con la hoja **Consolidado** y la hoja **Análisis**.

Todo corre **en el navegador**: el código en Python (`informe_final_asistencia.py`) se ejecuta con
[Pyodide](https://pyodide.org) (Python compilado a WebAssembly). No hay servidor ni base de datos y
los archivos de los estudiantes nunca salen del computador de quien usa la página.

## Contenido

| Archivo | Para qué sirve |
|---|---|
| `index.html` | La página (soltar archivos, opciones, botón de generar y descargar). |
| `informe_final_asistencia.py` | La lógica: lectura, limpieza y creación del Excel. También funciona por línea de comandos. |
| `wheels/` | `openpyxl` y `et_xmlfile`, la librería que escribe el Excel (se cargan desde aquí, no desde internet). |
| `vercel.json` | Configuración mínima de Vercel. |

## Probarlo en tu computador

El navegador no deja usar `fetch` desde un archivo abierto con doble clic, así que hay que servirlo:

```bash
cd informe-asistencia-web
python -m http.server 8000
# abre http://localhost:8000
```

## Subirlo a GitHub

```bash
cd informe-asistencia-web
git init
git add .
git commit -m "Informe final de asistencia"
git branch -M main
git remote add origin https://github.com/TU_USUARIO/informe-asistencia.git
git push -u origin main
```

(Crea antes el repositorio vacío en github.com; puede ser privado.)

## Desplegarlo en Vercel

1. Entra a [vercel.com](https://vercel.com) → **Add New… → Project** e importa el repositorio.
2. En la configuración deja todo en blanco: **Framework Preset: Other**, sin *Build Command*,
   sin *Output Directory* (es un sitio estático).
3. Pulsa **Deploy**. Cada `git push` a `main` vuelve a desplegar solo.

También se puede desplegar sin GitHub: `npx vercel` dentro de la carpeta.

## Cómo se actualiza la lógica

Edita `informe_final_asistencia.py` (la configuración está al inicio: umbrales, palabras de bots,
cuentas institucionales, máximo de sesiones) y haz `git push`. La página lee ese mismo archivo.

## Notas

- Máximo 16 sesiones por informe (`MAX_SESIONES`).
- La primera visita descarga el motor de Python (unos 10 MB, desde jsDelivr); después queda en caché.
- Para que las fórmulas muestren valores, abre el Excel con Excel o LibreOffice.
- Si cambias la versión de Pyodide, cámbiala en `index.html` (`pyodide.js` y `PYODIDE_URL`).

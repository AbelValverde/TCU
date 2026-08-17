# Generador de Reportes de Impacto — Asociación Restaura ASORE Internacional

Automatización en **Python** que lee el **Sistema de Registro** (Excel) y genera un
**reporte de impacto en PDF** con la marca de Restaura: resumen ejecutivo redactado
solo, indicadores clave y gráficos.

Hay **dos formas de usarlo**: con una ventana y botones (recomendado para el equipo),
o desde la terminal (para uso técnico).

--------------------------------------------------------------------------------
## OPCIÓN A — Aplicación con botones (sin terminal)   ← recomendada
--------------------------------------------------------------------------------
Ver `Vista_previa_app.png` para saber cómo luce.

**Requisitos (instalar una sola vez):**
1. Instalar **Python 3** desde https://www.python.org
   - En Windows, marcá la casilla **“Add Python to PATH”** durante la instalación.
   - `tkinter` (la ventana) ya viene incluido en Python de Windows y Mac.
2. Instalar las bibliotecas. Abrí la terminal y escribí:
   ```
   pip install openpyxl matplotlib weasyprint
   ```

**Para abrir la app:**
- **Windows:** doble clic en `Generar_Reporte (Windows).bat`
- **Mac:** doble clic en `Generar_Reporte (Mac).command`
  (la primera vez: clic derecho → Abrir, para autorizarlo)
- O bien, desde la terminal: `python reporte_app.py`

**Cómo se usa la ventana:**
1. Botón **“Seleccionar archivo de registro (Excel)”** → elegí el Excel.
2. Botón **“Generar reporte PDF”** → elegí dónde guardarlo. Al terminar, pregunta
   si querés abrirlo.

--------------------------------------------------------------------------------
## OPCIÓN B — Desde la terminal
--------------------------------------------------------------------------------
```
python generar_reporte.py [archivo_entrada.xlsx] [archivo_salida.pdf]
```
- Sin argumentos, usa `Datos_de_ejemplo.xlsx` y crea `Reporte_de_Impacto.pdf`.
- Con datos reales:
  ```
  python generar_reporte.py Sistema_de_Registro_Restaura.xlsx Reporte_Junio.pdf
  ```

--------------------------------------------------------------------------------
## OPCIÓN C — Crear un ejecutable .exe (doble clic, sin instalar Python)
--------------------------------------------------------------------------------
Se puede empaquetar la app en un único archivo ejecutable con **PyInstaller**:
```
pip install pyinstaller
pyinstaller --onefile --windowed ^
  --add-data "fonts;fonts" ^
  --add-data "restaura_logo_tp.png;." ^
  reporte_app.py
```
(En Mac/Linux, el separador de `--add-data` es `:` en vez de `;`.)
El ejecutable queda en la carpeta `dist/`.

> Nota honesta: `weasyprint` usa componentes gráficos del sistema (GTK/Cairo/Pango)
> que a veces complican el empaquetado en Windows. Si el .exe da problemas, la vía
> más confiable es la **Opción A** (instalar Python y las bibliotecas una vez).

--------------------------------------------------------------------------------
## ¿Qué produce el reporte?
- Resumen ejecutivo narrado automáticamente.
- Indicadores: personas registradas, activas, reinsertadas, % de reinserción,
  atenciones brindadas, edad promedio.
- Gráficos: por programa, por sexo, ingresos por mes y servicios por tipo.

## Archivos incluidos
- `reporte_app.py` — la aplicación con ventana.
- `generar_reporte.py` — el motor (lectura de datos, cálculo, gráficos y PDF).
- `Generar_Reporte (Windows).bat` / `Generar_Reporte (Mac).command` — lanzadores.
- `Datos_de_ejemplo.xlsx` — datos de muestra para probar.
- `Reporte_de_Impacto.pdf` — ejemplo del resultado.
- `Vista_previa_app.png` — cómo se ve la app.
- `fonts/`, `restaura_logo_tp.png` — recursos de marca.

---
Elaborado como parte del Trabajo Comunal Universitario · Universidad CENFOTEC.

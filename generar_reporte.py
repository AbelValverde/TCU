# -*- coding: utf-8 -*-
"""
================================================================================
 GENERADOR DE REPORTES DE IMPACTO  ·  Asociación Restaura ASORE Internacional
================================================================================

Lee el archivo del Sistema de Registro (Excel) y genera automáticamente un
reporte de impacto en PDF, con marca institucional, indicadores, gráficos y un
resumen narrativo. Pensado para presentar resultados ante aliados y donantes.

USO:
    python generar_reporte.py [archivo_entrada.xlsx] [archivo_salida.pdf]

    - Si no se indica archivo de entrada, usa 'Datos_de_ejemplo.xlsx'.
    - Si no se indica archivo de salida, crea 'Reporte_de_Impacto.pdf'.

REQUISITOS:  openpyxl, matplotlib, weasyprint
    pip install openpyxl matplotlib weasyprint

Elaborado como parte del Trabajo Comunal Universitario · Universidad CENFOTEC.
================================================================================
"""

import sys
import os
import base64
import shutil
import tempfile
import datetime
from collections import Counter, defaultdict

import matplotlib
matplotlib.use("Agg")  # backend sin ventana (para generar imágenes)
import matplotlib.pyplot as plt
from matplotlib import font_manager
from openpyxl import load_workbook
from weasyprint import HTML

# ----------------------------------------------------------------------------
# CONFIGURACIÓN (colores de marca y rutas)
# ----------------------------------------------------------------------------
AZUL_OSC = "#134A7C"
AZUL     = "#1E77BD"
TEAL     = "#2C9FB8"
VERDE    = "#5E9E32"
GRIS     = "#5B6B75"
PALETA   = [AZUL, TEAL, VERDE, AZUL_OSC, "#7FB0D8", "#8FD05A"]

def _base_recursos():
    """Carpeta donde están los recursos (fuentes, logo). Compatible con el
    ejecutable creado con PyInstaller."""
    if getattr(sys, "frozen", False):
        return sys._MEIPASS  # recursos empaquetados dentro del .exe
    return os.path.dirname(os.path.abspath(__file__))

BASE = _base_recursos()
LOGO = os.path.join(BASE, "restaura_logo_tp.png")
FUENTE_DIR = os.path.join(BASE, "fonts")

MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
         "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]

# Registrar la tipografía de marca en matplotlib (si está disponible)
try:
    for f in ["Karla-Regular.ttf", "Karla-Bold.ttf", "Karla-ExtraBold.ttf"]:
        ruta = os.path.join(FUENTE_DIR, f)
        if os.path.exists(ruta):
            font_manager.fontManager.addfont(ruta)
    plt.rcParams["font.family"] = "Karla"
except Exception:
    pass  # si falla, usa la fuente por defecto
plt.rcParams["axes.edgecolor"] = "#C9D3DB"
plt.rcParams["text.color"] = "#1B2A33"
plt.rcParams["axes.labelcolor"] = "#1B2A33"
plt.rcParams["xtick.color"] = GRIS
plt.rcParams["ytick.color"] = GRIS


# ----------------------------------------------------------------------------
# 1) LECTURA DE DATOS
# ----------------------------------------------------------------------------
def _edad(fecha_nac, ref):
    """Calcula la edad en años a partir de la fecha de nacimiento."""
    if not fecha_nac:
        return None
    return ref.year - fecha_nac.year - (
        (ref.month, ref.day) < (fecha_nac.month, fecha_nac.day))


def leer_datos(ruta):
    """Lee las pestañas Personas y Actividades. Los datos empiezan en la fila 3
    (la fila 2 es un ejemplo y se ignora)."""
    wb = load_workbook(ruta, data_only=True)
    hoy = datetime.date.today()
    personas, actividades = [], []

    wp = wb["Personas"]
    for fila in wp.iter_rows(min_row=3, values_only=True):
        codigo = fila[0]
        if not codigo:
            continue
        fnac = fila[6]
        fnac = fnac.date() if isinstance(fnac, datetime.datetime) else fnac
        fing = fila[1]
        fing = fing.date() if isinstance(fing, datetime.datetime) else fing
        personas.append({
            "codigo": codigo,
            "fecha_ingreso": fing,
            "sexo": fila[5] or "Sin dato",
            "edad": _edad(fnac, hoy),
            "programa": fila[9] or "Sin dato",
            "estado": fila[11] or "Sin dato",
        })

    wa = wb["Actividades"]
    for fila in wa.iter_rows(min_row=3, values_only=True):
        if not fila[0]:
            continue
        actividades.append({
            "fecha": fila[0],
            "tipo": fila[1] or "Sin dato",
            "cantidad": fila[5] or 1,
        })
    return personas, actividades


# ----------------------------------------------------------------------------
# 2) CÁLCULO DE INDICADORES
# ----------------------------------------------------------------------------
def calcular_indicadores(personas, actividades):
    total = len(personas)
    estados = Counter(p["estado"] for p in personas)
    sexos = Counter(p["sexo"] for p in personas)
    programas = Counter(p["programa"] for p in personas)
    tipos = Counter(a["tipo"] for a in actividades)

    ingresos_mes = defaultdict(int)
    for p in personas:
        if p["fecha_ingreso"]:
            ingresos_mes[p["fecha_ingreso"].month] += 1

    edades = [p["edad"] for p in personas if p["edad"]]
    reinsertadas = estados.get("Reinsertado", 0)

    fechas = [p["fecha_ingreso"] for p in personas if p["fecha_ingreso"]]
    periodo = (min(fechas), max(fechas)) if fechas else (None, None)

    return {
        "total": total,
        "activas": estados.get("Activo", 0),
        "seguimiento": estados.get("En seguimiento", 0),
        "egresadas": estados.get("Egresado", 0),
        "reinsertadas": reinsertadas,
        "pct_reinsercion": (reinsertadas / total) if total else 0,
        "edad_promedio": round(sum(edades) / len(edades)) if edades else 0,
        "sexos": sexos,
        "programas": programas,
        "ingresos_mes": ingresos_mes,
        "tipos": tipos,
        "total_actividades": len(actividades),
        "total_atenciones": sum(a["cantidad"] for a in actividades),
        "periodo": periodo,
    }


# ----------------------------------------------------------------------------
# 3) GRÁFICOS
# ----------------------------------------------------------------------------
def _guardar(fig, ruta):
    fig.savefig(ruta, dpi=150, bbox_inches="tight", transparent=True)
    plt.close(fig)


def grafico_barh(datos, titulo, ruta, color=AZUL):
    """Barras horizontales ordenadas de mayor a menor."""
    items = sorted(datos.items(), key=lambda x: x[1])
    etiquetas = [k for k, _ in items]
    valores = [v for _, v in items]
    fig, ax = plt.subplots(figsize=(6.2, 0.5 * len(items) + 0.8))
    ax.barh(etiquetas, valores, color=color, height=0.62)
    for i, v in enumerate(valores):
        ax.text(v + max(valores) * 0.01, i, str(v), va="center", fontsize=9, color=GRIS)
    ax.set_title(titulo, fontsize=12, fontweight="bold", color=AZUL_OSC, loc="left", pad=10)
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_xlim(0, max(valores) * 1.15)
    _guardar(fig, ruta)


def grafico_ingresos_mes(ingresos_mes, ruta):
    meses_pres = [m for m in range(1, 13) if m in ingresos_mes]
    if not meses_pres:
        meses_pres = list(range(1, 7))
    etiquetas = [MESES[m - 1][:3] for m in meses_pres]
    valores = [ingresos_mes.get(m, 0) for m in meses_pres]
    fig, ax = plt.subplots(figsize=(6.4, 2.6))
    ax.bar(etiquetas, valores, color=VERDE, width=0.6)
    for i, v in enumerate(valores):
        ax.text(i, v + max(valores) * 0.02, str(v), ha="center", fontsize=9, color=GRIS)
    ax.set_title("Nuevos ingresos por mes", fontsize=12, fontweight="bold",
                 color=AZUL_OSC, loc="left", pad=10)
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_ylim(0, max(valores) * 1.2 if valores else 1)
    _guardar(fig, ruta)


def grafico_dona(datos, titulo, ruta):
    etiquetas = list(datos.keys())
    valores = list(datos.values())
    fig, ax = plt.subplots(figsize=(4.4, 3.2))
    wedges, _ = ax.pie(valores, colors=PALETA, startangle=90,
                       wedgeprops=dict(width=0.42, edgecolor="white"))
    total = sum(valores)
    ax.legend(wedges, [f"{e}  ({v})" for e, v in zip(etiquetas, valores)],
              loc="center left", bbox_to_anchor=(0.98, 0.5), frameon=False, fontsize=9)
    ax.set_title(titulo, fontsize=12, fontweight="bold", color=AZUL_OSC, loc="left", pad=10)
    _guardar(fig, ruta)


def generar_graficos(ind, carpeta):
    os.makedirs(carpeta, exist_ok=True)
    rutas = {}
    rutas["programa"] = os.path.join(carpeta, "programa.png")
    grafico_barh(dict(ind["programas"]), "Personas por programa", rutas["programa"], AZUL)
    rutas["ingresos"] = os.path.join(carpeta, "ingresos.png")
    grafico_ingresos_mes(ind["ingresos_mes"], rutas["ingresos"])
    rutas["tipos"] = os.path.join(carpeta, "tipos.png")
    grafico_barh(dict(ind["tipos"]), "Servicios brindados por tipo", rutas["tipos"], TEAL)
    rutas["sexo"] = os.path.join(carpeta, "sexo.png")
    grafico_dona(dict(ind["sexos"]), "Distribución por sexo", rutas["sexo"])
    return rutas


# ----------------------------------------------------------------------------
# 4) RESUMEN NARRATIVO (texto automático a partir de los números)
# ----------------------------------------------------------------------------
def redactar_resumen(ind):
    p = ind["periodo"]
    if p[0]:
        periodo_txt = f"entre {p[0].strftime('%d/%m/%Y')} y {p[1].strftime('%d/%m/%Y')}"
    else:
        periodo_txt = "durante el período registrado"
    prog_top = ind["programas"].most_common(1)[0][0] if ind["programas"] else "sus programas"
    return (
        f"Durante el período comprendido {periodo_txt}, la Asociación Restaura ASORE "
        f"Internacional registró y acompañó a <b>{ind['total']} personas</b> en situación de "
        f"calle y vulnerabilidad social, con una edad promedio de {ind['edad_promedio']} años. "
        f"El programa con mayor cobertura fue <b>{prog_top}</b>. "
        f"De las personas atendidas, <b>{ind['reinsertadas']}</b> avanzaron hacia la reinserción "
        f"(<b>{ind['pct_reinsercion']*100:.1f}%</b>) y {ind['activas']} continúan activas en su proceso. "
        f"En total se brindaron <b>{ind['total_actividades']} atenciones y servicios</b>, que "
        f"representan <b>{ind['total_atenciones']} personas-servicio</b> entre alimentación, "
        f"pernoctación, atención social, orientación y referencias a instituciones."
    )


# ----------------------------------------------------------------------------
# 5) ARMADO DEL PDF (HTML con marca -> PDF)
# ----------------------------------------------------------------------------
def _datauri(ruta):
    """Convierte una imagen a data-URI para incrustarla en el HTML (evita
    problemas de rutas al empaquetar el programa)."""
    with open(ruta, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return "data:image/png;base64," + b64


def _card(valor, etiqueta, color=AZUL_OSC):
    return f'''<div class="kpi"><div class="kpi-num" style="color:{color}">{valor}</div>
    <div class="kpi-lbl">{etiqueta}</div></div>'''


def construir_html(ind, graficos, resumen):
    g = {k: _datauri(v) for k, v in graficos.items()}
    logo_uri = _datauri(LOGO)
    hoy = datetime.date.today().strftime("%d/%m/%Y")
    kpis = "".join([
        _card(ind["total"], "Personas registradas"),
        _card(ind["activas"], "Activas", AZUL),
        _card(ind["reinsertadas"], "Reinsertadas", VERDE),
        _card(f'{ind["pct_reinsercion"]*100:.1f}%', "Tasa de reinserción", VERDE),
        _card(ind["total_actividades"], "Atenciones brindadas", TEAL),
        _card(ind["edad_promedio"], "Edad promedio", AZUL_OSC),
    ])
    return f"""<!DOCTYPE html><html lang="es"><head><meta charset="UTF-8"><style>
@font-face{{font-family:'Lora';font-weight:700;src:url('fonts/Lora-Bold.ttf');}}
@font-face{{font-family:'Lora';font-weight:600;src:url('fonts/Lora-SemiBold.ttf');}}
@font-face{{font-family:'Karla';font-weight:400;src:url('fonts/Karla-Regular.ttf');}}
@font-face{{font-family:'Karla';font-weight:700;src:url('fonts/Karla-Bold.ttf');}}
@font-face{{font-family:'Karla';font-weight:800;src:url('fonts/Karla-ExtraBold.ttf');}}
:root{{--paper:#F4F7F9;--ink:#1B2A33;--muted:#5B6B75;--bd:#134A7C;--bl:#1E77BD;--gr:#5E9E32;--line:#DEE5EA;}}
@page{{size:A4;margin:14mm 14mm 12mm;
 @bottom-left{{content:"Reporte de Impacto · Asociación Restaura ASORE Internacional";font-family:'Karla';font-size:7.5pt;color:#9FB0BB;}}
 @bottom-right{{content:counter(page);font-family:'Karla';font-size:8pt;color:#9FB0BB;}}}}
*{{box-sizing:border-box;}}body{{margin:0;font-family:'Karla',sans-serif;color:var(--ink);font-size:10pt;}}
.top{{display:flex;justify-content:space-between;align-items:flex-start;border-bottom:2px solid var(--bd);padding-bottom:5mm;margin-bottom:6mm;}}
.top img{{height:13mm;}} .top .r{{text-align:right;}}
h1{{font-family:'Lora';font-weight:700;font-size:22pt;color:var(--bd);margin:0;line-height:1.05;}}
.sub{{font-size:10pt;color:var(--muted);margin-top:2mm;}}
.kicker{{font-family:'Karla';font-weight:800;font-size:8pt;letter-spacing:.18em;text-transform:uppercase;color:var(--bl);}}
.resumen{{background:#EAF1FA;border-radius:12px;padding:6mm 7mm;font-size:10.5pt;line-height:1.55;margin-bottom:7mm;}}
.resumen b{{color:var(--bd);}}
.kpis{{display:grid;grid-template-columns:repeat(3,1fr);gap:5mm;margin-bottom:8mm;}}
.kpi{{background:#fff;border:1px solid var(--line);border-radius:12px;padding:5mm;text-align:center;}}
.kpi-num{{font-family:'Lora';font-weight:700;font-size:26pt;line-height:1;}}
.kpi-lbl{{font-size:8.6pt;color:var(--muted);margin-top:2mm;text-transform:uppercase;letter-spacing:.05em;font-weight:700;}}
.sec{{font-family:'Lora';font-weight:700;font-size:14pt;color:var(--bd);margin:0 0 4mm;}}
.charts-row{{display:flex;gap:7mm;margin-bottom:7mm;}}
.charts-row .chart{{flex:1;}}
.chart{{border:1px solid var(--line);border-radius:12px;padding:4mm;background:#fff;margin-bottom:7mm;break-inside:avoid;}}
.chart img{{width:100%;display:block;}}
</style></head><body>
<div class="top">
  <img src="{logo_uri}" alt="Restaura">
  <div class="r"><div class="kicker">Reporte de Impacto</div>
    <h1>Resultados de atención</h1>
    <div class="sub">Generado el {hoy} · Asociación Restaura ASORE Internacional</div></div>
</div>

<div class="kicker">Resumen ejecutivo</div>
<div class="resumen">{resumen}</div>

<div class="sec">Indicadores clave</div>
<div class="kpis">{kpis}</div>

<div class="sec">Análisis</div>
<div class="charts-row">
  <div class="chart"><img src="{g['programa']}"></div>
  <div class="chart"><img src="{g['sexo']}"></div>
</div>
<div class="chart"><img src="{g['ingresos']}"></div>
<div class="chart"><img src="{g['tipos']}"></div>
</body></html>"""


def generar_pdf(html, salida):
    HTML(string=html, base_url=BASE).write_pdf(salida)


# ----------------------------------------------------------------------------
# PROGRAMA PRINCIPAL
# ----------------------------------------------------------------------------
def main():
    entrada = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE, "Datos_de_ejemplo.xlsx")
    salida = sys.argv[2] if len(sys.argv) > 2 else os.path.join(BASE, "Reporte_de_Impacto.pdf")

    if not os.path.exists(entrada):
        print(f"ERROR: no se encontró el archivo de entrada: {entrada}")
        sys.exit(1)

    print(f"Leyendo datos de: {entrada}")
    personas, actividades = leer_datos(entrada)
    print(f"  {len(personas)} personas · {len(actividades)} actividades")

    ind = calcular_indicadores(personas, actividades)
    carpeta_tmp = tempfile.mkdtemp(prefix="rep_graf_")
    try:
        graficos = generar_graficos(ind, carpeta_tmp)
        resumen = redactar_resumen(ind)
        html = construir_html(ind, graficos, resumen)
        generar_pdf(html, salida)
    finally:
        shutil.rmtree(carpeta_tmp, ignore_errors=True)
    print(f"Reporte generado: {salida}")


if __name__ == "__main__":
    main()

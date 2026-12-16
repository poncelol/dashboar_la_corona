"""
La Corona · Compras surtidas y ventas 2024–2026
Subgerencia de Abarrotes · Alimentación para el Bienestar

Tablero para presentar al proveedor Fábrica de Jabón La Corona (CVE 217): lo que DICONSA le compró (importe surtido)
y lo que vendió de sus artículos, por mes y por unidad operativa.

Ejecutar:   streamlit run app.py

Datos: el Excel "BASE LA CORONA 2024-2026.xlsx" (hojas Compras y Ventas) en OneDrive; su vínculo va en los secrets
de Streamlit:   [datos]  link = "https://...sharepoint.com/..."
Si no hay vínculo, usa el archivo con ese nombre junto a app.py. La base se sacó de los cubos
COMPRAS MENSUAL y VENTAS MENSUAL de AS_BI_COMERCIAL con los mismos filtros de los reportes
"COMPRAS MENSUALES UO" y "VENTAS MENSUAL UO".
"""
from contextlib import contextmanager
import io
import time
from datetime import datetime
from email.utils import parsedate_to_datetime
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit
from zoneinfo import ZoneInfo
from html import escape
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st

st.set_page_config(page_title="La Corona · Compras y ventas", page_icon=":material/storefront:", layout="wide",
                   initial_sidebar_state="collapsed")

CARPETA = Path(__file__).parent
BASE = CARPETA / "BASE LA CORONA 2024-2026.xlsx"
PROVEEDOR, RAZON, CVE = "La Corona", "FÁBRICA DE JABÓN LA CORONA, S.A. DE C.V.", "217"
MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre",
         "Noviembre", "Diciembre"]
MES_CORTO = [m[:3] for m in MESES]

# Paleta institucional (la misma del Tablero de Proveedores)
GUINDA, GUINDA_MED = "#611232", "#9D2449"
VERDE_MED, VERDE_CLARO = "#235B4E", "#3E8E7E"
ORO, AZUL = "#A57F2C", "#2E6B9E"
P627, P1255_60 = "#002F2A", "#CFB579"
BANDA, DORADO = "#4A0E25", "#BC955C"
CLAROS = {P1255_60}

LOGO = f"""<svg width="46" height="46" viewBox="0 0 120 120" aria-label="Alimentación para el Bienestar" role="img">
<defs>
 <linearGradient id="lg-c" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#EAD39B"/><stop offset="1" stop-color="#C9A563"/></linearGradient>
 <linearGradient id="lg-o" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#C99A3F"/><stop offset="1" stop-color="#8F6A22"/></linearGradient>
 <clipPath id="lg-k"><rect x="28" y="8" width="64" height="84"/></clipPath>
</defs>
<g clip-path="url(#lg-k)">
 <rect x="28" y="8" width="64" height="84" fill="url(#lg-c)"/>
 <path stroke="{BANDA}" stroke-width="2.4"
  d="M60 60 L20 40 M60 60 L20 10 M60 60 L42 0 M60 60 L60 0 M60 60 L78 0 M60 60 L100 10 M60 60 L100 40"/>
 <circle cx="60" cy="58" r="17" fill="url(#lg-o)" stroke="{BANDA}" stroke-width="2.6"/>
 <g stroke="{BANDA}" stroke-width="2.6">
  <path d="M20 56 C40 58 54 70 60 96 L20 96 Z" fill="url(#lg-c)"/><path d="M100 56 C80 58 66 70 60 96 L100 96 Z" fill="url(#lg-c)"/>
  <path d="M20 66 C38 68 52 78 60 96 L20 96 Z" fill="#B88A3A"/><path d="M100 66 C82 68 68 78 60 96 L100 96 Z" fill="#B88A3A"/>
  <path d="M20 76 C36 78 50 86 60 96 L20 96 Z" fill="url(#lg-c)"/><path d="M100 76 C84 78 70 86 60 96 L100 96 Z" fill="url(#lg-c)"/>
  <path d="M20 85 C34 87 48 91 60 96 L20 96 Z" fill="#B88A3A"/><path d="M100 85 C86 87 72 91 60 96 L100 96 Z" fill="#B88A3A"/>
 </g>
</g>
<path d="M14 93 Q60 116 106 89 Q62 106 14 93 Z" fill="url(#lg-o)"/>
</svg>"""

# Íconos de línea (Lucide, licencia ISC)
ICONOS = {
    "proveedor": '<path d="M2 20a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V8l-7 5V8l-7 5V4a2 2 0 0 0-2-2H4a2 2 0 0 0-2 2Z"/>'
                 '<path d="M17 18h1"/><path d="M12 18h1"/><path d="M7 18h1"/>',
    "compras": '<circle cx="8" cy="21" r="1"/><circle cx="19" cy="21" r="1"/><path d="M2.05 2.05h2l2.66 12.42a2 2 0 0 0 '
               '2 1.58h9.78a2 2 0 0 0 1.95-1.57l1.65-7.43H5.12"/>',
    "ventas": '<path d="M16 7h6v6"/><path d="m22 7-8.5 8.5-5-5L2 17"/>',
    "precio": '<line x1="12" x2="12" y1="2" y2="22"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/>',
    "caja": '<path d="m7.5 4.27 9 5.15"/><path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 '
            '0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/><path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/>',
    "mapa": '<path d="M14.106 5.553a2 2 0 0 0 1.788 0l3.659-1.83A1 1 0 0 1 21 4.619v12.764a1 1 0 0 1-.553.894l-4.553 '
            '2.277a2 2 0 0 1-1.788 0l-4.212-2.106a2 2 0 0 0-1.788 0l-3.659 1.83A1 1 0 0 1 3 19.381V6.618a1 1 0 0 1 '
            '.553-.894l4.553-2.277a2 2 0 0 1 1.788 0z"/><path d="M15 5.764v15"/><path d="M9 3.236v15"/>',
    "estrella": '<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/>',
    "calendario": '<path d="M8 2v4"/><path d="M16 2v4"/><rect width="18" height="18" x="3" y="4" rx="2"/><path d="M3 10h18"/>',
    "balanza": '<path d="m16 16 3-8 3 8c-.87.65-1.92 1-3 1s-2.13-.35-3-1Z"/><path d="m2 16 3-8 3 8c-.87.65-1.92 1-3 '
               '1s-2.13-.35-3-1Z"/><path d="M7 21h10"/><path d="M12 3v18"/><path d="M3 7h2c2 0 5-1 7-2 2 1 5 2 7 2h2"/>',
    "idea": '<path d="M15 14c.2-1 .7-1.7 1.5-2.5 1-.9 1.5-2.2 1.5-3.5A6 6 0 0 0 6 8c0 1 .2 2.2 1.5 3.5.7.7 1.3 1.5 1.5 2.5"/>'
            '<path d="M9 18h6"/><path d="M10 22h4"/>',
    "buscar": '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
    "alerta": '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4"/>'
              '<path d="M12 17h.01"/>',
}


def svg(nombre, tam=18):
    return (f'<svg width="{tam}" height="{tam}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" '
            f'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{ICONOS[nombre]}</svg>')


TEMAS = {
    "claro": dict(
        fondo="#f3f4f6", card="#ffffff", sutil="#f9fafb", linea="#f3f4f6", borde="#e5e7eb",
        texto="#1f2937", texto2="#4b5563", texto3="#6b7280", tenue="#9ca3af",
        acento=GUINDA_MED, acento_rgb="157 36 73", ok="#239f52", alerta="#e63939",
        verde=VERDE_MED, oro=ORO, azul=AZUL, verde_claro=VERDE_CLARO, banda=BANDA, dorado=DORADO,
        sombra="0 1px 1px 0 rgb(0 0 0 / .05), 0 1px 2px 0 rgb(0 0 0 / .02)",
    ),
    "oscuro": dict(
        fondo="#111827", card="#1f2937", sutil="#263142", linea="#2d3748", borde="#374151",
        texto="#f3f4f6", texto2="#d1d5db", texto3="#9ca3af", tenue="#6b7280",
        acento="#E0698C", acento_rgb="224 105 140", ok="#4bd37d", alerta="#ff7474",
        verde="#4FB39A", oro="#D9AE55", azul="#6AA6DE", verde_claro="#8FD3C2", banda=BANDA, dorado=DORADO,
        sombra="0 1px 2px 0 rgb(0 0 0 / .35)",
    ),
}


def md(texto, destino=st):
    destino.markdown(texto, unsafe_allow_html=True)


if "oscuro" not in st.session_state:
    st.session_state["oscuro"] = st.query_params.get("tema") == "oscuro"
T = TEMAS["oscuro" if st.session_state["oscuro"] else "claro"]
# Compras en verde, ventas en guinda: los mismos colores en todo el tablero
C_COMPRA, C_VENTA = T["verde"], T["acento"]
C_ANIOS = {2024: T["tenue"], 2025: T["oro"], 2026: T["acento"]}

VARIABLES = ":root{" + "".join(f"--{k.replace('_', '-')}:{v};" for k, v in T.items()) + "}"
CSS = """
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, .stApp, [class*="css"], button, input, textarea, select {
  font-family: 'Inter', system-ui, -apple-system, 'Segoe UI', sans-serif; }
.stApp { background: var(--fondo); color: var(--texto2); }
.block-container { padding-top: .5rem !important; padding-bottom: 3rem; max-width: 1440px; }
#MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"] { display: none !important; }
header[data-testid="stHeader"] { background: transparent; pointer-events: none; }
[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="stExpandSidebarButton"] {
  display: none !important; }
h1, h2, h3, h4 { font-family: 'Inter', sans-serif !important; color: var(--texto); letter-spacing: -.01em; }
.stApp p, .stApp label { color: var(--texto2); }
[data-testid="stIconMaterial"] { color: var(--texto3); }
[data-testid="stCheckbox"] label > div:not([data-testid]) { background: var(--borde) !important; }
[data-testid="stCheckbox"][data-selected="true"] label > div:not([data-testid]) { background: var(--acento) !important; }
[data-testid="stCheckbox"] label > div:not([data-testid]) > div { background: #fff !important; }
[data-testid="stSelectbox"] div[role="group"][data-rac] {
  background: var(--sutil) !important; border: 1px solid var(--borde) !important; border-radius: 8px !important; }
[data-testid="stSelectbox"] div[role="group"][data-focus-within="true"] { border-color: var(--acento) !important; }
[data-testid="stSelectbox"] input { color: var(--texto) !important; background: transparent !important; }
[data-testid="stSelectbox"] button { color: var(--texto3) !important; background: transparent !important; }
[data-testid$="Dropdown"] { background: var(--card) !important; border: 1px solid var(--borde) !important;
  border-radius: 8px !important; box-shadow: 0 8px 24px rgb(0 0 0 / .18) !important; }
[data-testid$="Dropdown"] [role="listbox"] { background: var(--card) !important; }
[data-testid$="Dropdown"] [role="option"] { color: var(--texto2) !important; background: transparent !important; }
[data-testid$="Dropdown"] [role="option"][data-focused="true"],
[data-testid$="Dropdown"] [role="option"]:hover { background: var(--sutil) !important; color: var(--texto) !important; }
[data-testid$="Dropdown"] [role="option"][aria-selected="true"] { color: var(--acento) !important; font-weight: 600; }
[data-testid="stWidgetLabel"] p { font-size: .74rem !important; font-weight: 600; color: var(--tenue) !important;
  text-transform: uppercase; letter-spacing: .04em; }

/* Encabezado institucional */
.st-key-hero { position: relative; background: var(--banda); padding: 22px 0 26px 0 !important; margin-bottom: 28px;
  box-shadow: 0 0 0 100vmax var(--banda); clip-path: inset(-100vmax -100vmax 0 -100vmax); flex-wrap: nowrap !important; }
.st-key-hero::after { content: ""; position: absolute; left: -100vmax; right: -100vmax; bottom: 0; height: 4px;
  background: var(--dorado); }
.st-key-hero > .stElementContainer { flex: 1 1 auto; min-width: 0; }
.hero .marca { display: flex; align-items: center; gap: 12px; margin-bottom: 18px; }
.hero .marca svg { flex-shrink: 0; }
.hero .marca .sep { width: 1px; align-self: stretch; background: rgb(255 255 255 / .45); }
.hero .marca .gob { font-size: 2.4rem; color: #fff; line-height: 1; white-space: nowrap; font-weight: 800; }
.hero h1 { font-size: 2.3rem !important; font-weight: 700 !important; color: #fff !important; margin: 4px 0 0 0;
  padding: 0 !important; line-height: 1.2; }
.hero .gerencia { margin: 6px 0 0 0; font-size: 1.35rem; font-weight: 600; color: rgb(255 255 255 / .95); }
.hero .subgerencia { margin: 4px 0 0 0; font-size: 1.1rem; font-weight: 700; color: var(--dorado); }
.hero .fecha { margin: 14px 0 8px 0; font-size: .82rem; color: rgb(255 255 255 / .75); }
.st-key-controles { flex: 0 0 auto; align-items: flex-end; }
.st-key-controles [data-testid="stCheckbox"] p, .st-key-controles [data-testid="stIconMaterial"] { color: #fff !important; }
.st-key-controles [data-testid="stCheckbox"] label > div:not([data-testid]) { background: rgb(255 255 255 / .3) !important; }
.st-key-controles [data-testid="stCheckbox"][data-selected="true"] label > div:not([data-testid]) {
  background: var(--dorado) !important; }

/* Ficha del proveedor */
.ficha { display: flex; align-items: center; gap: 16px; padding: 18px 22px; border-left: 5px solid var(--acento) !important; }
.ficha .ico { width: 54px; height: 54px; border-radius: 14px; display: grid; place-items: center; flex-shrink: 0;
  background: rgb(var(--acento-rgb) / .12); color: var(--acento); }
.ficha .t { font-size: .74rem; font-weight: 600; color: var(--tenue); text-transform: uppercase; letter-spacing: .05em; }
.ficha b { display: block; font-size: 1.55rem; color: var(--texto); line-height: 1.2; }
.ficha span { font-size: .84rem; color: var(--texto3); }
.ficha .etq { margin-left: auto; display: flex; flex-wrap: wrap; gap: 6px; justify-content: flex-end; }
.etq-c { display: inline-flex; align-items: center; gap: 6px; font-size: .78rem; font-weight: 600; color: var(--texto2);
  border: 1px solid var(--borde); background: var(--sutil); border-radius: 999px; padding: 4px 12px; white-space: nowrap; }
.etq-c svg { color: var(--acento); }

/* Secciones e índice */
.seccion { display: flex; align-items: flex-start; gap: 12px; margin: 40px 0 16px 0; scroll-margin-top: 70px; }
.seccion h2 { font-size: 1.3rem !important; font-weight: 700 !important; margin: 0; padding: 0 !important; }
.seccion p { margin: 0; font-size: .84rem; color: var(--texto3); }
.indice { display: flex; flex-wrap: wrap; gap: 8px; margin: 18px 0 8px 0; }
.indice a { display: inline-flex; align-items: center; gap: 8px; text-decoration: none !important; font-size: .82rem;
  font-weight: 500; color: var(--texto2) !important; background: var(--card); border: 1px solid var(--borde);
  border-radius: 999px; padding: 6px 14px 6px 6px; transition: all .15s; }
.indice a:hover { border-color: var(--acento); color: var(--acento) !important; }
.indice a span, .seccion .paso { width: 22px; height: 22px; border-radius: 50%; display: grid; place-items: center;
  background: var(--acento); color: #fff; font-size: .72rem; font-weight: 700; flex-shrink: 0; }
.seccion .paso { width: 30px; height: 30px; font-size: .9rem; box-shadow: 0 0 0 2px var(--fondo), 0 0 0 3.5px var(--acento); }

/* Tarjetas */
.m-card, div[class*="st-key-card_"] { background: var(--card); border-radius: 12px; border: none !important;
  box-shadow: var(--sombra); }
div[class*="st-key-card_"] { padding: 0 20px 16px 20px !important; gap: .5rem; }
.card-h { margin: 0 -20px 8px -20px; padding: 16px 20px; border-bottom: 1px solid var(--linea); flex-wrap: wrap;
  display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; }
.card-h > div:first-child { flex: 1 1 180px; min-width: 0; }
.card-h h2 { font-size: 1rem !important; font-weight: 600 !important; margin: 0; padding: 0; color: var(--texto); }
.card-h p { font-size: .8rem; color: var(--tenue); margin: 2px 0 0 0; }
.card-h .extras { display: flex; flex-wrap: wrap; justify-content: flex-end; gap: 6px; }
.card-h .extra { font-size: .75rem; font-weight: 600; color: var(--acento); white-space: nowrap;
  background: rgb(var(--acento-rgb) / .1); border-radius: 999px; padding: 2px 10px; }
[data-testid="stPlotlyChart"] { background: transparent; }

/* KPIs */
.kpis { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 20px; margin: 20px 0; }
.kpi { padding: 18px; display: flex; gap: 14px; align-items: flex-start; }
.kpi > div:last-child { min-width: 0; flex: 1; }
.kpi .ico { width: 46px; height: 46px; border-radius: 12px; flex-shrink: 0; display: grid; place-items: center;
  background: var(--c); color: var(--ci, #fff); }
.kpi .l { font-size: .74rem; font-weight: 600; color: var(--tenue); text-transform: uppercase; letter-spacing: .04em; }
.kpi .v { font-size: 1.85rem; font-weight: 700; color: var(--texto); line-height: 1.15; margin-top: 2px; white-space: nowrap; }
.kpi .s { font-size: .8rem; color: var(--texto3); margin-top: 4px; }

/* Lectura rápida */
.hallazgos { display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; }
.hz { display: flex; gap: 12px; align-items: flex-start; padding: 16px; font-size: .9rem; color: var(--texto2);
  border: 1.5px solid var(--c) !important; border-left-width: 5px !important; line-height: 1.45; }
.hz .ico { width: 38px; height: 38px; border-radius: 50%; flex-shrink: 0; display: grid; place-items: center;
  color: var(--ci, #fff); background: var(--c); }
.hz b { color: var(--texto); font-weight: 700; }

/* Guía y leyenda */
.guia { display: flex; gap: 10px; align-items: flex-start; background: rgb(188 149 92 / .12);
  border-radius: 8px; padding: 10px 14px; font-size: .82rem; color: var(--texto2); margin: 0 0 6px 0; }
.guia svg { color: var(--oro); flex-shrink: 0; margin-top: 1px; }
.guia b { color: var(--texto); }
.leyenda { display: flex; flex-wrap: wrap; gap: 6px 14px; font-size: .78rem; color: var(--texto2); margin: 2px 0 4px 0; }
.leyenda span { display: inline-flex; align-items: center; gap: 6px; }
.leyenda i { width: 12px; height: 12px; border-radius: 3px; display: inline-block; }

/* Tablas */
.tabla-wrap { overflow-x: auto; max-width: 100%; }
.tabla-wrap.scroll { overflow-y: auto; }
.tabla { width: 100%; border-collapse: collapse; font-size: .86rem; }
.tabla thead th { font-size: .7rem; text-transform: uppercase; color: var(--tenue); font-weight: 600;
  background: var(--sutil); padding: 8px; text-align: left; border: none; white-space: nowrap; }
.tabla-wrap.scroll thead th { position: sticky; top: 0; z-index: 1; }
.tabla thead th:first-child { border-radius: 6px 0 0 6px; }
.tabla thead th:last-child { border-radius: 0 6px 6px 0; }
.tabla td { padding: 9px 8px; border: none; border-bottom: 1px solid var(--linea); color: var(--texto2); font-weight: 500; }
.tabla tr:last-child td { border-bottom: none; }
.tabla td.fuerte { color: var(--texto); }
.tabla .num { text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }
.tabla small { display: block; color: var(--tenue); font-size: .74rem; font-weight: 500; }
.tabla tr.total td { font-weight: 700; color: var(--texto); background: rgb(var(--acento-rgb) / .06);
  border-top: 2px solid rgb(var(--acento-rgb) / .25); }
.chip { display: inline-flex; align-items: center; gap: 4px; font-size: .74rem; font-weight: 600; border-radius: 999px;
  padding: 1px 9px; white-space: nowrap; border: 1px solid var(--borde); color: var(--texto2); }
.chip.sube { color: var(--ok); border-color: rgb(62 201 114 / .5); background: rgb(62 201 114 / .1); }
.chip.baja { color: var(--alerta); border-color: rgb(230 57 57 / .45); background: rgb(230 57 57 / .08); }
.lugar { display: inline-grid; place-items: center; min-width: 28px; height: 22px; border-radius: 999px; padding: 0 6px;
  font-size: .72rem; font-weight: 700; background: var(--sutil); color: var(--texto2); border: 1px solid var(--borde); }
.lugar.l1 { background: #F6E3A6; color: #6b4f00; border-color: #D4A72C; }
.lugar.l2 { background: #E5E8EC; color: #3f4650; border-color: #A9B1BA; }
.lugar.l3 { background: #F1D3B8; color: #6b3a10; border-color: #B87333; }
.barrita { height: 6px; border-radius: 999px; background: var(--linea); margin-top: 4px; overflow: hidden; }
.barrita i { display: block; height: 100%; border-radius: 999px; background: var(--acento); }

[data-testid="stButtonGroup"] button { background: var(--card) !important; border-color: var(--borde) !important;
  color: var(--texto2) !important; }
[data-testid="stButtonGroup"] button[aria-checked="true"], [data-testid="stButtonGroup"] button[aria-pressed="true"],
[data-testid="stButtonGroup"] button[data-selected="true"] {
  background: rgb(var(--acento-rgb) / .12) !important; border-color: var(--acento) !important; color: var(--acento) !important; }
[data-testid="stButtonGroup"] button * { color: inherit !important; }
[data-testid="stDownloadButton"] button { background: var(--acento) !important; border: none !important;
  color: #fff !important; border-radius: 8px !important; font-weight: 600; }
[data-testid="stDownloadButton"] button * { color: #fff !important; }
/* Buscador (el mismo de app_mosaic): filtra su listado o tabla y despliega sugerencias por sección */
.buscador { position: relative; display: flex; align-items: center; gap: 8px; margin: 12px 18px 4px 18px;
  padding: 7px 10px; background: var(--sutil); border: 1px solid var(--borde); border-radius: 8px; color: var(--tenue); }
.buscador:focus-within { border-color: var(--acento); box-shadow: 0 0 0 3px rgb(var(--acento-rgb) / .12); }
.buscador > svg { flex-shrink: 0; }
.buscador input { flex: 1; min-width: 0; border: none; outline: none; background: transparent; font-size: .92rem;
  color: var(--texto); caret-color: var(--acento); font-family: inherit; padding: 0; }
.buscador input::placeholder { color: var(--tenue); opacity: 1; }
.buscador input::-webkit-search-cancel-button { cursor: pointer; }
.buscador .cuenta { font-size: .78rem; white-space: nowrap; }
.tabla-busca .buscador { margin: 0 0 10px 0; }
/* Espacio bajo la tabla: el bloque de Streamlit trae margen negativo y lo que sigue se le encimaba */
.tabla-busca { padding-bottom: 18px; }
.tabla tr.vacio td { color: var(--tenue); font-style: italic; text-align: center; }
.tabla tr[hidden] { display: none; }
.buscador .sugerencias { position: absolute; top: calc(100% + 6px); left: 0; right: 0; z-index: 20; list-style: none;
  margin: 0; padding: 6px; max-height: 340px; overflow-y: auto; background: var(--card); border: 1px solid var(--borde);
  border-radius: 10px; box-shadow: 0 12px 32px rgb(0 0 0 / .16); outline: none; }
.buscador .sugerencias::-webkit-scrollbar { width: 6px; }
.buscador .sugerencias::-webkit-scrollbar-thumb { background: var(--borde); border-radius: 999px; }
.buscador .sugerencias li { display: flex; align-items: center; gap: 8px; margin: 0; padding: 6px 8px; border-radius: 6px;
  font-size: .85rem; color: var(--texto); }
.buscador .sugerencias[hidden], .buscador .sugerencias li[hidden] { display: none; }
.buscador .sugerencias li.grupo { position: sticky; top: -6px; z-index: 1; margin-top: 6px; padding: 9px 8px 5px;
  background: var(--card); border-top: 1px solid var(--linea); border-radius: 0; font-size: .68rem; font-weight: 700;
  color: var(--tenue); text-transform: uppercase; letter-spacing: .06em; cursor: default; }
.buscador .sugerencias li.grupo.primero { margin-top: 0; border-top: none; }
.buscador .sugerencias li.grupo svg { color: var(--acento); flex-shrink: 0; }
.buscador .sugerencias li.grupo b { flex: 1; font-weight: 700; }
.buscador .sugerencias li.grupo em { font-style: normal; font-weight: 600; text-transform: none; letter-spacing: 0;
  color: var(--acento); background: rgb(var(--acento-rgb) / .1); border-radius: 999px; padding: 1px 8px; }
.buscador .sugerencias li.op { padding-left: 30px; cursor: pointer; }
.buscador .sugerencias li.op span { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.buscador .sugerencias li.op small { font-size: .72rem; font-weight: 500; color: var(--tenue); white-space: nowrap; }
.buscador .sugerencias li.op:hover, .buscador .sugerencias li.op.activa { background: rgb(var(--acento-rgb) / .1); }
.buscador .sugerencias li.op.activa span { color: var(--acento); }
.buscador .sugerencias mark { background: rgb(var(--acento-rgb) / .18); color: inherit; font-weight: 600;
  border-radius: 3px; padding: 0 1px; }
.buscador .sugerencias li.mas { gap: 6px; padding: 2px 8px 6px 30px; }
.buscador .sugerencias li.mas span { font-size: .76rem; font-weight: 600; color: var(--acento); cursor: pointer;
  padding: 3px 10px; border-radius: 999px; border: 1px solid rgb(var(--acento-rgb) / .35); }
.buscador .sugerencias li.mas span:hover { background: rgb(var(--acento-rgb) / .1); }
.buscador .sugerencias li.mas span[hidden] { display: none; }
.buscador .sugerencias li.mas span[data-acc="menos"] { color: var(--tenue); border-color: var(--borde); }
.buscador .sugerencias li.pie-sug { position: sticky; bottom: -6px; z-index: 1; gap: 14px; margin: 6px -6px -6px;
  padding: 8px 14px; background: var(--sutil); border-top: 1px solid var(--linea); border-radius: 0 0 10px 10px;
  font-size: .72rem; color: var(--tenue); cursor: default; }
.buscador .sugerencias kbd { font-family: inherit; font-size: .68rem; font-weight: 600; color: var(--texto2);
  background: var(--card); border: 1px solid var(--borde); border-bottom-width: 2px; border-radius: 4px;
  padding: 0 5px; margin-right: 3px; }
/* La tarjeta y el contenedor de la tabla no recortan la lista de sugerencias */
div[class*="st-key-card_"], div[class*="st-key-card_"] [data-testid="stMarkdownContainer"] { overflow: visible !important; }
/* El script del buscador va en su propio st.html, sin contenido visible */
.stElementContainer:has(> [data-testid="stHtml"] > script:only-child) { display: none; }
.buscando tfoot { display: none; }
.dif-pos { color: var(--ok) !important; font-weight: 600; }
.dif-neg { color: var(--alerta) !important; font-weight: 600; }
.pie { text-align: center; margin-top: 40px; font-size: .75rem; color: var(--tenue); }

@media (max-width: 1100px) {
  .kpis { grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; }
  .hallazgos { grid-template-columns: repeat(2, 1fr); }
}
@media (max-width: 900px) {
  .hero h1 { font-size: 1.9rem !important; }
  .hero .marca .gob { font-size: 1.8rem; }
  .ficha { flex-wrap: wrap; }
  .ficha .etq { margin-left: 0; justify-content: flex-start; }
}
@media (max-width: 640px) {
  .block-container { padding-left: 1rem !important; padding-right: 1rem !important; }
  .st-key-hero { padding: 12px 0 20px 0 !important; flex-wrap: wrap !important; row-gap: 6px; }
  .hero h1 { font-size: 1.6rem !important; }
  .hero .marca .gob { font-size: 1.15rem; white-space: normal; }
  .kpis, .hallazgos { grid-template-columns: minmax(0, 1fr); }
  .kpi .v { font-size: 1.5rem; }
}
"""
md(f"<style>{VARIABLES}{CSS}</style>")


# ──────────────────────────────────────────────────────────────
# DATOS
# ──────────────────────────────────────────────────────────────
MX = ZoneInfo("America/Mexico_City")
REFRESCO_MIN = 30   # cada cuántos minutos se vuelve a bajar el Excel de OneDrive


def link_datos() -> str:
    try:
        return str(st.secrets.get("datos", {}).get("link", "")).strip()
    except Exception:  # noqa: BLE001  (no existe secrets.toml)
        return ""


def url_descarga(link: str) -> str:
    partes = urlsplit(link)
    query = [(k, v) for k, v in parse_qsl(partes.query) if k != "download"] + [("download", "1")]
    return urlunsplit(partes._replace(query=urlencode(query)))


@st.cache_data(max_entries=2, show_spinner="Descargando la base de datos de OneDrive…")
def descargar(link: str, bloque: int):
    """`bloque` cambia cada REFRESCO_MIN minutos, así el Excel se vuelve a bajar solo."""
    for intento in range(3):   # la red a veces corta la primera conexión
        try:
            r = requests.get(url_descarga(link), headers={"User-Agent": "Mozilla/5.0"}, timeout=90,
                             allow_redirects=True)
            r.raise_for_status()
            break
        except requests.RequestException:
            if intento == 2:
                raise
            time.sleep(2)
    if not r.content.startswith(b"PK"):
        raise ValueError("OneDrive no devolvió un Excel: revisa que el vínculo permita ver el archivo.")
    try:
        fecha = parsedate_to_datetime(r.headers["Last-Modified"]).astimezone(MX).replace(tzinfo=None)
    except Exception:  # noqa: BLE001
        fecha = datetime.now(MX).replace(tzinfo=None)
    return r.content, fecha


@st.cache_data(max_entries=2, show_spinner="Leyendo la base de datos…")
def cargar(contenido: bytes):
    hojas = {}
    for h in ("Compras", "Ventas"):
        d = pd.read_excel(io.BytesIO(contenido), sheet_name=h).rename(columns={
            "IMPORTE SURTIDO (COSTO)": "IMPORTE", "IMPORTE VENTA": "IMPORTE",
            "PIEZAS SURTIDAS": "PIEZAS", "PIEZAS VENDIDAS": "PIEZAS"})
        d["AÑO"] = d["AÑO"].astype(int)
        d["NUM MES"] = d["NUM MES"].astype(int)
        d["CLAVE ARTICULO"] = d["CLAVE ARTICULO"].astype(str)
        hojas[h] = d
    # Pedido vs. surtido con cada surtido acomodado en el mes de su pedido (hoja opcional)
    try:
        pv = pd.read_excel(io.BytesIO(contenido), sheet_name="Pedido vs surtido")
        pv["AÑO"] = pv["AÑO"].astype(int)
        pv["NUM MES"] = pv["NUM MES"].astype(int)
        pv = pv.rename(columns={"IMPORTE SURTIDO": "IMPORTE"})
    except ValueError:
        pv = None
    return hojas["Compras"], hojas["Ventas"], pv


LINK = link_datos()
if LINK:
    try:
        CONTENIDO, CORTE = descargar(LINK, int(time.time() // (REFRESCO_MIN * 60)))
    except Exception as e:  # noqa: BLE001
        st.error(f"No pude descargar la base de datos de OneDrive: {e}")
        st.stop()
elif BASE.exists():
    CONTENIDO, CORTE = BASE.read_bytes(), datetime.fromtimestamp(BASE.stat().st_mtime)
else:
    st.error("Falta la base de datos: pon el vínculo de OneDrive en los secrets ([datos] link) o deja "
             f"«{BASE.name}» junto a app.py.")
    st.stop()
compras, ventas, por_ped = cargar(CONTENIDO)
ANIOS = sorted(set(compras["AÑO"]) | set(ventas["AÑO"]))
UOS = sorted(set(compras["UNIDAD OPERATIVA"]) | set(ventas["UNIDAD OPERATIVA"]))
PRODUCTOS = sorted(set(compras["PRODUCTO"]) | set(ventas["PRODUCTO"]))
ULTIMO = max(ANIOS)
# Meses con información del último año (el mes en curso va incompleto)
MESES_ULT = sorted(set(ventas.loc[ventas["AÑO"] == ULTIMO, "NUM MES"]) | set(compras.loc[compras["AÑO"] == ULTIMO, "NUM MES"]))


# ──────────────────────────────────────────────────────────────
# FORMATO Y COMPONENTES
# ──────────────────────────────────────────────────────────────
def dinero(x) -> str:
    return "–" if pd.isna(x) else f"{'-' if x < 0 else ''}${abs(x):,.2f}"


def dinero_corto(x) -> str:
    if pd.isna(x):
        return "–"
    a = abs(x)
    if a >= 1e9:
        return f"${x / 1e9:,.2f} mil M"
    if a >= 1e6:
        return f"${x / 1e6:,.1f} M"
    if a >= 1e3:
        return f"${x / 1e3:,.0f} mil"
    return f"${x:,.0f}"


def pct_txt(p, dec=1) -> str:
    return "–" if p is None or pd.isna(p) else f"{p * 100:,.{dec}f}%"


def variacion(actual, anterior):
    return None if not anterior else actual / anterior - 1


def chip_var(p) -> str:
    if p is None or pd.isna(p):
        return '<span class="chip">sin año previo</span>'
    clase, flecha = ("sube", "▲") if p >= 0 else ("baja", "▼")
    return f'<span class="chip {clase}">{flecha} {abs(p) * 100:,.1f}%</span>'


def dif_html(x) -> str:
    """Diferencia en pesos: verde si es positiva, rojo si es negativa."""
    clase = "dif-pos" if x > 0 else "dif-neg" if x < 0 else ""
    return f'<span class="{clase}">{dinero(x)}</span>'


def alfa(color, a):
    c = color.lstrip("#")
    return f"rgba({int(c[0:2], 16)},{int(c[2:4], 16)},{int(c[4:6], 16)},{a})"


def titulo_uo(uo) -> str:
    return str(uo).title().replace("(", "(").replace(" De ", " de ")


@contextmanager
def tarjeta(titulo, clave, sub="", extra=""):
    extras = [extra] if isinstance(extra, str) else extra
    chips = "".join(f"<span class=extra>{e}</span>" for e in extras if e)
    with st.container(border=True, key=f"card_{clave}"):
        md(f'<div class="card-h"><div><h2>{escape(titulo)}</h2>{f"<p>{sub}</p>" if sub else ""}</div>'
           f'{f"<div class=extras>{chips}</div>" if chips else ""}</div>')
        yield


def guia(texto, destino=st):
    md(f'<div class="guia">{svg("idea", 16)}<span>{texto}</span></div>', destino)


def leyenda(items):
    md('<div class="leyenda">' + "".join(f'<span><i style="background:{c}"></i>{t}</span>' for t, c in items)
       + "</div>")


def kpi_html(etiqueta, valor, sub, icono, color):
    return (f'<div class="m-card kpi" style="--c:{color};--ci:{P627 if color in CLAROS else "#fff"}">'
            f'<div class="ico">{svg(icono, 24)}</div><div><div class="l">{etiqueta}</div>'
            f'<div class="v">{valor}</div><div class="s">{sub}</div></div></div>')


def lectura_rapida(hallazgos):
    md('<div class="hallazgos">' + "".join(
        f'<div class="m-card hz" style="--c:{c};--ci:{P627 if c in CLAROS else "#fff"}"><div class="ico">{svg(i, 18)}'
        f'</div><div>{t}</div></div>' for c, i, t in hallazgos) + "</div>")


def tabla(encabezados, filas, numericas=(), alto=None, total=None, buscar=None, busca_extra=None, sugerencias=None):
    """buscar: texto de ayuda del buscador que filtra los renglones mientras se escribe (sin él, no hay buscador).
    busca_extra: por renglón, texto que no se ve pero también se busca. sugerencias: {sección: (Serie, unidad)}.
    El renglón de total va en el pie de la tabla: no se filtra y se oculta mientras se busca."""
    th = "".join(f'<th class="{"num" if i in numericas else ""}">{h}</th>' for i, h in enumerate(encabezados))
    celdas = lambda fila: "".join(f'<td class="{"num" if i in numericas else ""} {"fuerte" if i == 0 else ""}">{v}</td>'
                                  for i, v in enumerate(fila))
    extra = busca_extra or [""] * len(filas)
    tr = "".join("<tr" + (f' data-busca="{escape(x)}"' if x else "") + ">" + celdas(f) + "</tr>"
                 for f, x in zip(filas, extra))
    if buscar:
        tr += f'<tr class="vacio" hidden><td colspan="{len(encabezados)}">Sin coincidencias.</td></tr>'
    pie = f'<tfoot><tr class="total">{celdas(total)}</tr></tfoot>' if total else ""
    marco = f' scroll" style="max-height:{alto}px' if alto else ""
    html = (f'<div class="tabla-wrap{marco}"><table class="tabla"><thead><tr>{th}</tr></thead>'
            f'<tbody>{tr}</tbody>{pie}</table></div>')
    md(f'<div class="buscable tabla-busca" data-total="{len(filas):,}">{buscador(buscar, sugerencias)}{html}</div>'
       if buscar else html)


# Buscador del dashboard base (app_mosaic.py): filtra los renglones mientras se escribe (sin acentos ni mayúsculas;
# cada palabra en cualquier orden) y, al enfocarlo, despliega sugerencias por sección (Proveedor, Producto, Marca…)
# que se eligen con el ratón o con las flechas y Enter. st.markdown no ejecuta JavaScript: el contenido va con
# st.markdown y solo el script con st.html, una vez al final de la página. El script escucha en todo el documento,
# sirve para cualquier elemento .buscable (listados y tablas) y cada ejecución quita los escuchas de la anterior.
# Dentro no puede ir el signo «menor que» (st.html descarta el bloque si lo encuentra): las comparaciones van al revés.
BUSCADOR_JS = r"""<script>
{
  (window.__buscadorEscuchas || []).forEach(([tipo, f]) => document.removeEventListener(tipo, f));
  window.__buscadorEscuchas = [];
  const escuchar = (tipo, f) => { document.addEventListener(tipo, f); window.__buscadorEscuchas.push([tipo, f]); };
  const norm = t => t.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().trim();
  const entrada = e => e.target.closest && e.target.closest(".buscador input");
  // Resalta con «mark» las palabras escritas dentro del texto original (con acentos y mayúsculas intactos)
  const marcar = (el, texto, palabras) => {
    let base = "";
    const pos = [], si = new Array(texto.length).fill(false);
    for (let i = 0; texto.length > i; i++) {
      const c = texto[i].normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
      base += c;
      for (let k = 0; c.length > k; k++) pos.push(i);
    }
    palabras.forEach(p => {
      for (let j = base.indexOf(p); j >= 0; j = base.indexOf(p, j + 1))
        for (let k = j; j + p.length > k; k++) si[pos[k]] = true;
    });
    el.textContent = "";
    for (let i = 0; texto.length > i;) {
      let j = i;
      while (texto.length > j && si[j] === si[i]) j++;
      const trozo = document.createTextNode(texto.slice(i, j));
      if (si[i]) { const m = document.createElement("mark"); m.appendChild(trozo); el.appendChild(m); }
      else el.appendChild(trozo);
      i = j;
    }
  };
  // Sugerencias por sección: sin texto se ven las primeras 3 de cada una; al escribir, hasta 4 de las que contienen
  // todas las palabras. «Mostrar más» suma 10 opciones a su sección.
  const PASO = 10;
  const sugerir = caja => {
    const lista = caja.parentElement.querySelector(".sugerencias");
    if (!lista) return;
    const extra = lista.__extra = lista.__extra || {};
    const q = norm(caja.value), palabras = q.split(/\s+/).filter(Boolean), base = q ? 4 : 3;
    let total = 0, cab = null, vistos = 0, hallados = 0, primero = true, tope = base;
    const cerrar = () => {
      if (!cab) return;
      cab.hidden = !vistos;
      cab.classList.toggle("primero", primero && vistos > 0);
      if (vistos) primero = false;
      cab.querySelector("em").textContent = hallados > vistos ? vistos + " de " + hallados.toLocaleString("es-MX")
                                                              : hallados;
    };
    lista.querySelectorAll("li").forEach(li => {
      if (li.classList.contains("grupo")) {
        cerrar(); cab = li; vistos = hallados = 0; tope = base + (extra[li.dataset.g] || 0); return;
      }
      if (li.classList.contains("mas")) {
        const quedan = hallados - vistos, mas = li.querySelector("[data-acc=mas]"), menos = li.querySelector("[data-acc=menos]");
        mas.hidden = !quedan;
        mas.textContent = "Mostrar " + Math.min(PASO, quedan).toLocaleString("es-MX") + " más";
        menos.hidden = !(extra[cab.dataset.g] && vistos > base);
        li.hidden = mas.hidden && menos.hidden;
        return;
      }
      if (!li.classList.contains("op")) return;
      li.classList.remove("activa");
      const v = norm(li.dataset.v), ok = !q || (v !== q && palabras.every(p => v.includes(p)));
      const ver = ok && tope > vistos;
      hallados += ok;
      vistos += ver;
      total += ver;
      li.hidden = !ver;
      if (ver) marcar(li.querySelector("span"), li.dataset.v, palabras);
    });
    cerrar();
    lista.hidden = total === 0;
    const prim = q && lista.querySelector("li.op:not([hidden])");
    if (prim) prim.classList.add("activa");
  };
  const elegir = (caja, li) => {
    caja.value = li.dataset.v;
    caja.dispatchEvent(new Event("input", {bubbles: true}));
    caja.parentElement.querySelector(".sugerencias").hidden = true;
  };
  escuchar("focusin", e => {
    const caja = entrada(e), lista = caja && caja.parentElement.querySelector(".sugerencias");
    if (!lista || e.relatedTarget === lista) return;
    lista.__extra = {};
    sugerir(caja);
  });
  // Se cierra solo si el foco sale del buscador (campo o lista)
  escuchar("focusout", e => {
    const caja_b = e.target.closest && e.target.closest(".buscador"), lista = caja_b && caja_b.querySelector(".sugerencias");
    if (!lista || (e.relatedTarget && caja_b.contains(e.relatedTarget))) return;
    lista.hidden = true;
  });
  escuchar("mouseup", e => {
    const lista = e.target.closest && e.target.closest(".sugerencias");
    if (lista && document.activeElement === lista)
      lista.closest(".buscador").querySelector("input").focus({preventScroll: true});
  });
  // mousedown y no click: asi el campo no pierde el foco antes de elegir
  escuchar("mousedown", e => {
    const li = e.target.closest && e.target.closest(".sugerencias li");
    if (!li) return;
    e.preventDefault();
    const caja = li.closest(".buscador").querySelector("input"), acc = e.target.closest("[data-acc]");
    if (li.classList.contains("op")) elegir(caja, li);
    else if (acc) {
      let cab = li.previousElementSibling;
      while (cab && !cab.classList.contains("grupo")) cab = cab.previousElementSibling;
      const extra = li.parentElement.__extra = li.parentElement.__extra || {}, g = cab.dataset.g;
      extra[g] = acc.dataset.acc === "mas" ? (extra[g] || 0) + PASO : 0;
      sugerir(caja);
      if (acc.dataset.acc === "menos") cab.scrollIntoView({block: "nearest"});
    }
  });
  // Tabla agrupada por proveedor: clic en el proveedor oculta o muestra sus artículos; el botón, los de todos
  const plegar = (fila, cerrar) => {
    fila.classList.toggle("cerrado", cerrar);
    for (let r = fila.nextElementSibling; r && !r.classList.contains("prov-fila"); r = r.nextElementSibling)
      if (r.classList.contains("art-fila")) r.classList.toggle("plegado", cerrar);
  };
  escuchar("click", e => {
    const t = e.target.closest && e.target.closest(".tabla.agrupada tr.prov-fila, .plegar-todos");
    if (!t) return;
    if (t.classList.contains("prov-fila")) { plegar(t, !t.classList.contains("cerrado")); return; }
    const cerrar = t.dataset.estado !== "cerrado";
    t.closest(".buscable").querySelectorAll("tr.prov-fila").forEach(f => plegar(f, cerrar));
    t.dataset.estado = cerrar ? "cerrado" : "";
    t.textContent = cerrar ? "Mostrar todos los artículos" : "Ocultar todos los artículos";
  });
  escuchar("keydown", e => {
    const caja = entrada(e), lista = caja && caja.parentElement.querySelector(".sugerencias");
    if (caja && e.key === "Escape" && (!lista || lista.hidden) && caja.value) {
      caja.value = "";
      caja.dispatchEvent(new Event("input", {bubbles: true}));
      return;
    }
    if (!lista || lista.hidden) return;
    const vis = Array.from(lista.querySelectorAll("li.op:not([hidden])"));
    let i = vis.findIndex(li => li.classList.contains("activa"));
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      if (i >= 0) vis[i].classList.remove("activa");
      i = (i + (e.key === "ArrowDown" ? 1 : vis.length - 1 + (0 > i ? 1 : 0))) % vis.length;
      vis[i].classList.add("activa");
      vis[i].scrollIntoView({block: "nearest"});
    } else if (e.key === "Enter" && vis.length) {
      e.preventDefault();
      elegir(caja, vis[Math.max(i, 0)]);
    } else if (e.key === "Escape") {
      lista.hidden = true;
    }
  });
  escuchar("input", e => {
    const caja = entrada(e);
    if (!caja) return;
    if (e.isTrusted) sugerir(caja);
    const caja_b = caja.closest(".buscable"), q = norm(caja.value), palabras = q.split(/\s+/).filter(Boolean);
    caja_b.classList.toggle("buscando", !!q);
    let n = 0;
    caja_b.querySelectorAll(".nombres li:not(.vacio), tbody tr:not(.vacio)").forEach(r => {
      // Texto visible del renglón más el texto oculto data-busca; cada palabra debe aparecer en algún lado
      const texto = norm(r.textContent + " " + (r.dataset.busca || ""));
      const ok = palabras.every(p => texto.includes(p));
      r.hidden = !ok || (!q && r.dataset.extra !== undefined);
      // Los encabezados de proveedor (tabla agrupada) se muestran, pero no cuentan como resultado
      n += ok && !r.classList.contains("prov-fila");
    });
    caja_b.querySelector(".vacio").hidden = n > 0;
    caja_b.querySelector(".buscador .cuenta").textContent = q ? n.toLocaleString("es-MX") + " de " + caja_b.dataset.total : "";
  });
}
</script>"""

ICONO_GRUPO = {"Unidad operativa": "mapa", "Producto": "caja", "Artículo": "caja", "Mes": "calendario"}
PIE_SUGERENCIAS = ('<li class="pie-sug"><span><kbd>↑</kbd><kbd>↓</kbd> moverse</span><span><kbd>Enter</kbd> elegir'
                   '</span><span><kbd>Esc</kbd> cerrar</span></li>')


def buscador(texto, sugerencias=None):
    """Campo de búsqueda con lupa y contador. sugerencias: {sección: Serie valor -> cifra} o
    {sección: (Serie, unidad)}; se despliegan por sección al enfocar el campo y al elegir una se filtra con ella."""
    grupos = []
    for g, valores in (sugerencias or {}).items():
        serie, unidad = valores if isinstance(valores, tuple) else (valores, "art.")
        if not len(serie):
            continue
        grupos.append(
            f'<li class="grupo" data-g="{escape(g)}" hidden>{svg(ICONO_GRUPO.get(g, "buscar"), 14)}<b>{escape(g)}</b>'
            f'<em></em></li>'
            + "".join(f'<li class="op" data-v="{escape(str(v))}" hidden><span>{escape(str(v))}</span>'
                      f'<small>{n:,} {unidad}</small></li>' for v, n in serie.items() if pd.notna(v))
            + '<li class="mas" hidden><span data-acc="mas">Mostrar más</span>'
              '<span data-acc="menos" hidden>Mostrar menos</span></li>')
    lista = "".join(grupos)
    return (f'<label class="buscador">{svg("buscar", 16)}<input type="search" placeholder="{escape(texto)}"'
            f' autocomplete="off"><span class="cuenta"></span>'
            f'{f"<ul class=sugerencias tabindex=-1 hidden>{lista}{PIE_SUGERENCIAS}</ul>" if lista else ""}</label>')


def estilo(fig, alto=380, leyenda_=False):
    fig.update_layout(
        height=alto, margin=dict(l=8, r=24, t=20, b=8),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, sans-serif", color=T["texto3"], size=12),
        showlegend=leyenda_,
        legend=dict(orientation="h", y=-0.14, x=0.5, xanchor="center", title=None, font=dict(color=T["texto2"])),
        hoverlabel=dict(bgcolor=T["card"], bordercolor=T["borde"], font_size=12, font_family="Inter, sans-serif",
                        font_color=T["texto"]),
        bargap=0.3, barcornerradius=4,
    )
    fig.update_xaxes(gridcolor=T["linea"], zeroline=False, title=None, showline=False, automargin=True,
                     tickfont=dict(color=T["texto3"]))
    fig.update_yaxes(gridcolor=T["linea"], zeroline=False, title=None, showline=False, automargin=True,
                     tickfont=dict(color=T["texto3"]))
    return fig


def mostrar(fig, clave):
    st.plotly_chart(fig, width="stretch", theme=None, key=clave, config={"displayModeBar": False})


_secciones = []


def seccion(titulo, sub, ancla):
    _secciones.append((ancla, titulo))
    md(f'<div class="seccion" id="{ancla}"><span class="paso">{len(_secciones)}</span><div><h2>{titulo}</h2>'
       f'<p>{sub}</p></div></div>')


def indice(items):
    md('<nav class="indice">' + "".join(f'<a href="#{k}"><span>{i}</span>{v}</a>'
                                        for i, (k, v) in enumerate(items, start=1)) + "</nav>")


# ──────────────────────────────────────────────────────────────
# ENCABEZADO
# ──────────────────────────────────────────────────────────────
MES_LARGO = [m.lower() for m in MESES]
with st.container(key="hero", horizontal=True, vertical_alignment="top", gap="medium"):
    md(f'<div class="hero"><div class="marca">{LOGO}<span class="sep"></span>'
       f'<div class="gob">Alimentación para el Bienestar</div></div>'
       f'<h1>Compras y ventas · {PROVEEDOR}</h1>'
       f'<div class="gerencia">Programa de Abasto Rural {ANIOS[0]}–{ULTIMO} · Dirección Comercial</div>'
       f'<div class="subgerencia">Subgerencia de Abarrotes</div>'
       f'<div class="fecha">Información al {CORTE.day} de {MES_LARGO[CORTE.month - 1]} de {CORTE.year} · '
       f'cubos de compras y ventas de DICONSA</div></div>')
    with st.container(key="controles", width="content", gap="small"):
        st.toggle(":material/dark_mode: Modo oscuro", key="oscuro")

md(f'<div class="m-card ficha"><div class="ico">{svg("proveedor", 28)}</div><div><div class="t">Proveedor</div>'
   f'<b>{escape(RAZON)}</b><span>CVE {CVE} · {compras["CLAVE ARTICULO"].nunique() if len(compras) else 0} artículos '
   f'comprados · {ventas["CLAVE ARTICULO"].nunique()} artículos vendidos</span></div><div class="etq">'
   f'<span class="etq-c">{svg("mapa", 14)}{ventas["UNIDAD OPERATIVA"].nunique()} unidades operativas</span>'
   f'<span class="etq-c">{svg("calendario", 14)}{ANIOS[0]} a {ULTIMO}</span></div></div>')

# Filtros: año, unidad operativa y producto
with st.container(border=True, key="card_filtros"):
    md('<div class="card-h" style="margin-bottom:0"><div><h2>Filtros</h2><p>Todo el tablero se ajusta a lo que '
       'elijas.</p></div></div>')
    f1, f2, f3 = st.columns([2, 2, 2], vertical_alignment="bottom")
    anio = f1.segmented_control("Año", ANIOS, default=ULTIMO, key="anio") or ULTIMO
    uo = f2.selectbox("Unidad operativa", ["Todas"] + UOS, key="uo", format_func=lambda u: u if u == "Todas" else titulo_uo(u))
    prod = f3.selectbox("Producto", ["Todos"] + PRODUCTOS, key="prod",
                        format_func=lambda p: p if p == "Todos" else str(p).capitalize())


def filtrar(d, con_uo=True):
    if con_uo and uo != "Todas":
        d = d[d["UNIDAD OPERATIVA"] == uo]
    if prod != "Todos":
        d = d[d["PRODUCTO"] == prod]
    return d


c_all, v_all = filtrar(compras), filtrar(ventas)
c_uo_all, v_uo_all = filtrar(compras, con_uo=False), filtrar(ventas, con_uo=False)
quien = "en todas las unidades operativas" if uo == "Todas" else f"en {titulo_uo(uo)}"


def por_mes(d, col="IMPORTE"):
    return d.groupby(["AÑO", "NUM MES"])[col].sum()


cm, vm = por_mes(c_all), por_mes(v_all)
meses_anio = MESES_ULT if anio == ULTIMO else list(range(1, 13))
# El último año va incompleto si le faltan meses o si el corte cae dentro de ese mismo año
parcial = anio == ULTIMO and (len(MESES_ULT) < 12 or CORTE.year == ULTIMO)


def total_anio(serie, a, meses=None):
    s = serie[serie.index.get_level_values(0) == a] if len(serie) else serie
    if meses is not None and len(s):
        s = s[s.index.get_level_values(1).isin(meses)]
    return float(s.sum()) if len(s) else 0.0


compra_a, venta_a = total_anio(cm, anio), total_anio(vm, anio)
# Contra el año anterior se comparan los mismos meses (el año en curso puede ir incompleto)
compra_p, venta_p = total_anio(cm, anio - 1, meses_anio), total_anio(vm, anio - 1, meses_anio)
piezas_a = float(v_all.loc[v_all["AÑO"] == anio, "PIEZAS"].sum())
piezas_p = float(v_all.loc[(v_all["AÑO"] == anio - 1) & v_all["NUM MES"].isin(meses_anio), "PIEZAS"].sum())
periodo = ((f"enero al {CORTE.day} de {MES_LARGO[CORTE.month - 1]}" if CORTE.year == ULTIMO
            else f"enero a {MESES[max(MESES_ULT) - 1].lower()}") if parcial else "año completo")
comp_txt = f"vs. {anio - 1} ({'mismos meses' if parcial else 'año completo'})"

md('<div class="kpis">'
   + kpi_html(f"Compras surtidas {anio}", dinero_corto(compra_a),
              f"{chip_var(variacion(compra_a, compra_p)) if anio - 1 in ANIOS else ''} {comp_txt if anio - 1 in ANIOS else periodo}",
              "compras", C_COMPRA)
   + kpi_html(f"Ventas {anio}", dinero_corto(venta_a),
              f"{chip_var(variacion(venta_a, venta_p)) if anio - 1 in ANIOS else ''} {comp_txt if anio - 1 in ANIOS else periodo}",
              "ventas", C_VENTA)
   + kpi_html(f"Piezas vendidas {anio}", f"{piezas_a:,.0f}",
              f"{chip_var(variacion(piezas_a, piezas_p)) if anio - 1 in ANIOS else ''} piezas totales surtidas a tiendas",
              "caja", T["azul"])
   + "</div>")

if parcial:
    guia(f"<b>{anio} va de {periodo}</b> (el último mes puede ir incompleto). Las comparaciones contra {anio - 1} "
         f"usan los mismos meses para que sean justas.")

indice([("mensual", "Compras y ventas por mes"), ("anual", "Comparativo anual"), ("uo", "Por unidad operativa"),
        ("pedido", "Pedido vs. surtido por unidad"), ("productos", "Productos y artículos"),
        ("base", "Base de datos")])

# Lectura rápida
v_mes_a = vm[vm.index.get_level_values(0) == anio] if len(vm) else vm
mejor_mes = MESES[v_mes_a.idxmax()[1] - 1] if len(v_mes_a) else "–"
v_uo_a = v_uo_all[v_uo_all["AÑO"] == anio].groupby("UNIDAD OPERATIVA")["IMPORTE"].sum().sort_values(ascending=False)
v_prod_a = v_all[v_all["AÑO"] == anio].groupby("PRODUCTO")["IMPORTE"].sum().sort_values(ascending=False)
hall = []
if len(v_mes_a):
    hall.append((C_VENTA, "calendario", f"<b>{mejor_mes}</b> fue el mes con más ventas en {anio}: "
                                        f"<b>{dinero_corto(v_mes_a.max())}</b> {quien}."))
if len(v_uo_a) and uo == "Todas":
    top3 = v_uo_a.head(3)
    hall.append((T["oro"], "mapa", f"<b>{titulo_uo(top3.index[0])}</b> es la unidad operativa que más vende "
                                   f"({pct_txt(top3.iloc[0] / v_uo_a.sum())} del total); las 3 primeras suman "
                                   f"<b>{pct_txt(top3.sum() / v_uo_a.sum())}</b>."))
elif len(v_uo_a) and uo in v_uo_a.index:
    lugar = list(v_uo_a.index).index(uo) + 1
    hall.append((T["oro"], "mapa", f"<b>{titulo_uo(uo)}</b> ocupa el lugar <b>{lugar} de {len(v_uo_a)}</b> en ventas "
                                   f"de {anio} ({pct_txt(v_uo_a[uo] / v_uo_a.sum())} del total)."))
if len(v_prod_a):
    hall.append((C_COMPRA, "estrella", f"<b>{str(v_prod_a.index[0]).capitalize()}</b> es el producto más vendido "
                                       f"({pct_txt(v_prod_a.iloc[0] / v_prod_a.sum())} de las ventas de {anio})."))
if hall:
    md("<div style='height:16px'></div>")
    lectura_rapida(hall)

# ──────────────────────────────────────────────────────────────
# 1. POR MES
# ──────────────────────────────────────────────────────────────
seccion("Compras y ventas por mes", f"Importe surtido (compras) e importe vendido de {PROVEEDOR} mes a mes, {quien}.",
        "mensual")
a, b = st.columns([3, 2], gap="medium")
with a:
    with tarjeta(f"Compras surtidas y ventas · {anio}", "mes_anio", "Barras: lo de cada mes. Línea gris: las "
                 f"compras surtidas del mismo mes de {anio - 1}." if anio - 1 in ANIOS else "Barras: lo de cada mes.",
                 extra=[f"Compras {dinero_corto(compra_a)}", f"Ventas {dinero_corto(venta_a)}"]):
        x = MES_CORTO
        fig = go.Figure()
        for nombre, serie, color in [("Compras surtidas", cm, C_COMPRA), ("Ventas", vm, C_VENTA)]:
            vals = [serie.get((anio, m), None) for m in range(1, 13)]
            fig.add_trace(go.Bar(x=x, y=vals, name=nombre, marker_color=color,
                                 customdata=[dinero(v) if v is not None else "sin dato" for v in vals],
                                 hovertemplate=f"<b>%{{x}} {anio}</b><br>{nombre}: %{{customdata}}<extra></extra>"))
        if anio - 1 in ANIOS:
            prev = [cm.get((anio - 1, m), None) for m in range(1, 13)]
            fig.add_trace(go.Scatter(x=x, y=prev, name=f"Compras surtidas {anio - 1}", mode="lines+markers",
                                     line=dict(color=T["tenue"], dash="dot", width=2), marker=dict(size=6),
                                     customdata=[dinero(v) if v is not None else "sin dato" for v in prev],
                                     hovertemplate=f"<b>%{{x}} {anio - 1}</b><br>Compras surtidas: %{{customdata}}<extra></extra>"))
        estilo(fig, 380, leyenda_=True)
        fig.update_layout(barmode="group", bargap=.25, bargroupgap=.08)
        fig.update_yaxes(tickprefix="$", tickformat="~s")
        mostrar(fig, "g_mes")
with b:
    with tarjeta("Detalle por mes", "mes_tabla", f"{anio} · {quien}."):
        filas = []
        for m in range(1, 13):
            c_, v_ = cm.get((anio, m), 0.0), vm.get((anio, m), 0.0)
            if not c_ and not v_ and m not in meses_anio:
                continue
            cp_ = cm.get((anio - 1, m), None)
            filas.append([MESES[m - 1], dinero(c_), dinero(v_),
                          chip_var(variacion(c_, cp_)) if anio - 1 in ANIOS else "–"])
        tabla(["Mes", "Compras surtidas", "Ventas", f"Compras vs {anio - 1}"], filas, numericas=(1, 2, 3), alto=380,
              buscar="Buscar mes…",
              total=["Total", dinero(compra_a), dinero(venta_a),
                     chip_var(variacion(compra_a, compra_p)) if anio - 1 in ANIOS else "–"])

with tarjeta(f"Tendencia de compras surtidas {ANIOS[0]}–{ULTIMO}", "tendencia", "Los meses seguidos: importe surtido "
             "de cada mes.",
             extra=f"{len(cm) + 0} meses con compras"):
    eje = [f"{MES_CORTO[m - 1]} {str(a_)[2:]}" for a_ in ANIOS for m in range(1, 13)
           if (a_ < ULTIMO or m <= max(MESES_ULT))]
    llaves = [(a_, m) for a_ in ANIOS for m in range(1, 13) if (a_ < ULTIMO or m <= max(MESES_ULT))]
    fig = go.Figure()
    for nombre, serie, color, relleno in [("Compras surtidas", cm, C_COMPRA, .12)]:
        vals = [serie.get(k, 0.0) for k in llaves]
        fig.add_trace(go.Scatter(x=eje, y=vals, name=nombre, mode="lines+markers", line=dict(color=color, width=2.5),
                                 marker=dict(size=5), fill="tozeroy", fillcolor=alfa(color, relleno),
                                 customdata=[dinero(v) for v in vals],
                                 hovertemplate="<b>%{x}</b><br>" + nombre + ": %{customdata}<extra></extra>"))
    estilo(fig, 340)
    fig.update_yaxes(tickprefix="$", tickformat="~s")
    fig.update_xaxes(tickangle=-45, tickfont=dict(size=10))
    mostrar(fig, "g_tend")

# ──────────────────────────────────────────────────────────────
# 2. ANUAL
# ──────────────────────────────────────────────────────────────
seccion("Comparativo anual", f"Cuánto se compró y cuánto se vendió cada año, {quien}.", "anual")
a, b = st.columns([3, 2], gap="medium")
tot = pd.DataFrame({"COMPRAS": [total_anio(cm, x) for x in ANIOS], "VENTAS": [total_anio(vm, x) for x in ANIOS],
                    "PIEZAS": [float(v_all.loc[v_all["AÑO"] == x, "PIEZAS"].sum()) for x in ANIOS]}, index=ANIOS)
with a:
    with tarjeta("Compras surtidas y ventas por año", "anual_g",
                 f"{ULTIMO} va de {periodo}." if parcial else "Años completos."):
        fig = go.Figure()
        for nombre, col, color in [("Compras surtidas", "COMPRAS", C_COMPRA), ("Ventas", "VENTAS", C_VENTA)]:
            fig.add_trace(go.Bar(x=[str(x) for x in ANIOS], y=tot[col], name=nombre, marker_color=color,
                                 text=[dinero_corto(v) for v in tot[col]], textposition="outside",
                                 textfont=dict(color=T["texto2"], size=12),
                                 customdata=[dinero(v) for v in tot[col]],
                                 hovertemplate="<b>%{x}</b><br>" + nombre + ": %{customdata}<extra></extra>"))
        estilo(fig, 340, leyenda_=True)
        fig.update_layout(barmode="group", bargap=.35)
        fig.update_yaxes(visible=False, range=[0, max(tot.max().max(), 1) * 1.18])
        fig.update_xaxes(type="category", tickfont=dict(size=13, color=T["texto2"]))
        mostrar(fig, "g_anual")
with b:
    with tarjeta("Resumen por año", "anual_t", "Crecimiento contra el año anterior."):
        filas = []
        for x in ANIOS:
            c_, v_ = tot.at[x, "COMPRAS"], tot.at[x, "VENTAS"]
            filas.append([f"{x}" + (f"<small>{periodo}</small>" if x == ULTIMO and parcial else ""),
                          dinero(c_) + (f"<small>{chip_var(variacion(c_, tot.at[x - 1, 'COMPRAS']))}</small>"
                                        if x - 1 in ANIOS else ""),
                          dinero(v_) + (f"<small>{chip_var(variacion(v_, tot.at[x - 1, 'VENTAS']))}</small>"
                                        if x - 1 in ANIOS else ""),
                          f"{tot.at[x, 'PIEZAS']:,.0f}"])
        tabla(["Año", "Compras surtidas", "Ventas", "Piezas vendidas"], filas, numericas=(1, 2, 3),
              total=["Total", dinero(tot.COMPRAS.sum()), dinero(tot.VENTAS.sum()), f"{tot.PIEZAS.sum():,.0f}"])
        if parcial:
            guia(f"El crecimiento de {ULTIMO} compara año contra año; {ULTIMO} aún no cierra.")

# ──────────────────────────────────────────────────────────────
# 3. POR UNIDAD OPERATIVA
# ──────────────────────────────────────────────────────────────
seccion("Por unidad operativa", f"Compras surtidas y ventas de {anio} en cada unidad operativa"
        + ("" if prod == "Todos" else f" · {str(prod).capitalize()}") + ".", "uo")
cu = c_uo_all[c_uo_all["AÑO"] == anio].groupby("UNIDAD OPERATIVA")["IMPORTE"].sum()
vu = v_uo_all[v_uo_all["AÑO"] == anio].groupby("UNIDAD OPERATIVA")["IMPORTE"].sum()
vu_p = v_uo_all[(v_uo_all["AÑO"] == anio - 1) & v_uo_all["NUM MES"].isin(meses_anio)].groupby("UNIDAD OPERATIVA")["IMPORTE"].sum()
uo_t = pd.DataFrame({"COMPRAS": cu, "VENTAS": vu}).fillna(0)
uo_t = uo_t.sort_values("VENTAS", ascending=False)
a, b = st.columns([2, 3], gap="medium")
with a:
    with tarjeta(f"Ventas y compras por unidad operativa · {anio}", "uo_g", "De la que más vende a la que menos.",
                 extra=f"{len(uo_t)} unidades"):
        etiquetas = [titulo_uo(u) for u in uo_t.index]
        colores_v = [C_VENTA if (uo == "Todas" or u == uo) else alfa(C_VENTA, .3) for u in uo_t.index]
        colores_c = [C_COMPRA if (uo == "Todas" or u == uo) else alfa(C_COMPRA, .3) for u in uo_t.index]
        fig = go.Figure()
        fig.add_trace(go.Bar(y=etiquetas, x=uo_t.VENTAS, name="Ventas", orientation="h", marker_color=colores_v,
                             customdata=[dinero(v) for v in uo_t.VENTAS],
                             hovertemplate="<b>%{y}</b><br>Ventas: %{customdata}<extra></extra>"))
        fig.add_trace(go.Bar(y=etiquetas, x=uo_t.COMPRAS, name="Compras surtidas", orientation="h",
                             marker_color=colores_c, customdata=[dinero(v) for v in uo_t.COMPRAS],
                             hovertemplate="<b>%{y}</b><br>Compras surtidas: %{customdata}<extra></extra>"))
        estilo(fig, max(420, 26 * len(uo_t) + 90), leyenda_=True)
        fig.update_layout(barmode="group", bargap=.25, legend=dict(y=-0.03))
        fig.update_yaxes(autorange="reversed", gridcolor="rgba(0,0,0,0)", tickfont=dict(size=11, color=T["texto2"]))
        fig.update_xaxes(tickprefix="$", tickformat="~s")
        mostrar(fig, "g_uo")
with b:
    with tarjeta(f"Tabla por unidad operativa · {anio}", "uo_t",
                 f"Participación en ventas y crecimiento contra {anio - 1}"
                 + (" (mismos meses)." if parcial else "."), extra=f"{len(uo_t)} unidades"):
        total_v = uo_t.VENTAS.sum()
        filas = []
        for i, (u, r) in enumerate(uo_t.iterrows(), start=1):
            part = r.VENTAS / total_v if total_v else 0
            lug = f'<span class="lugar l{i}">{i}</span>' if i <= 3 else f'<span class="lugar">{i}</span>'
            nombre = f"<b>{escape(titulo_uo(u))}</b>" if u == uo else escape(titulo_uo(u))
            filas.append([f"{lug} {nombre}", dinero(r.COMPRAS), dinero(r.VENTAS),
                          f'{pct_txt(part)}<div class="barrita"><i style="width:{part * 100 / max(uo_t.VENTAS.max() / total_v, 1e-9) if total_v else 0:.0f}%"></i></div>',
                          chip_var(variacion(r.VENTAS, vu_p.get(u, 0))) if anio - 1 in ANIOS else "–"])
        tabla(["Unidad operativa", "Compras surtidas", "Ventas", "Participación", f"Ventas vs {anio - 1}"], filas,
              numericas=(1, 2, 3, 4), alto=max(420, 26 * len(uo_t) + 90) - 40,
              buscar="Buscar unidad operativa…", busca_extra=list(uo_t.index),
              sugerencias={"Unidad operativa": (v_uo_all[v_uo_all["AÑO"] == anio].assign(
                  U=lambda d: d["UNIDAD OPERATIVA"].map(titulo_uo)).groupby("U")["CLAVE ARTICULO"].nunique()
                  .sort_values(ascending=False), "art.")},
              total=["Total", dinero(uo_t.COMPRAS.sum()), dinero(total_v), "100%",
                     chip_var(variacion(total_v, vu_p.sum())) if anio - 1 in ANIOS else "–"])

# ──────────────────────────────────────────────────────────────
# 4. PEDIDO VS SURTIDO
# ──────────────────────────────────────────────────────────────
seccion("Pedido vs. surtido por unidad operativa", f"Cuánto se le pidió a {PROVEEDOR} y cuánto surtió en {anio}, "
        "en cada unidad operativa" + ("" if prod == "Todos" else f" · {str(prod).capitalize()}") + ".", "pedido")
# Con la hoja «Pedido vs surtido», lo surtido cuenta en el mes y año en que se hizo su pedido
ped_base = filtrar(por_ped, con_uo=False) if por_ped is not None else c_uo_all
ps = ped_base[ped_base["AÑO"] == anio].groupby("UNIDAD OPERATIVA")[["IMPORTE PEDIDO", "IMPORTE"]].sum()
ps = ps[(ps != 0).any(axis=1)].sort_values("IMPORTE PEDIDO", ascending=False)
ps["PCT"] = (ps["IMPORTE"] / ps["IMPORTE PEDIDO"]).where(ps["IMPORTE PEDIDO"] > 0)
tot_ped, tot_sur = float(ps["IMPORTE PEDIDO"].sum()), float(ps["IMPORTE"].sum())
n_uo = len(ps)
prom_ped = tot_ped / n_uo if n_uo else 0.0
prom_sur = tot_sur / n_uo if n_uo else 0.0
pct_prom = tot_sur / tot_ped if tot_ped else None
md('<div class="kpis">'
   + kpi_html("Pedido promedio por unidad", dinero_corto(prom_ped),
              f"{dinero_corto(tot_ped)} pedidos entre {n_uo} unidades operativas", "compras", T["oro"])
   + kpi_html("Surtido promedio por unidad", dinero_corto(prom_sur),
              f"{dinero_corto(tot_sur)} surtidos entre {n_uo} unidades operativas", "caja", C_COMPRA)
   + kpi_html("Nivel de surtido promedio", pct_txt(pct_prom), f"importe surtido entre importe pedido de {anio}",
              "balanza", T["azul"])
   + "</div>")
alto_ps = 440
if True:
    with tarjeta(f"Pedido vs. surtido por unidad operativa · {anio}", "ped_g", "Barras: importe pedido e importe "
                 "surtido. Líneas punteadas: el promedio por unidad operativa.",
                 extra=f"Surtido {pct_txt(pct_prom)} de lo pedido"):
        etq = [titulo_uo(u) for u in ps.index]
        fig = go.Figure()
        for nombre, col, color, prom in [("Importe pedido", "IMPORTE PEDIDO", T["oro"], prom_ped),
                                         ("Importe surtido", "IMPORTE", C_COMPRA, prom_sur)]:
            colores = [color if (uo == "Todas" or u == uo) else alfa(color, .3) for u in ps.index]
            fig.add_trace(go.Bar(x=etq, y=ps[col], name=nombre, marker_color=colores,
                                 customdata=[dinero(v) for v in ps[col]],
                                 hovertemplate=f"<b>%{{x}}</b><br>{nombre}: %{{customdata}}<extra></extra>"))
            fig.add_trace(go.Scatter(y=[prom] * len(etq), x=etq, name=f"Promedio {nombre.split()[1]} {dinero_corto(prom)}",
                                     mode="lines", line=dict(color=color, dash="dash", width=2),
                                     hovertemplate=f"Promedio por unidad de {nombre.split()[1]}: {dinero(prom)}"
                                                   "<extra></extra>"))
        estilo(fig, alto_ps, leyenda_=True)
        fig.update_layout(barmode="group", bargap=.2, bargroupgap=.05, legend=dict(y=-0.42))
        fig.update_xaxes(tickangle=-45, tickfont=dict(size=10, color=T["texto2"]), gridcolor="rgba(0,0,0,0)")
        fig.update_yaxes(tickprefix="$", tickformat="~s")
        mostrar(fig, "g_pedido")
if True:
    with tarjeta(f"Detalle de pedido y surtido · {anio}", "ped_t", "De la unidad que más pidió a la que menos.",
                 extra=f"{n_uo} unidades"):
        filas = []
        for i, (u, r) in enumerate(ps.iterrows(), start=1):
            lug = f'<span class="lugar{" l" + str(i) if i <= 3 else ""}">{i}</span>'
            nombre = f"<b>{escape(titulo_uo(u))}</b>" if u == uo else escape(titulo_uo(u))
            pct = r["PCT"]
            filas.append([f"{lug} {nombre}", dinero(r["IMPORTE PEDIDO"]), dinero(r["IMPORTE"]),
                          dif_html(r["IMPORTE"] - r["IMPORTE PEDIDO"]),
                          (pct_txt(pct) + f'<div class="barrita"><i style="width:{min(pct * 100, 100):.0f}%"></i></div>')
                          if pd.notna(pct) else "–"])
        tabla(["Unidad operativa", "Importe pedido", "Importe surtido", "Diferencia", "% surtido"], filas,
              numericas=(1, 2, 3, 4), alto=420, buscar="Buscar unidad operativa…",
              busca_extra=list(ps.index),
              total=["Promedio por unidad", dinero(prom_ped), dinero(prom_sur), dif_html(prom_sur - prom_ped),
                     pct_txt(pct_prom)])
        if por_ped is not None:
            guia("Lo surtido se cuenta en el mes en que se hizo su pedido, aunque la mercancía haya llegado después: "
                 "así cada pedido se compara con lo que se entregó de él.")
        else:
            guia("Un pedido de fin de año puede surtirse al año siguiente; por eso alguna unidad puede rebasar el 100%.")

# ──────────────────────────────────────────────────────────────
# 5. PRODUCTOS Y ARTÍCULOS
# ──────────────────────────────────────────────────────────────
seccion("Productos y artículos", f"Qué productos de {PROVEEDOR} se compran y se venden más en {anio}, {quien}.",
        "productos")
cp = filtrar(compras)
cp = cp[cp["AÑO"] == anio].groupby("PRODUCTO")["IMPORTE"].sum()
vp = v_all[v_all["AÑO"] == anio].groupby("PRODUCTO")["IMPORTE"].sum()
pr = pd.DataFrame({"COMPRAS": cp, "VENTAS": vp}).fillna(0).sort_values("VENTAS", ascending=False)
a, b = st.columns([2, 3], gap="medium")
with a:
    with tarjeta(f"Por producto · {anio}", "prod_g", "Ventas y compras surtidas de cada producto.",
                 extra=f"{len(pr)} productos"):
        etq = [str(p).capitalize() for p in pr.index]
        fig = go.Figure()
        fig.add_trace(go.Bar(y=etq, x=pr.VENTAS, name="Ventas", orientation="h", marker_color=C_VENTA,
                             customdata=[dinero(v) for v in pr.VENTAS],
                             hovertemplate="<b>%{y}</b><br>Ventas: %{customdata}<extra></extra>"))
        fig.add_trace(go.Bar(y=etq, x=pr.COMPRAS, name="Compras surtidas", orientation="h", marker_color=C_COMPRA,
                             customdata=[dinero(v) for v in pr.COMPRAS],
                             hovertemplate="<b>%{y}</b><br>Compras surtidas: %{customdata}<extra></extra>"))
        estilo(fig, max(320, 40 * len(pr) + 90), leyenda_=True)
        fig.update_layout(barmode="group", bargap=.25, legend=dict(y=-0.05))
        fig.update_yaxes(autorange="reversed", gridcolor="rgba(0,0,0,0)", tickfont=dict(size=11, color=T["texto2"]))
        fig.update_xaxes(tickprefix="$", tickformat="~s")
        mostrar(fig, "g_prod")
with b:
    arts_v = v_all[v_all["AÑO"] == anio].groupby(["CLAVE ARTICULO", "ARTICULO", "PRODUCTO"])[["IMPORTE", "PIEZAS"]].sum()
    arts_c = filtrar(compras)
    arts_c = arts_c[arts_c["AÑO"] == anio].groupby("CLAVE ARTICULO")["IMPORTE"].sum()
    arts = arts_v.reset_index().sort_values("IMPORTE", ascending=False)
    with tarjeta(f"Artículos más vendidos · {anio}", "arts_t", "Del de mayor venta al de menor.",
                 extra=f"{len(arts)} artículos"):
        tv = arts.IMPORTE.sum()
        filas = [[f'<span class="lugar{" l" + str(i) if i <= 3 else ""}">{i}</span> {escape(r.ARTICULO)}'
                  f'<small>ART. {r["CLAVE ARTICULO"]} · {escape(str(r.PRODUCTO).capitalize())}</small>',
                  dinero(arts_c.get(r["CLAVE ARTICULO"], 0)), dinero(r.IMPORTE), f"{r.PIEZAS:,.0f}",
                  pct_txt(r.IMPORTE / tv if tv else None)]
                 for i, (_, r) in enumerate(arts.iterrows(), start=1)]
        tabla(["Artículo", "Compras surtidas", "Ventas", "Piezas", "% ventas"], filas, numericas=(1, 2, 3, 4),
              alto=max(320, 40 * len(pr) + 90) - 40, buscar="Buscar artículo, clave o producto…",
              sugerencias={
                  "Producto": (arts.assign(P=arts.PRODUCTO.astype(str).str.capitalize()).groupby("P").size()
                               .sort_values(ascending=False), "art."),
                  "Artículo": (arts.groupby("ARTICULO").size().sort_values(ascending=False), "clave(s)")})

# ──────────────────────────────────────────────────────────────
# 6. BASE DE DATOS
# ──────────────────────────────────────────────────────────────
seccion("Base de datos", "El Excel con todo el detalle: compras surtidas y ventas por año, mes, unidad operativa y "
        "artículo.", "base")
with tarjeta("Descargar la base de datos", "base", f"{BASE.name} · {len(compras):,} renglones de compras y "
             f"{len(ventas):,} de ventas.", extra=f"{ANIOS[0]}–{ULTIMO}"):
    guia("<b>Compras surtidas</b>: importe surtido a costo (cubo COMPRAS MENSUAL; corporativo DICONSA, programa de "
         "Abasto Rural, tipos de inventario 1, 6, 57, 301 y 302; movimientos de pedido y surtido). "
         "<b>Ventas</b>: importe surtido a precio de venta a las tiendas (cubo VENTAS MENSUAL; corporativo DICONSA, "
         "programa de Abasto Rural). Los mismos filtros de los reportes «COMPRAS MENSUALES UO» y «VENTAS MENSUAL UO».")
    st.download_button("Descargar Excel", data=CONTENIDO, file_name=BASE.name, icon=":material/download:",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

md('<div class="pie">Subgerencia de Abarrotes · Dirección Comercial · Alimentación para el Bienestar<br>'
   f'Información de los cubos de compras y ventas de DICONSA al {CORTE.day} de {MES_LARGO[CORTE.month - 1]} de '
   f'{CORTE.year}.</div>')

st.html(BUSCADOR_JS, unsafe_allow_javascript=True)

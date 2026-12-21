import streamlit as st
import pandas as pd
import numpy as np
import unicodedata
import json
import os
from pathlib import Path
import streamlit.components.v1 as components

# ==============================================================================
# 1. CONFIGURACIÓN DE PÁGINA
# ==============================================================================
st.set_page_config(
    page_title="Estado de Resultados - Grilla Financiera", 
    layout="wide"
)

# Mapeo de meses
MESES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto", 
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

# CONCEPTOS REQUERIDOS EN ORDEN ESTRICTO
CONCEPTOS_SOLICITADOS = [
    "EERR",
    "Ingresos Explotación",
    "Subtotal Ingresos Explotación",
    # "Gastos Explotación por División", elminado

    "Materia Prima Nacional", #adicional
    "Gastos de Explotación (Serv.Externo)", #adicional
    "Mano de Obra Directa", #adicional
    "Subtotal Gastos Explotación por Div.",

    "Mano de Obra Indirecta (Bod., Desp. y Mant.)",#adicional
    "Mano de Obra Indirecta (Jefes, Super. y Bod.)",#adicional
    "Gastos de Explotación (Bod., Desp. y Mant.)",#adicional
    "Subtotal Gastos Explotación Compartidos",
    "Margen Explotación Empresa",

    "Remuneraciones",#adicional
    "Remun. Administracion Redistribucion",#adicional
    "Gastos Generales",#adicional
    "Incobrables",#adicional
    "Arriendo",#adicional
    "Depreciacion Muebles Oficina",#adicional
    "Subtotal Gastos de Administración",

    "Resultado Operacional",

    "Ingresos fuera de explotación",#adicional
    "Ingreso (Gasto) Operaciones Financieras",#adicional
    "Gastos Financieros Factorings",#adicional
    "Corrección Monetaria",#adicional
    "Ingresos Por Venta de Bodega",#adicional
    "Amortizacion Activos",#adicional
    "Otros Gastos No operacionales (Dep Act Fijo)",#adicional
    "Prov. Indemización y desahucio",#adicional
    "Resultado No Operacional",
    
    "Resultado antes de Impuestos Acumulado",
    "RESULTADO DESPUES DE IMPTOS",
    "EBITDA"
]

# LISTA DE CONCEPTOS A RESALTAR CON COLOR #1F4E78
CONCEPTOS_RESALTADOS = [
    "Subtotal Ingresos Explotación",
    "Subtotal Gastos Explotación por Div.",
    "Subtotal Gastos Explotación Compartido",
    "Margen Explotación Empresa",
    "Resultado Operacional",
    "Resultado antes de Impuestos Acumulado",
    "EBITDA"
]

# Estilos CSS generales para la botonera
st.markdown("""
    <style>
    .stButton > button {
        width: 100%;
        border-radius: 4px;
        font-weight: 600;
        height: 2.5em;
    }
    </style>
""", unsafe_allow_html=True)

# ==============================================================================
# 2. CARGA DE DATOS Y LECTURA DE CENTRO DE COSTO
# ==============================================================================
@st.cache_data
def cargar_datos_financieros():
    try:
        # Cargar Base_Datos_EERR
        df_total = pd.read_excel("BBDD EERR ACUM.xlsx", engine="openpyxl")
        df_real = df_total[df_total['PPTO / REAL'] == 'REAL'].copy()
        df_ppto = df_total[df_total['PPTO / REAL'] == 'PPTO'].copy()
        
        # df_real = pd.read_excel("BBDD EERR ACUM.xlsx", engine="openpyxl")
        df_real['Fecha'] = pd.to_datetime(df_real['Fecha'])
        df_real['Año'] = df_real['Fecha'].dt.year
        df_real['Mes'] = df_real['Fecha'].dt.month
        df_real['Cuenta'] = df_real['Cuenta'].astype(str).str.strip()
        if 'C.Costo' in df_real.columns:
            df_real['Centro de Costo'] = df_real['C.Costo'].astype(str).str.strip()
        
        # Cargar Ppto_Consolidado
        # df_ppto = pd.read_excel("Produccion Mensual.xlsx", sheet_name="Ppto_Consolidado", engine="openpyxl")
        df_ppto['Fecha'] = pd.to_datetime(df_ppto['Fecha'])
        df_ppto['Año'] = df_ppto['Fecha'].dt.year
        df_ppto['Mes'] = df_ppto['Fecha'].dt.month
        df_ppto['Cuenta'] = df_ppto['Cuenta'].astype(str).str.strip()
        if 'C.Costo' in df_ppto.columns:
            df_ppto['Centro de Costo'] = df_ppto['C.Costo'].astype(str).str.strip()
            
        for _df in (df_real, df_ppto):
            if 'DESCRIPCION' in _df.columns:
                _df['DESCRIPCION'] = _df['DESCRIPCION'].fillna('').astype(str).str.strip()
            else:
                _df['DESCRIPCION'] = ''
        return df_real, df_ppto
    except Exception as e:
        st.error(f"Error al cargar datos desde Excel: {e}")
        return pd.DataFrame(), pd.DataFrame()

df_real, df_ppto = cargar_datos_financieros()

# Detectar el último mes registrado en el dataset real
ultimo_mes_real = int(df_real['Mes'].max()) if not df_real.empty else 12


# df_total = pd.read_excel("BBDD EERR ACUM.xlsx", engine="openpyxl")
# print(df_total.head())
# df_real_2 = df_total[df_total["PPTO / REAL"] == "REAL"]
# df_ppto_2 = df_total[df_total['PPTO / REAL'] == 'PPTO'].copy

# print(df_real_2.head())


# print(df_ppto_2.head())


# ==============================================================================
# 3. BARRA LATERAL A LA IZQUIERDA: UNIDAD DE NEGOCIO / CENTRO DE COSTO
# ==============================================================================
st.sidebar.title("📌 Controles")

# Navegación entre vistas
if 'vista' not in st.session_state:
    st.session_state.vista = 'EERR'
if st.sidebar.button("📋 Estado de Resultados", key="nav_eerr",
                     type="primary" if st.session_state.vista == 'EERR' else "secondary"):
    st.session_state.vista = 'EERR'
    st.rerun()
if st.sidebar.button("📈 Evolución Gráfica", key="nav_grafico",
                     type="primary" if st.session_state.vista == 'GRAFICO' else "secondary"):
    st.session_state.vista = 'GRAFICO'
    st.rerun()
st.sidebar.markdown("---")
st.sidebar.subheader("Unidad de Negocio")

# Obtener los Centros de Costo únicos disponibles o usar los predeterminados
unidades_estandar = ["Consolidado", "METALMECANICA", "Liq MP", "IMOBILIARIA", "ADMINISTRACION"]

if not df_real.empty and 'Centro de Costo' in df_real.columns:
    cc_reales = list(df_real['Centro de Costo'].unique())
    unidades_disponibles = ["Consolidado"] + sorted(list(set(cc_reales) - {"Consolidado"}))
else:
    unidades_disponibles = unidades_estandar

unidad_seleccionada = st.sidebar.radio(
    "Selecciona Centro de Costo:",
    options=unidades_disponibles,
    index=0
)

años_disponibles = sorted(list(df_real['Año'].unique())) if not df_real.empty else [2026]
ano_sel = st.sidebar.selectbox("Año", años_disponibles, index=len(años_disponibles)-1)

# ==============================================================================
# 3b. VISTA "EVOLUCIÓN GRÁFICA": nube de conceptos (clic / drag & drop) + KPIs + gráfico combinado
# ==============================================================================
# Cuentas del GRUPO 1 (Ingresos y Resultados): diferencia positiva (Real > Ppto) = favorable.
# Cualquier otra cuenta (costos, gastos y resto) es GRUPO 2: la lógica se invierte.
def _normalizar(texto):
    t = unicodedata.normalize("NFD", str(texto).lower())
    return "".join(c for c in t if unicodedata.category(c) != "Mn")


def es_grupo_1(nombre_cuenta):
    n = _normalizar(nombre_cuenta)
    return ("ingreso" in n) or ("margen" in n) or ("resultado" in n) or ("ebitda" in n)


COLUMNAS_SELECCION = [
    "CLASIFICACION 1 EERR", "CLASIFICACION 2 EERR",
    "Agrupamiento 1", "Agrupamiento 2", "Agrupamiento 3", "Agrupamiento 4",
]


@st.cache_data(show_spinner=False)
def construir_series_conceptos(_df_real, _df_ppto, anio, centro_costo):
    """
    Para cada valor de las 6 columnas de clasificación/agrupamiento devuelve sus 12 montos
    mensuales Real y Ppto (columna 'PPTO / REAL'). Real = None en meses sin datos reales.
    Devuelve (lista_de_conceptos, ultimo_mes_con_real).
    """
    base = pd.concat([_df_real, _df_ppto], ignore_index=True)
    base = base[base["Año"] == anio]
    if "Centro de Costo" in base.columns and centro_costo != "Consolidado":
        base = base[base["Centro de Costo"] == centro_costo]
    if base.empty:
        return [], 0

    meses_con_real = set(int(m) for m in base.loc[base["PPTO / REAL"] == "REAL", "Mes"].unique())
    ultimo_mes = max(meses_con_real) if meses_con_real else 0

    conceptos = []
    for col in [c for c in COLUMNAS_SELECCION if c in base.columns]:
        s = base[[col, "PPTO / REAL", "Mes", "MONTO AJUSTADO"]].dropna(subset=[col]).copy()
        s[col] = s[col].astype(str).str.strip()
        s = s[~s[col].isin(["", "nan", "None", "NaN"])]
        if s.empty:
            continue
        sumas = s.groupby([col, "PPTO / REAL", "Mes"])["MONTO AJUSTADO"].sum().to_dict()
        for valor in sorted(s[col].unique()):
            ppto = [float(sumas.get((valor, "PPTO", m), 0.0)) for m in range(1, 13)]
            real = [float(sumas.get((valor, "REAL", m), 0.0)) if m in meses_con_real else None
                    for m in range(1, 13)]
            conceptos.append({"col": col, "value": valor, "g1": es_grupo_1(valor),
                              "real": real, "ppto": ppto})
    return conceptos, ultimo_mes


GRAFICO_HTML = r'''<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * { box-sizing:border-box; }
  html, body { margin:0; padding:0; background:#fff; font-family:"Segoe UI", sans-serif; font-size:14px; color:#333; }
  #cloudBox { border:1px solid #d9dee8; border-radius:8px; padding:10px 12px; background:#fafbfd; margin-bottom:12px; }
  .cloudHead { display:flex; align-items:center; gap:10px; margin-bottom:8px; flex-wrap:wrap; }
  .search { position:relative; flex:0 1 320px; }
  .search input { width:100%; padding:6px 28px 6px 10px; border:1px solid #b9c2d3; border-radius:6px; font:inherit; font-size:13px; }
  .search input:focus { outline:2px solid #9dbbe0; border-color:#1F4E78; }
  .search button { position:absolute; right:4px; top:3px; border:none; background:none; cursor:pointer; color:#888; font-size:14px; }
  .cloudHead .cnt { color:#777; font-size:12px; }
  .cloudHead .help { color:#777; font-size:12px; margin-left:auto; }
  #cloud { max-height:190px; overflow-y:auto; padding-right:4px; }
  .grp { margin-bottom:8px; }
  .gh { font-size:11px; font-weight:700; letter-spacing:.4px; color:#555; text-transform:uppercase; margin-bottom:4px; }
  .gh .dot { display:inline-block; width:8px; height:8px; border-radius:50%; margin-right:5px; }
  .gh .n { font-weight:400; color:#999; }
  .pills { display:flex; flex-wrap:wrap; gap:6px; }
  .pill { display:inline-block; padding:3px 11px; border-radius:999px; border:1px solid var(--c); background:#fff; color:#333; font-size:12.5px; cursor:grab; user-select:none; transition:background .12s, color .12s, box-shadow .12s; }
  .pill:hover { background:#eef3fa; box-shadow:0 1px 4px rgba(0,0,0,.18); }
  .pill:active { cursor:grabbing; }
  .pill.sel { background:#1F4E78; color:#fff; border-color:#1F4E78; font-weight:600; box-shadow:0 0 0 2px #cfe0f3; }
  .pill.dragging { opacity:.45; }
  .empty { color:#888; padding:6px 2px; font-size:13px; }

  #zone { position:relative; border:2px dashed transparent; border-radius:10px; padding:8px; transition:background .12s, border-color .12s; }
  body.dragging #zone { border-color:#b9c2d3; }
  #zone.dropping { border-color:#1F4E78; background:#EAF2FB; }
  #dropMsg { display:none; position:absolute; inset:0; z-index:20; pointer-events:none; align-items:center; justify-content:center; text-align:center; background:rgba(234,242,251,.72); border-radius:8px; color:#1F4E78; font-weight:700; font-size:17px; padding:20px; }
  #zone.dropping #dropMsg { display:flex; }

  #kpis { display:grid; grid-template-columns:repeat(3, 1fr); gap:12px; margin-bottom:12px; }
  .kpi { border:1px solid #e1e5ee; border-left:6px solid #999; border-radius:8px; padding:10px 14px; background:#fff; box-shadow:0 1px 3px rgba(0,0,0,.06); }
  .kpi .lb { font-size:12px; color:#666; font-weight:600; text-transform:uppercase; letter-spacing:.3px; }
  .kpi .vl { font-size:26px; font-weight:700; margin-top:2px; }
  .kpi .sb { font-size:12px; color:#777; margin-top:2px; min-height:16px; }
  .kpi.real { border-left-color:#1F4E78; }
  .kpi.ppto { border-left-color:#F28E2B; }
  .kpi.fav { border-left-color:#2E7D32; background:#F1F8F2; } .kpi.fav .vl { color:#2E7D32; }
  .kpi.unf { border-left-color:#C62828; background:#FDF2F2; } .kpi.unf .vl { color:#C62828; }
  .kpi.neu { border-left-color:#9E9E9E; } .kpi.neu .vl { color:#666; }

  #chartTitle { font-size:16px; font-weight:700; color:#1F4E78; }
  #chartSub { font-size:12px; color:#777; margin-bottom:6px; }
  #legend { display:flex; gap:16px; flex-wrap:wrap; font-size:12px; color:#444; margin-bottom:4px; }
  #legend .it { display:flex; align-items:center; gap:5px; }
  #legend .ln { width:20px; height:0; border-top:3px solid; }
  #legend .bx { width:12px; height:12px; border-radius:2px; opacity:.85; }
  #chart { position:relative; }
  #tt { position:absolute; display:none; pointer-events:none; background:#fff; border:1px solid #c5cbd8; box-shadow:0 2px 8px rgba(0,0,0,.2); border-radius:6px; padding:7px 10px; font-size:12px; z-index:10; white-space:nowrap; }
  #tt .h { font-weight:700; margin-bottom:3px; }
  #tt .r { display:flex; justify-content:space-between; gap:14px; }
</style>
</head>
<body>
<div id="cloudBox">
  <div class="cloudHead">
    <div class="search"><input id="q" type="text" placeholder="🔍 Buscar concepto..." autocomplete="off"><button id="qx" title="Limpiar" style="display:none">✕</button></div>
    <span class="cnt" id="cnt"></span>
    <span class="help">Haz clic en una etiqueta o arrástrala al gráfico</span>
  </div>
  <div id="cloud"></div>
</div>

<div id="zone">
  <div id="kpis"></div>
  <div id="chartPanel">
    <div id="chartTitle"></div>
    <div id="chartSub"></div>
    <div id="legend"></div>
    <div id="chart"><div id="tt"></div></div>
  </div>
  <div id="dropMsg"></div>
</div>

<script>
(function () {
  function send(type, extra) { window.parent.postMessage(Object.assign({ isStreamlitMessage: true, type: type }, extra || {}), "*"); }
  function setHeight() { send("streamlit:setFrameHeight", { height: document.body.scrollHeight + 12 }); }

  var MES = ["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"];
  var COLORS = ["#1F4E78", "#2E75B6", "#B8860B", "#548235", "#7030A0", "#C55A11"];
  var C_FAV = "#2E7D32", C_UNF = "#C62828", C_NEU = "#9E9E9E";

  var data = null, concepts = [], colList = [], cutoff = 0, year = "", unidad = "";
  var selIdx = -1, selKey = null, query = "", dragIdx = -1, dragCount = 0, geo = null, lastW = 0;

  function $(id) { return document.getElementById(id); }
  function esc(s) { return String(s == null ? "" : s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;"); }
  function norm(s) { return String(s).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, ""); }
  function fmt(v) {
    var r = Math.round(v || 0);
    if (r === 0) return "$0";
    return (r < 0 ? "-$" : "$") + Math.abs(r).toLocaleString("en-US");
  }
  function keyOf(c) { return c.col + "||" + c.value; }

  // Misma regla de color para barras y tarjeta de diferencia
  function resultado(d, g1) {
    if (d === null || d === undefined || isNaN(d) || d === 0) return "neu";
    var fav = g1 ? d > 0 : d < 0;
    return fav ? "fav" : "unf";
  }
  var RES_COLOR = { fav: C_FAV, unf: C_UNF, neu: C_NEU };
  var RES_TEXT = { fav: "Favorable", unf: "Desfavorable", neu: "Sin diferencia" };

  // ---------- Nube de conceptos ----------
  function renderCloud() {
    var q = norm(query.trim()), html = "", shown = 0;
    colList.forEach(function (col, ci) {
      var items = [];
      concepts.forEach(function (c, i) { if (c.col === col && (!q || norm(c.value).indexOf(q) >= 0)) items.push(i); });
      if (!items.length) return;
      html += '<div class="grp"><div class="gh"><span class="dot" style="background:' + COLORS[ci % 6] + '"></span>' + esc(col) +
              ' <span class="n">(' + items.length + ')</span></div><div class="pills">';
      items.forEach(function (i) {
        shown++;
        html += '<span class="pill' + (i === selIdx ? " sel" : "") + '" draggable="true" tabindex="0" data-i="' + i +
                '" title="' + esc(col) + '" style="--c:' + COLORS[ci % 6] + '">' + esc(concepts[i].value) + "</span>";
      });
      html += "</div></div>";
    });
    if (!shown) html = '<div class="empty">Sin resultados para «' + esc(query) + "»</div>";
    $("cloud").innerHTML = html;
    $("cnt").textContent = shown + " de " + concepts.length + " conceptos";
    setHeight();
  }

  // ---------- KPIs ----------
  function renderKpis() {
    var c = concepts[selIdx], r = 0, p = 0;
    for (var m = 0; m < cutoff; m++) { r += c.real[m] || 0; p += c.ppto[m] || 0; }
    var d = r - p, cls = resultado(d, c.g1);
    var periodo = cutoff > 0 ? "Acumulado " + MES[0] + " – " + MES[cutoff - 1] + " " + year : "Sin datos Real";
    var pct = (p !== 0 && cutoff > 0) ? (d / Math.abs(p) * 100) : null;
    var pctTxt = pct === null ? "" : " · " + (pct > 0 ? "+" : "") + pct.toFixed(1) + "% vs Ppto";
    $("kpis").innerHTML =
      '<div class="kpi real"><div class="lb">Real Acumulado</div><div class="vl">' + fmt(r) + '</div><div class="sb">' + periodo + "</div></div>" +
      '<div class="kpi ppto"><div class="lb">Ppto Acumulado</div><div class="vl">' + fmt(p) + '</div><div class="sb">' + periodo + "</div></div>" +
      '<div class="kpi ' + cls + '"><div class="lb">Diferencia Acumulada (Real − Ppto)</div><div class="vl">' + fmt(d) +
      '</div><div class="sb">' + RES_TEXT[cls] + pctTxt + "</div></div>";
  }

  // ---------- Gráfico combinado SVG ----------
  function niceTicks(mn, mx, count) {
    if (mn === mx) { mx = mn + 1; }
    var raw = (mx - mn) / count, mag = Math.pow(10, Math.floor(Math.log10(raw))), nrm = raw / mag;
    var step = (nrm < 1.5 ? 1 : nrm < 3 ? 2 : nrm < 7 ? 5 : 10) * mag;
    var lo = Math.floor(mn / step + 1e-9), hi = Math.ceil(mx / step - 1e-9), t = [];
    for (var i = lo; i <= hi; i++) t.push(i * step);
    return t;
  }

  function renderChart() {
    var c = concepts[selIdx], box = $("chart");
    var W = Math.max(480, box.clientWidth), H = 400; lastW = box.clientWidth;
    var vals = [0], m;
    for (m = 0; m < 12; m++) {
      vals.push(c.ppto[m]);
      if (c.real[m] !== null) { vals.push(c.real[m]); vals.push(c.real[m] - c.ppto[m]); }
    }
    var t = niceTicks(Math.min.apply(null, vals), Math.max.apply(null, vals), 6), lo = t[0], hi = t[t.length - 1];
    var labW = Math.max.apply(null, t.map(function (v) { return fmt(v).length; })) * 7 + 16;
    var ml = Math.max(60, labW), mr = 16, mt = 14, mb = 30, iw = W - ml - mr, ih = H - mt - mb;
    var X = function (k) { return ml + iw * (k + 0.5) / 12; };
    var Y = function (v) { return mt + ih * (hi - v) / (hi - lo); };
    var bw = Math.min(60, iw / 12 * 0.5);
    geo = { ml: ml, iw: iw, mt: mt, ih: ih, W: W };

    var s = '<svg width="100%" viewBox="0 0 ' + W + " " + H + '" style="display:block">';
    t.forEach(function (v) {
      s += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(v) + '" y2="' + Y(v) + '" stroke="#e8ebf1"/>' +
           '<text x="' + (ml - 8) + '" y="' + (Y(v) + 4) + '" text-anchor="end" font-size="11" fill="#666">' + fmt(v) + "</text>";
    });
    for (m = 0; m < 12; m++) {
      s += '<text x="' + X(m) + '" y="' + (H - mb + 18) + '" text-anchor="middle" font-size="11" fill="#666">' + MES[m] + "</text>";
    }
    s += '<rect id="hlBand" x="0" y="' + mt + '" width="' + (iw / 12) + '" height="' + ih + '" fill="rgba(31,78,120,.08)" style="display:none"/>';
    if (lo < 0 && hi > 0) s += '<line x1="' + ml + '" x2="' + (W - mr) + '" y1="' + Y(0) + '" y2="' + Y(0) + '" stroke="#888" stroke-dasharray="4 4"/>';

    // Barras: Diferencia = Real - Ppto
    for (m = 0; m < 12; m++) {
      if (c.real[m] === null) continue;
      var d = c.real[m] - c.ppto[m], y0 = Y(0), y1 = Y(d);
      s += '<rect x="' + (X(m) - bw / 2) + '" y="' + Math.min(y0, y1) + '" width="' + bw + '" height="' + Math.abs(y1 - y0) +
           '" fill="' + RES_COLOR[resultado(d, c.g1)] + '" fill-opacity="0.85"/>';
    }
    // Líneas: Ppto y Real
    function line(arr, color) {
      var path = "", pen = false, pts = "";
      for (var k = 0; k < 12; k++) {
        if (arr[k] === null) { pen = false; continue; }
        path += (pen ? "L" : "M") + X(k) + " " + Y(arr[k]) + " "; pen = true;
        pts += '<circle cx="' + X(k) + '" cy="' + Y(arr[k]) + '" r="4" fill="' + color + '" stroke="#fff" stroke-width="1.5"/>';
      }
      return '<path d="' + path + '" fill="none" stroke="' + color + '" stroke-width="3" stroke-linejoin="round"/>' + pts;
    }
    s += line(c.ppto, "#F28E2B") + line(c.real, "#1F4E78") + "</svg>";
    var tt = $("tt");
    box.innerHTML = s;
    box.appendChild(tt);
    setHeight();
  }

  function renderLegend() {
    $("legend").innerHTML =
      '<span class="it"><span class="ln" style="border-color:#1F4E78"></span>Real</span>' +
      '<span class="it"><span class="ln" style="border-color:#F28E2B"></span>Ppto</span>' +
      '<span class="it"><span class="bx" style="background:' + C_FAV + '"></span>Diferencia favorable</span>' +
      '<span class="it"><span class="bx" style="background:' + C_UNF + '"></span>Diferencia desfavorable</span>';
  }

  function renderHeader() {
    var c = concepts[selIdx];
    $("chartTitle").textContent = "Evolución: " + c.value;
    $("chartSub").textContent = c.col + " · " + unidad + " · " + year + " · " +
      (c.g1 ? "Ingresos / Resultados: Real > Ppto = favorable" : "Costos / Gastos: Real > Ppto = desfavorable");
  }

  function renderAll() {
    renderCloud(); renderHeader(); renderKpis(); renderLegend(); renderChart();
  }

  function select(i) {
    if (i < 0 || !concepts[i]) return;
    selIdx = i; selKey = keyOf(concepts[i]);
    renderAll();
    send("streamlit:setComponentValue", {
      value: { id: Date.now() + "-" + Math.random(), col: concepts[i].col, value: concepts[i].value },
      dataType: "json"
    });
  }

  // ---------- Tooltip del gráfico ----------
  var chartBox = $("chart");
  chartBox.addEventListener("mousemove", function (e) {
    if (!geo) return;
    var r = chartBox.getBoundingClientRect(), scale = geo.W / r.width;
    var x = (e.clientX - r.left) * scale, y = (e.clientY - r.top) * scale;
    var m = Math.floor((x - geo.ml) / (geo.iw / 12));
    var tt = $("tt"), band = $("hlBand");
    if (m < 0 || m > 11 || y < geo.mt || y > geo.mt + geo.ih) { tt.style.display = "none"; if (band) band.style.display = "none"; return; }
    var c = concepts[selIdx], real = c.real[m], p = c.ppto[m];
    var h = '<div class="h">' + MES[m] + " " + year + "</div>" +
      '<div class="r"><span>Real</span><b>' + (real === null ? "—" : fmt(real)) + "</b></div>" +
      '<div class="r"><span>Ppto</span><b>' + fmt(p) + "</b></div>";
    if (real !== null) {
      var d = real - p, cls = resultado(d, c.g1);
      h += '<div class="r"><span>Diferencia</span><b style="color:' + RES_COLOR[cls] + '">' + fmt(d) + "</b></div>";
    }
    tt.innerHTML = h; tt.style.display = "block";
    var left = e.clientX - r.left + 14;
    if (left + tt.offsetWidth > r.width) left = e.clientX - r.left - tt.offsetWidth - 14;
    tt.style.left = Math.max(0, left) + "px";
    tt.style.top = Math.max(0, e.clientY - r.top + 10) + "px";
    if (band) { band.setAttribute("x", geo.ml + m * geo.iw / 12); band.style.display = "block"; }
  });
  chartBox.addEventListener("mouseleave", function () {
    $("tt").style.display = "none"; var b = $("hlBand"); if (b) b.style.display = "none";
  });

  // ---------- Interacción en la nube: clic y arrastre ----------
  var cloud = $("cloud");
  cloud.addEventListener("click", function (e) {
    var p = e.target.closest(".pill"); if (p) select(+p.dataset.i);
  });
  cloud.addEventListener("keydown", function (e) {
    if (e.key !== "Enter" && e.key !== " ") return;
    var p = e.target.closest(".pill"); if (p) { e.preventDefault(); select(+p.dataset.i); }
  });
  cloud.addEventListener("dragstart", function (e) {
    var p = e.target.closest(".pill"); if (!p) return;
    dragIdx = +p.dataset.i;
    e.dataTransfer.setData("text/plain", "eerr:" + dragIdx);
    e.dataTransfer.effectAllowed = "copy";
    p.classList.add("dragging");
    document.body.classList.add("dragging");
    $("dropMsg").textContent = "Suelta aquí para ver «" + concepts[dragIdx].value + "»";
  });
  cloud.addEventListener("dragend", function (e) {
    var p = e.target.closest(".pill"); if (p) p.classList.remove("dragging");
    document.body.classList.remove("dragging");
    $("zone").classList.remove("dropping");
    dragCount = 0; dragIdx = -1;
  });

  // ---------- Zona de soltado (contenedor del gráfico + KPIs) ----------
  var zone = $("zone");
  zone.addEventListener("dragenter", function (e) {
    if (dragIdx < 0) return;
    e.preventDefault(); dragCount++; zone.classList.add("dropping");
  });
  zone.addEventListener("dragover", function (e) {
    if (dragIdx < 0) return;
    e.preventDefault(); e.dataTransfer.dropEffect = "copy";
  });
  zone.addEventListener("dragleave", function () {
    dragCount = Math.max(0, dragCount - 1);
    if (!dragCount) zone.classList.remove("dropping");
  });
  zone.addEventListener("drop", function (e) {
    e.preventDefault();
    var i = dragIdx, t = e.dataTransfer.getData("text/plain");
    if (t && t.indexOf("eerr:") === 0) i = +t.slice(5);
    dragCount = 0; dragIdx = -1;
    zone.classList.remove("dropping"); document.body.classList.remove("dragging");
    if (i >= 0) select(i);
  });

  // ---------- Buscador ----------
  $("q").addEventListener("input", function (e) {
    query = e.target.value; $("qx").style.display = query ? "block" : "none"; renderCloud();
  });
  $("qx").addEventListener("click", function () {
    query = ""; $("q").value = ""; $("qx").style.display = "none"; renderCloud(); $("q").focus();
  });

  // ---------- Recepción de datos desde Streamlit ----------
  window.addEventListener("message", function (event) {
    if (!event.data || event.data.type !== "streamlit:render") return;
    data = event.data.args;
    concepts = data.concepts || [];
    cutoff = data.cutoff || 0; year = data.year; unidad = data.unidad;
    colList = [];
    concepts.forEach(function (c) { if (colList.indexOf(c.col) < 0) colList.push(c.col); });
    if (!concepts.length) return;
    function find(k) { for (var i = 0; i < concepts.length; i++) if (keyOf(concepts[i]) === k) return i; return -1; }
    var idx = selKey ? find(selKey) : -1;
    if (idx < 0 && data.selected) idx = find(data.selected.col + "||" + data.selected.value);
    if (idx < 0) idx = 0;
    selIdx = idx; selKey = keyOf(concepts[idx]);
    renderAll();
  });

  if (window.ResizeObserver) {
    new ResizeObserver(function () {
      setHeight();
      var w = $("chart").clientWidth;
      if (concepts.length && selIdx >= 0 && Math.abs(w - lastW) > 2) renderChart();
    }).observe(document.body);
  }
  send("streamlit:componentReady", { apiVersion: 1 });
  setHeight();
})();
</script>
</body>
</html>
'''

if st.session_state.vista == "GRAFICO":
    st.title(f"📈 Evolución Gráfica — {unidad_seleccionada} · {ano_sel}")

    conceptos, ultimo_mes_real_g = construir_series_conceptos(df_real, df_ppto, ano_sel, unidad_seleccionada)
    if not conceptos:
        st.warning("No hay datos para el año / centro de costo seleccionado.")
        st.stop()

    # Concepto seleccionado (se conserva entre ejecuciones); por defecto "Resultado Operacional" si existe
    sel_guardada = st.session_state.get("graf_sel")
    existentes = {(c["col"], c["value"]) for c in conceptos}
    if not sel_guardada or tuple(sel_guardada) not in existentes:
        defecto = next((c for c in conceptos if _normalizar(c["value"]) == "resultado operacional"), conceptos[0])
        sel_guardada = [defecto["col"], defecto["value"]]

    _dir_graf = Path(__file__).resolve().parent / "_eerr_grafico_componente"
    _dir_graf.mkdir(exist_ok=True)
    _html_graf = _dir_graf / "index.html"
    if not _html_graf.exists() or _html_graf.read_text(encoding="utf-8") != GRAFICO_HTML:
        _html_graf.write_text(GRAFICO_HTML, encoding="utf-8")
    nube_grafico = components.declare_component("eerr_nube_grafico", path=str(_dir_graf))

    resp_g = nube_grafico(
        concepts=conceptos,
        cutoff=int(ultimo_mes_real_g),
        year=int(ano_sel),
        unidad=unidad_seleccionada,
        selected={"col": sel_guardada[0], "value": sel_guardada[1]},
        key="eerr_nube_grafico",
        default=None,
    )
    if resp_g and resp_g.get("id") != st.session_state.get("graf_ultimo_id"):
        st.session_state.graf_ultimo_id = resp_g["id"]
        st.session_state.graf_sel = [resp_g["col"], resp_g["value"]]
        sel_guardada = st.session_state.graf_sel

    # ---- Datos del concepto seleccionado ----------------------------------------
    actual = next((c for c in conceptos if [c["col"], c["value"]] == list(sel_guardada)), conceptos[0])
    with st.expander("Ver datos del gráfico"):
        filas_g = []
        for i in range(12):
            r, p = actual["real"][i], actual["ppto"][i]
            dif = (r - p) if r is not None else np.nan
            if pd.isna(dif) or dif == 0:
                res = "Sin diferencia"
            else:
                res = "Favorable" if ((dif > 0) if actual["g1"] else (dif < 0)) else "Desfavorable"
            filas_g.append({"Mes": MESES[i + 1][:3], "Real": np.nan if r is None else r,
                            "Ppto": p, "Diferencia": dif, "Resultado": res})
        st.dataframe(
            pd.DataFrame(filas_g).style.format(
                {"Real": "${:,.0f}", "Ppto": "${:,.0f}", "Diferencia": "${:,.0f}"}, na_rep="—"),
            hide_index=True, use_container_width=True,
        )

    st.stop()  # no dibujar el Estado de Resultados en esta vista

# ==============================================================================
# 4. BOTONERA SUPERIOR: SELECCIÓN DE MES / ACUMULADO
# ==============================================================================
st.title(f"📊 Dashboard Financiero — {unidad_seleccionada}")

if 'modo_periodo' not in st.session_state:
    st.session_state.modo_periodo = 'MES'
if 'mes_sel' not in st.session_state:
    st.session_state.mes_sel = ultimo_mes_real

cols = st.columns(13)

for idx, m_num in enumerate(range(1, 13)):
    with cols[idx]:
        nombre_mes = MESES[m_num][:3]
        btn_type = "primary" if (st.session_state.modo_periodo == 'MES' and st.session_state.mes_sel == m_num) else "secondary"
        if st.button(nombre_mes, key=f"btn_m_{m_num}", type=btn_type):
            st.session_state.modo_periodo = 'MES'
            st.session_state.mes_sel = m_num
            st.rerun()

with cols[12]:
    btn_type = "primary" if st.session_state.modo_periodo == 'ACUMULADO_FECHA' else "secondary"
    if st.button("Acum. Fecha", key="btn_acum_fecha", type=btn_type):
        st.session_state.modo_periodo = 'ACUMULADO_FECHA'
        st.session_state.mes_sel = ultimo_mes_real
        st.rerun()

if st.session_state.modo_periodo == 'MES':
    st.caption(f"📅 Visualizando período: **{MESES[st.session_state.mes_sel]} {ano_sel}**")
else:
    st.caption(f"📈 Visualizando: **Acumulado a la Fecha (Enero a {MESES[ultimo_mes_real]} {ano_sel})**")

st.markdown("---")


# ==============================================================================
# HTML DEL COMPONENTE INTERACTIVO (tabla expandible + notas)
# ==============================================================================
COMPONENT_HTML = r'''<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  html, body { margin:0; padding:0; background:#fff; font-family: "Segoe UI", sans-serif; font-size:14px; color:#333; }
  #bar { display:flex; gap:8px; align-items:center; padding:4px 0 8px 0; }
  #bar button { border:1px solid #1F4E78; background:#fff; color:#1F4E78; border-radius:4px; padding:4px 10px; cursor:pointer; font-weight:600; font-size:12px; }
  #bar button:hover { background:#1F4E78; color:#fff; }
  #bar .hint { color:#888; font-size:12px; margin-left:6px; }
  table { width:100%; border-collapse:collapse; }
  th { background:#f2f2f2; border-bottom:2px solid #ccc; padding:8px; text-align:left; font-weight:bold; }
  th.n { text-align:right; }
  td { padding:8px; border-bottom:1px solid #e6e6e6; }
  td.num { text-align:right; position:relative; white-space:nowrap; }
  td.sp, th.sp { width:2%; }
  td.c0 { text-align:left; }
  tr.hdr td { background:#D9E1F2; color:#000; font-weight:bold; font-size:15px; }
  tr.hl td { background:#1F4E78; color:#fff; font-weight:bold; border-bottom:1px solid #1F4E78; }
  tr.has td.c0 { cursor:pointer; }
  tr.has:hover td { filter:brightness(0.96); }
  tr.hl.has:hover td { filter:brightness(1.15); }
  .arrow { display:inline-block; width:16px; font-size:11px; opacity:.85; }
  tr.det td { background:#F7F9FC; color:#444; font-size:13px; padding:5px 8px; border-bottom:1px solid #eef1f6; }
  tr.det td.c0 { padding-left:34px; }
  .cod { font-family: Consolas, monospace; color:#1F4E78; margin-right:8px; font-weight:600; }
  tr.det td.num:hover, tr:not(.hdr) td.num:hover { outline:1px dashed #E0A800; outline-offset:-2px; }
  td.num.note::after { content:""; position:absolute; top:0; right:0; border-style:solid; border-width:0 10px 10px 0; border-color:transparent #E53935 transparent transparent; }
  #tip { position:fixed; display:none; z-index:50; width:270px; background:#FFF8C6; border:1px solid #C9B458; box-shadow:2px 3px 8px rgba(0,0,0,.3); padding:8px; color:#222; font-size:12px; border-radius:3px; }
  #tip .tt { font-weight:bold; margin-bottom:5px; line-height:1.25; word-break:break-word; }
  #tip textarea { width:100%; box-sizing:border-box; height:80px; resize:vertical; font:inherit; border:1px solid #d6c978; background:#FFFDEB; padding:4px; }
  #tip .btns { display:flex; justify-content:flex-end; gap:6px; margin-top:5px; }
  #tip button { border:1px solid #a89a45; background:#fff; border-radius:3px; padding:2px 9px; font-size:12px; cursor:pointer; }
  #tip button:hover { background:#f0e7a8; }
</style>
</head>
<body>
<div id="bar">
  <button id="expAll">Expandir todo</button>
  <button id="colAll">Contraer todo</button>
  <span class="hint">Clic en una línea para ver su detalle · Pasa el mouse sobre un monto para ver o escribir una nota</span>
</div>
<div id="root"></div>
<div id="tip">
  <div class="tt" id="tipTitle"></div>
  <textarea id="tipText" placeholder="Escribe una nota sobre este resultado..."></textarea>
  <div class="btns"><button id="tipDel">Borrar</button><button id="tipSave">Guardar</button></div>
</div>

<script>
(function () {
  function send(type, extra) {
    window.parent.postMessage(Object.assign({ isStreamlitMessage: true, type: type }, extra || {}), "*");
  }
  function setHeight() { send("streamlit:setFrameHeight", { height: document.body.scrollHeight + 12 }); }

  var args = null, rows = [], notes = {}, expanded = new Set();
  var root = document.getElementById("root");
  var tip = document.getElementById("tip");
  var tipTitle = document.getElementById("tipTitle");
  var tipText = document.getElementById("tipText");
  var currentCell = null, currentKey = null, hideTimer = null, tipFocused = false;

  function esc(s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function fmt(v) {
    var r = Math.round(v || 0);
    if (r === 0) return "$0";
    return "$" + r.toLocaleString("en-US");
  }
  function keyFor(ri, di, ci) {
    var r = rows[ri];
    var k = args.scope + "|" + args.colcodes[ci] + "|" + r.concept;
    if (di >= 0) k += "|" + r.detail[di].cuenta + "|" + r.detail[di].desc;
    return k;
  }
  function titleFor(ri, di, ci) {
    var r = rows[ri];
    var t = args.labels[ci] + " — " + r.concept;
    if (di >= 0) t += " › " + r.detail[di].cuenta + " " + r.detail[di].desc;
    return t;
  }
  function numCell(ri, di, ci, v) {
    var k = keyFor(ri, di, ci);
    var cls = "num" + (notes[k] ? " note" : "");
    return '<td class="' + cls + '" data-ri="' + ri + '" data-di="' + di + '" data-ci="' + ci + '">' + fmt(v) + "</td>";
  }
  function numCells(ri, di, vals) {
    return numCell(ri, di, 0, vals[0]) + numCell(ri, di, 1, vals[1]) +
           '<td class="sp"></td>' +
           numCell(ri, di, 2, vals[2]) + numCell(ri, di, 3, vals[3]) +
           '<td class="sp"></td>';
  }

  function render() {
    hideNow();
    var h = "<table><thead><tr><th>Cuenta</th>" +
      '<th class="n">' + esc(args.labels[0]) + '</th><th class="n">' + esc(args.labels[1]) + "</th>" +
      '<th class="sp"></th>' +
      '<th class="n">' + esc(args.labels[2]) + '</th><th class="n">' + esc(args.labels[3]) + "</th>" +
      '<th class="sp"></th></tr></thead><tbody>';
    rows.forEach(function (r, ri) {
      if (r.kind === "header") {
        h += '<tr class="hdr"><td colspan="7">' + esc(r.concept) + "</td></tr>";
        return;
      }
      var has = r.detail.length > 0;
      var open = has && expanded.has(r.concept);
      h += '<tr class="' + (r.kind === "hl" ? "hl" : "") + (has ? " has" : "") + '">' +
        '<td class="c0" ' + (has ? 'data-toggle="' + ri + '"' : "") + ">" +
        '<span class="arrow">' + (has ? (open ? "▾" : "▸") : "") + "</span>" + esc(r.concept) + "</td>" +
        numCells(ri, -1, r.vals) + "</tr>";
      if (open) {
        r.detail.forEach(function (d, di) {
          h += '<tr class="det"><td class="c0"><span class="cod">' + esc(d.cuenta) + "</span>" + esc(d.desc) + "</td>" +
               numCells(ri, di, d.vals) + "</tr>";
        });
      }
    });
    h += "</tbody></table>";
    root.innerHTML = h;
    setHeight();
  }

  // ---------- Tooltip / notas ----------
  function cellKey(td) { return keyFor(+td.dataset.ri, +td.dataset.di, +td.dataset.ci); }

  function commit() {
    if (currentKey === null) return;
    var text = tipText.value.trim();
    var prev = notes[currentKey] || "";
    if (text === prev) return;
    if (text) notes[currentKey] = text; else delete notes[currentKey];
    if (currentCell) currentCell.classList.toggle("note", !!text);
    send("streamlit:setComponentValue", {
      value: { id: Date.now() + "-" + Math.random(), key: currentKey, text: text },
      dataType: "json"
    });
  }
  function hideNow() {
    clearTimeout(hideTimer);
    tip.style.display = "none";
    tipFocused = false;
    currentCell = null;
    currentKey = null;
  }
  function scheduleHide() {
    clearTimeout(hideTimer);
    hideTimer = setTimeout(function () {
      if (tipFocused) return;
      commit();
      hideNow();
    }, 350);
  }
  function showTip(td) {
    clearTimeout(hideTimer);
    if (currentCell === td) return;
    commit();
    currentCell = td;
    currentKey = cellKey(td);
    tipTitle.textContent = titleFor(+td.dataset.ri, +td.dataset.di, +td.dataset.ci);
    tipText.value = notes[currentKey] || "";
    tip.style.display = "block";
    var rect = td.getBoundingClientRect();
    var th = tip.offsetHeight, tw = tip.offsetWidth;
    var left = Math.min(Math.max(4, rect.right - tw), window.innerWidth - tw - 4);
    var top = rect.bottom + 4;
    if (top + th > window.innerHeight && rect.top - th - 4 >= 0) top = rect.top - th - 4;
    tip.style.left = left + "px";
    tip.style.top = Math.max(0, top) + "px";
  }

  root.addEventListener("mouseover", function (e) {
    var td = e.target.closest ? e.target.closest("td.num") : null;
    if (td && td !== currentCell) showTip(td);
    else if (td) clearTimeout(hideTimer);
  });
  root.addEventListener("mouseout", function (e) {
    var td = e.target.closest ? e.target.closest("td.num") : null;
    if (td && !(e.relatedTarget && td.contains(e.relatedTarget))) scheduleHide();
  });
  root.addEventListener("click", function (e) {
    var c = e.target.closest ? e.target.closest("[data-toggle]") : null;
    if (!c) return;
    var name = rows[+c.dataset.toggle].concept;
    if (expanded.has(name)) expanded.delete(name); else expanded.add(name);
    render();
  });
  tip.addEventListener("mouseenter", function () { clearTimeout(hideTimer); });
  tip.addEventListener("mouseleave", scheduleHide);
  tipText.addEventListener("focus", function () { tipFocused = true; });
  tipText.addEventListener("blur", function () { tipFocused = false; scheduleHide(); });
  document.getElementById("tipSave").addEventListener("click", function () { commit(); tipFocused = false; hideNow(); });
  document.getElementById("tipDel").addEventListener("click", function () { tipText.value = ""; commit(); tipFocused = false; hideNow(); });

  document.getElementById("expAll").addEventListener("click", function () {
    rows.forEach(function (r) { if (r.detail && r.detail.length) expanded.add(r.concept); });
    render();
  });
  document.getElementById("colAll").addEventListener("click", function () { expanded.clear(); render(); });

  window.addEventListener("message", function (event) {
    if (!event.data || event.data.type !== "streamlit:render") return;
    args = event.data.args;
    rows = args.rows || [];
    notes = args.notes || {};
    render();
  });
  if (window.ResizeObserver) new ResizeObserver(setHeight).observe(document.body);
  send("streamlit:componentReady", { apiVersion: 1 });
  setHeight();
})();
</script>
</body>
</html>
'''

# ==============================================================================
# 5. CÁLCULO: MÁSCARAS DE FILTRO, TOTALES Y DETALLE POR CUENTA / DESCRIPCIÓN
# ==============================================================================
mes_actual = st.session_state.mes_sel

# Conceptos que se filtran por 'CLASIFICACION 2 EERR'
CONCEPTOS_CLASIF2 = {
    "Materia Prima Nacional", "Gastos de Explotación (Serv.Externo)", "Mano de Obra Directa",
    "Mano de Obra Indirecta (Bod., Desp. y Mant.)", "Mano de Obra Indirecta (Jefes, Super. y Bod.)",
    "Gastos de Explotación (Bod., Desp. y Mant.)",
    "Remuneraciones", "Remun. Administracion Redistribucion", "Gastos Generales",
    "Incobrables", "Arriendo", "Depreciacion Muebles Oficina",
    "Ingresos fuera de explotación", "Ingreso (Gasto) Operaciones Financieras",
    "Gastos Financieros Factorings", "Corrección Monetaria", "Ingresos Por Venta de Bodega",
    "Amortizacion Activos", "Otros Gastos No operacionales (Dep Act Fijo)",
    "Prov. Indemización y desahucio",
}

# Conceptos que se filtran por una columna de 'Agrupamiento'
CONCEPTOS_AGRUPAMIENTO = {
    "Margen Explotación Empresa": ("Agrupamiento 1", "Margen Explotación Empresa"),
    "Resultado Operacional": ("Agrupamiento 2", "Resultado Operacional"),
    "Resultado antes de Impuestos Acumulado": ("Agrupamiento 3", "Resultado antes de Impuestos"),
    "RESULTADO DESPUES DE IMPTOS": ("Agrupamiento 3", "Resultado antes de Impuestos"),
    "EBITDA": ("Agrupamiento 4", "EBITDA"),
}

# Los subtotales se calculan con el nombre de la clasificación en la base
SUBTOTALES_A_CLASIF1 = {
    "Subtotal Ingresos Explotación": "Ingresos Explotación",
    "Subtotal Gastos Explotación por Div.": "Gastos Explotación por División",
    "Subtotal Gastos Explotación Compartidos": "Gastos Explotación Compartidos",
    "Subtotal Gastos de Administración": "Gastos de Administración",
    "Subtotal Resultado Fuera del Giro": "Resultado No Operacional",
}


def mascara(df, concepto, anio, mes_limite, es_acumulado, centro_costo):
    """Devuelve la máscara booleana de filas de `df` que componen `concepto`."""
    concepto = SUBTOTALES_A_CLASIF1.get(concepto, concepto)

    condicion = (df['Año'] == anio)
    if es_acumulado:
        condicion &= (df['Mes'] <= mes_limite)
    else:
        condicion &= (df['Mes'] == mes_limite)

    if 'Centro de Costo' in df.columns and centro_costo != "Consolidado":
        condicion &= (df['Centro de Costo'] == centro_costo)

    if concepto in CONCEPTOS_AGRUPAMIENTO:
        col, valor = CONCEPTOS_AGRUPAMIENTO[concepto]
        condicion &= (df[col] == valor)
    elif concepto in CONCEPTOS_CLASIF2:
        condicion &= (df['CLASIFICACION 2 EERR'] == concepto)
    else:
        condicion &= (df['CLASIFICACION 1 EERR'] == concepto)
    return condicion


def obtener_suma(df, concepto, anio, mes_limite, es_acumulado, centro_costo):
    if df.empty:
        return 0.0
    m = mascara(df, concepto, anio, mes_limite, es_acumulado, centro_costo)
    res = df.loc[m, 'MONTO AJUSTADO'].sum()
    return float(res) if not np.isnan(res) else 0.0


def obtener_detalle(concepto, anio, mes_limite, centro_costo):
    """
    Detalle del concepto agrupado por (Cuenta, DESCRIPCION) para las 4 columnas:
    [Real mes, Ppto mes, Real acumulado, Ppto acumulado].
    """
    periodos = [(df_real, False), (df_ppto, False), (df_real, True), (df_ppto, True)]
    series = []
    for i, (df, acum) in enumerate(periodos):
        if df.empty:
            series.append(pd.Series(dtype=float, name=i))
            continue
        m = mascara(df, concepto, anio, mes_limite, acum, centro_costo)
        g = df.loc[m].groupby(['Cuenta', 'DESCRIPCION'])['MONTO AJUSTADO'].sum()
        series.append(g.rename(i))

    det = pd.concat(series, axis=1).reindex(columns=range(4)).fillna(0.0)
    det = det[(det.abs() >= 0.5).any(axis=1)].sort_index()
    return [
        {"cuenta": str(cta), "desc": str(desc), "vals": [float(v) for v in fila]}
        for (cta, desc), fila in zip(det.index, det.values)
    ]


# ==============================================================================
# 6. NOTAS PERSISTENTES (archivo JSON junto a la app)
# ==============================================================================
NOTAS_PATH = Path(__file__).resolve().parent / "notas_eerr.json"


def cargar_notas():
    try:
        with open(NOTAS_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def guardar_nota(clave, texto):
    notas = cargar_notas()
    if texto:
        notas[clave] = texto
    else:
        notas.pop(clave, None)
    tmp = NOTAS_PATH.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(notas, f, ensure_ascii=False, indent=2)
    os.replace(tmp, NOTAS_PATH)


# ==============================================================================
# 7. CONSTRUCCIÓN DE FILAS Y RENDERIZACIÓN (componente interactivo)
# ==============================================================================
COMPONENT_DIR = Path(__file__).resolve().parent / "_eerr_componente"
COMPONENT_DIR.mkdir(exist_ok=True)
_html_path = COMPONENT_DIR / "index.html"
if not _html_path.exists() or _html_path.read_text(encoding="utf-8") != COMPONENT_HTML:
    _html_path.write_text(COMPONENT_HTML, encoding="utf-8")

tabla_interactiva = components.declare_component("eerr_tabla_interactiva", path=str(COMPONENT_DIR))

filas = []
for concepto in CONCEPTOS_SOLICITADOS:
    if concepto == "EERR":
        filas.append({"concept": "ESTADO DE RESULTADOS (EERR)", "kind": "header", "vals": None, "detail": []})
        continue

    vals = [
        obtener_suma(df_real, concepto, ano_sel, mes_actual, False, unidad_seleccionada),
        obtener_suma(df_ppto, concepto, ano_sel, mes_actual, False, unidad_seleccionada),
        obtener_suma(df_real, concepto, ano_sel, mes_actual, True, unidad_seleccionada),
        obtener_suma(df_ppto, concepto, ano_sel, mes_actual, True, unidad_seleccionada),
    ]
    filas.append({
        "concept": concepto,
        "kind": "hl" if concepto in CONCEPTOS_RESALTADOS else "normal",
        "vals": vals,
        "detail": obtener_detalle(concepto, ano_sel, mes_actual, unidad_seleccionada),
    })

st.subheader("📋 Cuadrícula de Estado de Resultados")

respuesta = tabla_interactiva(
    rows=filas,
    labels=[f"Real ({MESES[mes_actual]})", f"Ppto ({MESES[mes_actual]})", "Real Acumulado", "Ppto Acumulado"],
    colcodes=[f"RM{mes_actual}", f"PM{mes_actual}", f"RA{mes_actual}", f"PA{mes_actual}"],
    scope=f"{unidad_seleccionada}|{ano_sel}",
    notes=cargar_notas(),
    key="eerr_tabla",
    default=None,
)

# Guardar la nota enviada desde el navegador (una sola vez por envío)
if respuesta and respuesta.get("id") != st.session_state.get("ultima_nota_id"):
    st.session_state.ultima_nota_id = respuesta["id"]
    guardar_nota(respuesta["key"], respuesta.get("text", ""))
    st.rerun()

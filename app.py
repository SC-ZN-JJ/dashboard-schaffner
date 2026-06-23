import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import os
import sys
import time
import datetime

# Intentar importar win32com para entornos Windows
try:
    import win32com.client
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False

# ==============================================================================
# CONFIGURACIÓN DE LA APLICACIÓN WEB
# ==============================================================================
st.set_page_config(page_title="Dashboard Integral de Operaciones", layout="wide")

# Mapeo universal de meses
MESES_NOMBRES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio",
    7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

# --- FUNCIÓN PARA ACTUALIZAR LAS QUERIES INTERNAS DEL EXCEL ---
def actualizar_queries_excel():
    if not WIN32_AVAILABLE:
        st.error("La librería pywin32 no está instalada o no estás en un entorno Windows compatible.")
        return False
    try:
        import pythoncom
        with st.spinner("Conectando con Excel y actualizando consultas... Por favor espera."):
            pythoncom.CoInitialize()
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            ruta_absoluta = os.path.abspath("Produccion Mensual.xlsx")
            wb = excel.Workbooks.Open(ruta_absoluta)
            wb.RefreshAll()
            time.sleep(6)
            wb.Save()
            wb.Close(SaveChanges=True)
            excel.Quit()
            pythoncom.CoUninitialize()
        st.success("¡Todas las bases de datos y consultas han sido actualizadas!")
        return True
    except Exception as e:
        st.error(f"Hubo un problema al actualizar el Excel: {e}")
        try: excel.Quit()
        except: pass
        try: pythoncom.CoUninitialize()
        except: pass
        return False

# --- CARGA DE DATOS: PESTAÑA 1 - FABRICADOS ---
@st.cache_data
def cargar_datos_produccion():
    try:
        df = pd.read_excel("Produccion Mensual.xlsx", sheet_name="1 - Fabricados", engine="openpyxl")
        df.columns = df.columns.astype(str).str.strip()
        df['fec_fab'] = pd.to_datetime(df['fec_fab'])
        df['fec_ped'] = pd.to_datetime(df['fec_ped'])
        df['Año'] = df['fec_fab'].dt.year
        df['Mes'] = df['fec_fab'].dt.month
        return df
    except Exception as e:
        st.error(f"Error al cargar '1 - Fabricados': {e}")
        return None

# --- CARGA DE DATOS: PESTAÑA PPTO (PROD) ---
@st.cache_data
def cargar_datos_ppto():
    try:
        df = pd.read_excel("Produccion Mensual.xlsx", sheet_name="PPTO", header=None, engine="openpyxl")
        return df
    except Exception as e:
        st.error(f"Error al cargar la hoja 'PPTO': {e}")
        return None

# --- CARGA DE DATOS: PESTAÑA POR FABRICAR ---
@st.cache_data
def cargar_datos_por_fabricar():
    try:
        df = pd.read_excel("Produccion Mensual.xlsx", sheet_name="Por Fabricar", engine="openpyxl")
        df.columns = df.columns.astype(str).str.strip()
        return df
    except Exception as e:
        st.error(f"Error al cargar la hoja 'Por Fabricar': {e}")
        return None

# --- FUNCIÓN GENÉRICA PARA CARGAR LAS HOJAS REALES DE EERR ---
@st.cache_data
def cargar_datos_eerr_generico(nombre_hoja):
    try:
        df = pd.read_excel("Produccion Mensual.xlsx", sheet_name=nombre_hoja, engine="openpyxl")
        df.columns = df.columns.astype(str).str.strip()
        df['Fecha'] = pd.to_datetime(df['Fecha'])
        df['Año'] = df['Fecha'].dt.year
        df['Mes'] = df['Fecha'].dt.month
        df['Cuenta'] = df['Cuenta'].astype(str).str.strip()
        return df
    except Exception as e:
        st.error(f"Error al cargar la hoja '{nombre_hoja}': {e}")
        return None

# --- NUEVA CARGA DE DATOS: PESTAÑA PPTO_CONSOLIDADO ---
@st.cache_data
def cargar_ppto_consolidado():
    try:
        df = pd.read_excel("Produccion Mensual.xlsx", sheet_name="Ppto_Consolidado", engine="openpyxl")
        df.columns = df.columns.astype(str).str.strip()
        df['Fecha'] = pd.to_datetime(df['Fecha'])
        df['Año'] = df['Fecha'].dt.year
        df['Mes'] = df['Fecha'].dt.month
        df['Cuenta'] = df['Cuenta'].astype(str).str.strip()
        df['Centro de Costo'] = df['Centro de Costo'].astype(str).str.strip()
        return df
    except Exception as e:
        st.error(f"Error al cargar 'Ppto_Consolidado': {e}")
        return None

# Carga global de datos
df_prod = cargar_datos_produccion()
df_ppto = cargar_datos_ppto()
df_xfab = cargar_datos_por_fabricar()
df_ppto_eerr = cargar_ppto_consolidado()

dict_eerr_dfs = {
    "Consolidado": cargar_datos_eerr_generico("Base_Datos_EERR"),
    "MM": cargar_datos_eerr_generico("Resultado_MM"),
    "Inmob": cargar_datos_eerr_generico("Resultado_Inmob"),
    "LiqMP": cargar_datos_eerr_generico("Resultado_LiqMP"),
    "Adm": cargar_datos_eerr_generico("Resultado_Adm")
}

# ==============================================================================
# CONTROLES GENERALES EN LA BARRA LATERAL
# ==============================================================================
st.sidebar.header("⚙️ Control General")

if st.sidebar.button("🔄 Actualizar Origen de Datos"):
    if actualizar_queries_excel():
        st.cache_data.clear()
        st.rerun()

st.sidebar.markdown("---")
st.sidebar.subheader("Filtro Temporal")

hoy_dt = datetime.datetime.now()

años_disponibles = sorted(list(df_prod['Año'].unique())) if df_prod is not None else [2026]
ano_seleccionado = st.sidebar.selectbox("Selecciona el Año", años_disponibles, index=len(años_disponibles)-1)

mes_nombre_sel = st.sidebar.selectbox("Selecciona el Mes", list(MESES_NOMBRES.values()), index=hoy_dt.month - 1)
mes_seleccionado = [k for k, v in MESES_NOMBRES.items() if v == mes_nombre_sel][0]

# TÍTULO DINÁMICO
st.title(f"📊 Panel Corporativo de Control ({mes_nombre_sel} - {ano_seleccionado})")

# ==============================================================================
# CREACIÓN DE LAS PESTAÑAS PRINCIPALES (TABS)
# ==============================================================================
tab1, tab2 = st.tabs(["🏭 Control de Producción", "📈 Estado de Resultados (EERR)"])

# ------------------------------------------------------------------------------
# PESTAÑA PRINCIPAL 1: DASHBOARD DE PRODUCCIÓN
# ------------------------------------------------------------------------------
with tab1:
    if df_prod is not None:
        df_p_filtrado = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] == mes_seleccionado)]
        df_p_acumulado_year = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] <= mes_seleccionado)]
        
        fecha_inicio_mes = pd.Timestamp(year=ano_seleccionado, month=mes_seleccionado, day=1)
        fecha_fin_mes = fecha_inicio_mes + pd.offsets.MonthEnd(0)
        dias_habiles_totales = len(pd.bdate_range(start=fecha_inicio_mes, end=fecha_fin_mes))
        
        hoy = pd.Timestamp.now().normalize()
        if hoy.year == ano_seleccionado and hoy.month == mes_seleccionado:
            dias_habiles_cumplidos = len(pd.bdate_range(start=fecha_inicio_mes, end=min(hoy, fecha_fin_mes)))
        elif (ano_seleccionado < hoy.year) or (ano_seleccionado == hoy.year and mes_seleccionado < hoy.month):
            dias_habiles_cumplidos = dias_habiles_totales
        else:
            dias_habiles_cumplidos = 0

        if dias_habiles_totales == 0: dias_habiles_totales = 20

        ppto_plata_mes = 0.0
        ppto_kilos_mes = 0.0
        
        if df_ppto is not None:
            try:
                col_idx = mes_seleccionado - 1
                ppto_plata_mes = float(df_ppto.iloc[1, col_idx])
                ppto_kilos_mes = float(df_ppto.iloc[2, col_idx])
            except Exception: pass
        
        ppto_plata_al_dia = (ppto_plata_mes / dias_habiles_totales) * dias_habiles_cumplidos
        ppto_kilos_al_dia = (ppto_kilos_mes / dias_habiles_totales) * dias_habiles_cumplidos

        total_monto_real = df_p_filtrado['monto_fabricado'].sum()
        total_kilos_real = df_p_filtrado['kl_fab'].sum()
        acumulado_monto_year = df_p_acumulado_year['monto_fabricado'].sum()

        acumulado_ppto_year = 0.0
        if df_ppto is not None:
            try:
                for m_prev in range(1, mes_seleccionado):
                    acumulado_ppto_year += float(df_ppto.iloc[1, m_prev - 1])
                acumulado_ppto_year += ppto_plata_al_dia
            except Exception: pass

        if dias_habiles_cumplidos > 0:
            promedio_diario_pesos = total_monto_real / dias_habiles_cumplidos
        else:
            promedio_diario_pesos = 0.0

        df_meses_anteriores = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] < mes_seleccionado)]
        cant_meses_pasados = mes_seleccionado - 1
        
        if cant_meses_pasados > 0:
            hist_monto_promedio = df_meses_anteriores['monto_fabricado'].sum() / cant_meses_pasados
            hist_kilos_promedio = df_meses_anteriores['kl_fab'].sum() / cant_meses_pasados
        else:
            hist_monto_promedio = 0.0
            hist_kilos_promedio = 0.0

        total_monto_pendiente = 0.0
        total_kilos_pendiente = 0.0
        if df_xfab is not None:
            df_xfab_filtrado = df_xfab[df_xfab['cliente'].astype(str).str.upper() != "SCHAFFNER S.A."]
            total_monto_pendiente = df_xfab_filtrado['monto_x_fab'].sum()
            total_kilos_pendiente = df_xfab_filtrado['kl_x_fab'].sum()

        st.subheader("📌 Cuadro de Mando de Producción")
        
        f1_c1, f1_c2, f1_c3, f1_c4 = st.columns(4)
        f1_c1.metric(label="Monto Total Fabricado Real", value=f"${total_monto_real:,.0f}")
        f1_c2.metric(label="Total Kilos Producidos Real", value=f"{total_kilos_real:,.0f} Kg")
        f1_c3.metric(label="Monto Pendiente por Fabricar", value=f"${total_monto_pendiente:,.0f}")
        f1_c4.metric(label="Kilos Pendientes por Fabricar", value=f"{total_kilos_pendiente:,.0f} Kg")

        st.markdown("---")
        
        f2_c1, f2_c2, f2_c3, f2_c4 = st.columns(4)
        f2_c1.metric(label="Monto Presupuestado al Día", value=f"${ppto_plata_al_dia:,.0f}")
        f2_c2.metric(label="Kilos Presupuestados al Día", value=f"{ppto_kilos_al_dia:,.0f} Kg")
        f2_c3.metric(label="Prod. Promedio Diaria ($)", value=f"${promedio_diario_pesos:,.0f}")
        f2_c4.metric(label="Prod. Promedio Diaria (Kg)", value=f"{total_kilos_real / max(1, dias_habiles_cumplidos):,.0f} Kg")

        st.markdown("---")

        f3_c1, f3_c2, f3_c3, f3_c4 = st.columns(4)
        f3_c1.metric(label="Promedio Mensual Histórico ($)", value=f"${hist_monto_promedio:,.0f}")
        f3_c2.metric(label="Promedio Mensual Histórico (Kg)", value=f"{hist_kilos_promedio:,.0f} Kg")
        f3_c3.metric(label="Monto Acumulado Año (Ene a Fecha)", value=f"${acumulado_monto_year:,.0f}")
        f3_c4.metric(label="Monto Presupuestado Año (Ene a Fecha)", value=f"${acumulado_ppto_year:,.0f}")

        st.markdown("---")

        st.subheader("📈 Evolución Anual y Desviación Presupuestaria ($)")
        mes_limite = hoy_dt.month if ano_seleccionado == hoy_dt.year else 12
        meses_eje = [MESES_NOMBRES[m] for m in range(1, mes_limite + 1)]
        reales_pesos_mes = []
        ppto_pesos_mes = []
        desviacion_absoluta_barras = []
        colores_barras = []

        for m_id in range(1, mes_limite + 1):
            df_m_real = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] == m_id)]
            r_p = df_m_real['monto_fabricado'].sum() if not df_m_real.empty else 0.0
            reales_pesos_mes.append(round(r_p))

            p_p = 0.0
            if df_ppto is not None:
                try: p_p = float(df_ppto.iloc[1, m_id - 1])
                except Exception: pass
            ppto_pesos_mes.append(round(p_p))

            diff = r_p - p_p
            desviacion_absoluta_barras.append(round(abs(diff)))
            colores_barras.append('rgba(46, 204, 113, 0.5)' if diff >= 0 else 'rgba(231, 76, 60, 0.5)')

        fig_avanzado = go.Figure()
        fig_avanzado.add_trace(go.Bar(x=meses_eje, y=desviacion_absoluta_barras, name="Magnitud del Desvío |Real - Ppto|", marker_color=colores_barras))
        fig_avanzado.add_trace(go.Scatter(x=meses_eje, y=reales_pesos_mes, name="Monto Real ($)", mode='lines+markers', line=dict(color='#1f77b4', width=3)))
        fig_avanzado.add_trace(go.Scatter(x=meses_eje, y=ppto_pesos_mes, name="Monto Presupuestado ($)", mode='lines+markers', line=dict(color='#9467bd', width=2, dash='dash')))
        fig_avanzado.update_layout(template="plotly_white", legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0), margin=dict(l=40, r=40, t=100, b=40), height=550)
        fig_avanzado.update_yaxes(title_text="<b>Monto en Dinero ($)</b>", showgrid=True)
        st.plotly_chart(fig_avanzado, use_container_width=True)

# ------------------------------------------------------------------------------
# PESTAÑA PRINCIPAL 2: ESTADO DE RESULTADOS (EERR) CON 4 FILAS DE MÉTRICAS
# ------------------------------------------------------------------------------
with tab2:
    st.subheader("💼 Análisis Financiero y Desviaciones por Línea de Negocio")
    
    sub_tab1, sub_tab2, sub_tab3, sub_tab4, sub_tab5 = st.tabs([
        "📊 Resultado Consolidado", "⚙️ MM", "🏢 Inmob", "🗜️ LiqMP", "💼 Admin"
    ])
    
    # Configuración vinculando cada pestaña a sus respectivos IDs de Filtros de Datos
    sub_tabs_config = [
        (sub_tab1, "Consolidado", "Consolidado"),
        (sub_tab2, "MM", "MM"),
        (sub_tab3, "Inmob", "Inmob"),
        (sub_tab4, "LiqMP", "LiqMP"),
        (sub_tab5, "Adm", "Adm")
    ]
    
    cuentas_rrhh = [
        'mano de obra directa', 'Mano de Obra Indirecta (Jefes, Super. y Bod.)', 
        'Mano de Obra Indirecta (Bod., Desp. y Mant.)', 'Remuneraciones'
    ]

    for current_tab, key_real, key_cc in sub_tabs_config:
        with current_tab:
            df_real_cc = dict_eerr_dfs[key_real]
            
            if df_real_cc is not None:
                # ==============================================================================
                # 1. SEGMENTACIÓN DE DATOS (MES ACTUAL VS ACUMULADOS)
                # ==============================================================================
                # Filtros Reales
                df_real_mes = df_real_cc[(df_real_cc['Año'] == ano_seleccionado) & (df_real_cc['Mes'] == mes_seleccionado)]
                df_real_acum = df_real_cc[(df_real_cc['Año'] == ano_seleccionado) & (df_real_cc['Mes'] <= mes_seleccionado)]
                
                # Filtros Presupuestarios (Desde la nueva hoja Ppto_Consolidado)
                df_ppto_cc = pd.DataFrame()
                df_ppto_mes = pd.DataFrame()
                df_ppto_acum = pd.DataFrame()
                
                if df_ppto_eerr is not None:
                    df_ppto_cc = df_ppto_eerr[(df_ppto_eerr['Año'] == ano_seleccionado) & (df_ppto_eerr['Centro de Costo'] == key_cc)]
                    df_ppto_mes = df_ppto_cc[df_ppto_cc['Mes'] == mes_seleccionado]
                    df_ppto_acum = df_ppto_cc[df_ppto_cc['Mes'] <= mes_seleccionado]

                # Helper interno para extraer los montos limpios
                def calc_métricas_eerr(df_origen):
                    if df_origen.empty:
                        return 0, 0, 0, 0, 0, 0
                    
                    ing_exp = df_origen[df_origen['Cuenta'] == 'Subtotal Ingresos Explotación']['Monto'].sum()
                    res_oper = df_origen[df_origen['Cuenta'] == 'Resultado Operacional']['Monto'].sum()
                    ebitda_v = df_origen[df_origen['Cuenta'] == 'EBITDA']['Monto'].sum()
                    rrhh = df_origen[df_origen['Cuenta'].isin(cuentas_rrhh)]['Monto'].sum()
                    
                    mat_prima = df_origen[df_origen['Cuenta'] == 'Materia Prima Nacional']['Monto'].sum()
                    g_div = df_origen[df_origen['Cuenta'] == 'Subtotal Gastos Explotación por Div.']['Monto'].sum()
                    
                    m_mp = ((1 + (mat_prima / ing_exp)) * 100) if ing_exp != 0 else 0.0
                    m_dir = ((1 + (g_div / ing_exp)) * 100) if ing_exp != 0 else 0.0
                    
                    return ing_exp, res_oper, ebitda_v, rrhh, m_mp, m_dir

                # Ejecutar cálculos para las 4 dimensiones
                r_mes_ing, r_mes_res, r_mes_eb, r_mes_rh, r_mes_m1, r_mes_m2 = calc_métricas_eerr(df_real_mes)
                p_mes_ing, p_mes_res, p_mes_eb, p_mes_rh, p_mes_m1, p_mes_m2 = calc_métricas_eerr(df_ppto_mes)
                r_ac_ing,  r_ac_res,  r_ac_eb,  r_ac_rh,  r_ac_m1,  r_ac_m2  = calc_métricas_eerr(df_real_acum)
                p_ac_ing,  p_ac_res,  p_ac_eb,  p_ac_rh,  p_ac_m1,  p_ac_m2  = calc_métricas_eerr(df_ppto_acum)

                # ==============================================================================
                # 2. RENDERIZACIÓN DE LAS 4 FILAS REQUERIDAS
                # ==============================================================================
                
                # --- FILA 1: REALES DEL MES SELECCIONADO ---
                st.markdown(f"#### 📅 1. Resultado Real del Mes ({mes_nombre_sel})")
                c1, c2, c3, c4, c5, c6 = st.columns(6)
                c1.metric("Ingresos Explotación", f"${r_mes_ing:,.0f}")
                c2.metric("Resultado Operacional", f"${r_mes_res:,.0f}")
                c3.metric("EBITDA", f"${r_mes_eb:,.0f}")
                #c4.metric("Gasto RRHH Total", f"${r_mes_rh:,.0f}")
                #c5.metric("Margen Materia Prima", f"{r_mes_m1:,.0f}%" if r_mes_ing != 0 else "N/A")
                c6.metric("Margen Directo", f"{r_mes_m2:,.0f}%" if r_mes_ing != 0 else "N/A")
                
                st.markdown("---")
                
                # --- FILA 2: PRESUPUESTO DEL MES SELECCIONADO (NUEVA) ---
                st.markdown(f"#### 🎯 2. Presupuesto Asignado del Mes ({mes_nombre_sel})")
                cp1, cp2, cp3, cp4, cp5, cp6 = st.columns(6)
                cp1.metric("Ingresos Explotación Ppto", f"${p_mes_ing:,.0f}")
                cp2.metric("Resultado Operacional Ppto", f"${p_mes_res:,.0f}")
                cp3.metric("EBITDA Ppto", f"${p_mes_eb:,.0f}")
                #cp4.metric("Gasto RRHH Ppto", f"${p_mes_rh:,.0f}")
                #cp5.metric("Margen Mat. Prima Ppto", f"{p_mes_m1:,.0f}%" if p_mes_ing != 0 else "N/A")
                cp6.metric("Margen Directo Ppto", f"{p_mes_m2:,.0f}%" if p_mes_ing != 0 else "N/A")

                st.markdown("---")
                
                # --- FILA 3: REALES ACUMULADOS A LA FECHA (NUEVA) ---
                st.markdown(f"#### 📈 3. Resultado Real Acumulado del Año (Ene a {mes_nombre_sel})")
                ca1, ca2, ca3, ca4, ca5, ca6 = st.columns(6)
                ca1.metric("Ingresos Exp. Acum Real", f"${r_ac_ing:,.0f}")
                ca2.metric("Res. Operacional Acum Real", f"${r_ac_res:,.0f}")
                ca3.metric("EBITDA Acum Real", f"${r_ac_eb:,.0f}")
                #ca4.metric("Gasto RRHH Acum Real", f"${r_ac_rh:,.0f}")
                #ca5.metric("Margen Mat. Prima Acum Real", f"{r_ac_m1:,.0f}%" if r_ac_ing != 0 else "N/A")
                ca6.metric("Margen Directo Acum Real", f"{r_ac_m2:,.0f}%" if r_ac_ing != 0 else "N/A")

                st.markdown("---")
                
                # --- FILA 4: PRESUPUESTO ACUMULADO A LA FECHA (NUEVA) ---
                st.markdown(f"#### 🏁 4. Presupuesto Acumulado del Año (Ene a {mes_nombre_sel})")
                cap1, cap2, cap3, cap4, cap5, cap6 = st.columns(6)
                cap1.metric("Ingresos Exp. Acum Ppto", f"${p_ac_ing:,.0f}")
                cap2.metric("Res. Operacional Acum Ppto", f"${p_ac_res:,.0f}")
                cap3.metric("EBITDA Acum Ppto", f"${p_ac_eb:,.0f}")
                #cap4.metric("Gasto RRHH Acum Ppto", f"${p_ac_rh:,.0f}")
                #cap5.metric("Margen Mat. Prima Acum Ppto", f"{p_ac_m1:,.0f}%" if p_ac_ing != 0 else "N/A")
                cap6.metric("Margen Directo Acum Ppto", f"{p_ac_m2:,.0f}%" if p_ac_ing != 0 else "N/A")

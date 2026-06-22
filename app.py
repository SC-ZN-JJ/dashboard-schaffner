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

# --- CARGA DE DATOS: PESTAÑA PPTO ---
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

# --- CARGA DE DATOS: BASE_DATOS_EERR ---
@st.cache_data
def cargar_datos_eerr():
    try:
        df = pd.read_excel("Produccion Mensual.xlsx", sheet_name="Base_Datos_EERR", engine="openpyxl")
        df.columns = df.columns.astype(str).str.strip()
        df['Fecha'] = pd.to_datetime(df['Fecha'])
        df['Año'] = df['Fecha'].dt.year
        df['Mes'] = df['Fecha'].dt.month
        df['Cuenta'] = df['Cuenta'].astype(str).str.strip()
        return df
    except Exception as e:
        st.error(f"Error al cargar 'Base_Datos_EERR': {e}")
        return None

# Carga global e inicial
df_prod = cargar_datos_produccion()
df_ppto = cargar_datos_ppto()
df_xfab = cargar_datos_por_fabricar()
df_eerr = cargar_datos_eerr()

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

# TÍTULO DINÁMICO (Mes - Año)
st.title(f"📊 Panel Corporativo de Control ({mes_nombre_sel} - {ano_seleccionado})")

# ==============================================================================
# CREACIÓN DE LAS PESTAÑAS (TABS)
# ==============================================================================
tab1, tab2 = st.tabs(["🏭 Control de Producción", "📈 Estado de Resultados (EERR)"])

# ------------------------------------------------------------------------------
# PESTAÑA 1: DASHBOARD DE PRODUCCIÓN
# ------------------------------------------------------------------------------
with tab1:
    if df_prod is not None:
        # Filtrado del mes seleccionado y del año acumulado
        df_p_filtrado = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] == mes_seleccionado)]
        df_p_acumulado_year = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] <= mes_seleccionado)]
        
        # 1. CÁLCULO DE DÍAS HÁBILES (Lunes a Viernes)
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

        # 2. PROCESAMIENTO PLANIFICACIÓN DE LA HOJA "PPTO"
        ppto_plata_mes = 0.0
        ppto_kilos_mes = 0.0
        
        if df_ppto is not None:
            try:
                col_idx = mes_seleccionado - 1
                ppto_plata_mes = float(df_ppto.iloc[1, col_idx])
                ppto_kilos_mes = float(df_ppto.iloc[2, col_idx])
            except Exception:
                pass
        
        ppto_plata_al_dia = (ppto_plata_mes / dias_habiles_totales) * dias_habiles_cumplidos
        ppto_kilos_al_dia = (ppto_kilos_mes / dias_habiles_totales) * dias_habiles_cumplidos

        # 3. CÁLCULO DE VALORES REALES ACUMULADOS AL MES SELECCIONADO
        total_monto_real = df_p_filtrado['monto_fabricado'].sum()
        total_kilos_real = df_p_filtrado['kl_fab'].sum()

        # TOTAL ACUMULADO DESDE ENERO HASTA LA FECHA DEL INFORME
        acumulado_monto_year = df_p_acumulado_year['monto_fabricado'].sum()
        acumulado_kilos_year = df_p_acumulado_year['kl_fab'].sum()

        # 4. PRODUCCIÓN PROMEDIO DIARIA
        if dias_habiles_cumplidos > 0:
            promedio_diario_pesos = total_monto_real / dias_habiles_cumplidos
            promedio_diario_kilos = total_kilos_real / dias_habiles_cumplidos
        else:
            promedio_diario_pesos = 0.0
            promedio_diario_kilos = 0.0

        # 5. PROMEDIO MENSUAL PRODUCIDO HISTÓRICO (Hasta el mes anterior)
        df_meses_anteriores = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] < mes_seleccionado)]
        cant_meses_pasados = mes_seleccionado - 1
        
        if cant_meses_pasados > 0:
            hist_monto_promedio = df_meses_anteriores['monto_fabricado'].sum() / cant_meses_pasados
            hist_kilos_promedio = df_meses_anteriores['kl_fab'].sum() / cant_meses_pasados
        else:
            hist_monto_promedio = 0.0
            hist_kilos_promedio = 0.0

        # 6. CANTIDAD PENDIENTE POR FABRICAR (Excluyendo SCHAFFNER S.A.)
        total_monto_pendiente = 0.0
        total_kilos_pendiente = 0.0
        if df_xfab is not None:
            df_xfab_filtrado = df_xfab[df_xfab['cliente'].astype(str).str.upper() != "SCHAFFNER S.A."]
            total_monto_pendiente = df_xfab_filtrado['monto_x_fab'].sum()
            total_kilos_pendiente = df_xfab_filtrado['kl_x_fab'].sum()

        # ==============================================================================
        # DISEÑO DEL PANEL DE INDICADORES (MÉTRICAS)
        # ==============================================================================
        st.subheader("📌 Cuadro de Mando de Production")
        
        # FILA 1: Acumulados Reales y Pendientes
        f1_c1, f1_c2, f1_c3, f1_c4 = st.columns(4)
        f1_c1.metric(label="Monto Total Fabricado Real", value=f"${total_monto_real:,.2f}")
        f1_c2.metric(label="Total Kilos Producidos Real", value=f"{total_kilos_real:,.2f} Kg")
        f1_c3.metric(label="Monto Pendiente por Fabricar", value=f"${total_monto_pendiente:,.2f}")
        f1_c4.metric(label="Kilos Pendientes por Fabricar", value=f"{total_kilos_pendiente:,.2f} Kg")

        st.markdown("---")
        
        # FILA 2: Presupuestos al Día y Promedios Diarios Reales
        f2_c1, f2_c2, f2_c3, f2_c4 = st.columns(4)
        f2_c1.metric(label="Monto Presupuestado al Día", value=f"${ppto_plata_al_dia:,.2f}")
        f2_c2.metric(label="Kilos Presupuestados al Día", value=f"{ppto_kilos_al_dia:,.2f} Kg")
        f2_c3.metric(label="Prod. Promedio Diaria ($)", value=f"${promedio_diario_pesos:,.2f}")
        f2_c4.metric(label="Prod. Promedio Diaria (Kg)", value=f"{total_kilos_real / max(1, dias_habiles_cumplidos):,.2f} Kg")

        st.markdown("---")

        # FILA 3: Promedios Mensuales Históricos y TOTAL ACUMULADO DEL AÑO
        f3_c1, f3_c2, f3_c3, f3_c4 = st.columns(4)
        f3_c1.metric(label="Promedio Mensual Histórico ($)", value=f"${hist_monto_promedio:,.2f}")
        f3_c2.metric(label="Promedio Mensual Histórico (Kg)", value=f"{hist_kilos_promedio:,.2f} Kg")
        f3_c3.metric(label="Monto Acumulado Año (Ene a Fecha)", value=f"${acumulado_monto_year:,.2f}")
        f3_c4.metric(label="Kilos Acumulados Año (Ene a Fecha)", value=f"{acumulado_kilos_year:,.2f} Kg")

        st.markdown("---")

        # ==============================================================================
        # PROCESAMIENTO DE DATOS HASTA EL MES EN CURSO (CAMBIO SOLICITADO)
        # ==============================================================================
        st.subheader("📈 Evolución Anual y Desviación Presupuestaria ($)")

        # Si es el año actual, acotar el gráfico hasta el mes de hoy. Si es un año viejo, mostrar los 12 meses.
        mes_limite = hoy_dt.month if ano_seleccionado == hoy_dt.year else 12

        meses_eje = [MESES_NOMBRES[m] for m in range(1, mes_limite + 1)]
        reales_pesos_mes = []
        ppto_pesos_mes = []
        desviacion_absoluta_barras = []
        colores_barras = []

        for m_id in range(1, mes_limite + 1):
            # 1. Extraer reales
            df_m_real = df_prod[(df_prod['Año'] == ano_seleccionado) & (df_prod['Mes'] == m_id)]
            r_p = df_m_real['monto_fabricado'].sum() if not df_m_real.empty else 0.0
            reales_pesos_mes.append(r_p)

            # 2. Extraer presupuestos
            p_p = 0.0
            if df_ppto is not None:
                try:
                    p_p = float(df_ppto.iloc[1, m_id - 1])
                except Exception:
                    pass
            ppto_pesos_mes.append(p_p)

            # 3. Desviación en valor absoluto y color dinámico
            diff = r_p - p_p
            desviacion_absoluta_barras.append(abs(diff))
            
            if diff >= 0:
                colores_barras.append('rgba(46, 204, 113, 0.5)') # Verde
            else:
                colores_barras.append('rgba(231, 76, 60, 0.5)')  # Rojo

        # CONSTRUCCIÓN DEL GRÁFICO
        fig_avanzado = go.Figure()

        # Barras de Desviación Absoluta
        fig_avanzado.add_trace(
            go.Bar(
                x=meses_eje, y=desviacion_absoluta_barras, 
                name="Magnitud del Desvío |Real - Ppto|",
                marker_color=colores_barras
            )
        )

        # Línea de Monto Real
        fig_avanzado.add_trace(
            go.Scatter(
                x=meses_eje, y=reales_pesos_mes, name="Monto Real ($)",
                mode='lines+markers', line=dict(color='#1f77b4', width=3)
            )
        )

        # Línea de Monto Presupuestado
        fig_avanzado.add_trace(
            go.Scatter(
                x=meses_eje, y=ppto_pesos_mes, name="Monto Presupuestado ($)",
                mode='lines+markers', line=dict(color='#9467bd', width=2, dash='dash')
            )
        )

        fig_avanzado.update_layout(
            template="plotly_white",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
            margin=dict(l=40, r=40, t=100, b=40),
            height=550
        )
        fig_avanzado.update_yaxes(title_text="<b>Monto en Dinero ($)</b>", showgrid=True)
        st.plotly_chart(fig_avanzado, use_container_width=True)

# ------------------------------------------------------------------------------
# PESTAÑA 2: DASHBOARD DE ESTADO DE RESULTADOS (EERR)
# ------------------------------------------------------------------------------
with tab2:
    if df_eerr is not None:
        df_e_filtrado = df_eerr[(df_eerr['Año'] == ano_seleccionado) & (df_eerr['Mes'] == mes_seleccionado)]
        
        if df_e_filtrado.empty:
            st.warning("No hay registros financieros en el Estado de Resultados para este período.")
        else:
            def obtener_monto_cuenta(lista_cuentas):
                return df_e_filtrado[df_e_filtrado['Cuenta'].isin(lista_cuentas)]['Monto'].sum()

            ingresos_explotacion = obtener_monto_cuenta(['Ingresos Explotación'])
            resultado_operacional = obtener_monto_cuenta(['Resultado Operacional'])
            ebitda = obtener_monto_cuenta(['EBITDA'])
            
            cuentas_rrhh = [
                'mano de obra directa', 
                'Mano de Obra Indirecta (Jefes, Super. y Bod.)', 
                'Mano de Obra Indirecta (Bod., Desp. y Mant.)', 
                'Remuneraciones'
            ]
            gasto_rrhh = obtener_monto_cuenta(cuentas_rrhh)

            materia_prima_nac = obtener_monto_cuenta(['Materia Prima Nacional'])
            gastos_explotacion_div = obtener_monto_cuenta(['Gastos Explotación por División'])

            if ingresos_explotacion != 0:
                margen_materia_prima = 1 + (materia_prima_nac / ingresos_explotacion)
                margen_directo = 1 + (gastos_explotacion_div / ingresos_explotacion)
            else:
                margen_materia_prima = 0.0
                margen_directo = 0.0

            st.subheader(f"Resumen Financiero EERR")
            
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Ingresos Explotación", f"${ingresos_explotacion:,.2f}")
            c2.metric("Resultado Operacional", f"${resultado_operacional:,.2f}")
            c3.metric("EBITDA", f"${ebitda:,.2f}")
            c4.metric("Gasto RRHH Total", f"${gasto_rrhh:,.2f}")

            st.markdown("---")
            st.subheader("🎯 Ratios y Márgenes del Periodo")
            r1, r2 = st.columns(2)
            r1.metric("Margen Materia Prima", f"{margen_materia_prima:,.2f}%" if margen_materia_prima != 0 else "N/A")
            r2.metric("Margen Directo", f"{margen_directo:,.2f}%" if margen_directo != 0 else "N/A")
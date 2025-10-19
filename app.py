import streamlit as st
import pandas as pd
import numpy as np
from datetime import datetime, date
import os

# Configuración de la página
st.set_page_config(
    page_title="Control de Liquidaciones y Facturación",
    page_icon="✅",
    layout="wide"
)

# Ruta del archivo Excel
RUTA_EXCEL = 'CONTROL_DE_LIQUIDACIONES_Y_FACTURACION.xlsx'

# Columnas base
COLUMNAS_BASE = [
    "ID", "Concepto", "Nombre",
    "fecha_devolucion", "fecha_ingreso", "fecha_liquidacion",
    "fecha_entrega", "fecha_doc", "fecha_registro", "fecha_pago",
    "Ultima_Edicion", "Dias_transcurridos"
]

# Inicializar archivo Excel
def inicializar_excel():
    if not os.path.exists(RUTA_EXCEL):
        df = pd.DataFrame(columns=COLUMNAS_BASE)
        df.to_excel(RUTA_EXCEL, index=False)
    else:
        df = pd.read_excel(RUTA_EXCEL)
        for col in COLUMNAS_BASE:
            if col not in df.columns:
                df[col] = np.nan
        df.to_excel(RUTA_EXCEL, index=False)

# Leer datos
def leer_datos():
    try:
        df = pd.read_excel(RUTA_EXCEL)
        for col in COLUMNAS_BASE:
            if col not in df.columns:
                df[col] = np.nan
        return df
    except:
        return pd.DataFrame(columns=COLUMNAS_BASE)

# Guardar datos
def guardar_datos(df):
    df.to_excel(RUTA_EXCEL, index=False)

# Obtener IDs y conceptos
def obtener_ids_conceptos():
    df = leer_datos()
    ids = df["ID"].dropna().astype(str).tolist()
    conceptos = sorted(set(df["Concepto"].dropna().astype(str).tolist()))
    return ids, conceptos

# Calcular días transcurridos
def calcular_dias(df):
    for idx in df.index:
        ultima_ed = df.at[idx, "Ultima_Edicion"]
        if pd.notna(ultima_ed):
            try:
                if isinstance(ultima_ed, str):
                    fecha = datetime.strptime(ultima_ed, "%d/%m/%Y").date()
                else:
                    fecha = ultima_ed
                df.at[idx, "Dias_transcurridos"] = (date.today() - fecha).days
            except:
                df.at[idx, "Dias_transcurridos"] = np.nan
    return df

# Formatear fechas
def formatear_fechas(df):
    cols_fecha = ["fecha_devolucion", "fecha_ingreso", "fecha_entrega",
                  "fecha_liquidacion", "fecha_doc", "fecha_registro", 
                  "fecha_pago", "Ultima_Edicion"]
    for col in cols_fecha:
        if col in df.columns:
            df[col] = df[col].apply(
                lambda x: x.strftime("%d/%m/%Y") if pd.notna(x) and isinstance(x, (date, datetime)) else x
            )
    return df

# Inicializar
inicializar_excel()

# Título principal
st.title("✅ CONTROL DE LIQUIDACIONES Y FACTURACIÓN")
st.markdown("---")

# Sidebar para selección de usuario
st.sidebar.header("🔐 Acceso al Sistema")
usuario = st.sidebar.selectbox(
    "Seleccione su perfil:",
    ["CIRCULACION", "ALMACEN", "CONTABILIDAD", "TESORERIA"]
)

# Variable de sesión para autenticación
if 'autenticado' not in st.session_state:
    st.session_state.autenticado = False

# Autenticación para CIRCULACION
if usuario == "CIRCULACION":
    if not st.session_state.autenticado:
        st.sidebar.markdown("### 🔑 Ingrese su clave")
        clave = st.sidebar.text_input("Clave:", type="password")
        if st.sidebar.button("Ingresar"):
            if clave == "ANALISTACIRCULACION":
                st.session_state.autenticado = True
                st.sidebar.success("✅ Acceso concedido")
                st.rerun()
            else:
                st.sidebar.error("❌ Clave incorrecta")
        st.stop()
    else:
        st.sidebar.success("✅ Sesión activa: CIRCULACIÓN")
        if st.sidebar.button("Cerrar sesión"):
            st.session_state.autenticado = False
            st.rerun()
else:
    st.sidebar.info(f"📋 Sesión activa: {usuario}")

# Tabs principales
if usuario == "CIRCULACION" and st.session_state.autenticado:
    tab1, tab2, tab3 = st.tabs(["📝 Gestión de Datos", "🔍 Visualización", "📊 Datos Completos"])
else:
    tab1, tab2 = st.tabs(["📝 Actualización de Datos", "🔍 Visualización"])

# TAB 1: Gestión/Actualización de Datos
with tab1:
    st.header("📝 Formulario de Datos")
    
    df = leer_datos()
    ids_existentes, conceptos_existentes = obtener_ids_conceptos()
    
    col1, col2 = st.columns(2)
    
    # Columna 1: Datos básicos
    with col1:
        st.subheader("Datos Principales")
        
        if usuario == "CIRCULACION":
            # CIRCULACION puede crear nuevos IDs
            opcion_id = st.radio("Seleccione opción:", ["Nuevo ID", "ID Existente"])
            if opcion_id == "Nuevo ID":
                id_valor = st.text_input("🆔 Nuevo ID:", key="nuevo_id")
                id_seleccionado = None
            else:
                id_seleccionado = st.selectbox("🆔 ID Existente:", [""] + ids_existentes)
                id_valor = id_seleccionado
        else:
            # Otros usuarios solo editan IDs existentes
            id_seleccionado = st.selectbox("🆔 Seleccione ID:", [""] + ids_existentes)
            id_valor = id_seleccionado
        
        # Cargar datos si se selecciona un ID existente
        fila_actual = None
        if id_valor and id_valor in ids_existentes:
            fila_actual = df.loc[df["ID"].astype(str) == str(id_valor)].iloc[0]
        
        nombre_valor = st.text_input(
            "👤 Nombre:", 
            value=fila_actual["Nombre"] if fila_actual is not None and pd.notna(fila_actual.get("Nombre")) else ""
        )
        
        # Concepto
        if usuario == "CIRCULACION":
            st.markdown("**🧾 Concepto:**")
            col_concepto1, col_concepto2 = st.columns(2)
            with col_concepto1:
                concepto_existente = st.selectbox(
                    "Seleccionar existente:",
                    [""] + conceptos_existentes,
                    index=0 if fila_actual is None else (conceptos_existentes.index(fila_actual["Concepto"]) + 1 if pd.notna(fila_actual.get("Concepto")) and fila_actual["Concepto"] in conceptos_existentes else 0)
                )
            with col_concepto2:
                concepto_nuevo = st.text_input("O crear nuevo:")
            concepto_valor = concepto_nuevo if concepto_nuevo else concepto_existente
        else:
            concepto_valor = st.selectbox(
                "🧾 Concepto:",
                [""] + conceptos_existentes,
                index=0 if fila_actual is None else (conceptos_existentes.index(fila_actual["Concepto"]) + 1 if pd.notna(fila_actual.get("Concepto")) and fila_actual["Concepto"] in conceptos_existentes else 0)
            )
    
    # Columna 2: Fechas
    with col2:
        st.subheader("Fechas")
        
        def parsear_fecha(valor):
            if pd.isna(valor) or valor == "":
                return None
            if isinstance(valor, str):
                try:
                    return datetime.strptime(valor, "%d/%m/%Y").date()
                except:
                    return None
            if isinstance(valor, (date, datetime)):
                return valor if isinstance(valor, date) else valor.date()
            return None
        
        # Fechas según usuario
        if usuario == "CIRCULACION":
            fecha_dev = st.date_input("📦 Fecha devolución:", value=parsear_fecha(fila_actual.get("fecha_devolucion")) if fila_actual is not None else None)
            fecha_ing = st.date_input("🏢 Fecha ingreso:", value=parsear_fecha(fila_actual.get("fecha_ingreso")) if fila_actual is not None else None)
            fecha_ent = st.date_input("📤 Fecha conformidad:", value=parsear_fecha(fila_actual.get("fecha_entrega")) if fila_actual is not None else None)
            fecha_liq = st.date_input("📃 Fecha liquidación:", value=parsear_fecha(fila_actual.get("fecha_liquidacion")) if fila_actual is not None else None)
            fecha_doc_val = st.date_input("📑 Fecha envío doc:", value=parsear_fecha(fila_actual.get("fecha_doc")) if fila_actual is not None else None)
            fecha_reg = st.date_input("🧾 Fecha registro:", value=parsear_fecha(fila_actual.get("fecha_registro")) if fila_actual is not None else None)
            fecha_pag = st.date_input("💰 Fecha pago:", value=parsear_fecha(fila_actual.get("fecha_pago")) if fila_actual is not None else None)
            fecha_ult = st.date_input("🕓 Última edición:", value=parsear_fecha(fila_actual.get("Ultima_Edicion")) if fila_actual is not None else date.today())
        elif usuario == "ALMACEN":
            fecha_dev = st.date_input("📦 Fecha devolución:", value=parsear_fecha(fila_actual.get("fecha_devolucion")) if fila_actual is not None else None)
            fecha_ing = st.date_input("🏢 Fecha ingreso:", value=parsear_fecha(fila_actual.get("fecha_ingreso")) if fila_actual is not None else None)
            fecha_ent = st.date_input("📤 Fecha conformidad:", value=parsear_fecha(fila_actual.get("fecha_entrega")) if fila_actual is not None else None)
        elif usuario == "CONTABILIDAD":
            fecha_reg = st.date_input("🧾 Fecha registro:", value=parsear_fecha(fila_actual.get("fecha_registro")) if fila_actual is not None else None)
        elif usuario == "TESORERIA":
            fecha_pag = st.date_input("💰 Fecha pago:", value=parsear_fecha(fila_actual.get("fecha_pago")) if fila_actual is not None else None)
    
    st.markdown("---")
    
    # Botones de acción
    col_btn1, col_btn2, col_btn3 = st.columns([1, 1, 4])
    with col_btn1:
        guardar_btn = st.button("💾 Guardar Datos", type="primary")
    with col_btn2:
        if usuario == "CIRCULACION":
            eliminar_btn = st.button("🗑️ Eliminar ID", type="secondary")
    
    # Procesar guardado
    if guardar_btn:
        if not id_valor:
            st.error("❌ Debe ingresar o seleccionar un ID")
        elif not concepto_valor:
            st.error("❌ Debe ingresar un concepto")
        else:
            df = leer_datos()
            
            # Buscar o crear fila
            if str(id_valor) in df["ID"].astype(str).values:
                idx = df.index[df["ID"].astype(str) == str(id_valor)][0]
            else:
                df.loc[len(df)] = np.nan
                idx = len(df) - 1
            
            # Actualizar datos básicos
            df.at[idx, "ID"] = id_valor
            df.at[idx, "Nombre"] = nombre_valor
            df.at[idx, "Concepto"] = concepto_valor
            
            # Actualizar fechas según usuario
            if usuario == "CIRCULACION":
                df.at[idx, "fecha_devolucion"] = fecha_dev
                df.at[idx, "fecha_ingreso"] = fecha_ing
                df.at[idx, "fecha_entrega"] = fecha_ent
                df.at[idx, "fecha_liquidacion"] = fecha_liq
                df.at[idx, "fecha_doc"] = fecha_doc_val
                df.at[idx, "fecha_registro"] = fecha_reg
                df.at[idx, "fecha_pago"] = fecha_pag
                df.at[idx, "Ultima_Edicion"] = fecha_ult
            elif usuario == "ALMACEN":
                df.at[idx, "fecha_devolucion"] = fecha_dev
                df.at[idx, "fecha_ingreso"] = fecha_ing
                df.at[idx, "fecha_entrega"] = fecha_ent
                df.at[idx, "Ultima_Edicion"] = date.today()
            elif usuario == "CONTABILIDAD":
                df.at[idx, "fecha_registro"] = fecha_reg
                df.at[idx, "Ultima_Edicion"] = date.today()
            elif usuario == "TESORERIA":
                df.at[idx, "fecha_pago"] = fecha_pag
                df.at[idx, "Ultima_Edicion"] = date.today()
            
            # Formatear y calcular
            df = formatear_fechas(df)
            df = calcular_dias(df)
            guardar_datos(df)
            
            st.success(f"✅ Datos guardados correctamente por {usuario}")
            st.rerun()
    
    # Procesar eliminación
    if usuario == "CIRCULACION" and 'eliminar_btn' in locals() and eliminar_btn:
        if not id_valor or id_valor not in ids_existentes:
            st.error("⚠️ Debe seleccionar un ID existente para eliminar")
        else:
            df = leer_datos()
            df = df[df["ID"].astype(str) != str(id_valor)].reset_index(drop=True)
            guardar_datos(df)
            st.success(f"🗑️ ID '{id_valor}' eliminado correctamente")
            st.rerun()

# TAB 2: Visualización
with tab2:
    st.header("🔍 Visualización de Flujo")
    
    df = leer_datos()
    ids_existentes, _ = obtener_ids_conceptos()
    
    id_visualizar = st.selectbox("Seleccione ID para visualizar:", [""] + ids_existentes, key="viz_id")
    
    if id_visualizar:
        fila = df.loc[df["ID"].astype(str) == str(id_visualizar)]
        if not fila.empty:
            fila = fila.iloc[0]
            
            # Información general
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("🆔 ID", fila.get("ID", "—"))
                st.metric("👤 Nombre", fila.get("Nombre", "—"))
            with col2:
                st.metric("🧾 Concepto", fila.get("Concepto", "—"))
                st.metric("🕓 Última Edición", fila.get("Ultima_Edicion", "—"))
            with col3:
                dias = fila.get("Dias_transcurridos", np.nan)
                if pd.notna(dias):
                    color = "🔴" if dias > 10 else "🟢"
                    st.metric("📅 Días Transcurridos", f"{color} {int(dias)} días")
                else:
                    st.metric("📅 Días Transcurridos", "Sin registro")
            
            st.markdown("---")
            
            # Tabla de etapas
            etapas = [
                ("📦 Devolución", fila.get("fecha_devolucion"), "ALMACÉN"),
                ("🏢 Ingreso", fila.get("fecha_ingreso"), "ALMACÉN"),
                ("📃 Liquidación", fila.get("fecha_liquidacion"), "CIRCULACIÓN"),
                ("📤 Entrega", fila.get("fecha_entrega"), "ALMACÉN"),
                ("📑 Envío Doc", fila.get("fecha_doc"), "CIRCULACIÓN"),
                ("🧾 Registro", fila.get("fecha_registro"), "CONTABILIDAD"),
                ("💰 Pago", fila.get("fecha_pago"), "TESORERÍA"),
            ]
            
            st.subheader("📋 Estado de Etapas")
            
            completadas = 0
            for etapa, valor, responsable in etapas:
                col_etapa, col_fecha, col_resp = st.columns([2, 2, 2])
                with col_etapa:
                    st.write(etapa)
                with col_fecha:
                    if pd.notna(valor) and str(valor).strip():
                        st.success(f"✅ {valor}")
                        completadas += 1
                    else:
                        st.error("❌ PENDIENTE")
                with col_resp:
                    st.info(responsable)
            
            # Barra de progreso
            progreso = int((completadas / len(etapas)) * 100)
            st.markdown("---")
            st.subheader("📊 Progreso General")
            st.progress(progreso / 100)
            st.write(f"**{progreso}%** completado ({completadas}/{len(etapas)} etapas)")

# TAB 3: Datos completos (solo CIRCULACION)
if usuario == "CIRCULACION" and st.session_state.autenticado:
    with tab3:
        st.header("📊 Tabla Completa de Datos")
        df = leer_datos()
        df = calcular_dias(df)
        
        if not df.empty:
            # Filtros
            col_f1, col_f2 = st.columns(2)
            with col_f1:
                conceptos_filtro = st.multiselect(
                    "Filtrar por Concepto:",
                    options=df["Concepto"].dropna().unique().tolist()
                )
            with col_f2:
                dias_filtro = st.slider("Días transcurridos:", 0, 100, (0, 100))
            
            # Aplicar filtros
            df_filtrado = df.copy()
            if conceptos_filtro:
                df_filtrado = df_filtrado[df_filtrado["Concepto"].isin(conceptos_filtro)]
            df_filtrado = df_filtrado[
                (df_filtrado["Dias_transcurridos"].fillna(0) >= dias_filtro[0]) &
                (df_filtrado["Dias_transcurridos"].fillna(0) <= dias_filtro[1])
            ]
            
            st.dataframe(df_filtrado, use_container_width=True, height=400)
            
            # Botón de descarga
            csv = df_filtrado.to_csv(index=False).encode('utf-8')
            st.download_button(
                label="📥 Descargar CSV",
                data=csv,
                file_name=f"liquidaciones_{date.today()}.csv",
                mime="text/csv"
            )
        else:
            st.info("No hay datos registrados aún")

# Footer
st.markdown("---")
st.markdown(
    "<div style='text-align: center; color: gray;'>Sistema de Control de Liquidaciones v1.0 | Desarrollado con Streamlit</div>",
    unsafe_allow_html=True
)
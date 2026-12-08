import streamlit as st
import pandas as pd
from supabase import create_client, Client

st.set_page_config(page_title="Flota y Operadores - TRM ERP", layout="wide")

# Conexión segura a Supabase usando tus Secrets
@st.cache_resource
def init_connection() -> Client:
    url = st.secrets["SUPABASE_URL"]
    key = st.secrets["SUPABASE_KEY"]
    return create_client(url, key)

supabase = init_connection()

st.title("🚛 Catálogo de Flota y Operadores")
st.markdown("Administra tus unidades y choferes conectados en tiempo real a tu base de datos.")

tab1, tab2 = st.tabs(["🚚 Unidades (Camiones)", "👷 Operadores"])

# --- PESTAÑA 1: UNIDADES ---
with tab1:
    col1, col2 = st.columns([1, 2])
    
    with col1:
        st.subheader("Registrar Unidad")
        with st.form("form_unidad", clear_on_submit=True):
            economico = st.text_input("Número Económico (ej. TRM-01)*")
            placas = st.text_input("Placas*")
            tipo_unidad = st.selectbox("Tipo de Unidad", ["Tractocamión", "Torton", "Rabón", "Camioneta 3.5T", "Caja Seca", "Plataforma"])
            marca_modelo = st.text_input("Marca y Modelo (ej. Kenworth T680 2022)")
            aseguradora = st.text_input("Aseguradora (para Carta Porte)")
            poliza = st.text_input("Número de Póliza")
            
            submitted = st.form_submit_button("Guardar Unidad", type="primary")
            if submitted:
                if economico and placas:
                    data = {
                        "economico": economico.upper(),
                        "placas": placas.upper(),
                        "tipo_unidad": tipo_unidad,
                        "marca_modelo": marca_modelo,
                        "aseguradora": aseguradora,
                        "poliza_seguro": poliza
                    }
                    supabase.table("unidades").insert(data).execute()
                    st.success(f"¡Unidad {economico} guardada en la nube!")
                    st.rerun()
                else:
                    st.error("El Número Económico y las Placas son obligatorios.")

    with col2:
        st.subheader("Unidades Registradas")
        res_unidades = supabase.table("unidades").select("*").order("id", desc=True).execute()
        if res_unidades.data:
            df_u = pd.DataFrame(res_unidades.data)
            columnas_ver = ["economico", "placas", "tipo_unidad", "marca_modelo", "estatus", "aseguradora"]
            st.dataframe(df_u[columnas_ver], use_container_width=True, hide_index=True)
        else:
            st.info("Aún no tienes unidades registradas. Agrega la primera a la izquierda.")

# --- PESTAÑA 2: OPERADORES ---
with tab2:
    col_op1, col_op2 = st.columns([1, 2])
    
    with col_op1:
        st.subheader("Registrar Operador")
        with st.form("form_operador", clear_on_submit=True):
            nombre = st.text_input("Nombre Completo*")
            telefono = st.text_input("Teléfono / WhatsApp")
            num_licencia = st.text_input("Número de Licencia Federal/Estatal")
            tipo_licencia = st.selectbox("Tipo de Licencia", ["Federal Tipo B", "Federal Tipo E", "Estatal Chofer", "Otra"])
            vigencia = st.date_input("Vigencia de Licencia")
            
            sub_op = st.form_submit_button("Guardar Operador", type="primary")
            if sub_op:
                if nombre:
                    data_op = {
                        "nombre_completo": nombre.title(),
                        "telefono": telefono,
                        "num_licencia": num_licencia.upper(),
                        "tipo_licencia": tipo_licencia,
                        "vigencia_licencia": str(vigencia)
                    }
                    supabase.table("operadores").insert(data_op).execute()
                    st.success(f"¡Operador {nombre} registrado!")
                    st.rerun()
                else:
                    st.error("El nombre del operador es obligatorio.")

    with col_op2:
        st.subheader("Operadores Activos")
        res_ops = supabase.table("operadores").select("*").order("id", desc=True).execute()
        if res_ops.data:
            df_op = pd.DataFrame(res_ops.data)
            cols_op = ["nombre_completo", "telefono", "num_licencia", "tipo_licencia", "vigencia_licencia", "estatus"]
            st.dataframe(df_op[cols_op], use_container_width=True, hide_index=True)
        else:
            st.info("Aún no tienes operadores registrados.")

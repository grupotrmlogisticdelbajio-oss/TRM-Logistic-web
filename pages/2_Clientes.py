import streamlit as st
import pandas as pd
from supabase import create_client, Client

st.set_page_config(page_title="Clientes - ERP Transporte", layout="wide")

@st.cache_resource
def init_connection() -> Client:
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"])

supabase = init_connection()

st.title("🏢 Catálogo de Clientes y Datos Fiscales")
st.markdown("Registra tus clientes con su información fiscal lista para facturación CFDI 4.0 y Carta Porte.")

REGIMENES_SAT = [
    "601 - General de Ley Personas Morales",
    "612 - Personas Físicas con Actividades Empresariales y Profesionales",
    "626 - Régimen Simplificado de Confianza (RESICO)",
    "603 - Personas Morales con Fines no Lucrativos",
    "621 - Incorporación Fiscal"
]

USOS_CFDI = [
    "G03 - Gastos en general",
    "G01 - Adquisición de mercancías",
    "S01 - Sin efectos fiscales",
    "CP01 - Pagos"
]

col1, col2 = st.columns([1, 2])

with col1:
    st.subheader("Nuevo Cliente")
    with st.form("form_cliente", clear_on_submit=True):
        razon_social = st.text_input("Razón Social (sin S.A. de C.V. según Constancia)*")
        rfc = st.text_input("RFC (12 o 13 caracteres)*", max_chars=13)
        cp_fiscal = st.text_input("Código Postal Fiscal (5 dígitos)*", max_chars=5)
        regimen = st.selectbox("Régimen Fiscal", REGIMENES_SAT)
        uso_cfdi = st.selectbox("Uso de CFDI habitual", USOS_CFDI)
        correo = st.text_input("Correo para envío de Facturas/XML")
        
        submitted = st.form_submit_button("Guardar Cliente", type="primary")
        if submitted:
            if razon_social and rfc and cp_fiscal:
                data = {
                    "razon_social": razon_social.upper().strip(),
                    "rfc": rfc.upper().strip(),
                    "cp_fiscal": cp_fiscal.strip(),
                    "regimen_fiscal": regimen,
                    "uso_cfdi": uso_cfdi,
                    "correo_facturacion": correo.lower().strip()
                }
                supabase.table("clientes").insert(data).execute()
                st.success(f"¡Cliente {razon_social.upper()} guardado!")
                st.rerun()
            else:
                st.error("Razón Social, RFC y Código Postal Fiscal son obligatorios.")

with col2:
    st.subheader("Cartera de Clientes")
    res = supabase.table("clientes").select("*").order("id", desc=True).execute()
    if res.data:
        df = pd.DataFrame(res.data)
        cols = ["razon_social", "rfc", "cp_fiscal", "regimen_fiscal", "uso_cfdi", "correo_facturacion"]
        st.dataframe(df[cols], use_container_width=True, hide_index=True)
    else:
        st.info("No hay clientes registrados. Agrega un cliente ficticio de prueba a la izquierda.")

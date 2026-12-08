import streamlit as st
import pandas as pd
from datetime import date
from supabase import create_client, Client

st.set_page_config(page_title="Mantenimiento y Taller - ERP Transporte", layout="wide")

@st.cache_resource
def init_connection() -> Client:
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"])

supabase = init_connection()

st.title("🔧 Mantenimiento y Control de Taller")
st.markdown("Registra servicios preventivos, correctivos, compra de llantas y controla los gastos por unidad.")

res_u = supabase.table("unidades").select("id, economico, placas, estatus").execute()
dict_unidades = {f"{u['economico']} ({u['placas']})": u["id"] for u in res_u.data} if res_u.data else {}

col1, col2 = st.columns([1, 2])

with col1:
    st.subheader("Registrar Orden de Servicio")
    if not dict_unidades:
        st.warning("Registra primero al menos una unidad ficticia en Flota y Operadores.")
    else:
        with st.form("form_mant", clear_on_submit=True):
            unidad_sel = st.selectbox("Unidad*", list(dict_unidades.keys()))
            tipo = st.selectbox("Tipo de Mantenimiento*", [
                "Preventivo (Afinación / Aceite)",
                "Correctivo (Mecánica / Frenos / Suspensión)",
                "Llantas y Alineación",
                "Verificación Ambiental / Físico-Mecánica",
                "Hojalatería / Carrocería"
            ])
            descripcion = st.text_area("Trabajos realizados / Refacciones*", placeholder="Ej. Cambio de aceite, filtros y balatas delanteras")
            km_actual = st.number_input("Kilometraje actual", min_value=0, step=500)
            proximo_km = st.number_input("Próximo servicio a los (km)", min_value=0, step=1000)
            costo = st.number_input("Costo Total ($ MXN)*", min_value=0.0, step=100.0)
            taller = st.text_input("Taller o Proveedor", placeholder="Ej. Taller Interno / Servicio Diesel")
            fecha_serv = st.date_input("Fecha del Servicio", value=date.today())
            poner_en_taller = st.checkbox("Marcar unidad actualmente 'En taller'")
            
            if st.form_submit_button("Guardar Servicio", type="primary"):
                if descripcion and costo > 0:
                    uid = dict_unidades[unidad_sel]
                    supabase.table("mantenimientos").insert({
                        "unidad_id": uid,
                        "tipo_servicio": tipo,
                        "descripcion": descripcion,
                        "kilometraje": km_actual,
                        "proximo_servicio_km": proximo_km,
                        "costo": costo,
                        "taller_proveedor": taller,
                        "fecha_servicio": str(fecha_serv)
                    }).execute()
                    
                    nuevo_estatus = "Taller" if poner_en_taller else "Disponible"
                    supabase.table("unidades").update({"estatus": nuevo_estatus}).eq("id", uid).execute()
                    
                    st.success("¡Orden de mantenimiento registrada!")
                    st.rerun()
                else:
                    st.error("La descripción y un costo mayor a $0 son obligatorios.")

with col2:
    st.subheader("Bitácora de Mantenimientos")
    res_m = supabase.table("mantenimientos").select("*, unidades(economico, placas)").order("id", desc=True).execute()
    if res_m.data:
        filas = []
        total_mant = 0.0
        for m in res_m.data:
            total_mant += float(m["costo"])
            filas.append({
                "Fecha": m["fecha_servicio"],
                "Unidad": m["unidades"]["economico"] if m.get("unidades") else "-",
                "Tipo": m["tipo_servicio"],
                "Descripción": m["descripcion"],
                "Km Actual": m["kilometraje"],
                "Próx. Km": m["proximo_servicio_km"],
                "Costo ($)": m["costo"],
                "Taller": m["taller_proveedor"]
            })
        st.metric("Gasto Total en Mantenimiento", f"${total_mant:,.2f}")
        st.dataframe(pd.DataFrame(filas), use_container_width=True, hide_index=True)
    else:
        st.info("No hay órdenes de mantenimiento registradas todavía.")

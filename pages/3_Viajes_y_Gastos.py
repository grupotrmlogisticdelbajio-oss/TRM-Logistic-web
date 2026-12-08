import streamlit as st
import pandas as pd
from datetime import datetime
from supabase import create_client, Client

st.set_page_config(page_title="Viajes y Gastos - ERP Transporte", layout="wide")

@st.cache_resource
def init_connection() -> Client:
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"])

supabase = init_connection()

st.title("🛣️ Control de Viajes, Gastos y Rentabilidad")
st.markdown("Asigna fletes, registra viáticos/combustible y visualiza la utilidad neta por viaje.")

# Cargar catálogos existentes
res_clientes = supabase.table("clientes").select("id, razon_social").execute()
res_unidades = supabase.table("unidades").select("id, economico, placas").execute()
res_operadores = supabase.table("operadores").select("id, nombre_completo").execute()

dict_clientes = {c["razon_social"]: c["id"] for c in res_clientes.data} if res_clientes.data else {}
dict_unidades = {f"{u['economico']} ({u['placas']})": u["id"] for u in res_unidades.data} if res_unidades.data else {}
dict_operadores = {o["nombre_completo"]: o["id"] for o in res_operadores.data} if res_operadores.data else {}

tab1, tab2, tab3 = st.tabs(["➕ Programar Nuevo Viaje", "⛽ Registrar Gastos en Ruta", "📊 Rentabilidad y Estatus"])

# --- PESTAÑA 1: NUEVO VIAJE ---
with tab1:
    if not (dict_clientes and dict_unidades and dict_operadores):
        st.warning("⚠️ Para programar un viaje primero registra al menos 1 Cliente, 1 Unidad y 1 Operador ficticios en los módulos anteriores.")
    else:
        with st.form("form_viaje", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            with c1:
                folio = st.text_input("Folio de Viaje*", value=f"V-{datetime.now().strftime('%y%m%d-%H%M')}")
                cliente_sel = st.selectbox("Cliente*", list(dict_clientes.keys()))
                unidad_sel = st.selectbox("Unidad Asignada*", list(dict_unidades.keys()))
                operador_sel = st.selectbox("Operador Asignado*", list(dict_operadores.keys()))
            with c2:
                cp_origen = st.text_input("CP Origen (5 dígitos)*", max_chars=5)
                ciudad_origen = st.text_input("Ciudad / Estado Origen*")
                cp_destino = st.text_input("CP Destino (5 dígitos)*", max_chars=5)
                ciudad_destino = st.text_input("Ciudad / Estado Destino*")
            with c3:
                mercancia = st.text_input("Descripción de Mercancía*", placeholder="Ej. Autopartes / Carga general")
                peso_kg = st.number_input("Peso estimado (kg)", min_value=0.0, step=100.0)
                tarifa = st.number_input("Tarifa Cobrada al Cliente ($ MXN sin IVA)*", min_value=0.0, step=500.0)
                estatus_ini = st.selectbox("Estatus inicial", ["Programado", "En ruta", "Entregado"])

            if st.form_submit_button("Crear Viaje", type="primary"):
                if folio and cp_origen and cp_destino and tarifa > 0:
                    data_v = {
                        "folio": folio.upper().strip(),
                        "cliente_id": dict_clientes[cliente_sel],
                        "unidad_id": dict_unidades[unidad_sel],
                        "operador_id": dict_operadores[operador_sel],
                        "cp_origen": cp_origen.strip(),
                        "ciudad_origen": ciudad_origen.title(),
                        "cp_destino": cp_destino.strip(),
                        "ciudad_destino": ciudad_destino.title(),
                        "mercancia_descripcion": mercancia,
                        "peso_kg": peso_kg,
                        "tarifa_flete": tarifa,
                        "estatus": estatus_ini
                    }
                    supabase.table("viajes").insert(data_v).execute()
                    st.success(f"¡Viaje {folio} registrado correctamente!")
                    st.rerun()
                else:
                    st.error("Completa Folio, CPs de origen/destino y una Tarifa mayor a $0.")

# --- PESTAÑA 2: GASTOS POR VIAJE ---
with tab2:
    res_viajes = supabase.table("viajes").select("id, folio, ciudad_origen, ciudad_destino").order("id", desc=True).execute()
    if not res_viajes.data:
        st.info("Aún no hay viajes registrados para cargarles gastos.")
    else:
        dict_viajes = {f"{v['folio']} | {v['ciudad_origen']} ➔ {v['ciudad_destino']}": v["id"] for v in res_viajes.data}
        col_g1, col_g2 = st.columns([1, 2])
        
        with col_g1:
            st.subheader("Agregar Gasto")
            with st.form("form_gasto", clear_on_submit=True):
                viaje_sel = st.selectbox("Selecciona el Viaje*", list(dict_viajes.keys()))
                concepto = st.selectbox("Concepto*", ["Diesel / Combustible", "Casetas / TAG", "Viáticos / Alimentos", "Sueldo / Comisión Operador", "Maniobras", "Talachas / Reparación", "Otro"])
                monto = st.number_input("Monto ($ MXN)*", min_value=0.0, step=100.0)
                metodo = st.selectbox("Método de Pago", ["Tarjeta Combustible", "TAG Electrónico", "Efectivo / Anticipo", "Transferencia"])
                notas = st.text_input("Notas / No. de Ticket")
                
                if st.form_submit_button("Registrar Gasto", type="primary"):
                    if monto > 0:
                        supabase.table("gastos_viaje").insert({
                            "viaje_id": dict_viajes[viaje_sel],
                            "concepto": concepto,
                            "monto": monto,
                            "metodo_pago": metodo,
                            "notas": notas
                        }).execute()
                        st.success("¡Gasto cargado al viaje!")
                        st.rerun()
                    else:
                        st.error("El monto debe ser mayor a $0.")
                        
        with col_g2:
            st.subheader("Historial de Gastos Registrados")
            res_g = supabase.table("gastos_viaje").select("*, viajes(folio)").order("id", desc=True).execute()
            if res_g.data:
                filas_g = []
                for g in res_g.data:
                    filas_g.append({
                        "Folio Viaje": g["viajes"]["folio"] if g.get("viajes") else "-",
                        "Concepto": g["concepto"],
                        "Monto ($)": g["monto"],
                        "Método": g["metodo_pago"],
                        "Notas": g["notas"]
                    })
                st.dataframe(pd.DataFrame(filas_g), use_container_width=True, hide_index=True)
            else:
                st.info("No hay gastos cargados todavía.")

# --- PESTAÑA 3: RENTABILIDAD Y ESTATUS ---
with tab3:
    res_all_v = supabase.table("viajes").select("*, clientes(razon_social), unidades(economico), operadores(nombre_completo)").order("id", desc=True).execute()
    res_all_g = supabase.table("gastos_viaje").select("viaje_id, monto").execute()
    
    if not res_all_v.data:
        st.info("Registra tu primer viaje para ver el tablero de rentabilidad.")
    else:
        gastos_por_viaje = {}
        for g in (res_all_g.data or []):
            vid = g["viaje_id"]
            gastos_por_viaje[vid] = gastos_por_viaje.get(vid, 0.0) + float(g["monto"])
            
        tabla_rent = []
        total_ingresos = 0.0
        total_gastos = 0.0
        
        for v in res_all_v.data:
            ingreso = float(v["tarifa_flete"])
            gasto = gastos_por_viaje.get(v["id"], 0.0)
            utilidad = ingreso - gasto
            margen = (utilidad / ingreso * 100) if ingreso > 0 else 0.0
            
            total_ingresos += ingreso
            total_gastos += gasto
            
            tabla_rent.append({
                "Folio": v["folio"],
                "Estatus": v["estatus"],
                "Cliente": v["clientes"]["razon_social"] if v.get("clientes") else "-",
                "Unidad": v["unidades"]["economico"] if v.get("unidades") else "-",
                "Ruta": f"{v['ciudad_origen']} ➔ {v['ciudad_destino']}",
                "Ingreso ($)": ingreso,
                "Gastos ($)": gasto,
                "Utilidad Neta ($)": utilidad,
                "Margen (%)": round(margen, 1)
            })
            
        m1, m2, m3 = st.columns(3)
        m1.metric("Ingresos Totales", f"${total_ingresos:,.2f}")
        m2.metric("Gastos Operativos", f"${total_gastos:,.2f}")
        m3.metric("Utilidad Neta Global", f"${(total_ingresos - total_gastos):,.2f}")
        
        st.dataframe(pd.DataFrame(tabla_rent), use_container_width=True, hide_index=True)

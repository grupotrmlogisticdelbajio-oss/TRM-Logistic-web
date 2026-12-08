import streamlit as st
import json
from datetime import datetime
from supabase import create_client, Client

st.set_page_config(page_title="Carta Porte 3.1 - ERP Transporte", layout="wide")

@st.cache_resource
def init_connection() -> Client:
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"])

supabase = init_connection()

st.title("📄 Facturación CFDI 4.0 y Complemento Carta Porte 3.1")
st.markdown("Genera la estructura fiscal vinculada a tus viajes y lista para timbrado con PAC autorizado.")

# Cargar viajes con todas sus relaciones
res_v = supabase.table("viajes").select(
    "*, clientes(*), unidades(*), operadores(*)"
).order("id", desc=True).execute()

if not res_v.data:
    st.info("No hay viajes registrados. Programa primero un viaje ficticio en el módulo de Viajes y Gastos.")
else:
    opciones_v = {
        f"{v['folio']} | {v['clientes']['razon_social']} ({v['ciudad_origen']} ➔ {v['ciudad_destino']}) - [{v['estatus']}]": v
        for v in res_v.data if v.get("clientes") and v.get("unidades") and v.get("operadores")
    }
    
    viaje_label = st.selectbox("Selecciona el Viaje a Timbrar*", list(opciones_v.keys()))
    v = opciones_v[viaje_label]
    cli = v["clientes"]
    uni = v["unidades"]
    ope = v["operadores"]

    st.divider()
    col1, col2, col3 = st.columns(3)
    
    with col1:
        st.subheader("1. Receptor (Cliente)")
        st.write(f"**Razón Social:** {cli['razon_social']}")
        st.write(f"**RFC:** {cli['rfc']}")
        st.write(f"**CP Fiscal:** {cli['cp_fiscal']}")
        st.write(f"**Régimen:** {cli['regimen_fiscal']}")
        st.write(f"**Uso CFDI:** {cli['uso_cfdi']}")

    with col2:
        st.subheader("2. Autotransporte y Figura")
        st.write(f"**Unidad:** {uni['economico']} ({uni['tipo_unidad']})")
        st.write(f"**Placas:** {uni['placas']}")
        st.write(f"**Aseguradora:** {uni['aseguradora'] or 'Pendiente'}")
        st.write(f"**Póliza:** {uni['poliza_seguro'] or 'Pendiente'}")
        st.write(f"**Operador:** {ope['nombre_completo']} (Lic: {ope['num_licencia']})")

    with col3:
        st.subheader("3. Ruta y Concepto SAT")
        permiso_sct = st.text_input("Permiso SCT (Transporte Federal)", value="TPAF01")
        num_permiso = st.text_input("Número de Permiso SCT", value="0000SCT00000000")
        clave_prod_sat = st.text_input("Clave Producto/Servicio SAT", value="78101802 - Servicios de transporte de carga")
        distancia_km = st.number_input("Distancia Recorrida (km)*", min_value=1.0, value=250.0, step=10.0)
        subtotal = float(v["tarifa_flete"])
        iva = subtotal * 0.16
        retencion = subtotal * 0.04  # Retención habitual de flete en México (4%)
        total = subtotal + iva - retencion

    st.divider()
    c_tot1, c_tot2, c_tot3, c_tot4 = st.columns(4)
    c_tot1.metric("Subtotal Flete", f"${subtotal:,.2f}")
    c_tot2.metric("IVA Trasladado (16%)", f"${iva:,.2f}")
    c_tot3.metric("Retención IVA Flete (4%)", f"-${retencion:,.2f}")
    c_tot4.metric("Total CFDI", f"${total:,.2f}")

    # Estructura JSON lista para enviar a API de PAC (Facturapi / Facturama)
    payload_carta_porte = {
        "tipo_comprobante": "I",
        "folio_interno": v["folio"],
        "fecha_emision": datetime.now().isoformat(),
        "receptor": {
            "rfc": cli["rfc"],
            "nombre": cli["razon_social"],
            "domicilio_fiscal": cli["cp_fiscal"],
            "regimen_fiscal": cli["regimen_fiscal"][:3],
            "uso_cfdi": cli["uso_cfdi"][:3]
        },
        "conceptos": [{
            "clave_prod_serv": "78101802",
            "descripcion": f"Servicio de flete {v['ciudad_origen']} a {v['ciudad_destino']} - {v['mercancia_descripcion']}",
            "valor_unitario": subtotal,
            "impuestos": {"iva_16": round(iva, 2), "retencion_4": round(retencion, 2)}
        }],
        "complemento_carta_porte_3_1": {
            "transporte_internacional": "No",
            "total_distancia_recorrida": distancia_km,
            "ubicaciones": [
                {"tipo": "Origen", "cp": v["cp_origen"], "ciudad": v["ciudad_origen"]},
                {"tipo": "Destino", "cp": v["cp_destino"], "ciudad": v["ciudad_destino"], "distancia_km": distancia_km}
            ],
            "autotransporte": {
                "perm_sct": permiso_sct,
                "num_permiso_sct": num_permiso,
                "placa_vm": uni["placas"],
                "asegura_resp_civil": uni["aseguradora"],
                "poliza_resp_civil": uni["poliza_seguro"]
            },
            "figura_transporte": {
                "tipo_figura": "01",
                "nombre": ope["nombre_completo"],
                "num_licencia": ope["num_licencia"]
            }
        }
    }

    with st.expander("🔍 Ver Estructura Fiscal JSON / XML (Lista para API de PAC)"):
        st.json(payload_carta_porte)

    if st.button("✅ Simular Timbrado SAT (Modo Sandbox)", type="primary"):
        supabase.table("viajes").update({"estatus": "Facturado"}).eq("id", v["id"]).execute()
        st.success(f"¡CFDI + Carta Porte 3.1 del viaje {v['folio']} generado en modo Sandbox! Estatus actualizado a 'Facturado'.")
        st.balloons()

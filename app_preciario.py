import streamlit as st
import pandas as pd
import os
import sys
import hashlib
import procesador_bd as pbd
import procesador_mad as pmad
import generar_excel_profesional as gep
import generar_pdf_profesional as gpp

st.set_page_config(page_title="Sistema de Preciario de Mantenimientos Toyota", layout="wide")


def _resolver_recurso(nombre):
    """Prioriza carpetas externas junto al .exe; si no existen, usa los recursos empaquetados."""
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        externo = os.path.join(exe_dir, nombre)
        if os.path.exists(externo):
            return externo
        return os.path.join(sys._MEIPASS, nombre)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), nombre)


BD_DIR = _resolver_recurso("BD")
MAD_DIR = _resolver_recurso("MAD")

# ==============================================================================
# CARGA E INDEXACIÓN DEL CATÁLOGO DE MODELOS Y MAESTRO MAD
# ==============================================================================

def _hash_carpeta(carpeta):
    if not os.path.exists(carpeta):
        return ""
    items = []
    for f in sorted(os.listdir(carpeta)):
        p = os.path.join(carpeta, f)
        if os.path.isfile(p):
            items.append(f"{f}:{os.path.getmtime(p)}:{os.path.getsize(p)}")
    return hashlib.md5(";".join(items).encode()).hexdigest()

@st.cache_data(show_spinner=False)
def obtener_catalogo(_hash_key):
    return pbd.indexar_modelos_bd(BD_DIR)

@st.cache_resource(show_spinner=False)
def obtener_catalogo_mad(_hash_key):
    return pmad.cargar_catalogo_mad(MAD_DIR)

with st.spinner("⏳ Cargando catálogo de modelos y maestro de materiales (MAD)..."):
    _bd_h = _hash_carpeta(BD_DIR)
    _mad_h = _hash_carpeta(MAD_DIR)
    catalogo = obtener_catalogo(_bd_h)
    try:
        df_mad, mad_lookup = obtener_catalogo_mad(_mad_h)
        mad_disponible = True
    except Exception as e:
        df_mad = pd.DataFrame()
        mad_lookup = {}
        mad_disponible = False

if not catalogo:
    st.error("❌ No se encontraron bases de datos en la carpeta 'BD'. Por favor verifica que los archivos .xls estén presentes.")
    st.stop()

# ==============================================================================
# BARRA LATERAL: FILTROS Y ESTADÍSTICAS
# ==============================================================================

st.sidebar.title("🚗 Toyota Preciario")
st.sidebar.markdown("---")
st.sidebar.subheader("📂 Filtros de Catálogo")

familias_disponibles = ["Todas las familias"] + sorted(list(set(m["familia"] for m in catalogo)))
familia_sel = st.sidebar.selectbox("Filtrar por Familia Toyota:", familias_disponibles)

if familia_sel != "Todas las familias":
    modelos_disponibles = [m for m in catalogo if m["familia"] == familia_sel]
else:
    modelos_disponibles = catalogo

st.sidebar.markdown("---")
st.sidebar.subheader("ℹ️ Información de la Base de Datos")
st.sidebar.caption(f"**Total de familias:** {len(familias_disponibles) - 1}")
st.sidebar.caption(f"**Total de modelos disponibles:** {len(catalogo)}")
st.sidebar.caption(f"**Modelos en filtro activo:** {len(modelos_disponibles)}")

if mad_disponible:
    st.sidebar.markdown("---")
    st.sidebar.success(f"📦 **Maestro MAD Activo**\n\n{len(df_mad):,} materiales sincronizados con precios VVP y descuentos DCTO oficiales.")
else:
    st.sidebar.warning("⚠️ Carpeta MAD no detectada o con error. Se usarán precios de la BD.")

# ==============================================================================
# BÚSQUEDA Y SELECCIÓN DE MODELO
# ==============================================================================

st.title("Simulador de Preciario de Mantenimientos Toyota")

busqueda = st.text_input(
    "Buscar modelo",
    placeholder="Ej: 2362, GUN126, Hilux, Yaris, Corolla, RAV4..."
)

if busqueda:
    b_term = busqueda.lower().strip()
    modelos_filtrados = [
        m for m in modelos_disponibles
        if (b_term in m["codigo_modelo"].lower() or
            b_term in m["version"].lower() or
            b_term in m["familia"].lower() or
            b_term in m["desc_modelo"].lower())
    ]
else:
    modelos_filtrados = modelos_disponibles

if not modelos_filtrados:
    st.warning("⚠️ No se encontraron modelos que coincidan con la búsqueda.")
    st.stop()

opciones_dict = {m["label"]: m for m in modelos_filtrados}
opcion_sel = st.selectbox("Seleccionar modelo", list(opciones_dict.keys()), key="sel_modelo")
modelo_info = opciones_dict[opcion_sel]

# ==============================================================================
# CARGAR DETALLE DEL MODELO SELECCIONADO
# ==============================================================================

@st.cache_data(show_spinner=False)
def obtener_detalle(archivo_path, hoja_name):
    return pbd.cargar_detalle_modelo(archivo_path, hoja_name)

detalle = obtener_detalle(modelo_info["archivo"], modelo_info["hoja"])
intervalo = detalle["intervalo_km"]
modelo_nombre = f"{modelo_info['familia']} {detalle['desc_modelo']} ({modelo_info['codigo_modelo']})"

st.info(f"📋 **{modelo_nombre}** | Versión: `{modelo_info['version']}` | Intervalo sugerido: **{intervalo:,} km**")

# ==============================================================================
# GESTIÓN DEL ESTADO DE ÍTEMS (REPUESTOS Y FLUIDOS SINCRONIZADOS CON MAD)
# ==============================================================================

def inicializar_items_modelo():
    """Inicializa terceros, repuestos y fluidos sincronizándolos con el catálogo BD/MAD."""
    items_terc = []
    for idx, t in enumerate(detalle.get("terceros_items", []), 1):
        cod = str(t.get("codigo", f"TERC-{idx:02d}")).strip().upper()
        items_terc.append({
            "id": f"TERC_{idx}_{cod}",
            "tipo": "TERCERO",
            "codigo": cod,
            "descripcion": t["descripcion"],
            "kms": dict(t.get("kms", {})),
            "origen": "BD",
        })

    items_rep = []
    for idx, r in enumerate(detalle.get("repuestos_items", []), 1):
        cod = str(r["codigo"]).strip().upper()
        found = pmad.buscar_en_mad(cod, mad_lookup) if mad_disponible else None
        
        if found:
            vv_unit = float(found["vv_unit"])
            dscto = float(found["dscto"])
            desc = found["descripcion"] or r["descripcion"]
            origen = "MAD"
        else:
            vv_unit = float(r["vv_unit"])
            dscto = 0.0
            desc = r["descripcion"]
            origen = "BD"

        items_rep.append({
            "id": f"REP_{idx}_{cod}",
            "tipo": "REPUESTO",
            "codigo": cod,
            "descripcion": desc,
            "cantidad": float(r["cantidad"]),
            "vv_unit": vv_unit,
            "dscto": dscto,
            "km_cantidades": dict(r.get("km_cantidades", {})),
            "origen": origen
        })

    items_flu = []
    for idx, f in enumerate(detalle.get("fluidos_items", []), 1):
        cod = str(f["codigo"]).strip().upper()
        found = pmad.buscar_en_mad(cod, mad_lookup) if mad_disponible else None

        if found:
            vv_unit = float(found["vv_unit"])
            dscto = float(found["dscto"])
            desc = found["descripcion"] or f["descripcion"]
            origen = "MAD"
        else:
            vv_unit = float(f["vv_unit"])
            dscto = 0.0
            desc = f["descripcion"]
            origen = "BD"

        items_flu.append({
            "id": f"FLU_{idx}_{cod}",
            "tipo": "FLUIDO",
            "codigo": cod,
            "descripcion": desc,
            "cantidad": float(f["cantidad"]),
            "vv_unit": vv_unit,
            "dscto": dscto,
            "km_cantidades": dict(f.get("km_cantidades", {})),
            "origen": origen
        })

    st.session_state.items_terceros = items_terc
    st.session_state.items_repuestos = items_rep
    st.session_state.items_fluidos = items_flu
    st.session_state.current_model_key = modelo_info["label"]

# Inicializar o actualizar si cambia el modelo
if st.session_state.get("current_model_key") != modelo_info["label"] or "items_terceros" not in st.session_state:
    inicializar_items_modelo()

# ==============================================================================
# PARÁMETROS DE COTIZACIÓN
# ==============================================================================

def fmt_km(col):
    try:
        val = int(col)
        if val == 1000:
            return "1K"
        return f"{val // 1000}K"
    except (ValueError, TypeError):
        return str(col)

kms_posibles = detalle["kms"]

km_inicio_default = intervalo if intervalo in kms_posibles else kms_posibles[0]
km_fin_default_val = intervalo * 10
km_fin_default = km_fin_default_val if km_fin_default_val in kms_posibles else kms_posibles[-1]

col1, col2 = st.columns(2)
with col1:
    km_inicio = st.selectbox(
        "KM inicial",
        kms_posibles,
        index=kms_posibles.index(km_inicio_default) if km_inicio_default in kms_posibles else 0
    )
with col2:
    km_fin = st.selectbox(
        "KM final",
        kms_posibles,
        index=kms_posibles.index(km_fin_default) if km_fin_default in kms_posibles else len(kms_posibles) - 1
    )

if km_inicio > km_fin:
    st.error("El KM inicial no puede ser mayor al KM final.")
    st.stop()

# KMs del rango antes de exclusiones
kms_rango = []
if km_inicio == 0 or km_inicio == 1000:
    kms_rango = [1000]

kms_rango += [k for k in kms_posibles if k >= max(intervalo, km_inicio) and k <= km_fin]
kms_rango = sorted(list(set(kms_rango)))

if "kms_excluidos" in st.session_state:
    st.session_state["kms_excluidos"] = [k for k in st.session_state["kms_excluidos"] if k in kms_rango]

col_opt1, col_opt2 = st.columns([1, 1])
with col_opt1:
    incluir_terceros = st.checkbox("Incluir servicios complementarios (Lavado, Balanceo, Gastos Operativos)", value=True)
with col_opt2:
    kms_excluidos = st.multiselect(
        "Excluir mantenimientos del rango (opcional)",
        options=kms_rango,
        format_func=lambda k: "1K (1,000 km - Insp. Gratuita)" if k == 1000 else f"{fmt_km(k)} ({k:,} km)",
        placeholder="Ej: selecciona 15K, 25K, 35K para excluirlos...",
        key="kms_excluidos"
    )

kms = [k for k in kms_rango if k not in kms_excluidos]
if not kms:
    st.warning("⚠️ Has excluido todos los mantenimientos del rango. Quita al menos uno para generar el preciario.")
    st.stop()

if kms_excluidos:
    excl_txt = ", ".join(fmt_km(k) for k in sorted(kms_excluidos))
    incl_txt = ", ".join(fmt_km(k) for k in kms)
    st.caption(f"🚫 **Mantenimientos excluidos:** {excl_txt} | ✅ **Incluidos ({len(kms)}):** {incl_txt}")

# ==============================================================================
# CONFIGURACIÓN DE DESCUENTOS Y MANO DE OBRA
# ==============================================================================

st.subheader("⚙️ Configuración de Tarifas y Descuentos Generales (0 - 100%)")

col_mo1, col_mo2 = st.columns(2)
with col_mo1:
    precio_hh = st.number_input(
        "Precio Hora Hombre (S/)",
        value=float(detalle["precio_hh_sugerido"]),
        step=1.0
    )
with col_mo2:
    descuento_mo = st.slider("Descuento Mano de Obra %", 0, 100, 0, step=1)

with st.expander("🎯 Aplicar Descuentos Rápidos por Categoría (Repuestos / Fluidos)", expanded=False):
    col_d1, col_d2 = st.columns(2)
    with col_d1:
        st.markdown("**Descuento Masivo en Repuestos**")
        d_gen_rep = st.slider("Descuento para todos los repuestos %", 0, 100, 0, step=1, key="slider_gen_rep")
        if st.button("Aplicar % a todos los Repuestos", key="btn_apply_gen_rep"):
            for r in st.session_state.items_repuestos:
                r["dscto"] = float(d_gen_rep)
            st.success(f"Se aplicó {d_gen_rep}% de descuento a todos los repuestos.")
            st.rerun()

    with col_d2:
        st.markdown("**Descuento Masivo en Fluidos**")
        d_gen_flu = st.slider("Descuento para todos los fluidos %", 0, 100, 0, step=1, key="slider_gen_flu")
        if st.button("Aplicar % a todos los Fluidos", key="btn_apply_gen_flu"):
            for f in st.session_state.items_fluidos:
                f["dscto"] = float(d_gen_flu)
            st.success(f"Se aplicó {d_gen_flu}% de descuento a todos los fluidos.")
            st.rerun()

    st.markdown("---")
    if st.button("🔄 Restablecer todos los descuentos al estándar de MAD / BD", key="btn_reset_dctos"):
        inicializar_items_modelo()
        st.success("Descuentos restablecidos a los valores originales de MAD / BD.")
        st.rerun()

# ==============================================================================
# CONSTRUCCIÓN DE TABLAS DE REPUESTOS Y FLUIDOS
# ==============================================================================

def construir_tabla_materiales(items, kms_cols):
    """Construye un DataFrame con las fórmulas oficiales y totales por columna de KM."""
    rows = []
    for idx, it in enumerate(items, 1):
        cant = float(it["cantidad"])
        vv_unit = float(it["vv_unit"])
        vv_venta = round(cant * vv_unit, 2)
        dscto = float(it["dscto"])
        vv_final = round(vv_venta * (1 - dscto / 100), 2)

        r_dict = {
            "Item": idx,
            "Código": it["codigo"],
            "Descripción": it["descripcion"],
            "Cant.": cant,
            "V.V.Unit.": vv_unit,
            "V.Venta": vv_venta,
            "Dscto.": dscto,
            "V.Venta Final": vv_final
        }

        for k in kms_cols:
            km_lbl = fmt_km(k)
            cant_k = float(it.get("km_cantidades", {}).get(k, 0.0))
            if cant_k > 0:
                val_k = round(cant_k * vv_unit * (1 - dscto / 100), 2)
                r_dict[km_lbl] = val_k
            else:
                r_dict[km_lbl] = ""

        rows.append(r_dict)

    km_totales = {k: 0.0 for k in kms_cols}
    if not rows:
        cols = ["Item", "Código", "Descripción", "Cant.", "V.V.Unit.", "V.Venta", "Dscto.", "V.Venta Final"] + [fmt_km(k) for k in kms_cols]
        return pd.DataFrame(columns=cols), km_totales

    df_base = pd.DataFrame(rows)

    for k in kms_cols:
        km_lbl = fmt_km(k)
        km_totales[k] = pd.to_numeric(df_base[km_lbl], errors="coerce").sum().round(2)

    row_tot = {col: "" for col in df_base.columns}
    row_tot["Item"] = ""
    row_tot["Código"] = ""
    row_tot["Descripción"] = "TOTAL"
    for k in kms_cols:
        km_lbl = fmt_km(k)
        row_tot[km_lbl] = km_totales[k]

    df_con_tot = pd.concat([df_base, pd.DataFrame([row_tot])], ignore_index=True)
    return df_con_tot, km_totales

tabla_repuestos, km_totales_rep = construir_tabla_materiales(st.session_state.items_repuestos, kms)
tabla_fluidos, km_totales_flu = construir_tabla_materiales(st.session_state.items_fluidos, kms)

# ==============================================================================
# 1. CÁLCULO DEL RESUMEN PRECIARIO GENERAL
# ==============================================================================

resultado = []
serv_horas = detalle["serv_horas_mo"]
terceros_items = st.session_state.items_terceros

for km in kms:
    if km == 1000:
        fila_km = {
            "KM": km,
            "Servicios": 0.0,
        }
        if incluir_terceros:
            fila_km["Servicios complementarios"] = 0.0
        fila_km["Repuestos"] = 0.0
        fila_km["Fluidos"] = 0.0
        fila_km["Total"] = 0.0
        resultado.append(fila_km)
        continue

    # Mano de Obra
    horas = serv_horas.get(km, 0.0)
    total_serv = horas * precio_hh * (1 - descuento_mo / 100)

    # Servicios Complementarios
    total_terc = 0.0
    if incluir_terceros:
        for t_item in terceros_items:
            total_terc += t_item["kms"].get(km, 0.0)

    # Repuestos y Fluidos
    total_rep = km_totales_rep.get(km, 0.0)
    total_flu = km_totales_flu.get(km, 0.0)

    total = total_serv + total_terc + total_rep + total_flu

    fila_km = {
        "KM": km,
        "Servicios": total_serv,
    }
    if incluir_terceros:
        fila_km["Servicios complementarios"] = total_terc
    fila_km["Repuestos"] = total_rep
    fila_km["Fluidos"] = total_flu
    fila_km["Total"] = total

    resultado.append(fila_km)

df = pd.DataFrame(resultado)

# Tabla Resumen Formateada para visualización
df_display_preciario = df.copy()
df_display_preciario["KM"] = df_display_preciario["KM"].apply(fmt_km)

fila_total_df = {
    "KM": "TOTAL",
    "Servicios": df["Servicios"].sum(),
}
if incluir_terceros:
    fila_total_df["Servicios complementarios"] = df["Servicios complementarios"].sum()
fila_total_df["Repuestos"] = df["Repuestos"].sum()
fila_total_df["Fluidos"] = df["Fluidos"].sum()
fila_total_df["Total"] = df["Total"].sum()

df_display = pd.concat([df_display_preciario, pd.DataFrame([fila_total_df])], ignore_index=True)

st.subheader("📊 Preciario de Mantenimiento (Resumen General)")

fila_total_idx = df_display.index[-1]
def bold_df(row):
    return ["font-weight: bold; background-color: #1B3A6B; color: #FFFFFF"] * len(row) if row.name == fila_total_idx else [""] * len(row)

fmt_cols_display = {
    "Servicios": lambda x: f"{x:,.2f}" if isinstance(x, (int, float)) else x,
    "Repuestos": lambda x: f"{x:,.2f}" if isinstance(x, (int, float)) else x,
    "Fluidos": lambda x: f"{x:,.2f}" if isinstance(x, (int, float)) else x,
    "Total": lambda x: f"{x:,.2f}" if isinstance(x, (int, float)) else x,
}
if incluir_terceros:
    fmt_cols_display["Servicios complementarios"] = lambda x: f"{x:,.2f}" if isinstance(x, (int, float)) else x

st.dataframe(
    df_display.style.apply(bold_df, axis=1).format(fmt_cols_display),
    use_container_width=True
)

# Tarjetas de Totales
col_met1, col_met2, col_met3, col_met4 = st.columns(4)
col_met1.metric("Mano de Obra (sin IGV)", f"S/ {df['Servicios'].sum():,.2f}")
if incluir_terceros:
    col_met2.metric("Servicios Complementarios", f"S/ {df['Servicios complementarios'].sum():,.2f}")
    col_met3.metric("Repuestos (sin IGV)", f"S/ {df['Repuestos'].sum():,.2f}")
    col_met4.metric("Fluidos (sin IGV)", f"S/ {df['Fluidos'].sum():,.2f}")
else:
    col_met2.metric("Repuestos (sin IGV)", f"S/ {df['Repuestos'].sum():,.2f}")
    col_met3.metric("Fluidos (sin IGV)", f"S/ {df['Fluidos'].sum():,.2f}")
    col_met4.metric("Total sin IGV", f"S/ {df['Total'].sum():,.2f}")

col_tot1, col_tot2 = st.columns(2)
total_rango = df["Total"].sum()
total_con_igv = total_rango * 1.18
with col_tot1:
    st.metric("💰 Costo Total del Rango (S/ sin IGV)", f"S/ {total_rango:,.2f}")
with col_tot2:
    st.metric("🧾 Costo Total con IGV (18%)", f"S/ {total_con_igv:,.2f}")

# ==============================================================================
# 2. TABLA DETALLE DE MANO DE OBRA
# ==============================================================================

st.markdown("---")
st.subheader("🛠️ Detalle de Mano de Obra")

serv_row = {
    "Item": 1,
    "Código": "MO-01",
    "Descripción": "Mano de Obra de Mantenimiento Preventivo"
}
for km in kms:
    serv_row[fmt_km(km)] = serv_horas.get(km, 0.0)

tabla_serv = pd.DataFrame([serv_row])
tot_horas = [tabla_serv[fmt_km(k)].sum() for k in kms]
tabla_serv.loc[len(tabla_serv)] = ["", "", "TOTAL"] + [round(h, 2) for h in tot_horas]

tot_soles = [round(h * precio_hh * (1 - descuento_mo / 100), 2) for h in tot_horas]
tabla_serv.loc[len(tabla_serv)] = ["", "", "TOTAL S/"] + tot_soles

col_config_simple = {
    "Item": st.column_config.Column("Item", width="small"),
    "Código": st.column_config.Column("Código", width="small"),
    "Descripción": st.column_config.Column("Descripción", width="large"),
}
st.dataframe(tabla_serv, column_config=col_config_simple, use_container_width=True)

tiempo_total = sum(serv_horas.get(k, 0.0) for k in kms if k != 1000)
precio_mo_total = df["Servicios"].sum()
st.caption(f"⏱️ **Tiempo total:** {tiempo_total:.2f} horas | **Tarifa:** S/ {precio_hh:,.2f}/h | **Total Mano de Obra:** S/ {precio_mo_total:,.2f}")

# ==============================================================================
# HELPER COMPARTIDO: AGREGAR / RETIRAR ÍTEMS (MAD O PERSONALIZADO)
# ==============================================================================

def render_acciones_items(
    items_list,
    suffix,
    nombre_singular,
    nombre_plural,
    tipo_item,
    placeholder_mad,
    placeholder_cod,
    placeholder_desc,
    es_tercero=False,
):
    """Renderiza los paneles para agregar (MAD/Custom) y retirar ítems de una sección."""
    col_a, col_b = st.columns(2)

    with col_a:
        with st.expander(f"➕ Agregar {nombre_singular} (desde MAD o Personalizado)", expanded=False):
            modo = st.radio(
                f"Origen del nuevo {nombre_singular.lower()}:",
                ["Buscar en Catálogo MAD", "Código Personalizado"],
                key=f"modo_add_{suffix}"
            )

            if modo == "Buscar en Catálogo MAD":
                q = st.text_input(
                    f"Buscar {nombre_singular.lower()} en MAD (código o nombre):",
                    placeholder=placeholder_mad,
                    key=f"txt_search_mad_{suffix}"
                )
                res_mad = pmad.buscar_materiales_mad(df_mad, q, limit=20) if (mad_disponible and q) else []

                if res_mad:
                    dic_mad = {r["label"]: r for r in res_mad}
                    sel_mad = st.selectbox("Materiales encontrados en MAD:", list(dic_mad.keys()), key=f"sel_box_mad_{suffix}")
                    mat_sel = dic_mad[sel_mad]

                    c_cod = mat_sel["codigo"]
                    c_desc = mat_sel["descripcion"]
                    c_cant = st.number_input("Cantidad:", value=1.0, min_value=0.1, step=1.0, key=f"cant_mad_{suffix}")
                    c_vv = st.number_input("V.V.Unit. (VVP de MAD):", value=float(mat_sel["vv_unit"]), step=1.0, key=f"vv_mad_{suffix}")
                    c_dsc = st.number_input("Dscto. % (DCTO de MAD):", value=float(mat_sel["dscto"]), min_value=0.0, max_value=100.0, step=1.0, key=f"dsc_mad_{suffix}")
                    es_valido = True
                else:
                    if q and len(q.strip()) >= 2:
                        st.info(f"No se encontraron {nombre_plural.lower()} con esa búsqueda.")
                    es_valido = False
            else:
                c_cod = st.text_input(f"Código del {nombre_singular.lower()}:", placeholder=placeholder_cod, key=f"cust_cod_{suffix}").strip().upper()
                c_desc = st.text_input(f"Descripción del {nombre_singular.lower()}:", placeholder=placeholder_desc, key=f"cust_desc_{suffix}").strip()
                col_c1, col_c2, col_c3 = st.columns(3)
                c_cant = col_c1.number_input("Cantidad:", value=1.0, min_value=0.1, step=1.0, key=f"cust_cant_{suffix}")
                c_vv = col_c2.number_input("V.V.Unit. (S/):", value=0.0, min_value=0.0, step=1.0, key=f"cust_vv_{suffix}")
                c_dsc = col_c3.number_input("Dscto. %:", value=0.0, min_value=0.0, max_value=100.0, step=1.0, key=f"cust_dsc_{suffix}")
                es_valido = bool(c_cod and c_desc)

            if es_valido:
                if es_tercero:
                    monto_calc = round(float(c_cant) * float(c_vv) * (1 - float(c_dsc) / 100), 2)
                    st.caption(f"💵 **Monto neto por mantenimiento seleccionado:** `S/ {monto_calc:,.2f}`")

                km_mode = st.radio(
                    f"Aplicar este {nombre_singular.lower()} a:",
                    ["Todos los KMs de la cotización", "KMs específicos"],
                    key=f"km_mode_{suffix}"
                )
                if km_mode == "KMs específicos":
                    ms_key = f"kms_elegidos_{suffix}"
                    if ms_key in st.session_state:
                        st.session_state[ms_key] = [k for k in st.session_state[ms_key] if k in kms]
                    kms_elegidos = st.multiselect("Seleccionar KMs:", kms, default=kms, format_func=fmt_km, key=ms_key)
                else:
                    kms_elegidos = kms

                if st.button(f"➕ Confirmar y Agregar {nombre_singular}", key=f"btn_confirm_add_{suffix}"):
                    origen_val = "MAD" if modo == "Buscar en Catálogo MAD" else "CUSTOM"
                    if es_tercero:
                        monto_neto = round(float(c_cant) * float(c_vv) * (1 - float(c_dsc) / 100), 2)
                        items_list.append({
                            "id": f"{tipo_item}_NEW_{len(items_list)+1}_{c_cod}",
                            "tipo": tipo_item,
                            "codigo": c_cod,
                            "descripcion": c_desc,
                            "kms": {k: monto_neto for k in kms_elegidos},
                            "origen": origen_val,
                        })
                    else:
                        items_list.append({
                            "id": f"{tipo_item}_NEW_{len(items_list)+1}_{c_cod}",
                            "tipo": tipo_item,
                            "codigo": c_cod,
                            "descripcion": c_desc,
                            "cantidad": float(c_cant),
                            "vv_unit": float(c_vv),
                            "dscto": float(c_dsc),
                            "km_cantidades": {k: c_cant for k in kms_elegidos},
                            "origen": origen_val,
                        })
                    st.success(f"✅ Se agregó `{c_cod}` a {nombre_plural.lower()}.")
                    st.rerun()

    with col_b:
        with st.expander(f"🗑️ Retirar {nombre_singular} de esta cotización", expanded=False):
            if items_list:
                del_opts = {f"#{idx} | {it['codigo']} — {it['descripcion']}": idx - 1 for idx, it in enumerate(items_list, 1)}
                item_del = st.selectbox(f"Seleccionar {nombre_singular.lower()} a retirar:", list(del_opts.keys()), key=f"sel_del_{suffix}_box")
                if st.button(f"🗑️ Retirar {nombre_singular} Seleccionado", key=f"btn_do_del_{suffix}"):
                    idx_del = del_opts[item_del]
                    borrado = items_list.pop(idx_del)
                    st.success(f"Se retiró `{borrado['codigo']}`.")
                    st.rerun()
            else:
                st.info(f"No hay {nombre_plural.lower()} en la cotización.")


# ==============================================================================
# 3. TABLA SERVICIOS COMPLEMENTARIOS
# ==============================================================================

tabla_terc = None
if incluir_terceros:
    st.markdown("---")
    st.subheader("🚙 Detalle de Servicios Complementarios")

    if terceros_items:
        st.caption("💡 *Puedes editar directamente el monto (S/) de cada KM o agregar/retirar servicios o productos desde el catálogo MAD o personalizados.*")
        terc_rows = []
        terc_edit_rows = []
        for idx, t_item in enumerate(terceros_items, 1):
            t_row = {
                "Item": idx,
                "Código": t_item["codigo"],
                "Descripción": t_item["descripcion"]
            }
            t_edit_row = dict(t_row)
            for km in kms:
                v = float(t_item["kms"].get(km, 0.0) or 0.0)
                t_row[fmt_km(km)] = v if v > 0 else ""
                t_edit_row[fmt_km(km)] = v if v > 0 else None
            terc_rows.append(t_row)
            terc_edit_rows.append(t_edit_row)

        tabla_terc = pd.DataFrame(terc_rows)
        totales_terc = [
            pd.to_numeric(tabla_terc[fmt_km(k)], errors="coerce").sum().round(2)
            for k in kms
        ]
        tabla_terc.loc[len(tabla_terc)] = ["", "", "TOTAL"] + totales_terc

        df_terc_edit_in = pd.DataFrame(terc_edit_rows)
        col_config_terc = {
            "Item": st.column_config.NumberColumn("Item", width="small", format="%d"),
            "Código": st.column_config.TextColumn("Código", width="small"),
            "Descripción": st.column_config.TextColumn("Descripción", width="large"),
        }
        for k in kms:
            col_config_terc[fmt_km(k)] = st.column_config.NumberColumn(fmt_km(k), width="small", min_value=0.0, format="%.2f")

        edited_terc_df = st.data_editor(
            df_terc_edit_in,
            key="data_editor_terceros",
            disabled=["Item", "Código", "Descripción"],
            column_config=col_config_terc,
            hide_index=True,
            use_container_width=True
        )

        cambio_terc = False
        for idx, it in enumerate(st.session_state.items_terceros):
            if idx < len(edited_terc_df):
                for km in kms:
                    km_lbl = fmt_km(km)
                    raw_val = edited_terc_df.iloc[idx][km_lbl]
                    n_val = 0.0 if pd.isna(raw_val) else float(raw_val)
                    old_val = float(it["kms"].get(km, 0.0) or 0.0)
                    if abs(old_val - n_val) > 0.001:
                        it["kms"][km] = n_val
                        cambio_terc = True

        if cambio_terc:
            st.rerun()

        st.markdown(
            f"**Total Servicios Complementarios en el rango:** `S/ {df['Servicios complementarios'].sum():,.2f}` | "
            f"**Total ítems:** `{len(st.session_state.items_terceros)}`"
        )
    else:
        st.info("No hay servicios complementarios en esta cotización. Puedes agregar uno usando el panel inferior.")

    render_acciones_items(
        items_list=st.session_state.items_terceros,
        suffix="terc",
        nombre_singular="Servicio Complementario",
        nombre_plural="Servicios Complementarios",
        tipo_item="TERCERO",
        placeholder_mad="Ej: 90915, aditivo, lavado, kit...",
        placeholder_cod="Ej: CUST-COMP-01",
        placeholder_desc="Ej: Alineamiento y balanceo / Accesorio externo",
        es_tercero=True,
    )

# ==============================================================================
# 4. TABLA DETALLE DE REPUESTOS (CUADRO SEPARADO)
# ==============================================================================

st.markdown("---")
st.subheader("🔩 Detalle de Repuestos")

# Renderizar tabla editable / interactiva para Repuestos
st.caption("💡 *Puedes editar directamente **Cant.**, **V.V.Unit.** o **Dscto. %** en cada ítem de la tabla inferior para aplicar descuentos diferenciados.*")

rep_items_for_edit = tabla_repuestos.iloc[:-1].copy() if len(tabla_repuestos) > 1 else tabla_repuestos.copy()
km_cols_labels = [fmt_km(k) for k in kms]
disabled_cols_rep = [c for c in rep_items_for_edit.columns if c not in ["Cant.", "V.V.Unit.", "Dscto."]]

col_config_materiales = {
    "Item": st.column_config.NumberColumn("Item", width="small", format="%d"),
    "Código": st.column_config.TextColumn("Código", width="small"),
    "Descripción": st.column_config.TextColumn("Descripción", width="large"),
    "Cant.": st.column_config.NumberColumn("Cant.", width="small", format="%.2f"),
    "V.V.Unit.": st.column_config.NumberColumn("V.V.Unit.", width="small", format="%.2f"),
    "V.Venta": st.column_config.NumberColumn("V.Venta", width="small", format="%.2f"),
    "Dscto.": st.column_config.NumberColumn("Dscto. %", width="small", format="%.1f%%"),
    "V.Venta Final": st.column_config.NumberColumn("V.Venta Final", width="small", format="%.2f"),
}
for _k_col in km_cols_labels:
    col_config_materiales[_k_col] = st.column_config.Column(width="small")

edited_rep_df = st.data_editor(
    rep_items_for_edit,
    key="data_editor_repuestos",
    disabled=disabled_cols_rep,
    column_config=col_config_materiales,
    hide_index=True,
    use_container_width=True
)

# Detectar cambios inline en Repuestos
cambio_rep = False
for idx, it in enumerate(st.session_state.items_repuestos):
    if idx < len(edited_rep_df):
        try:
            n_cant = float(edited_rep_df.iloc[idx]["Cant."])
            n_vv = float(edited_rep_df.iloc[idx]["V.V.Unit."])
            n_dsc = float(edited_rep_df.iloc[idx]["Dscto."])
            if (abs(it["cantidad"] - n_cant) > 0.001 or
                abs(it["vv_unit"] - n_vv) > 0.001 or
                abs(it["dscto"] - n_dsc) > 0.001):
                it["cantidad"] = n_cant
                it["vv_unit"] = n_vv
                it["dscto"] = n_dsc
                cambio_rep = True
        except (ValueError, TypeError):
            pass

if cambio_rep:
    st.rerun()

# Fila total de Repuestos para referencia rápida
total_rep_rango = km_totales_rep
st.markdown(
    f"**Total Repuestos en el rango:** `S/ {df['Repuestos'].sum():,.2f}` | "
    f"**Total ítems:** `{len(st.session_state.items_repuestos)}`"
)

# Acciones de Agregar / Retirar Repuesto
render_acciones_items(
    items_list=st.session_state.items_repuestos,
    suffix="rep",
    nombre_singular="Repuesto",
    nombre_plural="Repuestos",
    tipo_item="REPUESTO",
    placeholder_mad="Ej: 90915, pastilla, filtro...",
    placeholder_cod="Ej: CUST-REP-01",
    placeholder_desc="Ej: Protector de cárter / Accesorio",
    es_tercero=False,
)

# ==============================================================================
# 5. TABLA DETALLE DE FLUIDOS (CUADRO SEPARADO)
# ==============================================================================

st.markdown("---")
st.subheader("💧 Detalle de Fluidos")

st.caption("💡 *Puedes editar directamente **Cant.**, **V.V.Unit.** o **Dscto. %** en cada ítem de fluidos para aplicar descuentos diferenciados.*")

flu_items_for_edit = tabla_fluidos.iloc[:-1].copy() if len(tabla_fluidos) > 1 else tabla_fluidos.copy()
disabled_cols_flu = [c for c in flu_items_for_edit.columns if c not in ["Cant.", "V.V.Unit.", "Dscto."]]

edited_flu_df = st.data_editor(
    flu_items_for_edit,
    key="data_editor_fluidos",
    disabled=disabled_cols_flu,
    column_config=col_config_materiales,
    hide_index=True,
    use_container_width=True
)

# Detectar cambios inline en Fluidos
cambio_flu = False
for idx, it in enumerate(st.session_state.items_fluidos):
    if idx < len(edited_flu_df):
        try:
            n_cant = float(edited_flu_df.iloc[idx]["Cant."])
            n_vv = float(edited_flu_df.iloc[idx]["V.V.Unit."])
            n_dsc = float(edited_flu_df.iloc[idx]["Dscto."])
            if (abs(it["cantidad"] - n_cant) > 0.001 or
                abs(it["vv_unit"] - n_vv) > 0.001 or
                abs(it["dscto"] - n_dsc) > 0.001):
                it["cantidad"] = n_cant
                it["vv_unit"] = n_vv
                it["dscto"] = n_dsc
                cambio_flu = True
        except (ValueError, TypeError):
            pass

if cambio_flu:
    st.rerun()

st.markdown(
    f"**Total Fluidos en el rango:** `S/ {df['Fluidos'].sum():,.2f}` | "
    f"**Total ítems:** `{len(st.session_state.items_fluidos)}`"
)

# Acciones de Agregar / Retirar Fluido
render_acciones_items(
    items_list=st.session_state.items_fluidos,
    suffix="flu",
    nombre_singular="Fluido",
    nombre_plural="Fluidos",
    tipo_item="FLUIDO",
    placeholder_mad="Ej: 08880, aceite, refrigerante, freno...",
    placeholder_cod="Ej: CUST-FLU-01",
    placeholder_desc="Ej: Refrigerante / Líquido especial",
    es_tercero=False,
)

# Botón general para restaurar catálogo original
st.markdown("---")
if st.button("🔄 Restaurar Servicios Complementarios, Repuestos y Fluidos originales del modelo (BD/MAD)", key="btn_reset_full_catalog"):
    inicializar_items_modelo()
    st.success("Lista de servicios complementarios, repuestos y fluidos restaurada al estado original de la base de datos y MAD.")
    st.rerun()

# ==============================================================================
# 6. OPCIONES DE EXPORTACIÓN Y DESCARGAS
# ==============================================================================

st.markdown("---")
st.subheader("📥 Opciones de Exportación")
col_op1, col_op2, col_op3 = st.columns(3)
with col_op1:
    ocultar_codigos = st.checkbox("Ocultar códigos en el reporte", value=False)
with col_op2:
    ocultar_detalle_rep = st.checkbox("Ocultar detalle de precios unitarios en repuestos y fluidos", value=False)
with col_op3:
    unificar_excel = st.checkbox(
        "Unificar todo en una sola tabla (Excel 1 Hoja)",
        value=False,
        help="Une Mano de Obra, Servicios Complementarios, Repuestos y Fluidos en una sola tabla continua manteniendo el orden."
    )

col_pdf_op1, col_pdf_op2 = st.columns([2, 1])
with col_pdf_op1:
    ocultar_precios_pdf = st.checkbox(
        "Ocultar precios y totales en los PDFs (mostrar símbolo en su lugar)",
        value=False,
        help="En PDF Resumido oculta montos y totales (marcando con X o *). En PDF Detallado oculta precios y totales en Mano de Obra, Servicios Complementarios, Repuestos y Fluidos, manteniendo visibles los totales en el cuadro final Resumen de Costos por Kilometraje."
    )
with col_pdf_op2:
    simbolo_sin_precio = st.radio(
        "Símbolo de marca en PDF:",
        ["X", "*"],
        horizontal=True,
        disabled=not ocultar_precios_pdf,
        key="radio_simbolo_pdf"
    )
marca_sin_precio = simbolo_sin_precio if ocultar_precios_pdf else None

def preparar_tabla_export(df_in, ocultar_cod, ocultar_det=False):
    t = df_in.copy()
    if ocultar_cod and "Código" in t.columns:
        t = t.drop(columns=["Código"])
    if ocultar_det:
        cols_borrar = [c for c in ["Cant.", "V.V.Unit.", "V.Venta", "Dscto."] if c in t.columns]
        if cols_borrar:
            t = t.drop(columns=cols_borrar)
    return t

tabla_serv_export = preparar_tabla_export(tabla_serv, ocultar_codigos)
tabla_terc_export = preparar_tabla_export(tabla_terc, ocultar_codigos) if tabla_terc is not None else None
tabla_rep_export = preparar_tabla_export(tabla_repuestos, ocultar_codigos, ocultar_detalle_rep)
tabla_flu_export = preparar_tabla_export(tabla_fluidos, ocultar_codigos, ocultar_detalle_rep)

def _hash_df(df_in):
    if df_in is None:
        return ""
    return hashlib.md5(pd.util.hash_pandas_object(df_in).values).hexdigest()

@st.cache_data(show_spinner=False)
def _cached_generar_excel(df_hash, tabla_serv_hash, tabla_rep_hash, tabla_flu_hash, tabla_terc_hash,
                           modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                           incluir_terceros, kms_excluidos_tup):
    return gep.generar_excel_profesional(
        df=df,
        tabla_serv=tabla_serv_export,
        tabla_repuestos=tabla_rep_export,
        tabla_fluidos=tabla_flu_export,
        tabla_terc=tabla_terc_export if incluir_terceros else None,
        modelo_nombre=modelo_nombre,
        km_inicio=km_inicio,
        km_fin=km_fin,
        precio_hh=precio_hh,
        descuento_mo=descuento_mo,
        descuento_extra=0,
        incluir_terceros=incluir_terceros,
        kms_excluidos=list(kms_excluidos_tup),
    )

@st.cache_data(show_spinner=False)
def _cached_generar_excel_una_hoja(df_hash, tabla_serv_hash, tabla_rep_hash, tabla_flu_hash, tabla_terc_hash,
                                    modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                                    incluir_terceros, kms_excluidos_tup, unificar_tabla):
    return gep.generar_excel_detallado_una_hoja(
        df=df,
        tabla_serv=tabla_serv_export,
        tabla_repuestos=tabla_rep_export,
        tabla_fluidos=tabla_flu_export,
        tabla_terc=tabla_terc_export if incluir_terceros else None,
        modelo_nombre=modelo_nombre,
        km_inicio=km_inicio,
        km_fin=km_fin,
        precio_hh=precio_hh,
        descuento_mo=descuento_mo,
        incluir_terceros=incluir_terceros,
        kms_excluidos=list(kms_excluidos_tup),
        unificar_tabla=unificar_tabla,
    )

@st.cache_data(show_spinner=False)
def _cached_generar_pdf_resumido(df_hash, tabla_serv_hash, tabla_rep_hash, tabla_flu_hash, tabla_terc_hash,
                                  modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                                  incluir_terceros, kms_excluidos_tup, marca_sin_precio):
    return gpp.generar_pdf_resumido(
        df=df,
        modelo_nombre=modelo_nombre,
        km_inicio=km_inicio,
        km_fin=km_fin,
        precio_hh=precio_hh,
        descuento_mo=descuento_mo,
        descuento_extra=0,
        incluir_terceros=incluir_terceros,
        kms_excluidos=list(kms_excluidos_tup),
        marca_sin_precio=marca_sin_precio,
    )

@st.cache_data(show_spinner=False)
def _cached_generar_pdf_detallado(df_hash, tabla_serv_hash, tabla_rep_hash, tabla_flu_hash, tabla_terc_hash,
                                   modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                                   incluir_terceros, cols_fijas_serv, cols_fijas_rep, cols_fijas_flu,
                                   kms_excluidos_tup, marca_sin_precio):
    return gpp.generar_pdf_detallado(
        df=df,
        tabla_serv=tabla_serv_export,
        tabla_completa=tabla_rep_export,
        tabla_fluidos=tabla_flu_export,
        modelo_nombre=modelo_nombre,
        km_inicio=km_inicio,
        km_fin=km_fin,
        precio_hh=precio_hh,
        descuento_mo=descuento_mo,
        descuento_extra=0,
        incluir_terceros=incluir_terceros,
        tabla_terc=tabla_terc_export,
        cols_fijas_serv=cols_fijas_serv,
        cols_fijas_rep=cols_fijas_rep,
        cols_fijas_flu=cols_fijas_flu,
        kms_excluidos=list(kms_excluidos_tup),
        marca_sin_precio=marca_sin_precio,
    )

df_hash = _hash_df(df)
t_serv_h = _hash_df(tabla_serv_export)
t_rep_h = _hash_df(tabla_rep_export)
t_flu_h = _hash_df(tabla_flu_export)
t_terc_h = _hash_df(tabla_terc_export)
kms_excluidos_tup = tuple(sorted(kms_excluidos))

cols_fijas_serv = 2 if ocultar_codigos else 3
cols_fijas_rep = 8
if ocultar_codigos:
    cols_fijas_rep -= 1
if ocultar_detalle_rep:
    cols_fijas_rep -= 4
cols_fijas_flu = cols_fijas_rep

export_state_sig = (
    df_hash, t_serv_h, t_rep_h, t_flu_h, t_terc_h,
    modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
    incluir_terceros, kms_excluidos_tup, ocultar_codigos, ocultar_detalle_rep,
    unificar_excel, marca_sin_precio
)
if st.session_state.get("last_export_sig") != export_state_sig:
    for _k in ("excel_bytes", "excel_una_hoja_bytes", "pdf_resumido", "pdf_detallado"):
        st.session_state.pop(_k, None)
    st.session_state["last_export_sig"] = export_state_sig

col_btn1, col_btn2, col_btn3, col_btn4 = st.columns(4)

# 1. EXCEL POR HOJAS
with col_btn1:
    if st.button("📥 Excel (Por Hojas)", key="gen_excel"):
        with st.spinner("Generando Excel con Repuestos y Fluidos separados..."):
            st.session_state.excel_bytes = _cached_generar_excel(
                df_hash, t_serv_h, t_rep_h, t_flu_h, t_terc_h,
                modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                incluir_terceros, kms_excluidos_tup
            )
    if "excel_bytes" in st.session_state and st.session_state.excel_bytes:
        st.download_button(
            label="⬇️ Descargar Excel (Hojas)",
            data=st.session_state.excel_bytes.getvalue(),
            file_name=f"Preciario_{modelo_info['familia']}_{modelo_info['codigo_modelo']}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# 2. EXCEL DETALLADO EN 1 HOJA (EDITABLE)
with col_btn2:
    if st.button("📊 Excel Detallado (1 Hoja Editable)", key="gen_excel_1h"):
        with st.spinner("Generando Excel detallado en una sola hoja con fórmulas editables..."):
            st.session_state.excel_una_hoja_bytes = _cached_generar_excel_una_hoja(
                df_hash, t_serv_h, t_rep_h, t_flu_h, t_terc_h,
                modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                incluir_terceros, kms_excluidos_tup, unificar_excel
            )
    if "excel_una_hoja_bytes" in st.session_state and st.session_state.excel_una_hoja_bytes:
        st.download_button(
            label="⬇️ Descargar Excel (1 Hoja)",
            data=st.session_state.excel_una_hoja_bytes.getvalue(),
            file_name=f"Detallado_Editable_{modelo_info['familia']}_{modelo_info['codigo_modelo']}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# 3. PDF RESUMIDO
with col_btn3:
    if st.button("📄 Generar PDF Resumido", key="gen_pdf_resum"):
        with st.spinner("Generando PDF resumido..."):
            st.session_state.pdf_resumido = _cached_generar_pdf_resumido(
                df_hash, t_serv_h, t_rep_h, t_flu_h, t_terc_h,
                modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                incluir_terceros, kms_excluidos_tup, marca_sin_precio
            )
    if "pdf_resumido" in st.session_state and st.session_state.pdf_resumido:
        st.download_button(
            label="⬇️ Descargar PDF Resumido",
            data=st.session_state.pdf_resumido.getvalue(),
            file_name=f"Resumen_{modelo_info['familia']}_{modelo_info['codigo_modelo']}.pdf",
            mime="application/pdf"
        )

# 4. PDF DETALLADO
with col_btn4:
    if st.button("📋 Generar PDF Detallado", key="gen_pdf_det"):
        with st.spinner("Generando PDF detallado con Repuestos y Fluidos..."):
            st.session_state.pdf_detallado = _cached_generar_pdf_detallado(
                df_hash, t_serv_h, t_rep_h, t_flu_h, t_terc_h,
                modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo,
                incluir_terceros, cols_fijas_serv, cols_fijas_rep, cols_fijas_flu,
                kms_excluidos_tup, marca_sin_precio
            )
    if "pdf_detallado" in st.session_state and st.session_state.pdf_detallado:
        st.download_button(
            label="⬇️ Descargar PDF Detallado",
            data=st.session_state.pdf_detallado.getvalue(),
            file_name=f"Detallado_{modelo_info['familia']}_{modelo_info['codigo_modelo']}.pdf",
            mime="application/pdf"
        )

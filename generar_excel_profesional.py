from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
import pandas as pd
from datetime import date


# ─── Paleta de colores ────────────────────────────────────────────────
AZUL_OSCURO   = "1B3A6B"
AZUL_MEDIO    = "2E5FAC"
AZUL_CLARO    = "D6E4F7"
GRIS_CLARO    = "F5F7FA"
GRIS_MEDIO    = "E2E8F0"
BLANCO        = "FFFFFF"
ROJO_ACC      = "C00000"
TEXTO_BLANCO  = "FFFFFF"
TEXTO_OSCURO  = "1A1A2E"


def _border(style="thin"):
    s = Side(style=style, color="BFCDE0")
    return Border(left=s, right=s, top=s, bottom=s)


def _header_style(cell, bg=AZUL_OSCURO, fg=TEXTO_BLANCO, size=11, bold=True, center=True):
    cell.font = Font(name="Arial", bold=bold, color=fg, size=size)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center" if center else "left",
                               vertical="center", wrap_text=True)
    cell.border = _border()


def _total_style(cell, center=True):
    cell.font = Font(name="Arial", bold=True, color=TEXTO_BLANCO, size=10)
    cell.fill = PatternFill("solid", fgColor=ROJO_ACC)
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center")
    cell.border = _border()


def _data_style(cell, alt=False, center=False):
    cell.font = Font(name="Arial", size=10, color=TEXTO_OSCURO)
    cell.fill = PatternFill("solid", fgColor=AZUL_CLARO if alt else BLANCO)
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center")
    cell.border = _border()


def _currency(cell):
    cell.number_format = '#,##0.00'


def _set_col_widths(ws, widths: dict):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# ─── PORTADA ──────────────────────────────────────────────────────────
def _fmt_km_lbl(k):
    try:
        val = int(k)
        return "1K" if val == 1000 else f"{val // 1000}K"
    except (ValueError, TypeError):
        return str(k)


def _hoja_portada(wb, modelo_nombre, km_inicio, km_fin, precio_hh,
                  descuento_mo, descuento_extra,
                  total_mo, total_terc, total_rep, total_flu, incluir_terceros,
                  kms_excluidos=None):
    ws = wb.active
    ws.title = "Portada"
    ws.sheet_view.showGridLines = False

    # Cabecera azul oscuro filas 1-8
    for row in range(1, 9):
        for col in range(1, 9):
            ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=AZUL_OSCURO)

    ws.merge_cells("B2:H3")
    t = ws["B2"]
    t.value = "PRECIARIO DE MANTENIMIENTO"
    t.font = Font(name="Arial", bold=True, size=22, color=TEXTO_BLANCO)
    t.alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("B4:H5")
    s = ws["B4"]
    s.value = f"Modelo: {modelo_nombre}"
    s.font = Font(name="Arial", size=14, color="BDD7EE")
    s.alignment = Alignment(horizontal="left", vertical="center")

    ws.merge_cells("B6:H7")
    d = ws["B6"]
    d.value = f"Rango: {km_inicio:,} – {km_fin:,} km  |  Fecha: {date.today().strftime('%d/%m/%Y')}"
    d.font = Font(name="Arial", size=11, color="9DC3E6")
    d.alignment = Alignment(horizontal="left", vertical="center")

    # Línea separadora roja
    for col in range(1, 9):
        ws.cell(row=8, column=col).fill = PatternFill("solid", fgColor=ROJO_ACC)
    ws.row_dimensions[8].height = 4

    for r in [1, 2, 3, 4, 5, 6, 7]:
        ws.row_dimensions[r].height = 24
    ws.row_dimensions[2].height = 34

    # ── Bloque parámetros ──────────────────────────────────────────
    params = [
        ("Parámetros del Preciario",    None,                    True),
        ("",                            None,                    False),
        ("Modelo seleccionado",         modelo_nombre,           False),
        ("KM inicial",                  f"{km_inicio:,} km",     False),
        ("KM final",                    f"{km_fin:,} km",        False),
        ("Precio Hora Hombre",          f"S/ {precio_hh:,.2f}",  False),
        ("Descuento Mano de Obra",      f"{descuento_mo}%",      False),
    ]
    if kms_excluidos:
        excl_str = ", ".join(_fmt_km_lbl(k) for k in sorted(kms_excluidos))
        params.append(("Mantenimientos excluidos", excl_str, False))

    for i, (label, val, is_title) in enumerate(params, start=10):
        for col in range(2, 8):
            ws.cell(row=i, column=col).fill = PatternFill("solid", fgColor=GRIS_CLARO)
        cl = ws.cell(row=i, column=2, value=label)
        cv = ws.cell(row=i, column=5, value=val)
        if is_title:
            cl.font = Font(name="Arial", bold=True, size=12, color=AZUL_OSCURO)
        else:
            cl.font = Font(name="Arial", size=10, color=TEXTO_OSCURO)
            cv.font = Font(name="Arial", bold=True, size=10, color=AZUL_MEDIO)
        cl.alignment = Alignment(horizontal="left", vertical="center")
        cv.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[i].height = 20

    # ── Bloque resumen en soles ────────────────────────────────────
    resumen_start = 10 + len(params) + 2   # 2 filas de separación

    # Título resumen
    for col in range(2, 8):
        ws.cell(row=resumen_start, column=col).fill = PatternFill("solid", fgColor=AZUL_OSCURO)
    tit = ws.cell(row=resumen_start, column=2, value="Resumen de Costos (S/)")
    tit.font = Font(name="Arial", bold=True, size=12, color=TEXTO_BLANCO)
    tit.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[resumen_start].height = 22

    # Encabezados columnas resumen
    r_enc = resumen_start + 1
    for col in range(2, 8):
        ws.cell(row=r_enc, column=col).fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    enc_sec  = ws.cell(row=r_enc, column=2, value="Sección")
    enc_mto  = ws.cell(row=r_enc, column=6, value="Monto Total (S/)")
    for c in [enc_sec, enc_mto]:
        c.font      = Font(name="Arial", bold=True, size=10, color=TEXTO_BLANCO)
        c.alignment = Alignment(horizontal="left" if c == enc_sec else "right",
                                vertical="center")
    ws.row_dimensions[r_enc].height = 20

    # Filas de resumen
    secciones = [
        ("Mano de Obra",        total_mo),
        ("Repuestos",           total_rep),
        ("Fluidos",             total_flu),
    ]
    if incluir_terceros and total_terc > 0:
        secciones.insert(1, ("Servicios Complementarios", total_terc))

    total_general = total_mo + total_rep + total_flu + (total_terc if (incluir_terceros and total_terc > 0) else 0)

    for idx, (seccion, monto) in enumerate(secciones):
        r_sec = r_enc + 1 + idx
        alt   = idx % 2 == 1
        for col in range(2, 8):
            ws.cell(row=r_sec, column=col).fill = PatternFill(
                "solid", fgColor=AZUL_CLARO if alt else BLANCO
            )
        c_sec = ws.cell(row=r_sec, column=2, value=seccion)
        c_mto = ws.cell(row=r_sec, column=6, value=monto)
        c_sec.font      = Font(name="Arial", size=10, color=TEXTO_OSCURO)
        c_mto.font      = Font(name="Arial", size=10, color=TEXTO_OSCURO)
        c_sec.alignment = Alignment(horizontal="left",  vertical="center")
        c_mto.alignment = Alignment(horizontal="right", vertical="center")
        c_mto.number_format = '#,##0.00'
        ws.row_dimensions[r_sec].height = 18

    # Fila TOTAL GENERAL
    r_tot = r_enc + 1 + len(secciones)
    for col in range(2, 8):
        ws.cell(row=r_tot, column=col).fill = PatternFill("solid", fgColor=ROJO_ACC)
    c_tlabel = ws.cell(row=r_tot, column=2, value="TOTAL GENERAL")
    c_tmonto = ws.cell(row=r_tot, column=6, value=total_general)
    c_tlabel.font = Font(name="Arial", bold=True, size=11, color=TEXTO_BLANCO)
    c_tmonto.font = Font(name="Arial", bold=True, size=11, color=TEXTO_BLANCO)
    c_tlabel.alignment = Alignment(horizontal="left",  vertical="center", indent=1)
    c_tmonto.alignment = Alignment(horizontal="right", vertical="center")
    c_tmonto.number_format = '#,##0.00'
    ws.row_dimensions[r_tot].height = 22

    # Anchos de columna
    for col_letter, w in [("A",3),("B",32),("C",4),("D",4),("E",4),("F",20),("G",4),("H",4)]:
        ws.column_dimensions[col_letter].width = w


# ─── Función auxiliar para escribir tabla con formato ─────────────────
def _escribir_tabla(ws, df, start_row=1, title=None, km_cols_start=None, currency_cols=None):
    ws.sheet_view.showGridLines = False
    r = start_row

    if title:
        ws.merge_cells(start_row=r, start_column=1,
                       end_row=r, end_column=len(df.columns))
        tc = ws.cell(row=r, column=1, value=title)
        tc.font      = Font(name="Arial", bold=True, size=12, color=TEXTO_BLANCO)
        tc.fill      = PatternFill("solid", fgColor=AZUL_MEDIO)
        tc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        tc.border    = _border()
        ws.row_dimensions[r].height = 22
        r += 1

    for col_idx, col_name in enumerate(df.columns, start=1):
        c = ws.cell(row=r, column=col_idx, value=str(col_name))
        _header_style(c)
    ws.row_dimensions[r].height = 30
    r += 1

    is_total_last = False
    if len(df) > 0:
        if any(str(v).upper() == "TOTAL" for v in df.iloc[-1].values):
            is_total_last = True

    for df_row_idx, (_, row) in enumerate(df.iterrows()):
        is_total       = is_total_last and df_row_idx == len(df) - 1
        is_total_soles = any(str(v) == "TOTAL S/" for v in row.values)
        alt            = df_row_idx % 2 == 1

        for col_idx, (col_name, val) in enumerate(row.items(), start=1):
            c = ws.cell(row=r, column=col_idx)
            if isinstance(val, str) and val not in ("", "nan"):
                try:
                    val = float(val)
                except ValueError:
                    pass
            c.value = val if not (isinstance(val, float) and pd.isna(val)) else ""

            if is_total:
                _total_style(c, center=(col_idx > 2))
            elif is_total_soles:
                c.font      = Font(name="Arial", bold=True, color=TEXTO_BLANCO, size=10)
                c.fill      = PatternFill("solid", fgColor=AZUL_OSCURO)
                c.alignment = Alignment(horizontal="center" if col_idx > 2 else "left",
                                        vertical="center")
                c.border    = _border()
                if isinstance(c.value, (int, float)):
                    _currency(c)
            else:
                _data_style(c, alt=alt,
                            center=(col_idx > 2 and km_cols_start is not None
                                    and col_idx > km_cols_start))

            is_km_col   = km_cols_start is not None and col_idx >= km_cols_start
            is_curr_col = currency_cols and col_name in currency_cols
            if (is_km_col or is_curr_col) and isinstance(c.value, (int, float)):
                _currency(c)

        ws.row_dimensions[r].height = 18
        r += 1
    return r + 1


# ─── HOJA PRECIARIO RESUMEN ───────────────────────────────────────────
def _hoja_preciario(wb, df):
    ws = wb.create_sheet("Preciario")
    _escribir_tabla(ws, df, start_row=2,
                    title="Resumen de Costos por Kilometraje",
                    currency_cols=["Servicios", "Servicios complementarios", "Repuestos", "Fluidos", "Total"])
    _set_col_widths(ws, {"A":8, "B":16, "C":20, "D":16, "E":16, "F":16, "G":16, "H":16})


# ─── HOJA SERVICIOS ───────────────────────────────────────────────────
def _hoja_servicios(wb, tabla_serv):
    ws = wb.create_sheet("Servicios MO")
    tiene_codigo = "Código" in tabla_serv.columns
    km_start = 4 if tiene_codigo else 3
    _escribir_tabla(ws, tabla_serv, start_row=2,
                    title="Detalle de Mano de Obra (horas estándar por KM)",
                    km_cols_start=km_start)
    ws.column_dimensions["A"].width = 6
    if tiene_codigo:
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 36
        for i, _ in enumerate(tabla_serv.columns[3:], start=4):
            ws.column_dimensions[get_column_letter(i)].width = 11
    else:
        ws.column_dimensions["B"].width = 46  # descripción más ancha
        for i, _ in enumerate(tabla_serv.columns[2:], start=3):
            ws.column_dimensions[get_column_letter(i)].width = 11


# ─── HOJA SERVICIOS COMPLEMENTARIOS ─────────────────────────────────────
def _hoja_terceros(wb, tabla_terc):
    ws = wb.create_sheet("Serv. Complementarios")
    tiene_codigo = "Código" in tabla_terc.columns
    km_start = 4 if tiene_codigo else 3
    _escribir_tabla(ws, tabla_terc, start_row=2,
                    title="Detalle de Servicios Complementarios (S/) por KM",
                    km_cols_start=km_start)
    ws.column_dimensions["A"].width = 6
    if tiene_codigo:
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 36
        for i in range(4, len(tabla_terc.columns) + 1):
            ws.column_dimensions[get_column_letter(i)].width = 12
    else:
        ws.column_dimensions["B"].width = 46
        for i in range(3, len(tabla_terc.columns) + 1):
            ws.column_dimensions[get_column_letter(i)].width = 12


# ─── HOJA DETALLE DE MATERIALES (REPUESTOS O FLUIDOS) ──────────────────
def _hoja_materiales(wb, tabla_mat, sheet_name="Repuestos", title="Detalle de Repuestos por Kilometraje (S/)"):
    ws = wb.create_sheet(sheet_name)
    tiene_codigo   = "Código" in tabla_mat.columns
    tiene_cant     = "Cant." in tabla_mat.columns
    # km_start = número de columnas fijas + 1
    cols_fijas = sum([
        1,                        # Descripción siempre
        1 if tiene_codigo else 0,
        4 if tiene_cant else 0,   # Cant, VVUnit, VVenta, Dscto
        1,                        # V.Venta Final siempre
    ])
    km_start = cols_fijas + 1

    _escribir_tabla(ws, tabla_mat, start_row=2,
                    title=title,
                    km_cols_start=km_start,
                    currency_cols={"V.V.Unit.", "V.Venta", "V.Venta Final"})

    col_idx = 1
    if tiene_codigo:
        ws.column_dimensions[get_column_letter(col_idx)].width = 16
        col_idx += 1
    ws.column_dimensions[get_column_letter(col_idx)].width = 40  # Descripción
    col_idx += 1
    if tiene_cant:
        for w in [8, 12, 14, 10]:
            ws.column_dimensions[get_column_letter(col_idx)].width = w
            col_idx += 1
    ws.column_dimensions[get_column_letter(col_idx)].width = 16  # V.Venta Final
    col_idx += 1
    for i in range(col_idx, len(tabla_mat.columns) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 13


# ─── FUNCIÓN PRINCIPAL ────────────────────────────────────────────────
def generar_excel_profesional(df, tabla_serv, tabla_repuestos, tabla_fluidos=None,
                               tabla_terc=None,
                               modelo_nombre="", km_inicio=0, km_fin=0,
                               precio_hh=0, descuento_mo=0, descuento_extra=0,
                               incluir_terceros=True, kms_excluidos=None):

    # Calcular totales por sección desde df
    total_mo   = df["Servicios"].sum() if "Servicios" in df.columns else 0.0
    total_terc = df["Servicios complementarios"].sum() if ("Servicios complementarios" in df.columns and incluir_terceros) else 0.0
    total_rep  = df["Repuestos"].sum() if "Repuestos" in df.columns else 0.0
    total_flu  = df["Fluidos"].sum() if "Fluidos" in df.columns else 0.0

    wb = Workbook()

    _hoja_portada(wb, modelo_nombre, km_inicio, km_fin, precio_hh,
                  descuento_mo, descuento_extra,
                  total_mo, total_terc, total_rep, total_flu, incluir_terceros,
                  kms_excluidos=kms_excluidos)

    _hoja_preciario(wb, df)
    _hoja_servicios(wb, tabla_serv)

    if incluir_terceros and tabla_terc is not None:
        _hoja_terceros(wb, tabla_terc)

    _hoja_materiales(wb, tabla_repuestos, sheet_name="Repuestos",
                     title="Detalle de Repuestos por Kilometraje (S/)")

    if tabla_fluidos is not None and not tabla_fluidos.empty:
        _hoja_materiales(wb, tabla_fluidos, sheet_name="Fluidos",
                         title="Detalle de Fluidos por Kilometraje (S/)")

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════════════════
# EXCEL DETALLADO EN UNA SOLA HOJA (EDITABLE CON FÓRMULAS)
# ═══════════════════════════════════════════════════════════════════════

INPUT_BG = "FFF9DB"
INPUT_FG = "003399"


def _input_style(cell, center=True, bold=False, num_format=None):
    cell.font = Font(name="Arial", size=10, bold=bold, color=INPUT_FG)
    cell.fill = PatternFill("solid", fgColor=INPUT_BG)
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center")
    cell.border = _border()
    if num_format:
        cell.number_format = num_format


def _separar_fijas_y_km_excel(df):
    cols = list(df.columns)
    for i, c in enumerate(cols):
        c_str = str(c).strip().upper()
        if (c_str.endswith("K") and (c_str[:-1].isdigit() or c_str == "1K")) or c_str in ("1000", "1K") or (c_str.isdigit() and int(c_str) >= 1000):
            return cols[:i], cols[i:]
    return cols, []


def _titulo_seccion_hoja(ws, row, n_cols, texto):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max(n_cols, 1))
    tc = ws.cell(row=row, column=1, value=texto)
    tc.font = Font(name="Arial", bold=True, size=11, color=TEXTO_BLANCO)
    tc.fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    tc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col_i in range(1, max(n_cols, 1) + 1):
        ws.cell(row=row, column=col_i).border = _border()
        ws.cell(row=row, column=col_i).fill = PatternFill("solid", fgColor=AZUL_MEDIO)
    ws.row_dimensions[row].height = 22
    return row + 1


def _to_float_or_none(val):
    if val is None or val == "" or (isinstance(val, float) and pd.isna(val)):
        return None
    try:
        return float(val)
    except (ValueError, TypeError):
        return None


def _escribir_fila_material_editable(ws, r, row, col_pos, km_cols, alt, has_detail):
    """Escribe una fila editable de repuesto o fluido con fórmulas de V.Venta, V.Venta Final y KMs."""
    for fixed_name in ("Item", "Código", "Descripción"):
        if fixed_name in col_pos:
            ci = col_pos[fixed_name]
            val = row[fixed_name]
            c = ws.cell(row=r, column=ci, value="" if pd.isna(val) else val)
            _data_style(c, alt=alt, center=(fixed_name != "Descripción"))

    vv_final_cell_ref = None
    vv_final_num = _to_float_or_none(row.get("V.Venta Final", 0)) or 0.0

    if has_detail:
        ci_cant = col_pos["Cant."]
        ci_vv_u = col_pos["V.V.Unit."]
        ci_vven = col_pos["V.Venta"]
        ci_dsc  = col_pos["Dscto."]
        ci_vfin = col_pos["V.Venta Final"]

        cant_coord = f"{get_column_letter(ci_cant)}{r}"
        vvu_coord  = f"{get_column_letter(ci_vv_u)}{r}"
        vven_coord = f"{get_column_letter(ci_vven)}{r}"
        dsc_coord  = f"{get_column_letter(ci_dsc)}{r}"
        vfin_coord = f"{get_column_letter(ci_vfin)}{r}"
        vv_final_cell_ref = vfin_coord

        c_cant = ws.cell(row=r, column=ci_cant, value=_to_float_or_none(row["Cant."]) or 0.0)
        _input_style(c_cant, center=True, num_format="#,##0.00")

        c_vvu = ws.cell(row=r, column=ci_vv_u, value=_to_float_or_none(row["V.V.Unit."]) or 0.0)
        _input_style(c_vvu, center=True, num_format="#,##0.00")

        c_vven = ws.cell(row=r, column=ci_vven, value=f"=ROUND({cant_coord}*{vvu_coord}, 2)")
        _data_style(c_vven, alt=alt, center=True)
        _currency(c_vven)

        dscto_pct = (_to_float_or_none(row["Dscto."]) or 0.0) / 100.0
        c_dsc = ws.cell(row=r, column=ci_dsc, value=dscto_pct)
        _input_style(c_dsc, center=True, num_format="0.0%")

        c_vfin = ws.cell(row=r, column=ci_vfin, value=f"=ROUND({vven_coord}*(1-{dsc_coord}), 2)")
        _data_style(c_vfin, alt=alt, center=True)
        c_vfin.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
        _currency(c_vfin)
    elif "V.Venta Final" in col_pos:
        ci_vfin = col_pos["V.Venta Final"]
        vv_final_cell_ref = f"{get_column_letter(ci_vfin)}{r}"
        c_vfin = ws.cell(row=r, column=ci_vfin, value=vv_final_num)
        _input_style(c_vfin, center=True, bold=True, num_format="#,##0.00")

    for km_lbl in km_cols:
        if km_lbl not in col_pos:
            continue
        ci_km = col_pos[km_lbl]
        val_km = _to_float_or_none(row.get(km_lbl))
        c_km = ws.cell(row=r, column=ci_km)
        if val_km is not None:
            if vv_final_cell_ref and abs(val_km - vv_final_num) < 0.01:
                c_km.value = f"={vv_final_cell_ref}"
            elif vv_final_cell_ref and vv_final_num > 0:
                ratio = round(val_km / vv_final_num, 6)
                c_km.value = f"=ROUND({vv_final_cell_ref}*{ratio}, 2)"
            else:
                c_km.value = val_km
        else:
            c_km.value = None
        _data_style(c_km, alt=alt, center=True)
        _currency(c_km)


def _escribir_materiales_editables(ws, start_row, title, tabla_mat, km_cols, total_cells_out):
    cols = list(tabla_mat.columns)
    n_cols = len(cols)
    r = _titulo_seccion_hoja(ws, start_row, n_cols, title)

    for col_idx, col_name in enumerate(cols, start=1):
        c = ws.cell(row=r, column=col_idx, value=str(col_name))
        _header_style(c, size=10)
    ws.row_dimensions[r].height = 26
    r += 1

    # Separar filas de datos de la fila TOTAL si existe
    data_rows = []
    for _, row in tabla_mat.iterrows():
        if any(str(v).strip().upper() == "TOTAL" for v in row.values):
            continue
        data_rows.append(row)

    if not data_rows:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n_cols)
        c = ws.cell(row=r, column=1, value="Sin ítems registrados en esta sección.")
        _data_style(c, alt=False, center=False)
        ws.row_dimensions[r].height = 18
        return r + 2

    col_pos = {name: idx for idx, name in enumerate(cols, start=1)}
    has_detail = all(k in col_pos for k in ("Cant.", "V.V.Unit.", "V.Venta", "Dscto."))

    first_data_row = r
    for idx_row, row in enumerate(data_rows):
        alt = idx_row % 2 == 1
        _escribir_fila_material_editable(ws, r, row, col_pos, km_cols, alt, has_detail)
        ws.row_dimensions[r].height = 18
        r += 1

    last_data_row = r - 1

    # Fila TOTAL con fórmulas =SUM(...)
    for ci in range(1, n_cols + 1):
        col_name = cols[ci - 1]
        c = ws.cell(row=r, column=ci)
        if col_name == "Descripción":
            c.value = "TOTAL"
            _total_style(c, center=False)
        elif col_name in km_cols:
            col_let = get_column_letter(ci)
            c.value = f"=SUM({col_let}{first_data_row}:{col_let}{last_data_row})"
            _total_style(c, center=True)
            _currency(c)
            total_cells_out[col_name] = f"{col_let}{r}"
        else:
            c.value = ""
            _total_style(c, center=True)
    ws.row_dimensions[r].height = 20
    return r + 2


def _escribir_cabecera_y_parametros_una_hoja(ws, total_sheet_cols, modelo_nombre, km_inicio, km_fin,
                                             precio_hh, descuento_mo, kms_excluidos=None):
    """Escribe la cabecera principal y los parámetros editables compartidos para la hoja única."""
    for row_i in range(1, 3):
        for col_i in range(1, total_sheet_cols + 1):
            ws.cell(row=row_i, column=col_i).fill = PatternFill("solid", fgColor=AZUL_OSCURO)

    split_col = max(total_sheet_cols - 2, 2)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=split_col)
    t = ws.cell(row=1, column=1, value="PRECIARIO DE MANTENIMIENTO — DETALLADO EDITABLE")
    t.font = Font(name="Arial", bold=True, size=16, color=TEXTO_BLANCO)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells(start_row=1, start_column=split_col + 1, end_row=1, end_column=total_sheet_cols)
    f_cell = ws.cell(row=1, column=split_col + 1, value=f"Generado el {date.today().strftime('%d/%m/%Y')}")
    f_cell.font = Font(name="Arial", size=10, color="9DC3E6")
    f_cell.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=split_col)
    s = ws.cell(row=2, column=1, value=f"Modelo: {modelo_nombre}")
    s.font = Font(name="Arial", size=11, color="BDD7EE")
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells(start_row=2, start_column=split_col + 1, end_row=2, end_column=total_sheet_cols)
    r_cell = ws.cell(row=2, column=split_col + 1, value=f"Rango: {km_inicio:,} – {km_fin:,} km")
    r_cell.font = Font(name="Arial", size=10, color="9DC3E6")
    r_cell.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[2].height = 20

    for col_i in range(1, total_sheet_cols + 1):
        ws.cell(row=3, column=col_i).fill = PatternFill("solid", fgColor=ROJO_ACC)
    ws.row_dimensions[3].height = 4

    r = 5
    r = _titulo_seccion_hoja(ws, r, total_sheet_cols,
                             "Parámetros de Cotización (edita las celdas amarillas para recalcular automáticamente)")

    label_end_col = 2
    val_col = 3

    def _escribir_param_texto(row_idx, label, valor):
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=label_end_col)
        ws.merge_cells(start_row=row_idx, start_column=val_col, end_row=row_idx, end_column=total_sheet_cols)
        cl = ws.cell(row=row_idx, column=1, value=label)
        cv = ws.cell(row=row_idx, column=val_col, value=valor)
        for ci in range(1, total_sheet_cols + 1):
            ws.cell(row=row_idx, column=ci).fill = PatternFill("solid", fgColor=GRIS_CLARO)
            ws.cell(row=row_idx, column=ci).border = _border()
        cl.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
        cv.font = Font(name="Arial", size=10, color=AZUL_OSCURO)
        cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cv.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[row_idx].height = 19

    def _escribir_param_input(row_idx, label, valor, num_format, nota):
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=label_end_col)
        cl = ws.cell(row=row_idx, column=1, value=label)
        cl.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
        cl.fill = PatternFill("solid", fgColor=GRIS_CLARO)
        cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for ci in range(1, label_end_col + 1):
            ws.cell(row=row_idx, column=ci).fill = PatternFill("solid", fgColor=GRIS_CLARO)
            ws.cell(row=row_idx, column=ci).border = _border()

        cv = ws.cell(row=row_idx, column=val_col, value=valor)
        _input_style(cv, center=True, bold=True, num_format=num_format)

        if val_col + 1 <= total_sheet_cols:
            ws.merge_cells(start_row=row_idx, start_column=val_col + 1, end_row=row_idx, end_column=total_sheet_cols)
            cn = ws.cell(row=row_idx, column=val_col + 1, value=nota)
            cn.font = Font(name="Arial", size=9, italic=True, color="555555")
            cn.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            for ci in range(val_col + 1, total_sheet_cols + 1):
                ws.cell(row=row_idx, column=ci).fill = PatternFill("solid", fgColor=GRIS_CLARO)
                ws.cell(row=row_idx, column=ci).border = _border()

        ws.row_dimensions[row_idx].height = 20
        return f"${get_column_letter(val_col)}${row_idx}"

    _escribir_param_texto(r, "Modelo", modelo_nombre); r += 1
    _escribir_param_texto(r, "Rango de Kilometraje", f"{km_inicio:,} – {km_fin:,} km"); r += 1
    if kms_excluidos:
        excl_str = ", ".join(_fmt_km_lbl(k) for k in sorted(kms_excluidos))
        _escribir_param_texto(r, "Mantenimientos excluidos", excl_str); r += 1

    hh_ref  = _escribir_param_input(r, "Precio Hora Hombre (S/)", float(precio_hh), "#,##0.00",
                                    "← Editable: actualiza el cálculo de Mano de Obra"); r += 1
    dmo_ref = _escribir_param_input(r, "Descuento Mano de Obra", float(descuento_mo) / 100.0, "0.0%",
                                    "← Editable: porcentaje de descuento aplicado a Mano de Obra"); r += 1
    igv_ref = _escribir_param_input(r, "IGV", 0.18, "0.0%",
                                    "← Editable: tasa de IGV aplicada en los totales finales"); r += 1
    return r + 1, hh_ref, dmo_ref, igv_ref


def _configurar_hoja_una_pagina(ws, cols_fijas_serv, total_sheet_cols):
    ws.column_dimensions["A"].width = 7
    if "Código" in cols_fijas_serv:
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 42
        start_num_col = 4
    else:
        ws.column_dimensions["B"].width = 46
        start_num_col = 3

    for ci in range(start_num_col, total_sheet_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 14

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _escribir_notas_servicios(ws, r, tabla_serv, n_cols):
    notas_servicios = {
        "A101": "[1] Incluye: Encendido de motor, Revisión de niveles, Presión de llantas (5), Revisión de luces",
        "A102": "[2] Incluye: Encendido de motor, Revisión de niveles, Presión de llantas (5), Revisión de luces",
        "A103": "[3] Incluye: Encendido de motor, Revisión de niveles, Regulación de frenos, Presión de llantas (5), Revisión de luces",
    }
    if "Código" in tabla_serv.columns:
        codigos_en_tabla = [str(v).strip() for v in tabla_serv["Código"].tolist()]
        for cod, texto in notas_servicios.items():
            if cod in codigos_en_tabla:
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n_cols)
                cn = ws.cell(row=r, column=1, value=texto)
                cn.font = Font(name="Arial", italic=True, size=9, color="444444")
                cn.alignment = Alignment(horizontal="left", vertical="center")
                ws.row_dimensions[r].height = 16
                r += 1
    return r


def _generar_excel_unificado(ws, tabla_serv, tabla_repuestos, tabla_fluidos, tabla_terc,
                             cols_fijas_serv, km_cols, modelo_nombre, km_inicio, km_fin,
                             precio_hh, descuento_mo, incluir_terceros, kms_excluidos):
    """Construye una única tabla continua (MO -> Terceros -> Repuestos -> Fluidos) con totales al pie."""
    cols_base = list(tabla_repuestos.columns) if tabla_repuestos is not None else (list(cols_fijas_serv) + list(km_cols))
    cols = cols_base + ["Total Rango"]
    total_sheet_cols = max(len(cols), 6)

    r, hh_ref, dmo_ref, igv_ref = _escribir_cabecera_y_parametros_una_hoja(
        ws, total_sheet_cols, modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo, kms_excluidos
    )

    r = _titulo_seccion_hoja(ws, r, len(cols), "Preciario Detallado Unificado (S/ por KM)")
    for col_idx, col_name in enumerate(cols, start=1):
        c = ws.cell(row=r, column=col_idx, value=str(col_name))
        _header_style(c, size=10)
    ws.row_dimensions[r].height = 26
    r += 1

    col_pos = {name: idx for idx, name in enumerate(cols, start=1)}
    has_detail = all(k in col_pos for k in ("Cant.", "V.V.Unit.", "V.Venta", "Dscto."))
    first_km_col_let = get_column_letter(col_pos[km_cols[0]]) if km_cols else None
    last_km_col_let  = get_column_letter(col_pos[km_cols[-1]]) if km_cols else None

    first_data_row = r
    item_seq = 1

    # 1. Mano de Obra (en S/ por KM usando tarifa HH y dscto MO)
    serv_data_rows = [
        row for _, row in tabla_serv.iterrows()
        if not any(str(v).strip().upper() in ("TOTAL", "TOTAL S/") for v in row.values)
    ]
    for row in serv_data_rows:
        alt = (item_seq - 1) % 2 == 1
        ws.cell(row=r, column=col_pos["Item"], value=item_seq)
        _data_style(ws.cell(row=r, column=col_pos["Item"]), alt=alt, center=True)

        if "Código" in col_pos and "Código" in row:
            c_cod = ws.cell(row=r, column=col_pos["Código"], value=row["Código"])
            _data_style(c_cod, alt=alt, center=True)

        c_desc = ws.cell(row=r, column=col_pos["Descripción"], value=row["Descripción"])
        _data_style(c_desc, alt=alt, center=False)

        vvu_mo_ref = hh_ref
        dsc_mo_ref = dmo_ref
        if has_detail:
            for blank_col in ("Cant.", "V.Venta", "V.Venta Final"):
                _data_style(ws.cell(row=r, column=col_pos[blank_col], value=None), alt=alt, center=True)

            c_vvu = ws.cell(row=r, column=col_pos["V.V.Unit."], value=f"={hh_ref}")
            _data_style(c_vvu, alt=alt, center=True)
            _currency(c_vvu)
            vvu_mo_ref = f"{get_column_letter(col_pos['V.V.Unit.'])}{r}"

            c_dsc = ws.cell(row=r, column=col_pos["Dscto."], value=f"={dmo_ref}")
            _data_style(c_dsc, alt=alt, center=True)
            c_dsc.number_format = "0.0%"
            dsc_mo_ref = f"{get_column_letter(col_pos['Dscto.'])}{r}"
        elif "V.Venta Final" in col_pos:
            _data_style(ws.cell(row=r, column=col_pos["V.Venta Final"], value=None), alt=alt, center=True)

        for km_lbl in km_cols:
            hrs = _to_float_or_none(row.get(km_lbl)) or 0.0
            c_km = ws.cell(row=r, column=col_pos[km_lbl],
                           value=f"=ROUND({hrs}*{vvu_mo_ref}*(1-{dsc_mo_ref}), 2)")
            _data_style(c_km, alt=alt, center=True)
            _currency(c_km)

        if first_km_col_let and last_km_col_let:
            c_tot = ws.cell(row=r, column=col_pos["Total Rango"],
                            value=f"=SUM({first_km_col_let}{r}:{last_km_col_let}{r})")
            _data_style(c_tot, alt=alt, center=True)
            c_tot.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
            _currency(c_tot)

        ws.row_dimensions[r].height = 18
        r += 1
        item_seq += 1

    # 2. Servicios de Terceros
    if incluir_terceros and tabla_terc is not None and not tabla_terc.empty:
        terc_data_rows = [
            row for _, row in tabla_terc.iterrows()
            if not any(str(v).strip().upper() == "TOTAL" for v in row.values)
        ]
        for row in terc_data_rows:
            alt = (item_seq - 1) % 2 == 1
            ws.cell(row=r, column=col_pos["Item"], value=item_seq)
            _data_style(ws.cell(row=r, column=col_pos["Item"]), alt=alt, center=True)

            if "Código" in col_pos and "Código" in row:
                _data_style(ws.cell(row=r, column=col_pos["Código"], value=row["Código"]), alt=alt, center=True)

            _data_style(ws.cell(row=r, column=col_pos["Descripción"], value=row["Descripción"]), alt=alt, center=False)

            for empty_col in ("Cant.", "V.V.Unit.", "V.Venta", "Dscto.", "V.Venta Final"):
                if empty_col in col_pos:
                    _data_style(ws.cell(row=r, column=col_pos[empty_col], value=None), alt=alt, center=True)

            for km_lbl in km_cols:
                c_km = ws.cell(row=r, column=col_pos[km_lbl], value=_to_float_or_none(row.get(km_lbl)))
                _input_style(c_km, center=True, num_format="#,##0.00")

            if first_km_col_let and last_km_col_let:
                c_tot = ws.cell(row=r, column=col_pos["Total Rango"],
                                value=f"=SUM({first_km_col_let}{r}:{last_km_col_let}{r})")
                _data_style(c_tot, alt=alt, center=True)
                c_tot.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
                _currency(c_tot)

            ws.row_dimensions[r].height = 18
            r += 1
            item_seq += 1

    # 3 y 4. Repuestos y Fluidos en secuencia continua
    material_sources = [tabla_repuestos]
    if tabla_fluidos is not None and not tabla_fluidos.empty:
        material_sources.append(tabla_fluidos)

    for tbl in material_sources:
        if tbl is None or tbl.empty:
            continue
        for _, row in tbl.iterrows():
            if any(str(v).strip().upper() == "TOTAL" for v in row.values):
                continue
            alt = (item_seq - 1) % 2 == 1
            row_copy = row.copy()
            row_copy["Item"] = item_seq
            _escribir_fila_material_editable(ws, r, row_copy, col_pos, km_cols, alt, has_detail)

            if first_km_col_let and last_km_col_let:
                c_tot = ws.cell(row=r, column=col_pos["Total Rango"],
                                value=f"=SUM({first_km_col_let}{r}:{last_km_col_let}{r})")
                _data_style(c_tot, alt=alt, center=True)
                c_tot.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
                _currency(c_tot)

            ws.row_dimensions[r].height = 18
            r += 1
            item_seq += 1

    last_data_row = r - 1

    # Filas de Totales al pie de la tabla unificada
    sum_cols = list(km_cols) + ["Total Rango"]

    # Fila TOTAL (Sin IGV)
    total_sin_igv_row = r
    for ci, col_name in enumerate(cols, start=1):
        c = ws.cell(row=r, column=ci)
        if col_name == "Descripción":
            c.value = "TOTAL (Sin IGV)"
            _total_style(c, center=False)
        elif col_name in sum_cols:
            col_let = get_column_letter(ci)
            c.value = f"=SUM({col_let}{first_data_row}:{col_let}{last_data_row})" if last_data_row >= first_data_row else 0.0
            _total_style(c, center=True)
            _currency(c)
        else:
            c.value = ""
            _total_style(c, center=True)
    ws.row_dimensions[r].height = 20
    r += 1

    # Fila IGV (18%)
    for ci, col_name in enumerate(cols, start=1):
        c = ws.cell(row=r, column=ci)
        if col_name == "Descripción":
            c.value = "IGV (18%)"
        elif col_name in km_cols:
            col_let = get_column_letter(ci)
            c.value = f"=ROUND({col_let}{total_sin_igv_row}*{igv_ref}, 2)"
            _currency(c)
        elif col_name == "Total Rango" and first_km_col_let and last_km_col_let:
            c.value = f"=SUM({first_km_col_let}{r}:{last_km_col_let}{r})"
            _currency(c)
        else:
            c.value = ""
        c.font = Font(name="Arial", bold=True, color=TEXTO_OSCURO, size=10)
        c.fill = PatternFill("solid", fgColor=GRIS_MEDIO)
        c.alignment = Alignment(horizontal="left" if col_name == "Descripción" else "center", vertical="center")
        c.border = _border()
    ws.row_dimensions[r].height = 19
    r += 1

    # Fila TOTAL CON IGV (18%)
    for ci, col_name in enumerate(cols, start=1):
        c = ws.cell(row=r, column=ci)
        if col_name == "Descripción":
            c.value = "TOTAL CON IGV (18%)"
        elif col_name in km_cols:
            col_let = get_column_letter(ci)
            c.value = f"=ROUND({col_let}{total_sin_igv_row}*(1+{igv_ref}), 2)"
            _currency(c)
        elif col_name == "Total Rango" and first_km_col_let and last_km_col_let:
            c.value = f"=SUM({first_km_col_let}{r}:{last_km_col_let}{r})"
            _currency(c)
        else:
            c.value = ""
        c.font = Font(name="Arial", bold=True, color=TEXTO_BLANCO, size=10)
        c.fill = PatternFill("solid", fgColor=TEXTO_OSCURO)
        c.alignment = Alignment(horizontal="left" if col_name == "Descripción" else "center", vertical="center")
        c.border = _border()
    ws.row_dimensions[r].height = 21
    r += 2

    _escribir_notas_servicios(ws, r, tabla_serv, len(cols))
    _configurar_hoja_una_pagina(ws, cols_fijas_serv, total_sheet_cols)


def generar_excel_detallado_una_hoja(df, tabla_serv, tabla_repuestos, tabla_fluidos=None,
                                     tabla_terc=None,
                                     modelo_nombre="", km_inicio=0, km_fin=0,
                                     precio_hh=0.0, descuento_mo=0.0,
                                     incluir_terceros=True, kms_excluidos=None,
                                     unificar_tabla=False):
    """
    Genera un archivo Excel de una sola hoja replicando el Reporte Detallado en PDF,
    con celdas editables y fórmulas dinámicas. Si unificar_tabla=True, une Mano de Obra,
    Terceros, Repuestos y Fluidos en una única tabla continua.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Preciario Detallado"
    ws.sheet_view.showGridLines = False

    cols_fijas_serv, km_cols = _separar_fijas_y_km_excel(tabla_serv)

    if unificar_tabla:
        _generar_excel_unificado(
            ws, tabla_serv, tabla_repuestos, tabla_fluidos, tabla_terc,
            cols_fijas_serv, km_cols, modelo_nombre, km_inicio, km_fin,
            precio_hh, descuento_mo, incluir_terceros, kms_excluidos
        )
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        return output

    n_cols_serv = len(cols_fijas_serv) + len(km_cols)
    n_cols_rep = len(tabla_repuestos.columns) if tabla_repuestos is not None else 0
    n_cols_res = len(cols_fijas_serv) + len(km_cols) + 1  # +1 para columna TOTAL
    total_sheet_cols = max(n_cols_serv, n_cols_rep, n_cols_res, 6)

    r, hh_ref, dmo_ref, igv_ref = _escribir_cabecera_y_parametros_una_hoja(
        ws, total_sheet_cols, modelo_nombre, km_inicio, km_fin, precio_hh, descuento_mo, kms_excluidos
    )

    # ── 3. Sección 1: Mano de Obra ────────────────────────────────────
    serv_cols = list(tabla_serv.columns)
    r = _titulo_seccion_hoja(ws, r, len(serv_cols), "1. Mano de Obra — Horas Estándar por KM")
    for col_idx, col_name in enumerate(serv_cols, start=1):
        c = ws.cell(row=r, column=col_idx, value=str(col_name))
        _header_style(c, size=10)
    ws.row_dimensions[r].height = 26
    r += 1

    serv_data_rows = [
        row for _, row in tabla_serv.iterrows()
        if not any(str(v).strip().upper() in ("TOTAL", "TOTAL S/") for v in row.values)
    ]

    first_mo_row = r
    for idx_row, row in enumerate(serv_data_rows):
        alt = idx_row % 2 == 1
        for ci, col_name in enumerate(serv_cols, start=1):
            val = row[col_name]
            c = ws.cell(row=r, column=ci)
            if col_name in km_cols:
                c.value = _to_float_or_none(val) or 0.0
                _input_style(c, center=True, num_format="0.00")
            else:
                c.value = "" if pd.isna(val) else val
                _data_style(c, alt=alt, center=(col_name != "Descripción"))
        ws.row_dimensions[r].height = 18
        r += 1
    last_mo_row = r - 1

    # Fila TOTAL horas
    total_hrs_row = r
    for ci, col_name in enumerate(serv_cols, start=1):
        c = ws.cell(row=r, column=ci)
        if col_name == "Descripción":
            c.value = "TOTAL"
            _total_style(c, center=False)
        elif col_name in km_cols:
            col_let = get_column_letter(ci)
            c.value = f"=SUM({col_let}{first_mo_row}:{col_let}{last_mo_row})"
            _total_style(c, center=True)
            c.number_format = "0.00"
        else:
            c.value = ""
            _total_style(c, center=True)
    ws.row_dimensions[r].height = 19
    r += 1

    # Fila TOTAL S/
    mo_total_s_cells = {}
    for ci, col_name in enumerate(serv_cols, start=1):
        c = ws.cell(row=r, column=ci)
        if col_name == "Descripción":
            c.value = "TOTAL S/"
        elif col_name in km_cols:
            col_let = get_column_letter(ci)
            c.value = f"=ROUND({col_let}{total_hrs_row}*{hh_ref}*(1-{dmo_ref}), 2)"
            _currency(c)
            mo_total_s_cells[col_name] = f"{col_let}{r}"
        else:
            c.value = ""
        c.font = Font(name="Arial", bold=True, color=TEXTO_BLANCO, size=10)
        c.fill = PatternFill("solid", fgColor=AZUL_OSCURO)
        c.alignment = Alignment(horizontal="center" if col_name != "Descripción" else "left", vertical="center")
        c.border = _border()
    ws.row_dimensions[r].height = 20
    r += 1

    r = _escribir_notas_servicios(ws, r, tabla_serv, len(serv_cols))
    r += 1

    # ── 4. Sección 2: Servicios Complementarios ─────────────────────────
    sec_num = 2
    terc_total_cells = {}
    if incluir_terceros and tabla_terc is not None and not tabla_terc.empty:
        terc_cols = list(tabla_terc.columns)
        r = _titulo_seccion_hoja(ws, r, len(terc_cols), f"{sec_num}. Servicios Complementarios (S/) por KM")
        sec_num += 1

        for col_idx, col_name in enumerate(terc_cols, start=1):
            c = ws.cell(row=r, column=col_idx, value=str(col_name))
            _header_style(c, size=10)
        ws.row_dimensions[r].height = 26
        r += 1

        terc_data_rows = [
            row for _, row in tabla_terc.iterrows()
            if not any(str(v).strip().upper() == "TOTAL" for v in row.values)
        ]

        if terc_data_rows:
            first_terc_row = r
            for idx_row, row in enumerate(terc_data_rows):
                alt = idx_row % 2 == 1
                for ci, col_name in enumerate(terc_cols, start=1):
                    val = row[col_name]
                    c = ws.cell(row=r, column=ci)
                    if col_name in km_cols:
                        c.value = _to_float_or_none(val)
                        _input_style(c, center=True, num_format="#,##0.00")
                    else:
                        c.value = "" if pd.isna(val) else val
                        _data_style(c, alt=alt, center=(col_name != "Descripción"))
                ws.row_dimensions[r].height = 18
                r += 1
            last_terc_row = r - 1

            for ci, col_name in enumerate(terc_cols, start=1):
                c = ws.cell(row=r, column=ci)
                if col_name == "Descripción":
                    c.value = "TOTAL"
                    _total_style(c, center=False)
                elif col_name in km_cols:
                    col_let = get_column_letter(ci)
                    c.value = f"=SUM({col_let}{first_terc_row}:{col_let}{last_terc_row})"
                    _total_style(c, center=True)
                    _currency(c)
                    terc_total_cells[col_name] = f"{col_let}{r}"
                else:
                    c.value = ""
                    _total_style(c, center=True)
            ws.row_dimensions[r].height = 20
            r += 2

    # ── 5. Sección Repuestos ──────────────────────────────────────────
    rep_total_cells = {}
    r = _escribir_materiales_editables(
        ws, r, f"{sec_num}. Repuestos — Detalle y Precios por KM",
        tabla_repuestos, km_cols, rep_total_cells
    )
    sec_num += 1

    # ── 6. Sección Fluidos ────────────────────────────────────────────
    flu_total_cells = {}
    tiene_fluidos = tabla_fluidos is not None and not tabla_fluidos.empty
    if tiene_fluidos:
        r = _escribir_materiales_editables(
            ws, r, f"{sec_num}. Fluidos — Detalle y Precios por KM",
            tabla_fluidos, km_cols, flu_total_cells
        )
        sec_num += 1

    # ── 7. Resumen de Costos por Kilometraje ──────────────────────────
    concepto_end_col = len(cols_fijas_serv)
    res_total_cols = concepto_end_col + len(km_cols) + 1  # +1 para TOTAL
    r = _titulo_seccion_hoja(ws, r, res_total_cols, f"{sec_num}. Resumen de Costos por Kilometraje")

    # Cabecera del resumen
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=concepto_end_col)
    ch = ws.cell(row=r, column=1, value="Concepto")
    _header_style(ch, size=10, center=False)
    for ci in range(1, concepto_end_col + 1):
        _header_style(ws.cell(row=r, column=ci), size=10, center=(ci > 1))
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx_k, km_lbl in enumerate(km_cols):
        ci = concepto_end_col + 1 + idx_k
        c = ws.cell(row=r, column=ci, value=str(km_lbl))
        _header_style(c, size=10)

    ci_tot_res = concepto_end_col + 1 + len(km_cols)
    c_tot_h = ws.cell(row=r, column=ci_tot_res, value="TOTAL")
    _header_style(c_tot_h, size=10)
    ws.row_dimensions[r].height = 24
    r += 1

    first_km_res_col_let = get_column_letter(concepto_end_col + 1)
    last_km_res_col_let  = get_column_letter(concepto_end_col + len(km_cols))

    conceptos_filas = [
        ("Servicios", mo_total_s_cells),
    ]
    if incluir_terceros and terc_total_cells:
        conceptos_filas.append(("Servicios complementarios", terc_total_cells))
    conceptos_filas.append(("Repuestos", rep_total_cells))
    if tiene_fluidos:
        conceptos_filas.append(("Fluidos", flu_total_cells))

    first_concept_row = r
    for idx_c, (concepto, ref_map) in enumerate(conceptos_filas):
        alt = idx_c % 2 == 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=concepto_end_col)
        cc = ws.cell(row=r, column=1, value=concepto)
        for ci in range(1, concepto_end_col + 1):
            _data_style(ws.cell(row=r, column=ci), alt=alt, center=False)
        cc.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for idx_k, km_lbl in enumerate(km_cols):
            ci = concepto_end_col + 1 + idx_k
            c = ws.cell(row=r, column=ci)
            ref = ref_map.get(km_lbl)
            c.value = f"={ref}" if ref else 0.0
            _data_style(c, alt=alt, center=True)
            _currency(c)

        c_rt = ws.cell(row=r, column=ci_tot_res)
        c_rt.value = f"=SUM({first_km_res_col_let}{r}:{last_km_res_col_let}{r})"
        _data_style(c_rt, alt=alt, center=True)
        c_rt.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
        _currency(c_rt)
        ws.row_dimensions[r].height = 19
        r += 1
    last_concept_row = r - 1

    # Fila Total
    total_res_row = r
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=concepto_end_col)
    ws.cell(row=r, column=1, value="Total")
    for ci in range(1, concepto_end_col + 1):
        _data_style(ws.cell(row=r, column=ci), alt=(len(conceptos_filas) % 2 == 1), center=False)
        ws.cell(row=r, column=ci).font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx_k in range(len(km_cols)):
        ci = concepto_end_col + 1 + idx_k
        col_let = get_column_letter(ci)
        c = ws.cell(row=r, column=ci, value=f"=SUM({col_let}{first_concept_row}:{col_let}{last_concept_row})")
        _data_style(c, alt=(len(conceptos_filas) % 2 == 1), center=True)
        c.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
        _currency(c)

    c_tr = ws.cell(row=r, column=ci_tot_res, value=f"=SUM({first_km_res_col_let}{r}:{last_km_res_col_let}{r})")
    _data_style(c_tr, alt=(len(conceptos_filas) % 2 == 1), center=True)
    c_tr.font = Font(name="Arial", size=10, bold=True, color=TEXTO_OSCURO)
    _currency(c_tr)
    ws.row_dimensions[r].height = 19
    r += 1

    # Fila Sin IGV (rojo, igual que PDF detallado)
    sin_igv_row = r
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=concepto_end_col)
    ws.cell(row=r, column=1, value="Sin IGV")
    for ci in range(1, concepto_end_col + 1):
        _total_style(ws.cell(row=r, column=ci), center=False)
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx_k in range(len(km_cols)):
        ci = concepto_end_col + 1 + idx_k
        col_let = get_column_letter(ci)
        c = ws.cell(row=r, column=ci, value=f"={col_let}{total_res_row}")
        _total_style(c, center=True)
        _currency(c)

    c_sr = ws.cell(row=r, column=ci_tot_res, value=f"=SUM({first_km_res_col_let}{r}:{last_km_res_col_let}{r})")
    _total_style(c_sr, center=True)
    _currency(c_sr)
    ws.row_dimensions[r].height = 20
    r += 1

    # Fila Con IGV (18%) (azul oscuro / negro, igual que PDF detallado)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=concepto_end_col)
    ws.cell(row=r, column=1, value="Con IGV (18%)")
    for ci in range(1, res_total_cols + 1):
        c = ws.cell(row=r, column=ci)
        c.font = Font(name="Arial", bold=True, color=TEXTO_BLANCO, size=10)
        c.fill = PatternFill("solid", fgColor=TEXTO_OSCURO)
        c.alignment = Alignment(horizontal="left" if ci <= concepto_end_col else "center", vertical="center")
        c.border = _border()
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx_k in range(len(km_cols)):
        ci = concepto_end_col + 1 + idx_k
        col_let = get_column_letter(ci)
        c = ws.cell(row=r, column=ci, value=f"=ROUND({col_let}{sin_igv_row}*(1+{igv_ref}), 2)")
        _currency(c)

    c_igv_tot = ws.cell(row=r, column=ci_tot_res, value=f"=SUM({first_km_res_col_let}{r}:{last_km_res_col_let}{r})")
    _currency(c_igv_tot)
    ws.row_dimensions[r].height = 21

    # ── 8. Anchos de columna y configuración de impresión ─────────────
    ws.column_dimensions["A"].width = 7
    if "Código" in cols_fijas_serv:
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 42
        start_num_col = 4
    else:
        ws.column_dimensions["B"].width = 46
        start_num_col = 3

    for ci in range(start_num_col, total_sheet_cols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 14

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output
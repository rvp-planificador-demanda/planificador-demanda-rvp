import io
import os
import math
import tempfile
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from prediccion import (
    construir_matriz_desde_archivos,
    construir_compra_centralizada_cd,
    construir_resumen_sucursal,
    construir_resumen_sku,
    exportar_excel_pronostico,
)


# =========================================================
# CONFIGURACION DE PAGINA
# =========================================================
st.set_page_config(
    page_title="Pronóstico de Demanda & Min-Max",
    page_icon="📦",
    layout="wide",
)

st.title("📦 Pronóstico de Demanda, Mínimos/Máximos y Abastecimiento")
st.caption(
    "Carga tu matriz de ventas (y opcionalmente tu archivo de stock) para calcular pronósticos, "
    "niveles **Mínimo / Máximo por SKU**, compra centralizada en CD y plantilla editable para compras."
)


# =========================================================
# GENERADOR DE PLANTILLA EDITABLE DEL COMPRADOR
# =========================================================
def _generar_plantilla_comprador_bytes(df_cd: pd.DataFrame, df_matriz: pd.DataFrame, dias_reposicion: int) -> bytes:
    wb = Workbook()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    input_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    body_font = Font(name="Calibri", size=10, color="111111")
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    total_font = Font(name="Calibri", size=10, bold=True, color="111111")
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # -----------------------------------------------------
    # HOJA 1: Orden_Compra_Global (CD / Cadena)
    # -----------------------------------------------------
    ws_g = wb.active
    ws_g.title = "Orden_Compra_Global"
    headers_g = [
        "Código",
        "Nombre",
        "Locales",
        "Demanda Red Mensual",
        f"Necesidad ({dias_reposicion}d)",
        "Stock Mínimo (u)",
        "Stock Máximo (u)",
        "Stock Cadena Total",
        "Compra Sugerida CD",
        "Compra Final (Editable)",
        "Costo Unit. ($) (Editable)",
        "Total Orden ($)",
        "Estado Red",
        "Observaciones",
    ]
    ws_g.append(headers_g)

    for r_idx, row in df_cd.reset_index(drop=True).iterrows():
        excel_r = r_idx + 2
        compra_sug = math.ceil(float(row.get("compra_centralizada_cd", 0.0)))
        ws_g.append([
            row.get("codigo", ""),
            row.get("nombre", ""),
            int(row.get("n_locales", 0)),
            float(row.get("demanda_red_mensual", 0.0)),
            float(row.get("necesidad_red_horizonte", 0.0)),
            int(row.get("stock_minimo_red", 0)),
            int(row.get("stock_maximo_red", 0)),
            float(row.get("stock_cadena_total", 0.0)),
            compra_sug,
            compra_sug,  # Col J: Compra Final (Editable)
            0.0,         # Col K: Costo Unitario (Editable)
            f"=IF(AND(ISNUMBER(J{excel_r}),ISNUMBER(K{excel_r})),J{excel_r}*K{excel_r},0)",  # Col L
            row.get("estado_red", ""),
            "",
        ])

    n_g = len(df_cd)
    tot_r_g = n_g + 2
    if n_g > 0:
        ws_g.cell(row=tot_r_g, column=1, value="TOTAL")
        ws_g.cell(row=tot_r_g, column=4, value=f"=SUM(D2:D{tot_r_g-1})")
        ws_g.cell(row=tot_r_g, column=5, value=f"=SUM(E2:E{tot_r_g-1})")
        ws_g.cell(row=tot_r_g, column=6, value=f"=SUM(F2:F{tot_r_g-1})")
        ws_g.cell(row=tot_r_g, column=7, value=f"=SUM(G2:G{tot_r_g-1})")
        ws_g.cell(row=tot_r_g, column=8, value=f"=SUM(H2:H{tot_r_g-1})")
        ws_g.cell(row=tot_r_g, column=9, value=f"=SUM(I2:I{tot_r_g-1})")
        ws_g.cell(row=tot_r_g, column=10, value=f"=SUM(J2:J{tot_r_g-1})")
        ws_g.cell(row=tot_r_g, column=12, value=f"=SUM(L2:L{tot_r_g-1})")

    ws_g.freeze_panes = "A2"
    ws_g.auto_filter.ref = f"A1:{get_column_letter(len(headers_g))}{max(1, n_g + 1)}"
    ws_g.row_dimensions[1].height = 28

    for c_i in range(1, len(headers_g) + 1):
        cell = ws_g.cell(row=1, column=c_i)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r_i in range(2, n_g + 2):
        for c_i in range(1, len(headers_g) + 1):
            cell = ws_g.cell(row=r_i, column=c_i)
            cell.font = body_font
            cell.border = border
            if c_i in (10, 11, 14):
                cell.fill = input_fill
            if c_i in (3, 6, 7, 9, 10):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i in (4, 5, 8):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i in (11, 12):
                cell.number_format = "$#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    if n_g > 0:
        for c_i in range(1, len(headers_g) + 1):
            cell = ws_g.cell(row=tot_r_g, column=c_i)
            cell.fill = total_fill
            cell.font = total_font
            cell.border = border
            if c_i in (6, 7, 9, 10):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i in (4, 5, 8):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i == 12:
                cell.number_format = "$#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    widths_g = [14, 34, 9, 16, 16, 15, 15, 16, 15, 18, 18, 16, 18, 26]
    for idx, w in enumerate(widths_g, start=1):
        ws_g.column_dimensions[get_column_letter(idx)].width = w

    # -----------------------------------------------------
    # HOJA 2: Orden_Por_Sucursal
    # -----------------------------------------------------
    ws_s = wb.create_sheet(title="Orden_Por_Sucursal")
    headers_s = [
        "Código",
        "Nombre",
        "Sucursal",
        "Pronóstico Mensual",
        f"Demanda Obj. ({dias_reposicion}d)",
        "Stock Mínimo (u)",
        "Stock Máximo (u)",
        "Stock Actual",
        "Compra Sugerida (u)",
        "Compra Final (Editable)",
        "Estado Inventario",
        "Observaciones",
    ]
    ws_s.append(headers_s)

    for r_idx, row in df_matriz.reset_index(drop=True).iterrows():
        compra_sug = math.ceil(float(row.get("compra_sugerida", 0.0)))
        ws_s.append([
            row.get("codigo", ""),
            row.get("nombre", ""),
            row.get("sucursal", ""),
            float(row.get("pronostico", 0.0)),
            float(row.get("demanda_objetivo_periodo", 0.0)),
            int(row.get("stock_minimo", 0)),
            int(row.get("stock_maximo", 0)),
            float(row.get("stock_actual", 0.0)),
            compra_sug,
            compra_sug,
            row.get("estado_inventario", ""),
            "",
        ])

    n_s = len(df_matriz)
    tot_r_s = n_s + 2
    if n_s > 0:
        ws_s.cell(row=tot_r_s, column=1, value="TOTAL")
        ws_s.cell(row=tot_r_s, column=4, value=f"=SUM(D2:D{tot_r_s-1})")
        ws_s.cell(row=tot_r_s, column=5, value=f"=SUM(E2:E{tot_r_s-1})")
        ws_s.cell(row=tot_r_s, column=6, value=f"=SUM(F2:F{tot_r_s-1})")
        ws_s.cell(row=tot_r_s, column=7, value=f"=SUM(G2:G{tot_r_s-1})")
        ws_s.cell(row=tot_r_s, column=8, value=f"=SUM(H2:H{tot_r_s-1})")
        ws_s.cell(row=tot_r_s, column=9, value=f"=SUM(I2:I{tot_r_s-1})")
        ws_s.cell(row=tot_r_s, column=10, value=f"=SUM(J2:J{tot_r_s-1})")

    ws_s.freeze_panes = "A2"
    ws_s.auto_filter.ref = f"A1:{get_column_letter(len(headers_s))}{max(1, n_s + 1)}"
    ws_s.row_dimensions[1].height = 28

    for c_i in range(1, len(headers_s) + 1):
        cell = ws_s.cell(row=1, column=c_i)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r_i in range(2, n_s + 2):
        for c_i in range(1, len(headers_s) + 1):
            cell = ws_s.cell(row=r_i, column=c_i)
            cell.font = body_font
            cell.border = border
            if c_i in (10, 12):
                cell.fill = input_fill
            if c_i in (6, 7, 9, 10):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i in (4, 5, 8):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    if n_s > 0:
        for c_i in range(1, len(headers_s) + 1):
            cell = ws_s.cell(row=tot_r_s, column=c_i)
            cell.fill = total_fill
            cell.font = total_font
            cell.border = border
            if c_i in (6, 7, 9, 10):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i in (4, 5, 8):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    widths_s = [14, 34, 20, 16, 16, 15, 15, 14, 15, 18, 20, 26]
    for idx, w in enumerate(widths_s, start=1):
        ws_s.column_dimensions[get_column_letter(idx)].width = w

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# =========================================================
# BARRA LATERAL: CARGA Y PARAMETROS
# =========================================================
with st.sidebar:
    st.header("1. Archivos de entrada")
    archivo_matriz = st.file_uploader(
        "Matriz de ventas / demanda (.xlsx o .csv)",
        type=["xlsx", "xls", "csv"],
    )
    archivo_stock = st.file_uploader(
        "Archivo de stock actual (opcional)",
        type=["xlsx", "xls", "csv"],
    )

    st.header("2. Parámetros")
    dias_reposicion = st.number_input(
        "Días de reposición / cobertura objetivo",
        min_value=1,
        max_value=365,
        value=30,
        step=5,
    )
    umbral_cv = st.number_input(
        "Umbral de CV limpio (%) para alerta",
        min_value=5.0,
        max_value=200.0,
        value=35.0,
        step=5.0,
    )

    ejecutar = st.button("🚀 Calcular Pronóstico y Min-Max", type="primary", use_container_width=True)


# =========================================================
# PROCESAMIENTO PRINCIPAL
# =========================================================
if ejecutar:
    if archivo_matriz is None:
        st.error("Por favor, sube el archivo de matriz de ventas para iniciar el cálculo.")
        st.stop()

    with st.spinner("Procesando datos, pronósticos y niveles Mínimo/Máximo..."):
        with tempfile.TemporaryDirectory() as tmpdir:
            ext_m = os.path.splitext(archivo_matriz.name)[1] or ".xlsx"
            ruta_m = os.path.join(tmpdir, f"matriz{ext_m}")
            with open(ruta_m, "wb") as f:
                f.write(archivo_matriz.getbuffer())

            ruta_s = None
            if archivo_stock is not None:
                ext_s = os.path.splitext(archivo_stock.name)[1] or ".xlsx"
                ruta_s = os.path.join(tmpdir, f"stock{ext_s}")
                with open(ruta_s, "wb") as f:
                    f.write(archivo_stock.getbuffer())

            try:
                df_matriz, cols_meses, df_stock_det, stock_cd, stock_total = construir_matriz_desde_archivos(
                    ruta_matriz=ruta_m,
                    ruta_stock=ruta_s,
                    dias_reposicion=float(dias_reposicion),
                    umbral_cv=float(umbral_cv),
                )
                df_cd = construir_compra_centralizada_cd(
                    df_matriz=df_matriz,
                    stock_cd_por_codigo=stock_cd,
                    stock_por_codigo_total=stock_total,
                    dias_reposicion=float(dias_reposicion),
                )
                df_res_suc = construir_resumen_sucursal(df_matriz)
                df_res_sku = construir_resumen_sku(df_matriz)

                ruta_salida = os.path.join(tmpdir, "pronostico_min_max.xlsx")
                exportar_excel_pronostico(
                    ruta_salida=ruta_salida,
                    df_matriz=df_matriz,
                    df_cd=df_cd,
                    df_res_suc=df_res_suc,
                    df_res_sku=df_res_sku,
                    cols_meses=cols_meses,
                    df_stock_det=df_stock_det,
                    dias_reposicion=float(dias_reposicion),
                    umbral_cv=float(umbral_cv),
                )
                with open(ruta_salida, "rb") as f:
                    bytes_excel_completo = f.read()

                bytes_plantilla_comprador = _generar_plantilla_comprador_bytes(
                    df_cd=df_cd,
                    df_matriz=df_matriz,
                    dias_reposicion=int(dias_reposicion),
                )

                st.session_state["df_matriz"] = df_matriz
                st.session_state["df_cd"] = df_cd
                st.session_state["df_res_suc"] = df_res_suc
                st.session_state["df_res_sku"] = df_res_sku
                st.session_state["bytes_excel_completo"] = bytes_excel_completo
                st.session_state["bytes_plantilla_comprador"] = bytes_plantilla_comprador
                st.session_state["dias_reposicion"] = int(dias_reposicion)

            except Exception as e:
                st.error(f"Ocurrió un error al procesar los archivos: {e}")
                st.stop()


# =========================================================
# RESULTADOS EN PANTALLA
# =========================================================
if "df_cd" in st.session_state and "df_matriz" in st.session_state:
    df_cd = st.session_state["df_cd"]
    df_matriz = st.session_state["df_matriz"]
    df_res_suc = st.session_state["df_res_suc"]
    dias_rep_act = st.session_state["dias_reposicion"]

    # KPIs superiores
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("SKUs únicos", f"{df_cd['codigo'].nunique():,}")
    c2.metric("Compra Centralizada CD (u)", f"{df_cd['compra_centralizada_cd'].sum():,.0f}")
    c3.metric("Stock Mínimo Red (u)", f"{df_cd['stock_minimo_red'].sum():,.0f}")
    c4.metric("Stock Máximo Red (u)", f"{df_cd['stock_maximo_red'].sum():,.0f}")

    # Descargas
    col_d1, col_d2 = st.columns(2)
    with col_d1:
        st.download_button(
            label="📥 Descargar Reporte Completo (.xlsx)",
            data=st.session_state["bytes_excel_completo"],
            file_name=f"pronostico_min_max_{dias_rep_act}d.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col_d2:
        st.download_button(
            label="📝 Descargar Plantilla Editable Comprador (.xlsx)",
            data=st.session_state["bytes_plantilla_comprador"],
            file_name=f"plantilla_comprador_min_max_{dias_rep_act}d.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.subheader("Compra Centralizada Global (CD / Cadena) con Mínimos y Máximos")
    cols_global_vista = [
        "codigo", "nombre", "n_locales", "demanda_red_mensual",
        "necesidad_red_horizonte", "stock_minimo_red", "stock_maximo_red",
        "stock_cadena_total", "cobertura_cadena_dias",
        "compra_centralizada_cd", "estado_red",
    ]
    cols_global_ok = [c for c in cols_global_vista if c in df_cd.columns]
    st.dataframe(df_cd[cols_global_ok], use_container_width=True, hide_index=True)

    with st.expander("🔍 Ver detalle por SKU y Sucursal (respaldo local con Min-Max)"):
        cols_vista = [
            "codigo", "nombre", "sucursal", "patron_demanda", "pronostico",
            "stock_actual", "stock_minimo", "stock_maximo",
            "demanda_objetivo_periodo", "compra_sugerida",
            "dias_cobertura_est", "estado_inventario",
        ]
        cols_ok = [c for c in cols_vista if c in df_matriz.columns]
        st.dataframe(df_matriz[cols_ok], use_container_width=True, hide_index=True)

    with st.expander("🏪 Ver Resumen por Sucursal"):
        st.dataframe(df_res_suc, use_container_width=True, hide_index=True)
else:
    st.info("Sube tu archivo en la barra lateral y haz clic en **Calcular Pronóstico y Min-Max**.")

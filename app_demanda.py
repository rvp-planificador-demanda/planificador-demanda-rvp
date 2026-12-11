import hashlib
import importlib
import io
import math
import os
import re
import tempfile
import numpy as np
import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference

import prediccion
importlib.reload(prediccion)


COLOR_PRIMARIO = "#1B365D"
COLOR_SECUNDARIO = "#2C4D75"
COLOR_ACENTO = "#3B6291"
COLOR_FONDO = "#F4F7FA"
COLOR_TARJETA = "#FFFFFF"
COLOR_BORDE = "#D5DFE9"
COLOR_TEXTO = "#102A43"


st.set_page_config(
    page_title="RVP & Asociados S.A. | Planificador de Demanda y Abastecimiento",
    page_icon="💡",
    layout="wide",
)

st.markdown(
    f"""
    <style>
        .stApp {{
            background-color: {COLOR_FONDO};
            color: {COLOR_TEXTO};
            font-size: 0.90rem;
        }}
        section[data-testid="stSidebar"] {{
            width: 235px !important;
            min-width: 235px !important;
            max-width: 235px !important;
            background-color: #FFFFFF;
            border-right: 1px solid {COLOR_BORDE};
        }}
        section[data-testid="stSidebar"] > div:first-child {{
            padding-top: 0.9rem !important;
            padding-bottom: 0.6rem !important;
        }}
        section[data-testid="stSidebar"] .stMarkdown,
        section[data-testid="stSidebar"] .stMarkdown p,
        section[data-testid="stSidebar"] .stMarkdown li {{
            color: {COLOR_TEXTO} !important;
            font-size: 0.74rem !important;
            line-height: 1.25 !important;
            margin-bottom: 0.2rem !important;
        }}
        section[data-testid="stSidebar"] h3 {{
            font-size: 0.88rem !important;
            margin-top: 0.3rem !important;
            margin-bottom: 0.3rem !important;
            color: {COLOR_PRIMARIO} !important;
        }}
        section[data-testid="stSidebar"] hr {{
            margin: 0.4rem 0 !important;
        }}
        .rvp-banner-box {{
            background: linear-gradient(90deg, {COLOR_PRIMARIO} 0%, {COLOR_SECUNDARIO} 100%);
            padding: 14px 22px;
            border-radius: 8px;
            color: #FFFFFF;
            margin-bottom: 14px;
            border-left: 5px solid {COLOR_ACENTO};
        }}
        .rvp-banner-box h1 {{
            color: #FFFFFF !important;
            font-size: 1.32rem !important;
            margin: 0 0 4px 0 !important;
            font-weight: 700 !important;
        }}
        .rvp-banner-box p {{
            color: #E6EEF8 !important;
            margin: 0 !important;
            font-size: 0.84rem !important;
        }}
        .rvp-step-title {{
            color: {COLOR_PRIMARIO};
            font-weight: 700;
            font-size: 1.0rem;
            border-bottom: 1.5px solid {COLOR_BORDE};
            padding-bottom: 4px;
            margin-top: 8px;
            margin-bottom: 10px;
        }}
        .rvp-format-note {{
            background-color: {COLOR_TARJETA};
            border: 1px solid {COLOR_BORDE};
            border-left: 4px solid {COLOR_SECUNDARIO};
            border-radius: 6px;
            padding: 10px 14px;
            margin-bottom: 12px;
            font-size: 0.82rem;
            line-height: 1.4;
        }}
        div[data-testid="stMetric"] {{
            background-color: {COLOR_TARJETA};
            border: 1px solid {COLOR_BORDE};
            border-top: 3px solid {COLOR_SECUNDARIO};
            padding: 10px 14px;
            border-radius: 7px;
        }}
        div[data-testid="stMetric"] label {{
            font-size: 0.78rem !important;
        }}
        div[data-testid="stMetric"] div[data-testid="stMetricValue"] {{
            font-size: 1.25rem !important;
        }}
        label, .stFileUploader label, .stTextInput label, .stNumberInput label, .stSelectbox label, .stMultiselect label, .stCheckbox label {{
            font-size: 0.84rem !important;
        }}
        div.stButton > button[kind="primary"] {{
            background-color: {COLOR_PRIMARIO};
            color: #FFFFFF;
            border: none;
            font-weight: 600;
            font-size: 0.90rem;
            border-radius: 6px;
            padding: 0.5rem 1rem;
        }}
        div.stButton > button[kind="primary"]:hover {{
            background-color: {COLOR_ACENTO};
            color: #FFFFFF;
        }}
        div[data-testid="stDownloadButton"] > button {{
            background-color: {COLOR_SECUNDARIO};
            color: #FFFFFF;
            border: none;
            font-weight: 600;
            font-size: 0.88rem;
            border-radius: 6px;
        }}
        div[data-testid="stDownloadButton"] > button:hover {{
            background-color: {COLOR_PRIMARIO};
            color: #FFFFFF;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


NOMBRES_MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}


def _generar_plantilla_comprador_bytes(df_global: pd.DataFrame, df_detalle_local: pd.DataFrame, alcance_txt: str = "") -> bytes:
    """
    Genera en memoria un libro Excel (.xlsx) operativo para el comprador con 4 pestanas:
      1. Orden_Compra_Global (vista principal con KPIs, semaforo y columna editable Pedido Final)
      2. Resumen_Proveedores (consolidado dinamico por proveedor + grafico)
      3. Orden_Por_Sucursal (reposicion por local con SUBTOTAL dinamico)
      4. Auditoria_Modelo_Python (respaldo tecnico intacto)
    """
    FONT_FAMILY = "Calibri"
    NAVY_DARK = "1B365D"
    NAVY_MED = "2C5282"
    TEAL_ACCENT = "0D9488"
    SLATE_BG = "F1F5F9"
    ZEBRA_BG = "F8FAFC"
    BORDER_GRAY = "CBD5E1"
    WHITE = "FFFFFF"
    TEXT_DARK = "1E293B"
    TEXT_MUTED = "64748B"

    RED_BG, RED_TXT = "FEE2E2", "991B1B"
    AMBER_BG, AMBER_TXT = "FEF3C7", "92400E"
    GREEN_BG, GREEN_TXT = "DCFCE7", "166534"
    GRAY_BG, GRAY_TXT = "F1F5F9", "475569"
    INPUT_BG = "EFF6FF"

    thin_side = Side(style="thin", color=BORDER_GRAY)
    med_navy = Side(style="medium", color=NAVY_DARK)
    double_bottom = Side(style="double", color=NAVY_DARK)

    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(top=med_navy, bottom=double_bottom, left=thin_side, right=thin_side)
    border_kpi = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_navy)

    fill_header = PatternFill("solid", fgColor=NAVY_DARK)
    fill_subhdr = PatternFill("solid", fgColor=NAVY_MED)
    fill_zebra = PatternFill("solid", fgColor=ZEBRA_BG)
    fill_white = PatternFill("solid", fgColor=WHITE)
    fill_kpi = PatternFill("solid", fgColor=SLATE_BG)
    fill_total = PatternFill("solid", fgColor="E2E8F0")
    fill_input = PatternFill("solid", fgColor=INPUT_BG)

    font_title = Font(name=FONT_FAMILY, size=14, bold=True, color=WHITE)
    font_subtitle = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
    font_tbl_hdr = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
    font_data = Font(name=FONT_FAMILY, size=10, bold=False, color=TEXT_DARK)
    font_data_bold = Font(name=FONT_FAMILY, size=10, bold=True, color=TEXT_DARK)
    font_muted = Font(name=FONT_FAMILY, size=10, italic=True, color=TEXT_MUTED)
    font_kpi_lbl = Font(name=FONT_FAMILY, size=9, bold=True, color=TEXT_MUTED)
    font_kpi_val = Font(name=FONT_FAMILY, size=14, bold=True, color=NAVY_DARK)
    font_total = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY_DARK)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Preparar datos globales
    has_global = df_global is not None and not df_global.empty
    if has_global:
        df_g = df_global.copy()
        for col_num, default_v in [
            ("demanda_red_mensual", 0.0),
            ("necesidad_red_horizonte", 0.0),
            ("stock_cadena_total", 0),
            ("cobertura_cadena_dias", 0.0),
            ("compra_centralizada_cd", 0.0),
            ("costo_unitario", 0.0),
            ("monto_compra_cd_est", 0.0),
        ]:
            if col_num not in df_g.columns:
                df_g[col_num] = default_v
            df_g[col_num] = pd.to_numeric(df_g[col_num], errors="coerce").fillna(default_v)

        for col_txt, default_t in [
            ("codigo", ""),
            ("descripcion", ""),
            ("proveedor", "Sin proveedor"),
            ("estado_cd", "COMPRAR_CD"),
        ]:
            if col_txt not in df_g.columns:
                df_g[col_txt] = default_t
            df_g[col_txt] = df_g[col_txt].astype("string").fillna(default_t).str.strip().replace("", default_t)

        df_g["compra_redondeada_u"] = df_g["compra_centralizada_cd"].apply(
            lambda x: int(math.ceil(x)) if pd.notna(x) and x > 0 else 0
        )

        def _map_prioridad_cd(row):
            if row["compra_redondeada_u"] <= 0:
                if row["estado_cd"] == "SOBRE_STOCK_CADENA":
                    return "NO PEDIR (Sobre-stock)"
                return "NO PEDIR (Cubierto)"
            if row["cobertura_cadena_dias"] <= 5:
                return "URGENTE (< 5 días)"
            elif row["cobertura_cadena_dias"] <= 10:
                return "PRIORITARIO (5-10 días)"
            return "NORMAL (> 10 días)"

        df_g["prioridad"] = df_g.apply(_map_prioridad_cd, axis=1)
        df_g["orden_grupo"] = np.where(df_g["compra_redondeada_u"] > 0, 0, 1)
        df_g = df_g.sort_values(
            by=["orden_grupo", "cobertura_cadena_dias", "monto_compra_cd_est"],
            ascending=[True, True, False],
        ).reset_index(drop=True)

        # --- HOJA 1: Orden_Compra_Global ---
        ws1 = wb.create_sheet("Orden_Compra_Global")
        ws1.views.sheetView[0].showGridLines = True

        ws1.merge_cells("A1:N1")
        ws1["A1"] = "ORDEN DE COMPRA SUGERIDA — CADENA GLOBAL (VISTA OPERATIVA PARA COMPRADOR)"
        ws1["A1"].font = font_title
        ws1["A1"].fill = fill_header
        ws1["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws1.row_dimensions[1].height = 28

        sub_txt = f"Alcance: {alcance_txt} | " if alcance_txt else ""
        ws1.merge_cells("A2:N2")
        ws1["A2"] = (
            f"{sub_txt}Instrucción: Revise los ítems resaltados arriba, ajuste 'Pedido Final (u)' si aplica "
            "y filtre por Proveedor."
        )
        ws1["A2"].font = font_subtitle
        ws1["A2"].fill = fill_subhdr
        ws1["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws1.row_dimensions[2].height = 20
        ws1.row_dimensions[3].height = 8

        start_row = 8
        end_row = start_row + len(df_g) - 1

        kpis = [
            ("A4:B4", "A5:B5", "TOTAL SKUs ANALIZADOS", f"=COUNTA(A{start_row}:A{end_row})", "#,##0"),
            ("C4:D4", "C5:D5", "SKUs A COMPRAR (PEDIDO > 0)", f'=COUNTIF(J{start_row}:J{end_row},">0")', "#,##0"),
            ("E4:F4", "E5:F5", "UNIDADES SUGERIDAS (REDONDEADO)", f"=SUM(I{start_row}:I{end_row})", "#,##0"),
            ("G4:H4", "G5:H5", "UNIDADES FINALES A PEDIR", f"=SUM(J{start_row}:J{end_row})", "#,##0"),
            ("I4:K4", "I5:K5", "INVERSIÓN ESTIMADA PEDIDO ($)", f"=SUM(L{start_row}:L{end_row})", "$#,##0.00"),
            ("L4:N4", "L5:N5", "ÍTEMS CRÍTICOS (URGENTE)", f'=COUNTIF(N{start_row}:N{end_row},"URGENTE*")', "#,##0"),
        ]

        ws1.row_dimensions[4].height = 18
        ws1.row_dimensions[5].height = 24

        for lbl_rng, val_rng, lbl_txt, formula_val, num_fmt in kpis:
            ws1.merge_cells(lbl_rng)
            ws1.merge_cells(val_rng)
            tl_lbl = lbl_rng.split(":")[0]
            tl_val = val_rng.split(":")[0]
            ws1[tl_lbl] = lbl_txt
            ws1[tl_lbl].font = font_kpi_lbl
            ws1[tl_lbl].alignment = Alignment(horizontal="center", vertical="center")
            ws1[tl_val] = formula_val
            ws1[tl_val].font = font_kpi_val
            ws1[tl_val].number_format = num_fmt
            ws1[tl_val].alignment = Alignment(horizontal="center", vertical="center")

            r1, c1 = openpyxl.utils.coordinate_to_tuple(lbl_rng.split(":")[0])
            r2, c2 = openpyxl.utils.coordinate_to_tuple(val_rng.split(":")[1])
            for r_k in range(r1, r2 + 1):
                for c_k in range(c1, c2 + 1):
                    cell_k = ws1.cell(r_k, c_k)
                    cell_k.fill = fill_kpi
                    cell_k.border = border_kpi

        ws1.row_dimensions[6].height = 10

        headers_g = [
            "Código SKU",
            "Descripción del Producto",
            "Proveedor",
            "Venta Mensual Est. (u)",
            "Necesidad Horizonte (u)",
            "Stock Actual Cadena (u)",
            "Días Cobertura Actual",
            "Sugerido Modelo (u)",
            "Sugerido Entero (u)",
            "Pedido Final (u) [Editable]",
            "Costo Unitario ($)",
            "Subtotal Compra ($)",
            "Días Cobertura c/ Pedido",
            "Prioridad / Acción",
        ]

        hdr_row = 7
        ws1.row_dimensions[hdr_row].height = 28
        for col_idx, h_text in enumerate(headers_g, 1):
            cell = ws1.cell(hdr_row, col_idx, h_text)
            cell.font = font_tbl_hdr
            cell.fill = PatternFill("solid", fgColor=TEAL_ACCENT) if col_idx == 10 else fill_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_cell

        for idx, row in df_g.iterrows():
            r = start_row + idx
            ws1.row_dimensions[r].height = 21
            is_buy = row["compra_redondeada_u"] > 0
            row_fill = (fill_white if idx % 2 == 0 else fill_zebra) if is_buy else PatternFill("solid", fgColor="F8FAFC")
            row_font = font_data if is_buy else font_muted

            vals = [
                row["codigo"],
                row["descripcion"],
                row["proveedor"],
                round(float(row["demanda_red_mensual"]), 1),
                round(float(row["necesidad_red_horizonte"]), 1),
                int(round(float(row["stock_cadena_total"]))),
                round(float(row["cobertura_cadena_dias"]), 1),
                round(float(row["compra_centralizada_cd"]), 2),
                int(row["compra_redondeada_u"]),
                int(row["compra_redondeada_u"]),
                round(float(row["costo_unitario"]), 2),
                f"=J{r}*K{r}",
                f"=IF(D{r}>0, ((F{r}+J{r})/D{r})*30, 0)",
                row["prioridad"],
            ]

            for c_idx, val in enumerate(vals, 1):
                cell = ws1.cell(r, c_idx, val)
                cell.border = border_cell
                cell.fill = fill_input if c_idx == 10 else row_fill
                cell.font = font_data_bold if (c_idx in (1, 9, 10, 12) and is_buy) else row_font

                if c_idx == 1:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in (2, 3):
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                elif c_idx == 14:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center")

                if c_idx in (4, 5, 7, 13):
                    cell.number_format = "#,##0.0"
                elif c_idx == 8:
                    cell.number_format = "#,##0.00"
                elif c_idx in (6, 9, 10):
                    cell.number_format = "#,##0"
                elif c_idx in (11, 12):
                    cell.number_format = "$#,##0.00"

        tot_row = end_row + 1
        ws1.row_dimensions[tot_row].height = 24
        ws1.cell(tot_row, 1, "TOTAL").alignment = Alignment(horizontal="center", vertical="center")
        ws1.cell(tot_row, 2, f'=COUNTA(A{start_row}:A{end_row})&" SKUs en catálogo"').alignment = Alignment(
            horizontal="left", vertical="center"
        )
        ws1.cell(tot_row, 4, f"=SUM(D{start_row}:D{end_row})").number_format = "#,##0.0"
        ws1.cell(tot_row, 5, f"=SUM(E{start_row}:E{end_row})").number_format = "#,##0.0"
        ws1.cell(tot_row, 6, f"=SUM(F{start_row}:F{end_row})").number_format = "#,##0"
        ws1.cell(tot_row, 8, f"=SUM(H{start_row}:H{end_row})").number_format = "#,##0.00"
        ws1.cell(tot_row, 9, f"=SUM(I{start_row}:I{end_row})").number_format = "#,##0"
        ws1.cell(tot_row, 10, f"=SUM(J{start_row}:J{end_row})").number_format = "#,##0"
        ws1.cell(tot_row, 12, f"=SUM(L{start_row}:L{end_row})").number_format = "$#,##0.00"

        for c_idx in range(1, 15):
            c = ws1.cell(tot_row, c_idx)
            c.font = font_total
            c.fill = fill_total
            c.border = border_total

        ws1.conditional_formatting.add(
            f"N{start_row}:N{end_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_row},7)="URGENTE"'],
                fill=PatternFill("solid", fgColor=RED_BG),
                font=Font(name=FONT_FAMILY, size=10, bold=True, color=RED_TXT),
            ),
        )
        ws1.conditional_formatting.add(
            f"N{start_row}:N{end_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_row},11)="PRIORITARIO"'],
                fill=PatternFill("solid", fgColor=AMBER_BG),
                font=Font(name=FONT_FAMILY, size=10, bold=True, color=AMBER_TXT),
            ),
        )
        ws1.conditional_formatting.add(
            f"N{start_row}:N{end_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_row},6)="NORMAL"'],
                fill=PatternFill("solid", fgColor=GREEN_BG),
                font=Font(name=FONT_FAMILY, size=10, bold=True, color=GREEN_TXT),
            ),
        )
        ws1.conditional_formatting.add(
            f"N{start_row}:N{end_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_row},8)="NO PEDIR"'],
                fill=PatternFill("solid", fgColor=GRAY_BG),
                font=Font(name=FONT_FAMILY, size=10, italic=True, color=GRAY_TXT),
            ),
        )

        ws1.freeze_panes = f"C{start_row}"
        ws1.auto_filter.ref = f"A{hdr_row}:N{end_row}"

        col_widths_g = {
            1: 13, 2: 36, 3: 27, 4: 16, 5: 15, 6: 16, 7: 15,
            8: 15, 9: 15, 10: 18, 11: 15, 12: 17, 13: 16, 14: 24,
        }
        for c_idx, width in col_widths_g.items():
            ws1.column_dimensions[get_column_letter(c_idx)].width = width

        # --- HOJA 2: Resumen_Proveedores ---
        ws2 = wb.create_sheet("Resumen_Proveedores")
        ws2.views.sheetView[0].showGridLines = True

        ws2.merge_cells("A1:G1")
        ws2["A1"] = "RESUMEN DE COMPRA POR PROVEEDOR — LISTO PARA GENERAR ÓRDENES DE COMPRA"
        ws2["A1"].font = font_title
        ws2["A1"].fill = fill_header
        ws2["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws2.row_dimensions[1].height = 28

        ws2.merge_cells("A2:G2")
        ws2["A2"] = (
            "Consolidado dinámico vinculado a 'Orden_Compra_Global' "
            "(se actualiza automáticamente si ajustas 'Pedido Final (u)')."
        )
        ws2["A2"].font = font_subtitle
        ws2["A2"].fill = fill_subhdr
        ws2["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws2.row_dimensions[2].height = 20
        ws2.row_dimensions[3].height = 10

        prov_headers = [
            "Proveedor",
            "Total SKUs Catálogo",
            "SKUs a Pedir (>0)",
            "Unidades Sugeridas (u)",
            "Unidades Finales a Pedir (u)",
            "Monto Total Compra ($)",
            "% Participación ($)",
        ]
        ws2.row_dimensions[4].height = 26
        for idx, h in enumerate(prov_headers, 1):
            cell = ws2.cell(4, idx, h)
            cell.font = font_tbl_hdr
            cell.fill = fill_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_cell

        proveedores_list = sorted(df_g["proveedor"].unique())
        p_start = 5
        p_end = p_start + len(proveedores_list) - 1
        p_tot = p_end + 1

        for idx, prov in enumerate(proveedores_list):
            r = p_start + idx
            ws2.row_dimensions[r].height = 22
            rf = fill_white if idx % 2 == 0 else fill_zebra
            ws2.cell(r, 1, prov).alignment = Alignment(horizontal="left", vertical="center")
            ws2.cell(r, 2, f"=COUNTIF(Orden_Compra_Global!$C${start_row}:$C${end_row}, A{r})").number_format = "#,##0"
            ws2.cell(
                r, 3, f'=COUNTIFS(Orden_Compra_Global!$C${start_row}:$C${end_row}, A{r}, Orden_Compra_Global!$J${start_row}:$J${end_row}, ">0")'
            ).number_format = "#,##0"
            ws2.cell(r, 4, f"=SUMIF(Orden_Compra_Global!$C${start_row}:$C${end_row}, A{r}, Orden_Compra_Global!$I${start_row}:$I${end_row})").number_format = "#,##0"
            ws2.cell(r, 5, f"=SUMIF(Orden_Compra_Global!$C${start_row}:$C${end_row}, A{r}, Orden_Compra_Global!$J${start_row}:$J${end_row})").number_format = "#,##0"
            ws2.cell(r, 6, f"=SUMIF(Orden_Compra_Global!$C${start_row}:$C${end_row}, A{r}, Orden_Compra_Global!$L${start_row}:$L${end_row})").number_format = "$#,##0.00"
            ws2.cell(r, 7, f"=IF($F${p_tot}>0, F{r}/$F${p_tot}, 0)").number_format = "0.0%"

            for c_i in range(1, 8):
                c = ws2.cell(r, c_i)
                c.font = font_data_bold if c_i in (1, 6) else font_data
                c.fill = rf
                c.border = border_cell
                if c_i > 1:
                    c.alignment = Alignment(horizontal="right", vertical="center")

        ws2.row_dimensions[p_tot].height = 24
        ws2.cell(p_tot, 1, "TOTAL GENERAL").alignment = Alignment(horizontal="left", vertical="center")
        ws2.cell(p_tot, 2, f"=SUM(B{p_start}:B{p_end})").number_format = "#,##0"
        ws2.cell(p_tot, 3, f"=SUM(C{p_start}:C{p_end})").number_format = "#,##0"
        ws2.cell(p_tot, 4, f"=SUM(D{p_start}:D{p_end})").number_format = "#,##0"
        ws2.cell(p_tot, 5, f"=SUM(E{p_start}:E{p_end})").number_format = "#,##0"
        ws2.cell(p_tot, 6, f"=SUM(F{p_start}:F{p_end})").number_format = "$#,##0.00"
        ws2.cell(p_tot, 7, f"=SUM(G{p_start}:G{p_end})").number_format = "0.0%"

        for c_i in range(1, 8):
            c = ws2.cell(p_tot, c_i)
            c.font = font_total
            c.fill = fill_total
            c.border = border_total
            if c_i > 1:
                c.alignment = Alignment(horizontal="right", vertical="center")

        if len(proveedores_list) >= 1:
            chart = BarChart()
            chart.type = "col"
            chart.style = 10
            chart.title = "Inversión Estimada de Compra por Proveedor ($)"
            chart.y_axis.title = "Monto ($)"
            chart.x_axis.title = "Proveedor"
            chart.legend = None
            data_ref = Reference(ws2, min_col=6, min_row=4, max_row=p_end)
            cats_ref = Reference(ws2, min_col=1, min_row=p_start, max_row=p_end)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.width = 18
            chart.height = 10
            ws2.add_chart(chart, f"A{p_tot + 3}")

        col_widths_p = {1: 30, 2: 18, 3: 18, 4: 20, 5: 22, 6: 22, 7: 18}
        for c_idx, width in col_widths_p.items():
            ws2.column_dimensions[get_column_letter(c_idx)].width = width

    # --- HOJA 3: Orden_Por_Sucursal ---
    has_local = df_detalle_local is not None and not df_detalle_local.empty
    if has_local:
        df_d = df_detalle_local.copy()
        for col_num, default_v in [
            ("pronostico", 0.0),
            ("dias_reposicion", 30),
            ("demanda_objetivo_periodo", 0.0),
            ("stock_actual", 0),
            ("dias_cobertura_est", 0.0),
            ("compra_sugerida", 0.0),
            ("costo_unitario", 0.0),
            ("monto_compra_est", 0.0),
        ]:
            if col_num not in df_d.columns:
                df_d[col_num] = default_v
            df_d[col_num] = pd.to_numeric(df_d[col_num], errors="coerce").fillna(default_v)

        for col_txt, default_t in [
            ("local", "Sucursal Principal"),
            ("codigo", ""),
            ("descripcion", ""),
            ("proveedor", "Sin proveedor"),
            ("estado_inventario", "COMPRAR"),
        ]:
            if col_txt not in df_d.columns:
                df_d[col_txt] = default_t
            df_d[col_txt] = df_d[col_txt].astype("string").fillna(default_t).str.strip().replace("", default_t)

        df_d["compra_redondeada_u"] = df_d["compra_sugerida"].apply(
            lambda x: int(math.ceil(x)) if pd.notna(x) and x > 0 else 0
        )

        def _map_prioridad_loc(row):
            if row["compra_redondeada_u"] <= 0:
                if row["estado_inventario"] == "SOBRE_STOCK":
                    return "NO PEDIR (Sobre-stock)"
                elif row["estado_inventario"] == "SIN_VENTA_SIN_STOCK":
                    return "NO PEDIR (Sin rotación)"
                return "NO PEDIR (Cubierto)"
            if row["dias_cobertura_est"] <= 3:
                return "URGENTE (<= 3 días)"
            elif row["dias_cobertura_est"] <= 7:
                return "PRIORITARIO (4-7 días)"
            return "NORMAL (> 7 días)"

        df_d["prioridad"] = df_d.apply(_map_prioridad_loc, axis=1)
        df_d["orden_grupo"] = np.where(df_d["compra_redondeada_u"] > 0, 0, 1)
        df_d = df_d.sort_values(
            by=["local", "orden_grupo", "dias_cobertura_est", "monto_compra_est"],
            ascending=[True, True, True, False],
        ).reset_index(drop=True)

        ws3 = wb.create_sheet("Orden_Por_Sucursal")
        ws3.views.sheetView[0].showGridLines = True

        ws3.merge_cells("A1:N1")
        ws3["A1"] = "REPOSICIÓN SUGERIDA POR SUCURSAL — VISTA OPERATIVA POR LOCAL"
        ws3["A1"].font = font_title
        ws3["A1"].fill = fill_header
        ws3["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws3.row_dimensions[1].height = 28

        ws3.merge_cells("A2:N2")
        ws3["A2"] = (
            "Use el filtro de la columna 'Sucursal' o 'Proveedor' para despachar o pedir por punto de venta "
            "(los totales inferiores usan SUBTOTAL dinámico)."
        )
        ws3["A2"].font = font_subtitle
        ws3["A2"].fill = fill_subhdr
        ws3["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws3.row_dimensions[2].height = 20
        ws3.row_dimensions[3].height = 8

        headers_loc = [
            "Sucursal",
            "Código SKU",
            "Descripción del Producto",
            "Proveedor",
            "Pronóstico Mes (u)",
            "Días Reposición",
            "Demanda Objetivo (u)",
            "Stock Actual (u)",
            "Días Cobertura Actual",
            "Sugerido Entero (u)",
            "Pedido Final (u) [Editable]",
            "Costo Unitario ($)",
            "Subtotal Compra ($)",
            "Prioridad / Estado",
        ]

        hdr_loc_row = 4
        start_loc_row = 5
        end_loc_row = start_loc_row + len(df_d) - 1

        ws3.row_dimensions[hdr_loc_row].height = 28
        for c_idx, h_text in enumerate(headers_loc, 1):
            cell = ws3.cell(hdr_loc_row, c_idx, h_text)
            cell.font = font_tbl_hdr
            cell.fill = PatternFill("solid", fgColor=TEAL_ACCENT) if c_idx == 11 else fill_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_cell

        for idx, row in df_d.iterrows():
            r = start_loc_row + idx
            ws3.row_dimensions[r].height = 20
            is_buy = row["compra_redondeada_u"] > 0
            rf = (fill_white if idx % 2 == 0 else fill_zebra) if is_buy else PatternFill("solid", fgColor="F8FAFC")
            rfont = font_data if is_buy else font_muted

            vals = [
                row["local"],
                row["codigo"],
                row["descripcion"],
                row["proveedor"],
                round(float(row["pronostico"]), 1),
                int(round(float(row["dias_reposicion"]))),
                round(float(row["demanda_objetivo_periodo"]), 1),
                int(round(float(row["stock_actual"]))),
                round(float(row["dias_cobertura_est"]), 1),
                int(row["compra_redondeada_u"]),
                int(row["compra_redondeada_u"]),
                round(float(row["costo_unitario"]), 2),
                f"=K{r}*L{r}",
                row["prioridad"],
            ]

            for c_idx, val in enumerate(vals, 1):
                cell = ws3.cell(r, c_idx, val)
                cell.border = border_cell
                cell.fill = fill_input if c_idx == 11 else rf
                cell.font = font_data_bold if (c_idx in (1, 2, 10, 11, 13) and is_buy) else rfont

                if c_idx in (1, 2, 6, 14):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in (3, 4):
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center")

                if c_idx in (5, 7, 9):
                    cell.number_format = "#,##0.0"
                elif c_idx in (6, 8, 10, 11):
                    cell.number_format = "#,##0"
                elif c_idx in (12, 13):
                    cell.number_format = "$#,##0.00"

        tot_loc_row = end_loc_row + 1
        ws3.row_dimensions[tot_loc_row].height = 24
        ws3.cell(tot_loc_row, 1, "TOTAL").alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(tot_loc_row, 3, f'=SUBTOTAL(3, B{start_loc_row}:B{end_loc_row})&" registros visibles"').alignment = Alignment(
            horizontal="left", vertical="center"
        )
        ws3.cell(tot_loc_row, 5, f"=SUBTOTAL(9, E{start_loc_row}:E{end_loc_row})").number_format = "#,##0.0"
        ws3.cell(tot_loc_row, 7, f"=SUBTOTAL(9, G{start_loc_row}:G{end_loc_row})").number_format = "#,##0.0"
        ws3.cell(tot_loc_row, 8, f"=SUBTOTAL(9, H{start_loc_row}:H{end_loc_row})").number_format = "#,##0"
        ws3.cell(tot_loc_row, 10, f"=SUBTOTAL(9, J{start_loc_row}:J{end_loc_row})").number_format = "#,##0"
        ws3.cell(tot_loc_row, 11, f"=SUBTOTAL(9, K{start_loc_row}:K{end_loc_row})").number_format = "#,##0"
        ws3.cell(tot_loc_row, 13, f"=SUBTOTAL(9, M{start_loc_row}:M{end_loc_row})").number_format = "$#,##0.00"

        for c_idx in range(1, 15):
            c = ws3.cell(tot_loc_row, c_idx)
            c.font = font_total
            c.fill = fill_total
            c.border = border_total

        ws3.conditional_formatting.add(
            f"N{start_loc_row}:N{end_loc_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_loc_row},7)="URGENTE"'],
                fill=PatternFill("solid", fgColor=RED_BG),
                font=Font(name=FONT_FAMILY, size=10, bold=True, color=RED_TXT),
            ),
        )
        ws3.conditional_formatting.add(
            f"N{start_loc_row}:N{end_loc_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_loc_row},11)="PRIORITARIO"'],
                fill=PatternFill("solid", fgColor=AMBER_BG),
                font=Font(name=FONT_FAMILY, size=10, bold=True, color=AMBER_TXT),
            ),
        )
        ws3.conditional_formatting.add(
            f"N{start_loc_row}:N{end_loc_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_loc_row},6)="NORMAL"'],
                fill=PatternFill("solid", fgColor=GREEN_BG),
                font=Font(name=FONT_FAMILY, size=10, bold=True, color=GREEN_TXT),
            ),
        )
        ws3.conditional_formatting.add(
            f"N{start_loc_row}:N{end_loc_row}",
            FormulaRule(
                formula=[f'LEFT(N{start_loc_row},8)="NO PEDIR"'],
                fill=PatternFill("solid", fgColor=GRAY_BG),
                font=Font(name=FONT_FAMILY, size=10, italic=True, color=GRAY_TXT),
            ),
        )

        ws3.freeze_panes = f"D{start_loc_row}"
        ws3.auto_filter.ref = f"A{hdr_loc_row}:N{end_loc_row}"

        col_widths_loc = {
            1: 15, 2: 12, 3: 35, 4: 26, 5: 15, 6: 13, 7: 16,
            8: 15, 9: 15, 10: 15, 11: 18, 12: 15, 13: 17, 14: 24,
        }
        for c_idx, width in col_widths_loc.items():
            ws3.column_dimensions[get_column_letter(c_idx)].width = width

        # --- HOJA 4: Auditoria_Modelo_Python ---
        ws4 = wb.create_sheet("Auditoria_Modelo_Python")
        ws4.views.sheetView[0].showGridLines = True

        df_aud = df_detalle_local.copy()
        if "categoria" in df_aud.columns and df_aud["categoria"].isna().all():
            df_aud = df_aud.drop(columns=["categoria"])

        max_col_aud = max(len(df_aud.columns), 1)
        end_col_ltr = get_column_letter(max_col_aud)

        ws4.merge_cells(f"A1:{end_col_ltr}1")
        ws4["A1"] = "AUDITORÍA TÉCNICA DEL MODELO — HISTÓRICO, CV LIMPIO, REGÍMENES Y SESGOS"
        ws4["A1"].font = font_title
        ws4["A1"].fill = fill_header
        ws4["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws4.row_dimensions[1].height = 26

        ws4.merge_cells(f"A2:{end_col_ltr}2")
        ws4["A2"] = "Hoja de respaldo técnico para analistas y consultoría (no requiere manipulación por parte del comprador)."
        ws4["A2"].font = font_subtitle
        ws4["A2"].fill = fill_subhdr
        ws4["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws4.row_dimensions[2].height = 19

        aud_hdr_row = 4
        ws4.row_dimensions[aud_hdr_row].height = 24
        for c_idx, col_name in enumerate(df_aud.columns, 1):
            c = ws4.cell(aud_hdr_row, c_idx, col_name)
            c.font = font_tbl_hdr
            c.fill = fill_header
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_cell

        for r_offset, (_, row) in enumerate(df_aud.iterrows()):
            r = aud_hdr_row + 1 + r_offset
            ws4.row_dimensions[r].height = 19
            rf = fill_white if r_offset % 2 == 0 else fill_zebra
            for c_idx, val in enumerate(row.values, 1):
                v = None if pd.isna(val) else val
                c = ws4.cell(r, c_idx, v)
                c.font = font_data
                c.fill = rf
                c.border = border_cell

        ws4.freeze_panes = f"E{aud_hdr_row + 1}"
        ws4.auto_filter.ref = f"A{aud_hdr_row}:{end_col_ltr}{aud_hdr_row + len(df_aud)}"

        for c_idx, col_name in enumerate(df_aud.columns, 1):
            ws4.column_dimensions[get_column_letter(c_idx)].width = max(13, min(32, len(str(col_name)) + 4))

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def _leer_df_tabla(ruta_archivo, hoja=None):
    ext = os.path.splitext(ruta_archivo)[1].lower()
    if ext in (".xlsx", ".xls"):
        hojas = prediccion.listar_hojas_excel(ruta_archivo)
        hoja_usar = hoja if (hoja is not None and hoja in hojas) else (hojas[0] if hojas else 0)
        df = pd.read_excel(ruta_archivo, sheet_name=hoja_usar)
    elif ext == ".csv":
        df = pd.read_csv(ruta_archivo)
    else:
        raise ValueError(f"Formato no soportado ({ext}). Usa .xlsx, .xls o .csv")
    df.columns = df.columns.astype(str).str.strip()
    return df


def _guardar_df_tabla(df, ruta_destino, nombre_hoja="Datos"):
    ext = os.path.splitext(ruta_destino)[1].lower()
    if ext == ".csv":
        df.to_csv(ruta_destino, index=False)
    else:
        hoja_ok = str(nombre_hoja or "Datos")[:31]
        with pd.ExcelWriter(ruta_destino, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name=hoja_ok, index=False)


def _valores_unicos_columna(df, col_name):
    if df is None or df.empty or not col_name or col_name not in df.columns:
        return []
    serie = df[col_name].dropna().astype("string").str.strip()
    serie = serie[(serie != "") & (serie.str.lower() != "nan") & (serie.str.lower() != "none")]
    return sorted(serie.unique().tolist())


def _filtrar_df_por_segmento(
    df,
    col_prov=None,
    col_cat=None,
    provs_sel=None,
    cats_sel=None,
    es_stock=False,
    col_local=None,
):
    provs_sel = provs_sel or []
    cats_sel = cats_sel or []
    if not provs_sel and not cats_sel:
        return df.copy()

    sub = df.copy()
    mask = pd.Series(True, index=sub.index)

    # Identificar filas del CD sin etiqueta de proveedor/categoría para no perder stock centralizado
    es_cd_mask = pd.Series(False, index=sub.index)
    if es_stock:
        if "Es_Centro_Distribucion" in sub.columns:
            es_cd_mask = (
                sub["Es_Centro_Distribucion"]
                .astype("string")
                .fillna("")
                .str.strip()
                .str.upper()
                .isin({"SI", "SÍ", "TRUE", "1", "CD"})
            )
        elif col_local and col_local in sub.columns:
            es_cd_mask = (
                sub[col_local]
                .astype("string")
                .fillna("")
                .str.lower()
                .str.contains("centro de distribu|bodega matriz|cd")
            )

    if provs_sel:
        if col_prov and col_prov in sub.columns:
            s_prov = sub[col_prov].astype("string").fillna("").str.strip()
            m_prov = s_prov.isin(provs_sel)
            if es_stock:
                m_prov = m_prov | (es_cd_mask & (s_prov == ""))
            mask = mask & m_prov
        else:
            mask = mask & (es_cd_mask if es_stock else False)

    if cats_sel:
        if col_cat and col_cat in sub.columns:
            s_cat = sub[col_cat].astype("string").fillna("").str.strip()
            m_cat = s_cat.isin(cats_sel)
            if es_stock:
                m_cat = m_cat | (es_cd_mask & (s_cat == ""))
            mask = mask & m_cat
        else:
            mask = mask & (es_cd_mask if es_stock else False)

    return sub[mask].copy()


def _extraer_rango_desde_df(df_hist, mapeo_ventas=None):
    if df_hist is None or df_hist.empty:
        return None
    df_c = df_hist.copy()
    df_c.columns = df_c.columns.str.strip()
    m_v = mapeo_ventas or {}
    col_anio = m_v.get("anio") or prediccion._buscar_col(df_c.columns, ["Año", "Anio", "Ano", "año", "anio", "ano"])
    col_mes = m_v.get("periodo") or prediccion._buscar_col(df_c.columns, ["Mes", "mes", "Periodo", "periodo", "Fecha", "fecha"])
    if not col_mes:
        return None

    anio_s, mes_s = prediccion._extraer_anio_mes_flexible(df_c, col_mes, col_anio=col_anio)
    val = pd.DataFrame({"a": anio_s, "m": mes_s}).dropna()
    if val.empty:
        return None

    ym_idx = val["a"].astype(int) * 12 + (val["m"].astype(int) - 1)
    min_idx = int(ym_idx.min())
    max_idx = int(ym_idx.max())
    min_a, min_m = min_idx // 12, (min_idx % 12) + 1
    max_a, max_m = max_idx // 12, (max_idx % 12) + 1
    total_meses = max_idx - min_idx + 1

    meses_disponibles = []
    for idx_i in range(min_idx, max_idx + 1):
        a_i, m_i = idx_i // 12, (idx_i % 12) + 1
        meses_disponibles.append({
            "ym_idx": idx_i,
            "anio": a_i,
            "mes": m_i,
            "etiqueta": f"{NOMBRES_MESES_ES.get(m_i, m_i)} {a_i}",
        })

    return {
        "min_idx": min_idx,
        "max_idx": max_idx,
        "min_anio": min_a,
        "min_mes": min_m,
        "max_anio": max_a,
        "max_mes": max_m,
        "min_texto": f"{NOMBRES_MESES_ES.get(min_m, min_m)} {min_a}",
        "max_texto": f"{NOMBRES_MESES_ES.get(max_m, max_m)} {max_a}",
        "total_meses": total_meses,
        "meses_disponibles": meses_disponibles,
    }


def _inspeccionar_y_detectar_rango(ruta_archivo, hoja=None):
    ext = os.path.splitext(ruta_archivo)[1].lower()
    hojas = prediccion.listar_hojas_excel(ruta_archivo)
    if ext in (".xlsx", ".xls"):
        hoja_usar = hoja if (hoja is not None and hoja in hojas) else (hojas[0] if hojas else 0)
        df_full = pd.read_excel(ruta_archivo, sheet_name=hoja_usar)
    elif ext == ".csv":
        hoja_usar = None
        df_full = pd.read_csv(ruta_archivo)
    else:
        raise ValueError(f"Formato no soportado ({ext}). Usa .xlsx, .xls o .csv")

    df_head = df_full.head(50)
    advertencias = []
    if df_head.empty:
        advertencias.append("La hoja seleccionada no tiene filas de datos.")

    cols = [str(c).strip() for c in df_head.columns]
    if not cols or all(c == "" or c.lower().startswith("unnamed") for c in cols):
        advertencias.append(
            "No se detectaron nombres de columna claros en la fila 1. Asegúrate de que la primera fila tenga los encabezados y no títulos ni celdas combinadas."
        )

    meses_cortos = ("ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic", "jan", "apr", "aug", "dec")
    cols_mes_horiz = sum(
        1 for c in cols if any(re.fullmatch(rf"{m}[a-z0-9_]*", prediccion._norm_col_name(c)) for m in meses_cortos)
    )
    if cols_mes_horiz >= 3:
        advertencias.append(
            "Se detectaron varias columnas de meses en horizontal (tabla cruzada). La herramienta requiere formato tabular: una fila por registro."
        )

    muestras = {}
    for c in df_head.columns:
        c_str = str(c).strip()
        vals = df_head[c].dropna().astype("string").str.strip()
        vals = vals[vals != ""].head(3).tolist()
        muestras[c_str] = vals

    info_tabla = {
        "hojas": hojas,
        "hoja_actual": hoja_usar,
        "total_filas": int(len(df_full)),
        "columnas": cols,
        "muestras": muestras,
        "advertencias": advertencias,
    }
    mapeo_sug = prediccion.analizar_mapeo_columnas(info_tabla, prediccion.ESPEC_CAMPOS_VENTAS)["mapeo_sugerido"]
    rango = _extraer_rango_desde_df(df_full, mapeo_ventas=mapeo_sug)
    return info_tabla, rango, df_full


def _grafico_pastel_estados(df):
    col_est = "estado_cd" if "estado_cd" in df.columns else "estado_inventario"
    conteo = df[col_est].astype("string").fillna("SIN_ESTADO").value_counts()
    paleta = ["#2E7D32", "#EDB111", "#D96B27", "#1B365D", "#5C7CFA", "#829AB1"]
    fig, ax = plt.subplots(figsize=(4.6, 3.3))
    fig.patch.set_facecolor(COLOR_TARJETA)
    ax.set_facecolor(COLOR_TARJETA)
    wedges, texts, autotexts = ax.pie(
        conteo.values,
        labels=conteo.index,
        autopct="%1.1f%%",
        startangle=140,
        colors=paleta[: len(conteo)],
        pctdistance=0.76,
        wedgeprops=dict(width=0.45, edgecolor="#FFFFFF", linewidth=1.3),
        textprops=dict(color=COLOR_TEXTO, fontsize=7.5),
    )
    for at in autotexts:
        at.set_color("#FFFFFF")
        at.set_fontweight("bold")
        at.set_fontsize(7.0)
    titulo_pie = "Peso de SKUs Globales por Estado" if col_est == "estado_cd" else "Peso de Ítems por Estado de Inventario"
    ax.set_title(titulo_pie, color=COLOR_PRIMARIO, fontsize=9.2, fontweight="bold", pad=8)
    plt.tight_layout()
    return fig


def _grafico_barras_agrupado(df, col_grupo, col_metrica, titulo, etiqueta_y, top_n=10, figsize=(5.2, 3.2), fontsize_base=7.5):
    sub = df.copy()
    sub[col_grupo] = sub[col_grupo].astype("string").fillna("Sin dato").str.strip().replace("", "Sin dato")
    agg = sub.groupby(col_grupo, as_index=False)[col_metrica].sum()
    agg = agg.sort_values(col_metrica, ascending=False).head(top_n)

    fig, ax = plt.subplots(figsize=figsize)
    fig.patch.set_facecolor(COLOR_TARJETA)
    ax.set_facecolor(COLOR_TARJETA)

    barras = ax.barh(agg[col_grupo][::-1], agg[col_metrica][::-1], color=COLOR_SECUNDARIO, height=0.55)
    ax.set_title(titulo, color=COLOR_PRIMARIO, fontsize=9.0, fontweight="bold", pad=8)
    ax.set_xlabel(etiqueta_y, color=COLOR_TEXTO, fontsize=fontsize_base)
    ax.tick_params(axis="both", labelsize=fontsize_base, colors=COLOR_TEXTO)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(COLOR_BORDE)
    ax.spines["bottom"].set_color(COLOR_BORDE)
    ax.grid(axis="x", linestyle="--", alpha=0.35, color="#9FB3C8")

    for b in barras:
        w = b.get_width()
        ax.text(w, b.get_y() + b.get_height() / 2, f" {w:,.1f}", va="center", ha="left", fontsize=fontsize_base - 0.5, color=COLOR_TEXTO)

    plt.tight_layout()
    return fig


def _formatear_opcion_desplegable(col_nombre, muestras_dict):
    ejemplos = muestras_dict.get(col_nombre, [])
    if ejemplos:
        txt_ej = ", ".join(str(x) for x in ejemplos[:2])
        return f"{col_nombre} (ej: {txt_ej})"
    return col_nombre


def _firma_archivo(uploaded_file):
    if uploaded_file is None:
        return None
    raw = f"{uploaded_file.name}:{uploaded_file.size}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()


def _limpiar_resultado_sesion():
    st.session_state.pop("resultado_plan", None)
    st.session_state.pop("cache_inspeccion", None)
    st.session_state.pop("progreso_actual", None)
    st.session_state["procesando_en_curso"] = False
    st.session_state["nonce_limpieza"] = st.session_state.get("nonce_limpieza", 0) + 1


nonce = st.session_state.get("nonce_limpieza", 0)
cache_insp = st.session_state.setdefault("cache_inspeccion", {})

carpeta_actual = os.path.dirname(os.path.abspath(__file__))
ruta_logo = None
for candidato_logo in ["logo_rvp.png", "logo_rvp.jpg", "logo_rvp.jpeg", "logo.png", "logo.jpg"]:
    posible = os.path.join(carpeta_actual, candidato_logo)
    if os.path.exists(posible):
        ruta_logo = posible
        break

with st.sidebar:
    if ruta_logo:
        st.image(ruta_logo, width="stretch")
    st.markdown("### Plan de Abastecimiento")
    st.markdown(
        "- Compra global costeada de cadena\n"
        "- Ventas globales mensuales ($ y u)\n"
        "- Respaldo desglosado por local\n"
        "- Plantilla operativa para comprador\n"
        "- Mapeo flexible de columnas ERP\n"
        "- Alertas de sobre-stock y sin rotación"
    )

st.markdown(
    """
    <div class="rvp-banner-box">
        <h1>Planificador de Demanda y Abastecimiento Global</h1>
        <p>Consolidación global costeada de compra y ventas mensuales de toda la cadena, con respaldo por local.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

col_top_izq, col_top_der = st.columns([4, 1])
with col_top_izq:
    st.markdown('<div class="rvp-step-title">1. Sube tus archivos (formato tabular)</div>', unsafe_allow_html=True)
with col_top_der:
    st.button("Nueva carga / Limpiar pantalla", on_click=_limpiar_resultado_sesion, width="stretch")

st.markdown(
    """
    <div class="rvp-format-note">
        <strong>Estructura requerida:</strong> los nombres de columna deben estar en la <strong>fila 1</strong> y cada fila hacia abajo debe ser un registro independiente
        (sin tablas cruzadas con meses/sucursales en columnas, sin celdas combinadas ni filas de totales al final).<br>
        <strong>Ventas (obligatorio):</strong> código/SKU, mes o fecha de venta y cantidad vendida <em>(opcionales: descripción, categoría, costo unitario, sucursal y proveedor; pueden venir en cualquier orden)</em>.<br>
        <strong>Stock (opcional):</strong> si lo subes, incluye código/SKU y stock actual <em>(opcionales: sucursal/CD, días de reposición o días de inventario y costo unitario)</em>. El sistema consolida la demanda global costeada de la cadena frente al inventario total, dejando el detalle por local como respaldo.
    </div>
    """,
    unsafe_allow_html=True,
)

col_arch1, col_arch2 = st.columns(2)

with col_arch1:
    archivo_hist_up = st.file_uploader(
        "Archivo de Ventas (obligatorio)",
        type=["xlsx", "xls", "csv"],
        help="Formato tabular: cabeceras en fila 1, datos en filas.",
        key=f"up_ventas_{nonce}",
    )

with col_arch2:
    archivo_stock_up = st.file_uploader(
        "Archivo de Stock actual (opcional)",
        type=["xlsx", "xls", "csv"],
        help="Opcional. Si no lo subes, se calcula la necesidad bruta de abastecimiento.",
        key=f"up_stock_{nonce}",
    )

mapeo_ventas_final = {}
mapeo_stock_final = {}
hoja_ventas_sel = None
hoja_stock_sel = None
hay_dudas_pendientes = False
rango_detectado = None
ym_inicio_sel = None
ym_fin_sel = None
df_ventas_preview = None
df_stock_preview = None

if archivo_hist_up is not None:
    firma_v = _firma_archivo(archivo_hist_up)
    key_v = f"v_{firma_v}"
    if key_v not in cache_insp:
        with st.spinner("Leyendo estructura y rango de meses del archivo de Ventas..."):
            with tempfile.TemporaryDirectory() as tmp_inspect:
                ext_v = os.path.splitext(archivo_hist_up.name)[1] or ".xlsx"
                ruta_tmp_v = os.path.join(tmp_inspect, f"inspect_ventas{ext_v}")
                with open(ruta_tmp_v, "wb") as f:
                    f.write(archivo_hist_up.getbuffer())
                hojas_v_list = prediccion.listar_hojas_excel(ruta_tmp_v)
                info_por_hoja = {}
                rangos_por_hoja = {}
                dfs_por_hoja = {}
                hoja_principal = hojas_v_list[0] if hojas_v_list else None
                info_p, rango_p, df_p = _inspeccionar_y_detectar_rango(ruta_tmp_v, hoja=hoja_principal)
                info_por_hoja[hoja_principal] = info_p
                rangos_por_hoja[hoja_principal] = rango_p
                dfs_por_hoja[hoja_principal] = df_p
            cache_insp[key_v] = {
                "hojas": hojas_v_list,
                "info_por_hoja": info_por_hoja,
                "rangos_por_hoja": rangos_por_hoja,
                "dfs_por_hoja": dfs_por_hoja,
            }

    datos_v = cache_insp[key_v]
    hojas_v = datos_v["hojas"]
    if len(hojas_v) > 1:
        hoja_ventas_sel = st.selectbox(
            "El archivo de Ventas tiene varias hojas; elige cuál leer:",
            options=hojas_v,
            key=f"sel_hoja_ventas_{nonce}_{firma_v}",
        )
        if hoja_ventas_sel not in datos_v["info_por_hoja"]:
            with st.spinner(f"Leyendo hoja '{hoja_ventas_sel}'..."):
                with tempfile.TemporaryDirectory() as tmp_h:
                    ext_v = os.path.splitext(archivo_hist_up.name)[1] or ".xlsx"
                    ruta_h = os.path.join(tmp_h, f"hoja_v{ext_v}")
                    with open(ruta_h, "wb") as f:
                        f.write(archivo_hist_up.getbuffer())
                    info_h, rango_h, df_h = _inspeccionar_y_detectar_rango(ruta_h, hoja=hoja_ventas_sel)
                    datos_v["info_por_hoja"][hoja_ventas_sel] = info_h
                    datos_v["rangos_por_hoja"][hoja_ventas_sel] = rango_h
                    datos_v["dfs_por_hoja"][hoja_ventas_sel] = df_h
    elif hojas_v:
        hoja_ventas_sel = hojas_v[0]

    info_v = datos_v["info_por_hoja"].get(hoja_ventas_sel) or next(iter(datos_v["info_por_hoja"].values()))
    rango_detectado = datos_v["rangos_por_hoja"].get(hoja_ventas_sel)
    df_ventas_preview = datos_v["dfs_por_hoja"].get(hoja_ventas_sel)
    for adv in info_v["advertencias"]:
        st.warning(f"Ventas: {adv}")

    analisis_v = prediccion.analizar_mapeo_columnas(info_v, prediccion.ESPEC_CAMPOS_VENTAS)
    mapeo_ventas_final = dict(analisis_v["mapeo_sugerido"])

    if analisis_v["requiere_confirmacion"]:
        hay_dudas_pendientes = True
        st.info("Confirma las columnas ambiguas o faltantes del archivo de **Ventas** antes de calcular:")
        cols_ui_v = st.columns(min(3, len(analisis_v["confirmaciones"])))
        for idx_c, item in enumerate(analisis_v["confirmaciones"]):
            opciones_cols = [op["columna"] for op in item["opciones"]]
            idx_def = opciones_cols.index(item["sugerida"]) if item["sugerida"] in opciones_cols else 0
            with cols_ui_v[idx_c % len(cols_ui_v)]:
                elegida = st.selectbox(
                    f"Ventas → {item['etiqueta']}",
                    options=opciones_cols,
                    index=idx_def,
                    format_func=lambda c, m=info_v["muestras"]: _formatear_opcion_desplegable(c, m),
                    help=item["motivo"],
                    key=f"conf_ventas_{nonce}_{firma_v}_{item['campo']}",
                )
                mapeo_ventas_final[item["campo"]] = elegida

if archivo_stock_up is not None:
    firma_s = _firma_archivo(archivo_stock_up)
    key_s = f"s_{firma_s}"
    if key_s not in cache_insp:
        with st.spinner("Leyendo columnas del archivo de Stock..."):
            with tempfile.TemporaryDirectory() as tmp_inspect_s:
                ext_s = os.path.splitext(archivo_stock_up.name)[1] or ".xlsx"
                ruta_tmp_s = os.path.join(tmp_inspect_s, f"inspect_stock{ext_s}")
                with open(ruta_tmp_s, "wb") as f:
                    f.write(archivo_stock_up.getbuffer())
                hojas_s_list = prediccion.listar_hojas_excel(ruta_tmp_s)
                info_s_por_hoja = {}
                dfs_s_por_hoja = {}
                for h_item in (hojas_s_list or [None]):
                    info_s_por_hoja[h_item] = prediccion.inspeccionar_tabla_excel(ruta_tmp_s, hoja=h_item)
                    dfs_s_por_hoja[h_item] = _leer_df_tabla(ruta_tmp_s, hoja=h_item)
                cache_insp[key_s] = {
                    "hojas": hojas_s_list,
                    "info_por_hoja": info_s_por_hoja,
                    "dfs_por_hoja": dfs_s_por_hoja,
                }

    datos_s = cache_insp[key_s]
    hojas_s = datos_s["hojas"]
    if len(hojas_s) > 1:
        hoja_stock_sel = st.selectbox(
            "El archivo de Stock tiene varias hojas; elige cuál leer:",
            options=hojas_s,
            key=f"sel_hoja_stock_{nonce}_{firma_s}",
        )
    elif hojas_s:
        hoja_stock_sel = hojas_s[0]

    info_s = datos_s["info_por_hoja"].get(hoja_stock_sel) or next(iter(datos_s["info_por_hoja"].values()))
    df_stock_preview = datos_s["dfs_por_hoja"].get(hoja_stock_sel)
    for adv in info_s["advertencias"]:
        st.warning(f"Stock: {adv}")

    analisis_s = prediccion.analizar_mapeo_columnas(info_s, prediccion.ESPEC_CAMPOS_STOCK)
    mapeo_stock_final = dict(analisis_s["mapeo_sugerido"])

    if analisis_s["requiere_confirmacion"]:
        hay_dudas_pendientes = True
        st.info("Confirma las columnas ambiguas o faltantes del archivo de **Stock** antes de calcular:")
        cols_ui_s = st.columns(min(3, len(analisis_s["confirmaciones"])))
        for idx_c, item in enumerate(analisis_s["confirmaciones"]):
            opciones_cols = [op["columna"] for op in item["opciones"]]
            idx_def = opciones_cols.index(item["sugerida"]) if item["sugerida"] in opciones_cols else 0
            with cols_ui_s[idx_c % len(cols_ui_s)]:
                elegida = st.selectbox(
                    f"Stock → {item['etiqueta']}",
                    options=opciones_cols,
                    index=idx_def,
                    format_func=lambda c, m=info_s["muestras"]: _formatear_opcion_desplegable(c, m),
                    help=item["motivo"],
                    key=f"conf_stock_{nonce}_{firma_s}_{item['campo']}",
                )
                mapeo_stock_final[item["campo"]] = elegida

# --- FILTRO OPCIONAL POR PROVEEDOR Y/O CATEGORÍA ---
proveedores_sel = []
categorias_sel = []

col_prov_v = mapeo_ventas_final.get("proveedor")
col_cat_v = mapeo_ventas_final.get("categoria")
col_prov_s = mapeo_stock_final.get("proveedor")
col_cat_s = mapeo_stock_final.get("categoria")

provs_disponibles = sorted(
    set(_valores_unicos_columna(df_ventas_preview, col_prov_v))
    | set(_valores_unicos_columna(df_stock_preview, col_prov_s))
)
cats_disponibles = sorted(
    set(_valores_unicos_columna(df_ventas_preview, col_cat_v))
    | set(_valores_unicos_columna(df_stock_preview, col_cat_s))
)

if df_ventas_preview is not None and (provs_disponibles or cats_disponibles):
    st.markdown(
        '<div class="rvp-step-title">1.1 Filtro opcional por Proveedor y/o Categoría (vacío = toda la información)</div>',
        unsafe_allow_html=True,
    )
    col_seg1, col_seg2 = st.columns(2)
    with col_seg1:
        proveedores_sel = st.multiselect(
            "Proveedor (opcional — si lo dejas vacío toma todos)",
            options=provs_disponibles,
            default=[],
            help="Si eliges uno o más proveedores, se tomarán todos los datos de esos proveedores tanto en sucursales como en el CD.",
            key=f"ms_proveedores_{nonce}",
        )
    with col_seg2:
        categorias_sel = st.multiselect(
            "Categoría (opcional — si lo dejas vacío toma todas)",
            options=cats_disponibles,
            default=[],
            help="Si eliges una o más categorías, se tomarán todos los datos de esas categorías tanto en sucursales como en el CD.",
            key=f"ms_categorias_{nonce}",
        )

    if proveedores_sel or categorias_sel:
        partes_alcance = []
        if proveedores_sel:
            partes_alcance.append(f"**Proveedor:** {', '.join(proveedores_sel)}")
        if categorias_sel:
            partes_alcance.append(f"**Categoría:** {', '.join(categorias_sel)}")
        st.info(
            "Alcance segmentado activo (" + " | ".join(partes_alcance) + "). "
            "Se aplicará tanto en **Ventas** como en **Stock (sucursales y CD)**."
        )

col_dias_mapeada = mapeo_stock_final.get("dias_reposicion") if archivo_stock_up is not None else None
stock_trae_dias = bool(archivo_stock_up is not None and col_dias_mapeada)

st.markdown('<div class="rvp-step-title">2. Ajustes básicos y meses de historial de ventas</div>', unsafe_allow_html=True)

if rango_detectado is not None:
    st.info(
        f"Historial de ventas detectado: **{rango_detectado['total_meses']} meses**, "
        f"del intervalo **{rango_detectado['min_texto']}** a **{rango_detectado['max_texto']}**. "
        "Por defecto se usará todo este historial. Si deseas trabajar con menos meses, puedes elegir solo un sub-rango de meses completos sabiendo que **reducir los meses aumenta el error de pronóstico**."
    )

    recortar_meses = st.checkbox(
        "Elegir solo menos meses (rango de meses completos, sin días)",
        value=False,
        key=f"chk_recortar_meses_{nonce}",
    )

    if recortar_meses:
        lista_meses = rango_detectado["meses_disponibles"]
        indices_ym = [m["ym_idx"] for m in lista_meses]
        etiquetas_ym = {m["ym_idx"]: m["etiqueta"] for m in lista_meses}

        c_m1, c_m2 = st.columns(2)
        with c_m1:
            ym_inicio_sel = st.selectbox(
                "Mes de inicio (mes completo)",
                options=indices_ym,
                index=0,
                format_func=lambda x: etiquetas_ym[x],
                key=f"sel_ym_ini_{nonce}",
            )
        with c_m2:
            opciones_fin = [x for x in indices_ym if x >= ym_inicio_sel]
            ym_fin_sel = st.selectbox(
                "Mes de fin (mes completo)",
                options=opciones_fin,
                index=len(opciones_fin) - 1,
                format_func=lambda x: etiquetas_ym[x],
                key=f"sel_ym_fin_{nonce}",
            )

        meses_recorte = int(ym_fin_sel - ym_inicio_sel + 1)
        st.warning(
            f"Has seleccionado **{meses_recorte} meses completos** ({etiquetas_ym[ym_inicio_sel]} a {etiquetas_ym[ym_fin_sel]}). "
            "Ten presente que **reducir los meses de historial aumenta el error de pronóstico** y debilita la lectura de estacionalidad."
        )

if stock_trae_dias:
    st.info(f"Se utilizarán los días definidos en el archivo de stock (columna **{col_dias_mapeada}**).")
    dias_rep_default = 30
    col_cfg2, col_cfg3, col_cfg4 = st.columns(3)
    with col_cfg2:
        usar_corte_manual = st.checkbox("Elegir mes/año de corte manual", value=False)
    with col_cfg3:
        anio_corte_val = st.number_input(
            "Año de corte",
            min_value=2000,
            max_value=2100,
            value=2025,
            step=1,
            disabled=not usar_corte_manual,
        )
    with col_cfg4:
        mes_corte_val = st.selectbox(
            "Mes de corte",
            options=list(range(1, 13)),
            index=11,
            disabled=not usar_corte_manual,
        )
else:
    col_cfg1, col_cfg2, col_cfg3, col_cfg4 = st.columns(4)
    with col_cfg1:
        dias_rep_default = st.number_input(
            "Días de inventario",
            min_value=1,
            max_value=180,
            value=30,
            step=1,
            help="Obligatorio cuando el archivo de stock no incluye días de reposición o días de inventario.",
        )
    with col_cfg2:
        usar_corte_manual = st.checkbox("Elegir mes/año de corte manual", value=False)
    with col_cfg3:
        anio_corte_val = st.number_input(
            "Año de corte",
            min_value=2000,
            max_value=2100,
            value=2025,
            step=1,
            disabled=not usar_corte_manual,
        )
    with col_cfg4:
        mes_corte_val = st.selectbox(
            "Mes de corte",
            options=list(range(1, 13)),
            index=11,
            disabled=not usar_corte_manual,
        )

excluir_no_inv_sel = st.checkbox(
    "Excluir rubros no inventariables (ej. comisión bancaria, intereses, impuestos)",
    value=True,
    key=f"chk_excluir_no_inv_{nonce}",
)

nombre_salida = st.text_input(
    "Nombre del archivo Excel de salida",
    value="resultado_prediccion_abastecimiento.xlsx",
)

if not nombre_salida.lower().endswith(".xlsx"):
    nombre_salida += ".xlsx"

st.markdown("<br>", unsafe_allow_html=True)

etiqueta_boton = (
    "Confirmar columnas y calcular plan de abastecimiento"
    if hay_dudas_pendientes
    else "Calcular plan de abastecimiento"
)

progreso_prev = st.session_state.get("progreso_actual")
if progreso_prev and st.session_state.get("procesando_en_curso"):
    st.progress(
        min(max(float(progreso_prev.get("pct", 0.0)), 0.0), 1.0),
        text=f"(Último avance registrado) {progreso_prev.get('msg', '')}",
    )

if st.button(etiqueta_boton, type="primary", width="stretch"):
    if archivo_hist_up is None:
        st.error("Primero debes subir el archivo de **Ventas**.")
        st.stop()

    st.session_state["procesando_en_curso"] = True
    st.session_state["progreso_actual"] = {"pct": 0.02, "msg": "Preparando archivos para el procesamiento..."}
    barra = st.progress(0.02, text="Preparando archivos para el procesamiento...")

    try:
        def _cb_progreso(pct, msg):
            pct_limpio = min(max(float(pct), 0.0), 1.0)
            st.session_state["progreso_actual"] = {"pct": pct_limpio, "msg": msg}
            barra.progress(pct_limpio, text=msg)

        with tempfile.TemporaryDirectory() as tmp_dir:
            ext_h = os.path.splitext(archivo_hist_up.name)[1] or ".xlsx"
            ruta_hist = os.path.join(tmp_dir, f"ventas_historicas_input{ext_h}")
            with open(ruta_hist, "wb") as f:
                f.write(archivo_hist_up.getbuffer())

            hoja_v_ejec = hoja_ventas_sel
            if proveedores_sel or categorias_sel:
                df_v_raw = _leer_df_tabla(ruta_hist, hoja=hoja_ventas_sel)
                df_v_filt = _filtrar_df_por_segmento(
                    df_v_raw,
                    col_prov=col_prov_v,
                    col_cat=col_cat_v,
                    provs_sel=proveedores_sel,
                    cats_sel=categorias_sel,
                    es_stock=False,
                )
                if df_v_filt.empty:
                    st.session_state["procesando_en_curso"] = False
                    st.error(
                        "No se encontraron registros en **Ventas** para el Proveedor y/o Categoría seleccionados. "
                        "Ajusta el filtro o déjalo vacío para procesar toda la información."
                    )
                    st.stop()

                ruta_hist_filtrada = os.path.join(tmp_dir, "ventas_filtradas.xlsx")
                _guardar_df_tabla(df_v_filt, ruta_hist_filtrada, nombre_hoja="Ventas")
                ruta_hist = ruta_hist_filtrada
                hoja_v_ejec = "Ventas"

            ruta_stock = None
            hoja_s_ejec = hoja_stock_sel
            if archivo_stock_up is not None:
                ext_st = os.path.splitext(archivo_stock_up.name)[1] or ".xlsx"
                ruta_stock = os.path.join(tmp_dir, f"stock_actual_input{ext_st}")
                with open(ruta_stock, "wb") as f:
                    f.write(archivo_stock_up.getbuffer())

                if proveedores_sel or categorias_sel:
                    df_s_raw = _leer_df_tabla(ruta_stock, hoja=hoja_stock_sel)
                    df_s_filt = _filtrar_df_por_segmento(
                        df_s_raw,
                        col_prov=col_prov_s,
                        col_cat=col_cat_s,
                        provs_sel=proveedores_sel,
                        cats_sel=categorias_sel,
                        es_stock=True,
                        col_local=mapeo_stock_final.get("local"),
                    )
                    if df_s_filt.empty:
                        st.warning(
                            "El archivo de **Stock** no arrojó filas para el filtro seleccionado; se calculará la necesidad bruta."
                        )
                        ruta_stock = None
                        hoja_s_ejec = None
                    else:
                        ruta_stock_filtrada = os.path.join(tmp_dir, "stock_filtrado.xlsx")
                        _guardar_df_tabla(df_s_filt, ruta_stock_filtrada, nombre_hoja="Stock")
                        ruta_stock = ruta_stock_filtrada
                        hoja_s_ejec = "Stock"

            nombre_salida_final = nombre_salida
            if proveedores_sel or categorias_sel:
                sufijos = []
                if proveedores_sel:
                    sufijos.append("_".join(proveedores_sel[:2]))
                if categorias_sel:
                    sufijos.append("_".join(categorias_sel[:2]))
                etiqueta_archivo = re.sub(r"[^A-Za-z0-9_-]+", "_", "_".join(sufijos)).strip("_")
                if etiqueta_archivo:
                    base_nom, ext_nom = os.path.splitext(nombre_salida)
                    nombre_salida_final = f"{base_nom}_{etiqueta_archivo[:35]}{ext_nom}"

            ruta_salida = os.path.join(tmp_dir, nombre_salida_final)

            kwargs_main = dict(
                archivo_historico=ruta_hist,
                archivo_stock=ruta_stock,
                archivo_salida=ruta_salida,
                anio_corte=int(anio_corte_val) if usar_corte_manual else None,
                mes_corte=int(mes_corte_val) if usar_corte_manual else None,
                dias_reposicion_default=int(dias_rep_default),
                mapeo_ventas=mapeo_ventas_final,
                mapeo_stock=mapeo_stock_final,
                hoja_ventas=hoja_v_ejec,
                hoja_stock=hoja_s_ejec,
                progress_callback=_cb_progreso,
            )
            if "ym_inicio_idx" in prediccion.main.__code__.co_varnames:
                kwargs_main["ym_inicio_idx"] = int(ym_inicio_sel) if ym_inicio_sel is not None else None
                kwargs_main["ym_fin_idx"] = int(ym_fin_sel) if ym_fin_sel is not None else None
            if "excluir_no_inventariables" in prediccion.main.__code__.co_varnames:
                kwargs_main["excluir_no_inventariables"] = bool(excluir_no_inv_sel)

            prediccion.main(**kwargs_main)

            with open(ruta_salida, "rb") as f_out:
                excel_bytes = f_out.read()

            hojas_sal = prediccion.listar_hojas_excel(ruta_salida)

            hoja_global = (
                "Compra_Global_Cadena"
                if "Compra_Global_Cadena" in hojas_sal
                else ("Compra_Centralizada_CD" if "Compra_Centralizada_CD" in hojas_sal else None)
            )
            df_global_res = pd.read_excel(ruta_salida, sheet_name=hoja_global) if hoja_global else pd.DataFrame()

            df_vm_res = (
                pd.read_excel(ruta_salida, sheet_name="Ventas_Globales_Mensuales")
                if "Ventas_Globales_Mensuales" in hojas_sal
                else pd.DataFrame()
            )

            hoja_detalle = (
                "Detalle_Por_Local"
                if "Detalle_Por_Local" in hojas_sal
                else ("Pronosticos_y_Matriz" if "Pronosticos_y_Matriz" in hojas_sal else None)
            )
            df_matriz_res = pd.read_excel(ruta_salida, sheet_name=hoja_detalle) if hoja_detalle else pd.DataFrame()

        alcance_resumen = "Toda la información subida"
        if proveedores_sel or categorias_sel:
            det_alc = []
            if proveedores_sel:
                det_alc.append(f"Proveedor: {', '.join(proveedores_sel)}")
            if categorias_sel:
                det_alc.append(f"Categoría: {', '.join(categorias_sel)}")
            alcance_resumen = " | ".join(det_alc)

        # Generar adicionalmente el Excel operativo en formato Plantilla para el Comprador
        plantilla_comprador_bytes = _generar_plantilla_comprador_bytes(
            df_global=df_global_res,
            df_detalle_local=df_matriz_res,
            alcance_txt=alcance_resumen,
        )
        base_nom_out, ext_nom_out = os.path.splitext(nombre_salida_final)
        nombre_plantilla_comprador = f"Plantilla_Comprador_{base_nom_out}{ext_nom_out}"

        st.session_state["resultado_plan"] = {
            "excel_bytes": excel_bytes,
            "nombre_salida": nombre_salida_final,
            "plantilla_comprador_bytes": plantilla_comprador_bytes,
            "nombre_plantilla_comprador": nombre_plantilla_comprador,
            "alcance": alcance_resumen,
            "df_global": df_global_res,
            "df_vm": df_vm_res,
            "df_matriz": df_matriz_res,
        }
        st.session_state["procesando_en_curso"] = False
        st.session_state["progreso_actual"] = {"pct": 1.0, "msg": "Proceso completado."}
        barra.progress(1.0, text="Proceso completado.")
    except Exception as e:
        st.session_state["procesando_en_curso"] = False
        st.error(f"Ocurrió un problema al procesar los archivos: {e}")


res_guardado = st.session_state.get("resultado_plan")
if res_guardado is not None:
    df_global_res = res_guardado.get("df_global", pd.DataFrame())
    df_vm_res = res_guardado.get("df_vm", pd.DataFrame())
    df_matriz_res = res_guardado.get("df_matriz", pd.DataFrame())
    excel_bytes = res_guardado["excel_bytes"]
    nombre_descarga = res_guardado["nombre_salida"]
    plantilla_comprador_bytes = res_guardado.get("plantilla_comprador_bytes")
    nombre_plantilla_comprador = res_guardado.get("nombre_plantilla_comprador", f"Plantilla_Comprador_{nombre_descarga}")
    alcance_mostrado = res_guardado.get("alcance", "Toda la información subida")

    st.success(f"Cálculo completado ({alcance_mostrado}). Los archivos Excel están listos para descargar.")

    total_u_global = (
        float(df_global_res["compra_centralizada_cd"].sum())
        if (not df_global_res.empty and "compra_centralizada_cd" in df_global_res.columns)
        else (float(df_matriz_res["compra_sugerida"].sum()) if "compra_sugerida" in df_matriz_res.columns else 0.0)
    )
    monto_compra_global = (
        float(df_global_res["monto_compra_cd_est"].sum())
        if (not df_global_res.empty and "monto_compra_cd_est" in df_global_res.columns)
        else (float(df_matriz_res["monto_compra_est"].sum()) if "monto_compra_est" in df_matriz_res.columns else 0.0)
    )
    valor_stock_global = (
        float(df_global_res["valor_stock_cadena_est"].sum())
        if (not df_global_res.empty and "valor_stock_cadena_est" in df_global_res.columns)
        else 0.0
    )
    vta_hist_global_usd = (
        float(pd.to_numeric(df_vm_res.loc[df_vm_res["codigo"] != "TOTAL_CADENA", "total_usd"], errors="coerce").fillna(0.0).sum())
        if (not df_vm_res.empty and "total_usd" in df_vm_res.columns and "codigo" in df_vm_res.columns)
        else 0.0
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Compra global sugerida (u)", f"{total_u_global:,.2f}")
    m2.metric("Inversión compra global ($)", f"${monto_compra_global:,.2f}")
    m3.metric("Valor inventario cadena ($)", f"${valor_stock_global:,.2f}")
    m4.metric("Venta histórica costeada ($)", f"${vta_hist_global_usd:,.2f}")

    col_dl1, col_dl2 = st.columns(2)
    with col_dl1:
        st.download_button(
            label="Descargar Reporte Técnico Completo (Resumen, Compra Global, Ventas y Local)",
            data=excel_bytes,
            file_name=nombre_descarga,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            width="stretch",
            key="btn_descargar_excel_persistente",
        )
    with col_dl2:
        if plantilla_comprador_bytes:
            st.download_button(
                label="Descargar Plantilla Operativa para Comprador (Orden Editable + Proveedores)",
                data=plantilla_comprador_bytes,
                file_name=nombre_plantilla_comprador,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
                key="btn_descargar_plantilla_comprador",
            )

    if not df_global_res.empty:
        st.markdown('<div class="rvp-step-title">Compra global costeada para la cadena (muestra primeras 200 filas)</div>', unsafe_allow_html=True)
        cols_global_vista = [
            c for c in [
                "codigo", "descripcion", "categoria", "proveedor", "n_sucursales", "dias_reposicion",
                "demanda_red_mensual", "necesidad_red_horizonte",
                "stock_cd_matriz", "stock_sucursales", "stock_cadena_total",
                "compra_centralizada_cd", "costo_unitario", "monto_compra_cd_est",
                "valor_stock_cadena_est", "cobertura_cadena_dias",
                "estado_cd", "accion_cd"
            ] if c in df_global_res.columns
        ]
        st.dataframe(df_global_res[cols_global_vista].head(200), width="stretch", hide_index=True)

    if not df_vm_res.empty:
        st.markdown('<div class="rvp-step-title">Ventas globales mensuales costeadas — meses en columnas (muestra primeras 200 filas + TOTAL_CADENA)</div>', unsafe_allow_html=True)
        df_vm_top = df_vm_res[df_vm_res["codigo"] != "TOTAL_CADENA"].head(200)
        df_vm_tot = df_vm_res[df_vm_res["codigo"] == "TOTAL_CADENA"]
        df_vm_vista = pd.concat([df_vm_top, df_vm_tot], ignore_index=True)
        st.dataframe(df_vm_vista, width="stretch", hide_index=True)

    st.markdown('<div class="rvp-step-title">3. Lectura visual del plan global y por proveedor</div>', unsafe_allow_html=True)

    df_grafico_base = df_global_res if not df_global_res.empty else df_matriz_res
    col_g1, col_g2 = st.columns(2)
    with col_g1:
        if not df_grafico_base.empty and ("estado_cd" in df_grafico_base.columns or "estado_inventario" in df_grafico_base.columns):
            fig_pie = _grafico_pastel_estados(df_grafico_base)
            st.pyplot(fig_pie, width="stretch")
            plt.close(fig_pie)

    with col_g2:
        if not df_global_res.empty and "proveedor" in df_global_res.columns and df_global_res["proveedor"].astype("string").fillna("").str.strip().ne("").any():
            tiene_usd_g = "monto_compra_cd_est" in df_global_res.columns and float(df_global_res["monto_compra_cd_est"].sum()) > 0
            met_prov = "monto_compra_cd_est" if tiene_usd_g else "compra_centralizada_cd"
            tit_prov = "Compra Global por Proveedor — Inversión ($)" if tiene_usd_g else "Compra Global por Proveedor — Unidades"
            lbl_prov = "Monto global estimado ($)" if tiene_usd_g else "Unidades globales sugeridas"
            fig_prov = _grafico_barras_agrupado(
                df_global_res,
                col_grupo="proveedor",
                col_metrica=met_prov,
                titulo=tit_prov,
                etiqueta_y=lbl_prov,
                top_n=10,
                figsize=(5.0, 3.3),
                fontsize_base=7.5,
            )
            st.pyplot(fig_prov, width="stretch")
            plt.close(fig_prov)
        elif "local" in df_matriz_res.columns and "compra_sugerida" in df_matriz_res.columns and not df_matriz_res.empty:
            fig_loc = _grafico_barras_agrupado(
                df_matriz_res,
                col_grupo="local",
                col_metrica="compra_sugerida",
                titulo="Peso de Abastecimiento Sugerido por Local (Respaldo)",
                etiqueta_y="Unidades sugeridas de abastecimiento",
                top_n=10,
                figsize=(5.0, 3.3),
                fontsize_base=7.5,
            )
            st.pyplot(fig_loc, width="stretch")
            plt.close(fig_loc)

    with st.expander("Respaldo: Ver detalle por local / sucursal (primeras 200 filas; el Excel trae todo)"):
        if not df_matriz_res.empty:
            n_comprar_loc = int((df_matriz_res["estado_inventario"] == "COMPRAR").sum()) if "estado_inventario" in df_matriz_res.columns else 0
            n_sobre_loc = int((df_matriz_res["estado_inventario"] == "SOBRE_STOCK").sum()) if "estado_inventario" in df_matriz_res.columns else 0
            st.caption(
                f"Desglose sucursal × SKU de respaldo: {len(df_matriz_res):,} registros | "
                f"Ítems COMPRAR por local: {n_comprar_loc:,} | Ítems SOBRE_STOCK por local: {n_sobre_loc:,}."
            )
            cols_vista = [
                c for c in [
                    "local", "proveedor", "categoria", "codigo", "descripcion",
                    "stock_actual", "dias_reposicion", "compra_sugerida",
                    "monto_compra_est", "dias_cobertura_est",
                    "estado_inventario", "accion_recomendada"
                ] if c in df_matriz_res.columns
            ]
            st.dataframe(df_matriz_res[cols_vista].head(200), width="stretch", hide_index=True)

            if "local" in df_matriz_res.columns and "compra_sugerida" in df_matriz_res.columns:
                fig_loc_resp = _grafico_barras_agrupado(
                    df_matriz_res,
                    col_grupo="local",
                    col_metrica="compra_sugerida",
                    titulo="Referencia Desglosada por Local / Sucursal (Respaldo)",
                    etiqueta_y="Unidades sugeridas por local",
                    top_n=10,
                    figsize=(5.0, 2.8),
                    fontsize_base=7.2,
                )
                st.pyplot(fig_loc_resp, width="stretch")
                plt.close(fig_loc_resp)

    with st.expander("Guía rápida de colores y estados en el Excel"):
        st.markdown(
            "- **COMPRAR / COMPRAR_CD (verde)**: conviene abastecer para cubrir los días configurados.\n"
            "- **SOBRE_STOCK (amarillo)**: hay inventario excesivo; conviene frenar abastecimiento.\n"
            "- **SIN_VENTA_CON_STOCK / SIN_VENTA_SIN_STOCK (naranja claro)**: sin rotación reciente; revisar si liquidar o suspender.\n"
            "- **Ventas_Globales_Mensuales**: muestra cada mes en columnas en unidades (`U_YYYY-MM`) y costeado (`USD_YYYY-MM`), más la fila `TOTAL_CADENA`."
        )

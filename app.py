import streamlit as st
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import io
import tempfile
import os

def calcular_tir(flujos, precision=1e-6, max_iter=1000):
    r = 0.1
    for _ in range(max_iter):
        npv  = sum(f / (1 + r) ** t for t, f in enumerate(flujos))
        dnpv = sum(-t * f / (1 + r) ** (t + 1) for t, f in enumerate(flujos))
        if abs(dnpv) < 1e-10:
            break
        r_nuevo = r - npv / dnpv
        if abs(r_nuevo - r) < precision:
            return r_nuevo
        r = r_nuevo
    return r

st.set_page_config(page_title="Analizador Financiero", page_icon="📊", layout="wide")

st.title("📊 Analizador de Flujos de Caja")
st.markdown("Sube tu archivo Excel con los flujos de caja y obtén un reporte profesional al instante.")

with st.sidebar:
    st.header("Configuracion")
    tasa = st.slider("Tasa de descuento anual (%)", min_value=1, max_value=30, value=10) / 100
    st.markdown("---")
    st.markdown("**Formato requerido del Excel:**")
    st.markdown("- Columna A: Periodo (0, 1, 2...)")
    st.markdown("- Columna B: Descripcion")
    st.markdown("- Columna C: Flujo en $")

archivo = st.file_uploader("Sube tu archivo Excel", type=["xlsx"])

if archivo:
    df = pd.read_excel(archivo)
    df.columns = ["Periodo", "Descripcion", "Flujo"]

    flujos     = df["Flujo"].tolist()
    flujo_acum = df["Flujo"].cumsum().tolist()
    vp_flujos  = [f / (1 + tasa) ** p for p, f in zip(df["Periodo"], flujos)]
    vpn        = sum(vp_flujos)

    acum = 0
    payback = None
    for i, f in enumerate(flujos):
        acum += f
        if acum >= 0:
            payback = i
            break

    tir = calcular_tir(flujos)

    # --- Indicadores ---
    st.markdown("### Indicadores Clave")
    col1, col2, col3, col4, col5 = st.columns(5)
    col1.metric("VPN", f"${vpn:,.0f}", delta="Rentable" if vpn > 0 else "No rentable")
    col2.metric("TIR", f"{tir*100:.2f}%", delta="Mayor a tasa" if tir > tasa else "Menor a tasa")
    col3.metric("Payback", f"Año {payback}" if payback else "No recupera")
    col4.metric("Inversion inicial", f"${abs(flujos[0]):,.0f}")
    col5.metric("Flujo acumulado final", f"${flujo_acum[-1]:,.0f}")

    st.markdown("---")

    # --- Graficas ---
    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown("**Flujos por Periodo**")
        fig1, ax1 = plt.subplots(figsize=(6, 4))
        colores = ["#c0392b" if f < 0 else "#1a7abf" for f in flujos]
        ax1.bar(df["Periodo"], flujos, color=colores, edgecolor="white", width=0.6)
        ax1.axhline(0, color="black", linewidth=0.8)
        ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x/1000:.0f}k"))
        ax1.set_xlabel("Periodo")
        ax1.grid(axis="y", linestyle="--", alpha=0.4)
        fig1.tight_layout()
        st.pyplot(fig1)
        plt.close(fig1)

    with col_b:
        st.markdown("**Flujo Acumulado**")
        fig2, ax2 = plt.subplots(figsize=(6, 4))
        ax2.plot(df["Periodo"], flujo_acum, marker="o", color="#1a7abf", linewidth=2.5)
        ax2.axhline(0, color="#c0392b", linewidth=1.2, linestyle="--")
        ax2.fill_between(df["Periodo"], flujo_acum, 0,
                         where=[f >= 0 for f in flujo_acum], alpha=0.15, color="#1a7abf")
        ax2.fill_between(df["Periodo"], flujo_acum, 0,
                         where=[f < 0 for f in flujo_acum], alpha=0.15, color="#c0392b")
        ax2.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x/1000:.0f}k"))
        ax2.set_xlabel("Periodo")
        ax2.grid(linestyle="--", alpha=0.4)
        fig2.tight_layout()
        st.pyplot(fig2)
        plt.close(fig2)

    # --- Tabla de datos ---
    st.markdown("---")
    st.markdown("### Detalle de Flujos")
    df["Valor Presente"] = [f"${vp:,.2f}" for vp in vp_flujos]
    df["Flujo Acumulado"] = [f"${fa:,.2f}" for fa in flujo_acum]
    df["Flujo ($)"] = df["Flujo"].apply(lambda x: f"${x:,.2f}")
    st.dataframe(df[["Periodo", "Descripcion", "Flujo ($)", "Valor Presente", "Flujo Acumulado"]],
                 use_container_width=True, hide_index=True)

    # --- Boton de descarga ---
    st.markdown("---")
    st.markdown("### Descargar Reporte")

    if st.button("Generar reporte Excel"):
        with st.spinner("Generando reporte..."):
            with tempfile.TemporaryDirectory() as tmp:
                g1_path = os.path.join(tmp, "g1.png")
                g2_path = os.path.join(tmp, "g2.png")

                fig1, ax1 = plt.subplots(figsize=(10, 5))
                colores = ["#c0392b" if f < 0 else "#1a7abf" for f in flujos]
                ax1.bar(df["Periodo"], df["Flujo"], color=colores, edgecolor="white", width=0.6)
                ax1.axhline(0, color="black", linewidth=0.8)
                ax1.set_title("Flujos de Caja por Periodo", fontsize=14, fontweight="bold")
                ax1.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x:,.0f}"))
                ax1.grid(axis="y", linestyle="--", alpha=0.5)
                fig1.tight_layout()
                fig1.savefig(g1_path, dpi=150)
                plt.close(fig1)

                fig2, ax2 = plt.subplots(figsize=(10, 5))
                ax2.plot(df["Periodo"], flujo_acum, marker="o", color="#1a7abf", linewidth=2.5)
                ax2.axhline(0, color="#c0392b", linewidth=1.2, linestyle="--")
                ax2.fill_between(df["Periodo"], flujo_acum, 0,
                                 where=[f >= 0 for f in flujo_acum], alpha=0.15, color="#1a7abf")
                ax2.fill_between(df["Periodo"], flujo_acum, 0,
                                 where=[f < 0 for f in flujo_acum], alpha=0.15, color="#c0392b")
                ax2.set_title("Flujo de Caja Acumulado", fontsize=14, fontweight="bold")
                ax2.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x:,.0f}"))
                ax2.grid(linestyle="--", alpha=0.5)
                fig2.tight_layout()
                fig2.savefig(g2_path, dpi=150)
                plt.close(fig2)

                archivo.seek(0)
                wb = load_workbook(archivo)
                ws = wb.create_sheet("Reporte", 0)

                azul_oscuro = PatternFill("solid", fgColor="1F4E79")
                azul_claro  = PatternFill("solid", fgColor="D6E4F0")
                verde       = PatternFill("solid", fgColor="1E8449")
                rojo_fill   = PatternFill("solid", fgColor="C0392B")
                blanco_font = Font(color="FFFFFF", bold=True, size=12)
                titulo_font = Font(bold=True, size=16, color="1F4E79")
                bold        = Font(bold=True)
                borde = Border(
                    left=Side(style="thin"), right=Side(style="thin"),
                    top=Side(style="thin"),  bottom=Side(style="thin")
                )

                ws.column_dimensions["B"].width = 30
                ws.column_dimensions["C"].width = 20

                ws.merge_cells("B1:C1")
                ws["B1"] = "REPORTE DE ANALISIS FINANCIERO"
                ws["B1"].font      = titulo_font
                ws["B1"].alignment = Alignment(horizontal="center")
                ws["B2"] = f"Tasa de descuento: {tasa*100:.0f}%"
                ws["B2"].font = Font(italic=True, color="555555")

                indicadores = [
                    ("INDICADORES CLAVE", "", azul_oscuro, blanco_font),
                    ("VPN", f"${vpn:,.2f}", azul_claro, bold),
                    ("TIR", f"{tir*100:.2f}%", azul_claro, bold),
                    ("Periodo de Recuperacion", f"Año {payback}" if payback else "No recupera", azul_claro, bold),
                    ("Inversion Inicial", f"${abs(flujos[0]):,.2f}", azul_claro, bold),
                    ("Flujo Acumulado Final", f"${flujo_acum[-1]:,.2f}",
                     verde if flujo_acum[-1] >= 0 else rojo_fill,
                     Font(color="FFFFFF", bold=True)),
                ]

                fila = 4
                for label, valor, fill, font in indicadores:
                    ws[f"B{fila}"] = label
                    ws[f"C{fila}"] = valor
                    for col in ("B", "C"):
                        ws[f"{col}{fila}"].fill      = fill
                        ws[f"{col}{fila}"].font      = font
                        ws[f"{col}{fila}"].border    = borde
                        ws[f"{col}{fila}"].alignment = Alignment(horizontal="center" if col == "C" else "left")
                    ws.row_dimensions[fila].height = 22
                    fila += 1

                img1 = XLImage(g1_path)
                img2 = XLImage(g2_path)
                img1.anchor = "E2"
                img2.anchor = "E22"
                ws.add_image(img1)
                ws.add_image(img2)

                output = io.BytesIO()
                wb.save(output)
                output.seek(0)

        st.download_button(
            label="Descargar reporte_financiero.xlsx",
            data=output,
            file_name="reporte_financiero.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

else:
    st.info("Sube un archivo Excel para comenzar. Puedes usar el archivo 'flujos_ejemplo.xlsx' que ya tienes.")

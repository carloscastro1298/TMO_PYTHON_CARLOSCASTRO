from __future__ import annotations

import os
import smtplib
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from bpo_decision_making import analyze_cases, build_email_html

st.set_page_config(
    page_title="BPO Decision Making & TMO",
    page_icon="📊",
    layout="wide",
)


def dataframe_to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Reporte") -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return buffer.getvalue()


def send_email_smtp(
    smtp_host: str,
    smtp_port: int,
    sender: str,
    password: str,
    recipient: str,
    subject: str,
    body_text: str,
    body_html: str | None = None,
    attachments: list[tuple[str, bytes]] | None = None,
) -> None:
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = recipient
    msg.set_content(body_text)

    if body_html:
        msg.add_alternative(body_html, subtype="html")

    for filename, content in attachments or []:
        msg.add_attachment(
            content,
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=filename,
        )

    with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
        server.starttls()
        server.login(sender, password.replace(" ", ""))
        server.send_message(msg)


@st.cache_data(show_spinner="Clasificando casos y evaluando TMO...")
def run_analysis(df_in: pd.DataFrame, api_key: str | None) -> pd.DataFrame:
    return analyze_cases(df_in.copy(), api_key)


st.title("📊 BPO Decision Making & TMO — Dashboard")
st.caption("Vistas operativas de clasificación, tiempos de resolución (TMO), alertas y envío de reportes por correo.")

# --- BARRA LATERAL: DATOS, IA Y CORREO ---
with st.sidebar:
    st.header("1. Datos de Entrada")
    default_excel = Path("BPO_Decision_Making_Expanded.xlsx")
    uploaded_file = st.file_uploader("Sube tu archivo Excel (.xlsx)", type=["xlsx"])

    use_gemini = st.toggle(
        "Generar análisis con Gemini",
        value=bool(os.getenv("GEMINI_API_KEY")),
        help="Requiere GEMINI_API_KEY configurada en el entorno o ingresada abajo.",
    )
    gemini_key_input = st.text_input(
        "GEMINI_API_KEY (opcional)",
        value=os.getenv("GEMINI_API_KEY", ""),
        type="password",
    )

    st.divider()
    st.header("2. Configuración de Correo (SMTP)")
    smtp_host = st.text_input("Servidor SMTP", value=os.getenv("SMTP_HOST", "smtp.gmail.com"))
    smtp_port = st.number_input("Puerto", value=int(os.getenv("SMTP_PORT", "587")), step=1)
    sender_email = st.text_input(
        "Correo remitente",
        value=os.getenv("SMTP_USER", ""),
        placeholder="tu_correo@gmail.com",
    )
    sender_password = st.text_input(
        "Contraseña de aplicación",
        value=os.getenv("SMTP_PASSWORD", ""),
        type="password",
        help="Usa una Contraseña de Aplicación de Gmail (16 caracteres).",
    )
    recipient_email = st.text_input(
        "Correo destinatario",
        value=os.getenv("BPO_EMAIL_TO", "cdetomartinez1209@gmail.com"),
    )

    tipo_envio = st.radio(
        "Formato de envío:",
        ["HTML + Excel adjuntos", "Solo resumen HTML", "Solo Excel adjuntos"],
    )
    alcance_envio = st.selectbox(
        "¿Qué enviar?",
        ["Todos (Críticos y No Críticos)", "Solo Casos Críticos", "Solo Casos No Críticos"],
    )
    btn_send = st.button("✉️ Enviar por Correo", type="primary", use_container_width=True)

# --- CARGA Y PROCESAMIENTO ---
source_df: pd.DataFrame | None = None
if uploaded_file is not None:
    xls = pd.ExcelFile(uploaded_file)
    sheet_choice = st.selectbox("Hoja del Excel:", xls.sheet_names, index=0)
    source_df = pd.read_excel(uploaded_file, sheet_name=sheet_choice)
elif default_excel.exists():
    source_df = pd.read_excel(default_excel, sheet_name="BPO_Cases")
else:
    st.warning("Sube un archivo Excel para comenzar o coloca `BPO_Decision_Making_Expanded.xlsx` en la carpeta.")
    st.stop()

required_cols = {"Decision", "Result"}
if not required_cols.issubset(source_df.columns):
    st.error(f"Faltan columnas obligatorias en el Excel: {', '.join(sorted(required_cols - set(source_df.columns)))}")
    st.stop()

api_key_to_use = gemini_key_input.strip() if use_gemini and gemini_key_input.strip() else None

results = run_analysis(source_df, api_key_to_use)

critical_df = results[results["Criticality"] == "Critical"].copy()
non_critical_df = results[results["Criticality"] == "Non-Critical"].copy()
complete_bytes = dataframe_to_excel_bytes(results, "BPO_Complete_Analysis")
critical_bytes = dataframe_to_excel_bytes(critical_df, "Critical_Cases_Report")
non_critical_bytes = dataframe_to_excel_bytes(non_critical_df, "Non_Critical_Cases_Report")

# --- KPIS PRINCIPALES ---
tmo_promedio = results["Resolution_Time_Minutes"].dropna().mean()
tmo_text = f"{tmo_promedio:.1f} min" if pd.notna(tmo_promedio) else "N/A"
efectivos_pct = (results["Decision_Quality"] == "Effective").mean() * 100 if len(results) else 0.0

c1, c2, c3, c4 = st.columns(4)
c1.metric("Casos Procesados", len(results))
c2.metric("Casos Críticos", len(critical_df), delta=f"{len(non_critical_df)} no críticos", delta_color="off")
c3.metric("TMO Promedio", tmo_text)
c4.metric("Efectividad (Effective)", f"{efectivos_pct:.1f}%")

st.divider()

# --- VISTAS (PESTAÑAS) ---
vista_resumen, vista_criticos, vista_datos = st.tabs([
    "📈 Vista General y Gráficos",
    "🚨 Vista Críticos y Alertas TMO",
    "📋 Vista de Tablas y Descarga Excel",
])

with vista_resumen:
    col_left, col_right = st.columns(2)
    with col_left:
        st.subheader("Tiempo de Resolución por Agente (min)")
        if "Employee_Name" in results.columns:
            chart_tmo = results.groupby("Employee_Name")["Resolution_Time_Minutes"].mean().dropna()
            st.bar_chart(chart_tmo)
        else:
            st.bar_chart(results["Resolution_Time_Minutes"].dropna())

    with col_right:
        st.subheader("Distribución por Criticidad y TMO_Status")
        st.write("**Por Criticidad:**")
        st.bar_chart(results["Criticality"].value_counts())
        st.write("**Por Estado de TMO:**")
        st.bar_chart(results["TMO_Status"].value_counts())

with vista_criticos:
    st.subheader("Casos Críticos (`Risk_Level == High`)")
    if critical_df.empty:
        st.info("No hay casos críticos en este conjunto de datos.")
    else:
        st.dataframe(critical_df, use_container_width=True)

    st.subheader("Casos con Alerta de TMO (`Alert_Required == True`, > 30 min)")
    alert_df = results[results["Alert_Required"] == True]
    if alert_df.empty:
        st.info("Ningún caso supera los 30 minutos.")
    else:
        st.dataframe(alert_df, use_container_width=True)

with vista_datos:
    filtro_crit = st.selectbox("Filtrar vista:", ["Todos", "Critical", "Non-Critical"])
    df_view = results if filtro_crit == "Todos" else results[results["Criticality"] == filtro_crit]
    st.dataframe(df_view, use_container_width=True)

    d1, d2, d3 = st.columns(3)
    d1.download_button("⬇️ BPO_Complete_Analysis.xlsx", complete_bytes, "BPO_Complete_Analysis.xlsx")
    d2.download_button("⬇️ Critical_Cases_Report.xlsx", critical_bytes, "Critical_Cases_Report.xlsx")
    d3.download_button("⬇️ Non_Critical_Cases_Report.xlsx", non_critical_bytes, "Non_Critical_Cases_Report.xlsx")

# --- LÓGICA DE ENVÍO POR CORREO ---
if btn_send:
    if not all((sender_email.strip(), sender_password.strip(), recipient_email.strip())):
        st.sidebar.error("Completa remitente, contraseña de aplicación y destinatario.")
    else:
        try:
            with st.spinner("Enviando reporte por correo..."):
                incluir_html = tipo_envio in ("HTML + Excel adjuntos", "Solo resumen HTML")
                incluir_adjuntos = tipo_envio in ("HTML + Excel adjuntos", "Solo Excel adjuntos")

                if alcance_envio == "Solo Casos Críticos":
                    target_df = critical_df
                    subject = "ALERTA - Reporte de casos criticos BPO"
                    html_body = build_email_html(critical_df, "Critical Cases Report", True) if not critical_df.empty else None
                    adjuntos = [("Critical_Cases_Report.xlsx", critical_bytes)] if incluir_adjuntos else []
                elif alcance_envio == "Solo Casos No Críticos":
                    target_df = non_critical_df
                    subject = "Reporte de casos no criticos BPO"
                    html_body = build_email_html(non_critical_df, "Non-Critical Cases Report", False) if not non_critical_df.empty else None
                    adjuntos = [("Non_Critical_Cases_Report.xlsx", non_critical_bytes)] if incluir_adjuntos else []
                else:
                    target_df = results
                    subject = "Informe general de resultados - BPO Decision Making"
                    partes_html = []
                    if not critical_df.empty:
                        partes_html.append(build_email_html(critical_df, "Critical Cases Report", True))
                    if not non_critical_df.empty:
                        partes_html.append(build_email_html(non_critical_df, "Non-Critical Cases Report", False))
                    html_body = "".join(partes_html) if partes_html else None
                    adjuntos = (
                        [
                            ("Critical_Cases_Report.xlsx", critical_bytes),
                            ("Non_Critical_Cases_Report.xlsx", non_critical_bytes),
                            ("BPO_Complete_Analysis.xlsx", complete_bytes),
                        ]
                        if incluir_adjuntos
                        else []
                    )

                texto_plano = (
                    f"Reporte generado por BPO Decision Making.\n"
                    f"Casos en selección: {len(target_df)}\n"
                    f"TMO promedio general: {tmo_text}\n"
                )

                send_email_smtp(
                    smtp_host=smtp_host.strip(),
                    smtp_port=int(smtp_port),
                    sender=sender_email.strip(),
                    password=sender_password,
                    recipient=recipient_email.strip(),
                    subject=subject,
                    body_text=texto_plano,
                    body_html=html_body if incluir_html else None,
                    attachments=adjuntos,
                )
            st.sidebar.success(f"Correo enviado a {recipient_email}")
        except Exception as exc:
            st.sidebar.error(f"Error al enviar correo: {exc}")
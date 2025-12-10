import streamlit as st
import fitz  # PyMuPDF
import pandas as pd
import re
import io

st.set_page_config(page_title="PDF → Excel Extractor", layout="centered")
st.title("📄➡📊 Trích xuất dữ liệu từ NHIỀU PDF ra Excel (MANGO / ZARA / …)")

uploaded_files = st.file_uploader("Tải lên nhiều file PDF", type=["pdf"], accept_multiple_files=True)

# Regex tìm dữ liệu
re_factura = re.compile(r"N[ÚU]MERO FACTURA[: ]+\s*([A-Z0-9 ]+)")
re_total = re.compile(r"TOTAL FACTURA\s+([\d\.,]+)")
re_pedido = re.compile(r"PEDIDO NR[: ]+\s*([A-Z0-9]+)")
re_fecha_pedido = re.compile(r"FECHA PEDIDO[: ]+\s*([\d/\.]+)")

def extract_text(pdf_bytes):
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    full_text = ""
    for page in doc:
        full_text += page.get_text()
    return full_text

def extract_brand(text):
    if "MANGO" in text:
        return "MANGO"
    if "ZARA" in text:
        return "ZARA"
    return "UNKNOWN"

if uploaded_files:
    data = []

    for file in uploaded_files:
        pdf_bytes = file.read()
        text = extract_text(pdf_bytes)

        brand = extract_brand(text)

        factura = re_factura.search(text)
        total = re_total.search(text)
        pedido = re_pedido.search(text)
        fecha = re_fecha_pedido.search(text)

        row = {
            "Hãng": brand,
            "PEDIDO NR": pedido.group(1) if pedido else "",
            "FECHA PEDIDO": fecha.group(1) if fecha else "",
            "NÚMERO FACTURA": factura.group(1).strip() if factura else "",
            "TOTAL FACTURA": total.group(1).replace(",", ".") if total else ""
        }

        data.append(row)

    df = pd.DataFrame(data)

    st.subheader("📊 Dữ liệu trích xuất:")
    st.dataframe(df)

    # Xuất Excel
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="DATA")

    st.download_button(
        "⬇ Tải Excel",
        data=output.getvalue(),
        file_name="ket_qua_trich_xuat.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

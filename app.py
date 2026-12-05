import subprocess
from datetime import date
import streamlit as st

from make_residential_quotation import (
    DEFAULT_WP,
    INVERTER_SIZES,
    build,
    inverter_for,
    num,
)

st.set_page_config(page_title="Zyreon Solar Quotation", page_icon="☀️", layout="centered")
st.title("☀️ Zyreon Quotation Generator")

# --- Client Details ---
client = st.text_input("Client Name", placeholder="e.g. Rajesh Patel")
col1, col2 = st.columns(2)
with col1:
    address = st.text_input("Address", value="Surat")
with col2:
    q_date = st.date_input("Date", value=date.today(), format="DD/MM/YYYY")

# --- System Sizing ---
st.subheader("System Details")
col3, col4 = st.columns(2)
with col3:
    make = st.text_input("Panel Company", value="Avaada")
with col4:
    panel_wp = st.number_input("Panel Rating (Wp)", min_value=100, max_value=1000, value=DEFAULT_WP, step=5)

col5, col6 = st.columns(2)
with col5:
    panels = st.number_input("Number of Panels", min_value=1, max_value=500, value=14, step=1)

kw = panels * panel_wp / 1000
with col6:
    st.metric("System Size", f"{num(kw, 2)} kWp")

auto_tech_idx = 0 if panel_wp < 600 else 1
tech = st.selectbox("Panel Type", ["MONO", "TOPCON"], index=auto_tech_idx)

auto_inv = inverter_for(kw)
inv_options = sorted(set(INVERTER_SIZES + [auto_inv]))
inv = st.selectbox("Inverter Size (kW)", inv_options, index=inv_options.index(auto_inv))

cable_choice = st.radio("AC & DC Cable Brand", ["Havells", "Polycab", "Both"], index=2, horizontal=True)
cable_map = {
    "Havells": "HAVELLS",
    "Polycab": "POLYCAB",
    "Both": "HAVELLS Or POLYCAB",
}
cable_make = cable_map[cable_choice]

# --- Pricing & Subsidy ---
st.subheader("Pricing & Subsidy")
col7, col8 = st.columns(2)
with col7:
    total_price = st.number_input("Final Project Price (₹ incl. GST)", min_value=1000, value=120000, step=1000)
with col8:
    calc_rate = total_price / (panels * panel_wp)
    st.metric("Calculated Rate / Wp", f"₹ {calc_rate:.2f}")

tariff = st.number_input("Electricity Cost (₹/unit)", min_value=1.0, value=8.5, step=0.5)

mode_label = st.radio("Meter Type", ["Common Meter", "Individual Meter"], horizontal=True)
mode = "individual" if mode_label == "Individual Meter" else "common"

category = None
if kw <= 2.18:
    cat_label = st.radio("Client Category (Gujarat State Subsidy)", ["General / OBC", "SC / ST"], horizontal=True)
    category = "general" if cat_label == "General / OBC" else "scst"

# --- Generate ---
if st.button("Generate Quotation", type="primary", use_container_width=True):
    if not client.strip():
        st.error("Please enter a Client Name.")
    else:
        date_str = q_date.strftime("%d/%m/%y")
        out_docx, summary, left = build(
            client=client.strip(),
            address=address.strip() or "Surat",
            date_str=date_str,
            panels=int(panels),
            panel_wp=int(panel_wp),
            make=make.strip() or "Avaada",
            tariff=float(tariff),
            mode=mode,
            inverter=int(inv),
            tech=tech,
            category=category,
            total_price=float(total_price),
            cable_make=cable_make,
        )

        st.success(summary)
        if left:
            st.warning(f"Old template values still present: {left}")

        # Convert DOCX to PDF using LibreOffice on the server
        out_pdf = out_docx.with_suffix(".pdf")
        pdf_ready = False
        try:
            subprocess.run(
                ["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out_docx.parent), str(out_docx)],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
            pdf_ready = out_pdf.exists()
        except Exception:
            pdf_ready = False

        dl1, dl2 = st.columns(2)
        with dl1:
            if pdf_ready:
                st.download_button(
                    "📄 Download PDF",
                    data=out_pdf.read_bytes(),
                    file_name=out_pdf.name,
                    mime="application/pdf",
                    use_container_width=True,
                )
            else:
                st.info("PDF conversion unavailable locally; works automatically on Streamlit Cloud.")
        with dl2:
            st.download_button(
                "📝 Download Word (.docx)",
                data=out_docx.read_bytes(),
                file_name=out_docx.name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
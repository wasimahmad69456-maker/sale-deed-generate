
import streamlit as st
from pathlib import Path


css_path = Path(__file__).parent / "style.css"

if css_path.exists():
    st.markdown(
        f"<style>{css_path.read_text(encoding='utf-8')}</style>",
        unsafe_allow_html=True
    )
else:
    st.error("style.css file nahi mili. Dono files same folder mein rakhein.")

st.set_page_config(
    page_title="Sale Deed Generator",
    page_icon="📄",
    layout="centered"
)


import streamlit as st
from docxtpl import DocxTemplate
from pathlib import Path
import tempfile
import os
from docx2pdf import convert
import tempfile
import os
st.set_page_config(
    page_title="Sale Deed Generator",
    page_icon="📄"
)

st.title("Automatic Sale Deed Generator")

template_path = Path(__file__).parent / "SaleDeed_Template.docx.docx"

if not template_path.exists():
    st.error("SaleDeed_Template.docx file project folder mein nahi mili.")
    st.stop()

with st.form("sale_deed_form_2"):
    st.subheader("विक्रेता (Seller)")
    seller_name = st.text_input("विक्रेता का नाम")
    seller_father = st.text_input("विक्रेता पिता / पति का नाम")
    seller_address = st.text_area("विक्रेता का पता")

    st.subheader("क्रेता (Buyer)")
    buyer_name = st.text_input("क्रेता का नाम")
    buyer_father = st.text_input("क्रेता के पिता/ पति का नाम")
    buyer_address = st.text_area("क्रेता का पता")

    st.subheader("जमीन का विवरण")
    sale_amount = st.text_input("बिक्री राशि")
    mouza  = st.text_input("मौजा No")
    khata_number = st.text_input("खाता नंबर")
    plot_number = st.text_input("प्लॉट नंबर")
    area = st.text_input("रकबा")
    north = st.text_input("उत्तर")
    south = st.text_input("दक्षिण")
    east = st.text_input("पूरब")
    west = st.text_input("पश्चिम")
    st.subheader("जमीन और दस्तावेज़ की जानकारी")

    mouza = st.text_input("मौजा (Mouza)")
    old_khata_no = st.text_input("पुराना खाता नंबर")
    old_plot_no = st.text_input("पुराना प्लॉट नंबर")
    total_sale_area = st.text_input("कुल बिक्री रकबा")
    volume_no = st.text_input("वॉल्यूम नंबर")
    page_no = st.text_input("पृष्ठ संख्या (Page No.)")
    deed_date = st.text_input("दस्तावेज़ की तारीख")
    token_no = st.text_input("टोकन नंबर")
    submitted = st.form_submit_button("Document Taiyar Karein")

if submitted:
    context = {
        "seller_name": seller_name,
        "seller_father": seller_father,
        "seller_address": seller_address,
        "buyer_name": buyer_name,
        "buyer_name": buyer_name,
        "buyer_father": buyer_father,
        "buyer_father": buyer_father,
        "buyer_address": buyer_address,
        "sale_amount": sale_amount,
        "mouza": mouza,
        "khata_number": khata_number,
        "plot_number": plot_number,
        "area": area,
        "north": north,
        "south": south,
        "east": east,
        "west": west,
         "mouza": mouza,
         "old_khata_no": old_khata_no,
         "old_plot_no": old_plot_no,
         "total_sale_area": total_sale_area,
         "volume_no": volume_no,
         "page_no": page_no,
         "deed_date": deed_date,
         "token_no": token_no, 
    }
    try:
        doc = DocxTemplate(str(template_path))
        doc.render(context)
        
    
        output_path = Path(tempfile.gettempdir()) / "SaleDeed_Generated.docx"
        doc.save(str(output_path))

        st.success("Word document taiyar hai!")

        with open(output_path, "rb") as file:
            st.download_button(
                "Download Word (.docx)",
                data=file.read(),
                file_name="SaleDeed_Generated.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
    except Exception as e:
            st.error(f"Error: {e}")
        # PDF download button
    if st.button("📄 PDF Banayein"):
        try:
            pdf_path = os.path.splitext(output_path)[0] + ".pdf"
            convert(output_path, pdf_path)

            with open(pdf_path, "rb") as pdf_file:
                st.download_button(
                    label="⬇️ Download Sale Deed PDF",
                    data=pdf_file.read(),
                    file_name=os.path.basename(pdf_path),
                    mime="application/pdf"
                )

        except Exception as e:
            st.error(f"PDF banane mein error: {e}")
            st.info(
                "PDF banane ke liye agla step configure karna hoga. "
                "Pehle Word download karke formatting check karein."
            )

    
import streamlit as st

st.markdown("""
    <style>
    /* Saare text input aur text area boxes ke liye Kruti Dev font */
    input[type="text"], textarea {
        font-family: 'Kruti Dev 010', sans-serif !important;
        font-size: 20px !important;
    }
    </style>
""", unsafe_allow_html=True)

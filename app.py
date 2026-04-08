import streamlit as st
import pandas as pd
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Inches
import datetime
import openai
import os

# --- 1. SETUP ---
# --- 1. SETUP ---
# This line tells the app to look for your key in the Streamlit Cloud dashboard
openai.api_key = st.secrets["OPENAI_API_KEY"]

CSV_FILE = 'products.csv'
TEMPLATE_FILE = 'template.docx'
IMAGE_FOLDER = 'images'

st.set_page_config(page_title="Accurex Quotation Agent", layout="centered")
st.title("📄 Accurex Quotation Agent")

# --- 2. LOAD DATA ---
try:
    df = pd.read_csv(CSV_FILE)
    df.columns = df.columns.str.strip() # Cleans column headers 
except Exception as e:
    st.error(f"Error loading CSV: {e}")
    st.stop()

# --- 3. THE USER INTERFACE ---
with st.form("quote_form"):
    col1, col2 = st.columns(2)
    with col1:
        customer_name = st.text_input("Customer/Hospital Name") # Fills {{ customer_name }} [cite: 2]
        salesperson_name = st.text_input("Sales Person Name")   # Fills {{ salesperson_name }} [cite: 2]
    with col2:
        date_val = st.date_input("Quotation Date", datetime.date.today()) # Fills {{ Date }} [cite: 2]
        sales_desig = st.text_input("Designation", value="Sales Manager") # Fills {{ salesperson_designation }} [cite: 2]
        sales_num = st.text_input("Contact Number") # Fills {{ salesperson_number }} [cite: 2]

    st.markdown("---")
    selected_product = st.selectbox("Select Product", df['Product Name'].tolist())
    
    col3, col4 = st.columns(2)
    with col3:
        quantity = st.number_input("Quantity", min_value=1, value=1) # Fills {{ qty }} [cite: 2]
    with col4:
        p_row = df[df['Product Name'] == selected_product].iloc[0]
        # Using 'HSN' as per your update 
        hsn_code = st.text_input("HSN Code", value=str(p_row.get('HSN', '')))

    # Terms and Conditions field 
    terms_val = "1. Delivery: Within 30 days\n2. Payment: 100% Advance\n3. Warranty: 1 Year"
    terms_and_conditions = st.text_area("Terms & Conditions", value=terms_val)

    submitted = st.form_submit_button("Generate Professional Quotation")

# --- 4. GENERATION LOGIC ---
if submitted:
    if not customer_name or not salesperson_name:
        st.warning("Please fill in the required names!")
    else:
        with st.spinner("Creating your quotation..."):
            try:
                doc = DocxTemplate(TEMPLATE_FILE)
                
                # --- HANDLE IMAGE FROM COLUMN D  ---
                image_filename = str(p_row.get('Image_File', '')).strip()
                img_path = os.path.join(IMAGE_FOLDER, image_filename)

                product_img_obj = None
                if image_filename and os.path.exists(img_path):
                    # Fills {{ product_image }} [cite: 2]
                    product_img_obj = InlineImage(doc, img_path, width=Inches(2.5))
                else:
                    st.sidebar.warning(f"Note: Image '{image_filename}' not found in /images folder.")

                # --- PREPARE DATA FOR WORD [cite: 2] ---
                context = {
                    'customer_name': customer_name,           
                    'product_name': selected_product,         
                    'Date': date_val.strftime("%d-%m-%Y"),    
                    'qty': quantity,                          
                    'hsn': hsn_code,                          
                    'price': p_row.get('Price', 0),           
                    'gst_percent': p_row.get('GST', 0),       
                    'salesperson_name': salesperson_name,     
                    'salesperson_designation': sales_desig,   
                    'salesperson_number': sales_num,          
                    'product_image': product_img_obj,         
                    'terms_and_conditions': terms_and_conditions,
                    'foc_details': 'N/A'                      
                }
                
                doc.render(context)
                output = f"Quotation_{customer_name.replace(' ', '_')}.docx"
                doc.save(output)
                
                st.success("✅ Success! Your quotation is ready.")
                with open(output, "rb") as f:
                    st.download_button("📥 Download Quotation", f, file_name=output)

            except Exception as e:
                st.error(f"Something went wrong: {e}")
import streamlit as st
import pytesseract
from pdf2image import convert_from_bytes
import re
import pandas as pd
from io import BytesIO
from PIL import Image

st.title("OCR to Excel Generator")
st.write("Upload module files (PDF, PNG, JPG) to extract data and download an Excel file.")

uploaded_files = st.file_uploader("Upload files", accept_multiple_files=True, type=['pdf', 'png', 'jpg', 'jpeg'])

def extract_data(text):
    data = {}

    m = re.search(r'ragione sociale[^\n\|]*[\|\]]?\s*([^\n]+)', text, re.IGNORECASE)
    data['ragione sociale'] = m.group(1).strip() if m else ''

    m = re.search(r'partita\s*i?va[^\n\|\]]*[\|\]]?\s*([A-Z0-9]+)', text, re.IGNORECASE)
    data['partita iva'] = m.group(1).strip() if m else ''

    m = re.search(r'codice fiscale[^\n\|\]]*[\|\]]?\s*([A-Z0-9]+)', text, re.IGNORECASE)
    if not m:
        m = re.search(r'codice fiscale[^\n\|\]]*[\|\]]?\s*([A-Z0-9]{16})', text.replace(' ', ''), re.IGNORECASE)
    data['Codice fiscale'] = m.group(1).strip() if m else ''

    m = re.search(r'indirizzo[^\n\|\]]*[\|\]]?\s*([^\n]+)', text, re.IGNORECASE)
    data['indirizzo'] = m.group(1).strip() if m else ''

    m = re.search(r'prov\.?\s*[\|\]]?\s*([A-Z]{2})', text, re.IGNORECASE)
    if not m:
        m = re.search(r'prov[^\n\|\]]*[\|\]]?\s*([A-Z]{2})', text, re.IGNORECASE)
    data['prov.'] = m.group(1).strip() if m else ''

    m = re.search(r'citt[aà][^\n\|\]]*[\|\]]?\s*([^\n]+?)(?=\s+prov)', text, re.IGNORECASE)
    data['con sede in città'] = m.group(1).strip().replace('[', '').replace(']', '') if m else ''

    m = re.search(r'cap\s*[\|\]]?\s*([0-9]{5}|[A-Z0-9]{5})', text, re.IGNORECASE)
    data['cap'] = m.group(1).strip() if m else ''

    m = re.search(r'Univoco[^\n\|\]]*[\|\]]?\s*([A-Z0-9]{6,7})', text, re.IGNORECASE)
    data['Cod. Univoco Fatt (SDI)'] = m.group(1).strip() if m else ''

    m = re.search(r'pe[ce][^\n\|\]]*[\|\]]?\s*([^\n]+)', text, re.IGNORECASE)
    data['pec'] = m.group(1).strip() if m else ''

    return data

def extract_products(text):
    products = []
    lines = text.split('\n')
    for i, line in enumerate(lines):
        if 'validità' in line.lower() or 'firma' in line.lower() or 'rinnovo' in line.lower() or 'token' in line.lower() or 'smart card' in line.lower():
            name_match = re.search(r'^(.*?)(?:\s*(?:Importo cad|\+|\||36,00|25,00|16,00|19,52|31,72|43,92|18,30|12,20))', line)
            name = name_match.group(1).strip() if name_match else line.split('|')[0].split('Importo')[0].strip()
            if not name or len(name) < 5: continue

            name = re.sub(r'^[\W_]+', '', name).strip()

            q_match = re.search(r'[Nn]\.?\s*([0-9xX]+)', line)
            quantity = ''
            if q_match:
                quantity = q_match.group(1).strip()
            elif 'x' in line.lower()[-5:] or '1' in line[-5:]:
                 if 'x' in line.lower()[-5:]: quantity = '1'
                 else: quantity = '1'
            else:
                if i + 1 < len(lines):
                    q_match_next = re.search(r'[Nn]\.?\s*([0-9xX]+)', lines[i+1])
                    if q_match_next:
                        quantity = q_match_next.group(1).strip()
                    elif 'x' in lines[i+1].lower()[-5:] or '1' in lines[i+1][-5:]:
                        quantity = '1'

            if quantity.lower() == 'x':
                quantity = '1'

            if quantity:
                products.append({'Purchased Product': name, 'Quantity': quantity})

    return products

if 'processed_data' not in st.session_state:
    st.session_state.processed_data = None
if 'df' not in st.session_state:
    st.session_state.df = None

if st.button("Process Files"):
    if not uploaded_files:
        st.warning("Please upload at least one file.")
    else:
        all_data = []
        with st.spinner("Processing files..."):
            for file in uploaded_files:
                text = ""
                try:
                    if file.type == 'application/pdf':
                        images = convert_from_bytes(file.read())
                        for img in images:
                            text += pytesseract.image_to_string(img, lang='ita') + "\n"
                    else:
                        img = Image.open(file)
                        text = pytesseract.image_to_string(img, lang='ita')
                except Exception as e:
                    st.error(f"Error processing {file.name}: {e}")
                    continue

                extracted_info = extract_data(text)
                products = extract_products(text)

                if not products:
                    extracted_info['Purchased Product'] = ''
                    extracted_info['Quantity'] = ''
                    all_data.append(extracted_info)
                else:
                    for p in products:
                        row = extracted_info.copy()
                        row['Purchased Product'] = p['Purchased Product']
                        row['Quantity'] = p['Quantity']
                        all_data.append(row)

        if all_data:
            df = pd.DataFrame(all_data)

            cols = ['ragione sociale', 'partita iva', 'Codice fiscale', 'indirizzo', 'prov.', 'con sede in città', 'cap', 'Cod. Univoco Fatt (SDI)', 'pec', 'Purchased Product', 'Quantity']
            for col in cols:
                if col not in df.columns:
                    df[col] = ''
            df = df[cols]

            st.session_state.df = df

            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Data')
            st.session_state.processed_data = output.getvalue()

            st.success("Files processed successfully!")
        else:
            st.warning("No data extracted from the uploaded files.")
            st.session_state.processed_data = None
            st.session_state.df = None

if st.session_state.df is not None:
    st.dataframe(st.session_state.df)

if st.session_state.processed_data is not None:
    st.download_button(
        label="Download Excel",
        data=st.session_state.processed_data,
        file_name="extracted_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

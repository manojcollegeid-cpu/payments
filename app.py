import streamlit as st
import pandas as pd
import io
import re

# ==========================================
# 1. PAGE CONFIGURATION
# ==========================================
st.set_page_config(page_title="E-commerce Reconciliation Master", layout="wide")
st.title("🚀 All-in-One E-commerce Reconciliation Tool")

# साइडबार में ऑप्शन
st.sidebar.title("सेटिंग्स")
platform = st.sidebar.selectbox("प्लेटफॉर्म चुनें", ["Flipkart", "Meesho", "Amazon"])
st.sidebar.info(f"आपने **{platform}** चुना है।")

# ==========================================
# 2. HELPER FUNCTIONS (सभी के लिए जरूरी)
# ==========================================

# --- Flipkart Functions ---
def fk_get_digits_only(series):
    s = series.astype(str).str.split('.').str[0] 
    s = s.apply(lambda x: re.sub(r'\D', '', x)) 
    return s

def fk_clean_sku(series):
    s = series.astype(str).str.strip()
    s = s.str.replace('SKU:', '', case=False, regex=False)
    s = s.str.replace('"', '', regex=False)
    s = s.str.replace("'", '', regex=False)
    return s.str.strip()

def fk_find_correct_sheet(uploaded_file, required_col_groups):
    try:
        filename = uploaded_file.name.lower()
        if filename.endswith('.csv'):
            df = pd.read_csv(uploaded_file, header=None, nrows=20)
            header_idx = fk_find_header_row_flexible(df, required_col_groups)
            uploaded_file.seek(0)
            if header_idx is not None: 
                return pd.read_csv(uploaded_file, header=header_idx)
            return pd.read_csv(uploaded_file)
        else:
            xl = pd.ExcelFile(uploaded_file)
            for sheet in xl.sheet_names:
                sheet_lower = sheet.lower()
                if 'help' in sheet_lower or 'summary' in sheet_lower or 'instruction' in sheet_lower:
                    continue
                df_temp = pd.read_excel(xl, sheet_name=sheet, header=None, nrows=20)
                header_idx = fk_find_header_row_flexible(df_temp, required_col_groups)
                if header_idx is not None:
                    return pd.read_excel(xl, sheet_name=sheet, header=header_idx)
            return None 
    except Exception as e:
        return None

def fk_find_header_row_flexible(df_temp, required_col_groups):
    for i, row in df_temp.iterrows():
        row_text = " ".join([str(val).lower() for val in row.values]).replace('_', ' ')
        all_groups_found = True
        for group in required_col_groups:
            group_found = False
            for keyword in group:
                if keyword in row_text:
                    group_found = True
                    break
            if not group_found:
                all_groups_found = False
                break
        if all_groups_found:
            return i
    return None

def fk_get_col_name(df, possible_names):
    for col in df.columns:
        col_clean = str(col).lower().replace('_', ' ').strip()
        for name in possible_names:
            if name in col_clean:
                return col
    return None

# --- Meesho Functions ---
def meesho_clean_currency(x):
    if pd.isna(x): return 0
    x = str(x).replace('₹', '').replace(',', '').replace(' ', '').strip()
    try: return float(x)
    except: return 0

def meesho_clean_id(x):
    if pd.isna(x): return ""
    return str(x).replace('"', '').replace("'", "").replace('OI:', '').strip()

def load_meesho_file(uploaded_file):
    filename = uploaded_file.name.lower()
    df = None
    file_type = "Unknown"
    try:
        if filename.endswith('.xlsx') or filename.endswith('.xls'):
            xls = pd.ExcelFile(uploaded_file)
            for sheet_name in xls.sheet_names:
                if "ads" in sheet_name.lower() or "referral" in sheet_name.lower(): continue
                temp_df = pd.read_excel(xls, sheet_name=sheet_name, header=None, nrows=20, dtype=str)
                header_idx = -1
                for i, row in temp_df.iterrows():
                    row_text = " ".join([str(val).lower() for val in row.values])
                    if 'sub order no' in row_text:
                        header_idx = i
                        break
                if header_idx != -1:
                    uploaded_file.seek(0)
                    df = pd.read_excel(xls, sheet_name=sheet_name, header=header_idx, dtype=str)
                    break
        else:
            content = uploaded_file.getvalue().decode("utf-8", errors="ignore")
            lines = content.splitlines()
            header_idx = -1
            sep = ','
            for i, line in enumerate(lines[:30]):
                line_lower = line.lower()
                if 'sub order no' in line_lower:
                    header_idx = i
                    if '\t' in line: sep = '\t'
                    break
            if header_idx != -1:
                uploaded_file.seek(0)
                df = pd.read_csv(uploaded_file, header=header_idx, sep=sep, dtype=str, on_bad_lines='skip')

        if df is not None:
            df.columns = df.columns.astype(str).str.lower().str.replace('"', '').str.strip()
            if any('settlement amount' in c or 'net amount' in c for c in df.columns):
                file_type = "Payment"
            elif any('sku' in c or 'product name' in c for c in df.columns):
                file_type = "Order"
            return file_type, df
        return "Invalid", None
    except Exception as e:
        return f"Error: {str(e)}", None

# --- Amazon Functions ---
def amz_clean_id(series):
    return series.astype(str).str.replace('-', '').str.replace(' ', '').str.strip()

def amz_clean_amount(series):
    return pd.to_numeric(series.astype(str).str.replace(',', '').str.replace(' ', ''), errors='coerce').fillna(0)

def load_amz_payment_file(uploaded_file):
    content = uploaded_file.getvalue().decode("utf-8", errors="ignore")
    lines = content.splitlines()
    header_idx = 0
    for i, line in enumerate(lines[:30]):
        if 'settlement id' in line.lower() and 'total' in line.lower():
            header_idx = i
            break
    uploaded_file.seek(0)
    df = pd.read_csv(uploaded_file, header=header_idx, low_memory=False)
    df.columns = df.columns.str.lower().str.strip().str.replace('"', '').str.replace("'", "")
    return df

def load_amz_order_file(uploaded_file):
    try:
        return pd.read_csv(uploaded_file, sep='\t', low_memory=False, encoding='ISO-8859-1')
    except:
        return pd.read_csv(uploaded_file, low_memory=False)

# ==========================================
# 3. MAIN APP LOGIC
# ==========================================

# --- FLIPKART SECTION ---
if platform == "Flipkart":
    st.header("🛍️ Flipkart Reconciliation")
    col1, col2 = st.columns(2)
    with col1: order_file = st.file_uploader("Sales File", type=['xlsx', 'csv'], key="fk1")
    with col2: payment_file = st.file_uploader("Settlement File", type=['xlsx', 'csv'], key="fk2")

    if order_file and payment_file:
        st.info("प्रोसेसिंग शुरू...")
        order_keywords = [['order item id', 'sub order no', 'order id'], ['sku', 'fsn']]
        payment_keywords = [['neft', 'settlement', 'net amount', 'utr'], ['order item id', 'order id', 'sub order no']]

        df_orders = fk_find_correct_sheet(order_file, order_keywords)
        df_payments = fk_find_correct_sheet(payment_file, payment_keywords)

        if df_orders is not None and df_payments is not None:
            id_opts = ['order item id', 'sub order no', 'order id']
            sku_opts = ['sku', 'seller sku', 'product sku', 'fsn']
            amt_opts = ['settlement value', 'net amount', 'total amount', 'bank settlement value']

            o_id = fk_get_col_name(df_orders, id_opts)
            o_sku = fk_get_col_name(df_orders, sku_opts)
            p_id = fk_get_col_name(df_payments, id_opts)
            p_amt = fk_get_col_name(df_payments, amt_opts)

            if o_id and o_sku and p_id and p_amt:
                df_orders['Match_ID'] = fk_get_digits_only(df_orders[o_id])
                df_orders['Clean_SKU'] = fk_clean_sku(df_orders[o_sku])
                df_payments['Match_ID'] = fk_get_digits_only(df_payments[p_id])
                
                df_payments[p_amt] = df_payments[p_amt].astype(str).str.replace(',', '', regex=False)
                df_payments[p_amt] = pd.to_numeric(df_payments[p_amt], errors='coerce').fillna(0)

                payment_summary = df_payments.groupby('Match_ID')[p_amt].sum().reset_index()
                merged = pd.merge(df_orders, payment_summary, on='Match_ID', how='left')
                
                final_df = pd.DataFrame()
                final_df['Order Item ID'] = merged[o_id]
                final_df['SKU'] = merged['Clean_SKU']
                final_df['Payment Received'] = merged[p_amt].fillna(0)
                
                st.success(f"✅ Flipkart मैचिंग पूर्ण! {len(final_df)} ऑर्डर्स मिले।")
                st.dataframe(final_df)
                st.download_button("Download Report", final_df.to_csv(index=False).encode('utf-8'), "Flipkart_Report.csv")
            else:
                st.error("❌ जरूरी कॉलम नहीं मिले।")
        else:
            st.error("❌ शीट लोड करने में समस्या।")

# --- MEESHO SECTION ---
elif platform == "Meesho":
    st.header("📦 Meesho Reconciliation")
    col1, col2 = st.columns(2)
    with col1: f1 = st.file_uploader("फाइल 1 (Excel/CSV)", type=["xlsx", "csv"], key="m1")
    with col2: f2 = st.file_uploader("फाइल 2 (Excel/CSV)", type=["xlsx", "csv"], key="m2")

    if f1 and f2:
        t1, d1 = load_meesho_file(f1)
        t2, d2 = load_meesho_file(f2)
        
        st.write(f"**File 1:** {t1}, **File 2:** {t2}")
        df_ord = d1 if t1 == "Order" else (d2 if t2 == "Order" else None)
        df_pay = d1 if t1 == "Payment" else (d2 if t2 == "Payment" else None)

        if df_ord is not None and df_pay is not None:
            oid_o = next((c for c in df_ord.columns if 'sub order no' in c), None)
            sku_o = next((c for c in df_ord.columns if 'sku' in c), None)
            oid_p = next((c for c in df_pay.columns if 'sub order no' in c), None)
            amt_p = next((c for c in df_pay.columns if 'settlement amount' in c or 'net amount' in c), None)

            if oid_o and oid_p and amt_p:
                df_ord['M_ID'] = df_ord[oid_o].apply(meesho_clean_id)
                df_pay['M_ID'] = df_pay[oid_p].apply(meesho_clean_id)
                df_pay['Amt'] = df_pay[amt_p].apply(meesho_clean_currency)
                
                merged = pd.merge(df_ord, df_pay.groupby('M_ID')['Amt'].sum().reset_index(), on='M_ID', how='left')
                
                final = pd.DataFrame()
                final['Sub Order No'] = merged['M_ID']
                final['SKU'] = merged[sku_o].apply(meesho_clean_id) if sku_o else "N/A"
                final['Payment Received'] = merged['Amt'].fillna(0)
                final['Status'] = final['Payment Received'].apply(lambda x: "Paid ✅" if x > 0 else "Negative/Pending ❌")

                st.success("✅ Meesho मैचिंग पूर्ण!")
                st.dataframe(final)
                st.download_button("Download Report", final.to_csv(index=False).encode('utf-8'), "Meesho_Report.csv")
            else:
                st.error("❌ कॉलम नाम नहीं मिले।")
        else:
            st.error("❌ एक ऑर्डर और एक पेमेंट फाइल चाहिए।")

# --- AMAZON SECTION ---
elif platform == "Amazon":
    st.header("🅰️ Amazon Reconciliation")
    col1, col2 = st.columns(2)
    with col1: order_file = st.file_uploader("Order File (.txt/.csv)", type=['txt', 'csv'], key="az1")
    with col2: pay_file = st.file_uploader("Payment File (.csv)", type=['csv'], key="az2")

    if order_file and pay_file:
        try:
            df_ord = load_amz_order_file(order_file)
            df_pay = load_amz_payment_file(pay_file)

            ord_id_col = next((c for c in df_ord.columns if 'amazon-order-id' in c.lower() or 'order-id' in c.lower()), None)
            ord_sku_col = next((c for c in df_ord.columns if 'sku' in c.lower()), None)
            pay_id_col = next((c for c in df_pay.columns if 'order id' in c.lower()), None)
            pay_amt_col = next((c for c in df_pay.columns if 'total' in c.lower() and 'tax' not in c.lower()), None)

            if ord_id_col and pay_id_col and pay_amt_col:
                df_ord['Match_ID'] = amz_clean_id(df_ord[ord_id_col])
                df_pay['Match_ID'] = amz_clean_id(df_pay[pay_id_col])
                df_pay['Clean_Amount'] = amz_clean_amount(df_pay[pay_amt_col])

                pay_summary = df_pay.groupby('Match_ID')['Clean_Amount'].sum().reset_index()
                merged = pd.merge(df_ord, pay_summary, on='Match_ID', how='left')

                final_df = pd.DataFrame()
                final_df['Order ID'] = merged[ord_id_col]
                final_df['SKU'] = merged[ord_sku_col]
                final_df['Payment Received'] = merged['Clean_Amount'].fillna(0)
                final_df['Status'] = final_df['Payment Received'].apply(lambda amt: "Paid ✅" if amt > 1 else ("Return/Negative ❌" if amt < 0 else "Pending ⏳"))

                st.success(f"✅ Amazon मैचिंग पूर्ण! {len(final_df)} ऑर्डर्स।")
                st.dataframe(final_df)
                st.download_button("Download Report", final_df.to_csv(index=False).encode('utf-8'), "Amazon_Report.csv")
            else:
                st.error("❌ कॉलम नहीं मिले।")
        except Exception as e:
            st.error(f"Error: {e}")
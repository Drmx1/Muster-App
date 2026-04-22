import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Muster Roll Generator", layout="wide")
st.title("📋 Master Muster Roll Generator")

uploaded_file = st.file_uploader("Upload your Input Excel file", type=["xlsx"])

if uploaded_file:
    # Sidebar settings for your specific Biplab Construction format
    st.sidebar.header("Data Alignment")
    skip_rows = st.sidebar.number_input("Skip rows to find headers:", min_value=0, value=1)
    
    # Load data
    raw_df = pd.read_excel(uploaded_file, skiprows=skip_rows)
    
    if not raw_df.empty:
        options = raw_df.columns.tolist()
        
        st.write("### 🔍 Select Columns for 'Book 1' Output")
        c1, c2, c3 = st.columns(3)
        with c1:
            name_col = st.selectbox("Worker Name Column:", options)
        with c2:
            esic_no_col = st.selectbox("ESIC ID/Number Column:", options)
        with c3:
            wage_col = st.selectbox("Total Wages Column:", options)
            
        c4, c5 = st.columns(2)
        with c4:
            days_col = st.selectbox("Working Days Column:", options)
        with c5:
            # Pick the column where ESIC (e.g. 154, 111) is already stored
            esic_val_col = st.selectbox("Existing ESIC Amount Column:", options)

        month_days = st.sidebar.number_input("Total Days in Month:", value=31)

        if st.button("🚀 Generate Final Muster Roll"):
            try:
                # Clean and filter
                df = raw_df.dropna(subset=[name_col]).copy()
                df = df[~df[name_col].astype(str).str.contains('TOTAL|B/F|Subtotal', case=False, na=False)]
                
                # Convert to numeric for summation
                df['w_days'] = pd.to_numeric(df[days_col], errors='coerce').fillna(0)
                df['wages'] = pd.to_numeric(df[wage_col], errors='coerce').fillna(0)
                df['esic_amt'] = pd.to_numeric(df[esic_val_col], errors='coerce').fillna(0)

                # Deduplicate: This merges Pradeep Ku Nayak if he appears twice
                final_df = df.groupby([name_col, esic_no_col], as_index=False).agg({
                    'w_days': 'sum',
                    'wages': 'sum',
                    'esic_amt': 'sum'
                })

                # Formatting for Book 1
                final_df['Off Days'] = month_days - final_df['w_days']
                final_df = final_df[[name_col, esic_no_col, 'w_days', 'Off Days', 'wages', 'esic_amt']]
                final_df.columns = ['Name of Workers', 'ESIC No.', 'working Days', 'Off Days', 'Wages', 'ESIC Contribution']

                st.write("### ✅ Consolidated Result")
                st.dataframe(final_df)

                # Excel Export
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                    final_df.to_excel(writer, index=True, index_label="SL", startrow=3, sheet_name='Master')
                    workbook = writer.book
                    ws = writer.sheets['Master']
                    title_fmt = workbook.add_format({'bold': True, 'align': 'center', 'font_size': 14})
                    ws.merge_range('A1:G1', 'BIPLAB CONSTRUCTION', title_fmt)
                    ws.merge_range('A2:G2', 'CONSOLIDATED WAGE REGISTER', title_fmt)
                
                st.download_button("📥 Download Final Excel", data=buffer.getvalue(), file_name="Muster_Roll_Final.xlsx")

            except Exception as e:
                st.error(f"Error: {e}. Check if you selected the right columns.")
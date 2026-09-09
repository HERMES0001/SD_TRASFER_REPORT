import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import date
from num2words import num2words

# -------------------- PAGE CONFIG --------------------
st.set_page_config(page_title="SD TRANSFER REPORT GENERATOR", layout="wide")
st.markdown("<h1 style='color:#800000;text-align:center;'>📊 SD TRANSFER REPORT GENERATOR</h1>", unsafe_allow_html=True)
st.markdown("<hr style='border:1px solid #800000;'>", unsafe_allow_html=True)

# -------------------- FUNCTIONS --------------------
def indian_format(n):
    """Format numbers in Indian comma style."""
    try:
        n = float(n)
        s, *d = str("%.2f" % n).split(".")
        r = ""
        if len(s) > 3:
            r = s[-3:]
            s = s[:-3]
            while len(s) > 2:
                r = s[-2:] + "," + r
                s = s[:-2]
            if s:
                r = s + "," + r
        else:
            r = s
        if d:
            r += "." + d[0]
        return r
    except:
        return n

def calculate_report(df):
    """Perform calculations and format columns."""
    df['NO.OF UNITS IN FIGURES'] = (df['DISTINCTIVE UPTO'] - df['DISTINCTIVE FROM'] + 1).fillna(0).astype(int)
    df['NO.OF UNITS IN WORDS'] = df['NO.OF UNITS IN FIGURES'].apply(lambda x: num2words(x, lang='en_IN').upper() if x > 0 else '')
    df['AMT IN FIGURES'] = df['TRANSFERRED AMOUNT'].apply(indian_format)
    df['AMT IN WORDS'] = df['TRANSFERRED AMOUNT'].apply(lambda x: num2words(int(x), lang='en_IN').upper() if pd.notnull(x) else '')
    df['FACE VALUE'] = ((df['TRANSFERRED AMOUNT'] / df['NO.OF UNITS IN FIGURES']).round(2)).apply(indian_format)

    # Uppercase all string columns
    for col in df.columns:
        if df[col].dtype == object:
            df[col] = df[col].apply(lambda x: str(x).upper() if pd.notnull(x) else '')
    return df

# -------------------- FILE UPLOAD --------------------
st.subheader("Upload Reports")
transfer_file = st.file_uploader("📁 Upload Transfer Report", type=["xlsx", "xls", "csv"])
issue_file = st.file_uploader("📁 Upload Issue Report (Certificate Number & Address)", type=["xlsx", "xls", "csv"])

# -------------------- MAIN LOGIC --------------------
if transfer_file and issue_file:
    try:
        # ----- Load Transfer Report -----
        usecols_transfer = [
            'Buyer Customer Id', 'Scheme Name', 'Transfer Effective date',
            'Distinctive From', 'Distinctive Upto', 'Buyer Name',
            'transferred Amount', 'Seller Id', 'Seller Name',
            'Seller Certificate Number', 'New Certificate Number'
        ]

        if transfer_file.name.endswith(('.xlsx', '.xls')):
            df_transfer = pd.read_excel(transfer_file, usecols=usecols_transfer, dtype=str)
        else:
            df_transfer = pd.read_csv(transfer_file, usecols=usecols_transfer, dtype=str)

        df_transfer.columns = df_transfer.columns.str.strip().str.upper()
        df_transfer['DISTINCTIVE FROM'] = pd.to_numeric(df_transfer['DISTINCTIVE FROM'], errors='coerce')
        df_transfer['DISTINCTIVE UPTO'] = pd.to_numeric(df_transfer['DISTINCTIVE UPTO'], errors='coerce')
        df_transfer['TRANSFERRED AMOUNT'] = pd.to_numeric(df_transfer['TRANSFERRED AMOUNT'], errors='coerce')
        df_transfer['TRANSFER EFFECTIVE DATE'] = pd.to_datetime(df_transfer['TRANSFER EFFECTIVE DATE'], errors='coerce').dt.strftime('%d/%m/%Y')

        # ----- Load Issue Report -----
        usecols_issue = ['Certificate Number', 'Address']
        if issue_file.name.endswith(('.xlsx', '.xls')):
            df_issue = pd.read_excel(issue_file, usecols=usecols_issue, dtype=str)
        else:
            df_issue = pd.read_csv(issue_file, usecols=usecols_issue, dtype=str)

        df_issue.columns = df_issue.columns.str.strip().str.upper()
        df_issue = df_issue.drop_duplicates(subset=['CERTIFICATE NUMBER']).reset_index(drop=True)

        # ----- Merge on New Certificate Number -----
        df_final = df_transfer.merge(
            df_issue,
            left_on='NEW CERTIFICATE NUMBER',
            right_on='CERTIFICATE NUMBER',
            how='left'
        )

        df_final.drop(columns=['CERTIFICATE NUMBER'], inplace=True)
        df_final = df_final.drop_duplicates(subset=['NEW CERTIFICATE NUMBER']).reset_index(drop=True)

        # ----- Calculations -----
        df_final = calculate_report(df_final)

        # ----- Display Final Table -----
        st.subheader("✅ Final SD Transfer Report with Address (Matched by New Certificate Number)")
        st.dataframe(df_final.head(1000), use_container_width=True, height=500)

        # ----- Download Excel -----
        today = date.today().strftime("%Y-%m-%d")
        filename = f"SD_TRANSFER_FINAL_REPORT_{today}.xlsx"
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_final.to_excel(writer, index=False, sheet_name='FINAL_REPORT')
        output.seek(0)

        st.download_button(
            label="⬇️ Download Final Report as Excel",
            data=output,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    except Exception as e:
        st.error(f"⚠️ Error occurred: {e}")

else:
    st.info("Please upload both Transfer Report and Issue Report to generate the final report.")

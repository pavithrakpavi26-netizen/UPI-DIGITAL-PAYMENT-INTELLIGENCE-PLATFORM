import streamlit as st
import pandas as pd
import plotly.express as px
import pdfplumber
import re
import io
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

st.set_page_config(page_title="UPI Dashboard", layout="wide")

FRAUD_LIMIT = 250000

st.title("💳 UPI Digital Payment Intelligence Dashboard")


def read_pdf_statement(uploaded_file):
    data = []

    with pdfplumber.open(uploaded_file) as pdf:
        text = ""
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += "\n" + page_text

    lines = text.split("\n")
    current_date = None
    current_desc = ""

    for line in lines:
        line = line.strip()
        date_match = re.search(r"\d{2}[-/]\d{2}[-/]\d{4}", line)

        if date_match:
            if current_date and current_desc:
                data.append([current_date, current_desc])

            current_date = date_match.group()
            current_desc = line.replace(current_date, "").strip()

        elif current_date:
            current_desc += " " + line

    if current_date and current_desc:
        data.append([current_date, current_desc])

    rows = []

    for date, desc in data:
        amounts = re.findall(r"\d{1,3}(?:,\d{3})*\.\d{2}", desc)

        deposit = 0
        withdrawal = 0
        balance = 0

        if len(amounts) >= 2:
            txn_amount = float(amounts[-2].replace(",", ""))
            balance = float(amounts[-1].replace(",", ""))

            if "UPI/CR" in desc or "IMPS-CR" in desc or "/CR/" in desc:
                deposit = txn_amount
            else:
                withdrawal = txn_amount

        rows.append({
            "Date": date,
            "Description": desc,
            "Deposits": deposit,
            "Withdrawals": withdrawal,
            "Balance": balance
        })

    return pd.DataFrame(rows)


def detect_platform(desc):
    t = str(desc).lower()

    if any(x in t for x in ["gpay", "google pay", "@okaxis", "@okicici", "@oksbi", "@okhdfcbank"]):
        return "Google Pay"
    elif any(x in t for x in ["paytm", "ptm", "ptyes", "ptybl"]):
        return "Paytm"
    elif any(x in t for x in ["phonepe", "ybl"]):
        return "PhonePe"
    elif "bhim" in t:
        return "BHIM"
    elif "navi" in t:
        return "Navi UPI"
    elif "imps" in t:
        return "IMPS"
    elif "nach" in t:
        return "NACH"
    elif "upi" in t:
        return "UPI"
    else:
        return "Other"


def detect_category(desc, txn_type):
    t = str(desc).lower()

    if any(x in t for x in ["zomato", "swiggy"]):
        return "Food"
    elif any(x in t for x in ["amazon", "flipkart"]):
        return "Shopping"
    elif any(x in t for x in ["recharge", "jio", "airtel"]):
        return "Bills / Recharge"
    elif "loan" in t or "emi" in t:
        return "Loan / EMI"
    elif "atm" in t:
        return "Cash Withdrawal"
    elif txn_type == "Credit":
        return "Income"
    elif "upi" in t:
        return "UPI Transfer"
    else:
        return "Personal Transfer"


def extract_transaction_time(desc):
    desc = str(desc)

    match = re.search(r"\b(\d{1,2}:\d{2}:\d{2})\b", desc)
    if match:
        return match.group(1)

    match = re.search(r"\b(\d{1,2}:\d{2})\b", desc)
    if match:
        return match.group(1)

    return "Not Found"


def extract_transaction_id(desc):
    desc = str(desc)

    patterns = [
        r"\b\d{10,16}\b",
        r"UPI/(\d+)",
        r"IMPS[-/](\d+)",
        r"REF[:\s]*(\d+)",
    ]

    for pattern in patterns:
        match = re.search(pattern, desc, re.IGNORECASE)
        if match:
            return match.group(1) if match.groups() else match.group()

    return "Not Found"


def create_excel_report(df):
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Transactions", index=False)

        summary = pd.DataFrame({
            "Metric": [
                "Total Transactions",
                "Total Amount",
                "Highest Transaction",
                "Average Transaction",
                "Fraud Limit"
            ],
            "Value": [
                len(df),
                df["Amount ₹"].sum() if "Amount ₹" in df.columns else 0,
                df["Amount ₹"].max() if "Amount ₹" in df.columns else 0,
                df["Amount ₹"].mean() if "Amount ₹" in df.columns else 0,
                FRAUD_LIMIT
            ]
        })

        summary.to_excel(writer, sheet_name="Summary", index=False)

    output.seek(0)
    return output


def create_pdf_report(df):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=landscape(A4))
    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph("UPI Transaction Report", styles["Title"]))
    elements.append(Spacer(1, 10))

    table_data = [list(df.columns)] + df.head(20).astype(str).values.tolist()
    table = Table(table_data)

    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
    ]))

    elements.append(table)
    doc.build(elements)

    buffer.seek(0)
    return buffer


uploaded_file = st.sidebar.file_uploader(
    "Upload CSV / Excel / PDF",
    ["csv", "xlsx", "pdf"]
)

if uploaded_file is None:
    st.info("Please upload CSV, Excel, or PDF bank statement.")
    st.stop()

if uploaded_file.name.endswith(".csv"):
    df = pd.read_csv(uploaded_file)
elif uploaded_file.name.endswith(".xlsx"):
    df = pd.read_excel(uploaded_file)
else:
    df = read_pdf_statement(uploaded_file)

df.columns = df.columns.str.strip()

if "Date" not in df.columns:
    st.error("Date column not found.")
    st.stop()

if "Description" not in df.columns:
    df["Description"] = "Unknown"


df["Date"] = pd.to_datetime(df["Date"], errors="coerce", dayfirst=True)

df["Date_From_Description"] = df["Description"].str.extract(
    r"(\d{2}[-/]\d{2}[-/]\d{4})"
)[0]

df["Date_From_Description"] = pd.to_datetime(
    df["Date_From_Description"],
    errors="coerce",
    dayfirst=True
)

df["Date"] = df["Date"].fillna(df["Date_From_Description"])

df["Display_Date"] = df["Date"].dt.strftime("%Y-%m-%d")
df["Display_Date"] = df["Display_Date"].fillna("Not Found")

df["Year"] = df["Date"].dt.year
df["Year"] = df["Year"].fillna(0).astype(int)

for col in ["Deposits", "Withdrawals", "Balance"]:
    if col not in df.columns:
        df[col] = 0

df["Deposits"] = pd.to_numeric(df["Deposits"], errors="coerce").fillna(0)
df["Withdrawals"] = pd.to_numeric(df["Withdrawals"], errors="coerce").fillna(0)
df["Balance"] = pd.to_numeric(df["Balance"], errors="coerce").fillna(0)

df["Amount"] = df["Deposits"] + df["Withdrawals"]

df["Type"] = df.apply(
    lambda x: "Credit" if x["Deposits"] > 0 else "Debit",
    axis=1
)

df["Transaction_Time"] = df["Description"].apply(extract_transaction_time)

df["Hour"] = df["Transaction_Time"].apply(
    lambda x: int(str(x).split(":")[0]) if x != "Not Found" else 0
)

df["Platform"] = df["Description"].apply(detect_platform)

df["Category"] = df.apply(
    lambda x: detect_category(x["Description"], x["Type"]),
    axis=1
)

df["Transaction_ID"] = df["Description"].apply(extract_transaction_id)

df = df[df["Amount"] > 0]

df = df[
    (df["Transaction_ID"] != "Not Found") |
    (df["Transaction_Time"] != "Not Found")
]

df = df.reset_index(drop=True)

if df.empty:
    st.error("No valid transactions found in this file.")
    st.stop()

df["Fraud"] = df["Amount"].apply(
    lambda x: 1 if x >= FRAUD_LIMIT else 0
)





# ---------------- SIDEBAR FILTERS ----------------

st.sidebar.header("🔍 Filters")

year_options = sorted(df["Year"].dropna().unique())
platform_options = sorted(df["Platform"].dropna().unique())
category_options = sorted(df["Category"].dropna().unique())

selected_year = st.sidebar.multiselect(
    "Select Year",
    options=year_options,
    default=[]
)

selected_platform = st.sidebar.multiselect(
    "Select Platform",
    options=platform_options,
    default=[]
)

selected_category = st.sidebar.multiselect(
    "Select Category",
    options=category_options,
    default=[]
)

if not selected_year and not selected_platform and not selected_category:
    st.info("Please select Year, Platform, or Category from sidebar.")
    st.stop()

filtered_df = df.copy()

if selected_year:
    filtered_df = filtered_df[filtered_df["Year"].isin(selected_year)]

if selected_platform:
    filtered_df = filtered_df[filtered_df["Platform"].isin(selected_platform)]

if selected_category:
    filtered_df = filtered_df[filtered_df["Category"].isin(selected_category)]

if filtered_df.empty:
    st.warning("No data found for selected filters.")
    st.stop()

    df["Fraud"] = df["Amount"].apply(
    lambda x: 1 if x >= FRAUD_LIMIT else 0
)
# ---------------- DASHBOARD UI ----------------
st.markdown("""
<style>
.main-title {
    font-size: 38px;
    font-weight: 800;
    color: #2b2d42;
}
.card {
    padding: 20px;
    border-radius: 16px;
    background: linear-gradient(135deg, #f5f7ff, #ffffff);
    box-shadow: 0px 4px 15px rgba(0,0,0,0.08);
}
.metric-title {
    font-size: 14px;
    color: #666;
}
.metric-value {
    font-size: 25px;
    font-weight: 800;
    color: #222;
}
</style>
""", unsafe_allow_html=True)



st.caption("Analyze UPI transactions, year-wise spending, platform usage, and fraud risk.")

st.divider()


# ---------------- OVERVIEW ----------------
st.subheader("📊 Overview")

total_transactions = len(filtered_df)
total_amount = filtered_df["Amount"].sum()
total_deposits = filtered_df["Deposits"].sum()

fraud_count = filtered_df["Fraud"].sum()

c1, c2, c3, c4, = st.columns(4)

c1.metric("📄 Total Transactions", total_transactions)
c2.metric("💰 Total Amount", f"₹{total_amount:,.2f}")
c3.metric("⬆️ Deposits", f"₹{total_deposits:,.2f}")

c4.metric("🚨 Fraud Cases", int(fraud_count))


# ---------------- TABS ----------------
tab1, tab2, tab3, tab4 = st.tabs([
    "📈 Analytics",
    "🚨 Fraud Checker",
    "📄 Transactions",
    "⬇️ Download"
])


with tab1:
    st.subheader("📈 Charts")

    col1, col2 = st.columns(2)

    with col1:
        platform_chart = filtered_df.groupby("Platform")["Amount"].sum().reset_index()
        fig1 = px.bar(
            platform_chart,
            x="Platform",
            y="Amount",
            title="Platform-wise Spending",
            text_auto=True
        )
        st.plotly_chart(fig1, use_container_width=True)

    with col2:
        category_chart = filtered_df.groupby("Category")["Amount"].sum().reset_index()
        fig2 = px.pie(
            category_chart,
            names="Category",
            values="Amount",
            title="Category-wise Spending"
        )
        st.plotly_chart(fig2, use_container_width=True)

    year_chart = filtered_df.groupby("Year")["Amount"].sum().reset_index()
    fig3 = px.bar(
        year_chart,
        x="Year",
        y="Amount",
        title="📅 Year-wise Transaction Analysis",
        text_auto=True
    )
    st.plotly_chart(fig3, use_container_width=True)

    time_chart = filtered_df[filtered_df["Transaction_Time"] != "Not Found"]
    if not time_chart.empty:
        time_chart = time_chart.groupby("Transaction_Time")["Amount"].sum().reset_index()
        fig4 = px.line(
            time_chart,
            x="Transaction_Time",
            y="Amount",
            title="Time-wise Transaction Trend",
            markers=True
        )
        st.plotly_chart(fig4, use_container_width=True)


with tab2:
    st.subheader("🚨 Fraud Checker")

    amount = st.number_input("Enter Transaction Amount", min_value=1.0)

    if st.button("Check Fraud Risk"):
        if amount >= FRAUD_LIMIT:
            st.error("🚨 Fraud Risk: Amount is ₹2,50,000 or above")
        else:
            st.success("✅ Safe Transaction")

    fraud_df = filtered_df[filtered_df["Fraud"] == 1]

    st.subheader("Detected Fraud Transactions")

    if fraud_df.empty:
        st.success("No fraud transactions detected.")
    else:
        fraud_display = fraud_df[[
            "Display_Date",
            "Transaction_Time",
            "Transaction_ID",
            "Amount",
            "Type",
            "Platform",
            "Category",
            "Fraud"
        ]].copy()

        fraud_display.rename(columns={
            "Display_Date": "Date",
            "Transaction_Time": "Time",
            "Transaction_ID": "Transaction ID",
            "Amount": "Amount ₹"
        }, inplace=True)

        st.dataframe(fraud_display, use_container_width=True, hide_index=True)


with tab3:
    st.subheader("📄 Transactions")

    display_df = filtered_df[[
        "Display_Date",
        "Transaction_Time",
        "Transaction_ID",
        "Amount",
        "Type",
        "Platform",
        "Category",
        "Fraud"
    ]].copy()

    display_df.rename(columns={
        "Display_Date": "Date",
        "Transaction_Time": "Time",
        "Transaction_ID": "Transaction ID",
        "Amount": "Amount ₹"
    }, inplace=True)

    st.dataframe(display_df, use_container_width=True, hide_index=True)


with tab4:
    st.subheader("⬇️ Download Report")

    display_df = filtered_df[[
        "Display_Date",
        "Transaction_Time",
        "Transaction_ID",
        "Amount",
        "Type",
        "Platform",
        "Category",
        "Fraud"
    ]].copy()

    display_df.rename(columns={
        "Display_Date": "Date",
        "Transaction_Time": "Time",
        "Transaction_ID": "Transaction ID",
        "Amount": "Amount ₹"
    }, inplace=True)

    st.download_button(
        "📥 Download CSV",
        display_df.to_csv(index=False),
        "upi_report.csv"
    )

    st.download_button(
        "📥 Download Excel",
        create_excel_report(display_df),
        "upi_report.xlsx"
    )

    st.download_button(
        "📥 Download PDF",
        create_pdf_report(display_df),
        "upi_report.pdf"
    )
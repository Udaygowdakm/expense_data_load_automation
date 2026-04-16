import streamlit as st
import pandas as pd

# Title
st.title("Expense Data Load Automation")

# File uploader
uploaded_file = st.file_uploader("Upload Concur Expense File (Excel/CSV)", type=["xlsx", "csv"])

if uploaded_file is not None:
    file_name = uploaded_file.name.lower()

    try:
        if file_name.endswith(".csv"):
            try:
                concur = pd.read_csv(uploaded_file, encoding="utf-8-sig")
            except Exception:
                uploaded_file.seek(0)
                try:
                    concur = pd.read_csv(uploaded_file, encoding="latin1")
                except Exception:
                    uploaded_file.seek(0)
                    try:
                        concur = pd.read_csv(uploaded_file, encoding="utf-16")
                    except Exception:
                        uploaded_file.seek(0)
                        try:
                            concur = pd.read_csv(uploaded_file, sep=';')
                        except Exception:
                            uploaded_file.seek(0)
                            concur = pd.read_csv(uploaded_file, sep='\t')
        elif file_name.endswith(".xlsx"):
            concur = pd.read_excel(uploaded_file, engine="openpyxl")
        else:
            st.error("Unsupported file format. Please upload a CSV or Excel (.xlsx) file.")
            st.stop()
    except Exception as e:
        st.error(f"Error reading file: {e}")
        st.stop()


    # Employee ID → Contact ID mapping (optional: from another sheet or lookup)
    try:
        mapping = pd.read_excel(uploaded_file, sheet_name="Sheet2")
        id_map = dict(zip(mapping["pse__Salesforce_User__r.SF_User_ID__c"], mapping["Id"]))
        def map_contact(emp_id): return id_map.get(emp_id, emp_id)
    except Exception:
        def map_contact(emp_id): return emp_id

    # Build Expense Report Insert
    report_insert = pd.DataFrame({
        "pse__Project__c": concur["Project ID"],
        "Name": concur["Report Name"],
        "pse__Status__c": "Submitted",
        "pse__Resource__c": concur["Employee ID"].apply(map_contact),
        "CurrencyIsoCode": concur["Reimbursement Currency"],
        "pse__Include_In_Financials__c": False,
        "pse__Exclude_from_Billing__c": concur["Business Purpose"].apply(lambda x: True if str(x).strip().lower() == "informatica - non-billable" else False),
        "psa_in_Sent_to_ERP__c": True,
        "psa_in_Sent_to_ERP_Date__c": pd.to_datetime(concur["Sent for Payment Date"]).dt.date,
        "psa_PM_Approved_Date__c": pd.to_datetime(concur["Sent for Payment Date"]).dt.date,
        "pse__Billable__c": concur["Business Purpose"].apply(lambda x: True if str(x).strip().lower() == "informatica - billable" else False),
        "pse__Approved__c": False
    }).drop_duplicates(subset=["pse__Project__c","pse__Resource__c","Name"])

    # Build Expenses
    expenses = pd.DataFrame({
        "pse__Project__c": concur["Project ID"],
        "pse__Expense_Date__c": pd.to_datetime(concur["Transaction Date"]).dt.date,
        "pse__Resource__c": concur["Employee ID"].apply(map_contact),
        "pse__Type__c": concur["Expense Type"],
        "CurrencyIsoCode": concur["Reimbursement Currency"],
        "pse__Amount__c": concur["Expense Amount (reimbursement currency)"],
        "pse__Status__c": "Submitted",
        "pse__Expense_Report__c": "",  # blank initially
        "pse__Description__c": concur["Business Purpose"],
        "pse__Include_In_Financials__c": True,
        "pse__Exclude_from_Billing__c": concur["Business Purpose"].apply(lambda x: True if str(x).strip().lower() == "informatica - non-billable" else False),
        "psa_in_Sent_to_ERP__c": True,
        "PSA_EM_Sent_To_ERP_For_Reimbursement__c": True,
        "psa_Sent_To_ERP_For_Reimbursement_Date__c": pd.to_datetime(concur["Sent for Payment Date"]).dt.date,
        "psa_in_Sent_to_ERP_Date__c": pd.to_datetime(concur["Sent for Payment Date"]).dt.date,
        "pse__Billable__c": concur["Business Purpose"].apply( lambda x: True if str(x).strip().lower() == "informatica - billable" else False),
        "pse__Approved__c": False,
        "pse__Submitted__c": True
    })

    # Show previews
    st.subheader("Preview: Expense Report Insert")
    st.dataframe(report_insert.head())

    st.subheader("Preview: Expenses")
    st.dataframe(expenses.head())

    # Show counts
    st.write(f"✅ Generated {len(report_insert)} Expense Report records")
    st.write(f"✅ Generated {len(expenses)} Expense line records")

    # Save output
    output_file = "ExpenseDataLoad.xlsx"
    with pd.ExcelWriter(output_file) as writer:
        report_insert.to_excel(writer, sheet_name="Expense Report Insert", index=False)
        expenses.to_excel(writer, sheet_name="Expenses", index=False)

    # Provide download link
    with open(output_file, "rb") as f:
        st.download_button("⬇️ Download Salesforce-ready Excel", f, file_name=output_file)

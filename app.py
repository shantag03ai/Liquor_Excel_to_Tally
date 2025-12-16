import streamlit as st
import pandas as pd
import xml.etree.ElementTree as ET

def generate_tally_xml(df):
    envelope = ET.Element("ENVELOPE")
    header = ET.SubElement(envelope, "HEADER")
    ET.SubElement(header, "TALLYREQUEST").text = "Import Data"
    
    body = ET.SubElement(envelope, "BODY")
    importdata = ET.SubElement(body, "IMPORTDATA")
    requestdesc = ET.SubElement(importdata, "REQUESTDESC")
    ET.SubElement(requestdesc, "REPORTNAME").text = "Vouchers"
    
    requestdata = ET.SubElement(importdata, "REQUESTDATA")
    
    for _, row in df.iterrows():
        tallymsg = ET.SubElement(requestdata, "TALLYMESSAGE")
        voucher = ET.SubElement(tallymsg, "VOUCHER")
        voucher.set("VCHTYPE", "Purchase")
        voucher.set("ACTION", "Create")
        
        ET.SubElement(voucher, "DATE").text = row["Date"]
        ET.SubElement(voucher, "VOUCHERTYPENAME").text = "Purchase"
        ET.SubElement(voucher, "VOUCHERNUMBER").text = str(row["InvoiceNo"])
        ET.SubElement(voucher, "REFERENCE").text = str(row["InvoiceNo"])
        ET.SubElement(voucher, "NARRATION").text = f"Liquor Purchase - Permit {row['InvoiceNo']}"
        
        # Purchase DR (Debit - Positive amount, ISDEEMEDPOSITIVE = Yes)
        dr1 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
        ET.SubElement(dr1, "LEDGERNAME").text = "Purchase"
        ET.SubElement(dr1, "ISDEEMEDPOSITIVE").text = "Yes"
        ET.SubElement(dr1, "AMOUNT").text = str(round(row["Manufacturing Cost"], 2))
        
        # VAT DR (Debit - Positive amount, ISDEEMEDPOSITIVE = Yes)
        dr2 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
        ET.SubElement(dr2, "LEDGERNAME").text = "VAT"
        ET.SubElement(dr2, "ISDEEMEDPOSITIVE").text = "Yes"
        ET.SubElement(dr2, "AMOUNT").text = str(round(row["VAT Amount"], 2))
        
        # TCS DR (Debit - Positive amount, ISDEEMEDPOSITIVE = Yes)
        dr3 = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
        ET.SubElement(dr3, "LEDGERNAME").text = "TCS"
        ET.SubElement(dr3, "ISDEEMEDPOSITIVE").text = "Yes"
        ET.SubElement(dr3, "AMOUNT").text = str(round(row["TCS"], 2))
        
        # CREDIT - FLA Services (Credit - Negative amount, ISDEEMEDPOSITIVE = No)
        cr = ET.SubElement(voucher, "ALLLEDGERENTRIES.LIST")
        ET.SubElement(cr, "LEDGERNAME").text = "FLA Services"
        ET.SubElement(cr, "ISDEEMEDPOSITIVE").text = "No"
        # Total credit should equal sum of all debits (negative for credit)
        total_credit = round(row["Manufacturing Cost"] + row["VAT Amount"] + row["TCS"], 2)
        ET.SubElement(cr, "AMOUNT").text = f"-{total_credit}"
    
    return ET.tostring(envelope, encoding="utf-8")

def main():
    st.title("Liquor Purchase Excel → Tally XML")
    st.caption("Developed by CA Shantam Agrawal")
    
    file = st.file_uploader("Upload Excel (.xls / .xlsx)", type=["xls", "xlsx"])
    
    if file:
        try:
            df = pd.read_excel(file, skiprows=3)
            df = df.iloc[:, [5, 6, 7, 8, 9]]
            df.columns = ["InvoiceNo", "Date", "Manufacturing Cost", "VAT Amount", "TCS"]
            
            # Handle merged cells
            df["InvoiceNo"] = df["InvoiceNo"].ffill()
            df["Date"] = df["Date"].ffill()
            
            # Convert date format
            df["Date"] = pd.to_datetime(df["Date"], format="%d/%m/%Y", errors='coerce')
            df["Date"] = df["Date"].dt.strftime("%Y%m%d")
            
            # Fill NaN with 0 for numeric columns
            df["Manufacturing Cost"] = pd.to_numeric(df["Manufacturing Cost"], errors='coerce').fillna(0)
            df["VAT Amount"] = pd.to_numeric(df["VAT Amount"], errors='coerce').fillna(0)
            df["TCS"] = pd.to_numeric(df["TCS"], errors='coerce').fillna(0)
            
            # Group by invoice
            grouped = df.groupby("InvoiceNo", as_index=False).agg({
                "Date": "first",
                "Manufacturing Cost": "sum",
                "VAT Amount": "sum",
                "TCS": "sum"
            })
            
            # Display preview
            st.subheader("Preview of Grouped Data")
            preview_df = grouped.copy()
            preview_df["Total"] = preview_df["Manufacturing Cost"] + preview_df["VAT Amount"] + preview_df["TCS"]
            st.dataframe(preview_df)
            
            st.info(f"Total Vouchers: {len(grouped)}")
            
            # Generate XML
            xml = generate_tally_xml(grouped)
            
            st.download_button(
                "📥 Download Tally XML",
                xml,
                "Liquor_Purchase_Tally.xml",
                mime="application/xml"
            )
            
            st.success("✓ XML generated successfully!")
            
        except Exception as e:
            st.error(f"Error processing file: {str(e)}")
            st.info("Please ensure your Excel file has the correct format with data starting from row 4 and columns F-J containing: Invoice No, Date, Manufacturing Cost, VAT Amount, TCS")

if __name__ == "__main__":
    main()

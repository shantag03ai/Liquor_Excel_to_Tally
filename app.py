import streamlit as st
import pandas as pd
import xml.etree.ElementTree as ET
from xml.dom import minidom

def prettify_xml(elem):
    """Return a pretty-printed XML string for the Element."""
    rough_string = ET.tostring(elem, encoding='unicode')
    reparsed = minidom.parseString(rough_string)
    return reparsed.toprettyxml(indent=" ")

def generate_tally_xml(df):
    # Create root envelope
    envelope = ET.Element("ENVELOPE")
    
    # Header
    header = ET.SubElement(envelope, "HEADER")
    ET.SubElement(header, "TALLYREQUEST").text = "Import Data"
    
    # Body
    body = ET.SubElement(envelope, "BODY")
    importdata = ET.SubElement(body, "IMPORTDATA")
    
    # Request Description
    requestdesc = ET.SubElement(importdata, "REQUESTDESC")
    ET.SubElement(requestdesc, "REPORTNAME").text = "Vouchers"
    ET.SubElement(requestdesc, "STATICVARIABLES")
    
    # Request Data
    requestdata = ET.SubElement(importdata, "REQUESTDATA")
    
    for idx, row in df.iterrows():
        # Calculate amounts
        purchase_amt = round(row["Manufacturing Cost"], 2)
        vat_amt = round(row["VAT Amount"], 2)
        tcs_amt = round(row["TCS"], 2)
        total_amt = round(purchase_amt + vat_amt + tcs_amt, 2)
        
        # Tally Message
        tallymsg = ET.SubElement(requestdata, "TALLYMESSAGE")
        tallymsg.set("xmlns:UDF", "TallyUDF")
        
        # Voucher
        voucher = ET.SubElement(tallymsg, "VOUCHER")
        voucher.set("VCHTYPE", "Purchase")
        voucher.set("ACTION", "Create")
        
        # Basic voucher fields
        ET.SubElement(voucher, "DATE").text = row["Date"]
        ET.SubElement(voucher, "VOUCHERTYPENAME").text = "Purchase"
        ET.SubElement(voucher, "VOUCHERNUMBER").text = str(row["InvoiceNo"])
        ET.SubElement(voucher, "REFERENCE").text = str(row["InvoiceNo"])
        ET.SubElement(voucher, "PARTYLEDGERNAME").text = "FLA Services"
        ET.SubElement(voucher, "NARRATION").text = f"Liquor Purchase - Permit {row['InvoiceNo']}"
        ET.SubElement(voucher, "EFFECTIVEDATE").text = row["Date"]
        
        # Critical flags
        ET.SubElement(voucher, "ISINVOICE").text = "Yes"
        ET.SubElement(voucher, "PERSISTEDVIEW").text = "Accounting Voucher View"
        
        # Ledger Entry 1: FLA Services (Credit - Party)
        ledger1 = ET.SubElement(voucher, "LEDGERENTRIES.LIST")
        ET.SubElement(ledger1, "LEDGERNAME").text = "FLA Services"
        ET.SubElement(ledger1, "ISDEEMEDPOSITIVE").text = "Yes"
        ET.SubElement(ledger1, "ISPARTYLEDGER").text = "Yes"
        ET.SubElement(ledger1, "AMOUNT").text = str(total_amt)
        
        # Bill allocation
        billalloc = ET.SubElement(ledger1, "BILLALLOCATIONS.LIST")
        ET.SubElement(billalloc, "NAME").text = str(row["InvoiceNo"])
        ET.SubElement(billalloc, "BILLTYPE").text = "New Ref"
        ET.SubElement(billalloc, "AMOUNT").text = str(total_amt)
        
        # Ledger Entry 2: Purchase (Debit)
        ledger2 = ET.SubElement(voucher, "LEDGERENTRIES.LIST")
        ET.SubElement(ledger2, "LEDGERNAME").text = "Purchase"
        ET.SubElement(ledger2, "ISDEEMEDPOSITIVE").text = "No"
        ET.SubElement(ledger2, "ISPARTYLEDGER").text = "No"
        ET.SubElement(ledger2, "AMOUNT").text = f"-{purchase_amt}"
        
        # Ledger Entry 3: VAT (Debit)
        ledger3 = ET.SubElement(voucher, "LEDGERENTRIES.LIST")
        ET.SubElement(ledger3, "LEDGERNAME").text = "VAT"
        ET.SubElement(ledger3, "ISDEEMEDPOSITIVE").text = "No"
        ET.SubElement(ledger3, "ISPARTYLEDGER").text = "No"
        ET.SubElement(ledger3, "AMOUNT").text = f"-{vat_amt}"
        
        # Ledger Entry 4: TCS (Debit)
        ledger4 = ET.SubElement(voucher, "LEDGERENTRIES.LIST")
        ET.SubElement(ledger4, "LEDGERNAME").text = "TCS"
        ET.SubElement(ledger4, "ISDEEMEDPOSITIVE").text = "No"
        ET.SubElement(ledger4, "ISPARTYLEDGER").text = "No"
        ET.SubElement(ledger4, "AMOUNT").text = f"-{tcs_amt}"
    
    # Convert to string with pretty formatting
    xml_str = prettify_xml(envelope)
    
    # Remove XML declaration added by minidom and add our own
    if xml_str.startswith('<?xml'):
        xml_str = '\n'.join(xml_str.split('\n')[1:])
    
    return '<?xml version="1.0" encoding="UTF-8"?>\n' + xml_str

def main():
    st.title("🍾 Liquor Purchase Excel → Tally XML")
    st.caption("Developed by CA Shantam Agrawal")
    
    st.info("📋 This tool converts liquor purchase data to Tally XML format")
    
    # Add troubleshooting section at top
    with st.expander("⚠️ Before You Start - IMPORTANT"):
        st.markdown("""
        **Make sure these ledgers exist in your Tally BEFORE importing:**
        
        1. **FLA Services** - Under "Sundry Creditors" group
        2. **Purchase** - Under "Purchase Accounts" group
        3. **VAT** - Under "Duties & Taxes" group
        4. **TCS** - Under "Duties & Taxes" group
        
        **Also ensure:**
        - Purchase voucher type is enabled
        - You have rights to import vouchers
        - Financial year matches the voucher dates
        """)
    
    # Multiple file upload option
    files = st.file_uploader(
        "Upload Excel Files (.xls / .xlsx)", 
        type=["xls", "xlsx"],
        accept_multiple_files=True,
        help="You can select multiple Excel files at once. They will be combined into a single XML."
    )
    
    if not files:
        st.info("👆 Please upload one or more Excel files to continue")
        st.stop()
    
    if files:
        try:
            # Display uploaded files info
            st.success(f"✅ {len(files)} file(s) uploaded successfully!")
            
            with st.expander("📁 View Uploaded Files"):
                for idx, file in enumerate(files, 1):
                    st.write(f"{idx}. {file.name}")
            
            # Process all files and combine data
            all_dataframes = []
            
            for file in files:
                df = pd.read_excel(file, skiprows=3)
                
                # Show original data for debugging
                with st.expander(f"🔍 Debug: View Data from {file.name}"):
                    st.dataframe(df.head(10))
                
                df = df.iloc[:, [5, 6, 7, 8, 9]]
                df.columns = ["InvoiceNo", "Date", "Manufacturing Cost", "VAT Amount", "TCS"]
                
                # Handle merged cells
                df["InvoiceNo"] = df["InvoiceNo"].ffill()
                df["Date"] = df["Date"].ffill()
                
                # Convert date format to YYYYMMDD
                df["Date"] = pd.to_datetime(df["Date"], format="%d/%m/%Y", errors='coerce')
                
                # Remove rows with invalid dates
                df = df[df["Date"].notna()]
                
                df["Date"] = df["Date"].dt.strftime("%Y%m%d")
                
                # Fill NaN with 0 for numeric columns
                df["Manufacturing Cost"] = pd.to_numeric(df["Manufacturing Cost"], errors='coerce').fillna(0)
                df["VAT Amount"] = pd.to_numeric(df["VAT Amount"], errors='coerce').fillna(0)
                df["TCS"] = pd.to_numeric(df["TCS"], errors='coerce').fillna(0)
                
                # Remove rows where all amounts are zero
                df = df[(df["Manufacturing Cost"] != 0) | (df["VAT Amount"] != 0) | (df["TCS"] != 0)]
                
                # Add source file name for tracking
                df["SourceFile"] = file.name
                
                all_dataframes.append(df)
            
            # Combine all dataframes
            combined_df = pd.concat(all_dataframes, ignore_index=True)
            
            st.info(f"📊 Combined data from {len(files)} file(s) - Total rows: {len(combined_df)}")
            
            # Group by invoice
            grouped = combined_df.groupby("InvoiceNo", as_index=False).agg({
                "Date": "first",
                "Manufacturing Cost": "sum",
                "VAT Amount": "sum",
                "TCS": "sum",
                "SourceFile": "first"  # Keep track of source file
            })
            
            if len(grouped) == 0:
                st.error("❌ No valid data found in Excel files!")
                st.stop()
            
            # Display preview
            st.subheader("📊 Preview of Combined & Grouped Data")
            preview_df = grouped.copy()
            preview_df["Total"] = preview_df["Manufacturing Cost"] + preview_df["VAT Amount"] + preview_df["TCS"]
            preview_df["Total"] = preview_df["Total"].round(2)
            preview_df["Manufacturing Cost"] = preview_df["Manufacturing Cost"].round(2)
            preview_df["VAT Amount"] = preview_df["VAT Amount"].round(2)
            preview_df["TCS"] = preview_df["TCS"].round(2)
            
            # Show converted dates
            preview_df["Date (Tally Format)"] = preview_df["Date"]
            
            # Reorder columns to show source file
            cols = ["InvoiceNo", "Date (Tally Format)", "Manufacturing Cost", "VAT Amount", "TCS", "Total", "SourceFile"]
            st.dataframe(preview_df[cols], use_container_width=True)
            
            col1, col2, col3, col4 = st.columns(4)
            with col1:
                st.metric("Files Processed", len(files))
            with col2:
                st.metric("Total Vouchers", len(grouped))
            with col3:
                st.metric("Total Amount", f"₹{preview_df['Total'].sum():,.2f}")
            with col4:
                st.metric("Party", "FLA Services")
            
            # Generate XML (exclude SourceFile column)
            xml_df = grouped.drop(columns=["SourceFile"])
            xml = generate_tally_xml(xml_df)
            
            # Show XML preview
            with st.expander("👁️ Preview Generated XML (First 2000 characters)"):
                st.code(xml[:2000], language="xml")
            
            st.download_button(
                "📥 Download Tally XML",
                xml.encode('utf-8'),
                "Liquor_Purchase_Tally.xml",
                mime="application/xml",
                use_container_width=True
            )
            
            st.success("✅ XML generated successfully!")
            
            with st.expander("📖 How to Import in Tally"):
                st.markdown("""
                **Step-by-step import process:**
                
                1. **Open Tally Prime**
                2. Press **Alt + I** (or Gateway → Import → Vouchers)
                3. Select **XML** as file type
                4. Browse and select the downloaded XML file
                5. Click **Import**
                6. Review the import log for errors
                7. If successful, vouchers will appear in Day Book
                
                **Common Errors:**
                - "Ledger not found" → Create the ledger first
                - "Voucher type not found" → Enable Purchase voucher type
                - "Date outside financial year" → Check financial year settings
                - "Duplicate voucher number" → Change numbering or delete existing
                """)
            
            with st.expander("🔧 Troubleshooting Tally Crashes"):
                st.markdown("""
                **If Tally closes when importing:**
                
                1. **Check Ledger Names** - Ensure exact spelling matches:
                   - "FLA Services" (not "FLA Service" or "FLA-Services")
                   - "Purchase" (not "Purchases")
                   - "VAT" (not "Vat" or "V.A.T")
                   - "TCS" (not "T.C.S")
                
                2. **Create Missing Ledgers:**
                   - Gateway → Create → Ledger
                   - Name it EXACTLY as shown above
                   - Select appropriate groups
                
                3. **Check Voucher Type:**
                   - Gateway → Alter → Voucher Type
                   - Ensure "Purchase" exists and is active
                
                4. **Try Importing Single Voucher:**
                   - Upload Excel with only 1-2 rows
                   - If it works, the issue is with data quantity
                   - If it fails, the issue is with structure
                
                5. **Check Tally Version:**
                   - This XML works with Tally Prime and Tally ERP 9
                   - Update to latest release if using older version
                
                6. **Company Settings:**
                   - Ensure you have "Allow alteration of vouchers" enabled
                   - Check if the date range matches your financial year
                """)
            
        except Exception as e:
            st.error(f"❌ Error processing file: {str(e)}")
            import traceback
            st.code(traceback.format_exc())
            st.info("Please ensure your Excel file has the correct format with data starting from row 4 and columns F-J containing: Invoice No, Date, Manufacturing Cost, VAT Amount, TCS")

if __name__ == "__main__":
    main()

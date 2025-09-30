import subprocess
import os
from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

class DocxToPdfConverter:
    def __init__(self, data):
        self.data = data
        
    def _format_currency(self, amount):
        """Format amount as currency with INR symbol"""
        try:
            val = float(str(amount).replace(',', ''))
            return f"₹ {val:,.2f}"
        except Exception:
            return str(amount)
            
    def _format_quantity(self, qty):
        """Format quantity with MT unit"""
        try:
            val = float(str(qty).replace(',', ''))
            return f"{val:,.2f}"
        except Exception:
            return str(qty)

    def generate_pdf(self):
        # Create Word document
        doc = Document()
        
        # Set page margins to 1.27 cm (~0.5 inch)
        for section in doc.sections:
            section.top_margin = Cm(1.27)
            section.bottom_margin = Cm(1.27)
            section.left_margin = Cm(1.27)
            section.right_margin = Cm(1.27)

        # Add document title
        heading = doc.add_heading("National Cooperative Exports Limited", level=1)
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add address paragraph centered
        address = doc.add_paragraph()
        address.alignment = WD_ALIGN_PARAGRAPH.CENTER
        address.add_run("World Trade Centre, Tower I, 8th Floor, Nauroji Nagar, New Delhi 110029\n")
        address.add_run("Tel: +91-011-28524340 | Email: rice@ncel.coop / rice.execution@ncel.coop")
        
        # Add Purchase Order title
        po_title = doc.add_heading("PURCHASE ORDER", level=1)
        po_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Create header info table (4 rows, 2 cols)
        po_details = self.data.get("po_details", {})
        metadata = self.data.get('metadata', {})
        
        table = doc.add_table(rows=4, cols=2)
        table.style = "Table Grid"
        table.allow_autofit = True
        
        # First row
        cells = table.rows[0].cells
        created_by = metadata.get('created_by', '') or po_details.get('created_by', '')
        created_date = metadata.get('created_date', '') or po_details.get('created_date', '')
        cells[0].text = f"Created By: {created_by}"
        cells[1].text = f"Created Date: {created_date}"
        
        # Second row
        cells = table.rows[1].cells
        modified_by = metadata.get('modified_by', '') or po_details.get('modified_by', '')
        modified_date = metadata.get('modified_date', '') or po_details.get('modified_date', '')
        cells[0].text = f"Modified By: {modified_by}"
        cells[1].text = f"Modified Date: {modified_date}"
        
        # Third row
        cells = table.rows[2].cells
        cells[0].text = f"P.O. No: {po_details.get('po_number', '')}"
        cells[1].text = f"Date: {po_details.get('po_date', '')}"
        
        # Fourth row
        cells = table.rows[3].cells
        cells[0].text = f"Required Date: {po_details.get('required_date', '')}"
        cells[1].text = f"Shipment Period: {po_details.get('shipment_period', '')}"

        doc.add_paragraph()  # blank line
        
        # Vendor, Bill To, Ship To details table (1 row, 3 cols)
        address_table = doc.add_table(rows=1, cols=3)
        address_table.style = "Table Grid"
        address_table.allow_autofit = True
        
        vendor_data = self.data.get("vendor", {})
        bill_to = self.data.get("bill_to", {})
        ship_to = self.data.get("ship_to", {})
        
        # Vendor Details
        vendor_cell = address_table.rows[0].cells[0]
        vendor_cell.text = "Vendor\n"
        vendor_text = f"Name: {vendor_data.get('vendor_name', '')}\n"
        vendor_text += f"Phone: {vendor_data.get('vendor_phone', '')}\n"
        vendor_text += f"Email: {vendor_data.get('vendor_email', '')}\n"
        vendor_text += f"GSTIN: {vendor_data.get('vendor_gstin', '')}"
        vendor_cell.add_paragraph(vendor_text)
        
        # Bill To Details
        bill_cell = address_table.rows[0].cells[1]
        bill_cell.text = "Bill To\n"
        bill_text = "National Cooperative Exports Limited\n"
        bill_text += "World Trade Centre, Tower - I, 8th floor\n"
        bill_text += "Nauroji Nagar, New Delhi - 110029\n"
        bill_text += f"Phone: {bill_to.get('phone', '+91-011-28524340')}\n"
        bill_text += f"Email: {bill_to.get('email', 'rice@ncel.coop')}\n"
        bill_text += "GSTIN: 07AAIAN3695D1ZE"
        bill_cell.add_paragraph(bill_text)
        
        # Ship To Details
        ship_cell = address_table.rows[0].cells[2]
        ship_cell.text = "Ship To\n"
        ship_text = f"Delivery Location: {ship_to.get('location', '')}\n"
        ship_text += f"Phone: {ship_to.get('phone', '')}\n"
        ship_text += f"Email: {ship_to.get('email', '')}\n"
        ship_text += f"POC Name: {ship_to.get('poc', '')}"
        ship_cell.add_paragraph(ship_text)
        
        doc.add_paragraph()
        
        # Items Table
        items = self.data.get("items", [])
        if items:
            item_table = doc.add_table(rows=1, cols=8)
            item_table.style = "Table Grid"
            item_table.allow_autofit = True
            
            headers = ["Item Code", "Description", "HSN Code", "Qty (MT)",
                       "Rate/MT", "Amount", "GST Amount", "Gross Amount"]
            for i, cell in enumerate(item_table.rows[0].cells):
                cell.text = headers[i]
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                
            for item in items:
                cells = item_table.add_row().cells
                cells[0].text = str(item.get("item_code", ""))
                cells[1].text = str(item.get("item_description", ""))
                cells[2].text = str(item.get("hsn_code", ""))
                cells[3].text = self._format_quantity(item.get("qty_mt", ""))
                cells[4].text = self._format_currency(item.get("rate_per_mt", "")).replace("₹", "")
                cells[5].text = self._format_currency(item.get("amount", ""))
                cells[6].text = self._format_currency(item.get("gst_amount", ""))
                cells[7].text = self._format_currency(item.get("gross_amount", ""))
                
                # Right align numeric columns
                for idx in range(3, 8):
                    cells[idx].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        
        # Terms and Conditions
        doc.add_paragraph()
        doc.add_heading("TERMS AND CONDITIONS", level=2)
        terms_table = doc.add_table(rows=7, cols=1)
        terms_table.style = "Table Grid"
        
        terms = [
            f"1. Payment Terms: {po_details.get('payment_terms', '')}",
            f"2. Delivery Terms: {po_details.get('delivery_terms', '')}",
            f"3. Delivery to: {po_details.get('delivery_to', '')}",
            f"4. Shipment Period: {po_details.get('shipment_period', '')}",
            "5. Special Instructions: ",
            "6. Quality Specifications: ",
            "7. Insurance: "
        ]
        
        for i, term in enumerate(terms):
            terms_table.rows[i].cells[0].text = term
        
        # Totals section
        doc.add_paragraph()
        totals_table = doc.add_table(rows=4, cols=2)
        totals_table.style = "Table Grid"
        
        totals = [
            ("Total Value", self._format_currency(po_details.get('total_value', ''))),
            ("Total GST", self._format_currency(po_details.get('total_gst', ''))),
            ("Total Discount", po_details.get('total_discount', '')),
            ("Gross Amount", self._format_currency(po_details.get('gross_amount', '')))
        ]
        
        for i, (label, value) in enumerate(totals):
            cells = totals_table.rows[i].cells
            cells[0].text = label
            cells[1].text = value
            cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            
        # Amount in words
        doc.add_paragraph()
        amount_words = doc.add_paragraph()
        amount_words.add_run("Amount in Words: ")
        amount_words.add_run(po_details.get('amount_in_words', ''))
        
        # Bank details table
        bank_table = doc.add_table(rows=5, cols=2)
        bank_table.style = "Table Grid"
        
        bank_details = [
            ("Bank Name", po_details.get('bank_name', '')),
            ("Bank A/C No.", po_details.get('bank_account', '')),
            ("Bank Branch", po_details.get('bank_branch', '')),
            ("IFSC Code", po_details.get('ifsc_code', '')),
            ("UPI ID", po_details.get('upi_id', ''))
        ]
        
        for i, (label, value) in enumerate(bank_details):
            cells = bank_table.rows[i].cells
            cells[0].text = label
            cells[1].text = value
        
        # Notes and Attachments
        doc.add_paragraph()
        doc.add_paragraph("NOTES:")
        doc.add_paragraph("ATTACHMENTS:")
        
        # Signature section
        doc.add_paragraph()
        doc.add_paragraph("Authorized Signatory")
        doc.add_paragraph("For National Cooperative Exports Limited")
        sig_line = doc.add_paragraph("___________________________")
        sig_line.add_run("\nSignature & Date")

        # Save DOCX temporarily
        temp_docx = "temp_po.docx"
        temp_pdf = "temp_po.pdf"
        doc.save(temp_docx)

        try:
            result = subprocess.run(
                ['soffice', '--headless', '--convert-to', 'pdf', temp_docx, '--outdir', os.path.dirname(os.path.abspath(temp_docx))],
                capture_output=True,
                text=True,
                timeout=60
            )
            print("[DEBUG] LibreOffice stdout:", result.stdout)
            print("[DEBUG] LibreOffice stderr:", result.stderr)
            if result.returncode != 0:
                raise Exception(f"LibreOffice conversion failed: {result.stderr}")

        except subprocess.TimeoutExpired:
            raise Exception("LibreOffice conversion timed out")

        if not os.path.exists(temp_pdf):
            raise FileNotFoundError(f"PDF file not generated: {temp_pdf}")

        # Read PDF bytes
        with open(temp_pdf, "rb") as f:
            pdf_bytes = f.read()

        # Cleanup temp files
        try:
            if os.path.exists(temp_docx):
                os.remove(temp_docx)
            if os.path.exists(temp_pdf):
                os.remove(temp_pdf)
        except Exception as e:
            print(f"Warning: Could not delete temporary files: {e}")

        return pdf_bytes

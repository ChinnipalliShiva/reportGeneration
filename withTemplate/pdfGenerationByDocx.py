from docxtpl import DocxTemplate
import subprocess
import io
import os

class pdfGenerationByDocx:
    def __init__(self, docx_buffer, replacements):
        """Initialize the PDF generator with document buffer and replacement data"""
        print("[DEBUG] Initializing pdfGenerationByDocx")
        if not docx_buffer:
            raise ValueError("Document buffer cannot be empty")
        if not replacements:
            raise ValueError("Replacements data cannot be empty")

        self.docx_buffer = docx_buffer
        self.replacements = self._prepare_context(replacements)
        print(f"[DEBUG] Prepared context keys: {list(self.replacements.keys())}")

    def _prepare_context(self, data):
        """Prepare and validate context data for template rendering"""
        print("[DEBUG] Preparing context")

        if not isinstance(data, dict):
            raise ValueError("Data must be a dictionary")

        context = {}

        # Process PO Details
        if 'po_details' in data and isinstance(data['po_details'], dict):
            context.update(data['po_details'])

        # Process Vendor Details
        if 'vendor' in data and isinstance(data['vendor'], dict):
            context.update(data['vendor'])

        # Process Bill To
        if 'bill_to' in data and isinstance(data['bill_to'], dict) and data['bill_to']:
            context.update({f'bill_to_{k}': v for k, v in data['bill_to'].items()})

        # Process Ship To
        if 'ship_to' in data and isinstance(data['ship_to'], dict) and data['ship_to']:
            ship_to = data['ship_to']
            context['delivery_location'] = ship_to.get('location', '')
            context['delivery_phone'] = ship_to.get('phone', '')
            context['delivery_email'] = ship_to.get('email', '')
            context['delivery_poc'] = ship_to.get('poc', '')

        # Process Metadata
        if 'metadata' in data and isinstance(data['metadata'], dict):
            metadata = data['metadata']
            for key in ['created_by', 'created_date', 'modified_by', 'modified_date']:
                if key in metadata:
                    context[key] = metadata[key]

        # Process Items
        items = data.get('items')
        if items is None or not isinstance(items, list):
            raise ValueError("'items' key is required and must be a list")

        print(f"[DEBUG] Processing {len(items)} items")
        context['items'] = [self._format_item(item) for item in items]

        # Calculate totals
        totals = self._calculate_totals(context['items'])
        context.update(totals)

        # Set optional fields with defaults
        optional_fields = ['required_date', 'delivery_location', 'delivery_phone', 
                           'delivery_email', 'delivery_poc', 'payment_terms', 
                           'delivery_terms', 'delivery_to']
        for field in optional_fields:
            context.setdefault(field, '')

        print(f"[DEBUG] Final context prepared")
        return context

    def _format_item(self, item):
        """Format each item dictionary to match template placeholders"""
        def safe_float(val):
            try:
                return float(str(val).replace(',', ''))
            except Exception:
                return 0.0

        formatted = {
            'item_code': item.get('item_code', ''),
            'item_description': item.get('item_description', ''),
            'hsn_code': item.get('hsn_code', ''),
            'qty_mt': safe_float(item.get('qty_mt', 0)),
            'rate_per_mt': safe_float(item.get('rate_per_mt', 0)),
            'amount': safe_float(item.get('amount', 0)),
            'gst_amount': safe_float(item.get('gst_amount', 0)),
            'gross_amount': safe_float(item.get('gross_amount', 0)),
        }
        return formatted

    def _calculate_totals(self, items):
        print("[DEBUG] Calculating totals")

        total_qty = sum(item['qty_mt'] for item in items)
        total_amount = sum(item['amount'] for item in items)
        total_gst = sum(item['gst_amount'] for item in items)
        total_gross = sum(item['gross_amount'] for item in items)

        totals = {
            'total_quantity': f"{total_qty:,.2f} MT",
            'total_value': f"₹ {total_amount:,.2f}",
            'total_gst': f"₹ {total_gst:,.2f}",
            'gross_amount': f"₹ {total_gross:,.2f}",
            'amount_in_words': self._number_to_words(total_gross),
            'total_discount': '',  # Placeholder if discount logic added
            'bank_name': 'State Bank of India',
            'bank_account': 'XXXXXXXXXXXX',
            'bank_branch': 'Main Branch',
            'ifsc_code': 'SBINXXXXXXX',
        }
        print(f"[DEBUG] Totals calculated: {totals}")
        return totals

    def _number_to_words(self, number):
        """Basic number to words placeholder"""
        try:
            amount = int(round(number))
            if amount == 0:
                return "Zero Rupees Only"
            return f"Rupees {amount:,} Only"
        except Exception:
            return "Amount calculation error"

    def generate_pdf(self):
        """Generate PDF from template and data using LibreOffice (soffice)"""

        modified_docx_path = 'ModifiedFile.docx'
        modified_pdf_path = 'ModifiedFile.pdf'

        try:
            print("[DEBUG] Loading DOCX template from buffer")
            docx_io = io.BytesIO(self.docx_buffer)
            doc = DocxTemplate(docx_io)

            print("[DEBUG] Rendering template with context")
            doc.render(self.replacements)

            print(f"[DEBUG] Saving rendered DOCX to {modified_docx_path}")
            doc.save(modified_docx_path)

            print("[DEBUG] Converting DOCX to PDF using LibreOffice (soffice)")
            # Use soffice command line for conversion:
            # soffice --headless --convert-to pdf ModifiedFile.docx --outdir .
            result = subprocess.run(
                ['soffice', '--headless', '--convert-to', 'pdf', modified_docx_path, '--outdir', '.'],
                capture_output=True,
                text=True,
                timeout=60
            )

            if result.returncode != 0:
                print(f"[ERROR] PDF conversion failed: {result.stderr}")
                raise Exception(f"PDF conversion failed: {result.stderr}")

            if not os.path.exists(modified_pdf_path):
                raise FileNotFoundError("PDF file was not generated")

            print(f"[DEBUG] Reading generated PDF {modified_pdf_path}")
            with open(modified_pdf_path, 'rb') as f:
                pdf_buffer = f.read()

            print("[DEBUG] PDF generation completed successfully")
            return pdf_buffer

        except subprocess.TimeoutExpired:
            print("[ERROR] PDF conversion timed out")
            raise Exception("PDF conversion timed out after 60 seconds")

        except Exception as e:
            print(f"[ERROR] Error in generate_pdf: {e}")
            raise

        finally:
            print("[DEBUG] Cleaning up temporary files")
            for f in [modified_docx_path, modified_pdf_path]:
                if os.path.exists(f):
                    try:
                        os.remove(f)
                        print(f"[DEBUG] Removed {f}")
                    except Exception as cleanup_error:
                        print(f"[WARNING] Could not remove {f}: {cleanup_error}")

    def replace_file_by_markers(self):
        """Backward compatibility wrapper"""
        return self.generate_pdf()

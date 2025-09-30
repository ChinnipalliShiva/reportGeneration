import base64
import os
from flask import Flask, request, jsonify
from pdfGenerationByDocx import pdfGenerationByDocx

app = Flask(__name__)

# Configuration
TEMPLATE_FILE = 'PO_Template_GPT.docx'
TEMP_OUTPUT_DIR = 'temp_outputs'

# Ensure temp directory exists
os.makedirs(TEMP_OUTPUT_DIR, exist_ok=True)

def validate_payload(data):
    """Validate the incoming payload structure"""
    print("[DEBUG] Validating payload structure")
    
    if not isinstance(data, dict):
        return False, "Payload must be a JSON object"
    
    # Check for required sections
    required_sections = ['po_details', 'vendor', 'metadata', 'items']
    missing_sections = [section for section in required_sections if section not in data]
    
    if missing_sections:
        return False, f"Missing required sections: {', '.join(missing_sections)}"
    
    # Validate items is a list
    if not isinstance(data.get('items'), list):
        return False, "'items' must be a list"
    
    if len(data.get('items', [])) == 0:
        return False, "'items' list cannot be empty"
    
    # Validate each item has required fields
    required_item_fields = ['item_code', 'item_description', 'hsn_code', 
                           'qty_mt', 'rate_per_mt', 'amount', 'gst_amount', 'gross_amount']
    
    for idx, item in enumerate(data['items']):
        if not isinstance(item, dict):
            return False, f"Item at index {idx} must be an object"
        
        missing_fields = [field for field in required_item_fields if field not in item]
        if missing_fields:
            return False, f"Item at index {idx} missing fields: {', '.join(missing_fields)}"
    
    print("[DEBUG] Payload validation successful")
    return True, "Valid"

@app.route('/files/pdf/generate', methods=['POST'])
def generate_pdf():
    try:
        print("[DEBUG] ========== Starting PDF generation request ==========")
        
        # Get JSON data from request
        data = request.get_json()
        
        if not data:
            print("[ERROR] No JSON data received")
            return jsonify({
                "status": "error",
                "message": "No JSON data provided"
            }), 400
        
        print(f"[DEBUG] Received payload with keys: {list(data.keys())}")
        
        # Validate payload
        is_valid, validation_message = validate_payload(data)
        if not is_valid:
            print(f"[ERROR] Payload validation failed: {validation_message}")
            return jsonify({
                "status": "error",
                "message": validation_message
            }), 400
        
        # Load template file
        if not os.path.exists(TEMPLATE_FILE):
            print(f"[ERROR] Template file not found: {TEMPLATE_FILE}")
            return jsonify({
                "status": "error",
                "message": f"Template file '{TEMPLATE_FILE}' not found"
            }), 500
        
        try:
            with open(TEMPLATE_FILE, 'rb') as f:
                template_buffer = f.read()
            print(f"[DEBUG] Successfully loaded template file: {TEMPLATE_FILE}")
        except Exception as e:
            print(f"[ERROR] Failed to read template file: {str(e)}")
            return jsonify({
                "status": "error",
                "message": f"Failed to read template file: {str(e)}"
            }), 500
        
        # Create PDF generator instance
        print("[DEBUG] Creating PdfGenerationByDocx instance")
        pdf_generator = pdfGenerationByDocx(template_buffer, data)
        
        # Generate PDF
        print("[DEBUG] Generating PDF document")
        pdf_buffer = pdf_generator.generate_pdf()
        
        if not pdf_buffer:
            print("[ERROR] PDF generation returned empty buffer")
            return jsonify({
                "status": "error",
                "message": "PDF generation failed - empty buffer"
            }), 500
        
        print(f"[DEBUG] PDF generated successfully, size: {len(pdf_buffer)} bytes")
        
        # Encode PDF to base64
        pdf_base64 = base64.b64encode(pdf_buffer).decode('utf-8')
        
        #save this pdf to temp directory with po_number as filename
        po_number = data.get('po_details', {}).get('po_number', 'unknown_po')
        temp_pdf_path = os.path.join(TEMP_OUTPUT_DIR, f"{po_number}.pdf")
        with open(temp_pdf_path, 'wb') as f:
            f.write(pdf_buffer)
        # Prepare response
        response_data = {
            "status": "success",
            "message": "PDF generated successfully",
            "data": {
                "pdf": pdf_base64,
                "size_bytes": len(pdf_buffer),
                "po_number": data.get('po_details', {}).get('po_number', 'N/A')
            }
        }
        
        print("[DEBUG] ========== PDF generation completed successfully ==========")
        return jsonify(response_data), 200
        
    except ValueError as ve:
        print(f"[ERROR] Validation error: {str(ve)}")
        return jsonify({
            "status": "error",
            "message": f"Validation error: {str(ve)}"
        }), 400
        
    except FileNotFoundError as fnf:
        print(f"[ERROR] File not found: {str(fnf)}")
        return jsonify({
            "status": "error",
            "message": f"File not found: {str(fnf)}"
        }), 404
        
    except Exception as e:
        print(f"[ERROR] Unexpected error: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({
            "status": "error",
            "message": f"Unexpected error: {str(e)}"
        }), 500

@app.errorhandler(404)
def not_found(e):
    return jsonify({
        "status": "error",
        "message": "Endpoint not found"
    }), 404

@app.errorhandler(500)
def internal_error(e):
    return jsonify({
        "status": "error",
        "message": "Internal server error"
    }), 500

if __name__ == '__main__':
    print("=" * 60)
    print("NCEL PDF Generation Service Starting...")
    print(f"Template file: {TEMPLATE_FILE}")
    print(f"Temp directory: {TEMP_OUTPUT_DIR}")
    print("=" * 60)
    app.run(debug=True, host='0.0.0.0', port=5000)
import base64
import os
from flask import Flask, request, jsonify
from pdfGenerationByDocx import DocxToPdfConverter

app = Flask(__name__)

# Temp output directory
TEMP_OUTPUT_DIR = 'temp_outputs'
os.makedirs(TEMP_OUTPUT_DIR, exist_ok=True)

def validate_payload(data):
    """Validate the incoming payload structure"""
    if not isinstance(data, dict):
        return False, "Payload must be a JSON object"

    required_sections = ['po_details', 'vendor', 'metadata', 'items']
    missing_sections = [s for s in required_sections if s not in data]
    if missing_sections:
        return False, f"Missing required sections: {', '.join(missing_sections)}"

    items = data.get('items', [])
    if not isinstance(items, list) or len(items) == 0:
        return False, "'items' must be a non-empty list"

    required_item_fields = ['item_code', 'item_description', 'hsn_code', 
                            'qty_mt', 'rate_per_mt', 'amount', 'gst_amount', 'gross_amount']
    for idx, item in enumerate(items):
        missing = [f for f in required_item_fields if f not in item]
        if missing:
            return False, f"Item at index {idx} missing fields: {', '.join(missing)}"

    return True, "Valid"

@app.route('/files/pdf/generate', methods=['POST'])
def generate_pdf():
    try:
        print("[DEBUG] ========== Starting PDF generation request ==========")
        
        data = request.get_json()
        if not data:
            return jsonify({"status": "error", "message": "No JSON data provided"}), 400
        
        is_valid, validation_message = validate_payload(data)
        if not is_valid:
            return jsonify({"status": "error", "message": validation_message}), 400
        
        # Generate PDF without template
        pdf_generator = DocxToPdfConverter(data)
        pdf_buffer = pdf_generator.generate_pdf()
        if not pdf_buffer:
            return jsonify({"status": "error", "message": "PDF generation failed - empty buffer"}), 500
        
        # Save PDF locally
        po_number = data.get('po_details', {}).get('po_number', 'unknown_po')
        temp_pdf_path = os.path.join(TEMP_OUTPUT_DIR, f"{po_number}.pdf")
        with open(temp_pdf_path, 'wb') as f:
            f.write(pdf_buffer)
        
        response_data = {
            "status": "success",
            "message": "PDF generated successfully",
            "data": {
                "pdf": base64.b64encode(pdf_buffer).decode('utf-8'),
                "size_bytes": len(pdf_buffer),
                "po_number": po_number
            }
        }
        print("[DEBUG] ========== PDF generation completed successfully ==========")
        return jsonify(response_data), 200

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"status": "error", "message": str(e)}), 500

@app.errorhandler(404)
def not_found(e):
    return jsonify({"status": "error", "message": "Endpoint not found"}), 404

@app.errorhandler(500)
def internal_error(e):
    return jsonify({"status": "error", "message": "Internal server error"}), 500

if __name__ == '__main__':
    print("=" * 60)
    print("NCEL PDF Generation Service Starting...")
    print(f"Temp directory: {TEMP_OUTPUT_DIR}")
    print("=" * 60)
    app.run(debug=True, host='0.0.0.0', port=5000)

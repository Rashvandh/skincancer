import os
import json
from flask import Flask, render_template, request, jsonify, flash, redirect, url_for, send_file
from werkzeug.utils import secure_filename
from PIL import Image
import numpy as np
from tensorflow.keras.models import load_model
from tensorflow.keras.preprocessing.image import img_to_array
import base64
from io import BytesIO
from docx import Document
from docx.shared import Inches
import tempfile
from datetime import datetime

app = Flask(__name__)
app.secret_key = 'your-secret-key-here'
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'bmp'}

try:
    model = load_model("cancer_stage_classifier.h5")
    print("✅ Model loaded successfully!")
except Exception as e:
    print(f"❌ Error loading model: {e}")
    model = None

try:
    with open("class_indices.json", "r") as f:
        class_indices = json.load(f)
    class_names = list(class_indices.keys())
    print("✅ Class indices loaded successfully!")
except Exception as e:
    print(f"❌ Error loading class indices: {e}")
class_names = [
    "Cancerous_Stage_1", "Cancerous_Stage_2", "Cancerous_Stage_3", "Cancerous_Stage_4",
    "NonCancerous_Stage_1", "NonCancerous_Stage_2", "NonCancerous_Stage_3", "NonCancerous_Stage_4"
]

precaution_steps = {
    "Cancerous_Stage_1": "Early detection is crucial. Consult a dermatologist immediately for biopsy and further testing.",
    "Cancerous_Stage_2": "Begin treatment planning with your dermatologist. Early intervention improves outcomes significantly.",
    "Cancerous_Stage_3": "Immediate medical attention required. Prepare for treatment options including surgery and therapy.",
    "Cancerous_Stage_4": "Urgent medical intervention needed. Consult with oncology specialists for comprehensive treatment plan.",
    "NonCancerous_Stage_1": "Monitor the lesion for any changes. Regular skin checks recommended.",
    "NonCancerous_Stage_2": "Continue monitoring. Apply any prescribed treatments and report changes to your doctor.",
    "NonCancerous_Stage_3": "Schedule follow-up with dermatologist. Document any changes or new symptoms.",
    "NonCancerous_Stage_4": "Regular monitoring advised. Get clinical confirmation to ensure benign nature."
}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def preprocess_image(image_path):
    try:
        img = Image.open(image_path).convert('RGB')
        img_resized = img.resize((128, 128))
        img_array = img_to_array(img_resized)
        img_array = img_array / 255.0
        img_array = np.expand_dims(img_array, axis=0)
        return img_array, img
    except Exception as e:
        print(f"Error preprocessing image: {e}")
        return None, None

def generate_word_report(results_data):
    """Generate a Word document report with all uploaded images and results"""
    try:
        doc = Document()
        
        # Title
        title = doc.add_heading('Skin Cancer Classification Report', 0)
        title.alignment = 1  # Center alignment
        
        # Report metadata
        doc.add_paragraph(f'Report Generated: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
        doc.add_paragraph(f'Total Images Analyzed: {len(results_data)}')
        doc.add_paragraph('')
        
        # Summary statistics
        doc.add_heading('Summary Statistics', level=1)
        cancerous_count = sum(1 for result in results_data if result['is_cancerous'])
        non_cancerous_count = len(results_data) - cancerous_count
        
        summary_table = doc.add_table(rows=1, cols=2)
        summary_table.style = 'Table Grid'
        hdr_cells = summary_table.rows[0].cells
        hdr_cells[0].text = 'Category'
        hdr_cells[1].text = 'Count'
        
        row_cells = summary_table.add_row().cells
        row_cells[0].text = 'Cancerous Lesions'
        row_cells[1].text = str(cancerous_count)
        
        row_cells = summary_table.add_row().cells
        row_cells[0].text = 'Non-Cancerous Lesions'
        row_cells[1].text = str(non_cancerous_count)
        
        doc.add_paragraph('')
        
        # Individual image results
        doc.add_heading('Detailed Analysis Results', level=1)
        
        for i, result in enumerate(results_data, 1):
            doc.add_heading(f'Image {i}: {result["filename"]}', level=2)
            
            # Add image to document
            try:
                # Convert base64 image back to file for Word document
                img_data = base64.b64decode(result['image'])
                img_temp = BytesIO(img_data)
                img_temp.seek(0)
                
                # Save temporary image file
                with tempfile.NamedTemporaryFile(delete=False, suffix='.jpg') as tmp_file:
                    tmp_file.write(img_temp.read())
                    tmp_file_path = tmp_file.name
                
                # Add image to document
                doc.add_picture(tmp_file_path, width=Inches(3))
                
                # Clean up temporary file
                os.unlink(tmp_file_path)
                
            except Exception as e:
                doc.add_paragraph(f'[Image could not be embedded: {str(e)}]')
            
            # Add analysis results
            results_table = doc.add_table(rows=1, cols=2)
            results_table.style = 'Table Grid'
            hdr_cells = results_table.rows[0].cells
            hdr_cells[0].text = 'Parameter'
            hdr_cells[1].text = 'Value'
            
            # Classification
            row_cells = results_table.add_row().cells
            row_cells[0].text = 'Classification'
            row_cells[1].text = result['predicted_class']
            
            # Confidence
            row_cells = results_table.add_row().cells
            row_cells[0].text = 'Confidence'
            row_cells[1].text = f"{result['confidence']:.2%}"
            
            # Stage
            row_cells = results_table.add_row().cells
            row_cells[0].text = 'Stage'
            row_cells[1].text = result['stage']
            
            # Recommendation
            row_cells = results_table.add_row().cells
            row_cells[0].text = 'Recommendation'
            row_cells[1].text = result['precaution']
            
            doc.add_paragraph('')
        
        # Medical disclaimer
        doc.add_heading('Important Medical Disclaimer', level=1)
        disclaimer_text = """
        This report is generated by an artificial intelligence system for educational and screening purposes only. 
        The analysis provided should NOT be considered as a definitive medical diagnosis.
        
        IMPORTANT:
        - Always consult with a qualified healthcare professional for proper medical evaluation
        - This AI system is not a substitute for professional medical advice
        - Any suspicious skin lesions should be examined by a dermatologist
        - Early detection and professional medical consultation are crucial for proper treatment
        
        The developers of this system are not responsible for any medical decisions made based on these results.
        """
        doc.add_paragraph(disclaimer_text)
        
        # Save document to temporary file
        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp_file:
            doc.save(tmp_file.name)
            return tmp_file.name
            
    except Exception as e:
        print(f"Error generating Word report: {e}")
        return None

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'files[]' not in request.files:
        return jsonify({'error': 'No files part'}), 400
    
    files = request.files.getlist('files[]')
    if not files or files[0].filename == '':
        return jsonify({'error': 'No files selected'}), 400
    
    results = []
    uploaded_files = []
    
    try:
        for file in files:
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file.save(filepath)
                uploaded_files.append(filepath)
                
                img_array, original_img = preprocess_image(filepath)
                
                if img_array is None:
                    results.append({
                        'filename': filename,
                        'error': 'Error processing image'
                    })
                    continue
                
                if model is not None:
                    prediction = model.predict(img_array)
                    predicted_class_idx = np.argmax(prediction)
                    confidence = float(np.max(prediction))
                    predicted_class = class_names[predicted_class_idx]
                    precaution = precaution_steps.get(predicted_class, "Consult a healthcare professional.")
                    
                    # Convert image to base64 for storage
                    buffered = BytesIO()
                    original_img.save(buffered, format="JPEG")
                    img_str = base64.b64encode(buffered.getvalue()).decode()
                    
                    results.append({
                        'filename': filename,
                        'predicted_class': predicted_class,
                        'confidence': confidence,
                        'precaution': precaution,
                        'image': img_str,
                        'is_cancerous': 'Cancerous' in predicted_class,
                        'stage': predicted_class.split('_')[-1] if '_' in predicted_class else 'Unknown'
                    })
                else:
                    results.append({
                        'filename': filename,
                        'error': 'Model not loaded'
                    })
            else:
                results.append({
                    'filename': file.filename if file.filename else 'Unknown',
                    'error': 'Invalid file type'
                })
        
        # Clean up uploaded files
        for filepath in uploaded_files:
            try:
                os.remove(filepath)
            except:
                pass
        
        return jsonify({
            'success': True,
            'results': results,
            'total_images': len(files)
        })
        
    except Exception as e:
        print(f"Error processing uploads: {e}")
        # Clean up any remaining files
        for filepath in uploaded_files:
            try:
                os.remove(filepath)
            except:
                pass
        return jsonify({'error': f'Error processing images: {str(e)}'}), 500

@app.route('/generate-report', methods=['POST'])
def generate_report():
    try:
        data = request.get_json()
        results_data = data.get('results', [])
        
        if not results_data:
            return jsonify({'error': 'No results data provided'}), 400
        
        # Generate Word document
        report_path = generate_word_report(results_data)
        
        if report_path:
            # Send file and then delete it
            response = send_file(
                report_path,
                as_attachment=True,
                download_name=f'skin_cancer_analysis_report_{datetime.now().strftime("%Y%m%d_%H%M%S")}.docx',
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
            
            # Schedule file deletion after response is sent
            @response.call_on_close
            def cleanup():
                try:
                    os.unlink(report_path)
                except:
                    pass
            
            return response
        else:
            return jsonify({'error': 'Failed to generate report'}), 500
            
    except Exception as e:
        print(f"Error generating report: {e}")
        return jsonify({'error': f'Error generating report: {str(e)}'}), 500

@app.route('/about')
def about():
    return render_template('about.html')

@app.route('/api/health')
def health_check():
    return jsonify({
        'status': 'healthy',
        'model_loaded': model is not None,
        'classes_available': len(class_names)
    })

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)

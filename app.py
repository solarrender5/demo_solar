import os
import zipfile
import io
import base64
import tempfile
import subprocess
import platform
import glob
import shutil
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from flask import Flask, render_template, request, send_file, session, redirect, url_for, flash
from docx import Document
from docx.shared import Inches, RGBColor
from PIL import Image

app = Flask(__name__)

# --- SECURITY CONFIGURATION ---
app.secret_key = 'super_secret_key_change_this_in_production'

# --- HARDCODED CREDENTIALS ---
ADMIN_USER = "demo"
ADMIN_PASS = "demo@2026"

INPUT_FOLDER = 'input_docs'

# --- LIBREOFFICE PATH ---
def get_libreoffice_command():
    system = platform.system()
    if system == 'Windows':
        paths = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
        for p in paths:
            if os.path.exists(p): return p
        return "soffice"
    else:
        return "libreoffice"

# --- HELPER FUNCTIONS ---
def format_date_ddmmyyyy(iso_date):
    if not iso_date: return ""
    try:
        date_obj = datetime.strptime(iso_date, '%Y-%m-%d')
        return date_obj.strftime('%d-%m-%Y')
    except ValueError:
        return iso_date

def process_base64_image(base64_string):
    try:
        if "," in base64_string:
            base64_string = base64_string.split(",")[1]
        img_data = base64.b64decode(base64_string)
        img_stream = io.BytesIO(img_data)
        img = Image.open(img_stream)
        
        base_width = 1080
        w_percent = (base_width / float(img.size[0]))
        h_size = int((float(img.size[1]) * float(w_percent)))
        img_resized = img.resize((base_width, h_size), Image.Resampling.LANCZOS)
        
        output_stream = io.BytesIO()
        img_resized.save(output_stream, format='JPEG', quality=90)
        output_stream.seek(0)
        return output_stream
    except Exception as e:
        print(f"Base64 Image processing failed: {e}")
        return None

def process_paragraph(paragraph, context, images):
    replacement_happened = False
    for run in paragraph.runs:
        if '{' in run.text and '}' in run.text:
            for key, value in context.items():
                placeholder = "{" + key + "}"
                if "image" in key: continue
                if placeholder in run.text:
                    if value is None: value = ""
                    run.text = run.text.replace(placeholder, str(value))
                    run.font.bold = True
                    run.font.highlight_color = None
                    run.font.color.rgb = RGBColor(0, 0, 0)
                    replacement_happened = True
    if replacement_happened:
        for run in paragraph.runs:
            run.font.highlight_color = None

    for key, image_stream in images.items():
        placeholder = "{" + key + "}"
        if placeholder in paragraph.text:
            for run in paragraph.runs:
                if placeholder in run.text:
                    run.text = run.text.replace(placeholder, "")
                    run.font.highlight_color = None
                    
                    if "signature" in key: 
                        width_size = Inches(1.3)
                    elif "aadhar" in key: 
                        width_size = Inches(4.0)
                    else: 
                        width_size = Inches(1.5)
                        
                    try:
                        # Create a fresh copy of the stream for this specific insertion
                        img_copy = io.BytesIO(image_stream.getvalue())
                        run.add_picture(img_copy, width=width_size)
                    except Exception as e:
                        print(f"Error adding image {key}: {e}")

def generate_single_docx(file_info, context, images, output_dir):
    """
    Worker function to process a single DOCX file and save it to disk.
    """
    input_name, output_base = file_info
    input_path = os.path.join(INPUT_FOLDER, input_name)
    output_path = os.path.join(output_dir, f"{output_base}.docx")
    
    if not os.path.exists(input_path):
        return None

    try:
        doc = Document(input_path)
        for paragraph in doc.paragraphs:
            process_paragraph(paragraph, context, images)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        process_paragraph(paragraph, context, images)
        
        doc.save(output_path)
        return output_path
    except Exception as e:
        print(f"Error processing {input_name}: {e}")
        return None

def batch_convert_to_pdf(folder_path):
    """
    Converts ALL .docx files in the given folder to PDF using ONE LibreOffice instance.
    """
    try:
        lo_command = get_libreoffice_command()
        
        docx_files = glob.glob(os.path.join(folder_path, "*.docx"))
        if not docx_files:
            return

        cmd = [lo_command, '--headless', '--convert-to', 'pdf', '--outdir', folder_path] + docx_files
        
        use_shell = True if platform.system() == 'Windows' else False
        
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, shell=use_shell)
        
    except Exception as e:
        print(f"Batch LibreOffice Conversion Failed: {e}")

# --- AUTH ROUTES ---
@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        user_id = request.form.get('user_id')
        password = request.form.get('password')
        if user_id == ADMIN_USER and password == ADMIN_PASS:
            session['logged_in'] = True
            return redirect(url_for('index'))
        else:
            flash('Invalid ID or Password', 'danger')
    return render_template('login.html')

@app.route('/logout')
def logout():
    session.pop('logged_in', None)
    return redirect(url_for('login'))

# --- MAIN ROUTE ---
@app.route('/', methods=['GET', 'POST'])
def index():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    if request.method == 'POST':
        raw_context = request.form.to_dict()
        context = raw_context.copy()
        download_format = request.form.get('download_format', 'docx')

        context['today_date'] = datetime.now().strftime('%d-%m-%Y')

        # Date formatting
        date_fields = ['annexure_agreement_date', 'installation_date(dd-mm-yyyy)', 
                       'performance_check_date(dd-mm-yyyy)', 'agreement_date', 'self_declaration_date',
                       'meter_testing_date'] # Added new date field
        for date_key in date_fields:
            if date_key in context:
                context[date_key] = format_date_ddmmyyyy(context[date_key])

        # Field mapping
        if not context.get('solar_capacity'): context['solar_capacity'] = context.get('capacity_solar_pv', '')
        if not context.get('agreement_solar_inverter_make'): context['agreement_solar_inverter_make'] = context.get('wcr_make_model_num_inverter', '')
        if not context.get('agreement_solar_inverter_model'): context['agreement_solar_inverter_model'] = context.get('wcr_make_model_num_inverter', '')
        if not context.get('agreement_solar_inverter_rating'): context['agreement_solar_inverter_rating'] = context.get('wcr_pcu_rating', '')
        if not context.get('agreement_module_make'): context['agreement_module_make'] = context.get('make_of_module', '')
        if not context.get('agreement_module_capacity'): context['agreement_module_capacity'] = context.get('wattage_per_module', '')

        # Image processing
        images = {}
        sig_base64 = request.form.get('consumer_signature_base64')
        if sig_base64:
            processed_sig = process_base64_image(sig_base64)
            if processed_sig:
                images['consumer_signature_image'] = processed_sig
                images['consumer_signature'] = processed_sig 

        aadhar_base64 = request.form.get('consumer_aadhar_base64')
        if aadhar_base64:
            processed_aadhar = process_base64_image(aadhar_base64)
            if processed_aadhar:
                images['consumer_aadhar_image'] = processed_aadhar

        # Updated Files Map with 6 Documents
        files_map = [
            ("work_completion.docx", "1_Work_Completion_Report"),
            ("net_metering.docx", "2_Net_Metering_Agreement"),
            ("commissioning_report.docx", "3_Commissioning_Report"),
            ("model_agreement.docx", "4_Model_Agreement"),
            ("meter_testing.docx", "5_Meter_Testing_Letter") # New File
        ]

        clean_name = context.get('consumer_name', 'Client').replace(" ", "_")
        clean_number = context.get('consumer_number', '000')
        today_str = datetime.now().strftime('%d-%m-%Y')
        zip_filename = f"{clean_name}_{clean_number}_{today_str}.zip"

        # --- GENERATION PROCESS ---
        zip_buffer = io.BytesIO()

        with tempfile.TemporaryDirectory() as temp_dir:
            
            # 1. Generate DOCX
            with ThreadPoolExecutor(max_workers=5) as executor:
                futures = []
                for file_info in files_map:
                    futures.append(executor.submit(generate_single_docx, file_info, context, images, temp_dir))
                
                for future in futures:
                    future.result()

            # 2. Batch Convert to PDF (if requested)
            if download_format == 'both':
                batch_convert_to_pdf(temp_dir)

            # 3. Zip files
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
                for _, output_base in files_map:
                    docx_path = os.path.join(temp_dir, f"{output_base}.docx")
                    if os.path.exists(docx_path):
                        zip_file.write(docx_path, f"{output_base}.docx")
                
                if download_format == 'both':
                    for _, output_base in files_map:
                        pdf_path = os.path.join(temp_dir, f"{output_base}.pdf")
                        if os.path.exists(pdf_path):
                            zip_file.write(pdf_path, f"{output_base}.pdf")
                        else:
                             zip_file.writestr(f"ERROR_PDF_{output_base}.txt", "PDF Conversion failed.")

        zip_buffer.seek(0)
        return send_file(zip_buffer, mimetype="application/zip", as_attachment=True, download_name=zip_filename)

    return render_template('index.html')

if __name__ == '__main__':
    import webbrowser
    from threading import Timer
    
    def open_browser():
        webbrowser.open_new("http://127.0.0.1:5000")

    Timer(1, open_browser).start()
    app.run(port=5000,debug=True)
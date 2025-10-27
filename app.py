from flask import Flask, render_template, request, redirect, url_for, flash, send_file, session, jsonify
import os
import pandas as pd
import numpy as np
import re
from datetime import datetime
import tempfile
import shutil
import time
import traceback
import pythoncom
import win32com.client as win32
from werkzeug.utils import secure_filename
from flask_session import Session
import threading
import subprocess
import sys

app = Flask(__name__)
app.secret_key = 'your-secret-key-change-in-production-please'

# Configure session
app.config['SESSION_TYPE'] = 'filesystem'
app.config['SESSION_FILE_DIR'] = 'instance'
Session(app)

# Configure upload folder
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# Create necessary directories
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs('instance', exist_ok=True)

# Your existing constants and functions
AMP_COL = 4
DESC_COL = 2
QTY_COL = 29
LENGTH_COL = 30
AMP_RE = re.compile(r"^[1-9]\d{2,4}A\*?$")

def _to_str(x):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    return str(x).strip()

def get_boq_number(filepath: str):
    """Extract BOQ number from SPEC sheet cell D13"""
    try:
        spec_df = pd.read_excel(filepath, sheet_name="SPEC", header=None, dtype=object)
        if spec_df.shape[0] > 12 and spec_df.shape[1] > 3:
            boq_value = _to_str(spec_df.iloc[12, 3])
            return boq_value if boq_value else "N/A"
        return "N/A"
    except Exception as e:
        print(f"Error getting BOQ number: {e}")
        return "N/A"

def summarize_excel(filepath: str):
    """Process Excel file and extract meter run data"""
    try:
        xls = pd.ExcelFile(filepath)
        sheets = [s for s in xls.sheet_names if s.strip().upper() != "SPEC"]
        boq_number = get_boq_number(filepath)
        
        results = {}               
        current_amp = None
        
        total_length_all = 0.0
        total_joints_all = 0

        for sheet in sheets:
            df = pd.read_excel(filepath, sheet_name=sheet, header=None, dtype=object)
            for row in df.itertuples(index=False, name=None):
                amp_cell = _to_str(row[AMP_COL]) if len(row) > AMP_COL else ""
                if AMP_RE.match(amp_cell):
                    amp_clean = amp_cell.replace("*", "").strip()
                    current_amp = amp_clean
                    results.setdefault(current_amp, {"length": 0.0, "joints": 0})
                    continue

                if current_amp is None:
                    continue

                desc = _to_str(row[DESC_COL]) if len(row) > DESC_COL else ""
                qty  = pd.to_numeric(row[QTY_COL], errors="coerce") if len(row) > QTY_COL else np.nan
                lng  = pd.to_numeric(row[LENGTH_COL], errors="coerce") if len(row) > LENGTH_COL else np.nan

                if desc.upper() == "TOTAL" and pd.notna(lng):
                    length_value = float(lng)
                    results[current_amp]["length"] += length_value
                    total_length_all += length_value

                if "JOINT SET" in desc.upper() and pd.notna(qty):
                    joints_value = int(qty)
                    results[current_amp]["joints"] += joints_value
                    total_joints_all += joints_value

        return results, total_length_all, total_joints_all, boq_number
    except Exception as e:
        print(f"Error summarizing Excel: {e}")
        raise

def open_file(file_path):
    """Open a file with the default application"""
    try:
        if not os.path.exists(file_path):
            print(f"File does not exist: {file_path}")
            return False
        
        normalized_path = os.path.normpath(file_path)
        
        if sys.platform == 'win32':
            try:
                os.startfile(normalized_path)
                return True
            except Exception as e1:
                print(f"os.startfile failed: {e1}")
                try:
                    subprocess.run(['cmd', '/c', 'start', '', normalized_path], check=True)
                    return True
                except Exception as e2:
                    print(f"subprocess start failed: {e2}")
                    try:
                        subprocess.run([normalized_path], check=True, shell=True)
                        return True
                    except Exception as e3:
                        print(f"subprocess direct path failed: {e3}")
                        return False
        elif sys.platform == 'darwin':
            subprocess.run(['open', normalized_path], check=True)
            return True
        else:
            subprocess.run(['xdg-open', normalized_path], check=True)
            return True
    except Exception as e:
        print(f"Error opening file: {e}")
        return False

# Routes
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """Handle file upload and processing"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file part'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No selected file'}), 400
    
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        
        # Ensure the upload directory exists
        os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
        
        file.save(filepath)
        
        try:
            results, total_length, total_joints, boq_number = summarize_excel(filepath)
            
            # Store results in session
            session['current_boq_path'] = filepath
            session['current_meter_run_data'] = {
                'results': results,
                'total_length': total_length,
                'total_joints': total_joints,
                'boq_number': boq_number
            }
            
            return jsonify({
                'success': True,
                'results': results,
                'total_length': total_length,
                'total_joints': total_joints,
                'boq_number': boq_number,
                'filename': filename
            })
        except Exception as e:
            # Clean up the uploaded file if processing failed
            if os.path.exists(filepath):
                os.remove(filepath)
            return jsonify({'error': f'Error processing file: {str(e)}'}), 500
    
    return jsonify({'error': 'Invalid file type'}), 400

@app.route('/generate_di', methods=['POST'])
def generate_di():
    """Generate Delivery Instruction document"""
    # Initialize COM for this thread
    pythoncom.CoInitialize()
    
    try:
        if 'current_boq_path' not in session:
            return jsonify({'error': 'No BOQ file processed yet'}), 400
        
        # Get the issued by name from the request
        data = request.get_json()
        issued_by = data.get('issued_by', '').strip()
        
        if not issued_by:
            return jsonify({'error': 'Please enter who issued this document'}), 400
        
        boq_path = session['current_boq_path']
        
        # Extract data from BOQ
        boq_df = pd.read_excel(boq_path, sheet_name='SPEC', header=None)
        full_customer = str(boq_df.iloc[5, 0]) if pd.notna(boq_df.iloc[5, 0]) else "CUSTOMER NAME"
        customer_name = full_customer.split('\n')[0] if '\n' in full_customer else full_customer
        project_name = str(boq_df.iloc[13, 3]) if pd.notna(boq_df.iloc[13, 3]) else "PROJECT NAME"
        project_no = str(boq_df.iloc[12, 3]) if pd.notna(boq_df.iloc[12, 3]) else "PROJECT NO"
        instruction_date = datetime.now().strftime("%d/%m/%Y")
        
        # Get template path
        app_dir = os.path.dirname(os.path.abspath(__file__))
        excel_templates_dir = os.path.join(app_dir, "excel_templates")
        di_main_template = os.path.join(excel_templates_dir, "DI_MAIN_TEMPLATE.xlsx")
        
        if not os.path.exists(di_main_template):
            return jsonify({'error': 'DI template not found'}), 500
        
        # Create temporary file
        temp_dir = tempfile.gettempdir()
        temp_filename = os.path.join(temp_dir, f"DI_{project_no}_{int(time.time())}.xlsx")
        
        # Get the final save location
        boq_dir = os.path.dirname(boq_path)
        final_filename = os.path.join(boq_dir, f"DI ({project_no}).xlsx")
        
        # Copy template and modify
        shutil.copy2(di_main_template, temp_filename)
        
        # Modify the Excel file using win32com
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        try:
            wb = excel.Workbooks.Open(temp_filename)
            ws = wb.ActiveSheet
            
            # Fill in the data
            ws.Range("E6").Value = customer_name
            
            project_name_cell = ws.Range("E8")
            project_name_cell.Value = project_name
            # Adjust font size based on project name length
            if len(project_name) > 50:
                project_name_cell.Font.Size = 8
            elif len(project_name) > 35:
                project_name_cell.Font.Size = 9
            elif len(project_name) > 20:
                project_name_cell.Font.Size = 10
            project_name_cell.WrapText = True
            ws.Rows(8).AutoFit()
            
            ws.Range("E11").Value = project_no
            
            date_cell = ws.Range("O5")
            date_cell.Value = instruction_date
            date_cell.NumberFormat = "@"
            date_cell.Value = "'" + instruction_date
            
            # UPDATED: Fill in ONLY the name at cell O7 (without "Issued By:" prefix)
            issued_by_cell = ws.Range("O7")
            issued_by_cell.Value = issued_by
            issued_by_cell.NumberFormat = "@"
            
            wb.Save()
            wb.Close()
        finally:
            excel.Quit()
        
        # Open the file for review
        if open_file(temp_filename):
            # Return success with file paths for the save confirmation dialog
            return jsonify({
                'success': True,
                'temp_file': temp_filename,
                'final_file': final_filename,
                'file_type': 'Delivery Instruction (DI)',
                'message': 'DI file opened for review. Please check the Excel file and confirm if you want to save it.'
            })
        else:
            return jsonify({'error': 'Failed to open the DI file for review'}), 500
        
    except Exception as e:
        print(f"Error generating DI: {e}")
        traceback.print_exc()
        return jsonify({'error': f'Error generating DI: {str(e)}'}), 500
    finally:
        # Uninitialize COM for this thread
        pythoncom.CoUninitialize()

@app.route('/generate_crn', methods=['POST'])
def generate_crn():
    """Generate Change Request Notice document"""
    # Initialize COM for this thread
    pythoncom.CoInitialize()
    
    try:
        data = request.get_json()
        name = data.get('crn_name')
        change_type = data.get('crn_type')
        
        if not name:
            return jsonify({'error': 'Please enter your name for Change Request Notice generation.'}), 400
        
        if 'current_boq_path' not in session:
            return jsonify({'error': 'No BOQ file processed yet'}), 400
        
        boq_path = session['current_boq_path']
        
        # Extract data from BOQ
        boq_df = pd.read_excel(boq_path, sheet_name='SPEC', header=None)
        full_customer = str(boq_df.iloc[5, 0]) if pd.notna(boq_df.iloc[5, 0]) else "CUSTOMER NAME"
        customer_name = full_customer.split('\n')[0] if '\n' in full_customer else full_customer
        project_name = str(boq_df.iloc[13, 3]) if pd.notna(boq_df.iloc[13, 3]) else "PROJECT NAME"
        project_no = str(boq_df.iloc[12, 3]) if pd.notna(boq_df.iloc[12, 3]) else "PROJECT NO"
        instruction_date = datetime.now().strftime("%d/%m/%Y")
        
        # Get template path
        app_dir = os.path.dirname(os.path.abspath(__file__))
        excel_templates_dir = os.path.join(app_dir, "excel_templates")
        crn_template = os.path.join(excel_templates_dir, "CRN_TEMPLATE.xlsx")
        
        if not os.path.exists(crn_template):
            return jsonify({'error': 'CRN template not found'}), 500
        
        # Create temporary file
        temp_dir = tempfile.gettempdir()
        temp_filename = os.path.join(temp_dir, f"CRN_{project_no}_{int(time.time())}.xlsx")
        
        # Get the final save location
        boq_dir = os.path.dirname(boq_path)
        final_filename = os.path.join(boq_dir, f"CRN ({project_no}).xlsx")
        
        # Copy template and modify
        shutil.copy2(crn_template, temp_filename)
        
        # Modify the Excel file using win32com
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        try:
            wb = excel.Workbooks.Open(temp_filename)
            ws = wb.ActiveSheet
            
            # Fill in the data
            ws.Range("B7").Value = customer_name
            ws.Range("F7").Value = project_no
            
            project_name_cell = ws.Range("F8")
            project_name_cell.Value = project_name
            # Adjust font size based on project name length
            if len(project_name) > 50:
                project_name_cell.Font.Size = 8
            elif len(project_name) > 35:
                project_name_cell.Font.Size = 9
            elif len(project_name) > 20:
                project_name_cell.Font.Size = 10
            project_name_cell.WrapText = True
            
            ws.Range("A30").Value = f"Name: {name}"
            
            date_cell = ws.Range("A31")
            date_cell.Value = f"Date: {instruction_date}"
            date_cell.NumberFormat = "@"
            date_cell.Value = f"Date: {instruction_date}"
            
            # Set checkboxes based on change type
            checkmark = "✓"
            x_mark = "X"
            
            if change_type == "Customer Request":
                ws.Range("B12").Value = f"{checkmark} Customer Request"
                ws.Range("D12").Value = f"{x_mark} Internal Request"
                ws.Range("G12").Value = f"{x_mark} Other"
            elif change_type == "Internal Request":
                ws.Range("B12").Value = f"{x_mark} Customer Request"
                ws.Range("D12").Value = f"{checkmark} Internal Request"
                ws.Range("G12").Value = f"{x_mark} Other"
            else:
                ws.Range("B12").Value = f"{x_mark} Customer Request"
                ws.Range("D12").Value = f"{x_mark} Internal Request"
                ws.Range("G12").Value = f"{checkmark} Other"
            
            wb.Save()
            wb.Close()
        finally:
            excel.Quit()
        
        # Open the file for review
        if open_file(temp_filename):
            # Return success with file paths for the save confirmation dialog
            return jsonify({
                'success': True,
                'temp_file': temp_filename,
                'final_file': final_filename,
                'file_type': 'Change Request Notice (CRN)',
                'message': 'CRN file opened for review. Please check the Excel file and confirm if you want to save it.'
            })
        else:
            return jsonify({'error': 'Failed to open the CRN file for review'}), 500
        
    except Exception as e:
        print(f"Error generating CRN: {e}")
        traceback.print_exc()
        return jsonify({'error': f'Error generating CRN: {str(e)}'}), 500
    finally:
        # Uninitialize COM for this thread
        pythoncom.CoUninitialize()

@app.route('/save_file', methods=['POST'])
def save_file():
    """Save the temporary file to the final location"""
    try:
        data = request.get_json()
        temp_file = data.get('temp_file')
        final_file = data.get('final_file')
        save = data.get('save', False)
        
        if save and os.path.exists(temp_file):
            # Ensure the directory exists
            os.makedirs(os.path.dirname(final_file), exist_ok=True)
            
            # Copy the file to the final location
            shutil.copy2(temp_file, final_file)
            
            # Clean up the temporary file
            if os.path.exists(temp_file):
                os.remove(temp_file)
            
            return jsonify({
                'success': True,
                'message': f'File saved successfully to {final_file}',
                'file_path': final_file
            })
        else:
            # Clean up the temporary file if not saved
            if os.path.exists(temp_file):
                os.remove(temp_file)
            
            return jsonify({
                'success': True,
                'message': 'File discarded',
                'file_path': None
            })
            
    except Exception as e:
        print(f"Error saving file: {e}")
        traceback.print_exc()
        return jsonify({'error': f'Error saving file: {str(e)}'}), 500

@app.route('/check_templates')
def check_templates():
    """Debug route to check if template files exist"""
    app_dir = os.path.dirname(os.path.abspath(__file__))
    excel_templates_dir = os.path.join(app_dir, "excel_templates")
    di_template = os.path.join(excel_templates_dir, "DI_MAIN_TEMPLATE.xlsx")
    crn_template = os.path.join(excel_templates_dir, "CRN_TEMPLATE.xlsx")
    
    return {
        "di_template_exists": os.path.exists(di_template),
        "crn_template_exists": os.path.exists(crn_template),
        "di_template_path": di_template,
        "crn_template_path": crn_template,
        "templates_dir_exists": os.path.exists(excel_templates_dir)
    }

def allowed_file(filename):
    """Check if the file has an allowed extension"""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.errorhandler(413)
def too_large(e):
    """Handle file too large error"""
    return jsonify({'error': 'File is too large. Maximum size is 16MB.'}), 413

@app.errorhandler(500)
def internal_error(e):
    """Handle internal server errors"""
    return jsonify({'error': 'An internal server error occurred.'}), 500

if __name__ == '__main__':
    # Create excel_templates directory if it doesn't exist
    app_dir = os.path.dirname(os.path.abspath(__file__))
    excel_templates_dir = os.path.join(app_dir, "excel_templates")
    os.makedirs(excel_templates_dir, exist_ok=True)
    
    print("Starting BOQ Processor Web Application...")
    print(f"Excel templates directory: {excel_templates_dir}")
    print("Please ensure CRN_TEMPLATE.xlsx and DI_MAIN_TEMPLATE.xlsx are in the excel_templates directory")
    
    # Initialize COM for the main thread
    pythoncom.CoInitialize()
    
    try:
        app.run(debug=True, host='0.0.0.0', port=5000, threaded=True)
    finally:
        # Uninitialize COM when the app shuts down
        pythoncom.CoUninitialize()
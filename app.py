import os
import logging
import shutil
import zipfile
from datetime import datetime, timedelta
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, jsonify, make_response
from werkzeug.utils import secure_filename
import pandas as pd
from pathlib import Path
import math
from io import BytesIO
from ftp_processor import process_ftp_file
from excel_processor import ExcelProcessor

# Set up logging
logging.basicConfig(level=logging.DEBUG)

# Create the app
app = Flask(__name__)
app.secret_key = os.environ.get("SESSION_SECRET", "financial-doc-manager-secret-key")

# Configuration
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['EXPORT_FOLDER'] = 'exports'
app.config['BALANCES_FOLDER'] = 'balances'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# Allowed file extensions
ALLOWED_EXTENSIONS = {'xlsx', 'xls', 'csv', 'pdf', 'doc', 'docx', 'png', 'jpg', 'jpeg'}

# Create necessary directories
for folder in [app.config['UPLOAD_FOLDER'], app.config['EXPORT_FOLDER'], app.config['BALANCES_FOLDER']]:
    os.makedirs(folder, exist_ok=True)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def get_desktop_path():
    """Get the user's desktop path"""
    import platform
    system = platform.system()

    if system == "Windows":
        # Windows desktop path
        return os.path.join(os.path.expanduser("~"), "Desktop")
    elif system == "Darwin":  # macOS
        return os.path.join(os.path.expanduser("~"), "Desktop")
    else:  # Linux and others
        # Try common desktop locations
        desktop_paths = [
            os.path.join(os.path.expanduser("~"), "Desktop"),
            os.path.join(os.path.expanduser("~"), "desktop"),
            os.path.expanduser("~")  # Fallback to home directory
        ]
        for path in desktop_paths:
            if os.path.exists(path):
                return path
        return os.path.expanduser("~")  # Ultimate fallback

def get_folder_size(folder_path):
    """Calculate folder size in human readable format"""
    total_size = 0
    for dirpath, dirnames, filenames in os.walk(folder_path):
        for filename in filenames:
            filepath = os.path.join(dirpath, filename)
            if os.path.exists(filepath):
                total_size += os.path.getsize(filepath)

    # Convert to human readable format
    for unit in ['B', 'KB', 'MB', 'GB']:
        if total_size < 1024.0:
            return f"{total_size:.1f} {unit}"
        total_size /= 1024.0
    return f"{total_size:.1f} TB"

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/document_manager')
def document_manager():
    # Get list of organized document folders from both exports and desktop
    organized_folders = []

    # Check exports folder (for backward compatibility and ZIP downloads)
    export_dir = app.config['EXPORT_FOLDER']
    if os.path.exists(export_dir):
        for item in os.listdir(export_dir):
            item_path = os.path.join(export_dir, item)
            if os.path.isdir(item_path) and item.startswith('organized_documents_'):
                # Get folder info
                creation_time = os.path.getctime(item_path)
                creation_date = datetime.fromtimestamp(creation_time).strftime('%Y-%m-%d %H:%M')

                # Count files in folder
                file_count = 0
                for root, dirs, files in os.walk(item_path):
                    file_count += len(files)

                organized_folders.append({
                    'name': item,
                    'display_name': item.replace('organized_documents_', 'Documents ').replace('_', ' '),
                    'creation_date': creation_date,
                    'file_count': file_count,
                    'size': get_folder_size(item_path),
                    'location': 'Export Folder'
                })

    # Check desktop folder (primary location for new folders)
    desktop_path = get_desktop_path()
    if os.path.exists(desktop_path):
        try:
            for item in os.listdir(desktop_path):
                item_path = os.path.join(desktop_path, item)
                if os.path.isdir(item_path) and item.startswith('organized_documents_'):
                    # Get folder info
                    creation_time = os.path.getctime(item_path)
                    creation_date = datetime.fromtimestamp(creation_time).strftime('%Y-%m-%d %H:%M')

                    # Count files in folder
                    file_count = 0
                    for root, dirs, files in os.walk(item_path):
                        file_count += len(files)

                    organized_folders.append({
                        'name': item,
                        'display_name': item.replace('organized_documents_', 'Documents ').replace('_', ' '),
                        'creation_date': creation_date,
                        'file_count': file_count,
                        'size': get_folder_size(item_path),
                        'location': 'Desktop'
                    })
        except PermissionError:
            # If we can't access desktop, that's ok, just continue
            pass

    # Sort by creation time (newest first)
    organized_folders.sort(key=lambda x: x['creation_date'], reverse=True)

    return render_template('document_manager.html', organized_folders=organized_folders)



@app.route('/upload_excel', methods=['POST'])
def upload_excel():
    if 'file' not in request.files:
        flash('No file selected', 'error')
        return redirect(url_for('document_manager'))

    file = request.files['file']
    if file.filename == '':
        flash('No file selected', 'error')
        return redirect(url_for('document_manager'))

    if file and file.filename and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"{timestamp}_{filename}"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        try:
            # Read the Excel file
            df = pd.read_excel(filepath)

            # Check if required columns exist
            required_columns = ['Name', 'EC Number']
            missing_columns = [col for col in required_columns if col not in df.columns]

            if missing_columns:
                flash(f'Missing required columns: {", ".join(missing_columns)}', 'error')
                os.remove(filepath)
                return redirect(url_for('document_manager'))

            # Add default columns if they don't exist
            if 'PAYSLIP' not in df.columns:
                df['PAYSLIP'] = 'N'
            if 'SELFIE' not in df.columns:
                df['SELFIE'] = 'N'

            # Create main client folders on desktop
            desktop_path = get_desktop_path()
            main_folder_name = f'Client_Folders_{timestamp}'
            main_folder_path = os.path.join(desktop_path, main_folder_name)
            os.makedirs(main_folder_path, exist_ok=True)

            # Create individual client folders
            folders_created = 0
            for _, client in df.iterrows():
                client_name = str(client['Name']).strip()
                ec_number = str(client['EC Number']).strip()
                client_folder_name = f"{client_name}_{ec_number}"
                client_folder_path = os.path.join(main_folder_path, client_folder_name)
                os.makedirs(client_folder_path, exist_ok=True)
                folders_created += 1

            # Save client data to balances folder
            balances_file = os.path.join(app.config['BALANCES_FOLDER'], f'clients_{timestamp}.xlsx')
            df.to_excel(balances_file, index=False)

            flash(f'Successfully uploaded {len(df)} client records and created {folders_created} folders on Desktop in: {main_folder_name}', 'success')

        except Exception as e:
            flash(f'Error processing Excel file: {str(e)}', 'error')
            if os.path.exists(filepath):
                os.remove(filepath)

    else:
        flash('Invalid file type. Please upload an Excel file.', 'error')

    return redirect(url_for('document_manager'))

@app.route('/organize_documents', methods=['POST'])
def organize_documents():
    documents_path = request.form.get('documents_path')

    if not documents_path or not os.path.exists(documents_path):
        flash('Invalid documents path', 'error')
        return redirect(url_for('document_manager'))

    try:
        # Get the latest client data
        balances_files = [f for f in os.listdir(app.config['BALANCES_FOLDER']) if f.startswith('clients_') and f.endswith('.xlsx')]
        if not balances_files:
            flash('No client data found. Please upload an Excel file first.', 'error')
            return redirect(url_for('document_manager'))

        latest_file = max(balances_files, key=lambda x: os.path.getctime(os.path.join(app.config['BALANCES_FOLDER'], x)))
        df = pd.read_excel(os.path.join(app.config['BALANCES_FOLDER'], latest_file))

        # Create output directory on desktop
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        folder_name = f'organized_documents_{timestamp}'
        desktop_path = get_desktop_path()
        output_dir = os.path.join(desktop_path, folder_name)
        os.makedirs(output_dir, exist_ok=True)

        organized_count = 0
        unmatched_dir = os.path.join(output_dir, 'Unmatched')
        os.makedirs(unmatched_dir, exist_ok=True)

        # Process each file in the documents directory
        for filename in os.listdir(documents_path):
            if os.path.isfile(os.path.join(documents_path, filename)):
                matched = False

                # Try to match by EC number first, then by full name
                for _, client in df.iterrows():
                    client_name = str(client['Name']).strip()
                    client_name_lower = client_name.lower()
                    ec_number = str(client['EC Number']).strip()
                    filename_lower = filename.lower()

                    # Method 1: Try EC number match first (most reliable)
                    if ec_number and ec_number in filename:
                        # Create client folder
                        client_folder = os.path.join(output_dir, f"{client['Name']}_{client['EC Number']}")
                        os.makedirs(client_folder, exist_ok=True)

                        # Copy file to client folder
                        shutil.copy2(os.path.join(documents_path, filename), client_folder)
                        organized_count += 1
                        matched = True
                        break

                    # Method 2: Try full name match (e.g., "Mushure Martin")
                    elif client_name_lower in filename_lower:
                        # Create client folder
                        client_folder = os.path.join(output_dir, f"{client['Name']}_{client['EC Number']}")
                        os.makedirs(client_folder, exist_ok=True)

                        # Copy file to client folder
                        shutil.copy2(os.path.join(documents_path, filename), client_folder)
                        organized_count += 1
                        matched = True
                        break

                    # Method 3: Try reversed name match (e.g., "Martin Mushure" for "Mushure Martin")
                    name_parts = [part.strip() for part in client_name.split() if len(part.strip()) > 2]
                    if len(name_parts) >= 2:
                        reversed_name = " ".join(reversed(name_parts)).lower()
                        if reversed_name in filename_lower:
                            # Create client folder
                            client_folder = os.path.join(output_dir, f"{client['Name']}_{client['EC Number']}")
                            os.makedirs(client_folder, exist_ok=True)

                            # Copy file to client folder
                            shutil.copy2(os.path.join(documents_path, filename), client_folder)
                            organized_count += 1
                            matched = True
                            break

                if not matched:
                    shutil.copy2(os.path.join(documents_path, filename), unmatched_dir)

        # Create ZIP file on desktop as well
        zip_filename = f'organized_documents_{timestamp}.zip'
        zip_path = os.path.join(desktop_path, zip_filename)

        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for root, dirs, files in os.walk(output_dir):
                for file in files:
                    file_path = os.path.join(root, file)
                    arcname = os.path.relpath(file_path, output_dir)
                    zipf.write(file_path, arcname)

        # Also create a copy in exports folder for web download
        export_zip_path = os.path.join(app.config['EXPORT_FOLDER'], zip_filename)
        shutil.copy2(zip_path, export_zip_path)

        flash(f'Successfully organized {organized_count} documents. Folder and ZIP created on your Desktop: {folder_name}', 'success')

        # Redirect back to document manager with success message
        return redirect(url_for('document_manager'))

    except Exception as e:
        flash(f'Error organizing documents: {str(e)}', 'error')
        return redirect(url_for('document_manager'))



@app.route('/download_folder/<folder_name>')
def download_folder(folder_name):
    """Download organized documents folder as ZIP"""
    try:
        folder_path = os.path.join(app.config['EXPORT_FOLDER'], folder_name)

        # Security check - ensure folder exists and is within exports directory
        if not os.path.exists(folder_path) or not folder_name.startswith('organized_documents_'):
            flash('Folder not found', 'error')
            return redirect(url_for('document_manager'))

        # Create ZIP file
        zip_filename = f'{folder_name}.zip'
        zip_path = os.path.join(app.config['EXPORT_FOLDER'], zip_filename)

        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for root, dirs, files in os.walk(folder_path):
                for file in files:
                    file_path = os.path.join(root, file)
                    arcname = os.path.relpath(file_path, folder_path)
                    zipf.write(file_path, arcname)

        return send_file(zip_path, as_attachment=True, download_name=zip_filename)

    except Exception as e:
        flash(f'Error downloading folder: {str(e)}', 'error')
        return redirect(url_for('document_manager'))

@app.route('/delete_folder/<folder_name>')
def delete_folder(folder_name):
    """Delete organized documents folder"""
    try:
        folder_path = os.path.join(app.config['EXPORT_FOLDER'], folder_name)

        # Security check
        if not os.path.exists(folder_path) or not folder_name.startswith('organized_documents_'):
            flash('Folder not found', 'error')
            return redirect(url_for('document_manager'))

        # Delete folder and its contents
        shutil.rmtree(folder_path)

        # Also delete ZIP file if it exists
        zip_path = os.path.join(app.config['EXPORT_FOLDER'], f'{folder_name}.zip')
        if os.path.exists(zip_path):
            os.remove(zip_path)

        flash(f'Folder {folder_name} deleted successfully', 'success')

    except Exception as e:
        flash(f'Error deleting folder: {str(e)}', 'error')

    return redirect(url_for('document_manager'))

@app.route('/ftp_processor')
def ftp_processor():
    """FTP Financial Transaction Processing page"""
    return render_template('ftp_processor.html')


@app.route('/process_ftp', methods=['POST'])
def process_ftp():
    """Process uploaded FTP file"""
    try:
        if 'ftp_file' not in request.files:
            flash('No file selected', 'error')
            return redirect(url_for('ftp_processor'))

        file = request.files['ftp_file']
        if file.filename == '':
            flash('No file selected', 'error')
            return redirect(url_for('ftp_processor'))

        if not file or not allowed_file(file.filename):
            flash('Invalid file type. Please upload an Excel file (.xlsx or .xls)', 'error')
            return redirect(url_for('ftp_processor'))

        # Get effective date from form
        effective_date_str = request.form.get('effective_date')
        if not effective_date_str:
            effective_date = datetime.now().date()
        else:
            try:
                effective_date = datetime.strptime(effective_date_str, '%Y-%m-%d').date()
            except ValueError:
                effective_date = datetime.now().date()

        # Create a BytesIO object from the uploaded file
        file_stream = BytesIO(file.read())

        # Process the file
        result_df, error_msg, success_msg, column_mapping = process_ftp_file(
            file_stream, effective_date, file.filename
        )

        if error_msg:
            flash(f'Processing failed: {error_msg}', 'error')
            return redirect(url_for('ftp_processor'))

        if result_df is None or result_df.empty:
            flash('No valid transactions found in the file', 'error')
            return redirect(url_for('ftp_processor'))

        # Store results in session or create a downloadable file
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_filename = f"ftp_processed_{timestamp}.csv"
        output_path = os.path.join(app.config['EXPORT_FOLDER'], output_filename)

        # Save the processed file
        result_df.to_csv(output_path, index=False)

        # Calculate statistics
        total_transactions = len(result_df)
        total_amount = result_df['Amount'].sum()
        transaction_breakdown = result_df['Transaction Type'].value_counts().to_dict()

        flash(success_msg, 'success')

        return render_template('ftp_results.html', 
                             filename=output_filename,
                             total_transactions=total_transactions,
                             total_amount=total_amount,
                             transaction_breakdown=transaction_breakdown,
                             column_mapping=column_mapping,
                             preview_data=result_df.head(10).to_dict('records'))

    except Exception as e:
        flash(f'An error occurred while processing the file: {str(e)}', 'error')
        return redirect(url_for('ftp_processor'))


@app.route('/download_ftp/<filename>')
def download_ftp_file(filename):
    """Download processed FTP file"""
    try:
        file_path = os.path.join(app.config['EXPORT_FOLDER'], filename)
        if not os.path.exists(file_path):
            flash('File not found', 'error')
            return redirect(url_for('ftp_processor'))

        return send_file(file_path, as_attachment=True, download_name=filename)
    except Exception as e:
        flash(f'Error downloading file: {str(e)}', 'error')
        return redirect(url_for('ftp_processor'))


# Excel Processor Routes
excel_processor = ExcelProcessor()
uploaded_files_info = []  # Track uploaded file information

@app.route('/excel_processor')
def excel_processor_page():
    """Excel processor main page"""
    worksheets = getattr(excel_processor, 'worksheets', {})
    current_sheet = request.args.get('sheet')
    current_sheet_data = None

    if current_sheet and current_sheet in worksheets:
        current_sheet_data = worksheets[current_sheet]
    elif worksheets:
        # Default to first sheet
        first_sheet = list(worksheets.keys())[0]
        current_sheet_data = worksheets[first_sheet]

    # Create a serializable version of worksheets with just metadata
    worksheets_info = {}
    for sheet_name, df in worksheets.items():
        worksheets_info[sheet_name] = {
            'name': sheet_name,
            'rows': len(df),
            'columns': list(df.columns)
        }

    return render_template('excel_processor.html', 
                         worksheets=worksheets,
                         worksheets_info=worksheets_info,
                         worksheet_names=list(worksheets.keys()),
                         current_sheet_data=current_sheet_data,
                         uploaded_files=uploaded_files_info)

@app.route('/excel_upload', methods=['POST'])
def excel_upload():
    """Upload and load Excel files (supports multiple files)"""
    try:
        files = request.files.getlist('excel_file')
        if not files or all(file.filename == '' for file in files):
            flash('No files selected', 'error')
            return redirect(url_for('excel_processor_page'))

        processed_files = 0
        total_worksheets = 0

        for file in files:
            if file and file.filename != '' and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file.save(file_path)

                # Load the Excel file and merge worksheets
                try:
                    temp_processor = ExcelProcessor()
                    success, message = temp_processor.load_excel_file(file_path)

                    if success:
                        # Track uploaded file info
                        file_info = {
                            'filename': filename,
                            'upload_time': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            'sheets': list(temp_processor.worksheets.keys()),
                            'total_rows': sum(len(df) for df in temp_processor.worksheets.values())
                        }
                        uploaded_files_info.append(file_info)

                        # Merge worksheets with unique names
                        for sheet_name, df in temp_processor.worksheets.items():
                            # Create unique sheet name if exists
                            unique_name = sheet_name
                            counter = 1
                            while unique_name in excel_processor.worksheets:
                                unique_name = f"{sheet_name}_{counter}"
                                counter += 1

                            excel_processor.worksheets[unique_name] = df

                        # Update workbook if it doesn't exist
                        if not excel_processor.workbook:
                            excel_processor.workbook = temp_processor.workbook
                        else:
                            # Add sheets to existing workbook
                            for sheet_name in temp_processor.workbook.sheetnames:
                                if sheet_name not in excel_processor.workbook.sheetnames:
                                    # Copy worksheet
                                    source_sheet = temp_processor.workbook[sheet_name]
                                    target_sheet = excel_processor.workbook.create_sheet(title=sheet_name)

                                    # Copy data
                                    for row in source_sheet.iter_rows():
                                        for cell in row:
                                            target_sheet[cell.coordinate].value = cell.value

                        processed_files += 1
                        total_worksheets += len(temp_processor.worksheets)
                    else:
                        flash(f'Error loading {filename}: {message}', 'error')

                except Exception as file_error:
                    flash(f'Error processing {filename}: {str(file_error)}', 'error')

            elif file and file.filename != '':
                flash(f'Invalid file type for {file.filename}. Please upload Excel files (.xlsx, .xls)', 'error')

        if processed_files > 0:
            flash(f'Successfully loaded {processed_files} Excel file(s) with {total_worksheets} total worksheets.', 'success')
        else:
            flash('No valid Excel files were processed', 'error')

    except Exception as e:
        flash(f'Error uploading files: {str(e)}', 'error')

    return redirect(url_for('excel_processor_page'))

@app.route('/excel_create_new', methods=['POST'])
def excel_create_new():
    """Create new Excel workbook"""
    try:
        sheet_names_str = request.form.get('sheet_names', '').strip()


        sheet_names = None

        if sheet_names_str:
            sheet_names = [name.strip() for name in sheet_names_str.split(',') if name.strip()]

        success, message = excel_processor.create_new_workbook(sheet_names)
        if success:
            flash(message, 'success')
        else:
            flash(message, 'error')

    except Exception as e:
        flash(f'Error creating workbook: {str(e)}', 'error')

    return redirect(url_for('excel_processor_page'))

@app.route('/excel_apply_formula', methods=['POST'])
def excel_apply_formula():
    """Apply formula to worksheet data"""
    try:
        formula_type = request.form.get('formula_type')
        target_sheet = request.form.get('target_sheet')
        target_column = request.form.get('target_column')

        if not all([formula_type, target_sheet, target_column]):
            flash('Please fill in all required fields', 'error')
            return redirect(url_for('excel_processor_page'))

        if target_sheet not in excel_processor.worksheets:
            flash(f'Sheet {target_sheet} not found', 'error')
            return redirect(url_for('excel_processor_page'))

        df = excel_processor.worksheets[target_sheet]

        # Handle different formula types
        if formula_type == 'VLOOKUP':
            lookup_column = request.form.get('lookup_value_column')
            table_sheet = request.form.get('table_sheet')
            col_index = int(request.form.get('col_index_num', 1))
            exact_match = 'range_lookup' not in request.form

            if table_sheet in excel_processor.worksheets:
                table_df = excel_processor.worksheets[table_sheet]
                results = []
                for lookup_val in df[lookup_column]:
                    result = excel_processor.vlookup(lookup_val, table_df, col_index, not exact_match)
                    results.append(result)
                df[target_column] = results

        elif formula_type == 'SUMIF':
            range_column = request.form.get('range_column')
            criteria = request.form.get('criteria')
            sum_column = request.form.get('sum_column') or range_column

            result = excel_processor.sumif(df[range_column], criteria, df[sum_column])
            df[target_column] = result

        elif formula_type == 'IF':
            test_column = request.form.get('test_column')
            operator = request.form.get('test_operator')
            test_value = request.form.get('test_value')
            value_true = request.form.get('value_if_true')
            value_false = request.form.get('value_if_false')

            # Apply IF logic
            if operator == '>':
                condition = df[test_column] > float(test_value)
            elif operator == '<':
                condition = df[test_column] < float(test_value)
            elif operator == '>=':
                condition = df[test_column] >= float(test_value)
            elif operator == '<=':
                condition = df[test_column] <= float(test_value)
            elif operator == '=':
                condition = df[test_column] == test_value
            elif operator == '!=':
                condition = df[test_column] != test_value

            df[target_column] = condition.apply(lambda x: value_true if x else value_false)

        elif formula_type == 'CONCATENATE':
            concat_columns = request.form.get('concat_columns', '').split(',')
            separator = request.form.get('separator', '')

            concat_columns = [col.strip() for col in concat_columns if col.strip()]

            if len(concat_columns) > 1:
                df[target_column] = df[concat_columns].apply(
                    lambda row: separator.join(str(val) for val in row), axis=1
                )
            else:
                flash('Please specify at least 2 columns to concatenate', 'error')
                return redirect(url_for('excel_processor_page'))

        elif formula_type == 'PMT':
            rate_col = request.form.get('rate_column')
            nper_col = request.form.get('nper_column')
            pv_col = request.form.get('pv_column')

            results = []
            for _, row in df.iterrows():
                result = excel_processor.pmt_formula(row[rate_col], row[nper_col], row[pv_col])
                results.append(result)
            df[target_column] = results

        # Update the worksheet
        excel_processor.worksheets[target_sheet] = df
        flash(f'Formula {formula_type} applied successfully to column {target_column}', 'success')

    except Exception as e:
        flash(f'Error applying formula: {str(e)}', 'error')

    return redirect(url_for('excel_processor_page'))

@app.route('/excel_download')
def excel_download():
    """Download processed Excel file"""
    try:
        if not excel_processor.workbook:
            flash('No workbook available for download', 'error')
            return redirect(url_for('excel_processor_page'))

        # Save to exports folder
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"processed_excel_{timestamp}.xlsx"
        file_path = os.path.join(app.config['EXPORT_FOLDER'], filename)

        success, message = excel_processor.save_workbook(file_path)
        if success:
            return send_file(file_path, as_attachment=True, download_name=filename)
        else:
            flash(message, 'error')

    except Exception as e:
        flash(f'Error downloading file: {str(e)}', 'error')

    return redirect(url_for('excel_processor_page'))

@app.route('/excel_download_csv')
def excel_download_csv():
    """Download as CSV file"""
    try:
        if not excel_processor.worksheets:
            flash('No data available for download', 'error')
            return redirect(url_for('excel_processor_page'))

        # Get the first worksheet or selected one
        sheet_name = request.args.get('sheet') or list(excel_processor.worksheets.keys())[0]
        df = excel_processor.worksheets[sheet_name]

        # Create CSV in memory
        output = BytesIO()
        df.to_csv(output, index=False)
        output.seek(0)

        # Create response
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{sheet_name}_{timestamp}.csv"

        response = make_response(output.getvalue())
        response.headers['Content-Type'] = 'text/csv'
        response.headers['Content-Disposition'] = f'attachment; filename={filename}'

        return response

    except Exception as e:
        flash(f'Error downloading CSV: {str(e)}', 'error')
        return redirect(url_for('excel_processor_page'))

@app.route('/excel_format_sheet', methods=['POST'])
def excel_format_sheet():
    """Apply formatting to worksheet"""
    try:
        sheet_name = request.form.get('format_sheet')
        formatting_options = request.form.getlist('formatting_options')

        if not excel_processor.workbook:
            flash('No workbook available for formatting', 'error')
            return redirect(url_for('excel_processor_page'))

        success, message = excel_processor.format_worksheet(sheet_name, formatting_options)
        if success:
            flash(message, 'success')
        else:
            flash(message, 'error')

    except Exception as e:
        flash(f'Error formatting worksheet: {str(e)}', 'error')

    return redirect(url_for('excel_processor_page'))

@app.route('/excel_clear_data')
def excel_clear_data():
    """Clear all data from Excel processor"""
    try:
        global uploaded_files_info
        excel_processor.workbook = None
        excel_processor.worksheets = {}
        uploaded_files_info = []
        flash('All data cleared successfully', 'success')
    except Exception as e:
        flash(f'Error clearing data: {str(e)}', 'error')

    return redirect(url_for('excel_processor_page'))


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
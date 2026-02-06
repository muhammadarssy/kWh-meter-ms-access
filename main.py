from flask import Flask, request, jsonify, send_from_directory, send_file
from flask_cors import CORS
import pyodbc
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from datetime import datetime
import io
import json

app = Flask(__name__, static_folder='.')
CORS(app)

def get_db_path():
    """Mendapatkan path file database .mdb atau .accdb dari folder data"""
    current_dir = os.path.dirname(os.path.abspath(__file__))
    data_dir = os.path.join(current_dir, 'data')
    
    # Cek apakah folder data ada
    if not os.path.exists(data_dir):
        return None
    
    # Cari file .mdb atau .accdb di folder data
    for file in os.listdir(data_dir):
        if file.endswith('.mdb') or file.endswith('.accdb'):
            return os.path.join(data_dir, file)
    return None

def get_db_connection(db_path):
    """Membuat koneksi ke database MS Access"""
    conn = pyodbc.connect(
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        rf"DBQ={db_path};"
    )
    return conn

@app.route('/')
def index():
    """Serve HTML file"""
    return send_from_directory('.', 'index.html')

@app.route('/api/query-product', methods=['POST'])
def query_product():
    """Query product by serial number - returns first product (sorted by starttest)"""
    try:
        data = request.json
        serial_number = data.get('serialNumber')
        
        if not serial_number:
            return jsonify({'error': 'Serial number harus diisi'}), 400
        
        # Ambil path database otomatis dari folder data
        db_path = get_db_path()
        if not db_path:
            return jsonify({'error': 'File database (.mdb/.accdb) tidak ditemukan di folder data'}), 404
        
        conn = get_db_connection(db_path)
        cursor = conn.cursor()
        
        # Query product - ambil semua data lalu filter manual
        cursor.execute("SELECT * FROM XJ_TestResult_Product")
        all_products = cursor.fetchall()
        
        # Ambil SEMUA product dengan serial number yang sama
        matched_products = []
        for row in all_products:
            # value [2] = SerialNumber
            if len(row) > 2 and row[2] == serial_number:
                matched_products.append({
                    'ID': row[0],
                    'StationNumber': row[1],
                    'SerialNumber': row[2]
                })
        
        if not matched_products:
            conn.close()
            return jsonify({'error': 'Product tidak ditemukan'}), 404
        
        # Query semua test items untuk sorting berdasarkan starttest
        cursor.execute("SELECT * FROM XJ_TestResult_TestItem")
        all_test_items = cursor.fetchall()
        
        # Untuk setiap product, cari starttest paling awal dari test items nya
        for product in matched_products:
            earliest_starttest = None
            for test_row in all_test_items:
                # value [1] = XJ_TestResult_Product.ID (foreign key)
                # value [7] = starttest
                if test_row[1] == product['ID'] and len(test_row) > 7 and test_row[7]:
                    if earliest_starttest is None or test_row[7] < earliest_starttest:
                        earliest_starttest = test_row[7]
            
            # Simpan earliest_starttest untuk sorting
            product['_earliest_starttest'] = earliest_starttest
        
        # Sort products berdasarkan starttest descending
        matched_products.sort(key=lambda x: x.get('_earliest_starttest') or '', reverse=True)
        
        # Hapus field temporary _earliest_starttest sebelum return
        for product in matched_products:
            if '_earliest_starttest' in product:
                del product['_earliest_starttest']
        
        conn.close()
        # Return product pertama (sudah sorted) - compatible dengan HTML yang ada
        return jsonify(matched_products[0])
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/get-test-items', methods=['POST'])
def get_test_items():
    """Get test items - aggregated from all products with same serial number"""
    try:
        data = request.json
        product_id = data.get('productId')
        
        if not product_id:
            return jsonify({'error': 'Product ID harus diisi'}), 400
        
        # Ambil path database otomatis dari folder project
        db_path = get_db_path()
        if not db_path:
            return jsonify({'error': 'File database tidak ditemukan'}), 404
        
        conn = get_db_connection(db_path)
        cursor = conn.cursor()
        
        # Pertama, cari serial number dari product_id yang diberikan
        cursor.execute("SELECT * FROM XJ_TestResult_Product")
        all_products = cursor.fetchall()
        
        serial_number = None
        for row in all_products:
            if row[0] == product_id:
                serial_number = row[2] if len(row) > 2 else None
                break
        
        if not serial_number:
            conn.close()
            return jsonify({'error': 'Product tidak ditemukan'}), 404
        
        # Ambil SEMUA product IDs dengan serial number yang sama
        product_ids = []
        for row in all_products:
            if len(row) > 2 and row[2] == serial_number:
                product_ids.append(row[0])
        
        # Query test items - ambil semua test items dari semua products
        cursor.execute("""
            SELECT * FROM XJ_TestResult_TestItem
        """)
        
        all_items = cursor.fetchall()
        
        test_items = []
        for row in all_items:
            # value [1] = XJ_TestResult_Product.ID (foreign key)
            if row[1] in product_ids:
                test_items.append({
                    'ID': row[0],
                    'isTest': row[3] if len(row) > 3 else None,
                    'result': row[5] if len(row) > 5 else None,
                    'testName': row[6] if len(row) > 6 else None,
                    'starttest': str(row[7]) if len(row) > 7 and row[7] else None,
                    'endTest': str(row[8]) if len(row) > 8 and row[8] else None,
                    '_starttest_raw': row[7] if len(row) > 7 and row[7] else None
                })
        
        # Sort berdasarkan starttest descending
        test_items.sort(key=lambda x: x.get('_starttest_raw') or '', reverse=True)
        
        # Hapus field temporary _starttest_raw
        for item in test_items:
            if '_starttest_raw' in item:
                del item['_starttest_raw']
        
        conn.close()
        return jsonify(test_items)
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/get-test-item-children', methods=['POST'])
def get_test_item_children():
    """Get test item children by test item ID"""
    try:
        data = request.json
        test_item_id = data.get('testItemId')
        
        if not test_item_id:
            return jsonify({'error': 'Test Item ID harus diisi'}), 400
        
        # Ambil path database otomatis dari folder project
        db_path = get_db_path()
        if not db_path:
            return jsonify({'error': 'File database tidak ditemukan'}), 404
        
        conn = get_db_connection(db_path)
        cursor = conn.cursor()
        
        # Query test item children - ambil semua data
        cursor.execute("""
            SELECT * FROM XJ_TestResult_TestItemChild
        """)
        
        # Get column names
        columns = [column[0] for column in cursor.description]
        
        test_item_children = []
        all_children = cursor.fetchall()
        
        for row in all_children:
            # value [0] = XJ_TestResult_TestItem.ID (foreign key)
            if row[0] != test_item_id:
                continue
            child_data = {
                'testItemId': row[0],
                'testItemChild': row[2] if len(row) > 2 else None,
                'isTest': row[3] if len(row) > 3 else None,
                'result': row[4] if len(row) > 4 else None,
                'testChildName': row[5] if len(row) > 5 else None,
                'starttest': str(row[6]) if len(row) > 6 and row[6] else None,
                'endTest': str(row[7]) if len(row) > 7 and row[7] else None,
                'values': {}
            }
            
            # Extract value10 to value30
            for i in range(10, 31):
                if len(row) > i and row[i] is not None:
                    child_data['values'][f'value{i}'] = row[i]
            
            test_item_children.append(child_data)
        
        conn.close()
        return jsonify(test_item_children)
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/get-test-names-for-export', methods=['POST'])
def get_test_names_for_export():
    """Get unique test names from multiple serial numbers within date range"""
    try:
        data = request.json
        serial_numbers = data.get('serialNumbers', [])
        start_date = data.get('startDate')  # Format: 'YYYY-MM-DD'
        end_date = data.get('endDate')      # Format: 'YYYY-MM-DD'
        
        if not serial_numbers:
            return jsonify({'error': 'Serial numbers harus diisi'}), 400
        
        # Load valid test names from mapping file
        current_dir = os.path.dirname(os.path.abspath(__file__))
        mapping_file = os.path.join(current_dir, 'test_mapping.json')
        
        valid_test_names = []
        if os.path.exists(mapping_file):
            with open(mapping_file, 'r', encoding='utf-8') as f:
                test_mapping = json.load(f)
                valid_test_names = list(test_mapping.keys())
        else:
            # Fallback to hardcoded list if JSON not found
            valid_test_names = [
                "[596]Constant test",
                "[596]Single phase No-load test",
                "[596]Single-phase basic error(active)",
                "[596]Single-phase basic error(reactive)",
                "[596]Single-phase startup test"
            ]
        
        db_path = get_db_path()
        if not db_path:
            return jsonify({'error': 'File database tidak ditemukan'}), 404
        
        conn = get_db_connection(db_path)
        cursor = conn.cursor()
        
        # Get all products with matching serial numbers
        cursor.execute("SELECT * FROM XJ_TestResult_Product")
        all_products = cursor.fetchall()
        
        product_ids = []
        for row in all_products:
            if len(row) > 2 and row[2] in serial_numbers:
                product_ids.append(row[0])
        
        if not product_ids:
            conn.close()
            return jsonify({'error': 'Tidak ada product ditemukan'}), 404
        
        # Get all test items for these products
        cursor.execute("SELECT * FROM XJ_TestResult_TestItem")
        all_test_items = cursor.fetchall()
        
        # Parse date filters if provided
        start_datetime = None
        end_datetime = None
        if start_date:
            start_datetime = datetime.strptime(start_date, '%Y-%m-%d')
        if end_date:
            end_datetime = datetime.strptime(end_date + ' 23:59:59', '%Y-%m-%d %H:%M:%S')
        
        test_names = set()
        for row in all_test_items:
            if row[1] in product_ids:
                # Check date filter based on starttest (value[7])
                if len(row) > 7 and row[7]:
                    test_date = row[7]
                    
                    # Apply date filter
                    if start_datetime and test_date < start_datetime:
                        continue
                    if end_datetime and test_date > end_datetime:
                        continue
                
                # Add testName (value[6]) only if it's in valid list
                if len(row) > 6 and row[6] and row[6] in valid_test_names:
                    test_names.add(row[6])
        
        conn.close()
        return jsonify(sorted(list(test_names)))
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/export-to-excel', methods=['POST'])
def export_to_excel():
    """Export test data to Excel with multiple sheets (one per test name)"""
    try:
        data = request.json
        serial_numbers = data.get('serialNumbers', [])
        selected_test_names = data.get('testNames', [])
        start_date = data.get('startDate')
        end_date = data.get('endDate')
        
        if not serial_numbers or not selected_test_names:
            return jsonify({'error': 'Serial numbers dan test names harus diisi'}), 400
        
        # Load test mapping from JSON
        current_dir = os.path.dirname(os.path.abspath(__file__))
        mapping_file = os.path.join(current_dir, 'test_mapping.json')
        
        test_mapping = {}
        if os.path.exists(mapping_file):
            with open(mapping_file, 'r', encoding='utf-8') as f:
                test_mapping = json.load(f)
        
        db_path = get_db_path()
        if not db_path:
            return jsonify({'error': 'File database tidak ditemukan'}), 404
        
        conn = get_db_connection(db_path)
        cursor = conn.cursor()
        
        # Get all products with matching serial numbers
        cursor.execute("SELECT * FROM XJ_TestResult_Product")
        all_products = cursor.fetchall()
        
        product_map = {}  # product_id -> serial_number
        for row in all_products:
            if len(row) > 2 and row[2] in serial_numbers:
                product_map[row[0]] = row[2]
        
        if not product_map:
            conn.close()
            return jsonify({'error': 'Tidak ada product ditemukan'}), 404
        
        # Get test items
        cursor.execute("SELECT * FROM XJ_TestResult_TestItem")
        all_test_items = cursor.fetchall()
        
        # Parse date filters
        start_datetime = None
        end_datetime = None
        if start_date:
            start_datetime = datetime.strptime(start_date, '%Y-%m-%d')
        if end_date:
            end_datetime = datetime.strptime(end_date + ' 23:59:59', '%Y-%m-%d %H:%M:%S')
        
        # Filter test items and group by test name
        test_items_by_name = {}
        for row in all_test_items:
            if row[1] in product_map and len(row) > 6 and row[6] in selected_test_names:
                # Check date filter
                if len(row) > 7 and row[7]:
                    test_date = row[7]
                    if start_datetime and test_date < start_datetime:
                        continue
                    if end_datetime and test_date > end_datetime:
                        continue
                
                test_name = row[6]
                if test_name not in test_items_by_name:
                    test_items_by_name[test_name] = []
                
                test_items_by_name[test_name].append({
                    'test_item_id': row[0],
                    'product_id': row[1],
                    'serial_number': product_map[row[1]],
                    'test_name': test_name,
                    'result': row[5] if len(row) > 5 else None,
                    'starttest': row[7] if len(row) > 7 else None,
                    'endtest': row[8] if len(row) > 8 else None
                })
        
        # Get test item children for all filtered test items
        cursor.execute("SELECT * FROM XJ_TestResult_TestItemChild")
        all_children = cursor.fetchall()
        conn.close()
        
        # Create Excel workbook with multiple sheets
        wb = Workbook()
        wb.remove(wb.active)  # Remove default sheet
        
        # Process each test name as separate sheet
        for test_name, test_items in test_items_by_name.items():
            # Create sheet with sanitized name (Excel sheet name limit: 31 chars)
            sheet_name = test_name[:31] if len(test_name) > 31 else test_name
            # Remove invalid characters for Excel sheet names
            for char in ['\\', '/', '*', '?', ':', '[', ']']:
                sheet_name = sheet_name.replace(char, '_')
            
            ws = wb.create_sheet(title=sheet_name)
            
            # Get mapping for this test name (now it's a dict of value_key: label_name)
            value_mapping = test_mapping.get(test_name, {}).get('values', {})
            
            # Collect all test child names
            test_child_names = set()
            items_data = []
            
            for item in test_items:
                # Get children for this test item
                item_children = {}
                for row in all_children:
                    if row[0] == item['test_item_id']:
                        child_name = row[5] if len(row) > 5 else 'Unknown'
                        test_child_names.add(child_name)
                        
                        # Extract values based on mapping
                        values_dict = {}
                        for value_key, value_label in value_mapping.items():
                            # Extract number from value_key (e.g., "value12" -> 12)
                            value_num = int(value_key.replace('value', ''))
                            if len(row) > value_num and row[value_num] is not None:
                                # Store with both key and label for later use
                                values_dict[value_key] = {
                                    'label': value_label,
                                    'value': str(row[value_num]).strip() if row[value_num] else row[value_num]
                                }
                        
                        # Store child data
                        item_children[child_name] = {
                            'result': row[4] if len(row) > 4 else None,
                            'values': values_dict
                        }
                
                items_data.append({
                    'serial_number': item['serial_number'],
                    'result': item['result'],
                    'starttest': item['starttest'],
                    'endtest': item['endtest'],
                    'children': item_children
                })
            
            # Sort test child names for consistent column order
            test_child_names = sorted(list(test_child_names))
            
            # Build headers using child names as columns with value labels as sub-headers
            # Format: Serial Number | Status | Start Test | End Test | Child1: Average | Child1: Conclusion | ...
            headers = ['Serial Number', 'Status', 'Start Test', 'End Test']
            for child_name in test_child_names:
                for value_key, value_label in sorted(value_mapping.items()):
                    headers.append(f"{child_name}: {value_label}")
            
            ws.append(headers)
            
            # Style headers
            header_fill = PatternFill(start_color="3498DB", end_color="3498DB", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF")
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Add data rows - one row per serial number
            row_num = 2  # Start from row 2 (after header)
            for item_data in items_data:
                # Map result to status
                result_code = item_data['result']
                if result_code == '1' or result_code == 1:
                    status = 'Success'
                    row_color = 'C6EFCE'  # Light green
                elif result_code == '2' or result_code == 2:
                    status = 'Failed'
                    row_color = 'FFC7CE'  # Light red
                else:
                    status = 'Cancel'
                    row_color = 'FFEB9C'  # Light yellow
                
                # Format datetime to string
                starttest_str = str(item_data['starttest']) if item_data['starttest'] else '-'
                endtest_str = str(item_data['endtest']) if item_data['endtest'] else '-'
                
                row = [item_data['serial_number'], status, starttest_str, endtest_str]
                
                # Add values for each child name and each value in mapping
                for child_name in test_child_names:
                    if child_name in item_data['children']:
                        child_data = item_data['children'][child_name]
                        values = child_data['values']
                        
                        # Add each value according to mapping order
                        for value_key, value_label in sorted(value_mapping.items()):
                            if value_key in values:
                                row.append(values[value_key]['value'])
                            else:
                                row.append('-')
                    else:
                        # Child name not found, fill with '-' for all values in mapping
                        for _ in value_mapping:
                            row.append('-')
                
                ws.append(row)
                
                # Apply color fill to the entire row
                fill = PatternFill(start_color=row_color, end_color=row_color, fill_type="solid")
                for col_num in range(1, len(row) + 1):
                    ws.cell(row=row_num, column=col_num).fill = fill
                
                row_num += 1
            
            # Adjust column widths
            ws.column_dimensions['A'].width = 15  # Serial Number
            ws.column_dimensions['B'].width = 12  # Status
            ws.column_dimensions['C'].width = 20  # Start Test
            ws.column_dimensions['D'].width = 20  # End Test
            
            # Adjust width for child columns dynamically
            col_index = 5  # Start from column E (after Serial, Status, Start Test, End Test)
            for child_name in test_child_names:
                for value_key, value_label in sorted(value_mapping.items()):
                    if col_index <= 26:
                        col_letter = chr(64 + col_index)  # E, F, G, etc.
                    else:
                        # For columns beyond Z (AA, AB, etc.)
                        first = chr(64 + (col_index - 1) // 26)
                        second = chr(65 + (col_index - 1) % 26)
                        col_letter = first + second
                    ws.column_dimensions[col_letter].width = 15
                    col_index += 1
        
        # Save to BytesIO
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        # Generate filename with timestamp
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f'test_results_{timestamp}.xlsx'
        
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)

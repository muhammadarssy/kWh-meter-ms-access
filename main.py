from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
import pyodbc
import os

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

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)

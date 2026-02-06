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
    """Query product by serial number"""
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
        
        product = None
        for row in all_products:
            # value [2] = SerialNumber
            if len(row) > 2 and row[2] == serial_number:
                product = row
                break
        
        if not product:
            conn.close()
            return jsonify({'error': 'Product tidak ditemukan'}), 404
        
        product_data = {
            'ID': product[0],
            'StationNumber': product[1],
            'SerialNumber': product[2]
        }
        
        conn.close()
        return jsonify(product_data)
    
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/get-test-items', methods=['POST'])
def get_test_items():
    """Get test items by product ID"""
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
        
        # Query test items - menggunakan index kolom karena nama kolom foreign key mungkin berbeda
        cursor.execute("""
            SELECT * FROM XJ_TestResult_TestItem
        """)
        
        # Filter by product_id menggunakan index value[1]
        all_items = cursor.fetchall()
        
        test_items = []
        for row in all_items:
            # value [1] = XJ_TestResult_Product.ID (foreign key)
            if row[1] == product_id:
                test_items.append({
                    'ID': row[0],
                    'isTest': row[3] if len(row) > 3 else None,
                    'result': row[5] if len(row) > 5 else None,
                    'testName': row[6] if len(row) > 6 else None,
                    'starttest': str(row[7]) if len(row) > 7 and row[7] else None,
                    'endTest': str(row[8]) if len(row) > 8 and row[8] else None
                })
        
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

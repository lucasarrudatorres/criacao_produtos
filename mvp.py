from flask import Flask, render_template, request, jsonify, session
import pymysql
import app

app = Flask(__name__)
app.secret_key = 'your_secret_key'

# Route for main dashboard
@app.route('/')
def dashboard():
    if 'db_config' not in session:
        return render_template('login.html')
    return render_template('index.html')

# Route for DB connection form
@app.route('/connect_db', methods=['GET', 'POST'])
def connect_db():
    if request.method == 'POST':
        config = {
            'host': request.form['host'],
            'port': int(request.form['port']),
            'user': request.form['user'],
            'password': request.form['password'],
            'database': request.form['database']
        }
        try:
            conn = pymysql.connect(**config)
            conn.close()
            session['db_config'] = config
            return jsonify({'success': True})
        except Exception as e:
            return jsonify({'success': False, 'error': str(e)})
    return render_template('login.html')

# API to get products (calls your MVP)
@app.route('/api/products', methods=['GET'])
def get_products():
    if 'db_config' not in session:
        return jsonify({'error': 'DB not connected'})
    products = app.get_products(session['db_config'])
    return jsonify(products)

# API to create product (calls your MVP)
@app.route('/api/products', methods=['POST'])
def create_product():
    if 'db_config' not in session:
        return jsonify({'error': 'DB not connected'})
    data = request.json
    result = app.create_product(session['db_config'], data)
    return jsonify(result)

if __name__ == '__main__':
    app.run(debug=True)
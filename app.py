import os
import sys
import json
import openpyxl
from openpyxl import Workbook, load_workbook
import requests
from datetime import datetime
from flask import Flask, render_template, request, jsonify, redirect, url_for, send_file
import webbrowser
from threading import Timer

CURRENT_VERSION = "v1.0.0"

# PyInstaller Pathing
if getattr(sys, 'frozen', False):
    template_folder = os.path.join(sys._MEIPASS, 'templates')
    static_folder = os.path.join(sys._MEIPASS, 'static')
    app = Flask(__name__, template_folder=template_folder, static_folder=static_folder)
else:
    app = Flask(__name__)

CONFIG_FILE = 'user_config.json'
DB_FILE = 'Invoices_Database.xlsx'

def get_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, 'r') as f:
            return json.load(f)
    return None

def init_db(config):
    if not os.path.exists(DB_FILE):
        wb = Workbook()
        # Remove default sheet
        wb.remove(wb.active)
        for company in config:
            ws = wb.create_sheet(title=company['shortName'])
            ws.append([
                "Invoice No", "Date", "Client Name", "Client GSTN", "Base Amount",
                "CGST", "SGST", "Total Amount", "Type", "Template", "Status"
            ])
        ws_clients = wb.create_sheet(title="Clients")
        ws_clients.append(["Client Name", "Address", "GSTIN", "PAN", "Phone"])
        wb.save(DB_FILE)

@app.route('/')
def index():
    config = get_config()
    if not config:
        return redirect(url_for('setup'))
    init_db(config)
    return render_template('index.html')

@app.route('/setup', methods=['GET', 'POST'])
def setup():
    if request.method == 'POST':
        data = request.json
        with open(CONFIG_FILE, 'w') as f:
            json.dump(data, f, indent=4)
        init_db(data)
        return jsonify({"success": True})
    return render_template('setup.html')

@app.route('/api/config')
def api_config():
    config = get_config()
    return jsonify(config if config else [])

@app.route('/api/invoice-number/<short_name>')
def get_invoice_number(short_name):
    try:
        wb = load_workbook(DB_FILE, data_only=True)
        if short_name not in wb.sheetnames:
            return jsonify({"next_number": "001"})
        ws = wb[short_name]
        
        max_num = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            inv_no_str = str(row[0]) if row[0] else ""
            if inv_no_str and not inv_no_str.startswith("PROFORMA"):
                import re
                match = re.search(r'\d+', inv_no_str)
                if match:
                    num = int(match.group())
                    if num > max_num:
                        max_num = num
        
        next_num = max_num + 1
        return jsonify({"next_number": f"{next_num:03d}"})
    except Exception as e:
        return jsonify({"next_number": "001", "error": str(e)})

@app.route('/api/save-invoice', methods=['POST'])
def save_invoice():
    data = request.json
    short_name = data.get('company_short_name')
    is_proforma = data.get('is_proforma', False)
    
    invoice_no = data.get('invoice_no')
    if is_proforma:
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        invoice_no = f"PROFORMA-{timestamp}"

    new_row = [
        invoice_no,
        data.get('date'),
        data.get('client_name'),
        data.get('client_gstn'),
        data.get('base_amount'),
        data.get('cgst', 0),
        data.get('sgst', 0),
        data.get('total_amount'),
        "Proforma" if is_proforma else "Tax Invoice",
        data.get('template'),
        "Saved"
    ]
    
    try:
        wb = load_workbook(DB_FILE)
        if short_name not in wb.sheetnames:
            ws = wb.create_sheet(title=short_name)
            ws.append([
                "Invoice No", "Date", "Client Name", "Client GSTN", "Base Amount",
                "CGST", "SGST", "Total Amount", "Type", "Template", "Status"
            ])
        wb[short_name].append(new_row)
        
        client_name = data.get('client_name', '').strip()
        if client_name:
            if "Clients" not in wb.sheetnames:
                ws_clients = wb.create_sheet(title="Clients")
                ws_clients.append(["Client Name", "Address", "GSTIN", "PAN", "Phone"])
            
            ws_clients = wb["Clients"]
            client_exists = False
            for row in ws_clients.iter_rows(min_row=2, values_only=True):
                if row[0] == client_name:
                    client_exists = True
                    break
            
            if not client_exists:
                ws_clients.append([
                    client_name,
                    data.get('client_address', ''),
                    data.get('client_gstn', ''),
                    data.get('client_pan', ''),
                    data.get('client_phone', '')
                ])
                
        wb.save(DB_FILE)
        wb.close()
        return jsonify({"success": True, "invoice_no": invoice_no})
    except PermissionError:
        return jsonify({"error": "Please close the Excel database file before saving."}), 400
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route('/api/clients')
def get_clients():
    try:
        wb = load_workbook(DB_FILE, data_only=True)
        if "Clients" not in wb.sheetnames:
            return jsonify([])
        ws = wb["Clients"]
        clients = []
        headers = [cell.value for cell in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]: 
                client_dict = {}
                for i, header in enumerate(headers):
                    val = row[i]
                    client_dict[header] = val if val is not None else ""
                clients.append(client_dict)
        return jsonify(clients)
    except Exception:
        return jsonify([])

@app.route('/api/history')
def get_history():
    short_name = request.args.get('company')
    if not short_name:
         return jsonify([])
    try:
        wb = load_workbook(DB_FILE, data_only=True)
        if short_name not in wb.sheetnames:
            return jsonify([])
        ws = wb[short_name]
        history = []
        headers = [cell.value for cell in ws[1]]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]:
                record = {}
                for i, header in enumerate(headers):
                    val = row[i]
                    record[header] = val if val is not None else ""
                history.append(record)
        history.reverse()
        return jsonify(history)
    except Exception:
        return jsonify([])

@app.route('/api/export')
def export_excel():
    try:
        return send_file(DB_FILE, as_attachment=True)
    except Exception as e:
        return str(e)

@app.route('/api/reset', methods=['POST'])
def reset_app():
    try:
        if os.path.exists(DB_FILE):
            os.remove(DB_FILE)
        if os.path.exists(CONFIG_FILE):
            os.remove(CONFIG_FILE)
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)})

@app.route('/api/check-update')
def check_update():
    try:
        response = requests.get(
            'https://api.github.com/repos/Somesh-Thakur/Pro-Invoice-Gen/releases/latest',
            timeout=3
        )
        if response.status_code == 200:
            data = response.json()
            latest_version = data.get('tag_name')
            if latest_version and latest_version != CURRENT_VERSION:
                return jsonify({
                    "update_available": True,
                    "latest_version": latest_version,
                    "url": data.get('html_url')
                })
    except Exception:
        pass
    return jsonify({"update_available": False})

if __name__ == '__main__':
    Timer(1.5, lambda: webbrowser.open('http://127.0.0.1:5000/')).start()
    app.run(debug=False, port=5000)

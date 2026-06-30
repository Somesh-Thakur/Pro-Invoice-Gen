import os
import sys
import json
import pandas as pd
import requests
from datetime import datetime
from flask import Flask, render_template, request, jsonify, redirect, url_for, send_file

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
        with pd.ExcelWriter(DB_FILE, engine='openpyxl') as writer:
            for company in config:
                df = pd.DataFrame(columns=[
                    "Invoice No", "Date", "Client Name", "Client GSTN", "Base Amount",
                    "CGST", "SGST", "Total Amount", "Type", "Template", "Status"
                ])
                df.to_excel(writer, sheet_name=company['shortName'], index=False)
            
            # Create Clients sheet
            clients_df = pd.DataFrame(columns=["Client Name", "Address", "GSTIN", "PAN", "Phone"])
            clients_df.to_excel(writer, sheet_name="Clients", index=False)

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
        df = pd.read_excel(DB_FILE, sheet_name=short_name)
        # Filter out Proformas to find max invoice number
        real_invoices = df[~df['Invoice No'].astype(str).str.startswith('PROFORMA', na=False)]
        
        if real_invoices.empty:
            return jsonify({"next_number": "001"})
            
        # Extract highest integer
        numbers = real_invoices['Invoice No'].astype(str).str.extract(r'(\d+)').dropna()
        if numbers.empty:
             return jsonify({"next_number": "001"})
             
        max_num = numbers[0].astype(int).max()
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

    new_row = {
        "Invoice No": invoice_no,
        "Date": data.get('date'),
        "Client Name": data.get('client_name'),
        "Client GSTN": data.get('client_gstn'),
        "Base Amount": data.get('base_amount'),
        "CGST": data.get('cgst', 0),
        "SGST": data.get('sgst', 0),
        "Total Amount": data.get('total_amount'),
        "Type": "Proforma" if is_proforma else "Tax Invoice",
        "Template": data.get('template'),
        "Status": "Saved"
    }
    
    try:
        # We need to append to the specific sheet, which means rewriting the excel file preserving other sheets
        with pd.ExcelWriter(DB_FILE, engine='openpyxl', mode='a', if_sheet_exists='overlay') as writer:
            # Append Invoice
            df = pd.read_excel(DB_FILE, sheet_name=short_name)
            new_df = pd.DataFrame([new_row])
            df = pd.concat([df, new_df], ignore_index=True)
            df.to_excel(writer, sheet_name=short_name, index=False)
            
            # Manage Client Auto-Fill (Append if new)
            client_name = data.get('client_name', '').strip()
            if client_name:
                try:
                    clients_df = pd.read_excel(DB_FILE, sheet_name="Clients")
                except ValueError:
                    clients_df = pd.DataFrame(columns=["Client Name", "Address", "GSTIN", "PAN", "Phone"])
                
                if client_name not in clients_df['Client Name'].values:
                    new_client_row = {
                        "Client Name": client_name,
                        "Address": data.get('client_address', ''),
                        "GSTIN": data.get('client_gstn', ''),
                        "PAN": data.get('client_pan', ''),
                        "Phone": data.get('client_phone', '')
                    }
                    clients_df = pd.concat([clients_df, pd.DataFrame([new_client_row])], ignore_index=True)
                    clients_df.to_excel(writer, sheet_name="Clients", index=False)
            
        return jsonify({"success": True, "invoice_no": invoice_no})
    except PermissionError:
        return jsonify({"error": "Please close the Excel database file before saving."}), 400
    except Exception as e:
        # If file doesn't exist or is corrupted, try creating it fresh for that sheet
        try:
             # Try appending using standard mode if overlay fails due to file not existing properly yet
             df = pd.read_excel(DB_FILE, sheet_name=short_name)
             new_df = pd.DataFrame([new_row])
             df = pd.concat([df, new_df], ignore_index=True)
             with pd.ExcelWriter(DB_FILE, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                 df.to_excel(writer, sheet_name=short_name, index=False)
             return jsonify({"success": True, "invoice_no": invoice_no})
        except PermissionError:
             return jsonify({"error": "Please close the Excel database file before saving."}), 400
        except Exception as inner_e:
             return jsonify({"error": str(inner_e)}), 500

@app.route('/api/clients')
def get_clients():
    try:
        df = pd.read_excel(DB_FILE, sheet_name="Clients")
        df = df.fillna('')
        return jsonify(df.to_dict(orient='records'))
    except Exception as e:
        return jsonify([])

@app.route('/api/history')
def get_history():
    short_name = request.args.get('company')
    if not short_name:
         return jsonify([])
    try:
        df = pd.read_excel(DB_FILE, sheet_name=short_name)
        # Sort by most recent first (assuming appending means last row is most recent)
        df = df.iloc[::-1]
        # Fill NaN with empty string for JSON serialization
        df = df.fillna('')
        return jsonify(df.to_dict(orient='records'))
    except Exception as e:
        return jsonify([])

@app.route('/api/export')
def export_excel():
    try:
        return send_file(DB_FILE, as_attachment=True)
    except Exception as e:
        return str(e)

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
    app.run(debug=True, port=5000)

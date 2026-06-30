# 🧾 Pro Invoice Generator

![App Version](https://img.shields.io/badge/Version-v1.0.0-blue)
![Python](https://img.shields.io/badge/Python-3.10+-blueviolet)
![Flask](https://img.shields.io/badge/Flask-Backend-green)

**Pro Invoice Generator** is a sleek, modern, and locally hosted SaaS-style application designed for professionals to generate pixel-perfect, print-ready invoices (GST and Non-GST). It relies on a local Excel database (`pandas`), ensuring your data is 100% private and offline-capable, while checking for Over-The-Air (OTA) updates to keep your software current.

---

## ✨ Key Features

- **Multi-Company Management:** Effortlessly switch between different corporate profiles without mixing up invoice sequences.
- **Pixel-Perfect Print Layouts:** The templates are meticulously styled to fill an A4 page elegantly with precise CSS borders, bypassing common HTML-to-PDF rendering glitches.
- **Local Excel Database:** All invoices and client lists are saved to a local `Invoices_Database.xlsx` file. No SQL required! You can open it in Excel anytime.
- **Auto-Fill Memory:** Remembers past clients and their GSTIN/PAN info and auto-fills them as you type.
- **OTA Updates:** Automatically checks the GitHub repository for the latest releases and notifies you via an in-app banner if an update is available.
- **Proforma & Tax Invoices:** Handles normal serialized Tax Invoices and un-serialized Proforma invoices distinctly.
- **Digital & Physical Signatures:** Easily toggle between a digital signature block or a blank physical signing space.

---

## 🛠️ Tech Stack

- **Backend:** Python, Flask, Pandas, Openpyxl, Requests
- **Frontend:** Vanilla HTML, CSS, JavaScript (No external UI frameworks to ensure strict print fidelity)
- **Database:** Local Excel (`.xlsx`) Document

---

## 🚀 How to Run Locally

1. **Clone the Repository:**
   ```bash
   git clone https://github.com/Somesh-Thakur/Pro-Invoice-Gen.git
   cd Pro-Invoice-Gen
   ```

2. **Install Dependencies:**
   ```bash
   pip install flask pandas openpyxl requests
   ```

3. **Run the App:**
   ```bash
   python app.py
   ```

4. **Open in Browser:**
   Navigate to `http://localhost:5000` to access the application dashboard.

---

## 📦 How to Build the Executable Installer

To distribute this software so anyone can install and use it easily, you will compile the Python code into a single `.exe` file, and then package it into an installer.

### Step 1: Compile with PyInstaller (auto-py-to-exe)

We use `auto-py-to-exe` because it provides a nice graphical interface for PyInstaller.

1. **Install auto-py-to-exe:**
   ```bash
   pip install auto-py-to-exe
   ```
2. **Launch the Interface:**
   ```bash
   auto-py-to-exe
   ```
3. **Configure the Build:**
   * **Script Location:** Select your `app.py` file.
   * **Onefile:** Select `One Directory` (recommended for faster startup) or `One File`.
   * **Console Window:** Select `Console Based` (to see backend logs) or `Window Based (hide the console)` for a clean production app.
   * **Icon:** Select a professional `.ico` file for your app.
   * **Additional Files:** **CRITICAL STEP**. You MUST add the `templates` and `static` folders so they are bundled with the executable. Click "Add Folder" and select them.

4. **Convert:** Click the blue **"Convert .py to .exe"** button. Your compiled app will be generated in the `output` folder.

### Step 2: Create the Setup Installer (Inno Setup)

To make a professional "Next -> Next -> Finish" installer for Windows users:

1. Download and install [Inno Setup](https://jrsoftware.org/isinfo.php).
2. Open Inno Setup and select **"Create a new script file using the Script Wizard"**.
3. **Application Information:** Enter "Pro Invoice Generator" and your name.
4. **Application Folder:** Allow it to install to `Program Files`.
5. **Application Files:** 
   * For the "Application main executable file", browse and select the `app.exe` generated in the `output` folder from Step 1.
   * Click **"Add folder"** and select the ENTIRE `output/app` directory (if you used One Directory mode) so all dependencies are included.
6. **Shortcuts:** Check the box to create a desktop shortcut.
7. Finish the wizard and hit **Compile**.
8. Inno Setup will generate a professional `mysetup.exe` installer that you can share with anyone!

---

## 🤝 Contributing

Contributions, issues, and feature requests are welcome! Feel free to check the [issues page](https://github.com/Somesh-Thakur/Pro-Invoice-Gen/issues).

## 📝 License

This project is licensed under the MIT License - see the LICENSE file for details.

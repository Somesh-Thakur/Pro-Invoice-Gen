<div align="center">
  <img src="https://raw.githubusercontent.com/Somesh-Thakur/Pro-Invoice-Gen/main/static/images/logo.png" width="200" alt="Pro Invoice Generator Logo">
  <h1>Pro Invoice Generator v1.0.0</h1>
  <p><i>A professional, offline-first billing & invoice management software.</i></p>
</div>

---

## ⚡ Features
- **Pixel-Perfect Printing:** Generates flawlessly formatted GST and Non-GST PDF invoices using modern CSS techniques that exactly match standard industrial print requirements.
- **Smart Data Auto-Fill:** Remembers your clients automatically. The next time you bill the same client, it auto-fills their GSTIN, PAN, Address, and Phone.
- **Pure Python Backend:** Zero reliance on heavy C-extensions or external database servers. Completely local and entirely self-contained.
- **Over-The-Air Updates:** Never get left behind. The built-in GitHub OTA updater automatically pings for new versions and discreetly notifies you when an upgrade is ready.
- **100% Offline Capable:** Since the entire UI is built on a local Flask server, you can generate invoices even when you have zero internet connection.
- **Smart App Control (SAC) Bypassing:** Built on a completely native and signed portable environment. No more annoying Windows 11 SmartScreen warnings!

---

## 🚀 Easy Installation (No Setup Required!)

We know you just want to get straight to billing. That is why we built a fully portable, zero-installation executable. 

1. Go to the **[Releases Tab](https://github.com/Somesh-Thakur/Pro-Invoice-Gen/releases/latest)** on the right side of this page.
2. Download `pro invoice gen.zip`.
3. Extract the ZIP file anywhere on your computer (e.g., your Desktop or Documents folder).
4. Double-click the **`Start Invoice App.vbs`** file inside the folder.
5. Your browser will instantly open the app!

*Note: Since it is a completely contained environment, it will not trigger Windows Smart App Control or require Administrator privileges.*

---

## 🛠️ For Developers

If you want to modify the source code, the project is structured simply:
- **`app.py`:** The main Flask backend. Now entirely `openpyxl` driven to avoid C-extension signing issues.
- **`templates/index.html`:** The HTML/CSS structure that defines the exact layout of the printable invoice.
- **`build_portable.ps1`:** The custom PowerShell builder script. If you make modifications, simply run this script and it will automatically package a fresh `dist/Portable-Invoice-Gen` folder using a Microsoft-signed Python embeddable engine.

### Building from Source:
```powershell
git clone https://github.com/Somesh-Thakur/Pro-Invoice-Gen.git
cd "Pro-Invoice-Gen"
.\build_portable.ps1
```

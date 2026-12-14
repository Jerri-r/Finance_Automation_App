# Finance_Automation_App

Automated multi-currency financial reconciliation desktop application (`Finance Reconciliation Studio`) for ERP A and ERP B ledger data. It validates headers, fetches daily exchange rates, standardizes and converts amounts to USD, detects mismatches and missing records, exports a formatted discrepancy list with optional AI suggestions and email alerts, and generates Word and PPT management reports via a desktop GUI.

## Quick Start for New Users

### Windows (Recommended)
1. Click **Code -> Download ZIP** on this GitHub page and extract the folder (or clone it via `git clone https://github.com/Jerri-r/Finance_Automation_App.git`).
2. Make sure **Python 3** is installed on your computer (with **Add Python to PATH** enabled).
3. Open the extracted folder and **double-click `start.bat`** directly to launch the application — no terminal commands or manual `main_gui.py` execution required.
   - Tip: Right-click `start.bat` and choose **Send to -> Desktop (create shortcut)** if you want a desktop icon.
   - On first launch, if `openpyxl`, `pandas`, `matplotlib`, `python-docx`, or `python-pptx` is missing, the app will automatically install them and restart into the GUI.

### macOS / Linux
Open a terminal in the project root directory and run:
```bash
chmod +x start.sh
./start.sh
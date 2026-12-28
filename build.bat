@echo off
REM Build a single-file Windows .exe for the Form 26AS to Excel app.
REM Run this on Windows after:  pip install -r requirements.txt
pyinstaller --noconfirm --clean --onefile --windowed ^
    --name Form26AS_to_Excel ^
    --collect-all pdfplumber ^
    --collect-all pdfminer ^
    form26as_to_excel.py
echo.
echo Done. The .exe is in the dist folder.

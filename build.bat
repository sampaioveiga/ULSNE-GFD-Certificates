@echo off
py -3 -m venv build_venv
call build_venv\Scripts\activate.bat
pip install -r requirements.txt
pyinstaller --onefile --name GFD-Certificados --windowed ^
  --hidden-import=win32com --hidden-import=win32com.client ^
  --hidden-import=pythoncom --hidden-import=pywintypes ^
  --collect-data=docx ^
  run.py

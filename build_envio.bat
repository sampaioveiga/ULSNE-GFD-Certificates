@echo off
py -3 -m venv build_venv
call build_venv\Scripts\activate.bat
pip install -r requirements.txt
pyinstaller --onefile --name GFD-Envio-Certificados --windowed ^
  run_envio.py

@echo off
REM Builds CIF_Management_System.exe into the "dist" folder.
python -m pip install -r requirements.txt pyinstaller pillow
python -m PyInstaller --noconfirm --onefile --windowed ^
  --name CIF_Management_System ^
  --add-data "cif_background.png;." ^
  --icon assets\app_icon.png ^
  cif_app.py
echo.
echo Done. Your exe is in the dist folder.
pause

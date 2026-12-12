@echo off
rem สร้าง AMR_Report.exe  (ต้องมี Python 3.10+ บน Windows)
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm AMR_Report.spec
echo.
echo ได้ไฟล์ dist\AMR_Report.exe
pause

@echo off
title Build CRV Photo Processor EXE
cd /d "%~dp0"
py -3 -m pip install --upgrade pip
py -3 -m pip install -r requirements.txt
py -3 -m PyInstaller --noconfirm --clean --onedir --windowed --name CRV_Photo_Processor --collect-all playwright --collect-all openpyxl --collect-all PIL crv_photo_processor.py
echo.
echo Build finished. Application folder: dist\CRV_Photo_Processor
pause

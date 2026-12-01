@echo off
rem This file is ASCII-only on purpose (avoids code page problems in cmd).
rem The Japanese exe name is applied by the rename step below.
cd /d "%~dp0"
echo === Installing libraries ===
python -m pip install pandas openpyxl pyinstaller || goto :error
echo === Building exe (takes a few minutes) ===
python -m PyInstaller --noconfirm --clean --onefile --noconsole --name SalesListCleaner app_gui.py || goto :error
python -c "import os; os.replace('dist/SalesListCleaner.exe', 'dist/営業リストクレンジングツール.exe')" || goto :error
echo.
echo Done: the exe is in the dist folder.
echo (Output files are created in the same folder as the exe)
pause
exit /b 0
:error
echo Build failed. Please check the messages above.
pause
exit /b 1

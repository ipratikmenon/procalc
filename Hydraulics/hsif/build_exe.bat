@echo off
rem Builds hmb_tool.exe (run on Windows with Python 3.10+)
py -m pip install --upgrade pyinstaller openpyxl
py -m PyInstaller --onefile --name hmb_tool --console --add-data "..\hmbbuilder.py;." --paths .. hmb_tool.py
echo.
echo Built: dist\hmb_tool.exe   (drag an HSIF .json or HMB .xlsx onto it)
pause

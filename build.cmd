@echo off
cd /d "%~dp0"
if not exist .venv python -m venv .venv
.venv\Scripts\python -m pip install -q -r requirements.txt
.venv\Scripts\python -m pytest -q
if errorlevel 1 exit /b 1
.venv\Scripts\python -c "import datetime; open('hc_build.py', 'w', encoding='utf-8').write('BUILD_DATE = %%r\n' %% datetime.datetime.now().strftime('%%Y-%%m-%%d %%H:%%M'))"
.venv\Scripts\python -m PyInstaller --noconfirm --onefile --windowed --name HandyConvert --add-data "ui.html;." --add-data "THIRD_PARTY_NOTICES.md;." --paths "..\HandyCore" --collect-submodules handy_core --collect-data handy_core --collect-data pdfminer --collect-data pptx --collect-data docx --collect-data mammoth --collect-data openpyxl handy_convert.py
echo.
echo dist\HandyConvert.exe

@echo off
REM Bam dup de mo chuong trinh tinh (can Python 3.10 tro len, tick "Add to PATH").
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  echo Lan dau chay: dang cai dat, doi 1-2 phut...
  py -3 -m venv .venv
)
call .venv\Scripts\activate
python -m pip install -q -r requirements.txt
echo Dang mo trinh duyet... (dong cua so nay de tat chuong trinh)
streamlit run app.py
pause

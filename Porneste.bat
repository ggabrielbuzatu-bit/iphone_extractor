@echo off
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo Python nu este instalat. Instaleaza-l de pe python.org si bifeaza "Add Python to PATH".
  pause
  exit /b 1
)
echo Instalez componentele necesare (doar prima data)...
python -m pip install --quiet -r requirements.txt
if errorlevel 1 (
  echo Instalarea a esuat. Verifica internetul.
  pause
  exit /b 1
)
python iphone_extractor.py
if errorlevel 1 pause

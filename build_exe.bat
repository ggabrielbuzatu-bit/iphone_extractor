@echo off
chcp 65001 >nul
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo Python nu este instalat. Instaleaza-l de pe python.org si bifeaza "Add Python to PATH".
  pause
  exit /b 1
)
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :err
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
python -m PyInstaller --noconfirm --windowed --name iPhoneExtractor --collect-all pillow_heif --hidden-import win32timezone iphone_extractor.py
if errorlevel 1 goto :err
powershell -NoProfile -Command "Compress-Archive -Path 'dist\iPhoneExtractor\*' -DestinationPath 'iPhoneExtractor-windows.zip' -Force"
echo.
echo Gata. Aplicatia este in dist\iPhoneExtractor\iPhoneExtractor.exe
echo Arhiva pentru distribuit: iPhoneExtractor-windows.zip
pause
exit /b 0
:err
echo A aparut o eroare la build.
pause
exit /b 1

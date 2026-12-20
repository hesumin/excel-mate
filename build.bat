@echo off
rem One-click packaging: build a single-file dist\ExcelMate.exe
chcp 65001 >nul
setlocal
cd /d "%~dp0"

where pyinstaller >nul 2>nul
if errorlevel 1 (
    echo [ERROR] pyinstaller not found. Run: pip install -r requirements.txt
    pause
    exit /b 1
)

pyinstaller --noconfirm --clean --onefile --windowed ^
  --name ExcelMate ^
  --icon "resources\icon.ico" ^
  --add-data "resources\icon.ico;resources" ^
  --exclude-module pandas --exclude-module numpy --exclude-module matplotlib ^
  --exclude-module PIL --exclude-module tkinter --exclude-module IPython ^
  --exclude-module PySide6.QtQml --exclude-module PySide6.QtQuick ^
  --exclude-module PySide6.QtQuick3D --exclude-module PySide6.QtQuickWidgets ^
  --exclude-module PySide6.QtNetwork --exclude-module PySide6.QtPdf ^
  --exclude-module PySide6.QtPdfWidgets --exclude-module PySide6.QtMultimedia ^
  --exclude-module PySide6.QtWebEngineCore --exclude-module PySide6.QtWebEngineWidgets ^
  --exclude-module PySide6.QtWebEngineQuick --exclude-module PySide6.QtWebSockets ^
  --exclude-module PySide6.QtWebChannel --exclude-module PySide6.QtCharts ^
  --exclude-module PySide6.QtDataVisualization --exclude-module PySide6.Qt3DCore ^
  --exclude-module PySide6.QtOpenGL --exclude-module PySide6.QtSql ^
  --exclude-module PySide6.QtTest --exclude-module PySide6.QtXml ^
  --exclude-module PySide6.QtDBus --exclude-module PySide6.QtDesigner ^
  --exclude-module PySide6.QtHelp --exclude-module PySide6.QtRemoteObjects ^
  --exclude-module PySide6.QtScxml --exclude-module PySide6.QtSpatialAudio ^
  --exclude-module PySide6.QtStateMachine --exclude-module PySide6.QtTextToSpeech ^
  --exclude-module PySide6.QtHttpServer --exclude-module PySide6.QtGraphs ^
  --exclude-module PySide6.QtLocation --exclude-module PySide6.QtPositioning ^
  --exclude-module PySide6.QtSensors --exclude-module PySide6.QtSerialPort ^
  --exclude-module PySide6.QtBluetooth --exclude-module PySide6.QtNfc ^
  --exclude-module PySide6.QtConcurrent --exclude-module PySide6.QtNetworkAuth ^
  main.py
if errorlevel 1 (
    echo.
    echo [ERROR] Packaging failed, see messages above.
    pause
    exit /b 1
)

echo.
echo Packaging finished: dist\ExcelMate.exe
pause

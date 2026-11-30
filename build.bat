@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo.
echo ====================================================
echo   AI智能報帳系統 --- 打包成 exe
echo ====================================================
echo.
python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo [安裝] PyInstaller...
    python -m pip install pyinstaller
)
if exist build rmdir /s /q build
if exist "dist\AI智能報帳系統" rmdir /s /q "dist\AI智能報帳系統"
if not exist release mkdir release

echo [打包] 開始打包...
python -m PyInstaller --noconfirm --clean --onedir --windowed ^
    --name "AI智能報帳系統" --icon "%~dp0icon\logo.ico" ^
    --distpath dist --workpath build --specpath build ^
    crm_gui.py
if errorlevel 1 (
    echo [ERROR] 打包失敗
    pause & exit /b 1
)

echo [複製] 使用說明、範本、說明圖片、圖示放到 exe 旁（不放 config.json：第一次執行會自動建立）
set "OUT=dist\AI智能報帳系統"
copy /y "使用說明.txt" "%OUT%\" >nul
xcopy /e /i /y "icon" "%OUT%\icon" >nul
xcopy /e /i /y "表格範本" "%OUT%\表格範本" >nul
xcopy /e /i /y "說明圖片" "%OUT%\說明圖片" >nul

echo [ZIP] 壓縮...
powershell -NoProfile -Command "Compress-Archive -Path 'dist\AI智能報帳系統' -DestinationPath 'release\AIExpenseReport.zip' -Force"
python tools\make_version_json.py

echo.
echo ====================================================
echo   完成！
echo   輸出: dist\AI智能報帳系統\AI智能報帳系統.exe
echo   ZIP : release\AIExpenseReport.zip
echo   發佈到 GitHub：python tools\publish_github.py
echo ====================================================
pause

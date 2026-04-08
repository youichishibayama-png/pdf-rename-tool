@echo off
chcp 65001 > nul
echo ============================================
echo  PDF一括リネームツール - exe化スクリプト
echo ============================================
echo.

REM 仮想環境の確認
if not exist "venv\Scripts\activate.bat" (
    echo [ERROR] 仮想環境が見つかりません。
    echo 先に以下のコマンドを実行してください:
    echo   python -m venv venv
    echo   venv\Scripts\activate
    echo   pip install -r requirements.txt
    pause
    exit /b 1
)

call venv\Scripts\activate

echo [1/2] PyInstallerでビルド中...
pyinstaller ^
    --onefile ^
    --windowed ^
    --name "PDF一括リネームツール" ^
    --icon NONE ^
    --hidden-import pdfplumber ^
    --hidden-import anthropic ^
    --collect-all pdfplumber ^
    --collect-all anthropic ^
    app.py

if %ERRORLEVEL% neq 0 (
    echo.
    echo [ERROR] ビルドに失敗しました。
    pause
    exit /b 1
)

echo.
echo [2/2] 完了！
echo.
echo dist フォルダに "PDF一括リネームツール.exe" が生成されました。
echo.
pause

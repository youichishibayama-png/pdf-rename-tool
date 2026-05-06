@echo off
chcp 65001 > nul
echo ============================================
echo  申告帳票PDF整理ツール - exe化スクリプト
echo ============================================
echo.

REM 仮想環境の確認・自動作成
if not exist "venv\Scripts\activate.bat" (
    echo [1/4] 仮想環境を作成中...
    python -m venv venv
    if %ERRORLEVEL% neq 0 (
        echo.
        echo [ERROR] Python が見つかりません。
        echo https://www.python.org からPython 3.10以上をインストールしてください。
        pause
        exit /b 1
    )
) else (
    echo [1/4] 仮想環境を確認しました。
)

call venv\Scripts\activate

echo [2/4] 必要なライブラリをインストール中...
pip install -r requirements.txt --quiet
if %ERRORLEVEL% neq 0 (
    echo [ERROR] ライブラリのインストールに失敗しました。
    pause
    exit /b 1
)

echo [3/4] exeファイルをビルド中...
pyinstaller ^
    --onefile ^
    --windowed ^
    --name "申告帳票PDF整理ツール" ^
    --hidden-import pypdf ^
    --collect-all pypdf ^
    app.py

if %ERRORLEVEL% neq 0 (
    echo.
    echo [ERROR] ビルドに失敗しました。
    pause
    exit /b 1
)

echo [4/4] 完了！
echo.
echo dist フォルダに "申告帳票PDF整理ツール.exe" が生成されました。
echo このexeファイルをスタッフに配布してください。
echo （Pythonが入っていないPCでも動作します）
echo.
pause

@echo off
chcp 65001 > nul
title 売上明細集計ツール

echo.
echo  ========================================================
echo   売上明細集計ツール
echo  ========================================================
echo.
echo  【実行前に必ず確認してください】
echo.
echo    1. 取引先から届いた「売上明細」Excelファイルを
echo       01_取込フォルダ の中に保存しましたか？
echo.
echo    2. 02_出力\売上_累積データ.xlsx を Excel で
echo       開いたままになっていませんか？（閉じてください）
echo.
echo  --------------------------------------------------------
echo   上記を確認できたら、このウインドウをクリックして
echo   Enter キーを押してください。
echo   ※ 中止する場合は Ctrl+C を押してください。
echo  --------------------------------------------------------
echo.
pause > nul

echo.
echo  処理を開始します...
echo.

:: スクリプトのあるフォルダを基準にPythonを実行
set SCRIPT_DIR=%~dp0
set SCRIPT="%SCRIPT_DIR%売上集計.py"

:: このPCに入っているPythonを自動で探す
set PYTHON=

where py >nul 2>nul
if %errorlevel% == 0 set PYTHON=py

if not defined PYTHON (
    where python >nul 2>nul
    if %errorlevel% == 0 set PYTHON=python
)

:: PATHに無い場合は、よくあるインストール先を直接探す
if not defined PYTHON (
    for %%D in (
        "%LocalAppData%\Programs\Python\Python31*\python.exe"
        "%LocalAppData%\Programs\Python\Python3*\python.exe"
        "%ProgramFiles%\Python3*\python.exe"
        "%ProgramFiles(x86)%\Python3*\python.exe"
    ) do (
        if not defined PYTHON (
            for %%F in (%%D) do (
                if not defined PYTHON set PYTHON="%%F"
            )
        )
    )
)

if not defined PYTHON (
    echo.
    echo  このPCにはPythonが入っていないようです。
    echo  https://www.python.org/downloads/ からインストールしてください。
    echo  （インストール時に「Add python.exe to PATH」に必ずチェック）
    echo.
    pause
    exit /b 1
)

echo  必要な部品（openpyxl / pandas）を確認しています...
%PYTHON% -m pip install --quiet --disable-pip-version-check -r "%SCRIPT_DIR%requirements.txt"

%PYTHON% %SCRIPT%

echo.
echo  ========================================================
if %errorlevel% == 0 (
    echo   処理が完了しました。
    echo   02_出力\売上_累積データ.xlsx を開いて結果を確認してください。
) else (
    echo   エラーが発生しました。
    echo   上のメッセージを確認して対処してください。
)
echo  ========================================================
echo.
pause

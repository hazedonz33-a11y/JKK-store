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
set PYTHON="C:\Users\hazez\AppData\Local\Programs\Python\Python312\python.exe"
set SCRIPT="%SCRIPT_DIR%売上集計.py"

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

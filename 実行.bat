@echo off
echo ============================================================
echo 給与・賞与明細 自動抽出ツール
echo ============================================================
echo.

REM 仮想環境を有効化
call .venv\Scripts\activate.bat

REM スクリプトを実行
python extract_payslips_to_excel.py

REM 完了後、少し待機
echo.
echo 処理が完了しました。Enterキーを押して終了してください。
pause > nul

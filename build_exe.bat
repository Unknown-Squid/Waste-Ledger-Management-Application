@echo off
echo ============================================
echo  Building Waste Ledger Management...
echo ============================================
pip install openpyxl reportlab pillow matplotlib pyinstaller --quiet

python -m PyInstaller --clean ^
    --distpath "WasteLedgerManagement-Release" ^
    --workpath "build" ^
    WasteLedgerManagement.spec

echo.
echo Cleaning up build temp files...
rmdir /s /q build 2>nul

echo.
echo ============================================
if exist "WasteLedgerManagement-Release\WasteLedgerManagement.exe" (
    echo  SUCCESS! Application is ready in:
    echo  WasteLedgerManagement-Release\
) else (
    echo  BUILD FAILED - check errors above.
)
echo ============================================
pause

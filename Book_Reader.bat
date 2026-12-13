@echo off
title Book Reader
"C:\Users\Lenovo\AppData\Local\Programs\Python\Python313\python.exe" "C:\Users\Lenovo\Downloads\Book Reader\Beautiful_Book_Reader.py"
if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Something went wrong. See message above.
    pause
)

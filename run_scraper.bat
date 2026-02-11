@echo off
if "%~1"=="" (
    C:\Users\FerDT\AppData\Local\Programs\Python\Python312\python.exe rally_scraper.py input.txt
) else (
    C:\Users\FerDT\AppData\Local\Programs\Python\Python312\python.exe rally_scraper.py %*
)
pause

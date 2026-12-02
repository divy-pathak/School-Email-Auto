@echo off
cd /d "%~dp0"
echo Installing required package (first time only)...
python -m pip install -q -r requirements.txt
:menu
echo.
echo ===== NLF School Email Sender =====
echo 1. Send ONE test email to myself
echo 2. Send next 20 schools
echo 3. Send to ALL remaining schools
echo 4. Retry failed schools
echo 5. Exit
set "choice="
set /p choice=Choose 1-5: 
if "%choice%"=="1" goto test
if "%choice%"=="2" python send_emails.py --limit 20
if "%choice%"=="3" python send_emails.py
if "%choice%"=="4" python send_emails.py --retry-failed
if "%choice%"=="5" exit /b
goto menu
:test
set /p em=Your email address: 
python send_emails.py --test-to %em%
goto menu

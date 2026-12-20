@echo off
set "CHROME=C:\Program Files\Google\Chrome\Application\chrome.exe"
if not exist "%CHROME%" set "CHROME=C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"

set "PROFILE=%~dp0debug_out\profile_chrome"
if not exist "%PROFILE%" mkdir "%PROFILE%"

echo Opening Chrome with debugging port 9222...
start "" "%CHROME%" ^
    --remote-debugging-port=9222 ^
    --user-data-dir="%PROFILE%" ^
    --no-first-run ^
    --no-default-browser-check ^
    --disable-blink-features=AutomationControlled ^
    --disable-infobars ^
    --lang=fr-FR

echo Chrome launched. You can now run the Python script.
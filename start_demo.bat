@echo off
rem One-click start: local FastAPI demo + cloudflared public tunnel
setlocal
cd /d "%~dp0"

echo [1/2] starting demo server on 127.0.0.1:8011 ...
start "pagewright-server" ".venv\Scripts\python.exe" -m uvicorn app:app --host 127.0.0.1 --port 8011

timeout /t 6 >nul

echo [2/2] starting cloudflared tunnel ...
echo Look for the https://xxxx.trycloudflare.com URL below.
tools\bin\cloudflared.exe tunnel --url http://127.0.0.1:8011 --no-autoupdate --protocol http2

endlocal

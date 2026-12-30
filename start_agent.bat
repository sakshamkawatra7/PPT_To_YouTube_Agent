@echo off
cd /d "%~dp0"
call .ytagent\Scripts\activate
python -m uvicorn server:app --host 127.0.0.1 --port 8000

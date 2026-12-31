@echo off
where n8n >nul 2>&1 || (echo n8n is not installed. Install it with: npm install -g n8n & exit /b 1)
set N8N_LISTEN_ADDRESS=127.0.0.1
set N8N_SECURE_COOKIE=false
call n8n

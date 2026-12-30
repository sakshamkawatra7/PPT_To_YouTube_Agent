@echo off
cd /d "%~dp0"
call .ytagent\Scripts\activate
python ppt_youtube_agent.py --process-next --upload
pause

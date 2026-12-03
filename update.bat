@echo off
cd /d "%~dp0"
echo Downloaders update ho rahe hain (agar download band ho jaye to ye chalayein)...
python -m pip install -U "yt-dlp[default]" gallery-dl
pause

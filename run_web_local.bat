@echo off
title Office Toolkit Local Web Server
echo Dang khoi dong Office Toolkit tai http://localhost:8765 ...
echo (De dung lai, chi can dong cua so nay)
start "" "http://localhost:8765"
python -m http.server 8765 --directory "%~dp0"

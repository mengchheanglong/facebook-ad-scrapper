@echo off
cd /d "%~dp0"
if not exist inbox mkdir inbox
start "" explorer.exe "%~dp0inbox"
start "" "https://www.facebook.com/ads/library/?active_status=active&ad_type=all&country=KH&publisher_platforms[0]=facebook"
python -X utf8 links.py
if errorlevel 1 pause

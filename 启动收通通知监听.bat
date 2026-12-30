@echo off
chcp 65001 >nul
title Property Management System
cd /d "%~dp0"

py -u ocr_wechat_popup.py --title 通联好老板

echo.
pause

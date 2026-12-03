@echo off
cd /d "%~dp0"
title ClipBridge - LAN Clipboard Bridge
powershell -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0clipbridge.ps1" %*
pause

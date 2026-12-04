@echo off
title Path MTU Diagnostic Tool
cd /d "%~dp0"
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0Test-Mtu.ps1"
exit /b 0

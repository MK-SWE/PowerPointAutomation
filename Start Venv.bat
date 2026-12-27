@echo off
cd /d "%~dp0"
powershell.exe -NoExit -ExecutionPolicy Bypass -Command "& { Set-ExecutionPolicy -Scope Process Bypass; .\.ppt\Scripts\Activate.ps1 }"
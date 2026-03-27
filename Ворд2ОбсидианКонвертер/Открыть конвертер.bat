@echo off
chcp 65001 >nul
python "%~dp0obsidian_converter.py"
if errorlevel 1 pause

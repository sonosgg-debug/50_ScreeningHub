@echo off
chcp 65001 > nul
cd /d "%~dp0"
python deploy_oracle.py
pause

@echo off
REM Opreste toate procesele python (inclusiv serverul Loto/Joker)
taskkill /F /IM python.exe >nul 2>&1

@echo off
REM Creeaza un task in Task Scheduler care porneste serverul la logon
set TASK_NAME=LotoJokerServer
set "SCRIPT_PATH=d:\2_Jan\Numere_loto\start_server.bat"

REM Sterge task-ul vechi daca exista deja
schtasks /Delete /TN "%TASK_NAME%" /F >nul 2>&1

REM Creeaza task nou la logon pentru utilizatorul curent, care ruleaza scriptul de start server
schtasks /Create ^
    /TN "%TASK_NAME%" ^
    /TR "%SCRIPT_PATH%" ^
    /SC ONLOGON ^
    /RL HIGHEST ^
    /F

echo Task-ul %TASK_NAME% a fost creat. Serverul va porni automat la logon.
pause

@echo off
title lists
md C:\lists\temp\lx\lists\out 2>nul
cd /d C:\lists
copy /y U:\lists\one.cmd . >nul
set SH=U:\lists
:again
if exist %SH%\stop.txt exit
if exist %SH%\kill.txt (
del %SH%\kill.txt
taskkill /f /im Fuzz.exe
)
for %%f in (%SH%\go*.txt) do for /f %%n in (%%f) do (
del %%f
move /y %SH%\r%%n.cmd . >nul
start "" /b cmd /c one.cmd %%n
)
ping -n 2 127.0.0.1 >nul
goto again

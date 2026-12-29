@echo off
rem The test server for this user. off.bat takes it away again.
set K=HKCU\Software\Classes\CLSID\{7B1F3A10-5C1D-4E55-9A41-0D5B0C0E9002}
reg add HKCU\Software\Classes\UbeTest.Box /ve /d "UBE test box" /f >nul
reg add HKCU\Software\Classes\UbeTest.Box\CLSID /ve /d "{7B1F3A10-5C1D-4E55-9A41-0D5B0C0E9002}" /f >nul
reg add HKCU\Software\Classes\UbeTest.Box\Insertable /ve /f >nul
reg add %K% /ve /d "UBE test box" /f >nul
reg add %K%\ProgID /ve /d "UbeTest.Box" /f >nul
reg add %K%\Insertable /ve /f >nul
reg add %K%\Verb\0 /ve /d "&Edit,0,2" /f >nul
reg add %K%\Verb\1 /ve /d "&Second,0,2" /f >nul
reg add %K%\InprocServer32 /ve /d "mscoree.dll" /f >nul
reg add %K%\InprocServer32 /v ThreadingModel /d "Apartment" /f >nul
reg add %K%\InprocServer32 /v Class /d "UbeBox.Box" /f >nul
reg add %K%\InprocServer32 /v Assembly /d "UbeBox, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null" /f >nul
reg add %K%\InprocServer32 /v RuntimeVersion /d "v4.0.30319" /f >nul
reg add %K%\InprocServer32 /v CodeBase /d "%~dp0UbeBox.dll" /f >nul

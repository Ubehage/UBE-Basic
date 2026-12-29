@echo off
reg delete HKCU\Software\Classes\UbeTest.Box /f >nul
reg delete HKCU\Software\Classes\CLSID\{7B1F3A10-5C1D-4E55-9A41-0D5B0C0E9002} /f >nul

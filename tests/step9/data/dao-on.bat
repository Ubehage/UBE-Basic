@echo off
reg add "HKCU\Software\Classes\DAO.DBEngine.120\CLSID" /ve /d "{00000100-0000-0010-8000-00AA006D2EA4}" /f
reg add "HKCU\Software\Classes\Wow6432Node\CLSID\{00000100-0000-0010-8000-00AA006D2EA4}" /v AppID /d "{5A1B6B5E-3B0E-4C0B-9C63-7A64B1C0DA03}" /f
reg add "HKCU\Software\Classes\CLSID\{00000100-0000-0010-8000-00AA006D2EA4}" /v AppID /d "{5A1B6B5E-3B0E-4C0B-9C63-7A64B1C0DA03}" /f
reg add "HKCU\Software\Classes\AppID\{5A1B6B5E-3B0E-4C0B-9C63-7A64B1C0DA03}" /v DllSurrogate /d "" /f
reg add "HKCU\Software\Classes\Wow6432Node\AppID\{5A1B6B5E-3B0E-4C0B-9C63-7A64B1C0DA03}" /v DllSurrogate /d "" /f

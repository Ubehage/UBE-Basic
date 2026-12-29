@echo off
rem Takes away what engine-hide.bat made.
for %%v in (120 140 150 160 170) do reg delete "HKCU\Software\Classes\DAO.DBEngine.%%v" /f

@echo off
rem Hides the database engine from this user: each name that the Data control asks for leads to a class that is not there.
for %%v in (120 140 150 160 170) do reg add "HKCU\Software\Classes\DAO.DBEngine.%%v\CLSID" /ve /d "{5A1B6B5E-3B0E-4C0B-9C63-7A64B1C0DA04}" /f

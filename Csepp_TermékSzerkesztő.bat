@echo off
chcp 65001 > nul
REM Ez a batch fájl elindítja a ProductEditor.ps1 PowerShell szkriptet.

echo Indítás: ProductEditor.ps1...
REM A PowerShell GUI új ablakban indul, a batch ablak bezáródhat.
start "Csepp Cuki Termékszerkesztő" /B powershell.exe -ExecutionPolicy Bypass -NoProfile -File "%~dp0ProductEditor.ps1"

REM Megjegyzés: A %~dp0 biztosítja, hogy a szkript a batch fájl könyvtárából fusson,
REM így a ProductEditor.ps1-nek is ott kell lennie. 
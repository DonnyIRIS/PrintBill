@echo off
rem Double-click to install PrintBill for the person signed in. Put this file on the desktop.
rem It runs the same install as the one-line command in the README: the newest release from GitHub, checked.
title Install PrintBill
setlocal
rem Started from a PowerShell 7 window, Windows PowerShell would look for its own commands in the wrong place.
set "PSModulePath="
echo.
echo  Installing PrintBill. This takes about a minute.
echo  A window will then ask which printer client jobs print on.
echo.
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072; & ([scriptblock]::Create((Invoke-RestMethod -UseBasicParsing 'https://raw.githubusercontent.com/DonnyIRIS/PrintBill/main/Install-PrintBill.ps1')))"
if errorlevel 1 (
  echo.
  echo  PrintBill was NOT installed. Take a picture of this window and send it to Don.
  echo.
  pause
  exit /b 1
)
exit /b 0

@echo off
rem Double-click to open the graphical converter, or drag files/folders onto this file.
if "%~1"=="" (
  start "" powershell.exe -WindowStyle Hidden -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Convert-ToMarkdown.ps1"
) else (
  powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0Convert-ToMarkdown.ps1" %*
)

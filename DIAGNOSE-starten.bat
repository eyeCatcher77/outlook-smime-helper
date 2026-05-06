@echo off
REM S/MIME Tool - DIAGNOSE-Modus
REM Zeigt Fehler an, falls das Skript nicht startet.

echo ============================================
echo  S/MIME Tool - Diagnose
echo ============================================
echo.
echo Skript-Pfad: %~dp0SMIME-Tool.ps1
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Write-Host 'PowerShell-Version:' $PSVersionTable.PSVersion; Write-Host 'Execution Policy:' (Get-ExecutionPolicy); Write-Host ''; try { & '%~dp0SMIME-Tool.ps1' } catch { Write-Host '--- FEHLER ---' -ForegroundColor Red; Write-Host $_.Exception.Message -ForegroundColor Red; Write-Host ''; Write-Host '--- Stacktrace ---' -ForegroundColor Yellow; Write-Host $_.ScriptStackTrace -ForegroundColor Yellow }"

echo.
echo ============================================
echo  Fertig. Druecke eine Taste zum Schliessen.
echo ============================================
pause >nul

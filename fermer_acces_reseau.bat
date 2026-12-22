@echo off
title Generateur RFI - fermeture du pare-feu
net session >nul 2>&1
if %errorlevel% neq 0 (
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)
powershell -NoProfile -Command "Remove-NetFirewallRule -DisplayName 'Generateur RFI (port 5000)' -ErrorAction SilentlyContinue; Write-Host 'Acces reseau ferme.'"
pause

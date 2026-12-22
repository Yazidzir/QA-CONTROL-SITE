@echo off
title Generateur RFI - ouverture du pare-feu
rem Ouvre le port 5000 du pare-feu Windows, uniquement pour les PC du meme reseau local (LocalSubnet).
rem A lancer une seule fois. Windows demande l'autorisation administrateur.

net session >nul 2>&1
if %errorlevel% neq 0 (
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

powershell -NoProfile -Command ^
  "Remove-NetFirewallRule -DisplayName 'Generateur RFI (port 5000)' -ErrorAction SilentlyContinue;" ^
  "New-NetFirewallRule -DisplayName 'Generateur RFI (port 5000)' -Direction Inbound -Protocol TCP -LocalPort 5000 -RemoteAddress LocalSubnet -Action Allow -Profile Any | Out-Null;" ^
  "Write-Host 'Regle creee : port 5000 ouvert pour le reseau local uniquement.'"

echo.
echo Pour refermer l'acces : lancer fermer_acces_reseau.bat
pause

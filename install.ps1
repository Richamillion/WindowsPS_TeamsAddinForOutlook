# WindowsPS_TeamsAddinForOutlook - Copyright (C) 2025 Richamillion (https://github.com/Richamillion)
# Licensed under the GNU General Public License v3.0. Keep this notice when you share or change this file.

# Install latest online version of Teams
Write-Host "Installing new Teams..." -NoNewline
Start-Process "C:\AppInstalelrs\Teams\teamsbootstrapper.exe" -ArgumentList "-p" -Wait
Write-Host " done!"

# Install Teams Outlook Add-in
Write-Host "Installing Teams Outlook Add-in..." -NoNewline
$outlookaddin = Get-ChildItem "C:\Program Files\WindowsApps\MSTeams*" -Recurse -Filter "MicrosoftTeamsMeetingAddinInstaller.msi" -ErrorAction SilentlyContinue |
    Select-Object -First 1 -ExpandProperty FullName

if ($outlookaddin) {
    Start-Process msiexec.exe -ArgumentList "/i `"$outlookaddin`" ALLUSERS=1 /quiet /norestart" -Wait
    Write-Host " done!"
}
else {
    Write-Host " failed!"
    Write-Warning "Could not find MicrosoftTeamsMeetingAddinInstaller.msi"
}

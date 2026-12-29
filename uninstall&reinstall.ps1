# WindowsPS_TeamsAddinForOutlook - Copyright (C) 2025 Richamillion (https://github.com/Richamillion)
# Licensed under the GNU General Public License v3.0. Keep this notice when you share or change this file.

# Stop Teams and Outlook
Write-Host "Stopping Teams and Outlook processes..." -NoNewline
Get-Process -Name "Teams","ms-teams","OUTLOOK" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Write-Host " done!"

# Uninstall Teams Outlook Add-in
Write-Host "Uninstalling Teams Outlook Add-in..." -NoNewline
$addinUninstallKeys = @(
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*",
    "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*"
)

$addinEntries = Get-ItemProperty -Path $addinUninstallKeys -ErrorAction SilentlyContinue |
    Where-Object {
        $_.DisplayName -like "Microsoft Teams Meeting Add-in*" -or
        $_.DisplayName -like "Teams Meeting Add-in for Microsoft Office*"
    }

foreach ($entry in $addinEntries) {
    if ($entry.PSChildName -match '^\{[0-9A-Fa-f\-]+\}$') {
        Start-Process msiexec.exe -ArgumentList "/x $($entry.PSChildName) /quiet /norestart" -Wait
    }
    elseif ($entry.UninstallString) {
        $uninstall = $entry.UninstallString.Trim()
        if ($uninstall -match 'msiexec(\.exe)?\s') {
            $uninstall = $uninstall -replace '/I', '/X'
            $uninstall = $uninstall -replace '/i', '/x'
            if ($uninstall -notmatch '/quiet')     { $uninstall += ' /quiet' }
            if ($uninstall -notmatch '/norestart') { $uninstall += ' /norestart' }
            Start-Process cmd.exe -ArgumentList "/c $uninstall" -Wait
        }
    }
}

Remove-Item -Path "HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins\TeamsAddin.FastConnect" -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -Path "HKCU:\SOFTWARE\Microsoft\Office\Outlook\Addins\TeamsAddin.FastConnect" -Recurse -Force -ErrorAction SilentlyContinue
Write-Host " done!"

# Uninstall new Teams
Write-Host "Uninstalling Teams..." -NoNewline
Get-AppxPackage -AllUsers -Name "MSTeams" -ErrorAction SilentlyContinue | ForEach-Object {
    try {
        Remove-AppxPackage -Package $_.PackageFullName -AllUsers -ErrorAction SilentlyContinue
    } catch {
        Write-Warning "Could not remove Teams package $($_.PackageFullName)"
    }
}

Get-AppxProvisionedPackage -Online | Where-Object {
    $_.DisplayName -eq "MSTeams"
} | ForEach-Object {
    try {
        Remove-AppxProvisionedPackage -Online -PackageName $_.PackageName -ErrorAction SilentlyContinue | Out-Null
    } catch {
        Write-Warning "Could not remove provisioned Teams package $($_.PackageName)"
    }
}
Write-Host " done!"

# Install latest online version of Teams
# Only run the bootstrapper if it's there and signed by Microsoft, since it runs with admin rights
Write-Host "Installing new Teams..." -NoNewline
$bootstrapper = "C:\AppInstallers\Teams\teamsbootstrapper.exe"
if (-not (Test-Path $bootstrapper)) {
    Write-Host " failed!"
    Write-Warning "Could not find $bootstrapper"
} else {
    $signature = Get-AuthenticodeSignature -FilePath $bootstrapper
    if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
        Write-Host " failed!"
        Write-Warning "$bootstrapper is not validly signed by Microsoft (status: $($signature.Status)). Not running it."
    } else {
        Start-Process $bootstrapper -ArgumentList "-p" -Wait
        Write-Host " done!"
    }
}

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

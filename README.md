# WindowsPS_TeamsAddinForOutlook

Makes sure the Teams Meeting add-in for Outlook gets installed with the new Teams.

When the new Teams is installed with Microsoft's `teamsbootstrapper.exe`, the Outlook add-in doesn't always install. These scripts install new Teams and then install the add-in from the MSI that ships inside the Teams package.

## Scripts

| Script | What it does |
|---|---|
| `install.ps1` | Installs new Teams with the bootstrapper, then installs the Teams Meeting add-in for all users |
| `uninstall&reinstall.ps1` | Closes Teams and Outlook, removes the add-in and new Teams (for all users and the provisioned package), then installs both again |

## Requirements

- `teamsbootstrapper.exe` from Microsoft, saved at `C:\AppInstallers\Teams\` (or change the path in the script)
- Admin rights, since both scripts install software for all users

## Usage

Run the script you need from an elevated PowerShell session, or run it from Group Policy, for example as a logon script, or with a scheduled task that runs after Teams or Outlook opens or closes.

## License

Copyright (C) 2025 [Richamillion](https://github.com/Richamillion). Licensed under the [GNU General Public License v3.0](LICENSE): you can use, share and change it, as long as you keep this credit and share your changes under the same license.

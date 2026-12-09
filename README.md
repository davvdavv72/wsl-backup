# WSL Vault

A single PowerShell script (`WslBackup.ps1`) that backs up, checks and restores WSL distributions. It has a GUI and a command-line mode. It works in Windows PowerShell 5.1 and PowerShell 7.

## Quick start

```powershell
.\WslBackup.ps1                      # open the GUI
.\WslBackup.ps1 -CreateShortcut      # add "WSL Vault" to the Start menu and desktop
.\WslBackup.ps1 -InstallSchedule     # weekly on Sunday at 20:00, plus a catch-up after the laptop wakes
```

If scripts are blocked: `Unblock-File .\WslBackup.ps1`, or run it with `powershell -ExecutionPolicy Bypass -File .\WslBackup.ps1`.

## Command line

| Command | What it does |
|---|---|
| `-Backup` | Runs `wsl --shutdown`, exports with `--vhd`, saves a SHA256 checksum, then deletes old backups so only `-Keep` remain |
| `-Backup -IfOlderThanDays 6 -SkipIfRunning -Notify` | The command the scheduled task runs |
| `-List` / `-Status` | Show your backups, distros and schedule |
| `-Verify [-File x] [-All]` | Recompute the checksum and compare it with the stored one (with no file given: the newest backup) |
| `-Restore [-File x] [-SafetyBackup] [-Force]` | Replace the distro with a backup (with no file given: the newest backup) |
| `-Restore -File x -NewName Ubuntu-Test` | Restore alongside as a new distro. The original is not touched |
| `-InstallSchedule [-Day Sunday] [-At 20:00] [-NoWakeTrigger]` | Create or update the scheduled task |
| `-RemoveSchedule` | Delete the scheduled task |

Options you can add to any command: `-Distro Ubuntu`, `-BackupDir "$env:OneDrive\WSL-Backups"`, `-Keep 5`.
Exit codes: `0` success or nothing to do, `1` error, `3` another backup, restore or check is already running.

## How it works

- **Backup files**: each backup is `Ubuntu-yyyy-MM-dd_HHmmss.vhdx` plus a small `.vhdx.json` file. The JSON holds the SHA256 checksum, the default user ID, the size and how long the backup took.
- **Staging**: the export is first written to `%LOCALAPPDATA%\WslBackup\staging`, checksummed there, and only then moved into OneDrive. OneDrive never sees, or syncs, a half-written file.
- **Retention**: only the newest 5 backups of each distro are kept (`-Keep`). The `.json` files don't count towards that limit.
- **Schedule**: a weekly trigger plus a trigger when the laptop wakes from sleep (Power-Troubleshooter event 1 or Kernel-Power event 507, after a 5-minute delay). Both run with `-IfOlderThanDays 6`, so a wake only creates a backup when one is due. `StartWhenAvailable` makes a missed weekly run start as soon as the laptop is available. With `-SkipIfRunning`, a scheduled run won't close your open WSL sessions until the last backup is 14 days old.
- **Restore**: checks the backup's checksum before touching anything. It can take a safety backup first, and it restores your default user (otherwise `wsl --import` would log you in as root). It also restores the "default distro" setting and starts the restored distro once to check that it boots.
- **Logs**: in `%LOCALAPPDATA%\WslBackup\logs`, one file per month. Logs are kept for 12 months.

## Notes

- A backup **shuts down all WSL distros**, including Docker Desktop's engine. The GUI warns you first; the scheduled task waits until WSL isn't in use.
- Backups are roughly the same size as the distro's disk. Check you have enough OneDrive space for 5 of them.
- If OneDrive has made a backup online-only, checking or restoring it downloads it first. The **Stored** column shows `Cloud only` for these.
- After restoring by replacing the distro, Windows Terminal may show a new profile for it, because the distro has a new GUID.

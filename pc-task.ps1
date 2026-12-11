# Checks the Workday companies from this PC every 15 minutes while you are signed in.
# Needs TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID in the .env file next to this script.
#   Set up:  powershell -ExecutionPolicy Bypass -File pc-task.ps1
#   Remove:  powershell -ExecutionPolicy Bypass -File pc-task.ps1 -Remove
param([switch]$Remove)
$ErrorActionPreference = 'Stop'
$name = 'JobWatcher-Workday'
if ($Remove) { Unregister-ScheduledTask $name -Confirm:$false; "Removed $name"; return }

$python = Join-Path $PSScriptRoot '.venv\Scripts\pythonw.exe'
$action = New-ScheduledTaskAction -Execute $python -Argument 'watcher.py --pc' -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 15)
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
    -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 14)
Register-ScheduledTask $name -Action $action -Trigger $trigger -Settings $settings -Force `
    -Description 'Checks Workday career sites and sends Telegram alerts (job-watcher)' | Select-Object TaskName, State

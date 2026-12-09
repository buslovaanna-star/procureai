$ErrorActionPreference = 'Stop'
$taskPythonw = Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\python\pythonw.exe'
$taskRunner = Join-Path $PSScriptRoot 'telegram_background.py'
if (-not (Test-Path -LiteralPath $taskPythonw)) { throw 'Pythonw runtime not found' }
if (-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'telegram_data\config.json'))) { throw 'Configure the bot first' }
$taskStartup = [Environment]::GetFolderPath('Startup')
$taskShortcut = Join-Path $taskStartup 'ProcureAI Telegram Bot.lnk'
$taskShell = New-Object -ComObject WScript.Shell
$taskLink = $taskShell.CreateShortcut($taskShortcut)
$taskLink.TargetPath = $taskPythonw
$taskLink.Arguments = '"' + $taskRunner + '"'
$taskLink.WorkingDirectory = $PSScriptRoot
$taskLink.WindowStyle = 7
$taskLink.Description = 'ProcureAI Telegram bot: start automatically at Windows sign-in'
$taskLink.Save()
Write-Output ('Autostart installed: ' + $taskShortcut)

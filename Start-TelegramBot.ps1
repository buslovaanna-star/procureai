$ErrorActionPreference = 'Stop'
try {
    $taskPython = Join-Path $env:USERPROFILE '.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe'
    if (-not (Test-Path -LiteralPath $taskPython)) {
        throw 'Python runtime not found. Ask Codex to update this launcher.'
    }
    Write-Host 'Starting ProcureAI Telegram bot...'
    Write-Host 'Use the separate token window. Click Paste, then Connect.'
    & $taskPython (Join-Path $PSScriptRoot 'telegram_bot.py')
    if ($LASTEXITCODE -ne 0) {
        Write-Host 'Bot could not start. The message above explains the next check.' -ForegroundColor Yellow
    }
} catch {
    Write-Host 'Launcher failed. Check that the Python runtime and telegram_bot.py exist.' -ForegroundColor Red
} finally {
    Read-Host 'Press Enter when you are ready to finish'
}

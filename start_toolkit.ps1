# Ultimate Toolkit - PowerShell Launcher
# Developer: Om Patel (ompatel4423@gmail.com | +91 9629813371)

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location -Path $ScriptDir

if (Test-Path "$ScriptDir\Antigravity_Enterprise_Toolkit.exe") {
    Start-Process "$ScriptDir\Antigravity_Enterprise_Toolkit.exe"
    exit
}

if (Test-Path "$ScriptDir\dist\Antigravity_Enterprise_Toolkit\Antigravity_Enterprise_Toolkit.exe") {
    Start-Process "$ScriptDir\dist\Antigravity_Enterprise_Toolkit\Antigravity_Enterprise_Toolkit.exe"
    exit
}

if (Get-Command pythonw -ErrorAction SilentlyContinue) {
    Start-Process pythonw -ArgumentList "run_toolkit.py"
    exit
}

python run_toolkit.py

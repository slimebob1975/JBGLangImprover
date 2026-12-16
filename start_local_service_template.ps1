# ===================== CONFIG (edit these) ==================================
# Base folders (absolute paths)
$TempDir   = 'C:\...'
$DevRoot   = 'C:\...\JBGLangImprover'

# Base Python interpreter (only needed to create the virtual environment)
$BasePython = 'C:\...\python.exe'

# Virtual environment
$VenvName  = 'langimprover_venv'
$VenvDir   = Join-Path $TempDir $VenvName
$VenvRequirements = '.\requirements.txt'

# Use the configured venv's Python for pip, tests and Uvicorn.
$Py        = Join-Path $VenvDir 'Scripts\python.exe'

# Local web service
$App        = 'app.main:app'
$Port       = 8060
#
# ===================== END CONFIG (do not edit) =============================
#

# PowerShell errors stop startup. Native exit codes must also be checked,
# including in Windows PowerShell 5.1, where a nonzero exit is not a throw.
$ErrorActionPreference = 'Stop'

function Invoke-Checked {
    param(
        [Parameter(Mandatory)][string]$Exe,
        [Parameter(Mandatory)][string[]]$Arguments
    )
    & $Exe @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "$Exe failed with exit code $LASTEXITCODE. Local startup stopped."
    }
}

# Always restore the caller's working directory, also on failure.
function Invoke-InDir {
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock
    )
    Push-Location -LiteralPath $Path
    try   { & $ScriptBlock }
    finally { Pop-Location }
}

Get-Command git.exe -CommandType Application -ErrorAction Stop | Out-Null
if (!(Test-Path -LiteralPath (Join-Path $DevRoot '.git')) -or
    !(Test-Path -LiteralPath (Join-Path $DevRoot 'app\main.py') -PathType Leaf)) {
    throw "Invalid JBGLangImprover repository directory: $DevRoot"
}

# Do not activate/deactivate a shell environment or use Python from PATH.
Invoke-InDir -Path $DevRoot -ScriptBlock {
    Write-Host "Updating repository..." -ForegroundColor Cyan
    Invoke-Checked git.exe @('pull', '--ff-only')

    if (!(Test-Path -LiteralPath $VenvRequirements -PathType Leaf)) {
        throw "Requirements file not found: $VenvRequirements"
    }
    New-Item -ItemType Directory -Force -Path $TempDir | Out-Null
    if (!(Test-Path -LiteralPath $Py -PathType Leaf)) {
        if (!(Test-Path -LiteralPath $BasePython -PathType Leaf)) {
            throw "Base Python not found: $BasePython"
        }
        Write-Host "Creating venv: $VenvDir" -ForegroundColor Yellow
        Invoke-Checked $BasePython @('-m', 'venv', $VenvDir)
    }
    if (!(Test-Path -LiteralPath $Py -PathType Leaf)) {
        throw "Virtual environment Python not found: $Py"
    }

    Write-Host "Installing dependencies..." -ForegroundColor Cyan
    Invoke-Checked $Py @('-m', 'pip', 'install', '--upgrade', 'pip')
    Invoke-Checked $Py @('-m', 'pip', 'install', '-r', $VenvRequirements)

    Write-Host "Running the full isolated regression suite..." -ForegroundColor Cyan
    Invoke-Checked $Py @('-m', 'pytest', '-q')

    Write-Host "All tests passed. Starting Uvicorn..." -ForegroundColor Green
    Invoke-Checked $Py @('-m', 'uvicorn', $App, '--reload', '--host', '127.0.0.1', '--port', "$Port", '--log-level', 'debug')
}

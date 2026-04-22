$ErrorActionPreference = "Stop"

$script:ProjectRoot = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot ".."))
$script:ProcessDir = Join-Path $script:ProjectRoot "processo"
$script:MonitorScript = Join-Path $script:ProjectRoot "monitor.js"
$script:LogDir = Join-Path $script:ProcessDir "monitor_data\\service_logs"
$script:ServiceLog = Join-Path $script:LogDir "monitor_service.log"
$script:StdOutLog = Join-Path $script:LogDir "monitor_stdout.log"
$script:StdErrLog = Join-Path $script:LogDir "monitor_stderr.log"

function Write-ServiceLog {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    Add-Content -LiteralPath $script:ServiceLog -Value "[$timestamp] $Message"
}

function Resolve-ExecutablePath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$CommandName
    )

    $command = Get-Command $CommandName -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $command) {
        throw "Nao encontrei o executavel '$CommandName' no PATH."
    }

    return $command.Source
}

function Resolve-PythonExecutablePath {
    $pythonCommand = Resolve-ExecutablePath -CommandName "python"

    try {
        $resolved = (& $pythonCommand -c "import sys; print(sys.executable)" 2>$null | Select-Object -First 1)
        $resolved = [string]::Concat($resolved).Trim()
        if ($resolved) {
            return $resolved
        }
    }
    catch {
        # Se falhar, usamos o comando resolvido acima.
    }

    return $pythonCommand
}

function Test-MonitorAlreadyRunning {
    $escapedProjectRoot = [Regex]::Escape($script:ProjectRoot)
    $processes = Get-CimInstance Win32_Process -Filter "Name = 'node.exe'" -ErrorAction SilentlyContinue

    foreach ($process in $processes) {
        $commandLine = [string]($process.CommandLine)
        if (-not $commandLine) {
            continue
        }
        if ($commandLine -match "monitor\.js" -and $commandLine -match $escapedProjectRoot) {
            Write-ServiceLog "Monitor ja estava em execucao. PID=$($process.ProcessId). Nenhuma nova instancia foi iniciada."
            return $true
        }
    }

    return $false
}

New-Item -ItemType Directory -Force -Path $script:LogDir | Out-Null
Write-ServiceLog "Launcher iniciado."

if (-not (Test-Path -LiteralPath $script:MonitorScript)) {
    throw "Arquivo monitor.js nao encontrado em $($script:MonitorScript)."
}

if (Test-MonitorAlreadyRunning) {
    exit 0
}

$nodeExecutable = Resolve-ExecutablePath -CommandName "node"
$pythonExecutable = Resolve-PythonExecutablePath

Write-ServiceLog "Usando Node em '$nodeExecutable'."
Write-ServiceLog "Usando Python em '$pythonExecutable'."

$env:PYTHON_CMD = $pythonExecutable

Push-Location $script:ProjectRoot
try {
    Write-ServiceLog "Iniciando monitor.js."
    $process = Start-Process `
        -FilePath $nodeExecutable `
        -ArgumentList "`"$script:MonitorScript`"" `
        -WorkingDirectory $script:ProjectRoot `
        -WindowStyle Hidden `
        -RedirectStandardOutput $script:StdOutLog `
        -RedirectStandardError $script:StdErrLog `
        -PassThru

    Write-ServiceLog "monitor.js iniciado em segundo plano. PID=$($process.Id)."
    exit 0
}
finally {
    Pop-Location
}

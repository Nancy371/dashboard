param(
  [ValidateSet("start", "check", "stop", "run-backend", "run-frontend")]
  [string]$Action = "check"
)

$ErrorActionPreference = "Stop"
$Root = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$BackendPort = 8000
$FrontendPort = 5173
$VenvPython = Join-Path $Root "backend\.venv\Scripts\python.exe"
$Logs = Join-Path $Root "logs"

function Test-Runner {
  param([string]$FilePath, [string[]]$Arguments)
  if ([string]::IsNullOrWhiteSpace($FilePath)) { return $null }
  try {
    $output = & $FilePath @Arguments 2>&1
    if ($LASTEXITCODE -eq 0 -or $null -eq $LASTEXITCODE) {
      return ($output | Select-Object -First 1)
    }
  } catch {
    return $null
  }
  return $null
}

function Find-Python {
  # 1. 项目根目录下 .venv\Scripts\python.exe
  if (Test-Path $VenvPython) {
    $version = Test-Runner $VenvPython @("--version")
    if ($version) {
      return [pscustomobject]@{ FilePath = $VenvPython; Args = @(); Label = ".venv\Scripts\python.exe"; Version = $version }
    }
  }
  # 2. py -3
  $py = Get-Command py -ErrorAction SilentlyContinue
  if ($py) {
    $version = Test-Runner $py.Source @("-3", "--version")
    if ($version) {
      return [pscustomobject]@{ FilePath = $py.Source; Args = @("-3"); Label = "py -3"; Version = $version }
    }
  }
  # 3. python (PATH)
  foreach ($cmd in Get-Command python -All -ErrorAction SilentlyContinue) {
    $version = Test-Runner $cmd.Source @("--version")
    if ($version) {
      return [pscustomobject]@{ FilePath = $cmd.Source; Args = @(); Label = $cmd.Source; Version = $version }
    }
  }
  # 4. 环境变量 DASHBOARD_PYTHON
  if ($env:DASHBOARD_PYTHON -and (Test-Path $env:DASHBOARD_PYTHON)) {
    $version = Test-Runner $env:DASHBOARD_PYTHON @("--version")
    if ($version) {
      return [pscustomobject]@{ FilePath = $env:DASHBOARD_PYTHON; Args = @(); Label = $env:DASHBOARD_PYTHON; Version = $version }
    }
  }
  return $null
}

function Find-Node {
  foreach ($cmd in Get-Command node -All -ErrorAction SilentlyContinue) {
    $version = Test-Runner $cmd.Source @("--version")
    if ($version) {
      return [pscustomobject]@{ FilePath = $cmd.Source; Args = @(); Label = $cmd.Source; Version = $version }
    }
  }
  if ($env:DASHBOARD_NODE -and (Test-Path $env:DASHBOARD_NODE)) {
    $version = Test-Runner $env:DASHBOARD_NODE @("--version")
    if ($version) {
      return [pscustomobject]@{ FilePath = $env:DASHBOARD_NODE; Args = @(); Label = $env:DASHBOARD_NODE; Version = $version }
    }
  }
  return $null
}

function Test-PortFree {
  param([int]$Port)
  $listener = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
  return ($null -eq $listener)
}

function Show-FileStatus {
  param([string]$RelativePath, [string]$Label)
  $path = Join-Path $Root $RelativePath
  if (Test-Path $path) {
    Write-Host "[OK] $Label`: $RelativePath"
  } else {
    Write-Host "[MISSING] $Label`: $RelativePath"
  }
}

function Test-RequiredFiles {
  $required = @(
    "baseline\phase2-approved\manifest.json",
    "data-output\phase2_validation_metrics.json",
    "data-output\phase2_sku_summary_metrics.csv",
    "data-output\phase2_sku_region_metrics.csv",
    "data-output\phase2_metrics.json"
  )
  foreach ($file in $required) {
    if (-not (Test-Path (Join-Path $Root $file))) {
      throw "Required file is missing: $file"
    }
  }
}

function Clear-StalePid {
  param([string]$FileName, [string]$Label)
  $path = Join-Path $Logs $FileName
  if (-not (Test-Path $path)) { return }
  $pidValue = (Get-Content $path -ErrorAction SilentlyContinue | Select-Object -First 1)
  if (-not $pidValue) {
    Remove-Item $path -Force -ErrorAction SilentlyContinue
    return
  }
  $proc = Get-Process -Id $pidValue -ErrorAction SilentlyContinue
  if (-not $proc) {
    Write-Host "$Label stale pid removed: $pidValue"
    Remove-Item $path -Force -ErrorAction SilentlyContinue
  }
}

function Wait-Port {
  param(
    [int]$Port,
    [int]$Seconds = 30
  )
  $deadline = (Get-Date).AddSeconds($Seconds)
  while ((Get-Date) -lt $deadline) {
    if (-not (Test-PortFree $Port)) { return $true }
    Start-Sleep -Milliseconds 500
  }
  return $false
}

function Quote-Cmd {
  param([string]$Value)
  return '"' + ($Value -replace '"', '""') + '"'
}

function Start-DetachedCommand {
  param(
    [string]$Title,
    [string]$FilePath,
    [string[]]$Arguments,
    [string]$WorkingDirectory,
    [string]$LogFile,
    [string]$ErrFile
  )
  "" | Set-Content $LogFile -Encoding UTF8
  "" | Set-Content $ErrFile -Encoding UTF8
  $argText = ($Arguments | ForEach-Object { Quote-Cmd $_ }) -join " "
  $command = 'start ' + (Quote-Cmd $Title) + ' /b ' + (Quote-Cmd $FilePath) + ' ' + $argText + ' 1>' + (Quote-Cmd $LogFile) + ' 2>' + (Quote-Cmd $ErrFile)
  Push-Location $WorkingDirectory
  try {
    & $env:ComSpec /d /s /c $command | Out-Null
  } finally {
    Pop-Location
  }
}

function Write-PidFromPort {
  param([int]$Port, [string]$PidFile)
  $listener = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($listener -and $listener.OwningProcess) {
    [string]$listener.OwningProcess | Set-Content $PidFile -Encoding ASCII
    return $listener.OwningProcess
  }
  return $null
}

function Invoke-Url {
  param([string]$Url, [int]$Seconds = 10)
  try {
    return Invoke-WebRequest -Uri $Url -UseBasicParsing -TimeoutSec $Seconds
  } catch {
    return $null
  }
}

function Start-ServiceProcess {
  param(
    [string]$FilePath,
    [string[]]$Arguments,
    [string]$WorkingDirectory,
    [string]$PidFile,
    [string]$LogFile,
    [string]$ErrFile
  )
  "" | Set-Content $LogFile -Encoding UTF8
  "" | Set-Content $ErrFile -Encoding UTF8
  $psi = [System.Diagnostics.ProcessStartInfo]::new()
  $psi.FileName = $FilePath
  foreach ($arg in $Arguments) { [void]$psi.ArgumentList.Add($arg) }
  $psi.WorkingDirectory = $WorkingDirectory
  $psi.UseShellExecute = $false
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true
  $proc = [System.Diagnostics.Process]::new()
  $proc.StartInfo = $psi
  $outWriter = [System.IO.StreamWriter]::new($LogFile, $true, [System.Text.Encoding]::UTF8)
  $errWriter = [System.IO.StreamWriter]::new($ErrFile, $true, [System.Text.Encoding]::UTF8)
  $proc.add_OutputDataReceived({
    param($sender, $eventArgs)
    if ($eventArgs.Data -ne $null) { $outWriter.WriteLine($eventArgs.Data); $outWriter.Flush() }
  })
  $proc.add_ErrorDataReceived({
    param($sender, $eventArgs)
    if ($eventArgs.Data -ne $null) { $errWriter.WriteLine($eventArgs.Data); $errWriter.Flush() }
  })
  [void]$proc.Start()
  $proc.Id | Set-Content $PidFile -Encoding ASCII
  $proc.BeginOutputReadLine()
  $proc.BeginErrorReadLine()
  try {
    $proc.WaitForExit()
  } finally {
    $outWriter.Close()
    $errWriter.Close()
    Remove-Item $PidFile -Force -ErrorAction SilentlyContinue
  }
}

function Launch-Supervisor {
  param([string]$RunAction, [string]$Title)
  $cmd = 'start "' + $Title + '" /min powershell.exe -NoProfile -ExecutionPolicy Bypass -File "' + $PSCommandPath + '" -Action ' + $RunAction
  & $env:ComSpec /d /c $cmd
}

function Check-Environment {
  Write-Host "=== Dashboard environment check ==="
  $python = Find-Python
  if ($python) {
    Write-Host "Python path: $($python.Label)"
    Write-Host "Python version: $($python.Version)"
  } else {
    Write-Host "Python: not found. Please install Python or check DASHBOARD_PYTHON / bundled runtime path."
  }
  $node = Find-Node
  if ($node) {
    Write-Host "Node path: $($node.Label)"
    Write-Host "Node version: $($node.Version)"
  } else {
    Write-Host "Node: not found. Please install Node or check DASHBOARD_NODE / bundled runtime path."
  }
  foreach ($port in @($FrontendPort, $BackendPort)) {
    $status = if (Test-PortFree $port) { "free" } else { "in use" }
    Write-Host "Port $port`: $status"
  }
  Show-FileStatus "baseline\phase2-approved\manifest.json" "Phase 2 baseline"
  Show-FileStatus "data-output\phase2_validation_metrics.json" "Phase 2 validation metrics"
  Show-FileStatus "data-output\phase2_sku_summary_metrics.csv" "Phase 2 SKU summary"
  Show-FileStatus "data-output\phase2_sku_region_metrics.csv" "Phase 2 SKU-region detail"
  Show-FileStatus "data-output\phase2_metrics.json" "Phase 2 metrics"
  Write-Host "=== Check complete ==="
}

function Start-Dashboard {
  Clear-StalePid "backend.pid" "Backend"
  Clear-StalePid "frontend.pid" "Frontend"
  $python = Find-Python
  if (-not $python) { throw "No usable Python was detected. Please install Python or check DASHBOARD_PYTHON / bundled runtime path." }
  $node = Find-Node
  if (-not $node) { throw "No usable Node was detected. Please install Node or check DASHBOARD_NODE / bundled runtime path." }
  if (-not (Test-PortFree $BackendPort)) { throw "Backend port $BackendPort is already in use. Please run stop-dashboard.bat or close the process." }
  if (-not (Test-PortFree $FrontendPort)) { throw "Frontend port $FrontendPort is already in use. Please run stop-dashboard.bat or close the process." }
  Test-RequiredFiles
  if (-not (Test-Path $Logs)) { New-Item -ItemType Directory -Path $Logs | Out-Null }

  $mode = "compatible mode (simple_server.py + static-server.mjs)"
  Write-Host "Runtime mode: $mode"
  Write-Host "Python: $($python.Label)"
  Write-Host "Node: $($node.Label)"

  $backendArgs = @($python.Args + @("-m", "backend.app.simple_server"))
  Start-DetachedCommand -Title "new-product-dashboard-backend" -FilePath $python.FilePath -Arguments $backendArgs -WorkingDirectory $Root -LogFile (Join-Path $Logs "backend.log") -ErrFile (Join-Path $Logs "backend.err")
  if (-not (Wait-Port $BackendPort 30)) {
    Stop-Dashboard
    throw "Backend did not listen on port $BackendPort within 30 seconds. See logs\backend.err."
  }
  [void](Write-PidFromPort $BackendPort (Join-Path $Logs "backend.pid"))
  $health = Invoke-Url "http://localhost:$BackendPort/api/health" 10
  if (-not $health) {
    Stop-Dashboard
    throw "Backend health check failed within 10 seconds. See logs\backend.err."
  }

  $frontendArgs = @($node.Args + @("static-server.mjs"))
  Start-DetachedCommand -Title "new-product-dashboard-frontend" -FilePath $node.FilePath -Arguments $frontendArgs -WorkingDirectory (Join-Path $Root "frontend") -LogFile (Join-Path $Logs "frontend.log") -ErrFile (Join-Path $Logs "frontend.err")
  if (-not (Wait-Port $FrontendPort 30)) {
    Stop-Dashboard
    throw "Frontend did not listen on port $FrontendPort within 30 seconds. See logs\frontend.err."
  }
  [void](Write-PidFromPort $FrontendPort (Join-Path $Logs "frontend.pid"))
  $home = Invoke-Url "http://localhost:$FrontendPort" 10
  if (-not $home) {
    Stop-Dashboard
    throw "Frontend home page check failed within 10 seconds. See logs\frontend.err."
  }

  & $env:ComSpec /d /c "start http://localhost:$FrontendPort" | Out-Null
  Write-Host "Dashboard started."
  Write-Host "Frontend: http://localhost:$FrontendPort"
  Write-Host "Backend: http://localhost:$BackendPort/api/health"
  Write-Host "Use stop-dashboard.bat to stop the services."
}

function Run-Backend {
  $python = Find-Python
  if (-not $python) { throw "No usable Python was detected." }
  if (-not (Test-Path $Logs)) { New-Item -ItemType Directory -Path $Logs | Out-Null }
  $args = @($python.Args + @("-m", "backend.app.simple_server"))
  Start-ServiceProcess -FilePath $python.FilePath -Arguments $args -WorkingDirectory $Root -PidFile (Join-Path $Logs "backend.pid") -LogFile (Join-Path $Logs "backend.log") -ErrFile (Join-Path $Logs "backend.err")
}

function Run-Frontend {
  $node = Find-Node
  if (-not $node) { throw "No usable Node was detected." }
  if (-not (Test-Path $Logs)) { New-Item -ItemType Directory -Path $Logs | Out-Null }
  $args = @($node.Args + @("static-server.mjs"))
  Start-ServiceProcess -FilePath $node.FilePath -Arguments $args -WorkingDirectory (Join-Path $Root "frontend") -PidFile (Join-Path $Logs "frontend.pid") -LogFile (Join-Path $Logs "frontend.log") -ErrFile (Join-Path $Logs "frontend.err")
}

function Stop-ByPidFile {
  param([string]$FileName, [string]$Label)
  $path = Join-Path $Logs $FileName
  if (-not (Test-Path $path)) {
    Write-Host "$Label pid file not found."
    return
  }
  $pidValue = (Get-Content $path -ErrorAction SilentlyContinue | Select-Object -First 1)
  if (-not $pidValue) {
    Remove-Item $path -Force -ErrorAction SilentlyContinue
    Write-Host "$Label pid file was empty."
    return
  }
  $proc = Get-Process -Id $pidValue -ErrorAction SilentlyContinue
  if ($proc) {
    Stop-Process -Id $pidValue -Force
    Write-Host "$Label process $pidValue stopped."
  } else {
    Write-Host "$Label process $pidValue was not running."
  }
  Remove-Item $path -Force -ErrorAction SilentlyContinue
}

function Stop-Dashboard {
  Write-Host "Stopping dashboard services started by this project..."
  Stop-ByPidFile "backend.pid" "Backend"
  Stop-ByPidFile "frontend.pid" "Frontend"
  foreach ($port in @($BackendPort, $FrontendPort)) {
    $listeners = Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue
    foreach ($listener in $listeners) {
      $pidValue = $listener.OwningProcess
      if ($pidValue) {
        Stop-Process -Id $pidValue -Force -ErrorAction SilentlyContinue
        Write-Host "Stopped process $pidValue listening on port $port."
      }
    }
  }
  Write-Host "Stop command complete."
}

switch ($Action) {
  "check" { Check-Environment }
  "start" { Start-Dashboard }
  "stop" { Stop-Dashboard }
  "run-backend" { Run-Backend }
  "run-frontend" { Run-Frontend }
}

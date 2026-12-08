param(
  [string]$InputPath,
  [string]$OutputPath,
  [Parameter(Mandatory = $true)][ValidateSet("word", "wps")][string]$Engine,
  [string]$ManifestPath,
  [string]$BootstrapPath
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
if ($ManifestPath) {
  if ($InputPath -or $OutputPath) { throw "ManifestPath cannot be combined with InputPath or OutputPath" }
  $jobs = ConvertFrom-Json -InputObject (Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8)
} else {
  if (-not $InputPath -or -not $OutputPath) { throw "InputPath and OutputPath are required" }
  $jobs = @([pscustomobject]@{ inputPath = $InputPath; outputPath = $OutputPath })
}
if ($jobs.Count -eq 0) { return }

function TestPresentation([string]$file) {
  switch -Regex ([System.IO.Path]::GetExtension($file)) {
    '^\.(ppt|pot)[xm]$' { return $true }
    '^\.(doc|dot)[xm]$' { return $false }
    default { throw "Unsupported Office export format" }
  }
}



function InvokeComWithRetry([scriptblock]$Action) {
  for ($attempt = 0; $attempt -lt 120; $attempt++) {
    try {
      return & $Action
    } catch [System.Runtime.InteropServices.COMException] {
      if ($_.Exception.HResult -ne [int]0x80010001) {
        throw [System.Runtime.InteropServices.COMException]::new(
          "office-export-failed",
          $_.Exception.HResult
        )
      }
      Start-Sleep -Milliseconds 250
    }
  }
  throw [System.Runtime.InteropServices.COMException]::new(
    "office-export-failed",
    [int]0x80004005
  )
}

function ConvertExportError([object]$error) {
  if ($error -is [System.Runtime.InteropServices.COMException]) {
    return "office-export-failed:$($error.HResult)"
  }
  if ($error.Exception -and $error.Exception.Message) {
    return $error.Exception.Message
  }
  if ($error.Message) {
    return $error.Message
  }
  return "office-export-failed"
}

function ResolveNewOfficeProcess($Application, [bool]$IsPresentation, [bool]$IsKingsoft, [int[]]$ExistingProcesses) {
  [uint32]$officeProcess = 0
  if ($Application.HWND) {
    $null = [OracleWindow]::GetWindowThreadProcessId([IntPtr]([long]$Application.HWND), [ref]$officeProcess)
    return $officeProcess
  }
  if ($IsPresentation -and -not $IsKingsoft) { return 0 }
  $processName = if ($IsPresentation) { 'wpp' } elseif ($IsKingsoft) { 'wps' } else { 'WINWORD' }
  $officeExecutable = Join-Path $Application.Path "$processName.exe"
  $sessionId = (Get-Process -Id $PID).SessionId
  $newProcesses = @(Get-CimInstance Win32_Process -Filter "Name='$processName.exe' AND SessionId=$sessionId" | Where-Object {
    $ExistingProcesses -notcontains [int]$_.ProcessId -and $_.ExecutablePath -eq $officeExecutable
  })
  $openCount = if ($IsPresentation) { $Application.Presentations.Count } else { $Application.Documents.Count }
  if ($newProcesses.Count -ne 1 -or $openCount -ne 0) { return 0 }
  if ($IsKingsoft) { return $newProcesses[0].ProcessId }
  if ($Application.Visible -or $newProcesses[0].CommandLine -notmatch '(?i)\s[/\-](?:automation|embedding)(?:\s|$)') { return 0 }

  $blank = InvokeComWithRetry { $Application.Documents.Add() }
  try {
    $window = $blank.ActiveWindow
    try {
      $null = [OracleWindow]::GetWindowThreadProcessId([IntPtr]([long]$window.Hwnd), [ref]$officeProcess)
    } finally {
      $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($window)
    }
  } finally {
    try { $blank.Close(0) }
    finally { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($blank) }
  }
  if ($officeProcess -eq $newProcesses[0].ProcessId) { return $officeProcess }
  return 0
}

$isPresentation = TestPresentation $jobs[0].inputPath
foreach ($job in $jobs) {
  if ((TestPresentation $job.inputPath) -ne $isPresentation) { throw "Mixed Office applications in export batch" }
}
if ($isPresentation) {
  $programId = if ($Engine -eq "word") { "PowerPoint.Application" } else { "KWPP.Application" }
} else {
  $programId = if ($Engine -eq "word") { "Word.Application" } else { "KWPS.Application" }
}
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
public static class OracleWindow {
  [DllImport("user32.dll")]
  public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

  [DllImport("ole32.dll")]
  private static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable table);
  [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
  private static extern int CreateFileMoniker(string file, out IMoniker moniker);

  public static object FindOpenDocument(string file) {
    IRunningObjectTable table;
    if (GetRunningObjectTable(0, out table) != 0) return null;
    try {
      IMoniker moniker;
      if (CreateFileMoniker(file, out moniker) != 0) return null;
      try {
        object document;
        return table.GetObject(moniker, out document) == 0 ? document : null;
      } finally { Marshal.ReleaseComObject(moniker); }
    } finally { Marshal.ReleaseComObject(table); }
  }
}
"@

function StartMicrosoftPowerPoint([string]$BootstrapFile) {
  if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { throw 'office-export-session-in-use' }
  $entry = Get-Item 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE' -ErrorAction SilentlyContinue
  if (-not $entry) { throw 'office-export-microsoft-powerpoint-unavailable' }
  $executable = $entry.GetValue('')
  $bootstrapProcess = Start-Process -FilePath $executable -ArgumentList ('"' + $BootstrapFile + '"') -WindowStyle Hidden -PassThru
  $bootstrap = $null
  $connected = $false
  try {
    for ($attempt = 0; $attempt -lt 40; $attempt++) {
      if ($bootstrapProcess.HasExited) { break }
      $bootstrap = [OracleWindow]::FindOpenDocument($BootstrapFile)
      if ($bootstrap) { break }
      Start-Sleep -Milliseconds 250
    }
    if (-not $bootstrap) { throw 'office-export-powerpoint-bootstrap-unavailable' }
    $nativeProcesses = @(Get-Process POWERPNT -ErrorAction SilentlyContinue)
    if ($nativeProcesses.Count -ne 1 -or $nativeProcesses[0].Id -ne $bootstrapProcess.Id -or
        $nativeProcesses[0].Path -ne $executable -or $bootstrap.FullName -ne $BootstrapFile) {
      throw 'office-export-powerpoint-process-unverified'
    }
    $instance = $bootstrap.Application
    if ((Join-Path $instance.Path 'POWERPNT.EXE') -ne $executable) {
      $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($instance)
      throw 'office-export-unexpected-vendor'
    }
    $connected = $true
    return @{ Application = $instance; ProcessId = $bootstrapProcess.Id }
  } finally {
    if ($bootstrap) {
      try { $bootstrap.Close() }
      finally { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($bootstrap) }
    }
    if (-not $connected -and -not $bootstrapProcess.HasExited) {
      $bootstrapProcess.Refresh()
      if ($bootstrapProcess.MainWindowTitle -like "$([System.IO.Path]::GetFileName($BootstrapFile))*") {
        $null = $bootstrapProcess.CloseMainWindow()
      }
    }
  }
}

$mutex = [System.Threading.Mutex]::new($false, "Global\docen-office-com-export")
$ownsMutex = $false
$ownsApplication = $false
$application = $null
try {
  try { $ownsMutex = $mutex.WaitOne() } catch [System.Threading.AbandonedMutexException] { $ownsMutex = $true }
  $existingProcesses = @(Get-Process | Select-Object -ExpandProperty Id)
  $officeProcess = 0
  if ($isPresentation -and $Engine -eq 'word' -and $BootstrapPath) {
    $native = StartMicrosoftPowerPoint $BootstrapPath
    $application = $native.Application
    $officeProcess = $native.ProcessId
  } else {
    $application = InvokeComWithRetry { New-Object -ComObject $programId }
  }
  $officePath = [string]$application.Path
  $isKingsoft = $officePath -match 'Kingsoft'
  if (($Engine -eq 'wps') -ne $isKingsoft) { throw 'office-export-unexpected-vendor' }
  if (-not $officeProcess) {
    $officeProcess = ResolveNewOfficeProcess $application $isPresentation $isKingsoft $existingProcesses
  }
  $ownsApplication = $officeProcess -ne 0 -and $existingProcesses -notcontains [int]$officeProcess
  if (-not $ownsApplication) { throw "office-export-session-in-use" }
  $application.AutomationSecurity = 3
  if ($isPresentation) { $application.DisplayAlerts = 1 } else { $application.DisplayAlerts = 0 }
  $officeName = [string]$application.Name
  $officeVersion = [string]$application.Version
  foreach ($job in $jobs) {
    $document = $null
    $destination = [System.IO.Path]::GetFullPath($job.outputPath)
    $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $destination)
    try {
      $source = [System.IO.Path]::GetFullPath($job.inputPath)
      if ($isPresentation) {
        $document = InvokeComWithRetry { $application.Presentations.Open($source, $true, $false, $false) }
        InvokeComWithRetry { $document.SaveAs($destination, 32) }
      } else {
        try { $document = InvokeComWithRetry { $application.Documents.Open($source, $false, $true, $false) } }
        catch { throw "document-open-failed:$($_.Exception.HResult)" }
        InvokeComWithRetry { $document.ExportAsFixedFormat($destination, 17) }
      }
      if (-not (Test-Path -LiteralPath $destination -PathType Leaf)) { throw "office-export-missing-pdf" }
      $result = [ordered]@{ name = $officeName; version = $officeVersion; path = $officePath }
      if ($ManifestPath) { $result.ok = $true; $result.outputPath = $destination }
      $result | ConvertTo-Json -Compress
    } catch {
      if (-not $ManifestPath) { throw }
      [ordered]@{ ok = $false; outputPath = $destination; error = ConvertExportError $_.Exception } | ConvertTo-Json -Compress
    } finally {
      if ($null -ne $document) {
        try { if ($isPresentation) { $document.Close() } else { $document.Close(0) } }
        finally { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($document) }
      }
    }
  }
} finally {
  try {
    if ($null -ne $application) {
      try {
        if ($ownsApplication) {
          $openCount = if ($isPresentation) { $application.Presentations.Count } else { $application.Documents.Count }
          if ($openCount -eq 0) { $application.Quit() }
        }
      } finally { $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($application) }
    }
  } finally {
    if ($ownsMutex) { $mutex.ReleaseMutex() }
    $mutex.Dispose()
  }
}

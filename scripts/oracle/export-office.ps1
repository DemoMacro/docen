param(
  [string]$InputPath,
  [string]$OutputPath,
  [Parameter(Mandatory = $true)][ValidateSet("word", "wps")][string]$Engine,
  [string]$ManifestPath
)

$ErrorActionPreference = "Stop"
if ($ManifestPath) {
  if ($InputPath -or $OutputPath) { throw "ManifestPath cannot be combined with InputPath or OutputPath" }
  $jobs = @(Get-Content -LiteralPath $ManifestPath -Raw | ConvertFrom-Json)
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
public static class OracleWindow {
  [DllImport("user32.dll")]
  public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
}
"@
$mutex = [System.Threading.Mutex]::new($false, "Global\docen-office-com-export")
$ownsMutex = $false
$ownsApplication = $false
$application = $null
try {
  try { $ownsMutex = $mutex.WaitOne() } catch [System.Threading.AbandonedMutexException] { $ownsMutex = $true }
  $existingProcesses = @(Get-Process | Select-Object -ExpandProperty Id)
  $application = InvokeComWithRetry { New-Object -ComObject $programId }
  $officePath = [string]$application.Path
  $isKingsoft = $officePath -match 'Kingsoft'
  if (($Engine -eq 'wps') -ne $isKingsoft) { throw 'office-export-unexpected-vendor' }
  [uint32]$officeProcess = 0
  if ($application.HWND) {
    $null = [OracleWindow]::GetWindowThreadProcessId([IntPtr]([long]$application.HWND), [ref]$officeProcess)
  } elseif ($isKingsoft) {
    $processName = if ($isPresentation) { 'wpp' } else { 'wps' }
    $officeExecutable = Join-Path $officePath "$processName.exe"
    $newProcesses = @(Get-CimInstance Win32_Process -Filter "Name='$processName.exe'" | Where-Object {
      $existingProcesses -notcontains [int]$_.ProcessId -and $_.ExecutablePath -eq $officeExecutable
    })
    $openCount = if ($isPresentation) { $application.Presentations.Count } else { $application.Documents.Count }
    if ($newProcesses.Count -eq 1 -and $openCount -eq 0) { $officeProcess = $newProcesses[0].ProcessId }
  }
  $ownsApplication = $officeProcess -ne 0 -and $existingProcesses -notcontains [int]$officeProcess
  if (-not $ownsApplication) { throw "office-export-session-in-use" }
  $application.AutomationSecurity = 3
  if ($isPresentation) { $application.DisplayAlerts = 1 } else { $application.DisplayAlerts = 0 }
  $officeName = [string]$application.Name
  $officeVersion = [string]$application.Version
  foreach ($job in $jobs) {
    $document = $null
    $source = [System.IO.Path]::GetFullPath($job.inputPath)
    $destination = [System.IO.Path]::GetFullPath($job.outputPath)
    $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $destination)
    try {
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

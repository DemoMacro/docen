param(
  [Parameter(Mandatory = $true)][string]$InputPath,
  [Parameter(Mandatory = $true)][string]$OutputPath,
  [Parameter(Mandatory = $true)][ValidateSet("word", "wps")][string]$Engine
)

$ErrorActionPreference = "Stop"
$inputPath = (Resolve-Path -LiteralPath $InputPath).Path
$outputPath = [System.IO.Path]::GetFullPath($OutputPath)
$null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $outputPath)
$application = $null
$document = $null
$canQuit = $false
$script:StartedOfficeProcess = $null
$script:InstalledOfficeExecutable = $null
$script:LaunchedOfficeProcesses = @()
$script:ComMutex = [System.Threading.Mutex]::new($false, "Global\docen-office-com-export")
$script:OwnsComMutex = $false

function TestSameFullPath([string]$left, [string]$right) {
  try {
    return [System.IO.Path]::GetFullPath($left) -eq [System.IO.Path]::GetFullPath($right)
  } catch {
    return $false
  }
}

function ReleaseCom([object]$value) {
  if ($null -ne $value) {
    $null = [System.Runtime.InteropServices.Marshal]::ReleaseComObject($value)
  }
}

function UseInstalledOfficeApplication(
  [string]$processName,
  [string]$programId,
  [string]$executableName
) {
  $registryPaths = @(
    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$executableName",
    "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$executableName"
  )
  $executable = $registryPaths |
    Where-Object { Test-Path $_ } |
    ForEach-Object { (Get-ItemProperty $_)."(default)" } |
    Where-Object { $_ } |
    Select-Object -First 1
  if (-not $executable) {
    throw "App Paths registration not found for $executableName"
  }
  $script:InstalledOfficeExecutable = $executable
  $running = Get-Process $processName -ErrorAction SilentlyContinue |
    Where-Object {
      try {
        $_.Path -and (TestSameFullPath $_.Path $executable)
      } catch {
        $false
      }
    }
  if (-not $running) {
    $started = Start-Process -FilePath $executable -ArgumentList "/automation" -WindowStyle Hidden -PassThru
    $script:StartedOfficeProcess = $started
    $script:LaunchedOfficeProcesses += $started
    for ($attempt = 0; $attempt -lt 40; $attempt++) {
      $running = Get-Process $processName -ErrorAction SilentlyContinue
      if ($running) { break }
      Start-Sleep -Milliseconds 250
    }
    if (-not $running) {
      throw "$processName did not start for automation"
    }
  }
  for ($attempt = 0; $attempt -lt 80; $attempt++) {
    try {
      return [System.Runtime.InteropServices.Marshal]::GetActiveObject($programId)
    } catch {
      Start-Sleep -Milliseconds 250
    }
  }
  throw "$programId did not register an automation instance"
}

function InvokeComWithRetry([scriptblock]$Action) {
  for ($attempt = 0; $attempt -lt 120; $attempt++) {
    try {
      return & $Action
    } catch [System.Runtime.InteropServices.COMException] {
      if ($_.Exception.HResult -ne [int]0x80010001) {
        throw
      }
      Start-Sleep -Milliseconds 250
    }
  }
  throw "Office automation did not become available"
}

try {
  try {
    $script:OwnsComMutex = $script:ComMutex.WaitOne([System.Threading.Timeout]::InfiniteTimeSpan)
  } catch [System.Threading.AbandonedMutexException] {
    $script:OwnsComMutex = $true
  }
  $extension = [System.IO.Path]::GetExtension($inputPath).ToLowerInvariant()
  if (".docx", ".docm", ".dotx", ".dotm" -contains $extension) {
    $progId = if ($Engine -eq "word") { "Word.Application" } else { "KWPS.Application" }
    $processesBefore = Get-Process wps -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id
    if (-not $processesBefore) { $processesBefore = @() }
    $application = if ($Engine -eq "word") {
      UseInstalledOfficeApplication "WINWORD" $progId "Winword.exe"
    } else {
      InvokeComWithRetry { New-Object -ComObject $progId }
    }
    $script:LaunchedOfficeProcesses += @(
      Get-Process wps -ErrorAction SilentlyContinue |
        Where-Object { $processesBefore -notcontains $_.Id }
    )
    $canQuit = $script:LaunchedOfficeProcesses.Count -gt 0
    if ($canQuit) {
      $application.Visible = $false
      $application.DisplayAlerts = 0
    }
    try {
      $document = InvokeComWithRetry {
        $application.Documents.Open($inputPath, $false, $true, $false)
      }
    } catch {
      throw "document-open-failed:$($_.Exception.HResult)"
    }
    InvokeComWithRetry { $document.ExportAsFixedFormat($outputPath, 17) }
  } elseif (".pptx", ".pptm", ".potx", ".potm" -contains $extension) {
    $progId = if ($Engine -eq "word") { "PowerPoint.Application" } else { "KWPP.Application" }
    $processesBefore = Get-Process wpp -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id
    if (-not $processesBefore) { $processesBefore = @() }
    $application = if ($Engine -eq "word") {
      UseInstalledOfficeApplication "POWERPNT" $progId "POWERPNT.EXE"
    } else {
      InvokeComWithRetry { New-Object -ComObject $progId }
    }
    $script:LaunchedOfficeProcesses += @(
      Get-Process wpp -ErrorAction SilentlyContinue |
        Where-Object { $processesBefore -notcontains $_.Id }
    )
    $canQuit = $script:LaunchedOfficeProcesses.Count -gt 0
    $document = InvokeComWithRetry {
      $application.Presentations.Open($inputPath, $true, $false, $false)
    }
    InvokeComWithRetry { $document.SaveAs($outputPath, 32) }
  } else {
    throw "Only .docx and .pptx inputs are supported: $extension"
  }
  if (-not (Test-Path -LiteralPath $outputPath)) {
    throw "$Engine did not create $outputPath"
  }
  [ordered]@{
    name = $application.Name
    version = $application.Version
    path = if ($Engine -eq "word") {
      [System.IO.Path]::GetDirectoryName($script:InstalledOfficeExecutable)
    } else {
      $application.Path
    }
  } | ConvertTo-Json -Compress
} finally {
  if ($null -ne $document) {
    if ($extension -eq ".docx") {
      $document.Close(0)
    } else {
      $document.Close()
    }
    ReleaseCom $document
  }
  if ($null -ne $application -and $canQuit) {
    $application.Quit()
  }
  if ($null -ne $application) {
    ReleaseCom $application
  }
  foreach ($process in $script:LaunchedOfficeProcesses) {
    $running = Get-Process -Id $process.Id -ErrorAction SilentlyContinue
    if ($running) {
      Stop-Process -Id $running.Id -Force
    }
  }
  if ($script:OwnsComMutex) {
    $script:ComMutex.ReleaseMutex()
  }
  $script:ComMutex.Dispose()
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

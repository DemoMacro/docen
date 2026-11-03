param(
  [string]$InputPath,
  [string]$OutputPath,
  [Parameter(Mandatory = $true)][ValidateSet("word", "wps")][string]$Engine,
  [string]$ManifestPath
)

$ErrorActionPreference = "Stop"
if ($ManifestPath) {
  if ($InputPath -or $OutputPath) {
    throw "ManifestPath cannot be combined with InputPath or OutputPath"
  }
} else {
  if (-not $InputPath -or -not $OutputPath) {
    throw "InputPath and OutputPath are required when ManifestPath is omitted"
  }
  $inputPath = (Resolve-Path -LiteralPath $InputPath).Path
  $outputPath = [System.IO.Path]::GetFullPath($OutputPath)
  $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $outputPath)
}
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

function ResolveInstalledOfficeExecutable([string]$executableName) {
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
  return $executable
}

function UseInstalledOfficeApplication(
  [string]$processName,
  [string]$programId,
  [string]$executableName
) {
  $executable = ResolveInstalledOfficeExecutable $executableName
  $script:InstalledOfficeExecutable = $executable
  $processesBefore = @(
    Get-Process $processName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id
  )
  $application = InvokeComWithRetry { New-Object -ComObject $programId }
  if (-not $application) {
    throw "$programId did not create an automation instance"
  }
  $script:LaunchedOfficeProcesses += @(
    Get-Process $processName -ErrorAction SilentlyContinue |
      Where-Object { $processesBefore -notcontains $_.Id }
  )
  return $application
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

if ($ManifestPath) {
  $jobs = Get-Content -LiteralPath $ManifestPath -Raw | ConvertFrom-Json
  $firstExtension = if ($jobs.Count -gt 0) {
    [System.IO.Path]::GetExtension($jobs[0].inputPath).ToLowerInvariant()
  } else { "" }
  $isPresentation = (".pptx", ".pptm", ".potx", ".potm") -contains $firstExtension
  $application = $null
  try {
    try {
      $script:OwnsComMutex = $script:ComMutex.WaitOne([System.Threading.Timeout]::InfiniteTimeSpan)
    } catch [System.Threading.AbandonedMutexException] {
      $script:OwnsComMutex = $true
    }
    if ($isPresentation) {
      if ($Engine -eq "word") {
        $application = UseInstalledOfficeApplication "POWERPNT" "PowerPoint.Application" "POWERPNT.EXE"
      } else {
        $application = UseInstalledOfficeApplication "wpp" "KWPP.Application" "wpp.exe"
      }
    } elseif ($Engine -eq "word") {
      $application = UseInstalledOfficeApplication "WINWORD" "Word.Application" "Winword.exe"
    } else {
      $application = UseInstalledOfficeApplication "wps" "KWPS.Application" "wps.exe"
    }
    $application.Visible = $false
    $application.DisplayAlerts = 0
    $officeName = [string]$application.Name
    $officeVersion = [string]$application.Version
    $officePath = [string]$application.Path
    foreach ($job in $jobs) {
      $document = $null
      $inputPath = [System.IO.Path]::GetFullPath($job.inputPath)
      $outputPath = [System.IO.Path]::GetFullPath($job.outputPath)
      $null = New-Item -ItemType Directory -Force -Path (Split-Path -Parent $outputPath)
      try {
        if (-not (Test-Path -LiteralPath $inputPath)) {
          throw [System.Runtime.InteropServices.COMException]::new("office-export-failed", [int]0x80070002)
        }
        $document = InvokeComWithRetry {
          $application.Documents.Open($inputPath, $false, $true, $false)
        }
        InvokeComWithRetry { $document.ExportAsFixedFormat($outputPath, 17) }
        if (-not (Test-Path -LiteralPath $outputPath)) {
          throw [System.Runtime.InteropServices.COMException]::new("office-export-failed", [int]0x80004005)
        }
        [ordered]@{
          ok = $true
          inputPath = $inputPath
          outputPath = $outputPath
          name = $officeName
          version = $officeVersion
          path = $officePath
        } | ConvertTo-Json -Compress
      } catch {
        [ordered]@{
          ok = $false
          inputPath = $inputPath
          outputPath = $outputPath
          error = ConvertExportError $_.Exception
        } | ConvertTo-Json -Compress
      } finally {
        if ($null -ne $document) {
          try {
            $document.Close(0)
          } catch [System.Runtime.InteropServices.COMException] {
            Write-Debug "Document Close failed: $($_.Exception.Message)"
          }
          ReleaseCom $document
        }
      }
    }
  } finally {
    try {
      if ($null -ne $application) {
        $application.Quit()
      }
    } catch {
      Write-Debug "Office application Quit failed: $($_.Exception.Message)"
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
  exit 0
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
    $officeName = [string]$application.Name
    $officeVersion = [string]$application.Version
    $officePath = [string]$application.Path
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
    name = $officeName
    version = $officeVersion
    path = $officePath
  } | ConvertTo-Json -Compress
} catch [System.Runtime.InteropServices.COMException] {
  throw [System.Runtime.InteropServices.COMException]::new(
    "office-export-failed",
    $_.Exception.HResult
  )
} finally {
  try {
    if ($null -ne $document) {
      if ($extension -eq ".docx") {
        $document.Close(0)
      } else {
        $document.Close()
      }
    }
  } catch [System.Runtime.InteropServices.COMException] {
    throw [System.Runtime.InteropServices.COMException]::new(
      "office-export-cleanup-failed",
      $_.Exception.HResult
    )
  } finally {
    if ($null -ne $document) {
      ReleaseCom $document
    }
    try {
      if ($null -ne $application -and $canQuit) {
        $application.Quit()
      }
    } catch {
      Write-Debug "Office application Quit failed: $($_.Exception.Message)"
    }
    if ($null -ne $application) {
      ReleaseCom $application
    }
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

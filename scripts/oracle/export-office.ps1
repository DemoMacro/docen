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
  $executable = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$executableName" -ErrorAction Stop)."(default)"
  $running = Get-Process $processName -ErrorAction SilentlyContinue |
    Where-Object {
      try {
        $_.Path -and (TestSameFullPath $_.Path $executable)
      } catch {
        $false
      }
    }
  if (-not $running) {
    $script:StartedOfficeProcess = Start-Process -FilePath $executable -ArgumentList "/automation" -WindowStyle Hidden -PassThru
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
  for ($attempt = 0; $attempt -lt 40; $attempt++) {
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
  $extension = [System.IO.Path]::GetExtension($inputPath).ToLowerInvariant()
  if (".docx", ".docm", ".dotx", ".dotm" -contains $extension) {
    $progId = if ($Engine -eq "word") { "Word.Application" } else { "KWPS.Application" }
    $application = InvokeComWithRetry { New-Object -ComObject $progId }
    if ($Engine -eq "word" -and $application.Path -like "*Kingsoft*") {
      $application.Quit()
      ReleaseCom $application
      Start-Sleep -Seconds 1
      $application = UseInstalledOfficeApplication "WINWORD" "Word.Application" "Winword.exe"
      $canQuit = $null -ne $script:StartedOfficeProcess
    } else {
      $canQuit = $true
    }
    if ($canQuit) {
      $application.Visible = $false
      $application.DisplayAlerts = 0
    }
    $document = InvokeComWithRetry {
      $application.Documents.Open($inputPath, $false, $true, $false)
    }
    InvokeComWithRetry { $document.ExportAsFixedFormat($outputPath, 17) }
  } elseif (".pptx", ".pptm", ".potx", ".potm" -contains $extension) {
    $progId = if ($Engine -eq "word") { "PowerPoint.Application" } else { "KWPP.Application" }
    $application = InvokeComWithRetry { New-Object -ComObject $progId }
    if ($Engine -eq "word" -and $application.Path -like "*Kingsoft*") {
      $application.Quit()
      ReleaseCom $application
      Start-Sleep -Seconds 1
      $application = UseInstalledOfficeApplication "POWERPNT" "PowerPoint.Application" "POWERPNT.EXE"
      $canQuit = $null -ne $script:StartedOfficeProcess
    } else {
      $canQuit = $true
    }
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
    path = $application.Path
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
  if ($null -ne $script:StartedOfficeProcess -and -not $canQuit) {
    $process = Get-Process -Id $script:StartedOfficeProcess.Id -ErrorAction SilentlyContinue
    if ($process) {
      Stop-Process -Id $process.Id -Force
    }
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

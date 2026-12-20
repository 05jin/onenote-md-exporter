param(
  [Parameter(Mandatory = $true)]
  [string]$Notebook,

  [string]$Section = '',

  [string]$Page = '',

  [string]$ExporterDir = '',

  [string]$OutputDir = ''
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
if (-not $ExporterDir) {
  $binRoot = Join-Path $repoRoot 'src\OneNoteMdExporter\bin'
  $found = @()
  if (Test-Path -LiteralPath $binRoot) {
    $found = Get-ChildItem -LiteralPath $binRoot -Recurse -Filter 'OneNoteMdExporter.exe' -File |
      Where-Object { Test-Path -LiteralPath (Join-Path $_.DirectoryName 'pandoc\pandoc.exe') }
  }
  $debug = $found | Where-Object { $_.FullName -match '\\bin\\Debug\\' } | Select-Object -First 1
  $publish = $found | Where-Object { $_.FullName -match '\\publish\\' } | Select-Object -First 1
  $picked = $debug
  if (-not $picked) { $picked = $publish }
  if (-not $picked) { $picked = $found | Select-Object -First 1 }
  if ($picked) { $ExporterDir = $picked.DirectoryName }
}
if (-not $ExporterDir) {
  throw '找不到 OneNoteMdExporter.exe。请先编译 Debug，或解压发行包后用 -ExporterDir 指定目录。'
}

$exe = Join-Path $ExporterDir 'OneNoteMdExporter.exe'
$pandoc = Join-Path $ExporterDir 'pandoc\pandoc.exe'
if (-not (Test-Path -LiteralPath $exe)) {
  throw "找不到导出程序: $exe"
}
if (-not (Test-Path -LiteralPath $pandoc)) {
  throw "找不到 pandoc: $pandoc"
}

$exportRoot = $OutputDir
if (-not $exportRoot) {
  $settingsPath = Join-Path $ExporterDir 'appSettings.json'
  if (Test-Path -LiteralPath $settingsPath) {
    $settingsText = [System.IO.File]::ReadAllText($settingsPath)
    if ($settingsText -match '"ExportRootPath"\s*:\s*"([^"]*)"') {
      $exportRoot = [regex]::Unescape($Matches[1])
    }
  }
}
if (-not $exportRoot) {
  $exportRoot = Join-Path $ExporterDir 'Exports'
} elseif (-not ($exportRoot -match '^[A-Za-z]:[\\/]' -or $exportRoot.StartsWith('\\'))) {
  $exportRoot = Join-Path $ExporterDir $exportRoot
}
$exportRoot = [System.IO.Path]::GetFullPath($exportRoot)

Write-Output "ExporterDir $ExporterDir"
Write-Output "结果会写到 $exportRoot"

$exeArgs = @('-n', $Notebook, '-f', '1', '--no-input')
if ($Section) { $exeArgs += @('-s', $Section) }
if ($Page) { $exeArgs += @('-p', $Page) }
if ($OutputDir) { $exeArgs += @('-o', $OutputDir) }

Push-Location -LiteralPath $ExporterDir
try {
  & $exe @exeArgs
  exit $LASTEXITCODE
} finally {
  Pop-Location
}

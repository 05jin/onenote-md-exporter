param(
  [Parameter(Mandatory = $true)]
  [string[]]$Notebook,

  [string]$OutDir = ''
)

$ErrorActionPreference = 'Stop'
if (-not $OutDir) {
  $OutDir = Join-Path $PSScriptRoot 'out'
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$onenote = New-Object -ComObject OneNote.Application
$xml = ''
$onenote.GetHierarchy('', 4, [ref]$xml)
[xml]$doc = $xml
$ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
$ns.AddNamespace('one', $doc.DocumentElement.NamespaceURI)

function Walk-Node($node, $path, $pages) {
  foreach ($child in $node.ChildNodes) {
    if ($child.LocalName -eq 'SectionGroup') {
      Walk-Node $child ($path + @($child.GetAttribute('name'))) $pages
    } elseif ($child.LocalName -eq 'Section') {
      $secPath = ($path + @($child.GetAttribute('name'))) -join '\'
      foreach ($page in $child.SelectNodes('./one:Page', $ns)) {
        $pages.Add([pscustomobject]@{
          section = $secPath
          title = $page.GetAttribute('name')
          level = $page.GetAttribute('pageLevel')
          created = $page.GetAttribute('dateTime')
          updated = $page.GetAttribute('lastModifiedTime')
        }) | Out-Null
      }
    }
  }
}

function Get-SafeJsonName([string]$name) {
  $invalid = [System.IO.Path]::GetInvalidFileNameChars()
  $safe = -join ($name.ToCharArray() | ForEach-Object { if ($invalid -contains $_) { '_' } else { $_ } })
  $safe = $safe.Trim().TrimEnd('.', ' ')
  if (-not $safe) { $safe = 'untitled' }
  return $safe
}

$utf8 = New-Object System.Text.UTF8Encoding($false)
foreach ($nbName in $Notebook) {
  $nb = $null
  foreach ($candidate in $doc.SelectNodes('//one:Notebook', $ns)) {
    $candidateName = $candidate.GetAttribute('name')
    if ($candidateName -eq '__TempExporterNotebook__') { continue }
    if ($candidateName -eq $nbName) {
      $nb = $candidate
      break
    }
  }
  if (-not $nb) {
    throw "找不到笔记本: $nbName"
  }
  $pages = New-Object System.Collections.Generic.List[object]
  Walk-Node $nb @() $pages
  if ($pages.Count -eq 0) {
    $json = '[]'
  } elseif ($pages.Count -eq 1) {
    $json = '[' + ($pages[0] | ConvertTo-Json -Depth 4 -Compress) + ']'
  } else {
    $json = $pages | ConvertTo-Json -Depth 4
  }
  $path = Join-Path $OutDir ("pages-$(Get-SafeJsonName $nbName).json")
  [System.IO.File]::WriteAllText($path, $json, $utf8)
  Write-Output "$nbName pages=$($pages.Count) -> $path"
}

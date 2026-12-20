$ErrorActionPreference = 'Stop'
$onenote = New-Object -ComObject OneNote.Application
$xml = ''
$onenote.GetHierarchy('', 4, [ref]$xml)
[xml]$doc = $xml
$ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
$ns.AddNamespace('one', $doc.DocumentElement.NamespaceURI)

foreach ($nb in $doc.SelectNodes('//one:Notebook', $ns)) {
  $name = $nb.GetAttribute('name')
  if ($name -eq '__TempExporterNotebook__') { continue }
  $pages = $nb.SelectNodes('.//one:Page', $ns).Count
  $sections = $nb.SelectNodes('.//one:Section', $ns).Count
  Write-Output ("{0}`tpages={1}`tsections={2}" -f $name, $pages, $sections)
}

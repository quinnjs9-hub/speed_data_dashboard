# Makes a shareable copy of the dashboard with the workbook's data built in:
# share\index.html. Run it again after updating the workbook, then republish.
param(
  [string]$Workbook = (Join-Path $PSScriptRoot 'Speed Camera Data - Consolidated.xlsx'),
  [string]$Template = (Join-Path $PSScriptRoot 'dashboard.html'),
  [string]$Out      = (Join-Path $PSScriptRoot 'share\index.html')
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function ConvertTo-JsonString([string]$s) {
  $sb = New-Object System.Text.StringBuilder '"'
  foreach ($ch in $s.ToCharArray()) {
    switch ($ch) {
      '"'  { [void]$sb.Append('\"') }
      '\'  { [void]$sb.Append('\\') }
      "`n" { [void]$sb.Append('\n') }
      "`r" { [void]$sb.Append('\r') }
      "`t" { [void]$sb.Append('\t') }
      '<'  { [void]$sb.Append('<') }   # keeps "</script>" out of the page
      default { if ([int]$ch -lt 32) { [void]$sb.AppendFormat('\u{0:x4}', [int]$ch) } else { [void]$sb.Append($ch) } }
    }
  }
  [void]$sb.Append('"'); $sb.ToString()
}
function Get-ColIndex([string]$ref) { $c = 0; foreach ($ch in $ref.ToCharArray()) { if ($ch -lt 'A' -or $ch -gt 'Z') { break }; $c = $c * 26 + ([int]$ch - 64) }; $c - 1 }
function Get-Text($node) { (@($node.GetElementsByTagName('t', $node.NamespaceURI) | Where-Object { $_.ParentNode.LocalName -ne 'rPh' } | ForEach-Object { $_.InnerText }) -join '') }

# Copy first so this works while the workbook is open in Excel.
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("snapshot-" + [guid]::NewGuid() + ".xlsx")
$src = [IO.File]::Open($Workbook, 'Open', 'Read', 'ReadWrite, Delete')
try { $dst = [IO.File]::Create($tmp); try { $src.CopyTo($dst) } finally { $dst.Close() } } finally { $src.Close() }
$zip = [IO.Compression.ZipFile]::OpenRead($tmp)
try {
  function Read-Part([string]$name) {
    $e = $zip.Entries | Where-Object { $_.FullName -ieq $name } | Select-Object -First 1
    if (-not $e) { return $null }
    $r = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8); try { [xml]$r.ReadToEnd() } finally { $r.Close() }
  }
  $wb = Read-Part 'xl/workbook.xml'; if (-not $wb) { throw "$Workbook is not an .xlsx workbook." }
  $rels = @{}; foreach ($r in (Read-Part 'xl/_rels/workbook.xml.rels').Relationships.Relationship) { $rels[$r.Id] = $r.Target }
  $shared = @(); $ss = Read-Part 'xl/sharedStrings.xml'
  if ($ss) { $shared = @($ss.sst.si | ForEach-Object { Get-Text $_ }) }

  $sheetJson = @()
  foreach ($sh in $wb.workbook.sheets.sheet) {
    $rid = $sh.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $target = $rels[$rid]; if (-not $target) { continue }
    $target = if ($target.StartsWith('/')) { $target.Substring(1) } else { 'xl/' + $target }
    $doc = Read-Part $target; if (-not $doc) { continue }
    $rows = @{}; $maxRow = -1
    foreach ($row in $doc.GetElementsByTagName('row', $doc.DocumentElement.NamespaceURI)) {
      $ri = [int]$row.GetAttribute('r') - 1; $cells = @{}; $ci = 0; $maxCol = -1
      foreach ($c in $row.ChildNodes) {
        if ($c.LocalName -ne 'c') { continue }
        $ref = $c.GetAttribute('r'); if ($ref) { $ci = Get-ColIndex $ref }
        $t = $c.GetAttribute('t'); $v = $c.ChildNodes | Where-Object { $_.LocalName -eq 'v' } | Select-Object -First 1
        $val = 'null'
        if ($t -eq 'inlineStr') { $is = $c.ChildNodes | Where-Object { $_.LocalName -eq 'is' } | Select-Object -First 1; $val = ConvertTo-JsonString $(if ($is) { Get-Text $is } else { '' }) }
        elseif ($v) {
          $txt = $v.InnerText
          if ($t -eq 's') { $val = ConvertTo-JsonString $shared[[int]$txt] }
          elseif ($t -eq 'str') { $val = ConvertTo-JsonString $txt }
          elseif ($t -eq 'b') { $val = if ($txt -eq '1') { 'true' } else { 'false' } }
          elseif ($t -eq 'e') { $val = 'null' }
          elseif ($txt -match '^-?\d+(\.\d+)?([eE][+-]?\d+)?$') { $val = $txt }
          else { $val = ConvertTo-JsonString $txt }
        }
        $cells[$ci] = $val; if ($ci -gt $maxCol) { $maxCol = $ci }; $ci++
      }
      $rows[$ri] = '[' + ((0..$maxCol | ForEach-Object { if ($cells.ContainsKey($_)) { $cells[$_] } else { 'null' } }) -join ',') + ']'
      if ($maxCol -lt 0) { $rows[$ri] = '[]' }
      if ($ri -gt $maxRow) { $maxRow = $ri }
    }
    $body = if ($maxRow -ge 0) { (0..$maxRow | ForEach-Object { if ($rows.ContainsKey($_)) { $rows[$_] } else { 'null' } }) -join ",`n" } else { '' }
    $sheetJson += (ConvertTo-JsonString $sh.name) + ":[`n" + $body + "]"
  }
} finally { $zip.Dispose(); Remove-Item $tmp -Force }

$saved = (Get-Item -LiteralPath $Workbook).LastWriteTimeUtc.ToString('o')
$json = '{"fileName":' + (ConvertTo-JsonString (Split-Path $Workbook -Leaf)) + ',"saved":"' + $saved + '","sheets":{' + ($sheetJson -join ",`n") + "}}"

$html = [IO.File]::ReadAllText($Template, [Text.Encoding]::UTF8)
$marker = '<script id="snapshot" type="application/json"></script>'
if (-not $html.Contains($marker)) { throw "Couldn't find the snapshot slot in $Template." }
$html = $html.Replace($marker, '<script id="snapshot" type="application/json">' + $json + '</script>')
New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null
[IO.File]::WriteAllText($Out, $html, (New-Object Text.UTF8Encoding $false))
"Wrote $Out ($([math]::Round((Get-Item $Out).Length / 1KB)) KB) from $(Split-Path $Workbook -Leaf), saved $((Get-Item -LiteralPath $Workbook).LastWriteTime)"

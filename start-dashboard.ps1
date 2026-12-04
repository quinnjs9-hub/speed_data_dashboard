# Serves this folder on http://localhost (this computer only) so dashboard.html
# can load "Speed Camera Data - Consolidated.xlsx" automatically, then opens it.
# Close this window to stop the dashboard server.
param([int]$Port = 8765, [switch]$NoBrowser)

$root = $PSScriptRoot
$url  = "http://localhost:$Port/dashboard.html"

$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
try { $listener.Start() }
catch {
  # Already running (e.g. opened twice): just open the browser.
  if (-not $NoBrowser) { Start-Process $url }
  exit
}

Write-Host "Speed camera dashboard running at $url"
Write-Host "Close this window to stop it."
if (-not $NoBrowser) { Start-Process $url }

$types = @{ '.html' = 'text/html; charset=utf-8'; '.xlsx' = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'; '.xlsm' = 'application/vnd.ms-excel.sheet.macroEnabled.12' }

while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  $res = $ctx.Response
  try {
    $name = [Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath.TrimStart('/'))
    if (-not $name) { $name = 'dashboard.html' }
    $ext  = [IO.Path]::GetExtension($name).ToLower()
    $path = Join-Path $root $name
    # Only files directly in this folder, and only the dashboard and workbooks.
    if ($name -match '[\\/]' -or -not $types.ContainsKey($ext) -or -not (Test-Path -LiteralPath $path -PathType Leaf)) {
      $res.StatusCode = 404
    } else {
      $res.ContentType = $types[$ext]
      $res.Headers.Add('Cache-Control', 'no-store')
      $res.Headers.Add('Last-Modified', (Get-Item -LiteralPath $path).LastWriteTimeUtc.ToString('R'))
      if ($ctx.Request.HttpMethod -ne 'HEAD') {
        # Open with sharing so this works while the workbook is open in Excel.
        $fs = [IO.File]::Open($path, 'Open', 'Read', 'ReadWrite, Delete')
        try { $fs.CopyTo($res.OutputStream) } finally { $fs.Close() }
      }
    }
  } catch {
    $res.StatusCode = 500
  } finally {
    $res.Close()
  }
}

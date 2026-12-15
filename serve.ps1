param([string]$Port = '8741')
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Output "LISTENING http://localhost:$Port/ root=$root"
while ($listener.IsListening) {
  try {
    $ctx = $listener.GetContext()
    $path = $ctx.Request.Url.AbsolutePath
    if ($path -eq '/' -or $path -eq '') { $path = '/index.html' }
    $rel = $path.TrimStart('/')
    $safe = ($rel -replace '[/\\]', [IO.Path]::DirectorySeparatorChar)
    $file = Join-Path $root $safe
    if (Test-Path -LiteralPath $file -PathType Leaf) {
      $ext = [IO.Path]::GetExtension($file).ToLowerInvariant()
      $mime = 'application/octet-stream'
      switch ($ext) {
        '.html' { $mime = 'text/html; charset=utf-8' }
        '.js'   { $mime = 'text/javascript; charset=utf-8' }
        '.css'  { $mime = 'text/css; charset=utf-8' }
        '.json' { $mime = 'application/json; charset=utf-8' }
        '.png'  { $mime = 'image/png' }
        '.jpg'  { $mime = 'image/jpeg' }
        '.svg'  { $mime = 'image/svg+xml' }
      }
      $bytes = [IO.File]::ReadAllBytes($file)
      $ctx.Response.ContentType = $mime
      $ctx.Response.ContentLength64 = $bytes.Length
      $ctx.Response.OutputStream.Write($bytes, 0, $bytes.Length)
    } else {
      $ctx.Response.StatusCode = 404
      $b = [Text.Encoding]::UTF8.GetBytes('404 Not Found: ' + $path)
      $ctx.Response.ContentType = 'text/plain; charset=utf-8'
      $ctx.Response.ContentLength64 = $b.Length
      $ctx.Response.OutputStream.Write($b, 0, $b.Length)
    }
    $ctx.Response.OutputStream.Close()
  } catch {
    try { $ctx.Response.StatusCode = 500 } catch {}
    try { $ctx.Response.OutputStream.Close() } catch {}
  }
}

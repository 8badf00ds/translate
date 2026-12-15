param()

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path $PSScriptRoot).Path
$rootPrefix = $root.TrimEnd('\') + '\'

function Get-ContentType($extension) {
    switch ($extension) {
        '.html' { return 'text/html; charset=utf-8' }
        '.js'   { return 'text/javascript; charset=utf-8' }
        '.mjs'  { return 'text/javascript; charset=utf-8' }
        '.json' { return 'application/json; charset=utf-8' }
        '.wasm' { return 'application/wasm' }
        '.onnx' { return 'application/octet-stream' }
        '.xlsx' { return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
        '.txt'  { return 'text/plain; charset=utf-8' }
        '.spm'  { return 'application/octet-stream' }
        default { return 'application/octet-stream' }
    }
}

function Send-Response($stream, [int]$status, [string]$reason, [string]$contentType, [byte[]]$body) {
    $headers = "HTTP/1.1 $status $reason`r`n" +
        "Content-Type: $contentType`r`n" +
        "Content-Length: $($body.Length)`r`n" +
        "Cross-Origin-Opener-Policy: same-origin`r`n" +
        "Cross-Origin-Embedder-Policy: require-corp`r`n" +
        "Cache-Control: no-cache`r`n" +
        "Connection: close`r`n`r`n"
    $headerBytes = [System.Text.Encoding]::ASCII.GetBytes($headers)
    $stream.Write($headerBytes, 0, $headerBytes.Length)
    if ($body.Length -gt 0) { $stream.Write($body, 0, $body.Length) }
    $stream.Flush()
}

$listener = $null
$port = 0
foreach ($candidate in 8765..8775) {
    try {
        $probe = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, $candidate)
        $probe.Start()
        $listener = $probe
        $port = $candidate
        break
    } catch {
        if ($null -ne $probe) { try { $probe.Stop() } catch { } }
    }
}
if ($null -eq $listener) {
    Write-Host "[ERROR] No free local port found in 8765-8775."
    Write-Host "Close other ExcelTranslator Web windows and try again."
    exit 1
}
$url = "http://127.0.0.1:$port/index.html"
Write-Host "ExcelTranslator Web local server: http://127.0.0.1:$port/"
Write-Host "Opening $url in your browser..."
Write-Host "Close this window to stop the server."
Start-Process $url

try {
    while ($true) {
        $client = $listener.AcceptTcpClient()
        try {
            $stream = $client.GetStream()
            $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::ASCII, $false, 1024, $true)
            $requestLine = $reader.ReadLine()
            if ([string]::IsNullOrWhiteSpace($requestLine)) { continue }
            while ($true) {
                $line = $reader.ReadLine()
                if ($null -eq $line -or $line -eq '') { break }
            }
            $parts = $requestLine.Split(' ')
            if ($parts.Length -lt 2) { continue }
            $method = $parts[0]
            $rawPath = ($parts[1] -split '\?')[0]
            if ($method -ne 'GET' -and $method -ne 'HEAD') {
                $body = [System.Text.Encoding]::UTF8.GetBytes('Method Not Allowed')
                Send-Response $stream 405 'Method Not Allowed' 'text/plain; charset=utf-8' $body
                continue
            }
            $relative = [Uri]::UnescapeDataString($rawPath.TrimStart('/'))
            if ([string]::IsNullOrEmpty($relative)) { $relative = 'index.html' }
            $relative = $relative -replace '/', '\'
            $full = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($root, $relative))
            if (-not $full.StartsWith($rootPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                $body = [System.Text.Encoding]::UTF8.GetBytes('Forbidden')
                Send-Response $stream 403 'Forbidden' 'text/plain; charset=utf-8' $body
                continue
            }
            if (-not (Test-Path -LiteralPath $full -PathType Leaf)) {
                $body = [System.Text.Encoding]::UTF8.GetBytes('Not Found')
                Send-Response $stream 404 'Not Found' 'text/plain; charset=utf-8' $body
                continue
            }
            $bytes = [System.IO.File]::ReadAllBytes($full)
            if ($method -eq 'HEAD') { $bytes = [byte[]]@() }
            $contentType = Get-ContentType ([System.IO.Path]::GetExtension($full).ToLowerInvariant())
            Send-Response $stream 200 'OK' $contentType $bytes
        }
        catch {
            Write-Host "Request error: $($_.Exception.Message)"
        }
        finally {
            $client.Close()
        }
    }
}
finally {
    $listener.Stop()
}

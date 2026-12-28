param(
    [int]$Port = 8787,
    [switch]$OpenBrowser,
    [string]$WorkbookPath = '',
    [string]$SheetName = 'Forbo'
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}

. (Join-Path $PSScriptRoot 'forbo-data.ps1')

$root = [IO.Path]::GetFullPath($PSScriptRoot)
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = $script:ForboDefaultWorkbook }
$WorkbookPath = [IO.Path]::GetFullPath($WorkbookPath)
if (-not (Test-Path -LiteralPath $WorkbookPath) -and -not [IO.Path]::HasExtension($WorkbookPath)) {
    if (Test-Path -LiteralPath ($WorkbookPath + '.xlsx')) { $WorkbookPath = $WorkbookPath + '.xlsx' }
}

$script:cacheJson = $null
$script:cacheTicks = $null
$script:cacheDirty = $false

$mimeTypes = @{
    '.html' = 'text/html; charset=utf-8'
    '.htm'  = 'text/html; charset=utf-8'
    '.css'  = 'text/css; charset=utf-8'
    '.js'   = 'application/javascript; charset=utf-8'
    '.json' = 'application/json; charset=utf-8'
    '.svg'  = 'image/svg+xml; charset=utf-8'
    '.png'  = 'image/png'
    '.jpg'  = 'image/jpeg'
    '.jpeg' = 'image/jpeg'
    '.ico'  = 'image/x-icon'
    '.md'   = 'text/markdown; charset=utf-8'
}

function Get-FileTicks {
    param([string]$Path)
    try {
        $fi = [IO.FileInfo]$Path
        if ($fi.Exists) { return $fi.LastWriteTimeUtc.Ticks }
    } catch {}
    return $null
}

function Test-WorkbookDirty {
    param([string]$Path)

    $excel = $null
    try {
        $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
        $name = [IO.Path]::GetFileName($Path)
        foreach ($book in @($excel.Workbooks)) {
            if ($book.Name -ieq $name) {
                $dirty = -not [bool]$book.Saved
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)
                return $dirty
            }
        }
    } catch {
    } finally {
        if ($excel -ne $null) {
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}
        }
    }

    return $false
}

function Get-ApiJson {
    $fi = [IO.FileInfo]$WorkbookPath
    if (-not $fi.Exists) { throw "Файл таблицы не найден: $WorkbookPath" }

    $ticks = $fi.LastWriteTimeUtc.Ticks
    $dirty = Test-WorkbookDirty -Path $WorkbookPath

    # Если файл не менялся и в Excel нет несохранённых правок — отдаём кэш.
    if ($script:cacheJson -and $ticks -eq $script:cacheTicks -and -not $dirty -and -not $script:cacheDirty) {
        return $script:cacheJson
    }

    $data = Get-ForboDashboardData -WorkbookPath $WorkbookPath -SheetName $SheetName
    $json = $data | ConvertTo-Json -Depth 8 -Compress

    $script:cacheJson = $json
    $script:cacheTicks = $ticks
    $script:cacheDirty = $dirty

    Write-Host ("[{0:HH:mm:ss}] Данные прочитаны из таблицы: заказов {1}, позиций {2}." -f (Get-Date), $data.meta.totalOrders, $data.meta.totalPositions)
    return $json
}

function Get-SafeFilePath {
    param([string]$UrlPath)

    $decoded = [Uri]::UnescapeDataString($UrlPath)
    if ([string]::IsNullOrEmpty($decoded) -or $decoded -eq '/') { $decoded = '/index.html' }

    $relative = $decoded.TrimStart('/').Replace('/', '\')
    if ($relative -match '(^|\\)\.\.(\\|$)') { return $null }

    $full = [IO.Path]::GetFullPath((Join-Path $root $relative))
    $rootPrefix = $root.TrimEnd('\') + '\'
    if (-not $full.StartsWith($rootPrefix, [StringComparison]::OrdinalIgnoreCase)) { return $null }
    return $full
}

function Send-HttpResponse {
    param(
        $Stream,
        [int]$StatusCode,
        [string]$StatusText,
        [string]$ContentType,
        [byte[]]$Body,
        [bool]$HeadOnly = $false
    )

    if ($null -eq $Body) { $Body = [byte[]]@() }

    $headers = "HTTP/1.1 $StatusCode $StatusText`r`n" +
               "Content-Type: $ContentType`r`n" +
               "Content-Length: $($Body.Length)`r`n" +
               "Cache-Control: no-store, no-cache, must-revalidate`r`n" +
               "X-Content-Type-Options: nosniff`r`n" +
               "Connection: close`r`n`r`n"

    $headBytes = [Text.Encoding]::ASCII.GetBytes($headers)
    $Stream.Write($headBytes, 0, $headBytes.Length)
    if (-not $HeadOnly -and $Body.Length -gt 0) {
        $Stream.Write($Body, 0, $Body.Length)
    }
    $Stream.Flush()
}

function Handle-Client {
    param($Client)

    $stream = $null
    try {
        $Client.ReceiveTimeout = 1800
        $Client.SendTimeout = 20000

        $stream = $Client.GetStream()
        $reader = New-Object IO.StreamReader($stream, [Text.Encoding]::ASCII, $false, 2048, $true)

        $requestLine = $reader.ReadLine()
        if ([string]::IsNullOrWhiteSpace($requestLine)) { return }

        while ($true) {
            $line = $reader.ReadLine()
            if ($null -eq $line -or $line -eq '') { break }
        }

        $parts = $requestLine -split ' ', 3
        if ($parts.Length -lt 2) {
            $body = [Text.Encoding]::UTF8.GetBytes('Bad Request')
            Send-HttpResponse -Stream $stream -StatusCode 400 -StatusText 'Bad Request' -ContentType 'text/plain; charset=utf-8' -Body $body
            return
        }

        $method = $parts[0].ToUpperInvariant()
        $target = $parts[1]
        $headOnly = ($method -eq 'HEAD')

        if ($method -ne 'GET' -and $method -ne 'HEAD') {
            $body = [Text.Encoding]::UTF8.GetBytes('Method Not Allowed')
            Send-HttpResponse -Stream $stream -StatusCode 405 -StatusText 'Method Not Allowed' -ContentType 'text/plain; charset=utf-8' -Body $body -HeadOnly $headOnly
            return
        }

        $urlPath = $target
        $queryIndex = $urlPath.IndexOf('?')
        if ($queryIndex -ge 0) { $urlPath = $urlPath.Substring(0, $queryIndex) }

        # API: живые данные из таблицы.
        if ($urlPath -eq '/api/data' -or $urlPath -eq '/api/refresh') {
            try {
                $json = Get-ApiJson
                $bytes = [Text.Encoding]::UTF8.GetBytes($json)
                Send-HttpResponse -Stream $stream -StatusCode 200 -StatusText 'OK' -ContentType 'application/json; charset=utf-8' -Body $bytes -HeadOnly $headOnly
            } catch {
                $message = ($_.Exception.Message -replace '"', "'")
                $json = '{"error":"' + $message + '"}'
                $bytes = [Text.Encoding]::UTF8.GetBytes($json)
                Send-HttpResponse -Stream $stream -StatusCode 500 -StatusText 'Internal Server Error' -ContentType 'application/json; charset=utf-8' -Body $bytes -HeadOnly $headOnly
                Write-Host ("[{0:HH:mm:ss}] Ошибка чтения таблицы: {1}" -f (Get-Date), $_.Exception.Message) -ForegroundColor Red
            }
            return
        }

        if ($urlPath -eq '/api/ping') {
            $json = '{"ok":true}'
            $bytes = [Text.Encoding]::UTF8.GetBytes($json)
            Send-HttpResponse -Stream $stream -StatusCode 200 -StatusText 'OK' -ContentType 'application/json; charset=utf-8' -Body $bytes -HeadOnly $headOnly
            return
        }

        if ($urlPath -eq '/favicon.ico') {
            Send-HttpResponse -Stream $stream -StatusCode 204 -StatusText 'No Content' -ContentType 'image/x-icon' -Body ([byte[]]@()) -HeadOnly $headOnly
            return
        }

        $filePath = Get-SafeFilePath -UrlPath $urlPath
        if ($null -eq $filePath -or -not (Test-Path -LiteralPath $filePath -PathType Leaf)) {
            $body = [Text.Encoding]::UTF8.GetBytes('Not Found')
            Send-HttpResponse -Stream $stream -StatusCode 404 -StatusText 'Not Found' -ContentType 'text/plain; charset=utf-8' -Body $body -HeadOnly $headOnly
            return
        }

        $ext = [IO.Path]::GetExtension($filePath).ToLowerInvariant()
        $contentType = if ($mimeTypes.ContainsKey($ext)) { $mimeTypes[$ext] } else { 'application/octet-stream' }
        $bytes = [IO.File]::ReadAllBytes($filePath)
        Send-HttpResponse -Stream $stream -StatusCode 200 -StatusText 'OK' -ContentType $contentType -Body $bytes -HeadOnly $headOnly
    } catch {
        # Обрывы соединения браузером — не ошибка сервера.
        if ($stream -ne $null) {
            try {
                $body = [Text.Encoding]::UTF8.GetBytes('Internal Server Error')
                Send-HttpResponse -Stream $stream -StatusCode 500 -StatusText 'Internal Server Error' -ContentType 'text/plain; charset=utf-8' -Body $body
            } catch {}
        }
    } finally {
        try { $Client.Close() } catch {}
    }
}

$listener = $null
try {
    $listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
    $listener.Start()
} catch {
    Write-Host ("Не удалось запустить локальный сервер на порту {0}: {1}" -f $Port, $_.Exception.Message) -ForegroundColor Red
    Write-Host "Возможно, порт уже занят. Закройте другое окно табло или запустите: server.ps1 -Port 8788"
    exit 1
}

Write-Host ""
Write-Host "  ТАБЛО ЗАКАЗОВ FORBO ЗАПУЩЕНО" -ForegroundColor Yellow
Write-Host "  Адрес:          http://localhost:$Port/"
Write-Host "  Таблица:        $WorkbookPath"
Write-Host "  Автообновление: каждые 30 секунд, пока открыто это окно"
Write-Host "  Остановка:      Ctrl+C или закрыть это окно"
Write-Host ""

if ($OpenBrowser) {
    try { Start-Process ("http://localhost:{0}/" -f $Port) } catch { Write-Host ("Не удалось открыть браузер: " + $_.Exception.Message) -ForegroundColor Yellow }
}

try {
    while ($true) {
        $client = $listener.AcceptTcpClient()
        Handle-Client -Client $client
    }
} finally {
    try { if ($listener -ne $null) { $listener.Stop() } } catch {}
}

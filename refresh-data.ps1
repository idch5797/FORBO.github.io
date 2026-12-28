param(
    [string]$WorkbookPath = '',
    [string]$SheetName = 'Forbo'
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}

. (Join-Path $PSScriptRoot 'forbo-data.ps1')

try {
    $data = Get-ForboDashboardData -WorkbookPath $WorkbookPath -SheetName $SheetName
    $json = $data | ConvertTo-Json -Depth 8 -Compress
    $js = "window.FORBO_DATA = $json;`n"

    $outFile = Join-Path $PSScriptRoot 'data.js'
    [IO.File]::WriteAllText($outFile, $js, (New-Object System.Text.UTF8Encoding($false)))

    $updated = [DateTimeOffset]::Parse($data.meta.updatedAt).ToString('dd.MM.yyyy HH:mm')
    Write-Host ("Готово. Заказов: {0}, позиций: {1}, менеджеров: {2}." -f $data.meta.totalOrders, $data.meta.totalPositions, $data.meta.totalManagers)
    Write-Host ("Данные обновлены: {0}" -f $updated)
    if ($data.meta.departureText) {
        Write-Host ("Выход машины из Калуги: {0}" -f $data.meta.departureText)
    } else {
        Write-Host "Выход машины из Калуги: дата в V1 не заполнена"
    }
    Write-Host ("Файл: {0}" -f $outFile)
    exit 0
} catch {
    Write-Host ("Ошибка: " + $_.Exception.Message) -ForegroundColor Red
    exit 1
}

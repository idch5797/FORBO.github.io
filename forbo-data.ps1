# Чтение данных для табло заказов FORBO из Excel.
# Книга не изменяется: скрипт только читает значения и цвет заливки.

$script:ForboGreenBgr = 5296274  # #50D092 — зелёная заливка столбца K
# Путь относительно самого проекта: <папка сайта>\data\Заказы FORBO 2026.xlsx
$script:ForboProjectRoot = $PSScriptRoot
$script:ForboDefaultWorkbook = Join-Path $PSScriptRoot 'data\Заказы FORBO 2026.xlsx'

function Convert-ForboText {
    param($Value)

    if ($null -eq $Value) { return '' }

    if ($Value -is [double] -or $Value -is [single] -or $Value -is [decimal] -or $Value -is [int] -or $Value -is [long]) {
        $number = [double]$Value
        if ([Math]::Abs($number - [Math]::Round($number)) -lt 0.000000001) {
            return ([long][Math]::Round($number)).ToString([Globalization.CultureInfo]::InvariantCulture)
        }
        return $number.ToString('0.###############', [Globalization.CultureInfo]::InvariantCulture)
    }

    if ($Value -is [DateTime]) {
        return $Value.ToString('dd.MM.yyyy', [Globalization.CultureInfo]::InvariantCulture)
    }

    return (([string]$Value) -replace [char]0x00A0, ' ').Trim()
}

function Convert-ForboDisplayText {
    param([string]$Text)

    if ($null -eq $Text) { return '' }
    return (($Text -replace [char]0x00A0, ' ') -replace '\s+', ' ').Trim()
}

function Convert-ForboDateCell {
    param(
        $Value,
        [bool]$Date1904 = $false
    )

    if ($null -eq $Value) { return $null }

    if ($Value -is [double] -or $Value -is [single] -or $Value -is [decimal] -or $Value -is [int] -or $Value -is [long]) {
        $serial = [double]$Value
        if ($serial -gt 0 -and $serial -lt 2958466) {
            if ($Date1904) { $serial += 1462 }
            try { return [DateTime]::FromOADate($serial) } catch { return $null }
        }
        return $null
    }

    if ($Value -is [DateTime]) { return $Value }
    return $null
}

function Convert-ForboDateText {
    param(
        [string]$Text,
        [bool]$Date1904 = $false
    )

    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }

    $clean = ($Text -replace [char]0x00A0, ' ').Trim()
    $parsed = [DateTime]::MinValue

    $formats = [string[]]@('dd.MM.yyyy', 'd.M.yyyy', 'dd.MM.yy', 'yyyy-MM-dd', 'dd/MM/yyyy')
    if ([DateTime]::TryParseExact($clean, $formats, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
        return $parsed
    }

    $ru = [Globalization.CultureInfo]::GetCultureInfo('ru-RU')
    if ([DateTime]::TryParse($clean, $ru, [Globalization.DateTimeStyles]::None, [ref]$parsed)) {
        return $parsed
    }

    return $null
}

function Get-ForboDashboardData {
    param(
        [string]$WorkbookPath = $script:ForboDefaultWorkbook,
        [string]$SheetName = 'Forbo'
    )

    if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = $script:ForboDefaultWorkbook }
    # Если путь указан без расширения (например, «...\Заказы FORBO 2026»), подставляем .xlsx.
    if (-not (Test-Path -LiteralPath $WorkbookPath) -and -not [IO.Path]::HasExtension($WorkbookPath)) {
        if (Test-Path -LiteralPath ($WorkbookPath + '.xlsx')) { $WorkbookPath = $WorkbookPath + '.xlsx' }
    }
    if (-not (Test-Path -LiteralPath $WorkbookPath)) {
        throw "Файл таблицы не найден: $WorkbookPath"
    }

    $excel = $null
    $wb = $null
    $ws = $null
    $ownExcel = $false

    try {
        $targetName = [IO.Path]::GetFileName($WorkbookPath)

        # Если книга уже открыта в Excel, читаем её текущее (в том числе несохранённое) состояние.
        try { $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application') } catch { $excel = $null }
        if ($excel -ne $null) {
            try {
                foreach ($book in @($excel.Workbooks)) {
                    if ($book.Name -ieq $targetName) { $wb = $book; break }
                }
            } catch {
                $wb = $null
            }
        }

        # Если книга не открыта — открываем копию только для чтения в скрытом Excel.
        if ($wb -eq $null) {
            if ($excel -ne $null) {
                try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}
                $excel = $null
            }
            $excel = New-Object -ComObject Excel.Application
            $ownExcel = $true
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $excel.AskToUpdateLinks = $false
            $wb = $excel.Workbooks.Open($WorkbookPath, 0, $true)
        }

        try {
            $ws = $wb.Worksheets.Item($SheetName)
        } catch {
            throw "В книге нет листа «$SheetName»."
        }

        $date1904 = $false
        try { $date1904 = [bool]$wb.Date1904 } catch { $date1904 = $false }

        # V1 — дата выхода машины из Калуги.
        $v1Cell = $ws.Cells.Item(1, 22)
        $v1Raw = $v1Cell.Value2
        $v1Text = Convert-ForboDisplayText ([string]$v1Cell.Text)
        $v1Date = Convert-ForboDateCell -Value $v1Raw -Date1904 $date1904
        if ($v1Date -eq $null -and $v1Text) {
            $v1Date = Convert-ForboDateText -Text $v1Text -Date1904 $date1904
        }

        $departureDate = $null
        $departureText = $v1Text
        if ($v1Date -ne $null) {
            $departureDate = $v1Date.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
            $departureText = $v1Date.ToString('dd.MM.yyyy', [Globalization.CultureInfo]::InvariantCulture)
        }

        $used = $ws.UsedRange
        $lastRow = $used.Row + $used.Rows.Count - 1
        $ordersOut = New-Object 'System.Collections.Generic.List[object]'
        $orderMap = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        $totalPositions = 0
        $greenPositions = 0
        $attentionPositions = 0

        if ($lastRow -ge 2) {
            # A..Q: A — № ЗТ, B — дата, G — наименование, H — количество, K — срок, P — менеджер, Q — проект.
            $values = $ws.Range("A2:Q$lastRow").Value2
            $rowCount = $lastRow - 1
            $attentionOrders = New-Object 'System.Collections.Generic.HashSet[string]'
            $allRows = New-Object 'System.Collections.Generic.List[object]'

            # Первый проход: находим заказы, где есть хотя бы одна строка с не зелёным сроком в K.
            for ($i = 1; $i -le $rowCount; $i++) {
                $excelRow = $i + 1
                $order = Convert-ForboText $values[$i, 1]
                if ([string]::IsNullOrWhiteSpace($order)) { continue }

                $kCell = $ws.Cells.Item($excelRow, 11)
                $fill = 0
                try {
                    $fill = [int]$kCell.DisplayFormat.Interior.Color
                } catch {
                    $fill = [int]$kCell.Interior.Color
                }
                $isGreen = ($fill -eq $script:ForboGreenBgr)
                if (-not $isGreen) { [void]$attentionOrders.Add($order) }

                $orderDateRaw = $values[$i, 2]
                $orderDate = ''
                if ($orderDateRaw -is [double] -or $orderDateRaw -is [DateTime]) {
                    $dt = Convert-ForboDateCell -Value $orderDateRaw -Date1904 $date1904
                    if ($dt -ne $null) {
                        $orderDate = $dt.ToString('dd.MM.yyyy', [Globalization.CultureInfo]::InvariantCulture)
                    }
                } else {
                    $orderDate = Convert-ForboText $orderDateRaw
                }

                $allRows.Add([pscustomobject]@{
                    excelRow = $excelRow
                    order = $order
                    manager = (Convert-ForboText $values[$i, 16])
                    project = (Convert-ForboDisplayText ([string]$values[$i, 17]))
                    orderDate = $orderDate
                    isGreen = $isGreen
                })
            }

            # Второй проход: для найденных заказов собираем все позиции, включая зелёные.
            foreach ($row in $allRows) {
                if (-not $attentionOrders.Contains($row.order)) { continue }

                $name = Convert-ForboDisplayText ([string]$ws.Cells.Item($row.excelRow, 7).Text)
                $qty = Convert-ForboDisplayText ([string]$ws.Cells.Item($row.excelRow, 8).Text)
                $due = Convert-ForboDisplayText ([string]$ws.Cells.Item($row.excelRow, 11).Text)

                if (-not $orderMap.ContainsKey($row.order)) {
                    $entry = [pscustomobject]@{
                        order = $row.order
                        manager = $row.manager
                        orderDate = $row.orderDate
                        items = (New-Object 'System.Collections.Generic.List[object]')
                    }
                    $orderMap[$row.order] = $entry
                    $ordersOut.Add($entry)
                } elseif ([string]::IsNullOrWhiteSpace($orderMap[$row.order].manager) -and -not [string]::IsNullOrWhiteSpace($row.manager)) {
                    $orderMap[$row.order].manager = $row.manager
                }

                $orderMap[$row.order].items.Add([pscustomobject]@{
                    name = $name
                    project = $row.project
                    qty = $qty
                    due = $due
                    green = [bool]$row.isGreen
                })
                $totalPositions++
                if ($row.isGreen) { $greenPositions++ } else { $attentionPositions++ }
            }
        }

        $orders = New-Object 'System.Collections.Generic.List[object]'
        $managerSet = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($entry in $ordersOut) {
            if (-not [string]::IsNullOrWhiteSpace($entry.manager)) {
                [void]$managerSet.Add([string]$entry.manager)
            }
            $orders.Add([pscustomobject]@{
                order = [string]$entry.order
                manager = [string]$entry.manager
                orderDate = [string]$entry.orderDate
                items = [object[]]$entry.items.ToArray()
            })
        }

        $fileModified = $null
        try {
            $fi = [IO.FileInfo]$WorkbookPath
            if ($fi.Exists) {
                $fileModified = ([DateTimeOffset]$fi.LastWriteTime).ToString('yyyy-MM-ddTHH:mm:sszzz', [Globalization.CultureInfo]::InvariantCulture)
            }
        } catch {
            $fileModified = $null
        }

        $updatedAt = [DateTimeOffset]::Now.ToString('yyyy-MM-ddTHH:mm:sszzz', [Globalization.CultureInfo]::InvariantCulture)

        $meta = [pscustomobject]@{
            updatedAt = $updatedAt
            fileModified = $fileModified
            departureDate = $departureDate
            departureText = $departureText
            fileName = $targetName
            sheetName = $SheetName
            totalOrders = $orders.Count
            totalPositions = $totalPositions
            totalManagers = $managerSet.Count
            greenPositions = $greenPositions
            attentionPositions = $attentionPositions
            greenColor = $script:ForboGreenBgr
        }

        return [pscustomobject]@{
            meta = $meta
            orders = [object[]]$orders.ToArray()
        }
    } finally {
        if ($ownExcel) {
            try { if ($wb -ne $null) { $wb.Close($false) } } catch {}
            try { if ($excel -ne $null) { $excel.Quit() } } catch {}
        }
        foreach ($obj in @($ws, $wb, $excel)) {
            if ($obj -ne $null) {
                try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch {}
            }
        }
        if ($ownExcel) {
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
        }
    }
}

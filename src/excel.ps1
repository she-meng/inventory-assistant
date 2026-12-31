# Only the report copy and extracted static pages are opened. Never open raw attachments.
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$job = Get-Content -LiteralPath $env:INVENTORY_REQUEST -Encoding UTF8 -Raw | ConvertFrom-Json
$excel = $null
$book = $null
$fresh = $null
$inputBook = $null
$importing = $false
function Set-CountFields ($tab, $record) {
    foreach ($entry in $record.updates.psobject.Properties) {
        $address=[string]$entry.Name
        if ($address -notmatch '^[A-Z]{1,3}[1-9][0-9]*$') {throw '分表坐标无效'}
        $cell=$tab.Range($address)
        if ($cell.NumberFormat -eq '@') {$cell.NumberFormat='0'}
        $cell.Value2=[double]$entry.Value
        if ($cell.HasFormula -or $null -eq $cell.Value2 -or [math]::Abs([double]$cell.Value2-[double]$entry.Value) -gt 0.0000000001) {throw '分表写入后校验失败'}
    }
}
function Set-InventoryNote ($cell, $reason) {
    $text=([string]$reason).Trim()
    if ([string]::IsNullOrWhiteSpace($text) -or $text -eq '无') {
        $cell.ClearContents() | Out-Null
        if ($null -ne $cell.Value2 -or $cell.HasFormula) {throw '差异分析未清空'}
        return
    }
    $cell.WrapText=$true
    $cell.Value2="'" + $text
    if ($cell.HasFormula) {throw '备注必须为纯文本'}
    if ($text.Length -gt 10 -or $text.Contains([char]10)) {
        $height=$cell.RowHeight
        $cell.EntireRow.AutoFit() | Out-Null
        # 保留原高度，并为折行文本留出余量。
        $fit=[double]$cell.RowHeight
        $cell.EntireRow.RowHeight=[math]::Min(405.0,[math]::Max([double]$height,$fit+15.0))
    }
}
function Set-InventorySummary ($sheet, $job) {
    $summary=$job.summary
    $sheet.Range('I5').Value2=[double]$summary.period
    $sheet.Range('A1').Formula=('="{0}年"&I5&"月份盘点报告"' -f $summary.year)
    for ($k=0;$k -lt 4;$k++) {
        $sheet.Cells.Item(5,10+$k).Formula=[string]$summary.totals[$k]
    }
    $sheet.Range('F7:H56').NumberFormat='h:mm:ss;@'
    $sheet.Range('I7:I56').NumberFormat='yyyy/m/d;@'
    $sheet.Range('H7:H56').FormulaR1C1='=IF(COUNT(RC[-2]:RC[-1])=2,MOD(RC[-1]-RC[-2],1),"")'
    $sheet.Range('R7:R56').WrapText=$true
    foreach ($item in $job.extras) {
        $idx=[int]$item.row
        if ($idx -lt 7 -or $idx -gt 56 -or $sheet.Range("B$idx").Value2 -ne $item.name) {throw '补填行与仓库不匹配'}
        foreach ($col in @('F','G','I')) {
            $v=$item.fields.$col
            if ($null -ne $v -and $null -eq $sheet.Range("$col$idx").Value2) {
                $sheet.Range("$col$idx").Value2=[double]$v
            }
        }
        if ($null -ne $item.note -and ($item.strict -or $null -eq $sheet.Range("R$idx").Value2)) {
            Set-InventoryNote ($sheet.Range("R$idx")) $item.note
        }
    }
    for ($j=0;$j -lt 3;$j++) {
        $cell=$sheet.Range("F"+(58+$j))
        $cell.MergeArea.NumberFormat='0'
        $cell.Formula=[string]$summary.foot[$j]
        if (-not $cell.HasFormula) {throw '结果说明未应用公式'}
        $cell.MergeArea.WrapText=$true
    }
    $sheet.Calculate() | Out-Null
    for ($j=0;$j -lt 3;$j++) {
        $cell=$sheet.Range("F"+(58+$j))
        $value=[string]$cell.Value2
        $points=[double]$cell.MergeArea.Width
        $lines=0
        foreach($line in $value.Split([char]10)){
            $lines+=[math]::Max([double]1,[math]::Ceiling(($line.Length*12.5)/[math]::Max(150.0,$points-32)))
        }
        $cell.EntireRow.RowHeight=[double]([math]::Min(405,[math]::Max(48,19*$lines+9)))
    }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $book = $excel.Workbooks.Open([string]$job.stage,0,$false)
    if ($book.ReadOnly) { throw "Excel 以只读方式打开了工作副本" }
    $sheet = $book.Worksheets.Item("汇总")
    if ($job.action -eq 'notes') {
        foreach ($item in $job.extras) {
            $idx=[int]$item.row
            if ($idx -lt 7 -or $idx -gt 56 -or $sheet.Range("B$idx").Value2 -ne $item.name) {throw '补填行与仓库不匹配'}
            $noteCell=$sheet.Range("R$idx")
            if ($noteCell.HasFormula -or ([string]$noteCell.Value2).Trim() -notin @('','无')) {throw '已有差异分析，保留原月报'}
            Set-InventoryNote $noteCell $item.note
        }
        $book.Save()
    } elseif ($job.action -eq 'month') {
        $sheet.Copy()
        $fresh = $excel.ActiveWorkbook
        $sheet = $fresh.Worksheets.Item('汇总')
        if ($fresh.Worksheets.Count -ne 1) { throw "未能独立复制汇总页" }
        if ($sheet.FilterMode) { $sheet.ShowAllData() }
        $sheet.Range('F7:G56').ClearContents() | Out-Null
        $sheet.Range('I7:M56').ClearContents() | Out-Null
        $sheet.Range('R7:R56').ClearContents() | Out-Null
        Set-InventorySummary $sheet $job
        $sheet.Range("A1").Select() | Out-Null
        $sheet.Calculate() | Out-Null
        $fresh.SaveAs([string]$job.target,51)
    } else {
        foreach ($record in $job.edits) {
            $i=[int]$record.row
            if ($i -lt 7 -or $i -gt 56 -or $sheet.Range("B$i").Value2 -ne $record.name) {
                throw "仓库行号与名称不一致"
            }
            for ($j=0; $j -lt 4; $j++) {
                $sheet.Cells.Item($i, (10+$j)).Value2 = [double]$record.values[$j]
            }
            Set-InventoryNote ($sheet.Range("R$i")) $record.note
            if ($record.keep) {
                $existing=$book.Worksheets.Item([string]$record.title)
                Set-CountFields $existing $record
                $existing=$null
                continue
            }
            $importing = $true
            $inputBook = $excel.Workbooks.Open([string]$record.page,0,$true)
            if ($inputBook.Worksheets.Count -ne 1) {throw "源页数量异常"}
            $from = $inputBook.Worksheets.Item(1)
            if ($record.replace) {
                $old = $book.Worksheets.Item([string]$record.title)
                $index = $old.Index
                $from.Copy($old)
                $old.Delete() | Out-Null
                $old = $null
            } else {
                $last = $book.Worksheets.Count
                while ($last -gt 1 -and [int]$book.Worksheets.Item($last).Visible -ne -1) { $last-- }
                $from.Copy([Type]::Missing,$book.Worksheets.Item($last))
                $index = $last+1
            }
            $newPage = $book.Worksheets.Item($index)
            $newPage.Name = [string]$record.title
            $newPage.Visible = -1
            Set-CountFields $newPage $record
            $from = $null
            $inputBook.Close($false)
            $inputBook = $null
            $newPage = $null
            $importing = $false
        }
        Set-InventorySummary $sheet $job
        $sheet.Activate() | Out-Null
        $sheet.Calculate() | Out-Null
        $book.Save()
    }
} catch {
    if ($importing) { [Console]::Error.WriteLine("INVENTORY_BAD_PAGE") }
    [Console]::Error.WriteLine($_.Exception.Message + ' ' + $_.InvocationInfo.PositionMessage)
    exit 1
} finally {
    if ($null -ne $inputBook) { try { $inputBook.Close($false) } catch {} }
    $from=$null
    $old=$null
    $newPage=$null
    $inputBook=$null
    if ($null -ne $fresh) { try { $fresh.Close($false) } catch {} }
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    $cell=$null
    $noteCell=$null
    $sheet=$null
    $book=$null
    $fresh=$null
    $excel=$null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

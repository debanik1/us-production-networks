param([string]$Root = 'H:\My Drive\Quant Finance Projects\us-production-networks')
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-XmlPart($zip, $path) {
    $stream = $zip.GetEntry($path).Open()
    try {
        $xml = New-Object System.Xml.XmlDocument
        $xml.Load($stream)
        return ,$xml
    } finally { $stream.Dispose() }
}

function Read-YearTable($archive, $file, $year) {
    $entry = @($archive.Entries | Where-Object Name -eq $file)
    if ($entry.Count -ne 1) { throw "Expected one $file in the archive." }
    $buffer = New-Object IO.MemoryStream
    try {
        $source = $entry[0].Open()
        try { $source.CopyTo($buffer) } finally { $source.Dispose() }
        $buffer.Position = 0
        $zip = [IO.Compression.ZipArchive]::new($buffer, 'Read', $true)
        try {
            $book = Read-XmlPart $zip 'xl/workbook.xml'
            $rels = Read-XmlPart $zip 'xl/_rels/workbook.xml.rels'
            $tabs = @($book.SelectNodes("//*[local-name()='sheet']") |
                Where-Object { $_.GetAttribute('name') -match "\b$year\b" })
            if ($tabs.Count -ne 1) { throw "Expected one $year sheet in $file." }
            $id = $tabs[0].GetAttribute('r:id')
            $target = $rels.SelectSingleNode("//*[@Id='$id']").GetAttribute('Target')
            $uri = [uri]::new([uri]'https://workbook.local/xl/workbook.xml', $target)
            $sheet = Read-XmlPart $zip ($uri.AbsolutePath.TrimStart('/'))
            $strings = @()
            if ($zip.GetEntry('xl/sharedStrings.xml')) {
                $shared = Read-XmlPart $zip 'xl/sharedStrings.xml'
                $strings = @($shared.SelectNodes("//*[local-name()='si']") |
                    ForEach-Object { $_.InnerText })
            }
            $cells = @{}
            foreach ($c in $sheet.SelectNodes("//*[local-name()='sheetData']//*[local-name()='c']")) {
                $v = $c.SelectSingleNode("./*[local-name()='v' or local-name()='is']")
                if (-not $v) { continue }
                $value = $v.InnerText
                if ($c.GetAttribute('t') -eq 's') { $value = $strings[[int]$value] }
                $cells[$c.GetAttribute('r')] = $value.Trim()
            }
        } finally { $zip.Dispose() }
    } finally { $buffer.Dispose() }

    $labels = @($cells.Keys | Where-Object { $cells[$_] -eq '3361MV' })
    $side = @($labels | Where-Object { $_ -match '^[AB]\d+$' })
    $top = @($labels | Where-Object { $_ -notmatch '^[AB]\d+$' })
    if ($side.Count -ne 1 -or $top.Count -ne 1) { throw "Ambiguous vehicle labels in $file." }
    $codeCol = $side[0] -replace '\d',''
    $labelCol = if ($codeCol -eq 'A') { 'B' } else { 'A' }
    $header = [int]($top[0] -replace '[A-Z]','')
    $rows = @{}
    $cols = @{}
    foreach ($addr in $cells.Keys) {
        $col = $addr -replace '\d',''
        $row = [int]($addr -replace '[A-Z]','')
        if ($col -eq $codeCol -and $row -gt $header) { $rows[$cells[$addr]] = $row }
        if ($row -eq $header -and $col -notin 'A','B') { $cols[$cells[$addr]] = $col }
    }
    return @{ Cells=$cells; Rows=$rows; Cols=$cols; LabelCol=$labelCol; HeaderRow=$header; File="$file ($year)" }
}

function Amount($sheet, $rowCode, $colCode) {
    if (-not $sheet.Rows.ContainsKey($rowCode) -or -not $sheet.Cols.ContainsKey($colCode)) { return }
    $addr = "$($sheet.Cols[$colCode])$($sheet.Rows[$rowCode])"
    return Convert-CellAmount $sheet $addr
}

function Convert-CellAmount($sheet, $addr, [switch]$AllowHeaderText) {
    $raw = [string]$sheet.Cells[$addr]
    $value = $raw.Trim()
    if ($value -match '^(?:[.\s\u2026\u2013\u2014-]*|N/?A|\((?:D|NA|\*)\)|\*)$') { return }
    $value = $value.Replace([char]0x2212, [char]45)
    $style = [Globalization.NumberStyles]::Float -bor
        [Globalization.NumberStyles]::AllowThousands -bor
        [Globalization.NumberStyles]::AllowParentheses
    [decimal]$amount = 0
    if ([decimal]::TryParse($value, $style, [cultureinfo]::InvariantCulture, [ref]$amount)) {
        return $amount
    }
    if ($AllowHeaderText) { return }
    throw ("Unexpected BEA value in {0}, cell {1}: [{2}]" -f $sheet.File, $addr, $raw)
}

function Test-PurchaseTotal($use, $firstCommodityRow, $paths, $total, $year) {
    # Scan physical worksheet rows separately from the code-indexed calculation.
    $selected = @{}
    foreach ($p in $paths) { $selected[$use.Rows[$p.Code]] = $p.Spending_USD_m }
    $column = $use.Cols['3361MV']
    [decimal]$sum = 0
    $numericRows = 0
    $unreportedRows = 0
    $wholeMillions = $total -eq [decimal]::Truncate($total)
    for ($row = $use.HeaderRow + 1; $row -lt $use.Rows['T005']; $row++) {
        $addr = "$column$row"
        $value = Convert-CellAmount $use $addr -AllowHeaderText:($row -lt $firstCommodityRow)
        if ($null -eq $value) {
            if ($row -ge $firstCommodityRow) { $unreportedRows++ }
            continue
        }
        if ($value -ne 0 -and (-not $selected.ContainsKey($row) -or $selected[$row] -ne $value)) {
            throw "Unaccounted purchase in $year at cell $addr ($value million USD)."
        }
        $sum += $value
        $numericRows++
        if ($value -ne [decimal]::Truncate($value)) { $wholeMillions = $false }
    }
    $residual = $total - $sum
    # At nearest-million precision each numeric cell and the total can differ
    # from its underlying value by up to half a million.
    $bound = [decimal]0.5 * ($numericRows + 1)
    if ($residual -ne 0 -and ($year -eq 2017 -or -not $wholeMillions -or [math]::Abs($residual) -gt $bound)) {
        throw "Purchase reconciliation failed for $year. BEA total $total, numeric rows $sum, residual $residual million USD."
    }
    return @{ Sum=$sum; Residual=$residual; NumericRows=$numericRows; UnreportedRows=$unreportedRows }
}

function Measure-Year($archive, $year) {
    $use = Read-YearTable $archive 'Use_Summary.xlsx' $year
    $supply = Read-YearTable $archive 'Supply_Summary.xlsx' $year
    $vehicle = '3361MV'
    $output = Amount $use 'T018' $vehicle
    $total = Amount $use 'T005' $vehicle
    if ($total -le 0 -or $output -le $total) { throw "Unexpected vehicle totals for $year." }
    if ($year -eq 2017 -and ($output -ne 596957 -or $total -ne 438047)) { throw 'Vehicle totals failed the 2017 controls.' }

    # The code row can precede a second row containing industry names.
    # Start at the first numbered commodity with a corresponding industry column.
    $numberedRows = @($use.Rows.Keys | Where-Object {
        $_ -match '^[0-9]' -and $use.Cols.ContainsKey($_) -and $use.Rows[$_] -lt $use.Rows['T005']
    } | ForEach-Object { $use.Rows[$_] } | Sort-Object)
    if ($numberedRows.Count -eq 0) { throw 'Cannot locate the commodity block in the use table.' }
    $firstCommodityRow = $numberedRows[0]
    $paths = @(foreach ($code in $use.Rows.Keys) {
        $row = $use.Rows[$code]
        if ($row -lt $firstCommodityRow -or $row -ge $use.Rows['T005']) { continue }
        $spend = Amount $use $code $vehicle
        if ($null -eq $spend -or $spend -eq 0) { continue }
        if ($spend -lt 0) { throw "Negative purchases for $code need separate treatment." }

        $production = Amount $supply $code $code
        $national = Amount $supply $code 'T016'
        $metals = Amount $use '331' $code
        $gross = Amount $use 'T018' $code
        $loss = $null
        $status = 'Matched'
        if ($null -eq $production -or $null -eq $national -or $null -eq $gross) {
            $status = 'Missing industry match or supply/output value'
        } elseif ($national -le 0 -or $gross -le 0) {
            $status = 'Nonpositive denominator'
        } elseif ($production -eq 0) {
            $loss = [decimal]0
        } elseif ($null -eq $metals) {
            $status = 'Primary-metals input unreported'
        } elseif ($production -lt 0 -or $metals -lt 0) {
            $status = 'Negative coefficient requires review'
        } else {
            $loss = (100 * $spend / $output) * ($production / $national) * ($metals / $gross)
        }
        [pscustomobject]@{
            Year=$year; Code=$code; Commodity=$use.Cells["$($use.LabelCol)$row"]
            Spending_USD_m=$spend; Metals_loss_USD_m=$loss; Status=$status
            Spending_rank=$null; Metals_rank=$null
        }
    })
    $audit = Test-PurchaseTotal $use $firstCommodityRow $paths $total $year

    $controls = if ($year -eq 2017) { @{'3361MV'=1.245; '332'=0.661; '333'=0.299} }
    else { @{'332'=0.676; '333'=0.311} }
    foreach ($code in $controls.Keys) {
        $p = @($paths | Where-Object Code -eq $code)
        if ($p.Count -ne 1 -or $p[0].Status -ne 'Matched' -or
            [math]::Round([decimal]$p[0].Metals_loss_USD_m,3) -ne [decimal]$controls[$code]) {
            throw "Prior path control failed for $code."
        }
    }

    $bySpend = @($paths | Sort-Object @{Expression='Spending_USD_m';Descending=$true}, Code)
    $byLoss = @($paths | Where-Object Status -eq 'Matched' |
        Sort-Object @{Expression='Metals_loss_USD_m';Descending=$true}, Code)
    if ($byLoss.Count -lt 5) { throw 'Fewer than five matched paths.' }
    for ($i=0; $i -lt $bySpend.Count; $i++) { $bySpend[$i].Spending_rank = $i+1 }
    for ($i=0; $i -lt $byLoss.Count; $i++) { $byLoss[$i].Metals_rank = $i+1 }
    $topSpend = @($bySpend | Select-Object -First 5)
    $topLoss = @($byLoss | Select-Object -First 5)
    $unmatchedTop = @($topSpend | Where-Object Status -ne 'Matched' | ForEach-Object { "$($_.Code) ($($_.Status))" })
    if ($unmatchedTop.Count) {
        throw "Top-five spending paths with unresolved exposure: $($unmatchedTop -join ', ')."
    }

    $denom = ($byLoss | Measure-Object Metals_loss_USD_m -Sum).Sum
    if ($denom -le 0) { throw 'No positive matched exposure.' }
    $captureSpend = 100 * ($topSpend | Measure-Object Metals_loss_USD_m -Sum).Sum / $denom
    $captureLoss = 100 * ($topLoss | Measure-Object Metals_loss_USD_m -Sum).Sum / $denom
    $coverage = 100 * ($byLoss | Measure-Object Spending_USD_m -Sum).Sum / $total
    $summary = [pscustomobject]@{
        Year=$year; Vehicle_output_decline_USD_m=100
        BEA_purchases_USD_m=$total; Numeric_purchase_sum_USD_m=$audit.Sum
        Reconciliation_residual_USD_m=$audit.Residual
        Numeric_purchase_rows=$audit.NumericRows; Blank_or_marked_purchase_rows=$audit.UnreportedRows
        Positive_spending_inputs=$paths.Count; Matched_paths=$byLoss.Count
        Matched_spending_pct=[math]::Round($coverage,2)
        Matched_second_round_metals_loss_USD_m=[math]::Round($denom,6)
        Top5_by_spending_capture_pct=[math]::Round($captureSpend,2)
        Top5_by_metals_capture_pct=[math]::Round($captureLoss,2)
        Gap_percentage_points=[math]::Round(($captureLoss-$captureSpend),2)
    }
    return @{ Summary=$summary; Paths=$bySpend }
}

$path = Join-Path $Root 'data\raw\SUPPLY-USE.zip'
$hash = '3F16466E11EEF0ED562D3663907F4A4A65856C134AA9F8BAF7DA6460BD11987D'
if ((Get-FileHash -LiteralPath $path).Hash -ne $hash) { throw 'Unexpected BEA archive version.' }
$archive = [IO.Compression.ZipFile]::OpenRead($path)
try {
    $base = Measure-Year $archive 2017
    $check = $base.Summary
    if ($check.Matched_paths -ne 38 -or $check.Positive_spending_inputs -ne 48 -or
        $check.Matched_spending_pct -ne 97.35 -or $check.Matched_second_round_metals_loss_USD_m -ne 3.805201 -or
        $check.Top5_by_spending_capture_pct -ne 97.59 -or $check.Top5_by_metals_capture_pct -ne 98.45 -or
        $check.Gap_percentage_points -ne 0.87) { throw 'The 2017 result differs from Step 17.' }
    $repeat = Measure-Year $archive 2019
} finally { $archive.Dispose() }

$dir = Join-Path $Root 'results'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$summaries = @($base.Summary, $repeat.Summary)
$paths = @($base.Paths) + @($repeat.Paths)
$summaries | Export-Csv (Join-Path $dir '18_top_five_capture_2017_2019.csv') -NoTypeInformation -Encoding UTF8
$paths | Export-Csv (Join-Path $dir '18_vehicle_supplier_paths_2017_2019.csv') -NoTypeInformation -Encoding UTF8
$summaries | Select-Object Year, BEA_purchases_USD_m, Numeric_purchase_sum_USD_m,
    Reconciliation_residual_USD_m | Format-Table -AutoSize
$summaries | Select-Object Year, Matched_paths,
    @{n='Spend_covered_pct';e={$_.Matched_spending_pct}},
    @{n='Spending_top5_pct';e={$_.Top5_by_spending_capture_pct}},
    @{n='Metals_top5_pct';e={$_.Top5_by_metals_capture_pct}}, Gap_percentage_points | Format-Table -AutoSize
Write-Host '2019 inputs appearing in either top five'
$repeat.Paths | Where-Object { $_.Spending_rank -le 5 -or ($_.Metals_rank -and $_.Metals_rank -le 5) } |
    Format-Table Code, Commodity, Spending_rank, Metals_rank -AutoSize
Write-Host "Saved both Step 18 CSVs to $dir"

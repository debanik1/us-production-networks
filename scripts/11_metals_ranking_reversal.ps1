
    param([string]$Root = 'H:\My Drive\Quant Finance Projects\us-production-networks')

    $ErrorActionPreference = 'Stop'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $years = '2017','2019'

    function Read-Xml($zip, $path) {
        $entry = $zip.GetEntry($path)
        if (-not $entry) { throw "Missing Excel part: $path" }

        $stream = $entry.Open()
        try {
            $xml = New-Object System.Xml.XmlDocument
            $xml.Load($stream)
            return ,$xml
        } finally {
            $stream.Dispose()
        }
    }

    # Read both years from one workbook and index each sheet by BEA code.
    function Read-Tables($archive, $filename) {
        $entries = @($archive.Entries | Where-Object Name -eq $filename)
        if ($entries.Count -ne 1) { throw "Expected one $filename." }

        $memory = New-Object IO.MemoryStream
        try {
            $stream = $entries[0].Open()
            try { $stream.CopyTo($memory) } finally { $stream.Dispose() }
            $memory.Position = 0

            $zip = [IO.Compression.ZipArchive]::new($memory, 'Read', $true)
            try {
                $book = Read-Xml $zip 'xl/workbook.xml'
                $rels = Read-Xml $zip 'xl/_rels/workbook.xml.rels'
                $strings = @()

                if ($zip.GetEntry('xl/sharedStrings.xml')) {
                    $shared = Read-Xml $zip 'xl/sharedStrings.xml'
                    $strings = @($shared.SelectNodes("//*[local-name()='si']") |
                        ForEach-Object { $_.InnerText })
                }

                $tables = @{}
                foreach ($year in $years) {
                    $tabs = @($book.SelectNodes("//*[local-name()='sheet']") |
                        Where-Object { $_.GetAttribute('name') -match "\b$year\b" })
                    if ($tabs.Count -ne 1) { throw "Expected one $year tab in $filename." }

                    $id = $tabs[0].GetAttribute('r:id')
                    $target = $rels.SelectSingleNode("//*[@Id='$id']").GetAttribute('Target')
                    $uri = [uri]::new([uri]'https://workbook.local/xl/workbook.xml', $target)
                    $page = Read-Xml $zip ($uri.AbsolutePath.TrimStart('/'))

                    $cells = @{}
                    foreach ($c in $page.SelectNodes("//*[local-name()='sheetData']//*[local-name()='c']")) {
                        $v = $c.SelectSingleNode("./*[local-name()='v' or local-name()='is']")
                        if (-not $v) { continue }
                        $text = $v.InnerText
                        if ($c.GetAttribute('t') -eq 's') { $text = $strings[[int]$text] }
                        $cells[$c.GetAttribute('r')] = $text.Trim()
                    }

                    $labels = @($cells.Keys | Where-Object { $cells[$_] -eq '3361MV' })
                    $side = @($labels | Where-Object { $_ -match '^[AB]\d+$' })
                    $top = @($labels | Where-Object { $_ -notmatch '^[AB]\d+$' })
                    if ($side.Count -ne 1 -or $top.Count -ne 1) {
                        throw "Ambiguous vehicle labels in $filename, $year."
                    }

                    $codeCol = $side[0] -replace '\d',''
                    $headerRow = $top[0] -replace '[A-Z]',''
                    $rows = @{}
                    $cols = @{}

                    foreach ($addr in $cells.Keys) {
                        $col = $addr -replace '\d',''
                        $row = $addr -replace '[A-Z]',''
                        if ($col -eq $codeCol -and [int]$row -gt [int]$headerRow) {
                            $rows[$cells[$addr]] = $row
                        }
                        if ($row -eq $headerRow -and $col -notin 'A','B') {
                            $cols[$cells[$addr]] = $col
                        }
                    }

                    $tables[$year] = @{
                        Cells = $cells
                        Rows  = $rows
                        Cols  = $cols
                        Name  = "$filename $year"
                    }
                }
                return $tables
            } finally { $zip.Dispose() }
        } finally { $memory.Dispose() }
    }

    function Amount($sheet, $rowCode, $colCode) {
        if (-not $sheet.Rows.ContainsKey($rowCode) -or
            -not $sheet.Cols.ContainsKey($colCode)) {
            throw "Missing $rowCode or $colCode in $($sheet.Name)."
        }
        $addr = "$($sheet.Cols[$colCode])$($sheet.Rows[$rowCode])"
        $raw = $sheet.Cells[$addr]
        if ([string]::IsNullOrWhiteSpace($raw)) {
            throw "Blank $addr in $($sheet.Name)."
        }
        return [decimal]::Parse($raw, [cultureinfo]::InvariantCulture)
    }

    $zipPath = Join-Path $Root 'data\raw\SUPPLY-USE.zip'
    $archive = [IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        $use = Read-Tables $archive 'Use_Summary.xlsx'
        $supply = Read-Tables $archive 'Supply_Summary.xlsx'
    } finally {
        $archive.Dispose()
    }

    $cases = 'Both from machinery','Fabricated domestic share only',
             'Fabricated metals intensity only','Both from fabricated metals'

    # Apply the same $100m shock and the same four scenarios in each year.
    $table = @(foreach ($year in $years) {
        $u = $use[$year]
        $s = $supply[$year]
        $vehicles = Amount $u 'T018' '3361MV'
        if ($vehicles -le 0) { throw "Invalid vehicle output for $year." }

        $path = @{}
        foreach ($code in '332','333') {
            $purchases = Amount $u $code '3361MV'
            $production = Amount $s $code $code
            $nationalSupply = Amount $s $code 'T016'
            $metals = Amount $u '331' $code
            $output = Amount $u 'T018' $code

            if ($nationalSupply -le 0 -or $output -le 0 -or
                $production -lt 0 -or $production -gt $nationalSupply) {
                throw "Unexpected supply or output for $code in $year."
            }

            $path[$code] = @{
                Orders    = 100 * $purchases / $vehicles
                Domestic  = $production / $nationalSupply
                Intensity = $metals / $output
            }
        }

        $f = $path['332']   # Fabricated metal products
        $m = $path['333']   # Machinery
        $machLoss = $m.Orders * $m.Domestic * $m.Intensity

        foreach ($case in $cases) {
            $domestic = $m.Domestic
            $intensity = $m.Intensity
            if ($case -in $cases[1],$cases[3]) { $domestic = $f.Domestic }
            if ($case -in $cases[2],$cases[3]) { $intensity = $f.Intensity }
            $fabLoss = $f.Orders * $domestic * $intensity

            [pscustomobject]@{
                Year                        = $year
                Scenario                    = $case
                Vehicle_output_decline_USD_m = 100
                Fab_orders_lost_USD_m       = $f.Orders
                Mach_orders_lost_USD_m      = $m.Orders
                Fab_domestic_factor_applied = $domestic
                Fab_metals_intensity_applied = $intensity
                Mach_domestic_factor        = $m.Domestic
                Mach_metals_intensity       = $m.Intensity
                Fab_metals_loss_USD_m       = $fabLoss
                Mach_metals_loss_USD_m      = $machLoss
                Gap_USD_m                   = $fabLoss - $machLoss
            }
        }
    })

    # Collect the loop output first, then format it separately.
    $expected = -0.030,0.032,0.240,0.362
    $comparison = @(foreach ($case in $cases) {
        $a = @($table | Where-Object { $_.Year -eq '2017' -and $_.Scenario -eq $case })
        $b = @($table | Where-Object { $_.Year -eq '2019' -and $_.Scenario -eq $case })
        if ($a.Count -ne 1 -or $b.Count -ne 1) { throw "Incomplete scenario: $case" }

        $gap2017 = [math]::Round($a[0].Gap_USD_m,3)
        if ($gap2017 -ne [decimal]$expected[[array]::IndexOf($cases,$case)]) {
            throw "Step 10 control failed for $case. Calculated $gap2017."
        }

        [pscustomobject]@{
            Scenario = $case
            Gap_2017 = $gap2017
            Gap_2019 = [math]::Round($b[0].Gap_USD_m,3)
        }
    })

    $dir = Join-Path $Root 'results'
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    $out = Join-Path $dir '11_metals_ranking_reversal_2017_2019.csv'
    $table | Export-Csv -LiteralPath $out -NoTypeInformation -Encoding UTF8

    Write-Host 'Observed losses for a $100m vehicle-output decline (USD millions)'
    $table | Where-Object Scenario -eq 'Both from fabricated metals' |
        Select-Object Year,
            @{n='Fab_orders';e={[math]::Round($_.Fab_orders_lost_USD_m,3)}},
            @{n='Mach_orders';e={[math]::Round($_.Mach_orders_lost_USD_m,3)}},
            @{n='Fab_metals';e={[math]::Round($_.Fab_metals_loss_USD_m,3)}},
            @{n='Mach_metals';e={[math]::Round($_.Mach_metals_loss_USD_m,3)}} |
        Format-Table -AutoSize

    Write-Host 'Fabricated-minus-machinery metals exposure (USD millions)'
    $comparison | Format-Table -AutoSize
    Write-Host "All four 2017 controls passed. Saved to $out"


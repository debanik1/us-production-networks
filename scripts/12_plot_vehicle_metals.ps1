
    param([string]$Root = 'H:\My Drive\Quant Finance Projects\us-production-networks')
    $ErrorActionPreference = 'Stop'
    $culture = [cultureinfo]::InvariantCulture

    function Number($value, $format) {
        return ([decimal]$value).ToString($format, $culture)
    }

    # Use the observed coefficients for each industry in each year.
    $csv = Join-Path $Root 'results\11_metals_ranking_reversal_2017_2019.csv'
    $observed = @(Import-Csv -LiteralPath $csv |
        Where-Object Scenario -eq 'Both from fabricated metals' |
        Sort-Object Year)

    if (($observed.Year -join ',') -ne '2017,2019') {
        throw 'Expected one observed row per year.'
    }

    # Each panel has its own labeled scale. Both years share that panel's scale.
    $panels = @(
        @{
            X = 30
            Title = 'Orders lost by each industry'
            Fab = 'Fab_orders_lost_USD_m'
            Mach = 'Mach_orders_lost_USD_m'
            Max = 6
            Tick = 2
        },
        @{
            X = 500
            Title = 'Primary-metals purchases lost upstream'
            Fab = 'Fab_metals_loss_USD_m'
            Mach = 'Mach_metals_loss_USD_m'
            Max = 0.75
            Tick = 0.25
        }
    )

    $svg = New-Object 'System.Collections.Generic.List[string]'
    $svg.Add('<svg xmlns="http://www.w3.org/2000/svg" width="960" height="420" viewBox="0 0 960 420" role="img" aria-labelledby="title desc">')
    $svg.Add('<title id="title">Vehicle output decline: orders and upstream metals exposure</title>')
    $svg.Add('<desc id="desc">Modeled losses through fabricated metal products and machinery. Values in millions of dollars for a 100 million dollar decline in US vehicle output. The two panels have separate scales.</desc>')
    $svg.Add('<rect width="960" height="420" fill="white"/><g font-family="Segoe UI,Arial,sans-serif" fill="#203044">')
    $svg.Add('<text x="30" y="39" font-size="25" font-weight="bold">How a vehicle output decline reaches primary metals</text>')
    $svg.Add('<text x="30" y="67" font-size="15">$100 million decline in US vehicle output | Modeled losses, USD millions</text>')
    $svg.Add('<rect x="30" y="86" width="16" height="12" fill="#08796E"/><text x="53" y="98" font-size="14">Fabricated metal products</text>')
    $svg.Add('<rect x="244" y="86" width="16" height="12" fill="#535B99"/><text x="267" y="98" font-size="14">Machinery</text>')

    foreach ($panel in $panels) {
        $x = $panel.X
        $start = $x + 50
        $width = 300
        $svg.Add("<text x='$x' y='137' font-size='17' font-weight='bold'>$($panel.Title)</text>")

        for ($tick = 0; $tick -le $panel.Max; $tick += $panel.Tick) {
            $tx = Number ($start + $width * $tick / $panel.Max) '0.##'
            $label = Number $tick '0.##'
            $svg.Add("<line x1='$tx' y1='152' x2='$tx' y2='313' stroke='#DFE5E9'/>")
            $svg.Add("<text x='$tx' y='333' font-size='13' text-anchor='middle'>$label</text>")
        }

        for ($i = 0; $i -lt $observed.Count; $i++) {
            $record = $observed[$i]
            $y = 173 + 82 * $i
            $svg.Add("<text x='$x' y='$($y+18)' font-size='15'>$($record.Year)</text>")

            foreach ($series in 'Fab','Mach') {
                $field = $panel[$series]
                $amount = [decimal]::Parse($record.$field, $culture)
                if ($amount -lt 0 -or $amount -gt $panel.Max) {
                    throw "Check axis range for $field."
                }

                $barY = $y
                $color = '#08796E'
                if ($series -eq 'Mach') {
                    $barY += 24
                    $color = '#535B99'
                }

                $length = $width * $amount / [decimal]$panel.Max
                $barWidth = Number $length '0.##'
                $labelX = Number ($start + $length + 6) '0.##'
                $value = Number $amount '0.000'
                $svg.Add("<rect x='$start' y='$barY' width='$barWidth' height='17' fill='$color'/>")
                $svg.Add("<text x='$labelX' y='$($barY+14)' font-size='13'>$value</text>")
            }
        }
    }

    $svg.Add('<text x="30" y="369" font-size="13">Each panel uses its own scale. Bars show loss magnitudes. Upstream exposure covers the two selected indirect paths.</text>')
    $svg.Add('<text x="30" y="394" font-size="13">Source: US Bureau of Economic Analysis supply and use tables, 2017 and 2019. Calculations from Step 11.</text>')
    $svg.Add('</g></svg>')

    $folder = Join-Path $Root 'figures'
    New-Item -ItemType Directory -Force -Path $folder | Out-Null
    $out = Join-Path $folder '12_vehicle_metals_ranking_reversal.svg'
    $content = $svg -join [Environment]::NewLine
    [void]([xml]$content)
    [IO.File]::WriteAllText($out, $content, [Text.UTF8Encoding]::new($false))
    Write-Host "Saved figure to $out"


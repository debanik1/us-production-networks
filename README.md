# How a U.S. vehicle-output shock reaches primary metals

Which supplier transmits more of a vehicle-output shock to primary metals: machinery or fabricated metal products?

In 2017 and 2019, a modeled $100 million decline in U.S. vehicle output reduced machinery orders more than fabricated-metal orders. Yet the fabricated-metal path produced more than twice the decline in primary-metals purchases.

![Order losses and upstream metals exposure](figures/12_vehicle_metals_ranking_reversal.svg)

## Results

Modeled declines in millions of U.S. dollars, shown as positive magnitudes.

| Year | Fabricated-metal orders | Machinery orders | Metals via fabricated metals | Metals via machinery |
|---|---:|---:|---:|---:|
| 2017 | 4.813 | 5.345 | 0.661 | 0.299 |
| 2019 | 4.928 | 5.883 | 0.676 | 0.311 |

## Model

This is a static, two-stage, Leontief-style production-network model. For each selected intermediary, the modeled upstream metals loss is the product of three quantities:

1. Vehicle manufacturers' lost orders, calculated from purchases per dollar of vehicle output.
2. Domestic output per order dollar, approximated by the intermediary industry's production of that commodity at basic prices divided by national supply at purchaser prices.
3. Primary-metals purchases per dollar of the intermediary industry's gross output.

Holding order losses fixed and swapping coefficients one at a time explains the reversal. In both years, either the domestic production share or metals intensity alone was sufficient. Metals intensity produced the larger reversal.

The calculation traces two selected paths under fixed input proportions. The national sourcing mix approximates how vehicle manufacturers source components. Metals purchases include domestic and imported products.

## Reproduce the figure

Run in Windows PowerShell 5.1 from the repository root. The hash identifies the BEA archive used for these results.

~~~powershell
New-Item -ItemType Directory -Force -Path .\data\raw | Out-Null
$zip = '.\data\raw\SUPPLY-USE.zip'
if (-not (Test-Path -LiteralPath $zip)) {
    Invoke-WebRequest -UseBasicParsing -Uri 'https://apps.bea.gov/industry/release/zip/SUPPLY-USE.zip' -OutFile $zip
}
if ((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash -ne '3F16466E11EEF0ED562D3663907F4A4A65856C134AA9F8BAF7DA6460BD11987D') {
    throw 'Archive hash differs from the release used in this study.'
}
& .\scripts\11_metals_ranking_reversal.ps1 -Root (Get-Location).Path
& .\scripts\12_plot_vehicle_metals.ps1 -Root (Get-Location).Path
~~~

[Analysis script](scripts/11_metals_ranking_reversal.ps1) | [Results CSV](results/11_metals_ranking_reversal_2017_2019.csv) | [Figure script](scripts/12_plot_vehicle_metals.ps1)

[Data source: U.S. Bureau of Economic Analysis](https://www.bea.gov/industry/input-output-accounts-data)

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

## How much exposure do the five largest inputs capture?

For the same $100 million vehicle-output decline, suppose an analyst can monitor five input commodities. Selecting the five largest by vehicle-industry spending captured more than 97.5% of modeled second-round primary-metals losses in each year. Selecting the five with the largest modeled metals losses gained less than one percentage point.

| Year | Matched paths | Vehicle input spending covered | Metals loss captured by spending top five | Metals loss captured by metals top five | Gain (percentage points) |
|---|---:|---:|---:|---:|---:|
| 2017 | 38 | 97.35% | 97.59% | 98.45% | 0.87 |
| 2019 | 39 | 96.59% | 97.69% | 98.41% | 0.72 |

The same commodity changed the list in both years. Electrical equipment, appliances, and components ranked tenth by spending and fifth by upstream metals loss. It displaced plastics and rubber products, which ranked fifth by spending and sixth by metals loss.

Spending coverage uses BEA's total intermediate purchases as its denominator. Both loss shares use total modeled second-round metals losses across matched paths, including the path through vehicle parts. Exposure on unmatched paths remains unknown. Gains are calculated before rounding the displayed shares.

The reported commodity purchases summed to the BEA total of $438,047 million in 2017. In 2019 they summed to $488,462 million against a published total of $488,464 million. The analysis records the $2 million difference separately.

## Model

This is a static, two-stage, Leontief-style production-network model. For each selected intermediary, the modeled upstream metals loss is the product of three quantities:

1. Vehicle manufacturers' lost orders, calculated from purchases per dollar of vehicle output.
2. Domestic output per order dollar, approximated by the intermediary industry's production of that commodity at basic prices divided by national supply at purchaser prices.
3. Primary-metals purchases per dollar of the intermediary industry's gross output.

Holding order losses fixed and swapping coefficients one at a time explains the reversal. In both years, either the domestic production share or metals intensity alone was sufficient. Metals intensity produced the larger reversal.

The machinery comparison traces two selected paths under fixed input proportions. The five-input comparison applies the same calculation to each positive-spending commodity with a usable same-code domestic industry path. The national sourcing mix approximates how vehicle manufacturers source components. Metals purchases include domestic and imported products.

## Reproduce the figure and tables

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
& .\scripts\18_top_five_capture_2017_2019.ps1 -Root (Get-Location).Path
~~~

[Analysis script](scripts/11_metals_ranking_reversal.ps1) | [Results CSV](results/11_metals_ranking_reversal_2017_2019.csv) | [Figure script](scripts/12_plot_vehicle_metals.ps1)

The final command writes the full two-year summary and commodity-level rankings to `results/`. [Top-five analysis script](scripts/18_top_five_capture_2017_2019.ps1) | [Two-year summary CSV](results/18_top_five_capture_2017_2019.csv) | [Supplier rankings CSV](results/18_vehicle_supplier_paths_2017_2019.csv)

[Data source: U.S. Bureau of Economic Analysis](https://www.bea.gov/industry/input-output-accounts-data)

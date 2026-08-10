$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

function Assert-Equal {
  param($Actual, $Expected, [string]$Message)
  if ($Actual -ne $Expected) {
    throw "$Message. Expected=[$Expected], Actual=[$Actual]"
  }
}

function Assert-Close {
  param([double]$Actual, [double]$Expected, [double]$Tolerance, [string]$Message)
  if ([Math]::Abs($Actual - $Expected) -gt $Tolerance) {
    throw "$Message. Expected=[$Expected], Actual=[$Actual]"
  }
}

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$mainPath = Join-Path $root "outputs/data/14_dashboard_main.json"
$drillPath = Join-Path $root "outputs/data/15_purchase_drilldown.json"
$htmlPath = Join-Path $root "outputs/dashboard/index.html"
$dataJsPath = Join-Path $root "outputs/dashboard/dashboard-data.js"
$appSourcePath = Join-Path $root "src/web/app.js"

if (-not (Test-Path -LiteralPath $mainPath)) { throw "main output is missing" }
if (-not (Test-Path -LiteralPath $drillPath)) { throw "drilldown output is missing" }
if (-not (Test-Path -LiteralPath $htmlPath)) { throw "dashboard html is missing" }
if (-not (Test-Path -LiteralPath $dataJsPath)) { throw "dashboard data js is missing" }

$main = Get-Content -LiteralPath $mainPath -Raw -Encoding UTF8 | ConvertFrom-Json
$drill = Get-Content -LiteralPath $drillPath -Raw -Encoding UTF8 | ConvertFrom-Json

$crUs = $main | Where-Object { $_.sku -eq "CR8088EZ56" -and $_.country -eq "US" } | Select-Object -First 1
$crEu = $main | Where-Object { $_.sku -eq "CR8088EZ56" -and $_.country -eq "EU" } | Select-Object -First 1
$sebUs = $main | Where-Object { $_.sku -eq "SEB8008BL295" -and $_.country -eq "US" } | Select-Object -First 1

if (-not $crUs) { throw "CR8088EZ56 US row is missing" }
if (-not $crEu) { throw "CR8088EZ56 EU row is missing" }
if (-not $sebUs) { throw "SEB8008BL295 US row is missing" }

Assert-Close $crUs.base_monthly_sales 68.0667 0.0001 "CR8088EZ56 US base monthly sales"
Assert-Close $crUs.target_coef_sum 6.7737 0.0001 "CR8088EZ56 US target coefficient sum"
Assert-Close $crUs.future_4m_sales 461.0648 0.0001 "CR8088EZ56 US future sales"
Assert-Close $crUs.allocated_supplier_inventory 68 0.0001 "CR8088EZ56 US allocated supplier"
Assert-Close $crUs.allocated_foshan_inventory 97 0.0001 "CR8088EZ56 US allocated foshan"
Assert-Close $crUs.unproduced_order_qty 23 0.0001 "CR8088EZ56 US unproduced"
Assert-Close $crUs.suggested_cancel_qty 0 0.0001 "CR8088EZ56 US suggested cancel"

Assert-Close $crEu.allocated_supplier_inventory 4 0.0001 "CR8088EZ56 EU supplier allocation"
Assert-Close $crEu.allocated_foshan_inventory 0 0.0001 "CR8088EZ56 EU foshan allocation"

Assert-Close $sebUs.base_monthly_sales 20.6 0.0001 "SEB8008BL295 US base monthly sales"
Assert-Close $sebUs.future_4m_sales 139.5387 0.0001 "SEB8008BL295 US future sales"
Assert-Close $sebUs.allocated_supplier_inventory 284 0.0001 "SEB8008BL295 US allocated supplier"
Assert-Close $sebUs.allocated_foshan_inventory 1 0.0001 "SEB8008BL295 US allocated foshan"
Assert-Close $sebUs.unproduced_order_qty 0 0.0001 "SEB8008BL295 US unproduced"
if ([string]$sebUs.risk_type -eq "") { throw "SEB8008BL295 risk type is empty" }

$crDrill = @($drill | Where-Object { $_.platform_sku -eq "CR8088EZ56" })
$sebDrill = @($drill | Where-Object { $_.platform_sku -eq "SEB8008BL295" })
Assert-Equal $crDrill.Count 4 "CR8088EZ56 drilldown row count"
Assert-Equal $sebDrill.Count 8 "SEB8008BL295 drilldown row count"
Assert-Close (($crDrill | Measure-Object unproduced_qty -Sum).Sum) 23 0.0001 "CR8088EZ56 drilldown unproduced"
Assert-Close (($sebDrill | Measure-Object supplier_stock -Sum).Sum) 284 0.0001 "SEB8008BL295 drilldown supplier stock"

$html = Get-Content -LiteralPath $htmlPath -Raw -Encoding UTF8
if ($html -match "xlsx") {
  throw "dashboard html must not read source excel names"
}

$appSource = Get-Content -LiteralPath $appSourcePath -Raw -Encoding UTF8
$mainColumnsMatch = [regex]::Match($appSource, 'const mainColumns = \[(.*?)\];', [System.Text.RegularExpressions.RegexOptions]::Singleline)
if (-not $mainColumnsMatch.Success) { throw "mainColumns declaration is missing" }
$mainColumns = [regex]::Matches($mainColumnsMatch.Groups[1].Value, '"([^"]+)"') | ForEach-Object { $_.Groups[1].Value }
$expectedMainColumns = @(
  "country", "sku", "risk_type", "recommended_action",
  "suggested_cancel_qty", "suggested_cancel_amount",
  "current_inventory_months", "inventory_with_unproduced_months",
  "current_pipeline_inventory", "inventory_with_unproduced",
  "future_4m_sales", "overseas_inventory",
  "allocated_foshan_inventory", "allocated_supplier_inventory",
  "sales_30d", "sales_90d_monthly", "base_monthly_sales",
  "target_coef_sum"
)
Assert-Equal (($mainColumns -join "|")) (($expectedMainColumns -join "|")) "main table column order"
foreach ($blockedColumn in @("suppliers", "target_coef_1", "target_coef_2", "target_coef_3", "target_coef_4", "future_4m_avg_sales", "unproduced_order_qty")) {
  if ($mainColumns -contains $blockedColumn) { throw "blocked column appears in mainColumns: $blockedColumn" }
}

$kpiMatch = [regex]::Match($appSource, 'const items = \[(.*?)\];', [System.Text.RegularExpressions.RegexOptions]::Singleline)
if (-not $kpiMatch.Success) { throw "KPI items declaration is missing" }
$kpiBlock = $kpiMatch.Groups[1].Value
$kpiKeys = @()
foreach ($key in @("abnormal_sku_count", "actionable_sku_count", "suggested_cancel_amount", "suggested_cancel_qty", "formed_risk_count", "potential_risk_count")) {
  if ($kpiBlock -notmatch $key) { throw "KPI key is missing: $key" }
  $kpiKeys += $key
}
$actualKpiOrder = [regex]::Matches($kpiBlock, 's\.([a-z_]+)') | ForEach-Object { $_.Groups[1].Value }
$expectedKpiOrder = @("abnormal_sku_count", "actionable_sku_count", "suggested_cancel_amount", "suggested_cancel_qty", "formed_risk_count", "potential_risk_count")
Assert-Equal (($actualKpiOrder -join "|")) (($expectedKpiOrder -join "|")) "KPI display order"

Write-Output "All tests passed"

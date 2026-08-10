param(
  [string]$ConfigPath = "config/input_files.json"
)

$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-JsonFile {
  param([string]$Path)
  Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
}

function Resolve-ProjectPath {
  param([string]$Path)
  if ([System.IO.Path]::IsPathRooted($Path)) { return $Path }
  return (Join-Path (Get-Location) $Path)
}

function Copy-InputFile {
  param([string]$Path, [string]$CacheDir)
  New-Item -ItemType Directory -Force -Path $CacheDir | Out-Null
  $source = Resolve-ProjectPath $Path
  $target = Join-Path $CacheDir ([System.IO.Path]::GetFileName($source))
  Copy-Item -LiteralPath $source -Destination $target -Force
  return $target
}

function Get-ColIndex {
  param([string]$CellRef)
  $letters = ([regex]::Match($CellRef, "^[A-Z]+")).Value
  $n = 0
  foreach ($ch in $letters.ToCharArray()) {
    $n = $n * 26 + ([int][char]$ch - [int][char]'A' + 1)
  }
  return $n
}

function Get-ZipEntryText {
  param($Zip, [string]$Name)
  $entry = $Zip.GetEntry($Name)
  if (-not $entry) { return $null }
  $stream = $entry.Open()
  $reader = [System.IO.StreamReader]::new($stream)
  try { return $reader.ReadToEnd() } finally { $reader.Dispose(); $stream.Dispose() }
}

function Get-CellValue {
  param($Row, [int]$Index)
  $name = "c$Index"
  if ($Row.PSObject.Properties.Name -contains $name) { return $Row.$name }
  return $null
}

function To-Number {
  param($Value)
  if ($null -eq $Value -or [string]$Value -eq "") { return 0.0 }
  return [double]$Value
}

function Sum-Field {
  param($Rows, [string]$Property)
  $items = @($Rows)
  if ($items.Count -eq 0) { return 0.0 }
  try {
    $measure = $items | Measure-Object $Property -Sum
    if ($null -ne $measure -and $null -ne $measure.Sum) { return [double]$measure.Sum }
  }
  catch {
    return 0.0
  }
  return 0.0
}

function Round-Value {
  param($Value, [int]$Digits = 4)
  if ($null -eq $Value) { return $null }
  if ($Value -is [string]) { return $Value }
  return [Math]::Round([double]$Value, $Digits)
}

function Read-XlsxRows {
  param([string]$Path)

  $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
  try {
    $shared = @()
    $sharedText = Get-ZipEntryText $zip "xl/sharedStrings.xml"
    if ($sharedText) {
      [xml]$sharedXml = $sharedText
      foreach ($si in $sharedXml.GetElementsByTagName("si")) { $shared += $si.InnerText }
    }

    [xml]$sheetXml = Get-ZipEntryText $zip "xl/worksheets/sheet1.xml"
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($row in $sheetXml.worksheet.sheetData.row) {
      $obj = [ordered]@{ row_num = [int]$row.r }
      foreach ($cell in $row.c) {
        $idx = Get-ColIndex $cell.r
        $value = ""
        $valueNode = $cell.SelectSingleNode("*[local-name()='v']")
        if ($valueNode) { $value = [string]$valueNode.InnerText }
        $cellType = $cell.GetAttribute("t")
        if ($cellType -eq "s" -and $value -ne "") { $value = $shared[[int]$value] }
        elseif ($cellType -eq "inlineStr") { $value = $cell.InnerText }
        $obj["c$idx"] = $value
      }
      $rows.Add([pscustomobject]$obj)
    }
    return $rows
  }
  finally {
    $zip.Dispose()
  }
}

function Add-Issue {
  param(
    [System.Collections.Generic.List[object]]$Issues,
    [string]$Type,
    [string]$Source,
    [int]$Row,
    [string]$Key,
    [string]$Message
  )
  $Issues.Add([pscustomobject]@{
    type = $Type
    source = $Source
    source_row = $Row
    key = $Key
    message = $Message
  })
}

function Export-Data {
  param($Rows, [string]$CsvPath, [string]$JsonPath)
  $items = @()
  foreach ($row in $Rows) { $items += $row }
  $items | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8
  if ($items.Count -eq 0) {
    "[]" | Set-Content -LiteralPath $JsonPath -Encoding UTF8
  }
  elseif ($items.Count -eq 1) {
    ("[" + ($items[0] | ConvertTo-Json -Depth 12) + "]") | Set-Content -LiteralPath $JsonPath -Encoding UTF8
  }
  else {
    $items | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $JsonPath -Encoding UTF8
  }
}

function Get-PreviousMonth {
  param([string]$Month)
  $date = [datetime]::ParseExact($Month + "01", "yyyyMMdd", $null)
  return $date.AddMonths(-1).ToString("yyyyMM")
}

function Get-FutureMonths {
  param([string]$Month, [int]$Count)
  $date = [datetime]::ParseExact($Month + "01", "yyyyMMdd", $null)
  $months = @()
  for ($i = 0; $i -lt $Count; $i++) { $months += $date.AddMonths($i).ToString("yyyyMM") }
  return $months
}

function Join-Key {
  param([string]$A, [string]$B)
  return ($A + "||" + $B)
}

$input = Read-JsonFile $ConfigPath
$columns = Read-JsonFile "config/source_columns.json"
$rules = Read-JsonFile "config/business_rules.json"
$schema = Read-JsonFile "config/report_schema.json"

$outputDir = Resolve-ProjectPath $input.output_dir
$dashboardDir = Resolve-ProjectPath $input.dashboard_dir
$cacheDir = Resolve-ProjectPath "work/input_cache"
New-Item -ItemType Directory -Force -Path $outputDir, $dashboardDir, $cacheDir | Out-Null

$issues = New-Object System.Collections.Generic.List[object]

$skuMappingPath = Copy-InputFile $input.sku_mapping $cacheDir
$salesPath = Copy-InputFile $input.sales $cacheDir
$inventoryPath = Copy-InputFile $input.inventory $cacheDir
$supplierPath = Copy-InputFile $input.supplier $cacheDir
$targetPath = Copy-InputFile $input.target $cacheDir

$mapRows = Read-XlsxRows $skuMappingPath
$skuMap = @{}
foreach ($row in $mapRows | Where-Object { $_.row_num -ge $columns.sku_mapping.data_start_row }) {
  $platform = [string](Get-CellValue $row $columns.sku_mapping.platform_sku)
  $restored = [string](Get-CellValue $row $columns.sku_mapping.restored_sku)
  if ($platform -ne "") { $skuMap[$platform] = $restored }
}

$salesRows = Read-XlsxRows $salesPath
$inventoryRows = Read-XlsxRows $inventoryPath
$supplierRows = Read-XlsxRows $supplierPath
$targetRows = Read-XlsxRows $targetPath

$salesDetail = New-Object System.Collections.Generic.List[object]
foreach ($row in $salesRows | Where-Object { $_.row_num -ge $columns.sales.data_start_row }) {
  $country = [string](Get-CellValue $row $columns.sales.country)
  if ($rules.excluded_sales_countries -contains $country) { continue }
  $platform = [string](Get-CellValue $row $columns.sales.platform_sku)
  if (-not $skuMap.ContainsKey($platform)) {
    Add-Issue $issues "sku_mapping_missing" "sales" $row.row_num $platform "sales sku was not found in mapping"
    continue
  }
  $salesDetail.Add([pscustomobject]@{
    source_row = $row.row_num
    country = $country
    platform_sku = $platform
    sku = $skuMap[$platform]
    sales_30d = To-Number (Get-CellValue $row $columns.sales.sales_30d)
    sales_90d = To-Number (Get-CellValue $row $columns.sales.sales_90d)
  })
}

$salesAgg = @($salesDetail |
  Group-Object country, sku |
  ForEach-Object {
    $sales30 = ($_.Group | Measure-Object sales_30d -Sum).Sum
    $sales90 = ($_.Group | Measure-Object sales_90d -Sum).Sum
    $sales90Monthly = $sales90 / 3
    $baseSales = $sales30 * $rules.base_sales_weights.sales_30d + $sales90Monthly * $rules.base_sales_weights.sales_90d_monthly
    [pscustomobject]@{
      country = $_.Group[0].country
      sku = $_.Group[0].sku
      sales_30d = $sales30
      sales_90d = $sales90
      sales_90d_monthly = $sales90Monthly
      base_monthly_sales = $baseSales
    }
  })

$inventoryDetail = New-Object System.Collections.Generic.List[object]
foreach ($row in $inventoryRows | Where-Object { $_.row_num -ge $columns.inventory.data_start_row }) {
  $country = [string](Get-CellValue $row $columns.inventory.country)
  $inventoryType = [string](Get-CellValue $row $columns.inventory.inventory_type)
  if ($rules.excluded_inventory_countries -contains $country) { continue }
  if ($rules.excluded_inventory_types -contains $inventoryType) { continue }
  $platform = [string](Get-CellValue $row $columns.inventory.platform_sku)
  if (-not $skuMap.ContainsKey($platform)) {
    Add-Issue $issues "sku_mapping_missing" "inventory" $row.row_num $platform "inventory sku was not found in mapping"
    continue
  }
  $inside = To-Number (Get-CellValue $row $columns.inventory.stock_inside)
  $mPending = To-Number (Get-CellValue $row $columns.inventory.m_pending)
  $aPending = To-Number (Get-CellValue $row $columns.inventory.a_pending)
  $kPending = To-Number (Get-CellValue $row $columns.inventory.k_pending)
  $available = $inside - $mPending - $aPending - $kPending
  $inventoryClass = "other"
  if ($rules.overseas_inventory_types -contains $inventoryType) { $inventoryClass = "overseas" }
  elseif ($rules.foshan_inventory_types -contains $inventoryType) { $inventoryClass = "foshan" }
  $inventoryDetail.Add([pscustomobject]@{
    source_row = $row.row_num
    country = $country
    inventory_type = $inventoryType
    inventory_class = $inventoryClass
    platform_sku = $platform
    sku = $skuMap[$platform]
    stock_inside = $inside
    m_pending = $mPending
    a_pending = $aPending
    k_pending = $kPending
    available_inventory = $available
  })
}

$inventoryAgg = @($inventoryDetail |
  Group-Object country, sku, inventory_class |
  ForEach-Object {
    [pscustomobject]@{
      country = $_.Group[0].country
      sku = $_.Group[0].sku
      inventory_class = $_.Group[0].inventory_class
      available_inventory = ($_.Group | Measure-Object available_inventory -Sum).Sum
    }
  })

foreach ($row in $inventoryAgg) {
  if ($row.available_inventory -lt 0) {
    Add-Issue $issues "negative_available_inventory_after_aggregation" "inventory" 0 "$($row.country)|$($row.sku)|$($row.inventory_class)" "aggregated available inventory is below zero"
  }
}

$supplierDetail = New-Object System.Collections.Generic.List[object]
foreach ($row in $supplierRows | Where-Object { $_.row_num -ge $columns.supplier.data_start_row }) {
  $sku = [string](Get-CellValue $row $columns.supplier.platform_sku)
  if ($sku -eq "") { continue }
  $purchaseQty = To-Number (Get-CellValue $row $columns.supplier.purchase_qty)
  $qualifiedQty = To-Number (Get-CellValue $row $columns.supplier.qualified_qty)
  if ($qualifiedQty -gt $purchaseQty) {
    Add-Issue $issues "supplier_qty_invalid" "supplier" $row.row_num $sku "qualified qty is greater than purchase qty"
  }
  $unproducedQty = [Math]::Max(0, $purchaseQty - $qualifiedQty)
  $price = To-Number (Get-CellValue $row $columns.supplier.price_tax_included)
  $unreturnedQty = To-Number (Get-CellValue $row $columns.supplier.unreturned_qty)
  $supplierStock = To-Number (Get-CellValue $row $columns.supplier.supplier_stock)
  $supplierDetail.Add([pscustomobject]@{
    source_row = $row.row_num
    supplier = [string](Get-CellValue $row $columns.supplier.supplier)
    purchase_order = [string](Get-CellValue $row $columns.supplier.purchase_order)
    platform_sku = $sku
    warehouse_sku = [string](Get-CellValue $row $columns.supplier.warehouse_sku)
    unreturned_qty = $unreturnedQty
    qualified_qty = $qualifiedQty
    unproduced_qty = $unproducedQty
    purchase_price = $price
    unreturned_amount = $unreturnedQty * $price
    unproduced_amount = $unproducedQty * $price
    order_created_at = [string](Get-CellValue $row $columns.supplier.created_at)
    supplier_stock = $supplierStock
  })
}

$supplierAgg = @($supplierDetail |
  Group-Object platform_sku |
  ForEach-Object {
    $unreturned = ($_.Group | Measure-Object unreturned_qty -Sum).Sum
    $unreturnedAmount = ($_.Group | Measure-Object unreturned_amount -Sum).Sum
    [pscustomobject]@{
      sku = $_.Group[0].platform_sku
      suppliers = (($_.Group | Select-Object -ExpandProperty supplier -Unique) -join "; ")
      unreturned_qty = $unreturned
      qualified_qty = ($_.Group | Measure-Object qualified_qty -Sum).Sum
      unproduced_qty = ($_.Group | Measure-Object unproduced_qty -Sum).Sum
      supplier_stock = ($_.Group | Measure-Object supplier_stock -Sum).Sum
      unreturned_amount = $unreturnedAmount
      unproduced_amount = ($_.Group | Measure-Object unproduced_amount -Sum).Sum
      average_price = if ($unreturned -gt 0) { $unreturnedAmount / $unreturned } else { ($_.Group | Measure-Object purchase_price -Average).Average }
    }
  })

$targetDict = @{}
foreach ($row in $targetRows | Where-Object { $_.row_num -ge $columns.target.data_start_row }) {
  $country = [string](Get-CellValue $row $columns.target.country)
  $month = [string](Get-CellValue $row $columns.target.month)
  if ($country -ne "" -and $month -ne "") {
    $targetDict[(Join-Key $country $month)] = To-Number (Get-CellValue $row $columns.target.target_amount)
  }
}

function Get-TargetAmount {
  param([string]$Country, [string]$Month)
  $key = Join-Key $Country $Month
  if ($targetDict.ContainsKey($key)) {
    return [pscustomobject]@{ amount = $targetDict[$key]; source = "target_file"; need_review = $false }
  }
  if ($Month.StartsWith("2027")) {
    $decKey = Join-Key $Country "202612"
    if ($targetDict.ContainsKey($decKey)) {
      return [pscustomobject]@{ amount = $targetDict[$decKey]; source = "target_202612_carry"; need_review = $true }
    }
  }
  Add-Issue $issues "target_missing" "target" 0 "$Country|$Month" "country month target was not found"
  return $null
}

$currentMonth = [string]$input.current_month
$baseMonth = Get-PreviousMonth $currentMonth
$futureMonths = Get-FutureMonths $currentMonth ([int]$rules.coverage_months)

$metricsBase = New-Object System.Collections.Generic.List[object]
foreach ($sales in $salesAgg) {
  $baseTarget = Get-TargetAmount $sales.country $baseMonth
  if ($null -eq $baseTarget -or $baseTarget.amount -eq 0) {
    Add-Issue $issues "target_base_invalid" "target" 0 "$($sales.country)|$baseMonth" "base target is missing or zero"
    continue
  }
  $coefs = @()
  $futureSales = 0.0
  $source = "target_file"
  $needReview = $false
  foreach ($month in $futureMonths) {
    $target = Get-TargetAmount $sales.country $month
    if ($null -eq $target) { continue }
    $coef = $target.amount / $baseTarget.amount
    $coefs += $coef
    $futureSales += $sales.base_monthly_sales * $coef
    if ($target.need_review) { $needReview = $true; $source = $target.source }
  }
  if ($coefs.Count -ne [int]$rules.coverage_months) { continue }
  $metricsBase.Add([pscustomobject]@{
    country = $sales.country
    sku = $sales.sku
    sales_30d = $sales.sales_30d
    sales_90d = $sales.sales_90d
    sales_90d_monthly = $sales.sales_90d_monthly
    base_monthly_sales = $sales.base_monthly_sales
    base_month = $baseMonth
    future_months = ($futureMonths -join ",")
    target_coef_1 = $coefs[0]
    target_coef_2 = $coefs[1]
    target_coef_3 = $coefs[2]
    target_coef_4 = $coefs[3]
    target_coef_sum = ($coefs | Measure-Object -Sum).Sum
    future_4m_sales = $futureSales
    future_4m_avg_sales = $futureSales / [int]$rules.coverage_months
    target_source = $source
    target_need_review = $needReview
  })
}

$skuSet = New-Object System.Collections.Generic.HashSet[string]
foreach ($r in $metricsBase) { [void]$skuSet.Add($r.sku) }
foreach ($r in $inventoryAgg) { [void]$skuSet.Add($r.sku) }
foreach ($r in $supplierAgg) { [void]$skuSet.Add($r.sku) }

$allocationDetail = New-Object System.Collections.Generic.List[object]
$mainRows = New-Object System.Collections.Generic.List[object]

foreach ($sku in $skuSet) {
  $skuMetrics = @($metricsBase | Where-Object { $_.sku -eq $sku })
  if ($skuMetrics.Count -eq 0) { continue }
  $skuInventory = @($inventoryAgg | Where-Object { $_.sku -eq $sku })
  $skuSupplier = $supplierAgg | Where-Object { $_.sku -eq $sku } | Select-Object -First 1
  $supplierRemaining = if ($skuSupplier) { [double]$skuSupplier.supplier_stock } else { 0.0 }
  $foshanRemaining = Sum-Field ($skuInventory | Where-Object { $_.inventory_class -eq "foshan" }) "available_inventory"

  $alloc = @{}
  foreach ($m in $skuMetrics) { $alloc[$m.country] = [pscustomobject]@{ supplier = 0.0; foshan = 0.0 } }

  foreach ($m in @($skuMetrics | Where-Object { $_.country -ne $rules.us_country })) {
    $overseas = Sum-Field ($skuInventory | Where-Object { $_.country -eq $m.country -and $_.inventory_class -eq "overseas" }) "available_inventory"
    $need = [Math]::Max(0, $m.future_4m_sales - $overseas)
    $fromSupplier = [Math]::Min($supplierRemaining, $need)
    $supplierRemaining -= $fromSupplier
    $need -= $fromSupplier
    $fromFoshan = [Math]::Min($foshanRemaining, $need)
    $foshanRemaining -= $fromFoshan
    $need -= $fromFoshan
    $alloc[$m.country].supplier = $fromSupplier
    $alloc[$m.country].foshan = $fromFoshan
    $allocationDetail.Add([pscustomobject]@{
      sku = $sku
      country = $m.country
      non_us_need = [Math]::Max(0, $m.future_4m_sales - $overseas)
      allocated_supplier_stock = $fromSupplier
      allocated_foshan_stock = $fromFoshan
      unmet_need = $need
    })
  }

  if ($alloc.ContainsKey($rules.us_country)) {
    $alloc[$rules.us_country].supplier += $supplierRemaining
    $alloc[$rules.us_country].foshan += $foshanRemaining
    $allocationDetail.Add([pscustomobject]@{
      sku = $sku
      country = $rules.us_country
      non_us_need = 0
      allocated_supplier_stock = $supplierRemaining
      allocated_foshan_stock = $foshanRemaining
      unmet_need = 0
    })
  }

  foreach ($m in $skuMetrics) {
    $overseas = Sum-Field ($skuInventory | Where-Object { $_.country -eq $m.country -and $_.inventory_class -eq "overseas" }) "available_inventory"
    $allocatedSupplier = $alloc[$m.country].supplier
    $allocatedFoshan = $alloc[$m.country].foshan
    $currentStock = $overseas + $allocatedSupplier + $allocatedFoshan
    $unproduced = if ($m.country -eq $rules.us_country -and $skuSupplier) { [double]$skuSupplier.unproduced_qty } else { 0.0 }
    $stockWithOrders = $currentStock + $unproduced
    $avgSales = [double]$m.future_4m_avg_sales
    $currentMonths = if ($avgSales -eq 0 -and $currentStock -gt 0) { "INF" } elseif ($avgSales -eq 0) { "" } else { $currentStock / $avgSales }
    $withOrdersMonths = if ($avgSales -eq 0 -and $stockWithOrders -gt 0) { "INF" } elseif ($avgSales -eq 0) { "" } else { $stockWithOrders / $avgSales }
    $overTarget = $stockWithOrders - $m.future_4m_sales
    $cancelQty = [Math]::Min($unproduced, [Math]::Max(0, $overTarget))
    $unitPrice = if ($skuSupplier) { [double]$skuSupplier.average_price } else { 0.0 }

    $currentOver = (($currentMonths -is [string]) -and $currentMonths -eq "INF") -or (($currentMonths -isnot [string]) -and $currentMonths -gt $rules.risk_month_threshold)
    $withOrdersOver = (($withOrdersMonths -is [string]) -and $withOrdersMonths -eq "INF") -or (($withOrdersMonths -isnot [string]) -and $withOrdersMonths -gt $rules.risk_month_threshold)
    $riskType = $rules.risk_types.observe
    $action = $rules.recommend_actions.observe
    if ($avgSales -eq 0 -and $stockWithOrders -gt 0) {
      $riskType = $rules.risk_types.no_sales
      $action = if ($cancelQty -gt 0) { $rules.recommend_actions.cancel_unproduced } else { $rules.recommend_actions.inventory_follow }
    }
    elseif ($currentOver) {
      $riskType = $rules.risk_types.formed
      $action = if ($cancelQty -gt 0) { $rules.recommend_actions.cancel_unproduced } else { $rules.recommend_actions.inventory_follow }
    }
    elseif ($withOrdersOver) {
      $riskType = $rules.risk_types.potential
      $action = if ($cancelQty -gt 0) { $rules.recommend_actions.cancel_unproduced } else { $rules.recommend_actions.pause_order }
    }

    $mainRows.Add([pscustomobject]@{
      country = $m.country
      sku = $sku
      suppliers = if ($skuSupplier) { $skuSupplier.suppliers } else { "" }
      sales_30d = Round-Value $m.sales_30d
      sales_90d_monthly = Round-Value $m.sales_90d_monthly
      base_monthly_sales = Round-Value $m.base_monthly_sales
      target_coef_1 = Round-Value $m.target_coef_1
      target_coef_2 = Round-Value $m.target_coef_2
      target_coef_3 = Round-Value $m.target_coef_3
      target_coef_4 = Round-Value $m.target_coef_4
      target_coef_sum = Round-Value $m.target_coef_sum
      future_4m_sales = Round-Value $m.future_4m_sales
      future_4m_avg_sales = Round-Value $m.future_4m_avg_sales
      overseas_inventory = Round-Value $overseas
      allocated_foshan_inventory = Round-Value $allocatedFoshan
      allocated_supplier_inventory = Round-Value $allocatedSupplier
      current_pipeline_inventory = Round-Value $currentStock
      current_inventory_months = Round-Value $currentMonths
      unproduced_order_qty = Round-Value $unproduced
      inventory_with_unproduced = Round-Value $stockWithOrders
      inventory_with_unproduced_months = Round-Value $withOrdersMonths
      suggested_cancel_qty = Round-Value $cancelQty
      suggested_cancel_amount = Round-Value ($cancelQty * $unitPrice)
      risk_type = $riskType
      recommended_action = $action
      target_source = $m.target_source
      target_need_review = $m.target_need_review
    })
  }
}

$mainRowsArray = @($mainRows | Sort-Object @{ Expression = "suggested_cancel_amount"; Descending = $true }, @{ Expression = "suggested_cancel_qty"; Descending = $true })

$summary = [pscustomobject]@{
  snapshot_date = $input.snapshot_date
  current_month = $currentMonth
  base_month = $baseMonth
  future_months = $futureMonths
  main_row_count = $mainRowsArray.Count
  issue_count = $issues.Count
  abnormal_sku_count = @($mainRowsArray | Where-Object { $_.risk_type -ne $rules.risk_types.observe }).Count
  formed_risk_count = @($mainRowsArray | Where-Object { $_.risk_type -eq $rules.risk_types.formed }).Count
  potential_risk_count = @($mainRowsArray | Where-Object { $_.risk_type -eq $rules.risk_types.potential }).Count
  actionable_sku_count = @($mainRowsArray | Where-Object { $_.suggested_cancel_qty -gt 0 }).Count
  suggested_cancel_qty = ($mainRowsArray | Measure-Object suggested_cancel_qty -Sum).Sum
  suggested_cancel_amount = ($mainRowsArray | Measure-Object suggested_cancel_amount -Sum).Sum
}

Export-Data -Rows $salesDetail -CsvPath (Join-Path $outputDir "03_sales_clean_detail.csv") -JsonPath (Join-Path $outputDir "03_sales_clean_detail.json")
Export-Data -Rows $salesAgg -CsvPath (Join-Path $outputDir "04_sales_agg_country_sku.csv") -JsonPath (Join-Path $outputDir "04_sales_agg_country_sku.json")
Export-Data -Rows $inventoryDetail -CsvPath (Join-Path $outputDir "05_inventory_clean_detail.csv") -JsonPath (Join-Path $outputDir "05_inventory_clean_detail.json")
Export-Data -Rows $inventoryAgg -CsvPath (Join-Path $outputDir "06_inventory_agg_country_sku_type.csv") -JsonPath (Join-Path $outputDir "06_inventory_agg_country_sku_type.json")
Export-Data -Rows $supplierDetail -CsvPath (Join-Path $outputDir "07_supplier_order_detail.csv") -JsonPath (Join-Path $outputDir "07_supplier_order_detail.json")
Export-Data -Rows $supplierAgg -CsvPath (Join-Path $outputDir "08_supplier_agg_sku.csv") -JsonPath (Join-Path $outputDir "08_supplier_agg_sku.json")
Export-Data -Rows $allocationDetail -CsvPath (Join-Path $outputDir "12_shared_inventory_allocation_detail.csv") -JsonPath (Join-Path $outputDir "12_shared_inventory_allocation_detail.json")
Export-Data -Rows $mainRowsArray -CsvPath (Join-Path $outputDir "14_dashboard_main.csv") -JsonPath (Join-Path $outputDir "14_dashboard_main.json")
Export-Data -Rows $supplierDetail -CsvPath (Join-Path $outputDir "15_purchase_drilldown.csv") -JsonPath (Join-Path $outputDir "15_purchase_drilldown.json")
Export-Data -Rows $issues -CsvPath (Join-Path $outputDir "99_exceptions.csv") -JsonPath (Join-Path $outputDir "99_exceptions.json")

$snapshotPath = Join-Path $outputDir ("snapshot_" + $input.snapshot_date + ".json")
$mainRowsArray | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $snapshotPath -Encoding UTF8

$summaryJson = $summary | ConvertTo-Json -Depth 8
$mainJson = Get-Content -LiteralPath (Join-Path $outputDir "14_dashboard_main.json") -Raw -Encoding UTF8
$drilldownJson = Get-Content -LiteralPath (Join-Path $outputDir "15_purchase_drilldown.json") -Raw -Encoding UTF8
$issuesJson = Get-Content -LiteralPath (Join-Path $outputDir "99_exceptions.json") -Raw -Encoding UTF8
$dashboardJson = "{`"summary`":$summaryJson,`"main`":$mainJson,`"drilldown`":$drilldownJson,`"issues`":$issuesJson}"
$dashboardJson | Set-Content -LiteralPath (Join-Path $dashboardDir "dashboard-data.json") -Encoding UTF8
("window.DASHBOARD_DATA = " + $dashboardJson + ";") | Set-Content -LiteralPath (Join-Path $dashboardDir "dashboard-data.js") -Encoding UTF8
Copy-Item -LiteralPath "src/web/index.html" -Destination (Join-Path $dashboardDir "index.html") -Force
Copy-Item -LiteralPath "src/web/styles.css" -Destination (Join-Path $dashboardDir "styles.css") -Force
Copy-Item -LiteralPath "src/web/app.js" -Destination (Join-Path $dashboardDir "app.js") -Force

Write-Output "Build complete"
Write-Output ("Main rows: " + $mainRowsArray.Count)
Write-Output ("Issues: " + $issues.Count)
Write-Output ("Dashboard data: " + (Join-Path $dashboardDir "dashboard-data.json"))
Write-Output ("Dashboard html: " + (Join-Path $dashboardDir "index.html"))

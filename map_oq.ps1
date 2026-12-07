param(
  [string]$SourcePath = 'D:\PROJECTS 2026\SIGNAL 2026\QATAR\Q3 2026\OQ Tech Database - Q3 2026 r2.xlsb',
  [string]$OutputPath = (Join-Path $PSScriptRoot 'OQ_Tech_Database_Mapped_Import.xlsx'),
  [switch]$Force
)

$ErrorActionPreference = 'Stop'
$issues = New-Object 'System.Collections.Generic.List[object]'
$blockers = New-Object 'System.Collections.Generic.List[string]'
$excel = $null
$sourceBook = $null
$outputBook = $null

function Normalize-Header([object]$Value) {
  if ($null -eq $Value) { return '' }
  return ([string]$Value).ToLowerInvariant() -replace '[^a-z0-9]', ''
}

function Get-HeaderMap([object[,] ]$Values, [int]$HeaderRow) {
  $map = @{}
  for ($c = 1; $c -le $Values.GetUpperBound(1); $c++) {
    $name = Normalize-Header $Values.GetValue($HeaderRow, $c)
    if ($name -and !$map.ContainsKey($name)) { $map[$name] = $c }
  }
  return $map
}

function Get-Field([object[,] ]$Values, [hashtable]$Map, [int]$Row, [string]$Name) {
  $key = Normalize-Header $Name
  if ($Map.ContainsKey($key)) { return $Values.GetValue($Row, [int]$Map[$key]) }
  $candidateKeys = @($Map.Keys | Where-Object { $_.StartsWith($key) })
  if ($candidateKeys.Length -eq 1) { return $Values.GetValue($Row, [int]$Map[$candidateKeys[0]]) }
  return $null
}

function As-Text([object]$Value) {
  if ($null -eq $Value) { return '' }
  return ([string]$Value).Trim()
}

function As-Number([object]$Value) {
  if ($null -eq $Value -or ([string]$Value).Trim() -eq '') { return $null }
  $n = 0.0
  if ([double]::TryParse(([string]$Value).Trim(), [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) {
    return $n
  }
  return $null
}

function As-IsoDate([object]$Value) {
  if ($null -eq $Value -or ([string]$Value).Trim() -eq '') { return '' }
  if ($Value -is [ValueType]) {
    $n = As-Number $Value
    if ($null -ne $n -and $n -gt 0) {
      try { return [DateTime]::FromOADate($n).ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) } catch { return '' }
    }
  }
  $d = [DateTime]::MinValue
  if ([DateTime]::TryParse(([string]$Value).Trim(), [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeLocal, [ref]$d)) {
    return $d.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
  }
  return ''
}

function Add-Issue([string]$Sheet, [int]$Row, [string]$SiteId, [string]$Field, [string]$Message) {
  [void]$script:issues.Add([pscustomobject]@{
    SourceSheet = $Sheet
    SourceRow = $Row
    SiteID = $SiteId
    Field = $Field
    Issue = $Message
  })
}

function Get-SheetValues([string]$Name) {
  $sheet = $script:sourceBook.Worksheets.Item($Name)
  try { return ,([object[,]]$sheet.UsedRange.Value2) }
  finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) }
}

function Add-SourceRows([object[,]]$Values, [int]$HeaderRow, [string]$SheetName, [string]$IdHeader) {
  $map = Get-HeaderMap $Values $HeaderRow
  $rows = [System.Collections.Generic.List[object]]::new()
  $ids = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)
  for ($r = $HeaderRow + 1; $r -le $Values.GetUpperBound(0); $r++) {
    $id = As-Text (Get-Field $Values $map $r $IdHeader)
    if (!$id) { continue }
    if ($ids.ContainsKey($id)) {
      Add-Issue $SheetName $r $id $IdHeader 'Duplicate Site_ID; later row ignored.'
      continue
    }
    $entry = [pscustomobject]@{ Row = $r; Values = $Values; Map = $map; SiteID = $id }
    $ids.Add($id, $entry)
    [void]$rows.Add($entry)
  }
  return @{ Rows = $rows; ById = $ids }
}

function Get-SourceValue($Source, [string]$Header) {
  if ($null -eq $Source) { return $null }
  return Get-Field $Source.Values $Source.Map $Source.Row $Header
}

function Normalize-Municipality([string]$Value) {
  switch -Regex ($Value.Trim().ToLowerInvariant()) {
    '^doha$' { return 'Doha' }
    '^(rayyan|al rayyan)$' { return 'Al Rayyan' }
    '^(wakra|al wakra)$' { return 'Al Wakra' }
    '^(khor|al khor)$' { return 'Al Khor' }
    '^(daayen|al daayen)$' { return 'Al Daayen' }
    '^(sheehaniya|al-shahaniya|al shahaniya)$' { return 'Al-Shahaniya' }
    '^(umm[- ]?salal|umm[- ]?slal)$' { return 'Umm-Salal' }
    '^(shamal|al shamal)$' { return 'Al Shamal' }
    default { return '' }
  }
}

function Region-ForMunicipality([string]$Municipality) {
  switch ($Municipality) {
    'Al Shamal' { return 'Region 1' }
    'Al Khor' { return 'Region 1' }
    'Umm-Salal' { return 'Region 2' }
    'Al-Shahaniya' { return 'Region 2' }
    'Al Daayen' { return 'Region 2' }
    'Doha' { return 'Region 3' }
    'Al Rayyan' { return 'Region 4' }
    'Al Wakra' { return 'Region 5' }
    default { return '' }
  }
}

function Test-QatarCoordinates([double]$Latitude, [double]$Longitude) {
  $inside = $false
  $near = $false
  $tolerance = 0.005
  foreach ($ring in $script:qatarPolygon) {
    $j = $ring.Count - 1
    for ($i=0; $i -lt $ring.Count; $i++) {
      $xi = [double]$ring[$i][0]; $yi = [double]$ring[$i][1]
      $xj = [double]$ring[$j][0]; $yj = [double]$ring[$j][1]
      if (($yi -gt $Latitude) -ne ($yj -gt $Latitude) -and $Longitude -lt (($xj-$xi)*($Latitude-$yi)/($yj-$yi)+$xi)) {
        $inside = !$inside
      }
      $dx = $xj - $xi; $dy = $yj - $yi; $length = $dx*$dx + $dy*$dy
      $t = if ($length) { (($Longitude-$xi)*$dx + ($Latitude-$yi)*$dy) / $length } else { 0 }
      $t = [Math]::Max(0,[Math]::Min(1,$t))
      if ([Math]::Sqrt([Math]::Pow($Longitude-$xi-$t*$dx,2)+[Math]::Pow($Latitude-$yi-$t*$dy,2)) -le $tolerance) { $near = $true }
      $j = $i
    }
  }
  return ($inside -or $near)
}

function Normalize-YesNo([object]$Value) {
  $v = (As-Text $Value).ToLowerInvariant()
  if ($v -in @('yes','y','true','1')) { return 'Yes' }
  if ($v -in @('no','n','false','0')) { return 'No' }
  return ''
}

function Normalize-PaymentFrequency([object]$Value) {
  $v = (As-Text $Value).ToLowerInvariant()
  if ($v -match 'bi.?annual') { return 'Semi-annual' }
  if ($v -match 'annual|full') { return 'Annual' }
  return ''
}

function Normalize-TenantType([object]$Value) {
  $v = (As-Text $Value).ToLowerInvariant()
  switch ($v) {
    'cash' { return 'Cash' }
    'barter' { return 'Barter' }
    'public service' { return 'Public Service' }
    'active sharing' { return 'Active Sharing' }
    default { return '' }
  }
}

function Normalize-RruModel([string]$Value) {
  $v = $Value.Trim()
  if ($v -match '^(?i)generi_c?_?rru_?single$' -or $v -match '^(?i)generic_rru_single$') {
    return 'Generic_RRU_Single'
  }
  if ($v -match '^(?i)generic_rru_coupled$') { return 'Generic_RRU_Coupled' }
  return $v
}

function Normalize-StructureType([string]$SiteType, [string]$Detail) {
  $s = $SiteType.Trim().ToUpperInvariant()
  $d = $Detail.Trim().ToUpperInvariant()
  if ($s -eq 'GBT') {
    if ($d -match 'MONOPOLE|PALM TREE') { return 'GBT - Monopole' }
    if ($d -match 'SST\s*3') { return 'GBT - 3-leg lattice tower' }
    return 'GBT - 4-leg lattice tower'
  }
  if ($s -eq 'RTT') {
    if ($d -match 'POLE') { return 'RTP - Rooftop Pole' }
    return 'RTT - Rooftop Tower'
  }
  return 'TBD'
}

function Set-OutputCell([object[]]$Row, [hashtable]$Indexes, [string]$Name, [object]$Value) {
  if ($Indexes.ContainsKey($Name)) {
    $Row[[int]$Indexes[$Name]] = if ($null -eq $Value) { '' } else { $Value }
  }
}

function Make-EquipmentHeader {
  $h = [System.Collections.Generic.List[string]]::new()
  [void]$h.Add('Site_ID')
  for ($i=1; $i -le 24; $i++) { [void]$h.Add("ANTENNA_$i"); [void]$h.Add("AZIMUTH_$i"); [void]$h.Add("HEIGHT_$i") }
  for ($i=1; $i -le 25; $i++) { [void]$h.Add("RRU_$i"); [void]$h.Add("RRU_AZIMUTH_$i"); [void]$h.Add("RRU_HEIGHT_$i") }
  for ($i=1; $i -le 60; $i++) { [void]$h.Add("MW_$i"); [void]$h.Add("MW_HEIGHT_$i") }
  return ,$h.ToArray()
}

function New-EquipmentRow([string]$SiteId, [string[]]$Headers) {
  $row = [object[]]::new($Headers.Length)
  for ($i=0; $i -lt $row.Length; $i++) { $row[$i] = '' }
  $row[0] = $SiteId
  return $row
}

function Equipment-Indexes([string[]]$Headers) {
  $map = @{}
  for ($i=0; $i -lt $Headers.Length; $i++) { $map[$Headers[$i]] = $i }
  return $map
}

function Add-EquipmentItem([object[]]$Row, [hashtable]$Indexes, [string]$Type, [string]$Model, [object]$Azimuth, [object]$Height, [string]$SiteId, [int]$SourceRow) {
  $prefix = if ($Type -eq 'ANTENNA') { 'ANTENNA' } elseif ($Type -eq 'RRU') { 'RRU' } else { 'MW' }
  $slot = 1
  while ($slot -le $(if ($Type -eq 'ANTENNA') {24} elseif ($Type -eq 'RRU') {25} else {60}) -and $Row[$Indexes["${prefix}_$slot"]]) { $slot++ }
  $max = if ($Type -eq 'ANTENNA') {24} elseif ($Type -eq 'RRU') {25} else {60}
  if ($slot -gt $max) {
    [void]$script:blockers.Add("$SiteId has more than $max $Type slots (source row $SourceRow).")
    return
  }
  $Row[$Indexes["${prefix}_$slot"]] = $Model
  if ($Type -eq 'MW_DISH') {
    $Row[$Indexes["MW_HEIGHT_$slot"]] = if ($null -eq $Height) { '' } else { $Height }
  } else {
    $azimuthHeader = if ($Type -eq 'ANTENNA') { "AZIMUTH_$slot" } else { "RRU_AZIMUTH_$slot" }
    $heightHeader = if ($Type -eq 'ANTENNA') { "HEIGHT_$slot" } else { "RRU_HEIGHT_$slot" }
    $Row[$Indexes[$azimuthHeader]] = if ($null -eq $Azimuth) { '' } else { $Azimuth }
    $Row[$Indexes[$heightHeader]] = if ($null -eq $Height) { '' } else { $Height }
  }
}

function Matrix-FromRows([object[]]$Rows, [int]$ColumnCount) {
  $matrix = [object[,]]::new($Rows.Length, $ColumnCount)
  for ($r=0; $r -lt $Rows.Length; $r++) {
    for ($c=0; $c -lt $ColumnCount; $c++) { $matrix[$r,$c] = $Rows[$r][$c] }
  }
  return ,$matrix
}

function Write-Sheet([object]$Book, [int]$Index, [string]$Name, [object[]]$Rows, [int]$ColumnCount) {
  $sheet = $Book.Worksheets.Item($Index)
  try {
    $sheet.Name = $Name
    $matrix = Matrix-FromRows $Rows $ColumnCount
    $range = $sheet.Range($sheet.Cells.Item(1,1), $sheet.Cells.Item($Rows.Length,$ColumnCount))
    try {
      $range.Value2 = $matrix
      $range.Rows.Item(1).Font.Bold = $true
      [void]$range.AutoFilter()
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($range) }
    $sheet.Rows.Item(1).Font.Bold = $true
  } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) }
}

if (!(Test-Path -LiteralPath $SourcePath -PathType Leaf)) { throw "Source workbook not found: $SourcePath" }
if (Test-Path -LiteralPath $OutputPath) {
  if (!$Force) { throw "Output already exists; pass -Force to replace it or choose a different -OutputPath: $OutputPath" }
  Remove-Item -LiteralPath $OutputPath
}
$appPath = Join-Path $PSScriptRoot '..\src\index.html'
$appSource = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $appPath))
$polygonMatch = [regex]::Match($appSource, '(?s)const QPOLY=(\[\[.*?\]\]);\s*const QBOX=')
if (!$polygonMatch.Success) { throw 'Could not load the app Qatar boundary for coordinate validation.' }
$script:qatarPolygon = ConvertFrom-Json $polygonMatch.Groups[1].Value

try {
  $excel = New-Object -ComObject Excel.Application
  $excel.Visible = $false
  $excel.DisplayAlerts = $false
  $sourceBook = $excel.Workbooks.Open($SourcePath, 0, $true)

  $siteValues = Get-SheetValues 'Site DB'
  $ntmValues = Get-SheetValues 'NTMDB'
  $powerValues = Get-SheetValues 'Power DB'
  $mwValues = Get-SheetValues 'MW DB'
  $antennaValues = Get-SheetValues 'ANTENNA DB Updated'
  $tenantValues = Get-SheetValues 'Tenant DB'

  $siteRows = Add-SourceRows $siteValues 1 'Site DB' 'Site_ID'
  $ntmRows = Add-SourceRows $ntmValues 1 'NTMDB' 'Site_ID'
  $powerRows = Add-SourceRows $powerValues 1 'Power DB' 'Site_ID'
  $mwRows = Add-SourceRows $mwValues 1 'MW DB' 'Site ID'
  $antennaRows = Add-SourceRows $antennaValues 1 'ANTENNA DB Updated' 'Site_ID'
  $tenantRows = Add-SourceRows $tenantValues 3 'Tenant DB' 'Site_ID'

  $siteHeaders = @(
    'Site ID*','Site name*','OpCo / tenant','Area / district','Region','Municipality','Site category*','Structure type*',
    'Structure classification','Structure detail','Structure height (m)','Building height (m)','Civil Works exposure',
    'Structure manufacturer','Structure model','Landlord type','Site acquisition','Site address','Build date',
    'Head Lessor','Head lease annual rent (QAR)','Payment frequency','Lease start','Lease end','Site access category',
    'Maintenance priority','Latitude','Longitude','Grid status','Genset on site','Genset ownership','Genset manufacturer',
    'Genset model','Genset rating (kVA)','Number of generators','Genset installation date','Generator 2 manufacturer',
    'Generator 2 model','Generator 2 rating (kVA)','Battery bank 1 manufacturer','Battery bank 1 model',
    'Battery bank 1 technology','Battery bank 1 number of blocks','Battery bank 1 rating per block (Ah)',
    'Battery bank 1 total rating (Ah)','CDC site','Energy service site','Equipment enclosure 1','Strategic site',
    'Vodafone Qatar tenant type','Vodafone Qatar monthly fee (LC)','MOI tenant type','Kahramaa tenant type'
  )
  $siteIndexes = @{}
  for ($i=0; $i -lt $siteHeaders.Length; $i++) { $siteIndexes[$siteHeaders[$i]] = $i }
  $siteOutput = [System.Collections.Generic.List[object]]::new()
  [void]$siteOutput.Add($siteHeaders)
  $siteOutputById = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)
  $siteSourceById = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)

  foreach ($record in $siteRows.Rows) {
    $id = $record.SiteID
    $row = [object[]]::new($siteHeaders.Length)
    for ($i=0; $i -lt $row.Length; $i++) { $row[$i] = '' }
    $detail = As-Text (Get-SourceValue $record 'Structure_Type')
    $sourceType = As-Text (Get-SourceValue $record 'Site_Type')
    $class = if ($sourceType -eq 'GBT') { 'GBT' } elseif ($sourceType -eq 'RTT') { 'Rooftop' } else { 'TBD' }
    $stype = Normalize-StructureType $sourceType $detail
    $transfer = (As-Text (Get-SourceValue $record 'Transferred/Retained')).ToLowerInvariant()
    $acquisition = if ($transfer -eq 'transferred') { 'Acquired' } elseif ($transfer -eq 'retained') { 'Retained' } else { '' }
    if (!$acquisition) { Add-Issue 'Site DB' $record.Row $id 'Transferred/Retained' 'Could not map transfer status to Site acquisition.' }

    $rawMunicipality = As-Text (Get-SourceValue $record 'Region')
    $ntm = if ($ntmRows.ById.ContainsKey($id)) { $ntmRows.ById[$id] } else { $null }
    $ntmCity = As-Text (Get-SourceValue $ntm 'City')
    $municipality = Normalize-Municipality $(if ($rawMunicipality) { $rawMunicipality } else { $ntmCity })
    if (!$municipality -and ($rawMunicipality -or $ntmCity)) {
      Add-Issue 'Site DB / NTMDB' $record.Row $id 'Municipality' 'Unrecognized municipality; left blank.'
    }
    $rgn = Region-ForMunicipality $municipality
    $lla = As-Text (Get-SourceValue $ntm 'LLA Region')
    if ($rgn -and $lla -and $lla -ne $rgn) {
      Add-Issue 'NTMDB' $ntm.Row $id 'LLA Region' "Conflicts with the mapped municipality region; used $rgn."
    } elseif (!$rgn -and $lla -match '^Region [1-5]$') { $rgn = $lla }

    $lat = As-Number (Get-SourceValue $record 'Lat')
    $lng = As-Number (Get-SourceValue $record 'Long')
    if (($null -eq $lat) -xor ($null -eq $lng) -or ($null -ne $lat -and ($lat -lt 24.4 -or $lat -gt 26.3)) -or ($null -ne $lng -and ($lng -lt 50.6 -or $lng -gt 51.8)) -or ($null -ne $lat -and $null -ne $lng -and !(Test-QatarCoordinates $lat $lng))) {
      Add-Issue 'Site DB' $record.Row $id 'Latitude / longitude' 'Coordinates incomplete or outside the app Qatar boundary; both left blank.'
      $lat = $null; $lng = $null
    }

    $provider = (As-Text (Get-SourceValue $ntm 'Site Provider Type')).ToLowerInvariant()
    $landlord = if ($provider -like 'private*') { 'Private' } elseif ($provider -like 'public*') { 'Government' } else { 'Not set' }
    if ($class -eq 'Rooftop' -and $landlord -eq 'Government') {
      Add-Issue 'NTMDB' $ntm.Row $id 'Landlord type' 'Government is not allowed for rooftop structures; left unset.'
      $landlord = 'Not set'
    }

    $rent = As-Number (Get-SourceValue $ntm 'Yearly Rent in LC')
    if ($null -eq $rent) {
      $monthlyRent = As-Number (Get-SourceValue $ntm 'Monthly Rent')
      if ($null -ne $monthlyRent) { $rent = $monthlyRent * 12 }
    }
    $leaseStart = As-IsoDate (Get-SourceValue $ntm 'Start Date')
    $leaseEnd = As-IsoDate (Get-SourceValue $ntm 'End Date')
    if ($leaseStart -and $leaseEnd -and $leaseEnd -lt $leaseStart) {
      Add-Issue 'NTMDB' $ntm.Row $id 'Lease dates' 'End date precedes start date; both dates left blank.'
      $leaseStart = ''; $leaseEnd = ''
    }
    $freq = Normalize-PaymentFrequency (Get-SourceValue $ntm 'Payment Frequency')
    $lessor = As-Text (Get-SourceValue $ntm 'Site Provider Full Name')
    $access = As-Text (Get-SourceValue $record 'Site_Access_Category')
    if ($access -match '(?i)24/7') { $access = '24/7' }
    elseif ($access -match '(?i)business') { $access = 'Business Hours' }
    elseif ($access -match '(?i)restricted') { $access = 'Restricted' }
    else { $access = '' }
    $priority = As-Text (Get-SourceValue $record 'Maintenance_Priority_Category')
    if ($priority -match '(?i)high') { $priority = 'High' }
    elseif ($priority -match '(?i)medium') { $priority = 'Medium' }
    elseif ($priority -match '(?i)low') { $priority = 'Low' }
    else { $priority = '' }
    $buildDate = ''
    if ($acquisition -eq 'Acquired') { $buildDate = As-IsoDate (Get-SourceValue $record 'Build_Date') }

    $values = @{
      'Site ID*'=$id; 'Site name*'=$id; 'OpCo / tenant'='Ooredoo Qatar'; 'Area / district'=$rawMunicipality;
      'Region'=$rgn; 'Municipality'=$municipality; 'Site category*'='Existing'; 'Structure type*'=$stype;
      'Structure classification'=$class; 'Structure detail'=$detail;
      'Structure height (m)'=(Get-SourceValue $record 'Structure_height');
      'Building height (m)'=(Get-SourceValue $record 'Building_height');
      'Civil Works exposure'=(As-Text (Get-SourceValue $record 'Exposure'));
      'Structure manufacturer'=(As-Text (Get-SourceValue $record 'Structure_manufacturer'));
      'Structure model'=(As-Text (Get-SourceValue $record 'Structure_Model'));
      'Landlord type'=$landlord; 'Site acquisition'=$acquisition; 'Site address'=(As-Text (Get-SourceValue $ntm 'Site Address'));
      'Build date'=$buildDate;
      'Head Lessor'=$lessor; 'Head lease annual rent (QAR)'=$rent; 'Payment frequency'=$freq;
      'Lease start'=$leaseStart; 'Lease end'=$leaseEnd; 'Site access category'=$access; 'Maintenance priority'=$priority;
      'Latitude'=$lat; 'Longitude'=$lng
    }
    foreach ($key in $values.Keys) { Set-OutputCell $row $siteIndexes $key $values[$key] }

    $power = if ($powerRows.ById.ContainsKey($id)) { $powerRows.ById[$id] } else { $null }
    if ($power) {
      $powerSource = (As-Text (Get-SourceValue $power 'Type_of_Power_Source')).ToLowerInvariant()
      if ($powerSource -match 'off.?grid') { Set-OutputCell $row $siteIndexes 'Grid status' 'Off-grid' }
      elseif ($powerSource -match 'on.?grid|^grid$') { Set-OutputCell $row $siteIndexes 'Grid status' 'On-grid' }
      elseif ($powerSource) { Add-Issue 'Power DB' $power.Row $id 'Type_of_Power_Source' 'Unrecognized power source; left blank.' }

      $count = As-Number (Get-SourceValue $power 'No._of_generators')
      $model1 = As-Text (Get-SourceValue $power 'Make_Model_1')
      $model2 = As-Text (Get-SourceValue $power 'Make_Model_2')
      $rating1 = As-Number (Get-SourceValue $power 'DG_Rating_1_[VA]')
      $rating2 = As-Number (Get-SourceValue $power 'DG_Rating_2_[VA]')
      $ownership = (As-Text (Get-SourceValue $power 'OWNED/RENTED')).ToLowerInvariant()
      $own = if ($ownership -eq 'owned') { 'Owned' } elseif ($ownership -eq 'rented') { 'Rented' } else { '' }
      $genPresent = ($null -ne $count -and $count -gt 0) -or $model1 -or $model2 -or $null -ne $rating1 -or $null -ne $rating2 -or $own
      Set-OutputCell $row $siteIndexes 'Genset on site' $(if ($genPresent) { 'Yes' } else { 'No' })
      if ($genPresent) {
        if ($null -eq $count -or $count -lt 1) { $count = if ($model2 -or $null -ne $rating2) { 2 } else { 1 } }
        if (($model2 -or $null -ne $rating2) -and $count -lt 2) { $count = 2 }
        if ($count -gt 2 -or $count -ne [Math]::Truncate($count)) {
          [void]$blockers.Add("$id has unsupported generator count $count (maximum 2).")
        } else {
          Set-OutputCell $row $siteIndexes 'Number of generators' $count
          Set-OutputCell $row $siteIndexes 'Genset ownership' $own
          Set-OutputCell $row $siteIndexes 'Genset model' $model1
          Set-OutputCell $row $siteIndexes 'Genset rating (kVA)' $rating1
          Set-OutputCell $row $siteIndexes 'Genset installation date' (As-IsoDate (Get-SourceValue $power 'Date_of_Installation_of_DG'))
          if ($model1 -match '^(?i)pramac') { Set-OutputCell $row $siteIndexes 'Genset manufacturer' 'Pramac' }
          elseif ($model1 -match '^(?i)kohler|sdmo') { Set-OutputCell $row $siteIndexes 'Genset manufacturer' 'Kohler - SDMO' }
          elseif ($model1 -match '^(?i)kirloskar') { Set-OutputCell $row $siteIndexes 'Genset manufacturer' 'Kirloskar' }
          else { Set-OutputCell $row $siteIndexes 'Genset manufacturer' $model1 }
          if ($model2 -or $null -ne $rating2) {
            Set-OutputCell $row $siteIndexes 'Generator 2 model' $model2
            Set-OutputCell $row $siteIndexes 'Generator 2 rating (kVA)' $rating2
            if ($model2 -match '^(?i)pramac') { Set-OutputCell $row $siteIndexes 'Generator 2 manufacturer' 'Pramac' }
            elseif ($model2 -match '^(?i)kohler|sdmo') { Set-OutputCell $row $siteIndexes 'Generator 2 manufacturer' 'Kohler - SDMO' }
            elseif ($model2 -match '^(?i)kirloskar') { Set-OutputCell $row $siteIndexes 'Generator 2 manufacturer' 'Kirloskar' }
            else { Set-OutputCell $row $siteIndexes 'Generator 2 manufacturer' $model2 }
          }
        }
      }

      $batteryType = As-Text (Get-SourceValue $power 'Battery_Type')
      $batteryModel = As-Text (Get-SourceValue $power 'Battery Model')
      $blocks = As-Number (Get-SourceValue $power '# of blocks')
      $capacity = As-Number (Get-SourceValue $power 'Capacity')
      if ($batteryType -and $capacity -and $blocks -gt 0) {
        $type = if ($batteryType -match '(?i)^vrla$') { 'VRLA' } elseif ($batteryType -match '(?i)^lithium$') { 'Lithium' } elseif ($batteryType -match '(?i)^opzv$') { 'OPzV' } else { '' }
        if ($type) {
          Set-OutputCell $row $siteIndexes 'Battery bank 1 manufacturer' ''
          Set-OutputCell $row $siteIndexes 'Battery bank 1 model' $batteryModel
          Set-OutputCell $row $siteIndexes 'Battery bank 1 technology' $type
          Set-OutputCell $row $siteIndexes 'Battery bank 1 number of blocks' $blocks
          $perBlock = if ($type -eq 'OPzV') { $capacity } elseif ($type -eq 'VRLA') { $capacity * 4 / $blocks } else { $capacity / $blocks }
          Set-OutputCell $row $siteIndexes 'Battery bank 1 rating per block (Ah)' $perBlock
          Set-OutputCell $row $siteIndexes 'Battery bank 1 total rating (Ah)' $capacity
        } else { Add-Issue 'Power DB' $power.Row $id 'Battery_Type' 'Unrecognized battery technology; battery data left blank.' }
      }
      $hybrid = (As-Text (Get-SourceValue $power 'Hybrid_CDC_-_Standby_-_Prime')).ToLowerInvariant()
      if ($hybrid) { Set-OutputCell $row $siteIndexes 'CDC site' $(if ($hybrid -match 'cdc') { 'Yes' } else { 'No' }) }
      $es = Normalize-YesNo (Get-SourceValue $power 'Energy_Service_Site')
      if ($es) { Set-OutputCell $row $siteIndexes 'Energy service site' $es }
    }

    $housing = (As-Text (Get-SourceValue $record 'Equipment_housing_TYPE')).ToLowerInvariant()
    if ($housing -match 'shelter') { Set-OutputCell $row $siteIndexes 'Equipment enclosure 1' 'Shelter' }
    elseif ($housing -match 'cabinet') { Set-OutputCell $row $siteIndexes 'Equipment enclosure 1' 'Outdoor cabinet' }
    elseif ($housing -eq 'room') { Set-OutputCell $row $siteIndexes 'Equipment enclosure 1' 'Room' }
    elseif ($housing) { Add-Issue 'Site DB' $record.Row $id 'Equipment_housing_TYPE' 'Unrecognized enclosure type; left blank.' }

    $strategic = (As-Text (Get-SourceValue $record 'Strategic_Site')).ToLowerInvariant()
    if ($strategic -match 'strategic' -and $strategic -notmatch 'not') { Set-OutputCell $row $siteIndexes 'Strategic site' 'Yes' }
    elseif ($strategic) { Set-OutputCell $row $siteIndexes 'Strategic site' 'No' }

    $tenantSource = if ($tenantRows.ById.ContainsKey($id)) { $tenantRows.ById[$id] } else { $null }
    if ($tenantSource) {
      foreach ($tenantBlock in @(
        @{ Name='Vodafone'; TypeHeader='Tenant_Type_Tenant_1'; Target='Vodafone Qatar' },
        @{ Name='MOI'; TypeHeader='Tenant_Type_Tenant_2'; Target='MOI' },
        @{ Name='Kahramaa'; TypeHeader='Tenant_Type_Tenant_3'; Target='Kahramaa' }
      )) {
        $tenantName = As-Text (Get-SourceValue $tenantSource ("Name_Tenant_" + $(if ($tenantBlock.Target -eq 'Vodafone Qatar') {1} elseif ($tenantBlock.Target -eq 'MOI') {2} else {3})))
        if (!$tenantName) { continue }
        $targetKey = if ($tenantBlock.Target -eq 'Vodafone Qatar') { 'Vodafone Qatar tenant type' } elseif ($tenantBlock.Target -eq 'MOI') { 'MOI tenant type' } else { 'Kahramaa tenant type' }
        $tenantType = Normalize-TenantType (Get-SourceValue $tenantSource $tenantBlock.TypeHeader)
        if ($tenantType) { Set-OutputCell $row $siteIndexes $targetKey $tenantType }
        else { Add-Issue 'Tenant DB' $tenantSource.Row $id $tenantBlock.TypeHeader 'Tenant present but type is unrecognized or blank.' }
      }
    }
    if ($ntm) {
      $vodafoneName = As-Text (Get-SourceValue $ntm 'Tenant Name')
      $otherMno = (As-Text (Get-SourceValue $ntm 'Other MNO Tenant')).ToLowerInvariant()
      if ($vodafoneName -match '(?i)vodafone' -or $otherMno -eq 'y') {
        $sharing = Normalize-TenantType (Get-SourceValue $ntm 'sharing type')
        if ($sharing) { Set-OutputCell $row $siteIndexes 'Vodafone Qatar tenant type' $sharing }
        $yearlyFee = As-Number (Get-SourceValue $ntm 'Basic Fee (Yearly in LC)')
        if ($null -ne $yearlyFee -and $yearlyFee -gt 0) {
          Set-OutputCell $row $siteIndexes 'Vodafone Qatar monthly fee (LC)' ($yearlyFee / 12)
          if (!$sharing) { Set-OutputCell $row $siteIndexes 'Vodafone Qatar tenant type' 'Cash' }
        }
      }
    }

    [void]$siteOutput.Add($row)
    $siteOutputById.Add($id, $row)
    $siteSourceById.Add($id, $record)
  }

  $equipmentHeaders = Make-EquipmentHeader
  $equipmentIndexes = Equipment-Indexes $equipmentHeaders
  $tenantEquipment = @{}
  foreach ($tenant in @('Ooredoo Qatar','Vodafone Qatar','MOI','Kahramaa')) {
    $tenantEquipment[$tenant] = [System.Collections.Generic.Dictionary[string,object]]::new([System.StringComparer]::Ordinal)
  }
  $getEquipmentRow = {
    param([string]$Owner,[string]$Id)
    if (!$tenantEquipment[$Owner].ContainsKey($Id)) {
      $newRow = New-EquipmentRow $Id $equipmentHeaders
      $tenantEquipment[$Owner].Add($Id, $newRow)
    }
    return ,$tenantEquipment[$Owner][$Id]
  }

  foreach ($record in $antennaRows.Rows) {
    $id = $record.SiteID
    if (!$siteSourceById.ContainsKey($id)) { Add-Issue 'ANTENNA DB Updated' $record.Row $id 'Site_ID' 'No matching Site DB row; equipment ignored.'; continue }
    $antennaItems = [System.Collections.Generic.List[object]]::new()
    $rruItems = [System.Collections.Generic.List[object]]::new()
    for ($i=1; $i -le 24; $i++) {
      $model = As-Text (Get-SourceValue $record "ANTENNA_$i")
      if (!$model) { continue }
      $az = As-Number (Get-SourceValue $record "AZIMUTH_$i")
      $ht = As-Number (Get-SourceValue $record "HEIGHT_$i")
      $antennaItems.Add(@{Model=$model;Azimuth=$az;Height=$ht})
    }
    for ($i=1; $i -le 25; $i++) {
      $model = Normalize-RruModel (As-Text (Get-SourceValue $record "RRU_$i"))
      if (!$model) { continue }
      $az = As-Number (Get-SourceValue $record "RRU_AZIMUTH_$i")
      $ht = As-Number (Get-SourceValue $record "RRU_HEIGHT_$i")
      $rruItems.Add(@{Model=$model;Azimuth=$az;Height=$ht})
    }
    if ($antennaItems.Count + $rruItems.Count -gt 0) {
      $row = & $getEquipmentRow 'Ooredoo Qatar' $id
      foreach ($item in $antennaItems) { Add-EquipmentItem $row $equipmentIndexes 'ANTENNA' $item.Model $item.Azimuth $item.Height $id $record.Row }
      foreach ($item in $rruItems) { Add-EquipmentItem $row $equipmentIndexes 'RRU' $item.Model $item.Azimuth $item.Height $id $record.Row }
    }
  }

  foreach ($record in $mwRows.Rows) {
    $id = $record.SiteID
    if (!$siteSourceById.ContainsKey($id)) { Add-Issue 'MW DB' $record.Row $id 'Site ID' 'No matching Site DB row; equipment ignored.'; continue }
    $items = @()
    for ($i=1; $i -le 56; $i++) {
      $diameter = As-Number (Get-SourceValue $record "MW_diam_$i")
      if ($null -eq $diameter -or $diameter -le 0) { continue }
      $height = As-Number (Get-SourceValue $record "MW_height_$i")
      if ($diameter -notin @(0.2,0.3,0.6,0.9,1,1.2,1.8,2.4,3,3.6)) {
        [void]$blockers.Add("$id has unsupported Ooredoo MW diameter $diameter at source slot $i.")
        continue
      }
      $items += ,@($diameter,$height)
    }
    if ($items.Count) {
      $row = & $getEquipmentRow 'Ooredoo Qatar' $id
      foreach ($item in $items) { Add-EquipmentItem $row $equipmentIndexes 'MW_DISH' ([string]$item[0]) $null $item[1] $id $record.Row }
    }
  }

  $tenantBlockInfo = @(
    @{ Index=1; Owner='Vodafone Qatar' },
    @{ Index=2; Owner='MOI' },
    @{ Index=3; Owner='Kahramaa' },
    @{ Index=4; Owner='' }
  )
  foreach ($record in $tenantRows.Rows) {
    $id = $record.SiteID
    if (!$siteSourceById.ContainsKey($id)) { Add-Issue 'Tenant DB' $record.Row $id 'Site_ID' 'No matching Site DB row; equipment ignored.'; continue }
    foreach ($block in $tenantBlockInfo) {
      if (!$block.Owner) { continue }
      $suffix = "_Tenant_$($block.Index)"
      $tenantName = As-Text (Get-SourceValue $record "Name_Tenant_$($block.Index)")
      if (!$tenantName) { continue }
      $antennaItems = [System.Collections.Generic.List[object]]::new()
      $rruItems = [System.Collections.Generic.List[object]]::new()
      $azimuths = [System.Collections.Generic.List[object]]::new()
      for ($system=1; $system -le 3; $system++) {
        $antennaModel = As-Text (Get-SourceValue $record "Antenna_System_${system}${suffix}")
        $sectorCount = As-Number (Get-SourceValue $record "#RF_Sectors_System_${system}${suffix}")
        $rruCount = As-Number (Get-SourceValue $record "No_of_RRU_System_${system}${suffix}")
        if ($null -eq $rruCount) { $rruCount = As-Number (Get-SourceValue $record "No._of_RRU_System_${system}${suffix}") }
        $rruHeight = As-Number (Get-SourceValue $record "RRU_Height_System_${system}${suffix}")
        if ($null -ne $sectorCount -and ($sectorCount -gt 5 -or $sectorCount -lt 0 -or $sectorCount -ne [Math]::Truncate($sectorCount))) {
          [void]$blockers.Add("$id $($block.Owner) system $system has unsupported RF sector count $sectorCount (maximum 5).")
          continue
        }
        if ($antennaModel -and $sectorCount -gt 0) {
          for ($sector=1; $sector -le [int]$sectorCount; $sector++) {
            $heightName = "Antenna_Height_System_${system}_Sector_${sector}${suffix}"
            if ($block.Index -eq 4 -and $system -eq 1 -and $sector -eq 5) { $heightName = "Antenna_Height_System_1_Sector_5_Tenant_42" }
            $height = As-Number (Get-SourceValue $record $heightName)
            $azimuth = [Math]::Round((($sector - 1) * 360.0 / $sectorCount), 3)
            $antennaItems.Add(@{ Model=$antennaModel; Height=$height; Azimuth=$azimuth })
            $azimuths.Add($azimuth)
          }
        } elseif ($sectorCount -gt 0) {
          Add-Issue 'Tenant DB' $record.Row $id "Antenna_System_${system}${suffix}" 'Sector count is present without an antenna model; antenna slots omitted.'
        }
        if ($null -ne $rruCount -and $rruCount -gt 0) {
          if ($rruCount -ne [Math]::Truncate($rruCount)) {
            [void]$blockers.Add("$id $($block.Owner) system $system has non-integer RRU count $rruCount.")
          } else {
            for ($n=1; $n -le [int]$rruCount; $n++) {
              $azimuth = if ($azimuths.Count) { $azimuths[($rruItems.Count % $azimuths.Count)] } else { $null }
              $rruItems.Add(@{ Model='Generic_RRU_Single'; Height=$rruHeight; Azimuth=$azimuth })
            }
          }
        }
      }
      $mwItems = [System.Collections.Generic.List[object]]::new()
      for ($i=1; $i -le 20; $i++) {
        $diameter = As-Number (Get-SourceValue $record "MW_diam_${i}${suffix}")
        if ($null -eq $diameter -or $diameter -le 0) { continue }
        if ($diameter -notin @(0.2,0.3,0.6,0.9,1,1.2,1.8,2.4,3,3.6)) {
          [void]$blockers.Add("$id $($block.Owner) has unsupported MW diameter $diameter at source slot $i.")
          continue
        }
        $height = As-Number (Get-SourceValue $record "MW_height_${i}${suffix}")
        $mwItems.Add(@{ Model=[string]$diameter; Height=$height })
      }
      if ($antennaItems.Count + $rruItems.Count + $mwItems.Count -gt 0) {
        $equipmentRow = & $getEquipmentRow $block.Owner $id
        foreach ($item in $antennaItems) { Add-EquipmentItem $equipmentRow $equipmentIndexes 'ANTENNA' $item.Model $item.Azimuth $item.Height $id $record.Row }
        foreach ($item in $rruItems) { Add-EquipmentItem $equipmentRow $equipmentIndexes 'RRU' $item.Model $item.Azimuth $item.Height $id $record.Row }
        foreach ($item in $mwItems) { Add-EquipmentItem $equipmentRow $equipmentIndexes 'MW_DISH' $item.Model $null $item.Height $id $record.Row }
      }
    }
  }

  if ($blockers.Count) {
    throw ("Mapping stopped without creating an import file because source values exceed supported limits:`n - " + ($blockers -join "`n - "))
  }

  $equipmentSheetRows = @{}
  foreach ($owner in $tenantEquipment.Keys) {
    $rows = [System.Collections.Generic.List[object]]::new()
    [void]$rows.Add($equipmentHeaders)
    foreach ($id in $tenantEquipment[$owner].Keys) { [void]$rows.Add($tenantEquipment[$owner][$id]) }
    $equipmentSheetRows[$owner] = $rows.ToArray()
  }

  $issueHeaders = @('Source sheet','Source row','Site ID','Field','Issue')
  $issueOutput = [System.Collections.Generic.List[object]]::new()
  [void]$issueOutput.Add($issueHeaders)
  foreach ($issue in $issues) {
    [void]$issueOutput.Add([object[]]@($issue.SourceSheet,$issue.SourceRow,$issue.SiteID,$issue.Field,$issue.Issue))
  }

  $excel.SheetsInNewWorkbook = 6
  $outputBook = $excel.Workbooks.Add()
  $allRows = $siteOutput.ToArray()
  Write-Sheet $outputBook 1 'Sites' $allRows $siteHeaders.Length
  $sheetNames = @('Ooredoo Qatar','Vodafone Qatar','MOI','Kahramaa','Mapping Issues')
  for ($i=0; $i -lt 4; $i++) {
    $rows = $equipmentSheetRows[$sheetNames[$i]]
    Write-Sheet $outputBook ($i+2) $sheetNames[$i] $rows $equipmentHeaders.Length
  }
  $issueRows = $issueOutput.ToArray()
  Write-Sheet $outputBook 6 'Mapping Issues' $issueRows $issueHeaders.Length
  $outputBook.SaveAs($OutputPath, 51)
  $outputBook.Close($true)
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($outputBook)
  $outputBook = $null
  Write-Output ("Created: $OutputPath")
  Write-Output ("Sites: $($siteOutput.Count - 1)")
  foreach ($owner in @('Ooredoo Qatar','Vodafone Qatar','MOI','Kahramaa')) {
    $count = $equipmentSheetRows[$owner].Length - 1
    Write-Output ("{0} equipment rows: {1}" -f $owner, $count)
  }
  Write-Output ("Mapping notes: $($issues.Count)")
  if ($issues.Count) { Write-Output "See the Mapping Issues tab; it is ignored by the register importer." }
} finally {
  if ($outputBook) { $outputBook.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($outputBook) }
  if ($sourceBook) { $sourceBook.Close($false); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sourceBook) }
  if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

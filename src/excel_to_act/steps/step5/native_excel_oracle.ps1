param(
    [Parameter(Mandatory = $true)][string]$RequestPath,
    [Parameter(Mandatory = $true)][string]$OutputPath
)

$ErrorActionPreference = 'Stop'
$request = Get-Content -LiteralPath $RequestPath -Raw -Encoding UTF8 | ConvertFrom-Json
$excel = $null
$book = $null
$calculationBook = $null

function Read-PackageXml($entry, [string]$root, [string]$namespace) {
    if ($null -eq $entry) { throw "Missing OOXML $root metadata" }
    $stream = $entry.Open()
    try {
        $reader = [System.Xml.XmlReader]::Create($stream)
        try {
            $document = [System.Xml.XmlDocument]::new()
            $document.Load($reader)
            if ($document.DocumentElement.LocalName -cne $root -or $document.DocumentElement.NamespaceURI -cne $namespace) {
                throw "Invalid OOXML $root metadata"
            }
            return ,$document.DocumentElement
        } finally { $reader.Dispose() }
    } finally { $stream.Dispose() }
}

function Assert-XlmFreeWorkbook([string]$path) {
    if ([System.IO.Path]::GetExtension($path) -notin @('.xlsx', '.xlsm')) {
        throw 'Native Excel requires a verifiable .xlsx or .xlsm workbook.'
    }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $package = [System.IO.Compression.ZipFile]::OpenRead($path)
    try {
        $names = @{}
        foreach ($entry in $package.Entries) {
            if ($names.ContainsKey($entry.FullName)) { throw 'Duplicate OOXML package entries.' }
            $names[$entry.FullName] = $true
            if ($entry.FullName -match '(^|/)macrosheets/') { throw 'Excel 4.0 macro sheets are unsupported.' }
        }
        $types = Read-PackageXml ($package.GetEntry('[Content_Types].xml')) 'Types' 'http://schemas.openxmlformats.org/package/2006/content-types'
        $workbooks = @()
        foreach ($node in $types.SelectNodes('*')) {
            $type = $node.GetAttribute('ContentType')
            if ($type -like '*macrosheet*') { throw 'Excel 4.0 macro sheets are unsupported.' }
            if ($node.LocalName -ceq 'Override' -and $node.NamespaceURI -ceq $types.NamespaceURI -and $type -in @(
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
                'application/vnd.ms-excel.sheet.macroEnabled.main+xml')) {
                $workbooks += $node.GetAttribute('PartName').TrimStart('/')
            }
        }
        if ($workbooks.Count -ne 1 -or $null -eq $package.GetEntry($workbooks[0])) {
            throw 'Missing or ambiguous OOXML workbook part.'
        }
        $workbook = $workbooks[0] -replace '(^|/)([^/]+)$', '$1_rels/$2.rels'
        if ($null -eq $package.GetEntry('_rels/.rels') -or $null -eq $package.GetEntry($workbook)) {
            throw 'Missing OOXML workbook relationships.'
        }
        foreach ($entry in $package.Entries) {
            if ($entry.FullName -notlike '*.rels') { continue }
            $rel = Read-PackageXml $entry 'Relationships' 'http://schemas.openxmlformats.org/package/2006/relationships'
            foreach ($node in $rel.SelectNodes('*')) {
                if ($node.GetAttribute('Type') -like '*macrosheet*') { throw 'Excel 4.0 macro sheets are unsupported.' }
            }
        }
    } finally { $package.Dispose() }
}

function Get-MacroSettings($excel) {
    $security = $excel.AutomationSecurity
    $events = $excel.EnableEvents
    if ($security -ne 3 -or $events -isnot [bool] -or $events) {
        throw 'Excel did not confirm disabled automation macros and events.'
    }
    return @{ automation_security = [int]$security; events_enabled = $events }
}

function Get-TargetRange($book, [string]$name) {
    if ($name -match '^(.+)!([A-Za-z]{1,3}[1-9][0-9]{0,6})$') {
        return ,$book.Worksheets.Item($Matches[1]).Range($Matches[2])
    }
    return ,$book.Names.Item($name).RefersToRange
}

function Get-CellRecord($cell) {
    $text = [string]$cell.Text
    $formula = [string]$cell.Formula
    $value = $cell.Value2
    $errorCode = $null
    if ($value -is [System.Runtime.InteropServices.ErrorWrapper] -or
        ($value -is [int] -and $text -match '^#(NULL!|DIV/0!|VALUE!|REF!|NAME\?|NUM!|N/A|SPILL!|CALC!)$')) {
        $errorCode = $text
        $value = $null
    }
    return @{
        value = $value
        display = $text
        formula = $formula
        excel_error = $errorCode
    }
}

function Get-RateWireValue($value) {
    if ($value -isnot [double] -and $value -isnot [int] -and $value -isnot [long]) {
        throw 'Oracle rate input did not read back as a number.'
    }
    return @{ binary64 = [BitConverter]::DoubleToInt64Bits([double]$value).ToString('X16') }
}

function Get-RangeRecord($workbook, $item, $rateCoordinates) {
    $worksheet = $workbook.Worksheets.Item([string]$item.sheet)
    $range = $worksheet.Range([string]$item.address)
    $firstRow = $range.Row
    $firstColumn = $range.Column
    $height = $range.Rows.Count
    $width = $range.Columns.Count
    $values = $range.Value2
    $source = $range.Formula
    $rows = [System.Collections.Generic.List[object]]::new()
    $formulas = [System.Collections.Generic.List[object]]::new()
    $errors = [System.Collections.Generic.List[object]]::new()
    for ($row = 1; $row -le $height; $row++) {
        $valueRow = [System.Collections.Generic.List[object]]::new()
        $formulaRow = [System.Collections.Generic.List[object]]::new()
        $errorRow = [System.Collections.Generic.List[object]]::new()
        for ($column = 1; $column -le $width; $column++) {
            $errorCode = $null
            if ($values -is [array] -and $source -is [array]) {
                $value = $values[$row, $column]
                $formula = [string]$source[$row, $column]
            } else {
                $value = $values
                $formula = [string]$source
            }
            # Consult the formatted cell only for potential Excel error codes.
            if ($value -is [int] -or $value -is [System.Runtime.InteropServices.ErrorWrapper] -or
                (($height * $width -gt 1) -and ($values -isnot [array] -or $source -isnot [array]))) {
                $record = Get-CellRecord $range.Cells.Item($row, $column)
                $value = $record.value
                $formula = $record.formula
                $errorCode = $record.excel_error
            }
            if ($rateCoordinates.Count -gt 0 -and
                $rateCoordinates.ContainsKey("$($item.sheet)!$($firstRow + $row - 1),$($firstColumn + $column - 1)")) {
                $value = Get-RateWireValue $value
            }
            $valueRow.Add($value)
            $formulaRow.Add($formula)
            $errorRow.Add($errorCode)
        }
        $rows.Add(@($valueRow.ToArray()))
        $formulas.Add(@($formulaRow.ToArray()))
        $errors.Add(@($errorRow.ToArray()))
    }
    return @{
        address = [string]$item.qualified_address
        values = @($rows.ToArray())
        formulas = @($formulas.ToArray())
        excel_errors = @($errors.ToArray())
    }
}

function Get-TargetRecord($namedRange, $shape) {
    $targetShape = $shape
    if ($null -eq $targetShape) {
        $targetShape = @()
    } elseif ($targetShape -isnot [array]) {
        $targetShape = @($targetShape)
    }
    if ($targetShape.Count -eq 0) {
        return Get-CellRecord $namedRange.Cells.Item(1, 1)
    }
    if ($targetShape.Count -gt 2) {
        throw 'Named result targets must be scalar, vector, or table values.'
    }
    foreach ($size in $targetShape) {
        if ([int]$size -lt 0) {
            throw 'Named result target dimensions cannot be negative.'
        }
    }
    if ($namedRange.Areas.Count -ne 1) {
        throw 'A non-scalar named result target must be one contiguous range.'
    }
    if (($targetShape | Where-Object { [int]$_ -eq 0 }).Count -gt 0) {
        $emptyValue = if ($targetShape.Count -eq 1) { @() } else {
            $emptyRows = [System.Collections.Generic.List[object]]::new()
            for ($row = 0; $row -lt [int]$targetShape[0]; $row++) {
                $emptyRows.Add(@())
            }
            @($emptyRows.ToArray())
        }
        return @{ value = $emptyValue; shape = $targetShape; formulas = @(); excel_errors = @() }
    }
    $rowsCount = [int]$namedRange.Rows.Count
    $columnsCount = [int]$namedRange.Columns.Count
    if ($targetShape.Count -eq 1) {
        $expectedCount = [int]$targetShape[0]
        if (($rowsCount -ne 1 -and $columnsCount -ne 1) -or ($rowsCount * $columnsCount -ne $expectedCount)) {
            throw "Named vector range $($namedRange.Address) has $rowsCount rows and $columnsCount columns; declared shape is [$expectedCount]."
        }
    } elseif ($rowsCount -ne [int]$targetShape[0] -or $columnsCount -ne [int]$targetShape[1]) {
        throw "Named table range $($namedRange.Address) has shape [$rowsCount,$columnsCount]; declared shape is [$($targetShape -join ',')]."
    }

    $values = [System.Collections.Generic.List[object]]::new()
    $formulas = [System.Collections.Generic.List[object]]::new()
    $errors = [System.Collections.Generic.List[object]]::new()
    if ($targetShape.Count -eq 1) {
        for ($index = 1; $index -le $rowsCount * $columnsCount; $index++) {
            if ($rowsCount -eq 1) {
                $cell = $namedRange.Cells.Item(1, $index)
            } else {
                $cell = $namedRange.Cells.Item($index, 1)
            }
            $record = Get-CellRecord $cell
            $values.Add($record.value)
            $formulas.Add($record.formula)
            $errors.Add($record.excel_error)
        }
        return @{ value = @($values.ToArray()); shape = $targetShape;
            formulas = @($formulas.ToArray()); excel_errors = @($errors.ToArray()) }
    }

    for ($row = 1; $row -le $rowsCount; $row++) {
        $valueRow = [System.Collections.Generic.List[object]]::new()
        $formulaRow = [System.Collections.Generic.List[object]]::new()
        $errorRow = [System.Collections.Generic.List[object]]::new()
        for ($column = 1; $column -le $columnsCount; $column++) {
            $record = Get-CellRecord $namedRange.Cells.Item($row, $column)
            $valueRow.Add($record.value)
            $formulaRow.Add($record.formula)
            $errorRow.Add($record.excel_error)
        }
        $values.Add(@($valueRow.ToArray()))
        $formulas.Add(@($formulaRow.ToArray()))
        $errors.Add(@($errorRow.ToArray()))
    }
    return @{ value = @($values.ToArray()); shape = $targetShape;
        formulas = @($formulas.ToArray()); excel_errors = @($errors.ToArray()) }
}

try {
    # AutomationSecurity does not cover Excel 4.0 macro sheets.
    Assert-XlmFreeWorkbook ([string]$request.copy_path)
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    if ($request.rate_overrides) {
        # Excel takes its calculation mode from the first workbook it opens.
        $calculationBook = $excel.Workbooks.Add(-4167)
        $excel.Calculation = -4135
    }
    $null = Get-MacroSettings $excel
    $book = $excel.Workbooks.Open([string]$request.copy_path, 0, $false)
    $null = Get-MacroSettings $excel

    $rateBlocks = [System.Collections.Generic.List[object]]::new()
    $rateCoordinates = @{}
    # Batch only contiguous runs in the same column. Never write across a gap.
    $rates = $request.rate_overrides
    for ($start = 0; $start -lt $rates.Count; $start = $end) {
        $item = $rates[$start]
        if ($item.address -notmatch '^([A-Z]+)([0-9]+)$') { throw 'Invalid rate address' }
        $letter = $Matches[1]
        $first = [int]$Matches[2]
        $end = $start + 1
        while ($end -lt $rates.Count -and $rates[$end].sheet -eq $item.sheet -and
               $rates[$end].address -eq "$letter$($first + $end - $start)") {
            $end++
        }
        $block = $book.Worksheets.Item([string]$item.sheet).Range("$($item.address):$($rates[$end-1].address)")
        if ($block.HasFormula -ne $true -or $excel.Calculation -ne -4135) {
            throw "Oracle rate replacement needs formula cells in manual calculation mode: $($item.qualified_address)"
        }
        $rateBlocks.Add(@{range=$block; start=$start; end=$end; original=$block.Formula})
        $column = $block.Column
        $numbers = [object[,]]::new(($end - $start), 1)
        for ($i = $start; $i -lt $end; $i++) {
            $rateCoordinates["$($item.sheet)!$($first + $i - $start),$column"] = $true
            $numbers[($i - $start),0] = [BitConverter]::Int64BitsToDouble([Convert]::ToInt64([string]$rates[$i].value.binary64, 16))
        }
        if ($end - $start -eq 1) { $numbers = $numbers[0,0] }
        $block.GetType().InvokeMember('Value2', [System.Reflection.BindingFlags]::SetProperty,
            $null, $block, (,$numbers)) | Out-Null
    }
    $primary = @{}
    $primarySheets = @{}
    foreach ($item in $request.primary_input_addresses) {
        $sheet = [string]$item.sheet
        if (-not $primarySheets.ContainsKey($sheet)) {
            $primarySheets[$sheet] = $book.Worksheets.Item($sheet)
        }
        $cell = $primarySheets[$sheet].Range([string]$item.address)
        $record = Get-CellRecord $cell
        $record.has_formula = [bool]$cell.HasFormula
        $primary[[string]$item.key] = $record
    }
    $applied = @{}
    foreach ($item in $request.input_overrides) {
        $cell = $book.Worksheets.Item([string]$item.sheet).Range([string]$item.address)
        if ($cell.HasFormula) {
            throw "Oracle input is a formula: $($item.qualified_address)"
        }
        $cell.GetType().InvokeMember('Value2', [System.Reflection.BindingFlags]::SetProperty,
            $null, $cell, @($item.value)) | Out-Null
        $applied[[string]$item.qualified_address] = Get-CellRecord $cell
    }

    $beforeTargets = @{}
    foreach ($name in $request.targets) {
        $namedRange = Get-TargetRange $book $name
        $shapeProperty = $request.target_shapes.PSObject.Properties[[string]$name]
        $shape = if ($null -ne $shapeProperty) { $shapeProperty.Value } else { @() }
        $beforeTargets[[string]$name] = Get-TargetRecord $namedRange $shape
    }
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $excel.CalculateFullRebuild()
    $timer.Stop()

    $rateReadbacks = @{}
    foreach ($run in $rateBlocks) {
        if ($run.range.HasFormula -ne $false) { throw 'Rates must read back as literals.' }
        $actual = $run.range.Value2
        $literals = $run.range.Formula
        $original = $run.original
        for ($i = $run.start; $i -lt $run.end; $i++) {
            $row = $i - $run.start + 1
            if ($run.end - $run.start -gt 1) {
                $value = $actual[$row,1]
                $literal = $literals[$row,1]
                $formula = $original[$row,1]
            } else {
                $value = $actual
                $literal = $literals
                $formula = $original
            }
            $rateReadbacks[[string]$rates[$i].qualified_address] = @{
                value = Get-RateWireValue $value
                has_formula = $false
                formula = [string]$literal
                original_formula = [string]$formula
                excel_error = $null
            }
        }
    }
    $afterTargets = @{}
    foreach ($name in $request.targets) {
        $namedRange = Get-TargetRange $book $name
        $shapeProperty = $request.target_shapes.PSObject.Properties[[string]$name]
        $shape = if ($null -ne $shapeProperty) { $shapeProperty.Value } else { @() }
        $afterTargets[[string]$name] = Get-TargetRecord $namedRange $shape
    }
    $afterRanges = @{}
    foreach ($item in $request.ranges) {
        $afterRanges[[string]$item.qualified_address] = Get-RangeRecord $book $item $rateCoordinates
    }

    $settings = (Get-MacroSettings $excel) + @{
        xlm_preflight = 'clear'
        iteration = [bool]$excel.Iteration
        max_iterations = [int]$excel.MaxIterations
        max_change = [double]$excel.MaxChange
        calculation = [int]$excel.Calculation
        version = [string]$excel.Version
        date_1904 = [bool]$book.Date1904
    }
    $afterCells = @{}
    $standardNames = @{
        AnnuityDue = 'H1'
        PVLoading = 'H2'
        PVFB = 'H3'
        GP = 'J1'
    }
    foreach ($name in $request.targets) {
        if ($standardNames.ContainsKey([string]$name)) {
            $afterCells[$standardNames[[string]$name]] = $afterTargets[[string]$name]
        }
    }
    if ($afterRanges.ContainsKey('Premium!B9:CD115')) {
        $premium = $afterRanges['Premium!B9:CD115']
        $premiumValues = @()
        foreach ($row in $premium.values) {
            $premiumValues += ,@($row)
        }
        $premiumFormulas = @()
        foreach ($row in $premium.formulas) {
            $premiumFormulas += ,@($row)
        }
    } else {
        $premiumValues = @()
        $premiumFormulas = @()
    }
    $result = @{
        source_path = [string]$request.source_path
        source_sha256 = [string]$request.source_sha256
        source_copy_sha256 = [string]$request.source_sha256
        engine = 'Microsoft Excel'
        engine_settings = $settings
        full_rebuild_seconds = $timer.Elapsed.TotalSeconds
        calculation_state = [int]$excel.CalculationState
        # Legacy policy flag. This capture does not monitor macro execution.
        macros_executed = $false
        input_overrides = @($request.input_overrides)
        input_sha256 = [string]$request.input_sha256
        scenario_id = [string]$request.scenario_id
        applied_inputs = $applied
        primary_inputs = $primary
        before_explicit_rebuild = $beforeTargets
        after_full_rebuild = $afterCells
        named_targets = $afterTargets
        ranges = $afterRanges
        premium_values_B9_CD115 = $premiumValues
        premium_formulas_B9_CD115 = $premiumFormulas
    }
    if ($request.rate_overrides) {
        $result.rate_overrides = @($request.rate_overrides)
        $result.rate_readback = $rateReadbacks
    }
    $json = $result | ConvertTo-Json -Depth 100
    $encoding = [System.Text.UTF8Encoding]::new($false)
    [System.IO.File]::WriteAllText($OutputPath, $json, $encoding)
} finally {
    if ($book -ne $null) {
        $book.Close($false)
    }
    if ($calculationBook -ne $null) {
        $calculationBook.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($calculationBook)
    }
    if ($excel -ne $null) {
        $excel.Quit()
    }
    if ($book -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    }
    if ($excel -ne $null) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
}

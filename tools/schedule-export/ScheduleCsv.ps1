# Checks and writes the CSV file. Used by the SQL and the FHIR export.
$ScheduleColumns = @('PatientId', 'Start', 'Machine')

function ConvertTo-ScheduleCsv([System.Data.DataTable]$Table, [string]$Delimiter, [int]$MinimumRows) {
    $names = @($Table.Columns | ForEach-Object { $_.ColumnName })
    if (($names -join '|') -ne ($ScheduleColumns -join '|')) { throw "The result must have exactly these columns: $($ScheduleColumns -join ', ')." }
    if ($Table.Rows.Count -lt $MinimumRows) { throw "The result has $($Table.Rows.Count) appointments, expected at least $MinimumRows." }
    $special = ($Delimiter + "`"").ToCharArray()
    $text = New-Object System.Text.StringBuilder
    [void]$text.Append(($ScheduleColumns -join $Delimiter)).Append("`r`n")
    $number = 0
    foreach ($row in $Table.Rows) {
        $number++
        $values = foreach ($name in $ScheduleColumns) {
            $value = ([string]$row[$name] -replace '[\r\n\t]+', ' ').Trim()
            if ($value.Length -eq 0) { throw "Row $number has no value for $name." }
            if ($name -eq 'Start') {
                $when = [datetime]::MinValue
                if (-not [datetime]::TryParseExact($value, 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture,
                        [Globalization.DateTimeStyles]::None, [ref]$when)) { throw "Row $number has no start in the form yyyy-MM-dd HH:mm." }
            }
            if ($value.IndexOfAny($special) -ge 0) { '"' + $value.Replace('"', '""') + '"' } else { $value }
        }
        [void]$text.Append(($values -join $Delimiter)).Append("`r`n")
    }
    return $text.ToString()
}

function Save-ScheduleCsv([string]$Text, [string]$Path) {
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if (-not (Test-Path -LiteralPath (Split-Path -Parent $full) -PathType Container)) { throw 'The output folder does not exist.' }
    $temporary = $full + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    try {
        [IO.File]::WriteAllText($temporary, $Text, (New-Object System.Text.UTF8Encoding($false)))
        for ($attempt = 1; ; $attempt++) {
            try {
                # Replacing in one step means that ClearPlan never reads a half-written file.
                if ([IO.File]::Exists($full)) { [IO.File]::Replace($temporary, $full, [NullString]::Value) } else { [IO.File]::Move($temporary, $full) }
                break
            }
            catch { if ($attempt -ge 5) { throw }; Start-Sleep -Milliseconds 400 }
        }
    }
    finally { if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) } }
}

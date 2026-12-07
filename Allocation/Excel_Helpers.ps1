function Release-Com($object) {
    # Excel may share one RCW across worksheet/range aliases in PowerShell.
    # Leave RCW reference counting to the CLR; never disconnect a live alias.
    # Owned workbooks are explicitly closed and owned Excel instances quit by
    # the controller's finally block, followed by managed collection.
}
function Write-RefreshError($record,[string]$context){Write-AllocationLog ('ERROR '+$context+': '+$record.Exception.Message+'; line '+$record.InvocationInfo.ScriptLineNumber)}
function Get-RangeValues($sheet,[string]$address,[string]$property='Value2') {
    $range=$null
    try {
        $range=$sheet.Range($address)
        $value=$range.GetType().InvokeMember($property,[Reflection.BindingFlags]::GetProperty,$null,$range,$null)
        # Preserve the two-dimensional SAFEARRAY as one return object.
        return ,$value
    } catch {
        Write-RefreshError $_ ('Reading '+$address)
        throw
    } finally { Release-Com $range }
}
function Convert-ExcelValue($value) {
    if ($null -eq $value) { return $null }
    $raw=$value.PSObject.BaseObject
    if ($raw -is [datetime]) { return [double]($raw.ToOADate()) }
    if ($raw -is [bool]) { return [bool]$raw }
    if ($raw -is [string]) { return [string]$raw }
    if ($raw -is [ValueType] -and $raw -is [IConvertible]) { return [Convert]::ToDouble($raw,[Globalization.CultureInfo]::InvariantCulture) }
    return [string]$raw
}
function Set-RangeValues($sheet,[string]$address,$value,[string]$property='Value2') {
    $range=$null
    try {
        $range=$sheet.Range($address)
        $payload=$null
        if ($value -is [Array]) {
            $rows=$value.GetLength(0); $columns=$value.GetLength(1)
            $payload=New-Object 'object[,]' -ArgumentList @($rows,$columns)
            $r0=$value.GetLowerBound(0);$c0=$value.GetLowerBound(1)
            for($r=0;$r -lt $rows;$r++) { for($c=0;$c -lt $columns;$c++) {
                $raw=$value.GetValue(($r+$r0),($c+$c0))
                # Empty cells already exist in the new array. Avoid a function call per blank cell.
                if ($null -ne $raw) {
                    if ($raw -is [string] -or $raw -is [double] -or $raw -is [bool]) { $clean=$raw }
                    else { $clean=Convert-ExcelValue $raw }
                    $payload.SetValue($clean,$r,$c)
                }
            } }
        } else { $payload=Convert-ExcelValue $value }
        # Bypass PowerShell's adapted Value2 setter. Send one plain VARIANT payload.
        $arguments=New-Object 'object[]' 1
        $arguments.SetValue($payload,0)
        [void]$range.GetType().InvokeMember($property,[Reflection.BindingFlags]::SetProperty,$null,$range,$arguments)
    } catch {
        Write-RefreshError $_ ('Writing '+$address)
        throw
    } finally { Release-Com $range }
}

param([switch]$Once, [string]$MisFolder)
$ErrorActionPreference = 'Stop'
$programFolder = Split-Path -Parent $MyInvocation.MyCommand.Path
Write-Host 'PCPL MIS V4 - Monthly MIS; only unvisited cases carry forward'
function Test-MisFolder([string]$folder) {
    return ((Test-Path -LiteralPath (Join-Path $folder 'Master_MIS.xlsx') -PathType Leaf) -and
            (Test-Path -LiteralPath (Join-Path $folder 'config.json') -PathType Leaf) -and
            (Test-Path -LiteralPath (Join-Path $folder 'BackOffice') -PathType Container))
}
if ($MisFolder) {
    if (-not (Test-MisFolder $MisFolder)) { throw 'The selected folder must contain Master_MIS.xlsx, config.json and BackOffice.' }
    $root = $MisFolder
} else {
    $candidateFolders = @($programFolder, (Split-Path -Parent $programFolder), (Join-Path $programFolder 'MIS'))
    $validFolders = @($candidateFolders | Select-Object -Unique | Where-Object { $_ -and (Test-MisFolder $_) })
    if ($validFolders.Count -eq 0) {
        throw 'No complete MIS folder was found beside this program or one folder above/below. Copy the two V3 files beside Master_MIS.xlsx and run PCPL_START_V3.cmd.'
    }
    if ($validFolders.Count -eq 1) { $root = $validFolders[0] }
    else {
        Write-Host 'More than one MIS copy was found. Choose the folder containing your working back-office files:'
        for ($i=0; $i -lt $validFolders.Count; $i++) { Write-Host (($i+1).ToString() + '. ' + $validFolders[$i]) }
        $choice=0
        $answer=Read-Host 'Enter the folder number'
        if (-not [int]::TryParse($answer,[ref]$choice) -or $choice -lt 1 -or $choice -gt $validFolders.Count) { throw 'No valid folder selected. No case data was changed.' }
        $root = $validFolders[($choice-1)]
    }
}
Write-Host ('Using MIS folder: ' + $root)
$controlRoot=$root

$stopFile = Join-Path $root 'STOP_REFRESH.flag'
$logFile = Join-Path $root 'Refresh.log'
$lock = $null; $excel = $null; $reader = $null; $master = $null; $tempDir = $null; $readerGuard = $null; $originalCalculation = $null
$state = @{}
$startupStage = 'Preparing shared folder'
Set-Location -LiteralPath $root

function Write-Log([string]$message) {
    $line = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + '  ' + $message
    Write-Host $line
    try { Add-Content -LiteralPath $logFile -Value $line -Encoding UTF8 } catch { Write-Warning 'Could not write Refresh.log.' }
}
function Release-Com($object) {
    if ($null -ne $object -and [Runtime.InteropServices.Marshal]::IsComObject($object)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($object)
    }
}
function Write-RefreshError($record,[string]$context) {
    $message = $record.Exception.Message
    $lines = @(
        ('Time: '+(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')),
        ('Context: '+$context),
        ('Stage: '+$script:startupStage),
        ('Error: '+$message),
        ('Exception type: '+$record.Exception.GetType().FullName),
        ('Script line: '+$record.InvocationInfo.ScriptLineNumber),
        ('Statement: '+$record.InvocationInfo.Line),
        ('Stack: '+$record.ScriptStackTrace),
        ('Full details: '+$record.ToString()),
        '----------------------------------------'
    )
    try { $lines | Add-Content -LiteralPath (Join-Path $root 'Refresh_Error.txt') -Encoding UTF8 } catch {}
    Write-Log ('ERROR '+$context+': '+$message+'; line '+$record.InvocationInfo.ScriptLineNumber)
}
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
function Convert-InputDate($value) {
    if ($value -isnot [string]) { return $value }
    $dt = [datetime]::MinValue
    $formats = [string[]]@('d.M.yy','d.M.yyyy','d-M-yy','d-M-yyyy','d/M/yy','d/M/yyyy','yyyy-MM-dd')
    if ([datetime]::TryParseExact($value.Trim(), $formats, [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::None, [ref]$dt)) { return $dt.ToOADate() }
    return $value
}
function Convert-InputTime($value) {
    if ($value -isnot [string]) { return $value }
    $s = $value.Trim().ToUpperInvariant().Replace('.', ':')
    if ($s -match '^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$') {
        $hour = [int]$Matches[1]; $minute = [int]$Matches[2]; $second = 0
        if ($Matches[3]) { $second = [int]$Matches[3] }
        $period = $Matches[4]
        if ($minute -gt 59 -or $second -gt 59 -or $hour -gt 23) { return $value }
        if ($period) {
            if ($hour -lt 1 -or $hour -gt 12) { return $value }
            $hour = $hour % 12
            if ($period -eq 'PM') { $hour += 12 }
        }
        return ($hour * 3600.0 + $minute * 60.0 + $second) / 86400.0
    }
    return $value
}
function Read-Snapshot($source, [int]$capacity) {
    $sourcePath = Join-Path $root $source.file
    if (-not (Test-Path -LiteralPath $sourcePath -PathType Leaf)) { throw "Source file missing: $($source.file)" }
    $before = Get-Item -LiteralPath $sourcePath
    $stamp = $before.LastWriteTimeUtc.Ticks.ToString() + ':' + $before.Length.ToString()
    if ($state.ContainsKey($source.owner) -and $state[$source.owner].stamp -eq $stamp) {
        return @{ unchanged = $true; saved = $before.LastWriteTime; cases = $state[$source.owner].cases }
    }
    # Read a local snapshot rather than opening or locking the operator's live file in Excel.
    $copyPath = Join-Path $tempDir ($source.owner + [IO.Path]::GetExtension([string]$source.file))
    $inputStream = $null; $outputStream = $null; $wb = $null
    try {
        $share = [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete
        $inputStream = New-Object IO.FileStream($sourcePath, [IO.FileMode]::Open, [IO.FileAccess]::Read, $share)
        $outputStream = New-Object IO.FileStream($copyPath, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None)
        $inputStream.CopyTo($outputStream)
        $outputStream.Dispose(); $outputStream = $null
        $inputStream.Dispose(); $inputStream = $null
        $after = Get-Item -LiteralPath $sourcePath
        if ($after.LastWriteTimeUtc.Ticks -ne $before.LastWriteTimeUtc.Ticks -or $after.Length -ne $before.Length) {
            throw 'File changed during read. Will retry on the next cycle.'
        }
        $wb = $reader.Workbooks.Open($copyPath, 0, $true)
        $snapshots = @(); $cases = 0
        foreach ($name in $source.sheets) {
            $sheet = $null; $target = $null; $range = $null; $headers = $null
            try {
                $sheet = $wb.Worksheets.Item([string]$name)
                $target = $master.Worksheets.Item([string]$name)
                $headers = Get-RangeValues $sheet 'A1:V1'
                $expected = Get-RangeValues $target 'A1:V1'
                for ($c = 1; $c -le 22; $c++) {
                    $headerText = [string]($headers.GetValue(1, $c))
                    $expectedText = [string]($expected.GetValue(1, $c))
                    if ($headerText -cne $expectedText) { throw "Column headings changed on $name. Restore the supplied 22-column layout." }
                }
                $lastRow = $sheet.Cells.Item($sheet.Rows.Count, 1).End(-4162).Row
                if ($lastRow -gt $capacity) { throw "$name has data beyond row $capacity. Extend workbook and controller capacity before refreshing." }
                $values = Get-RangeValues $sheet ("A2:U$capacity")
                $countRows = $capacity - 1
                $left = New-Object 'object[,]' -ArgumentList @($countRows,13)
                $right = New-Object 'object[,]' -ArgumentList @($countRows,7)
                for ($r = 1; $r -le $countRows; $r++) {
                    $referenceText = [string]($values.GetValue($r, 1))
                    $customerText = [string]($values.GetValue($r, 4))
                    $addressText = [string]($values.GetValue($r, 5))
                    $hasReference = -not [string]::IsNullOrWhiteSpace($referenceText)
                    $hasCase = (-not [string]::IsNullOrWhiteSpace($customerText)) -or (-not [string]::IsNullOrWhiteSpace($addressText))
                    if ($hasCase -and -not $hasReference) { throw "$name row $($r+1): Ref No. is missing. Enter a reference before saving." }
                    if ($hasReference) { $cases++ }
                    for ($c = 1; $c -le 13; $c++) {
                        $v = $values.GetValue($r, $c)
                        if ($v -is [string] -and $c -in @(7,8,10,11,12)) { $v = Convert-InputDate $v }
                        if ($v -is [string] -and $c -eq 9) { $v = Convert-InputTime $v }
                        $left.SetValue($v, ($r - 1), ($c - 1))
                    }
                    for ($c = 15; $c -le 21; $c++) {
                        $v = $values.GetValue($r, $c)
                        $right.SetValue($v, ($r - 1), ($c - 15))
                    }
                }
                $snapshots += @{ name = [string]$name; left = $left; right = $right; extra = (Get-RangeValues $sheet ("W2:AR$capacity")) }
            } finally { Release-Com $range; Release-Com $target; Release-Com $sheet }
        }
        return @{ unchanged = $false; saved = $before.LastWriteTime; stamp = $stamp; snapshots = $snapshots; cases = $cases }
    } finally {
        if ($wb) { $wb.Close($false); Release-Com $wb }
        if ($outputStream) { $outputStream.Dispose() }
        if ($inputStream) { $inputStream.Dispose() }
    }
}
function Apply-Snapshot($snapshot, [int]$capacity) {
    $backups = @()
    try {
        # Stage all banks for this owner first. A malformed source never partially replaces its banks.
        foreach ($item in $snapshot.snapshots) {
            $sheet = $master.Worksheets.Item($item.name)
            try { $backups += @{ name = $item.name; left = (Get-RangeValues $sheet ("A2:M$capacity")); right = (Get-RangeValues $sheet ("O2:U$capacity")); extra = (Get-RangeValues $sheet ("W2:AR$capacity")) } }
            finally { Release-Com $sheet }
        }
        foreach ($item in $snapshot.snapshots) {
            $sheet = $master.Worksheets.Item($item.name)
            try {
                Set-RangeValues $sheet ("A2:M$capacity") $item.left
                Set-RangeValues $sheet ("O2:U$capacity") $item.right
                Set-RangeValues $sheet ("W2:AR$capacity") $item.extra
                # Preserve supplied row heights; resizing all prepared rows on each import is expensive.
            } finally { Release-Com $sheet }
        }
    } catch {
        foreach ($item in $backups) {
            $sheet = $master.Worksheets.Item($item.name)
            try { Set-RangeValues $sheet ("A2:M$capacity") $item.left; Set-RangeValues $sheet ("O2:U$capacity") $item.right
                Set-RangeValues $sheet ("W2:AR$capacity") $item.extra }
            finally { Release-Com $sheet }
        }
        throw
    }
}

$monthlyModule=Join-Path $programFolder 'PCPL_MONTHLY.ps1'
if(-not(Test-Path -LiteralPath $monthlyModule)){throw 'PCPL_MONTHLY.ps1 is missing. Extract all files from the monthly update ZIP beside this program.'}
. $monthlyModule
. (Join-Path $programFolder 'Sync_Allocation_To_MIS.ps1')

try {
    $lock = New-Object IO.FileStream((Join-Path $root '.refresh.lock'), [IO.FileMode]::OpenOrCreate, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    if (Test-Path -LiteralPath $stopFile) { Remove-Item -LiteralPath $stopFile }
    $config = Get-Content -LiteralPath (Join-Path $controlRoot 'config.json') -Raw | ConvertFrom-Json
    $monthState=Initialize-MonthState $config
    $root=Resolve-MonthFolder $monthState
    $config=Get-Content -LiteralPath (Join-Path $root 'config.json') -Raw|ConvertFrom-Json
    if($config.master -ne $monthState.master){throw 'The active-month config and Master filename disagree. No data was changed.'}
    Write-Log ('Active month: '+$monthState.key+'; folder '+$root)
    $capacity = [int]$config.capacityRow
    if ($capacity -lt 2 -or $capacity -gt 100000) { throw 'Invalid configured capacity.' }
    $masterPath = Join-Path $root $config.master
    if (-not (Test-Path -LiteralPath $masterPath)) { throw 'Master_MIS.xlsx was not found beside this program.' }
    $backupDir = Join-Path $root 'Backups'
    if (-not (Test-Path -LiteralPath $backupDir)) { [void](New-Item -ItemType Directory -Path $backupDir) }
    Copy-Item -LiteralPath $masterPath -Destination (Join-Path $backupDir ('Master_before_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.xlsx'))
    $tempDir = Join-Path ([IO.Path]::GetTempPath()) ('PCPL_MIS_' + [Guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $tempDir)
    $startupStage = 'Starting Excel'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $true; $excel.DisplayAlerts = $false
    if ([double]$excel.Version -lt 14) { throw ('The master PC requires Excel 2010 or later. Detected Excel version '+$excel.Version+'. Use an Excel 2010-or-later PC to run this program.') }
    $excel.AutomationSecurity = 3; $excel.AskToUpdateLinks = $false
    $startupStage = 'Opening Master workbook'
    Write-Log ('Excel version: ' + $excel.Version)
    Write-Log ('Opening Master: ' + $masterPath)
    # Show any native Excel message rather than hiding the reason the file cannot open.
    $excel.DisplayAlerts = $true
    try { $master = $excel.Workbooks.Open([string]$masterPath, 0, $false) }
    catch {
        $detail = @(
            'PCPL MIS startup diagnostic',
            ('Stage: ' + $startupStage),
            ('Folder: ' + $root),
            ('Master file: ' + $masterPath),
            ('Excel version: ' + $excel.Version),
            ('Error: ' + $_.Exception.Message),
            ('HRESULT: 0x' + $_.Exception.HResult.ToString('X8')),
            ('Details: ' + $_.ToString()),
            'Next check: open Master_MIS.xlsx manually in Excel and report any Excel message.'
        )
        try { $detail | Set-Content -LiteralPath (Join-Path $root 'Startup_Error.txt') -Encoding UTF8 } catch {}
        throw
    } finally { $excel.DisplayAlerts = $false }

    if ($master.ReadOnly) { throw 'Master is already open or the folder is not writable. Close Master on other PCs, then restart.' }
    $startupStage = 'Starting source reader'
    $reader = New-Object -ComObject Excel.Application
    $reader.Visible = $false; $reader.DisplayAlerts = $false
    $reader.AutomationSecurity = 3; $reader.AskToUpdateLinks = $false
    $reader.EnableEvents = $false
    # Keep one empty workbook open so calculation mode can be set before any source opens.
    $readerGuard = $reader.Workbooks.Add()
    $reader.Calculation = -4135
    $reader.CalculateBeforeSave = $false
    $originalCalculation = $excel.Calculation
    Set-MonthLabels $master $monthState
    $excel.Caption='PCPL MIS - '+(Get-MonthInfo $monthState.key).label
    $master.Worksheets.Item('Abstract').Activate()
    Write-Log 'Monthly controller started. Only saved source data is imported. Keep this window and Excel open. Use STOP_MASTER.cmd to stop.'
    $startupStage = 'Refreshing saved back-office data'
    do {
        $cycleStart = Get-Date
        $status = $master.Worksheets.Item('Sync Status')
        $script:startupStage='Reading refresh interval'
        $intervalValue=Get-RangeValues $status 'B4'
        $interval=[Convert]::ToInt32($intervalValue,[Globalization.CultureInfo]::InvariantCulture)
        if ($interval -lt 15 -or $interval -gt 3600) { $interval = [int]$config.intervalSeconds }
        $hadError = $false
        try {
            $excel.ScreenUpdating = $false
            $excel.Calculation = -4135
            try {
                $script:startupStage='Synchronising Allocation into MIS'
                $bridgeMessage=Invoke-PCPLAllocationSync -ControlRoot $controlRoot -DataRoot $root
                Set-RangeValues $status 'I2' ([string]$bridgeMessage)
                Set-RangeValues $status 'I3' (Get-Date)
                $status.Range('I3').NumberFormat='dd-mm-yyyy hh:mm:ss'
            } catch {
                $hadError=$true
                Write-RefreshError $_ 'Allocation synchronisation'
                Set-RangeValues $status 'I2' ('ALLOCATION SYNC ERROR: '+$_.Exception.Message)
            }
            foreach ($source in $config.sources) {
                $r = [int]$source.statusRow
                try {
                    $script:startupStage='Reading source '+$source.owner
                    $sourceTimer = [Diagnostics.Stopwatch]::StartNew()
                    Write-Log ('Reading '+$source.owner)
                    $snapshot = Read-Snapshot $source $capacity
                    Write-Log ('Read {0} in {1:N1}s{2}' -f $source.owner,$sourceTimer.Elapsed.TotalSeconds,$(if($snapshot.unchanged){' (unchanged; file not reopened)'}else{'; importing'}))
                    Set-RangeValues $status ("C$r") $snapshot.saved
                    if (-not $snapshot.unchanged) {
                        $script:startupStage='Importing source '+$source.owner
                        Apply-Snapshot $snapshot $capacity
                        $state[$source.owner] = @{ stamp = $snapshot.stamp; cases = $snapshot.cases }
                        Set-RangeValues $status ("D$r") (Get-Date)
                        Write-Log ("Imported {0}: {1} cases; total {2:N1}s." -f $source.owner,$snapshot.cases,$sourceTimer.Elapsed.TotalSeconds)
                    }
                    Set-RangeValues $status ("E$r") 'OK'
                    Set-RangeValues $status ("F$r") $snapshot.cases
                    Set-RangeValues $status ("G$r") ('Checked ' + (Get-Date -Format 'dd-MM-yyyy HH:mm:ss'))
                } catch {
                    $hadError = $true
                    $sourceError=$_
                    Write-RefreshError $sourceError ('Source '+$source.owner)
                    try {
                        Set-RangeValues $status ("E$r") 'ERROR - old data retained'
                        Set-RangeValues $status ("G$r") $sourceError.Exception.Message
                    } catch { Write-RefreshError $_ ('Recording error status for '+$source.owner) }
                }
            }
            $script:startupStage='Updating summary formulas'
            Write-Log 'Updating summaries after all back offices.'
            $excel.Calculate()
            Set-RangeValues $status 'B5' (Get-Date)
            $next = $cycleStart.AddSeconds($interval)
            if ($next -lt (Get-Date)) { $next = (Get-Date).AddSeconds(1) }
            Set-RangeValues $status 'B6' $next
            $status.Range('B5:B6').NumberFormat = 'dd-mm-yyyy hh:mm:ss'
            $status.Range(('C9:D' + (8 + @($config.sources).Count))).NumberFormat = 'dd-mm-yyyy hh:mm:ss'
            $script:startupStage='Saving Master workbook'
            $excel.Calculation = $originalCalculation
            $master.Save()
            Write-Log ('Cycle complete in {0:N1}s.' -f ((Get-Date)-$cycleStart).TotalSeconds)
            if ($hadError) { $excel.StatusBar = 'PCPL MIS: refresh error - check Sync Status. Previous source data retained.' }
            else { $excel.StatusBar = 'PCPL MIS refreshed ' + (Get-Date -Format 'HH:mm:ss') }
        } catch {
            $hadError=$true
            Write-RefreshError $_ 'Refresh cycle; will retry'
            $next=(Get-Date).AddSeconds(10)
        } finally {
            try { if ($null -ne $originalCalculation) { $excel.Calculation = $originalCalculation } } catch {}
            finally { try{$excel.ScreenUpdating = $true}catch{}; Release-Com $status }
        }
        if((Get-Date -Format 'yyyy-MM') -ne $monthState.key){
            if($hadError){Write-Log 'Monthly switch postponed: resolve source errors shown in Sync Status first.'}
            else{
                $script:startupStage='Preparing monthly carry-forward'
                try{
                    $nextPeriod=Invoke-MonthRollover $monthState $config $capacity
                    if($nextPeriod.key -ne $monthState.key){
                        $master.Close($false);Release-Com $master;$master=$null
                        $monthState=$nextPeriod;$root=Resolve-MonthFolder $monthState
                        $config=Get-Content -LiteralPath (Join-Path $root 'config.json') -Raw|ConvertFrom-Json
                        $masterPath=Join-Path $root $monthState.master
                        $script:startupStage='Opening new monthly Master'
                        $master=$excel.Workbooks.Open([string]$masterPath,0,$false)
                        if($master.ReadOnly){throw 'New monthly Master opened read-only. Close other copies and restart.'}
                        $state=@{}
                        $excel.Caption='PCPL MIS - '+(Get-MonthInfo $monthState.key).label
                        $master.Worksheets.Item('Abstract').Activate()
                        Write-Log ('Now using '+$masterPath)
                    }
                }catch{
                    Write-RefreshError $_ 'Monthly switch postponed'
                    # A fully staged/published transaction must be recovered before old files are imported again.
                    if((Test-Path -LiteralPath (Join-Path $controlRoot 'Month_Transition.json')) -or $null -eq $master -or $script:startupStage -eq 'Opening new monthly Master'){throw}
                    $excel.StatusBar='PCPL MIS: monthly switch waiting. Save and close all back-office files; check Refresh.log.'
                }
            }
        }
        if ($Once) { break }
        while ((Get-Date) -lt $next -and -not (Test-Path -LiteralPath $stopFile)) {
            Start-Sleep -Seconds 1
            # Detect a user closing the master instead of silently starting a new workbook.
            $null = $master.Name
        }
    } while (-not (Test-Path -LiteralPath $stopFile))
    Write-Log 'Refresh stopped. Saved Master remains available.'
} catch {
    Write-RefreshError $_ 'Controller stopped'
    Write-Log ('STOPPED at ' + $startupStage + ': ' + $_.Exception.Message)
    Write-Host 'Send Refresh_Error.txt from MIS_FRESH if refresh still fails. It includes the exact failing line.'
    Write-Host 'If Startup_Error.txt was created in MIS, send that file too.'
    Write-Host 'Resolve the issue above, then run PCPL_START_V3.cmd again.'
    if (-not $Once) { [void](Read-Host 'Press Enter to close') }
    exit 1
} finally {
    if ($master) { try { $master.Close($false) } catch {}; Release-Com $master }
    if ($readerGuard) { try { $readerGuard.Close($false) } catch {}; Release-Com $readerGuard }
    if ($reader) { try { $reader.Quit() } catch {}; Release-Com $reader }
    if ($excel) { try { $excel.Quit() } catch {}; Release-Com $excel }
    if ($lock) { $lock.Dispose() }
    if ($tempDir -and (Test-Path -LiteralPath $tempDir)) { Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

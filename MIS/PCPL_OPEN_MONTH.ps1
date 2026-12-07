param([ValidateSet('Folder','BackOffice')][string]$Mode='Folder')
$ErrorActionPreference='Stop'
try {
    $base=Split-Path -Parent $MyInvocation.MyCommand.Path
    $statePath=Join-Path $base 'Month_State.json'
    if(-not(Test-Path -LiteralPath $statePath)){throw 'Start PCPL_START_V3.cmd on the master PC first to initialise monthly MIS.'}
    $state=Get-Content -LiteralPath $statePath -Raw|ConvertFrom-Json
    if(Test-Path -LiteralPath (Join-Path $base 'Month_Transition.json')){throw 'Monthly switch is being completed. Wait for the master controller to show the new month.'}
    if($state.key -ne (Get-Date -Format 'yyyy-MM')){throw 'The monthly switch is waiting. Save and close all old back-office files, then let the master controller create the new month.'}
    $folder=[IO.Path]::GetFullPath((Join-Path $base ([string]$state.folder)))
    $basePath=[IO.Path]::GetFullPath($base).TrimEnd([IO.Path]::DirectorySeparatorChar)
    if($folder -ne $basePath -and -not $folder.StartsWith(($basePath+[IO.Path]::DirectorySeparatorChar),[StringComparison]::OrdinalIgnoreCase)){throw 'Invalid active-month folder.'}
    if($Mode -eq 'Folder'){
        Start-Process -FilePath 'explorer.exe' -ArgumentList ('"'+$folder+'"')
    }else{
        $config=Get-Content -LiteralPath (Join-Path $folder 'config.json') -Raw|ConvertFrom-Json
        $sources=@($config.sources)
        Write-Host ('PCPL MIS - '+$state.key)
        for($i=0;$i -lt $sources.Count;$i++){Write-Host (($i+1).ToString()+'. '+$sources[$i].owner)}
        $choice=0;$answer=Read-Host 'Enter your back-office number'
        if(-not[int]::TryParse($answer,[ref]$choice) -or $choice -lt 1 -or $choice -gt $sources.Count){throw 'No valid back office selected.'}
        $path=[IO.Path]::GetFullPath((Join-Path $folder $sources[($choice-1)].file))
        if(-not $path.StartsWith(($folder+[IO.Path]::DirectorySeparatorChar),[StringComparison]::OrdinalIgnoreCase)){throw 'Invalid back-office file path.'}
        if(-not(Test-Path -LiteralPath $path -PathType Leaf)){throw 'Current back-office workbook was not found.'}
        Start-Process -FilePath $path
    }
}catch{Write-Host $_.Exception.Message;exit 1}

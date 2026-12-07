$ErrorActionPreference='Stop'
$base=Split-Path -Parent $MyInvocation.MyCommand.Path
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
try{& (Join-Path $base 'Setup_Mumbai.ps1')}catch{[void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'PCPL setup');exit 1}
$script:base=$base
function RunFile([string]$relative){$p=Join-Path $script:base $relative;if(-not(Test-Path -LiteralPath $p)){throw ('File missing: '+$p)};Start-Process -FilePath $p -WorkingDirectory (Split-Path -Parent $p)}
function Folder([string]$relative){$p=Join-Path $script:base $relative;[void](New-Item -ItemType Directory -Path $p -Force);Start-Process explorer.exe -ArgumentList ('"'+$p+'"')}
function Safe($action){try{& $action}catch{[void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'PCPL Mumbai HO')}}
$form=New-Object Windows.Forms.Form
$form.Text='PCPL | Mumbai Head Office';$form.Size=New-Object Drawing.Size(900,740);$form.MinimumSize=$form.Size;$form.MaximumSize=$form.Size;$form.StartPosition='CenterScreen';$form.BackColor=[Drawing.Color]::FromArgb(242,246,244);$form.Font=New-Object Drawing.Font('Segoe UI',10)
$logo=New-Object Windows.Forms.PictureBox;$logo.Location=New-Object Drawing.Point(28,22);$logo.Size=New-Object Drawing.Size(96,96);$logo.SizeMode='Zoom';$logo.Image=[Drawing.Image]::FromFile((Join-Path $base 'Branding\PCPL_Logo.png'));$form.Controls.Add($logo)
function Label($text,$x,$y,$width,$height,$size,$bold){$l=New-Object Windows.Forms.Label;$l.Text=$text;$l.Location=New-Object Drawing.Point($x,$y);$l.Size=New-Object Drawing.Size($width,$height);$l.Font=New-Object Drawing.Font('Segoe UI',$size,$(if($bold){[Drawing.FontStyle]::Bold}else{[Drawing.FontStyle]::Regular}));$form.Controls.Add($l)}
function Button($text,$x,$y,$width,$action){$b=New-Object Windows.Forms.Button;$b.Text=$text;$b.Location=New-Object Drawing.Point($x,$y);$b.Size=New-Object Drawing.Size($width,44);$b.BackColor=[Drawing.Color]::White;$b.FlatStyle='Flat';$b.FlatAppearance.BorderColor=[Drawing.Color]::FromArgb(180,202,190);$b.Add_Click($action);$form.Controls.Add($b)}
Label 'Patwardhan Consultant Pvt Ltd' 145 28 700 35 23 $true
Label 'VALUERS AND APPRAISALS' 148 68 640 25 11 $false
Label 'Mumbai Head Office' 148 95 640 25 12 $true
Label 'Master PC' 28 145 820 26 14 $true
Button 'Start Allocation + MIS + monthly reports' 28 180 550 {Safe {RunFile 'START_ALL.cmd'}}
Button 'Stop all controllers' 596 180 250 {Safe {RunFile 'STOP_ALL.cmd'}}
Label 'Back office' 28 247 790 28 14 $true
$office=New-Object Windows.Forms.ComboBox;$office.Location=New-Object Drawing.Point(28,285);$office.Size=New-Object Drawing.Size(230,30);$office.DropDownStyle='DropDownList';[void]$office.Items.AddRange(@('NOVITA','SUMIT','ANKIT','PRATHAM','GEETANJALI','BHAVESH KOTRIK'));$office.SelectedIndex=0;$form.Controls.Add($office)
Button 'Open Allocation' 278 279 270 {Safe {$name=([string]$office.SelectedItem).Replace(' ','_');RunFile ('Allocation\START_'+$name+'.cmd')}}
Button 'Open current MIS' 569 279 277 {Safe {
 $m=Join-Path $script:base 'MIS';$state=Get-Content -LiteralPath (Join-Path $m 'Month_State.json') -Raw|ConvertFrom-Json
 if(Test-Path -LiteralPath (Join-Path $m 'Month_Transition.json')){throw 'Monthly switch in progress. Save and close the old MIS workbooks and wait for the master to finish.'}
 if($state.key -ne (Get-Date -Format 'yyyy-MM')){throw 'Start the MIS master first. Close old MIS back-office files so November/current month can be prepared.'}
 $dataRoot=Join-Path $m $state.folder;$c=Get-Content -LiteralPath (Join-Path $dataRoot 'config.json') -Raw|ConvertFrom-Json;$source=@($c.sources|Where-Object {$_.owner -eq [string]$office.SelectedItem});if($source.Count -ne 1){throw 'Back office not configured.'};Start-Process -FilePath (Join-Path $dataRoot $source[0].file)
}}
Label 'Read-only master views' 28 353 790 28 14 $true
Button 'View Allocation Master' 28 391 395 {Safe {RunFile 'Allocation\START_READONLY_MASTER.cmd'}}
Button 'View MIS Master' 443 391 403 {Safe {RunFile 'MIS\OPEN_READONLY_MASTER.cmd'}}
Label 'Monthly reports' 28 465 790 28 14 $true
Button 'Allocation by month' 28 503 260 {Safe {Folder 'Allocation\Month_Wise'}}
Button 'MIS by month + charts' 307 503 260 {Safe {Folder 'MIS\Month_Wise'}}
Button 'Refresh monthly reports' 586 503 260 {Safe {RunFile 'Reports\START_MONTH_WISE.cmd'}}
Button 'Backup complete folder now' 28 581 395 {Safe {RunFile 'RUN_BACKUP_NOW.cmd'}}
Button 'Instructions' 443 581 403 {Safe {RunFile 'READ_ME_FIRST.txt'}}
Label 'Enter data in live Allocation / MIS. Monthly reports contain saved data and retain the source records.' 28 646 820 38 10 $false
try{[void]$form.ShowDialog()}finally{$logo.Image.Dispose();$form.Dispose()}

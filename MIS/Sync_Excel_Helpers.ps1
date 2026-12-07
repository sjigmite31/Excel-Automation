function Log([string]$text){Write-Host ((Get-Date -Format 'HH:mm:ss')+' '+$text)}
function Read-Cells($sheet,[string]$address,[string]$property='Value2'){
 $range=$sheet.Range($address)
 $value=$range.GetType().InvokeMember($property,[Reflection.BindingFlags]::GetProperty,$null,$range,$null)
 return ,$value
}
function Write-Cells($sheet,[string]$address,$value,[string]$property='Value2'){
 $range=$sheet.Range($address);$arguments=New-Object 'object[]' 1
 $arguments.SetValue($value,0)
 [void]$range.GetType().InvokeMember($property,[Reflection.BindingFlags]::SetProperty,$null,$range,$arguments)
}
function Sheet-Exists($workbook,[string]$name){
 foreach($sheet in $workbook.Worksheets){if($sheet.Name -ceq $name){return $true}}
 return $false
}
function Matrix-Hash($matrix){
 $text=New-Object Text.StringBuilder
 foreach($v in $matrix){
  if($null -eq $v){[void]$text.Append('N;');continue}
  $s=[Convert]::ToString($v,[Globalization.CultureInfo]::InvariantCulture)
  [void]$text.Append($v.GetType().FullName+':'+$s.Length+':'+$s+';')
 }
 $sha=[Security.Cryptography.SHA256]::Create()
 try{return [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($text.ToString())))}finally{$sha.Dispose()}
}
function Capture-Inputs($workbook,$banks,[int]$capacity){
 $result=@{}
 foreach($name in $banks){
  $s=$workbook.Worksheets.Item([string]$name)
  $left=Read-Cells $s ('A2:M'+$capacity) 'Formula';$right=Read-Cells $s ('O2:U'+$capacity) 'Formula'
  $v=Read-Cells $s ('A2:A'+$capacity);$count=0
  foreach($entry in $v){if(-not [string]::IsNullOrWhiteSpace([string]$entry)){$count++}}
  $result[[string]$name]=[pscustomobject]@{left=(Matrix-Hash $left);right=(Matrix-Hash $right);count=$count}
 }
 return $result
}
function Assert-Inputs($workbook,$before,[int]$capacity){
 $after=Capture-Inputs $workbook @($before.Keys) $capacity
 foreach($name in $before.Keys){
  if($before[$name].left -cne $after[$name].left -or $before[$name].right -cne $after[$name].right -or $before[$name].count -ne $after[$name].count){throw ('Existing case inputs changed on '+$name+'. Staged update was not published.')}
 }
}
function Put-Formula($sheet,[string]$cell,[string]$formula){Write-Cells $sheet $cell $formula 'Formula'}
function Retarget-Row($sheet,[int]$row,[string]$firstCol,[string]$lastCol,[string]$oldBank,[string]$newBank){
 $range=$firstCol+$row+':'+$lastCol+$row;$f=Read-Cells $sheet $range 'Formula'
 $oldQuoted="'"+$oldBank.Replace("'","''")+"'!";$newQuoted="'"+$newBank.Replace("'","''")+"'!"
 for($r=$f.GetLowerBound(0);$r -le $f.GetUpperBound(0);$r++){
  for($c=$f.GetLowerBound(1);$c -le $f.GetUpperBound(1);$c++){
   $value=$f.GetValue($r,$c)
   if($value -is [string] -and $value.StartsWith('=')){
    $value=$value.Replace($oldQuoted,$newQuoted)
    # Unquoted references are valid only for simple worksheet names.
    if($oldBank -match '^[A-Za-z_][A-Za-z0-9_]*$'){$value=[regex]::Replace($value,('(?<![A-Za-z0-9_''\]])'+[regex]::Escape($oldBank)+'!'),[Text.RegularExpressions.MatchEvaluator]{param($m) $newQuoted})}
    $f.SetValue($value,$r,$c)
   }
  }
 }
 Write-Cells $sheet $range $f 'Formula'
}
function New-BlankBank($workbook,[string]$template,[string]$name,[int]$capacity){
 if(Sheet-Exists $workbook $name){return}
 $donor=$workbook.Worksheets.Item($template)
 [void]$donor.Copy([Type]::Missing,$workbook.Worksheets.Item($workbook.Worksheets.Count))
 $s=$workbook.Worksheets.Item($workbook.Worksheets.Count);$s.Name=$name
 $s.Range('A2:M'+$capacity).ClearContents()|Out-Null
 $s.Range('O2:U'+$capacity).ClearContents()|Out-Null
 $s.Range('A2:M'+$capacity).Hyperlinks.Delete()
 $s.Range('O2:U'+$capacity).Hyperlinks.Delete()
 # Retain the donor's TAT formulas and fill them for the entire prepared capacity.
 if(-not $s.Range('N2').HasFormula -or -not $s.Range('V2').HasFormula){throw ('TAT template formulas missing in '+$template)}
  # A new bank uses Ref No. (A), rather than a donor's optional bank reference, as its case key.
  foreach($column in @('N','V')){
   $formula=[string]$s.Range($column+'2').Formula
   $s.Range($column+'2').Formula=($formula -replace '^=IF\(B2=', '=IF(A2=')
  }
 [void]$s.Range('N2:N'+$capacity).FillDown();[void]$s.Range('V2:V'+$capacity).FillDown()
  # Give new sheets three valid native rules covering their full capacity.
  $colors=@(13888217,13421812,15132390)
  try{for($i=1;$i -le 3;$i++){$colors[$i-1]=[int]$donor.Range('V24').FormatConditions.Item($i).Interior.Color}}catch{}
  $rules=$s.Range('V2:V'+$capacity).FormatConditions;$rules.Delete()
  $formulas=@('=$V2="Within TAT"','=$V2="Out of TAT - PCPL"','=AND($A2<>"",$V2<>"Within TAT",$V2<>"Out of TAT - PCPL")')
  for($i=0;$i -lt 3;$i++){$rule=$rules.Add(2,[Type]::Missing,$formulas[$i]);$rule.Interior.Color=$colors[$i]}
}
function Update-Summaries($workbook,$banks,[int]$capacity,[string]$title){
 $a=$workbook.Worksheets.Item('Abstract');$tat=$workbook.Worksheets.Item('TAT Summary');$charts=$workbook.Worksheets.Item('Bank TAT Charts')
 $old=0
 for($r=2;$r -lt 500;$r++){
  $name=[string]$a.Cells.Item($r,2).Value2
  if($name -eq 'GRAND TOTAL'){break}
  if([string]::IsNullOrWhiteSpace($name)){throw 'Unexpected blank row in bank Abstract.'}
  $old++
 }
 $count=@($banks).Count;$delta=$count-$old
 if($count -lt 1 -or $delta -lt 0){throw 'Bank summary would remove historical banks. Update stopped.'}
 $templateName=[string]$a.Range('B2').Value2
 if($delta -gt 0){
  $first=$old+2;$last=$first+$delta-1
  [void]$a.Range('A'+$first+':L'+$last).EntireRow.Insert()
  $first=$old+7;$last=$first+$delta-1
  # Inserting native rows also updates all references to the existing TAT assumptions.
  [void]$tat.Range('A'+$first+':K'+$last).EntireRow.Insert()
 }
 for($i=0;$i -lt $count;$i++){
  $copiedBank=$templateName;if($i -gt 0){$copiedBank=[string]$banks[0]}
  $r=$i+2
  if($r -ne 2){[void]$a.Range('A2:L2').Copy($a.Range('A'+$r+':L'+$r))}
  Retarget-Row $a $r 'C' 'L' $copiedBank ([string]$banks[$i])
  Write-Cells $a ('A'+$r) ($i+1);Write-Cells $a ('B'+$r) ([string]$banks[$i])
  $r=$i+7
  if($r -ne 7){[void]$tat.Range('B7:K7').Copy($tat.Range('B'+$r+':K'+$r))}
  Retarget-Row $tat $r 'C' 'K' $copiedBank ([string]$banks[$i])
  Write-Cells $tat ('B'+$r) ([string]$banks[$i])
  $r=$i+5
  if($r -ne 5){[void]$charts.Range('B5:E5').Copy($charts.Range('B'+$r+':E'+$r))}
  Retarget-Row $charts $r 'C' 'E' $copiedBank ([string]$banks[$i])
  Write-Cells $charts ('B'+$r) ([string]$banks[$i])
 }
 $total=$count+2;Write-Cells $a ('B'+$total) 'GRAND TOTAL'
 foreach($col in @('C','D','E','F','G','H','I','J','K','L')){Put-Formula $a ($col+$total) ('=SUM('+$col+'2:'+$col+($total-1)+')')}
 if($a.AutoFilterMode){$a.AutoFilterMode=$false};[void]$a.Range('A1:L'+($count+1)).AutoFilter()
 $total=$count+7;$last=$total-1;Write-Cells $tat ('B'+$total) 'Total'
 foreach($col in @('C','D','E','F','G','H','I')){Put-Formula $tat ($col+$total) ('=SUM('+$col+'7:'+$col+$last+')')}
 Put-Formula $tat ('J'+$total) ('=IF(SUM(K7:K'+$last+')=0,"",SUMPRODUCT(J7:J'+$last+',K7:K'+$last+')/SUM(K7:K'+$last+'))')
 $within=$count+11;$outside=$within+1;$unclassified=$within+2
 Put-Formula $tat ('C'+$within) ("=SUM('Bank TAT Charts'!C5:C"+($count+4)+')')
 Put-Formula $tat ('C'+$outside) ("=SUM('Bank TAT Charts'!D5:D"+($count+4)+')')
 Put-Formula $tat ('C'+$unclassified) ('=C'+$total+'-C'+$within+'-C'+$outside)
 Write-Cells $tat 'B2' ($title+' - TAT Summary');Write-Cells $charts 'B2' ($title+' - Bank-wise TAT')
 if($charts.ChartObjects().Count -lt 1 -or $tat.ChartObjects().Count -lt 1){throw 'An existing TAT chart is missing. Update stopped.'}
 [void]$charts.ChartObjects(1).Chart.SetSourceData($charts.Range('B4:E'+($count+4)),2)
 $series=$tat.ChartObjects(1).Chart.SeriesCollection(1)
 $series.XValues=$tat.Range('B'+$within+':B'+$unclassified);$series.Values=$tat.Range('C'+$within+':C'+$unclassified)
}

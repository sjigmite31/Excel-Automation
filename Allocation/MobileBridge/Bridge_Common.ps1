# Windows PowerShell 5.1. No external modules required.
function Write-PCPLJson([string]$Path,$Value){
 if([string]::IsNullOrWhiteSpace($Path)){throw 'A JSON destination path is required'}
 $Path=[IO.Path]::GetFullPath($Path)
 $folder=Split-Path -Parent $Path;[void][IO.Directory]::CreateDirectory($folder)
 $tag=[guid]::NewGuid().ToString('N');$temp=$Path+'.'+$tag+'.tmp';$previous=$Path+'.'+$tag+'.previous';$completed=$false
 try{
  [IO.File]::WriteAllText($temp,($Value|ConvertTo-Json -Depth 60),[Text.UTF8Encoding]::new($false))
  if([IO.File]::Exists($Path)){
   # Windows PowerShell 5.1 may bind a null File.Replace backup argument as an
   # empty path. Always supply a real, same-directory backup filename.
   [IO.File]::Replace($temp,$Path,$previous)
  }else{[IO.File]::Move($temp,$Path)}
  $completed=$true
 }finally{
  if([IO.File]::Exists($temp)){[IO.File]::Delete($temp)}
  if($completed -and [IO.File]::Exists($previous)){[IO.File]::Delete($previous)}
 }
}
function Read-PCPLMap([string]$Path){
 $map=@{};if(Test-Path -LiteralPath $Path){$obj=Get-Content -LiteralPath $Path -Raw -Encoding UTF8|ConvertFrom-Json;foreach($p in $obj.PSObject.Properties){$map[$p.Name]=$p.Value}};return $map
}
function Get-PCPLHash([string]$Text){$hash=[Security.Cryptography.SHA256]::Create();try{return ([BitConverter]::ToString($hash.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text)))).Replace('-','').ToLowerInvariant()}finally{$hash.Dispose()}}
function Get-PCPLMobile($Value){$s=([string]$Value)-replace '[^0-9]','';if($s.Length -eq 12 -and $s.StartsWith('91')){$s=$s.Substring(2)};if($s.Length -eq 10){return $s};return ''}
function Get-PCPLIsoDate($Value){
 if($null -eq $Value -or [string]::IsNullOrWhiteSpace([string]$Value)){return ''}
 $n=0.0;if([double]::TryParse([string]$Value,[Globalization.NumberStyles]::Float,[Globalization.CultureInfo]::InvariantCulture,[ref]$n) -and $n -gt 10000 -and $n -lt 100000){return [datetime]::FromOADate($n).ToString('yyyy-MM-dd')}
 $d=[datetime]::MinValue;$formats=[string[]]@('yyyy-MM-dd','d-M-yyyy','d-M-yy','d/M/yyyy','d/M/yy','d.M.yyyy','d.M.yy')
 if([datetime]::TryParseExact(([string]$Value).Trim(),$formats,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::None,[ref]$d)){return $d.ToString('yyyy-MM-dd')};return ''
}
function Copy-PCPLShared([string]$From,[string]$To){
 $before=Get-Item -LiteralPath $From;$stamp=$before.LastWriteTimeUtc.Ticks;$length=$before.Length;$inputStream=$null;$outputStream=$null
 try{$inputStream=[IO.File]::Open($From,[IO.FileMode]::Open,[IO.FileAccess]::Read,([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete));$outputStream=[IO.File]::Create($To);$inputStream.CopyTo($outputStream)}finally{if($outputStream){$outputStream.Dispose()};if($inputStream){$inputStream.Dispose()}}
 $after=Get-Item -LiteralPath $From;if($stamp -ne $after.LastWriteTimeUtc.Ticks -or $length -ne $after.Length){throw 'Workbook changed during snapshot; retry after saving.'}
}
function Read-PCPLZipXml($Zip,[string]$Name){
 $entry=$Zip.GetEntry($Name);if(-not $entry){throw ('Workbook part missing: '+$Name)}
 $stream=$entry.Open();$settings=[Xml.XmlReaderSettings]::new();$settings.DtdProcessing=[Xml.DtdProcessing]::Prohibit;$settings.XmlResolver=$null;$reader=$null
 try{$reader=[Xml.XmlReader]::Create($stream,$settings);$xml=[Xml.XmlDocument]::new();$xml.XmlResolver=$null;$xml.Load($reader);return ,$xml}finally{if($reader){$reader.Dispose()};$stream.Dispose()}
}
function Read-PCPLAllocation([string]$Root,$Config,$Source){
 Add-Type -AssemblyName System.IO.Compression.FileSystem
 $temp=Join-Path ([IO.Path]::GetTempPath()) ('PCPL_Mobile_'+[guid]::NewGuid().ToString('N')+'.xlsx');$zip=$null
 try{
  Copy-PCPLShared (Join-Path $Root $Source.file) $temp;$zip=[IO.Compression.ZipFile]::OpenRead($temp)
  $workbook=Read-PCPLZipXml $zip 'xl/workbook.xml';$sheet=@($workbook.DocumentElement.sheets.sheet|Where-Object {$_.name -eq 'Allocation'})
  if($sheet.Count -ne 1){throw 'Allocation sheet missing'}
  $relId=$sheet[0].GetAttribute('id','http://schemas.openxmlformats.org/officeDocument/2006/relationships');$rels=Read-PCPLZipXml $zip 'xl/_rels/workbook.xml.rels'
  $rel=@($rels.DocumentElement.Relationship|Where-Object {$_.Id -eq $relId})
  if($rel.Count -ne 1){throw 'Allocation worksheet relationship missing'}
  $target=[string]$rel[0].Target;$part=([Uri]::new([Uri]'https://local/xl/workbook.xml',$target)).AbsolutePath.TrimStart('/')
  $shared=New-Object 'Collections.Generic.List[string]'
  if($zip.GetEntry('xl/sharedStrings.xml')){$strings=Read-PCPLZipXml $zip 'xl/sharedStrings.xml';foreach($si in $strings.DocumentElement.si){$shared.Add([string]$si.InnerText)}}
  $xml=Read-PCPLZipXml $zip $part;$grid=@{}
  foreach($row in $xml.DocumentElement.sheetData.row){$rn=[int]$row.r;if($rn -gt ([int]$Config.capacity+1)){continue};$values=New-Object 'object[]' 34
   foreach($cell in $row.c){$letters=([string]$cell.r)-replace '[0-9]','';$col=0;foreach($ch in $letters.ToCharArray()){$col=$col*26+([int]$ch-64)};if($col -lt 1 -or $col -gt 34){continue}
    $value=[string]$cell.v;if($cell.t -eq 's'){if($value -notmatch '^\d+$' -or [int]$value -ge $shared.Count){throw 'Invalid shared-string reference'};$value=$shared[[int]$value]}elseif($cell.t -eq 'inlineStr'){$value=[string]$cell.is.InnerText};$values[$col-1]=$value
   };$grid[$rn]=$values
  }
  if(-not $grid.ContainsKey(1)){throw 'Workbook headings missing'};for($c=0;$c -lt 34;$c++){if([string]$grid[1][$c] -cne [string]$Config.headers[$c]){throw ('Unexpected heading at column '+($c+1))}}
  foreach($rn in @($grid.Keys|Sort-Object)){if($rn -eq 1){continue};$v=$grid[$rn];if(-not($v[1] -or $v[2] -or $v[4] -or $v[5])){continue}
   $f=[ordered]@{caseId=([string]$v[24]).Trim();customer=([string]$v[4]).Trim();bank=([string]$v[23]).Trim();address=([string]$v[5]).Trim();engineerMobile=(Get-PCPLMobile $v[15]);ref=([string]$v[2]).Trim();contact=([string]$v[8]).Trim();contactPerson=([string]$v[7]).Trim();caseType=([string]$v[3]).Trim();visitDate=(Get-PCPLIsoDate $v[12])}
   [pscustomobject]@{owner=[string]$Source.owner;row=$rn;fields=$f;signature=(Get-PCPLHash ($f|ConvertTo-Json -Compress));status=([string]$v[25]).Trim().ToUpperInvariant();dataReceived=([string]$v[16]).Trim().ToUpperInvariant()}
  }
 }finally{if($zip){$zip.Dispose()};if(Test-Path -LiteralPath $temp){Remove-Item -LiteralPath $temp -Force}}
}
function Get-PCPLReturnIdentity($Visit,$ExpectedMobile){
 # Read the server-attested submitting account directly. Do not infer ownership
 # from an engineer display name or a separately enumerated account-list response.
 $sender=Get-PCPLMobile ([string]$Visit.submittedByMobile)
 $expected=Get-PCPLMobile ([string]$ExpectedMobile)
 return [pscustomobject]@{sender=$sender;expected=$expected;matched=([bool]$sender -and [bool]$expected -and $sender -ceq $expected)}
}
function Get-PCPLFolderName([string]$Value,[int]$Maximum=60){
 $name=($Value -replace '[<>:"/\\|?*\x00-\x1f]','_').Trim().TrimEnd([char[]]' .')
 if(-not $name){$name='Not available'}
 if($name -match '^(?i:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)'){$name='_'+$name}
 if($name.Length -gt $Maximum){$name=$name.Substring(0,$Maximum).TrimEnd([char[]]' .')}
 return $name
}
function Get-PCPLVisitRelativeFolder($Visit){
 $id=[string]$Visit.id
 if($id -notmatch '^[A-Za-z0-9_-]{8,80}$' -or [int]$Visit.revision -lt 1){throw 'Invalid visit identity for folder layout'}
 $date=Get-PCPLIsoDate $Visit.fields.visitDate;if(-not $date){throw 'A valid visit date is required for the month folder'}
 $month=$date.Substring(0,7)
 $engineer=Get-PCPLFolderName ([string]$Visit.fields.engineer) 34
 $caseLabel=Get-PCPLFolderName (([string]$Visit.fields.caseId)+' - '+([string]$Visit.fields.customer)) 58
 $caseLabel+='_'+(Get-PCPLHash ([string]$Visit.fields.caseId)).Substring(0,8)
 $visitLabel='Visit_'+(Get-PCPLHash $id).Substring(0,16)
 return ($month+'\'+$engineer+'\'+$caseLabel+'\'+$visitLabel+'\revision_'+[int]$Visit.revision)
}
function Get-PCPLVisitPath($Packet,[string]$AllocationRoot,[string]$SharedAllocationRoot='',[string]$VisitRoot=''){
 if($Packet.storageLayout -eq 'month-engineer-case-v1' -and $Packet.storageRelative){
  $relative=[string]$Packet.storageRelative
  $parts=@($relative -split '[\\/]')
  if($parts.Count -ne 5 -or $parts[0] -notmatch '^\d{4}-(0[1-9]|1[0-2])$' -or $parts[3] -notmatch '^Visit_[0-9a-f]{16}$' -or $parts[4] -notmatch '^revision_[1-9][0-9]*$'){throw 'Invalid visit folder layout'}
  foreach($part in $parts){if(-not $part -or $part -in @('.','..') -or $part -match '[<>:"|?*\x00-\x1f]'){throw 'Invalid visit folder component'}}
  if($VisitRoot){return Join-Path $VisitRoot ($parts -join '\')}
  return [string]$Packet.folder
 }
 $relative='';$pattern='Site_Visits[\\/][A-Za-z0-9_-]{8,80}[\\/]revision_[0-9]+'
 if([string]$Packet.folderRelative -match ('^'+$pattern+'$')){$relative=[string]$Packet.folderRelative}
 elseif([string]$Packet.folder -match ('[\\/]('+ $pattern +')$')){$relative=$Matches[1]}
 if($relative){$relative=$relative.Replace('/','\');$root=$AllocationRoot;if($SharedAllocationRoot){$root=$SharedAllocationRoot};return Join-Path $root $relative}
 return [string]$Packet.folder
}

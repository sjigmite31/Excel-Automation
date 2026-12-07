# Isolated Windows self-test. Uses temporary files and fake Excel objects only.
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'Apply_Visit_Returns.ps1')
Add-Type -TypeDefinition @'
using System;
namespace PCPLBridgeTest {
 public class Cell {
  private Grid grid; private int row,col;
  public Cell(Grid g,int r,int c){grid=g;row=r;col=c;}
  public object Value2 {get{return grid.Values[row,col];}set{grid.Values[row,col]=value;}}
  public string NumberFormat {get;set;}
 }
 public class Grid {
  public object[,] Values=(object[,])Array.CreateInstance(typeof(object),new int[]{500,34},new int[]{1,1});
  public Cell Item(int r,int c){return new Cell(this,r-1,c);}
 }
 public class RangeData {public object[,] Value2 {get;set;}}
 public class Sheet {
  public Grid Cells=new Grid();
  public RangeData Range(string address){return new RangeData{Value2=Cells.Values};}
 }
 public class Book {public bool Saved=true;public string FullName;public int Saves=0;public void Save(){Saves++;Saved=true;}}
}
'@
function Assert-PCPL($Condition,[string]$Message){if(-not $Condition){throw ('Self-test failed: '+$Message)}}
$testRoot=Join-Path ([IO.Path]::GetTempPath()) ('PCPL Bridge Test '+[guid]::NewGuid().ToString('N'))
try{
 [void][IO.Directory]::CreateDirectory($testRoot)
 $jsonTest=Join-Path $testRoot 'state with spaces.json';Write-PCPLJson $jsonTest @{revision=1;value='first'};Write-PCPLJson $jsonTest @{revision=2;value='second'}
 $saved=Get-Content -LiteralPath $jsonTest -Raw -Encoding UTF8|ConvertFrom-Json;Assert-PCPL ($saved.revision -eq 2 -and $saved.value -eq 'second') 'repeated atomic JSON replacement in a path containing spaces'
 Assert-PCPL (@(Get-ChildItem -LiteralPath $testRoot -Filter '*.previous').Count -eq 0) 'successful replacement must clean its temporary backup'
 $bridge=Join-Path $testRoot 'MobileBridge';[void][IO.Directory]::CreateDirectory((Join-Path $bridge 'Inbox'));$photos=Join-Path $testRoot 'Site_Visits\qa-visit-0001\revision_1';[void][IO.Directory]::CreateDirectory($photos)
 $identity=Get-PCPLReturnIdentity ([pscustomobject]@{submittedByMobile='9000000001'}) '+91 90000 00001';Assert-PCPL $identity.matched 'direct server sender mobile must match registered Allocation mobile'
 $wrong=Get-PCPLReturnIdentity ([pscustomobject]@{submittedByMobile='9000000002'}) '9000000001';Assert-PCPL (-not $wrong.matched) 'different submitting account must remain blocked'
 $unknown=Get-PCPLReturnIdentity ([pscustomobject]@{engineer='Same Name'}) '9000000001';Assert-PCPL (-not $unknown.matched) 'display name alone must never establish sender identity'
 $book=New-Object PCPLBridgeTest.Book;$book.FullName=Join-Path $testRoot 'QA.xlsx';[IO.File]::WriteAllText($book.FullName,'fake workbook for backup test only')
 $sheet=New-Object PCPLBridgeTest.Sheet;$sheet.Cells.Item(2,25).Value2='QA-CASE-001';$sheet.Cells.Item(2,16).Value2='9000000001';$sheet.Cells.Item(2,26).Value2='VISIT PENDING';$sheet.Cells.Item(2,5).Value2='Keep original customer';$sheet.Cells.Item(2,19).Value2='Keep maker'
 $packet=@{caseId='QA-CASE-001';visitId='qa-visit-0001';revision=1;visitDate='2026-10-30';engineerMobile='9000000001';folder='Q:\unavailable-master-path\Site_Visits\qa-visit-0001\revision_1'}
 Assert-PCPL ((Get-PCPLVisitPath $packet $testRoot) -eq $photos) 'legacy master-local visit path must rebase to current Allocation root'
 $expectedShare='\\P2\d\D\PCPL_Allocation\Site_Visits\qa-visit-0001\revision_1';Assert-PCPL ((Get-PCPLVisitPath $packet 'D:\D\PCPL_Allocation' '\\P2\d\D\PCPL_Allocation') -eq $expectedShare) 'shared UNC photo path must take priority over master-local path'
 $layoutVisit=[pscustomobject]@{id='qa-visit-0001';revision=2;serverAt='2026-11-01T00:00:00Z';fields=[pscustomobject]@{visitDate='2026-10-30';engineer='QA Engineer';caseId='TEST/001';customer='Customer: A/B?'}}
 $relative=Get-PCPLVisitRelativeFolder $layoutVisit;$parts=@($relative -split '\\')
 Assert-PCPL ($parts.Count -eq 5 -and $parts[0] -eq '2026-10' -and $parts[1] -eq 'QA Engineer') 'month and engineer folders must use visit date and assigned engineer'
 Assert-PCPL ($parts[2] -notmatch '[<>:"/|?*]') 'invalid Windows characters must be removed from case folder'
 $firstCase=$parts[2];$layoutVisit.fields.caseId='TEST:001';$other=Get-PCPLVisitRelativeFolder $layoutVisit;Assert-PCPL ($other -cne $relative) 'sanitized case-name collisions must remain distinct'
 $invalid=$false;try{$null=Get-PCPLVisitPath ([pscustomobject]@{storageLayout='month-engineer-case-v1';storageRelative='2026-10\..\case\Visit_0123456789abcdef\revision_1'}) $testRoot '' $photos}catch{$invalid=$true};Assert-PCPL $invalid 'folder traversal must be rejected'
 $packetPath=Join-Path $bridge 'Inbox\qa-visit-0001_r1.json';Write-PCPLJson $packetPath $packet
 $book.Saved=$false;Invoke-PCPLVisitInbox $book $sheet 'QA' $testRoot;Assert-PCPL ($book.Saves -eq 0) 'unsaved edits must defer return'
 $book.Saved=$true;Invoke-PCPLVisitInbox $book $sheet 'QA' $testRoot
 Assert-PCPL ($book.Saves -eq 1) 'one saved workbook acknowledgement'
 Assert-PCPL ($sheet.Cells.Item(2,26).Value2 -eq 'VISIT DONE') 'visit status'
 Assert-PCPL ($sheet.Cells.Item(2,17).Value2 -eq 'Y') 'data received'
 Assert-PCPL ($sheet.Cells.Item(2,22).Value2 -eq $photos) 'photo folder'
 Assert-PCPL ($sheet.Cells.Item(2,5).Value2 -eq 'Keep original customer') 'customer must remain unchanged'
 Assert-PCPL ($sheet.Cells.Item(2,19).Value2 -eq 'Keep maker') 'maker must remain unchanged'
 Write-PCPLJson $packetPath $packet;Invoke-PCPLVisitInbox $book $sheet 'QA' $testRoot;Assert-PCPL ($book.Saves -eq 1) 'duplicate download must not resave'
 $packet.revision=2;$packetPath=Join-Path $bridge 'Inbox\qa-visit-0001_r2.json';Write-PCPLJson $packetPath $packet;$sheet.Cells.Item(2,26).Value2='REPORT SUBMITTED';Invoke-PCPLVisitInbox $book $sheet 'QA' $testRoot
 Assert-PCPL ($sheet.Cells.Item(2,26).Value2 -eq 'REPORT SUBMITTED') 'later report status must remain unchanged'
 $layoutVisit.fields.caseId='QA-CASE-001';$newRelative=Get-PCPLVisitRelativeFolder $layoutVisit;$newRoot=Join-Path $testRoot 'Shared Visit Data';$newFolder=Join-Path $newRoot $newRelative;[void][IO.Directory]::CreateDirectory($newFolder)
 Write-PCPLJson (Join-Path $bridge 'Bridge_Settings.json') @{visitFolder=$newRoot;sharedAllocationFolder=''}
 $packet['storageLayout']='month-engineer-case-v1';$packet['storageRelative']=$newRelative;$packet.folder=$newFolder;$packetPath=Join-Path $bridge 'Inbox\qa-visit-0001_r2.json';Write-PCPLJson $packetPath $packet
 $beforeRelocation=$book.Saves;Invoke-PCPLVisitInbox $book $sheet 'QA' $testRoot
 Assert-PCPL ($book.Saves -eq ($beforeRelocation+1) -and $sheet.Cells.Item(2,22).Value2 -eq $newFolder) 'already acknowledged visit must receive its new shared folder link'
 Assert-PCPL ($sheet.Cells.Item(2,26).Value2 -eq 'REPORT SUBMITTED') 'relocation must preserve later report status'
 $packet.revision=3;$packet.engineerMobile='9000000002';$packetPath=Join-Path $bridge 'Inbox\qa-visit-0001_r3.json';Write-PCPLJson $packetPath $packet;Invoke-PCPLVisitInbox $book $sheet 'QA' $testRoot
 Assert-PCPL (Test-Path -LiteralPath $packetPath) 'mismatched engineer return retained'
 Assert-PCPL ((Get-PCPLIsoDate '30-10-2026') -eq '2026-10-30') 'Indian date parsing'
 Assert-PCPL ((Get-PCPLMobile '+91 90000 00001') -eq '9000000001') 'mobile normalization'
 Write-Host 'SELF-TEST PASSED: repeated Windows JSON replacement, offline return matching, unsaved-edit protection, idempotent acknowledgement, later status protection, and engineer identity.'
}catch{Write-Host $_.Exception.Message;exit 1}
finally{if(Test-Path -LiteralPath $testRoot){Remove-Item -LiteralPath $testRoot -Recurse -Force}}

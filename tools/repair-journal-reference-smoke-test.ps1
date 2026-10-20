[CmdletBinding()]
param(
 [string]$InfoBase='C:\1c-dbs\.tmp-deferred-init-history-source-20260929',
 [string]$SourceBase='C:\1c-dbs\.tmp-deferred-init-session-20260923',
 [string]$ExternalProcessor='C:\gitlab-repos\1c-migrator-custom\build\repair-journal-probe\probe.epf'
)
$ErrorActionPreference='Stop'
foreach($path in @($InfoBase,$SourceBase)) { if((Split-Path -Leaf ([IO.Path]::GetFullPath($path))) -notlike '.tmp-*') {throw 'Only isolated databases are allowed.'} }
if([IO.Path]::GetFullPath($InfoBase) -eq [IO.Path]::GetFullPath($SourceBase)){throw 'Distinct databases required.'}
function P($t,$n){return ,([type]::GetType('System.__ComObject')).InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,([type]::GetType('System.__ComObject')).InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
function S($t,$n,$v){([type]::GetType('System.__ComObject')).InvokeMember($n,[Reflection.BindingFlags]::SetProperty,$null,$t,@($v))|Out-Null}
$connector=New-Object -ComObject V85.COMConnector
$source=$null; $target=$null; $transaction=$false
try {
 $source=$connector.Connect('File="'+$SourceBase+'";')
 $target=$connector.Connect('File="'+$InfoBase+'";')
 M $source SetPrivilegedMode @($true)|Out-Null
 M $source BeginTransaction|Out-Null; $transaction=$true
 $item=M (P (P $source Catalogs) 'Валюты') CreateItem
 S (P $item DataExchange) Load $true
 S $item Code '999'; S $item Description 'Post repair fixture'
 M $item Write|Out-Null
 $ref=P $item Ref; $uuid=M $source XMLString @($ref)
 $set=M (P (P $source InformationRegisters) 'ДополнительныеСведения') CreateRecordSet
 M (P (P $set Filter) 'Объект') Set @($ref)|Out-Null
 S (P $set DataExchange) Load $true
 $row=M $set Add; S $row 'Объект' $ref; S $row 'Значение' 'post-repair-test'; M $set Write|Out-Null
 $protection=M $target NewObject @('UnsafeOperationProtectionDescription'); S $protection UnsafeOperationWarnings $false
 $processor=M (P $target ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
 M $processor 'TestRepairJournal' @($source,$uuid)
}finally{
 if($transaction){M $source RollbackTransaction|Out-Null}
 foreach($item in @($source,$target,$connector)){if($item){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)}}
}

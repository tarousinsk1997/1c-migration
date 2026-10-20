[CmdletBinding()]
param(
 [string]$InfoBase='C:\1c-dbs\.tmp-business-forms-20261001',
 [string]$SourceBase='C:\1c-dbs\.tmp-deferred-init-session-20260923',
 [string]$ExternalProcessor=(Join-Path $PSScriptRoot '..\build\report-placement-20261006\COMМиграторДанных.candidate.epf')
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
 $target=$connector.Connect('File="'+$InfoBase+'";Usr="UIFormsProbe";')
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
 . (Join-Path $PSScriptRoot 'assert-migrator-version.ps1'); Assert-MigratorVersion -Processor $processor
 if(-not (M $processor 'ПродолжениеПриОшибкахВариантовОтчетовРазрешено')){throw 'Report flag must default to true.'}
 $policy=M $processor 'ВыполнитьСамопроверкуДопускаВариантовОтчетов'
 $audit=M $processor 'ВыполнитьСамопроверкуПослеИсправления' @($source,$uuid)
 if(-not (P $policy 'Выполнено') -or -not (P $audit 'Выполнено')){throw 'Regression failed.'}
 [ordered]@{passed=$true;policyCases=(P $policy 'Сценариев');auditCases=(P $audit 'Сценариев');remainingRows=(P $audit 'ЗаписейПослеОтката')}|ConvertTo-Json
}finally{
 if($transaction){M $source RollbackTransaction|Out-Null}
 foreach($item in @($source,$target,$connector)){if($item){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)}}
}

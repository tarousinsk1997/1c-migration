[CmdletBinding()]
param(
 [string]$InfoBase='C:\1c-dbs\.tmp-business-forms-20261001',
 [string]$SourceBase='C:\1c-dbs\.tmp-deferred-init-session-20260923',
 [string]$ExternalProcessor=''
)
$ErrorActionPreference='Stop'
if(-not $ExternalProcessor){$ExternalProcessor=Join-Path $PSScriptRoot '..\build\print-register-routing\COMМиграторДанных.candidate.epf'}
foreach($path in @($InfoBase,$SourceBase)){if((Split-Path -Leaf ([IO.Path]::GetFullPath($path))) -notlike '.tmp-*'){throw 'Only isolated databases allowed.'}}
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
 $refs=@{}
 foreach($family in @('ИдентификаторыОбъектовМетаданных','ИдентификаторыОбъектовРасширений')){
  foreach($name in @('Документ.ФормированиеЗаписейКнигиПокупок_2','Документ.РеализацияТоваровУслуг')){
   if($family -eq 'ИдентификаторыОбъектовРасширений' -and $name -eq 'Документ.РеализацияТоваровУслуг'){continue}
   $item=M (P (P $source Catalogs) $family) CreateItem
   S (P $item DataExchange) Load $true
   S $item 'Имя' ($name -split '\.',2)[1]; S $item 'ПолноеИмя' $name
   M $item Write|Out-Null; $refs[$family+$name]=P $item Ref
  }
 }
 foreach($reg in @('ОбщиеПоставляемыеМакетыПечати','ПоставляемыеМакетыПечати')){
  $set=M (P (P $source InformationRegisters) $reg) CreateRecordSet
  S (P $set DataExchange) Load $true
  $family=if($reg -eq 'ОбщиеПоставляемыеМакетыПечати'){'ИдентификаторыОбъектовМетаданных'}else{'ИдентификаторыОбъектовРасширений'}
  foreach($name in @('Документ.ФормированиеЗаписейКнигиПокупок_2','Документ.РеализацияТоваровУслуг')){
   if(-not $refs.ContainsKey($family+$name)){continue}
   $row=M $set Add; S $row 'Объект' $refs[$family+$name]
   S $row 'ИмяМакета' $(if($family -eq 'ИдентификаторыОбъектовМетаданных'){'ПФ_RoutingBase'}else{'ПФ_RoutingNative'})
   S $row 'КонтрольнаяСумма' 'new-checksum'; S $row 'ПредыдущаяКонтрольнаяСумма' 'old-checksum'; S $row 'ВерсияМакета' '3.0.203.24'
  }
  M $set Write|Out-Null
 }
 $set=M (P (P $source InformationRegisters) 'ОсновныеПечатныеФормыКонтрагентов') CreateRecordSet
 S (P $set DataExchange) Load $true
 $row=M $set Add; S $row 'Идентификатор' 'routing-type-preflight'
 S $row 'ТипОбъекта' $refs['ИдентификаторыОбъектовМетаданныхДокумент.ФормированиеЗаписейКнигиПокупок_2']
 M $set Write|Out-Null
 $protection=M $target NewObject @('UnsafeOperationProtectionDescription'); S $protection UnsafeOperationWarnings $false
 $processor=M (P $target ExternalDataProcessors) Create @([IO.Path]::GetFullPath($ExternalProcessor),$false,$protection)
 $result=M $processor 'ВыполнитьСамопроверкуРегистровМакетов' @($source)
 if(-not (P $result 'Выполнено')){throw 'Routing regression failed.'}
 [ordered]@{passed=$true;cases=(P $result 'Сценариев');sourceRolledBack=$true}|ConvertTo-Json
}finally{
 if($transaction){M $source RollbackTransaction|Out-Null}
 foreach($item in @($source,$target,$connector)){if($item){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($item)}}
}

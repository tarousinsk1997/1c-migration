$ErrorActionPreference='Stop'
function P($t,$n){return ,([type]::GetType('System.__ComObject')).InvokeMember($n,[Reflection.BindingFlags]::GetProperty,$null,$t,$null)}
function M($t,$n,[object[]]$a=@()){return ,([type]::GetType('System.__ComObject')).InvokeMember($n,[Reflection.BindingFlags]::InvokeMethod,$null,$t,$a)}
function S($t,$n,$v){([type]::GetType('System.__ComObject')).InvokeMember($n,[Reflection.BindingFlags]::SetProperty,$null,$t,@($v))|Out-Null}
$c=New-Object -ComObject V85.COMConnector
$t=$c.Connect('File="C:\1c-dbs\.tmp-deferred-init-session-20260923";')
$source=$t
$t=$c.Connect('File="C:\1c-dbs\.tmp-deferred-init-history-source-20260929";')
$tx=$false
try{
 M $source SetPrivilegedMode @($true)|Out-Null
 M $source BeginTransaction|Out-Null; $tx=$true
 $protSource=M $source NewObject @('UnsafeOperationProtectionDescription'); S $protSource UnsafeOperationWarnings $false
 $sourceEp=M (P $source ExternalDataProcessors) Create @('C:\gitlab-repos\1c-migrator-custom\build\repair-journal-probe\probe.epf',$false,$protSource)
 $sourceRef=M $sourceEp 'ПодготовитьОперациюДляСамопроверкиНДС' @($true)
 $prot=M $t NewObject @('UnsafeOperationProtectionDescription');S $prot UnsafeOperationWarnings $false
 $ep=M (P $t ExternalDataProcessors) Create @('C:\gitlab-repos\1c-migrator-custom\build\repair-journal-probe\probe.epf',$false,$prot)
 $fixture=M $sourceEp TestPrepareAccumulation @($sourceRef)
 M $ep TestAccumulationJournal @($source,$sourceRef,(P $fixture 'Имя'),(P $fixture 'Поле'))
}finally{
 if($tx){M $source RollbackTransaction|Out-Null}
 foreach($x in @($source,$t,$c)){[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($x)}
}

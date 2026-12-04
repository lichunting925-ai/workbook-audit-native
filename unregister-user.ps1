$ErrorActionPreference='Stop'
$registry=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,[Microsoft.Win32.RegistryView]::Registry64)
$clsid='{6E438A33-8241-465F-BE42-28D4FA26968B}'
$progId='WorkbookAudit.NativeExplorer'
$classPath="Software\Classes\CLSID\$clsid"
$check=$registry.OpenSubKey("$classPath\InprocServer32")
if($check){try{if($check.GetValue('Class') -ne 'WorkbookAuditNative.Connect'){throw 'Class identity mismatch; nothing removed.'}}finally{$check.Dispose()}}
foreach($path in @("Software\Microsoft\Office\Excel\Addins\$progId","Software\Classes\$progId",$classPath)){$registry.DeleteSubKeyTree($path,$false)}
$registry.Dispose()
Write-Output 'Removed only Workbook Audit Native Explorer current-user registration. Excel and files were not closed or deleted.'

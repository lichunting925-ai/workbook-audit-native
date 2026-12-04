$ErrorActionPreference='Stop'
$dll=(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot 'WorkbookAudit.Native.dll')).Path
$signature=Get-AuthenticodeSignature -LiteralPath $dll
if($signature.Status -ne 'Valid'){throw 'A valid trusted Authenticode-signed release is required. No registration changed.'}
$assemblyInfo=[Reflection.AssemblyName]::GetAssemblyName($dll)
$assembly=$assemblyInfo.FullName
$version=$assemblyInfo.Version.ToString()
$clsid='{6E438A33-8241-465F-BE42-28D4FA26968B}'
$progId='WorkbookAudit.NativeExplorer'
$keys=@("Software/Classes/$progId","Software/Classes/CLSID/$clsid","Software/Microsoft/Office/Excel/Addins/$progId")
$registry=[Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser,[Microsoft.Win32.RegistryView]::Registry64)
foreach($path in $keys){$existing=$registry.OpenSubKey($path.Replace('/','\'));if($null -ne $existing){$existing.Dispose();throw "Registration already exists: $path. No existing registration was overwritten."}}
function Set-RegistrationValues($path,$values){$key=$registry.CreateSubKey($path.Replace('/','\'));try{foreach($name in $values.Keys){$key.SetValue($name,$values[$name])}}finally{$key.Dispose()}}
Set-RegistrationValues "Software/Classes/$progId" @{''='Workbook Audit Native Explorer'}
Set-RegistrationValues "Software/Classes/$progId/CLSID" @{''=$clsid}
Set-RegistrationValues "Software/Classes/CLSID/$clsid" @{''='Workbook Audit Native Explorer'}
Set-RegistrationValues "Software/Classes/CLSID/$clsid/ProgId" @{''=$progId}
$comValues=@{''='mscoree.dll';ThreadingModel='Both';Class='WorkbookAuditNative.Connect';Assembly=$assembly;RuntimeVersion='v4.0.30319';CodeBase=([Uri]$dll).AbsoluteUri}
Set-RegistrationValues "Software/Classes/CLSID/$clsid/InprocServer32" $comValues
Set-RegistrationValues "Software/Classes/CLSID/$clsid/InprocServer32/$version" $comValues
Set-RegistrationValues "Software/Microsoft/Office/Excel/Addins/$progId" @{FriendlyName='Workbook Audit — Native Popup Prototype';Description='Floating formula explorer inside desktop Excel';LoadBehavior=2;CommandLineSafe=0}
$registry.Dispose()
Write-Output 'Registered current-user x64 COM add-in, load on demand. No Office or Windows security settings changed.'

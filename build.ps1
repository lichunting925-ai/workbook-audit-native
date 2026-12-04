$ErrorActionPreference='Stop'
$compiler=Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
if(!(Test-Path -LiteralPath $compiler)){throw '.NET Framework 4.x compiler required on Windows.'}
$output=Join-Path $PSScriptRoot 'bin'
New-Item -ItemType Directory -Force -Path $output | Out-Null
$sources=@('NativeAddin.cs','Snapshot.cs','AssemblyInfo.cs') | ForEach-Object {(Resolve-Path -LiteralPath (Join-Path $PSScriptRoot $_)).Path}
$dll=Join-Path $output 'WorkbookAudit.Native.dll'
& $compiler /nologo /target:library /platform:x64 /optimize+ /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:Microsoft.CSharp.dll "/out:$dll" @sources
if($LASTEXITCODE -ne 0){throw 'Build failed'}
$testSource=Join-Path $PSScriptRoot 'CoreTests.cs'
$testExe=Join-Path $output 'CoreTests.exe'
& $compiler /nologo /target:exe /platform:x64 /reference:System.Windows.Forms.dll /reference:System.Drawing.dll "/reference:$dll" "/out:$testExe" $testSource
if($LASTEXITCODE -ne 0){throw 'Test compilation failed'}
Get-FileHash -Algorithm SHA256 -LiteralPath $dll | Format-List Hash
Write-Output 'Compilation complete. Unsigned builds may be blocked by application-control policy. Do not bypass that block.'

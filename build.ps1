$ErrorActionPreference='Stop'
Push-Location $PSScriptRoot
try {
    & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:winexe /platform:x64 /optimize+ /out:LotTrace.exe /win32icon:assets\LotTrace.ico /reference:Microsoft.CSharp.dll src\*.cs
    if ($LASTEXITCODE) { throw 'Build failed' }
} finally { Pop-Location }

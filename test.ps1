$ErrorActionPreference='Stop'
Push-Location $PSScriptRoot
try {
    $testFile = Join-Path $env:TEMP ("lottrace-checks-"+[guid]::NewGuid()+".exe")
    & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /platform:x64 /main:Checks /out:$testFile /reference:Microsoft.CSharp.dll src\*.cs tests\Checks.cs
    if ($LASTEXITCODE) { throw 'Test build failed' }
    & $testFile
    if ($LASTEXITCODE) { throw 'Tests failed' }
} finally {
    if (Test-Path -LiteralPath $testFile) { Remove-Item -LiteralPath $testFile }
    Pop-Location
}

$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
New-Item -Force -Type Directory build | Out-Null
$csc="$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$refs=@('/r:Microsoft.CSharp.dll',"/r:$env:windir\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll")
foreach($lib in 'office','Microsoft.Office.Interop.Word'){
 $refs+="/r:$env:windir\assembly\GAC_MSIL\$lib\15.0.0.0__71e9bce111e9429c\$lib.dll"
}
& $csc /nologo /resource:Units.txt /out:build\checks.exe Engine.cs Checks.cs
if($LASTEXITCODE){throw 'Compile tests'}
& .\build\checks.exe
if($LASTEXITCODE){throw 'Checks failed'}
& $csc /nologo /target:library /platform:x64 /resource:Units.txt /out:build\AConvert.dll @refs Engine.cs AddIn.cs UI.cs Review.cs
if($LASTEXITCODE){throw 'Compile add-in'}
& $csc /nologo /target:winexe /win32manifest:AConvert.manifest /platform:x64 /resource:Units.txt /out:build\AConvert.exe @refs Engine.cs AddIn.cs UI.cs Review.cs Companion.cs Tray.cs
if($LASTEXITCODE){throw "Compile companion"}
if(!(Test-Path build\wix\candle.exe)){
 Invoke-WebRequest https://github.com/wixtoolset/wix3/releases/download/wix3141rtm/wix314-binaries.zip -OutFile build/wix.zip
 if((Get-FileHash build/wix.zip).Hash -ne '6AC824E1642D6F7277D0ED7EA09411A508F6116BA6FAE0AA5F2C7DAA2FF43D31'){throw 'Unexpected WiX archive'}
 Expand-Archive build/wix.zip build/wix -Force
}
& .\build\wix\candle.exe -nologo -arch x64 -out build\setup.wixobj setup.wxs
if($LASTEXITCODE){throw 'Compile installer'}
& .\build\wix\light.exe -nologo -out build\AConvert.msi build\setup.wixobj
if($LASTEXITCODE){throw 'Link installer'}

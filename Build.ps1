param([string]$OutputDirectory = ".")
$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$fx="$env:windir\Microsoft.NET\Framework64\v4.0.30319"
$refs=@("System.Xaml","WPF\WindowsBase","WPF\PresentationCore","WPF\PresentationFramework","System.Windows.Forms","System.Runtime","System.Runtime.WindowsRuntime","System.Runtime.InteropServices.WindowsRuntime") | ForEach-Object {"/r:$fx\$_.dll"}
$refs+=@('Data','Storage','Foundation','Graphics','Security') | ForEach-Object {"/r:$env:windir\System32\WinMetadata\Windows.$_.winmd"}
$output = Join-Path $OutputDirectory "WordToPDF.exe"
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
& "$fx\csc.exe" /nologo /win32icon:App.ico /resource:App.ico,App.ico /target:winexe /resource:Main.xaml,Main.xaml /platform:x64 /codepage:65001 /optimize+ "/out:$output" @refs Engine.cs Program.cs Worker.cs
if($LASTEXITCODE){throw 'Build failed'}

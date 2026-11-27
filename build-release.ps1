# Builds a single executable against Windows' own .NET Framework assemblies.
# -Verify also compiles and runs the tests against the release executable.
param([switch]$Verify)

$ErrorActionPreference = 'Stop'
$dotnet = (Get-Command dotnet -ErrorAction Stop).Source
$version = & $dotnet --version
if ($LASTEXITCODE -ne 0) { throw 'Unable to resolve Roslyn SDK version.' }
$compiler = Join-Path (Split-Path -Parent $dotnet) "sdk\$version\Roslyn\bincore\csc.dll"
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$referenceNames = @(
    'mscorlib.dll', 'System.dll', 'System.Core.dll', 'System.Drawing.dll',
    'System.Windows.Forms.dll', 'System.Xml.dll', 'System.Xml.Linq.dll',
    'System.IO.Compression.dll', 'System.IO.Compression.FileSystem.dll'
)
$references = foreach ($name in $referenceNames) { "-reference:$(Join-Path $framework $name)" }
$options = @('-nologo', '-noconfig', '-nostdlib+', '-langversion:latest', '-nullable:enable', '-optimize+', '-deterministic+', '-platform:anycpu', '-define:NETFRAMEWORK', '-warnaserror+')
$release = Join-Path $PSScriptRoot 'Release'
[void][IO.Directory]::CreateDirectory($release)
$compiled = Join-Path $release 'DocxProperties.exe'
$sources = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'App') -Filter '*.cs' -File | ForEach-Object FullName)
& $dotnet $compiler @options @references '-target:winexe' "-win32icon:$(Join-Path $PSScriptRoot 'App\Assets\DocxProperties.ico')" "-win32manifest:$(Join-Path $PSScriptRoot 'App\app.manifest')" "-out:$compiled" @sources
if ($LASTEXITCODE -ne 0) { throw 'Release compilation failed.' }

if ($Verify) {
    $check = Join-Path ([IO.Path]::GetTempPath()) ('docx-release-check-' + [Guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($check)
    [IO.File]::Copy($compiled, (Join-Path $check 'DocxProperties.exe'))
    $usings = Join-Path $check 'TestUsings.cs'
    @('global using System;', 'global using System.Collections.Generic;', 'global using System.IO;', 'global using System.Linq;') | Set-Content -LiteralPath $usings -Encoding UTF8
    $testExe = Join-Path $check 'Tests.exe'
    try {
        & $dotnet $compiler @options @references "-reference:$compiled" '-target:exe' "-out:$testExe" $usings (Join-Path $PSScriptRoot 'Tests\Program.cs')
        if ($LASTEXITCODE -ne 0) { throw 'Release test compilation failed.' }
        & $testExe
        if ($LASTEXITCODE -ne 0) { throw 'Release test failed.' }

        $layoutExe = Join-Path $check 'LayoutSmoke.exe'
        $layoutSource = Join-Path $PSScriptRoot 'Tests\LayoutSmoke.cs'
        & $dotnet $compiler @options @references '-nullable:disable' '-target:exe' "-out:$layoutExe" $layoutSource
        if ($LASTEXITCODE -ne 0) { throw 'Layout regression test compilation failed.' }
        & $layoutExe $compiled
        if ($LASTEXITCODE -ne 0) { throw 'Layout regression test failed.' }
    } finally {
        foreach ($file in [IO.Directory]::EnumerateFiles($check)) { [IO.File]::Delete($file) }
        [IO.Directory]::Delete($check)
    }
}
Get-Item -LiteralPath $compiled | Select-Object FullName,Length

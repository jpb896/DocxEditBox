# Builds both libraries in Release and packs them from their .nuspec files into ./artifacts.
# Requires the .NET SDK and nuget.exe on PATH (or: winget install Microsoft.NuGet).
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

dotnet build src/DocxEditBox.Core   -c Release
dotnet build src/DocxEditBox.WinUI  -c Release -p:Platform=AnyCPU

New-Item -ItemType Directory -Force artifacts | Out-Null
# Core first: the WinUI package depends on it.
nuget pack src/DocxEditBox.Core/DocxEditBox.Core.nuspec    -OutputDirectory artifacts -BasePath src/DocxEditBox.Core
nuget pack src/DocxEditBox.WinUI/DocxEditBox.WinUI.nuspec  -OutputDirectory artifacts -BasePath src/DocxEditBox.WinUI

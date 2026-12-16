# Opens the same window without registering an add-in. OneNote desktop must be open.
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'find-interop.ps1')
$sources = (Get-ChildItem (Join-Path $PSScriptRoot 'src') -Filter *.cs).FullName
Add-Type -Path $sources -ReferencedAssemblies System, System.Core, System.Xml, System.Xml.Linq, System.Windows.Forms, System.Drawing, $interop
[OneNoteMarkdown.Program]::Run()

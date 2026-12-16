$ErrorActionPreference = 'Stop'
if (Get-Process ONENOTE -ErrorAction SilentlyContinue) { throw 'Hãy đóng OneNote rồi chạy lại.' }

# The add-in lives in a surrogate process that can outlive OneNote and keep the previous build loaded.
Get-Process dllhost -ErrorAction SilentlyContinue |
    Where-Object { $_.Modules.ModuleName -contains 'OneNoteMarkdown.dll' } | Stop-Process -Force

$clsid = '{6F4B8E0C-3D2A-4C1E-9B57-2A8D1E5F7C31}'
$keys = "HKCU:\Software\Microsoft\Office\OneNote\AddIns\OneNoteMarkdown.AddIn",
    "HKCU:\Software\Classes\OneNoteMarkdown.AddIn", "HKCU:\Software\Classes\AppID\$clsid",
    "HKCU:\Software\Classes\CLSID\$clsid", "HKCU:\Software\Classes\Wow6432Node\CLSID\$clsid"
foreach ($key in $keys) { if (Test-Path $key) { Remove-Item $key -Recurse -Force } }
Remove-Item (Join-Path $env:LOCALAPPDATA 'OneNoteMarkdown') -Recurse -Force -ErrorAction SilentlyContinue
Write-Host 'Đã gỡ.'

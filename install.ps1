# Builds the add-in with the C# compiler that ships with Windows and registers it for the current user only.
$ErrorActionPreference = 'Stop'
if (Get-Process ONENOTE -ErrorAction SilentlyContinue) { throw 'Hãy đóng OneNote rồi chạy lại.' }

# The add-in lives in a surrogate process that can outlive OneNote and keep the previous build loaded.
Get-Process dllhost -ErrorAction SilentlyContinue |
    Where-Object { $_.Modules.ModuleName -contains 'OneNoteMarkdown.dll' } | Stop-Process -Force

$csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) { $csc = "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe" }
if (-not (Test-Path $csc)) { throw 'Không tìm thấy csc.exe (.NET Framework 4).' }

. (Join-Path $PSScriptRoot 'find-interop.ps1')

# A new folder per build: the previous DLL may still be held by OneNote's surrogate process.
$dir = Join-Path $env:LOCALAPPDATA ("OneNoteMarkdown\" + (Get-Date -Format yyyyMMddHHmmss))
New-Item -ItemType Directory -Force $dir | Out-Null
$dll = Join-Path $dir 'OneNoteMarkdown.dll'
$sources = (Get-ChildItem (Join-Path $PSScriptRoot 'src') -Filter *.cs).FullName
& $csc /nologo /target:library /codepage:65001 "/out:$dll" "/r:$interop" /r:System.Core.dll /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll $sources
if ($LASTEXITCODE -ne 0) { throw 'Build lỗi.' }

$clsid = '{6F4B8E0C-3D2A-4C1E-9B57-2A8D1E5F7C31}'
$progId = 'OneNoteMarkdown.AddIn'
$assembly = [System.Reflection.AssemblyName]::GetAssemblyName($dll).FullName
$classes = 'HKCU:\Software\Classes'

function Set-Key($path, $values) {
    New-Item -Path $path -Force | Out-Null
    foreach ($name in $values.Keys) { Set-ItemProperty -Path $path -Name $name -Value $values[$name] }
}

foreach ($root in "$classes\CLSID", "$classes\Wow6432Node\CLSID") {
    Set-Key "$root\$clsid" @{ '(default)' = $progId; AppID = $clsid }
    Set-Key "$root\$clsid\ProgId" @{ '(default)' = $progId }
    Set-Key "$root\$clsid\InprocServer32" @{
        '(default)' = 'mscoree.dll'; ThreadingModel = 'Both'; Class = 'OneNoteMarkdown.AddIn'
        Assembly = $assembly; RuntimeVersion = 'v4.0.30319'; CodeBase = ([Uri]$dll).AbsoluteUri
    }
}
Set-Key "$classes\$progId" @{ '(default)' = $progId }
Set-Key "$classes\$progId\CLSID" @{ '(default)' = $clsid }
Set-Key "$classes\AppID\$clsid" @{ DllSurrogate = '' }
Set-Key "HKCU:\Software\Microsoft\Office\OneNote\AddIns\$progId" @{
    FriendlyName = 'Markdown → OneNote'; Description = 'Publish Markdown thành trang OneNote'; LoadBehavior = 3
}
Write-Host 'Đã cài. Mở OneNote, tìm tab "Markdown" trên ribbon.'

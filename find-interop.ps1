# The OneNote interop assembly installed by Office.
$interop = Get-ChildItem "$env:WINDIR\assembly\GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0*\Microsoft.Office.Interop.OneNote.dll" -ErrorAction SilentlyContinue |
    Select-Object -First 1 -ExpandProperty FullName
if (-not $interop) { throw 'Không tìm thấy Microsoft.Office.Interop.OneNote (thành phần của Office). Cần OneNote desktop bản cài kèm Office.' }

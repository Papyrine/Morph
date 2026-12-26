<#
.SYNOPSIS
Asks Excel, over COM, for the digit it sizes columns by, for every family and size of a CSV.

.DESCRIPTION
The digit is the pixels a column gains per character of ColumnWidth, in a fresh workbook whose Normal
font is the family and size. The default column's width is read before either is set. See readme.md
for what the readings establish; the table itself is GDI's, by build.py.

The numbers belong to a 120-dpi screen, which the corpus references were rendered on, so the script
refuses to run on any other. It resumes where it stopped.

.EXAMPLE
./probe.ps1 -In families-and-sizes.csv -Out excel.csv
#>
param(
    [Parameter(Mandatory)] [string]$In,
    [Parameter(Mandatory)] [string]$Out
)
$ErrorActionPreference = 'Stop'

Add-Type @"
using System.Runtime.InteropServices;
public static class ProbeDpi {
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern uint GetDpiForSystem();
}
"@
[ProbeDpi]::SetProcessDPIAware() | Out-Null
$dpi = [ProbeDpi]::GetDpiForSystem()
if ($dpi -ne 120) {
    throw "The screen is $dpi dpi; the readings are of a 120-dpi screen (125% scaling)."
}

$done = @{}
if (Test-Path $Out) {
    foreach ($row in Import-Csv $Out) { $done["$($row.family)|$($row.size)"] = $true }
}
else {
    'family,size,digit,default,font' | Set-Content $Out -Encoding UTF8
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.ScreenUpdating = $false
try {
    foreach ($row in Import-Csv $In) {
        if ($done["$($row.family)|$($row.size)"]) { continue }
        $wb = $xl.Workbooks.Add()
        $normal = $wb.Styles.Item('Normal').Font
        $normal.Name = $row.family
        $normal.Size = [double]$row.size
        $ws = $wb.Worksheets.Item(1)
        # a 120-dpi pixel is 0.6pt
        $default = $ws.Columns.Item(3).Width / 0.6
        $ws.Columns.Item(1).ColumnWidth = 10
        $ws.Columns.Item(2).ColumnWidth = 30
        $digit = ($ws.Columns.Item(2).Width - $ws.Columns.Item(1).Width) / 0.6 / 20
        "$($row.family),$($row.size),$([Math]::Round($digit, 4)),$([Math]::Round($default, 2)),$($normal.Name)" | Add-Content $Out -Encoding UTF8
        $wb.Close($false)
    }
}
finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}

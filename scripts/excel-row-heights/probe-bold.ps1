<#
.SYNOPSIS
Asks Excel, over COM, for the standard row height of every family's BOLD face on the screen, and
writes the families whose bold differs from their regular to ExcelBoldRowHeights.txt.

.DESCRIPTION
Excel sizes an auto-height row, and stacks a wrapped cell's lines, at the standard height of each
line's font, and a bold face has its own: Arial 12 is 25px regular and 26px bold on a 120-dpi
screen. The screen height is read as the pitch Excel autofits a wrapped cell's lines at, two lines
less one, under a 6pt body so the body's own standard height never masks a one-line row. It needs no
printer: only the BODY font's printer height enters a printed row (ExcelRowHeights.cs), and that is
probe.ps1's.

.EXAMPLE
./probe-bold.ps1
#>
param(
    [string]$Table = (Join-Path $PSScriptRoot '..\..\src\Morph\Spreadsheet\ExcelRowHeights.txt'),
    [string]$Out = (Join-Path $PSScriptRoot '..\..\src\Morph\Spreadsheet\ExcelBoldRowHeights.txt')
)
$ErrorActionPreference = 'Stop'

Add-Type @"
using System.Runtime.InteropServices;
public static class ProbeBoldDpi {
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern uint GetDpiForSystem();
}
"@
[ProbeBoldDpi]::SetProcessDPIAware() | Out-Null
$dpi = [ProbeBoldDpi]::GetDpiForSystem()
if ($dpi -ne 120) {
    throw "The screen is $dpi dpi; the table is of a 120-dpi screen (125% scaling)."
}

$regular = [ordered]@{}
foreach ($line in Get-Content $Table -Encoding UTF8) {
    if (-not $line -or $line.StartsWith('#')) { continue }
    $fields = $line.Split("`t")
    $regular[$fields[0]] = $fields[1]
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.ScreenUpdating = $false
$lines = @(
    "# Excel's standard row height on the 120-dpi screen for the BOLD face of each family whose bold",
    "# differs from its regular (ExcelRowHeights.txt), for the sizes 6 to 36pt in half points. A family",
    "# not listed has the same heights bold and regular. Measured by scripts/excel-row-heights/probe-bold.ps1",
    "# as the pitch Excel autofits a wrapped bold cell's lines at (two lines less one).",
    "# family<TAB>61 screen heights"
)
try {
    foreach ($family in $regular.Keys) {
        # a fresh workbook per family: a size Excel refuses one face leaves the next unable to take any
        $book = $excel.Workbooks.Add()
        try {
            $book.Styles.Item('Normal').Font.Name = 'Arial'
            $book.Styles.Item('Normal').Font.Size = [object][double]6
            $sheet = $book.Worksheets.Item(1)
            $sheet.Columns.Item(2).ColumnWidth = 200
            $values = @()
            for ($half = 12; $half -le 72; $half++) {
                $one = $sheet.Cells.Item(2 * $half, 2)
                $two = $sheet.Cells.Item(2 * $half + 1, 2)
                $one.Value2 = 'Line 1'
                $two.Value2 = "Line 1`nLine 2"
                foreach ($cell in @($one, $two)) {
                    $cell.WrapText = $true
                    $cell.Font.Name = $family
                    $cell.Font.Size = [object][double]($half / 2)
                    $cell.Font.Bold = $true
                }
                $sheet.Rows.Item(2 * $half).AutoFit() | Out-Null
                $sheet.Rows.Item(2 * $half + 1).AutoFit() | Out-Null
                $values += [math]::Round(($sheet.Rows.Item(2 * $half + 1).RowHeight - $sheet.Rows.Item(2 * $half).RowHeight) / 0.6)
            }
            $joined = $values -join ' '
            if ($joined -ne $regular[$family]) {
                $lines += "$family`t$joined"
            }
            Write-Host $family
        }
        finally {
            $book.Close($false)
        }
    }
}
finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
[System.IO.File]::WriteAllText($Out, ($lines -join "`n") + "`n", (New-Object System.Text.UTF8Encoding $false))

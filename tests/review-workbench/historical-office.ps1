param(
    [Parameter(Mandatory)] [string] $Python,
    [ValidateSet('ket.Application')] [string] $Engine = 'ket.Application',
    [switch] $LegacyBase
)

$ErrorActionPreference = 'Stop'
$testDirectory = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path
$tempParent = (Get-Item -LiteralPath ([IO.Path]::GetTempPath())).FullName.TrimEnd('\')
$root = Join-Path $tempParent ("wly-historical-office-" + [guid]::NewGuid())
New-Item -ItemType Directory -Path $root | Out-Null

function Check($Condition, $Message) {
    if (-not $Condition) { throw $Message }
}

$app = $null
$book = $null
try {
    $build = @'
from pathlib import Path
import sys
sys.path.insert(0, sys.argv[1])
from test_historical_dedup import fixture
from workbook import BUYER_LAYOUT, RECORD_LAYOUT
version = RECORD_LAYOUT if sys.argv[3] == 'True' else BUYER_LAYOUT
print(fixture(Path(sys.argv[2]), '任务', [('0007', 10, True, 'DUP-001'),
                                        ('0007', 15, False, 'DUP-001'), ('42', 11, True, None)], version=version))
'@
    $source = & $Python -B -X utf8 -c $build $testDirectory $root ([string]$LegacyBase.IsPresent)
    Check ($LASTEXITCODE -eq 0) 'Could not build the source workbook'
    $app = New-Object -ComObject $Engine
    $app.DisplayAlerts = $false
    $book = $app.Workbooks.Open($source, 0, $false)
    $book.Worksheets.Item(1).Range('B42').Value2 = 'INV-002'
    if ($LegacyBase) { $book.Worksheets.Item(3).Columns.Item(1).ColumnWidth = 24 }
    $book.Save()
    $book.Close($false)
    $book = $null

    $script = Join-Path $testDirectory '../wly-invoice-organization/scripts/historical_dedup.py'
    $selection = (& $Python -B -X utf8 $script candidates $source) | ConvertFrom-Json
    $result = (& $Python -B -X utf8 $script generate $source --base $source --confirmed $selection.confirmation) | ConvertFrom-Json
    Check ($result.status -eq 'published') "Could not generate from a desktop-saved base: $($result.reason)"

    $book = $app.Workbooks.Open($result.output, 0, $false)
    $overview = $book.Worksheets.Item(1)
    $detail = $book.Worksheets.Item(3)
    $sources = $book.Worksheets.Item(6)
    Check ($book.ActiveSheet.Name -ceq $overview.Name -and $sources.Name -ceq '汇总来源') 'Worksheet order or active tab'
    Check ($overview.Range('B42').Value2 -ceq 'INV-002' -and $overview.Range('R18').Value2 -eq 26) 'Saved choice and initial totals'
    Check ($detail.Range('C2').Value2 -is [string] -and $detail.Range('C2').Value2 -ceq '0007') 'Invoice number type'
    Check ($detail.Range('C2').Comment.Text() -like '*保留前导零*') 'Invoice Note'
    Check ($detail.Range('E2').Validation.Type -eq 3 -and $detail.Range('L2').Validation.Type -eq 3) 'Dropdowns'
    Check ($detail.ListObjects.Item(1).ListRows.Count -eq 3 -and $detail.Range('F2').FormatConditions.Count -gt 0) 'Filter table and conditional formats'
    Check ($sources.Range('D2').Value2 -ceq $source) 'Source path'
    Check ($sources.Range('A1').Value2 -ceq '来源工作簿编号' -and $sources.Range('A2').Value2 -ceq 'XLSX-001') 'Source workbook ID'
    foreach ($link in @($sources.Range('C2').Hyperlinks.Item(1), $detail.Range('K2').Hyperlinks.Item(1))) {
        $target = Join-Path (Split-Path -LiteralPath $result.output) ([uri]::UnescapeDataString($link.Address))
        Check (Test-Path -LiteralPath $target -PathType Leaf) 'Source or evidence link target'
    }
    $controls = @()
    for ($index = 1; $index -le $detail.Shapes.Count; $index++) {
        $shape = $detail.Shapes.Item($index)
        if ($shape.Type -eq 8) { $controls += $shape }
    }
    Check ($controls.Count -eq 6) 'Expected six regenerated form controls'
    $groupFirst = $detail.CheckBoxes().Item(($controls | Where-Object { $_.TopLeftCell.Address() -eq '$A$2' }).Name)
    $groupSecond = $detail.CheckBoxes().Item(($controls | Where-Object { $_.TopLeftCell.Address() -eq '$A$3' }).Name)
    Check (!$groupFirst.Enabled -and !$groupSecond.Enabled -and $groupFirst.Value -eq -4146 -and
           $groupSecond.Value -eq 1) 'Read-only native group checkboxes and saved choice'
    $overview.Range('B42').Value2 = 'INV-001'
    Check ($overview.Range('R18').Value2 -eq 21 -and $groupFirst.Value -eq 1 -and $groupSecond.Value -eq -4146) 'Group selection recalculation'
    $overview.Range('B42').Value2 = '全部不计入'
    Check ($overview.Range('R18').Value2 -eq 11 -and $groupFirst.Value -eq -4146 -and
           $groupSecond.Value -eq -4146) 'Group all-excluded recalculation'
    $overview.Range('B42').Value2 = 'INV-001'
    $inclusion = $controls | Where-Object { $_.TopLeftCell.Address() -eq '$A$4' }
    Check ($null -ne $inclusion -and $detail.Range('A4').Value2 -eq $true) 'Inclusion checkbox link'
    $groupShape = $controls | Where-Object { $_.TopLeftCell.Address() -eq '$A$2' }
    Check ($inclusion.FormControlType -eq $groupShape.FormControlType -and
           [math]::Abs($inclusion.Left - $groupShape.Left) -lt 0.75 -and
           [math]::Abs($inclusion.Width - $groupShape.Width) -lt 0.75 -and
           [math]::Abs($inclusion.Height - $groupShape.Height) -lt 0.75) 'Matching native inclusion controls'
    $inclusion.ControlFormat.Value = -4146
    Check ($detail.Range('A4').Value2 -eq $false -and $overview.Range('R18').Value2 -eq 10) 'Inclusion checkbox recalculation'
    $replacement = $controls | Where-Object { $_.TopLeftCell.Address() -eq '$H$2' }
    Check ($null -ne $replacement -and $detail.Range('H2').Value2 -eq $true) 'Replacement checkbox link'
    $replacement.ControlFormat.Value = -4146
    Check ($detail.Range('H2').Value2 -eq $false -and $overview.Range('R16').Value2 -eq 0) 'Replacement checkbox recalculation'

    $sort = $detail.ListObjects.Item(1).Sort
    $sort.SortFields.Clear()
    $null = $sort.SortFields.Add($detail.ListObjects.Item(1).ListColumns.Item('记录编号').DataBodyRange, 0, 2)
    $sort.Apply()
    $overview.Range('B42').Value2 = 'INV-002'
    Check ($detail.Range('B3').Value2 -ceq 'INV-002' -and $detail.Range('B4').Value2 -ceq 'INV-001' -and
           $groupFirst.Value -eq -4146 -and $groupSecond.Value -eq 1 -and $overview.Range('R18').Value2 -eq 15) 'Sorted group links'
    $book.Save()
    $book.Close($false)
    $book = $app.Workbooks.Open($result.output, 0, $true)
    $detail = $book.Worksheets.Item(3)
    $saved = $detail.CheckBoxes()
    $checked = @()
    for ($i = 1; $i -le $saved.Count; $i++) {
        $box = $saved.Item($i)
        if (!$box.Enabled -and $box.Value -eq 1) { $checked += $box }
    }
    Check ($checked.Count -eq 1 -and $checked[0].TopLeftCell.Address() -eq '$A$3') 'Saved native group checkbox'
    Write-Output "$Engine $($app.Version) verified a desktop-saved template, hyperlinks, Notes, dropdowns, table and live controls."
} finally {
    if ($book) { $book.Close($false) }
    if ($app) {
        $app.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
    $resolved = Get-Item -LiteralPath $root
    if ($resolved.Parent.FullName -eq $tempParent -and $resolved.Name -like 'wly-historical-office-*' -and
        -not ($resolved.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        Remove-Item -LiteralPath $resolved.FullName -Recurse -Force
    }
}

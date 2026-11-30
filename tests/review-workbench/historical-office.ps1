param(
    [Parameter(Mandatory)] [string] $Python,
    [ValidateSet('Excel.Application', 'ket.Application')] [string] $Engine = 'Excel.Application'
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
print(fixture(Path(sys.argv[2]), '任务', [('0007', 10, True, 'DUP-001'),
                                        ('0007', 15, False, 'DUP-001'), ('42', 11, True, None)]))
'@
    $source = & $Python -B -X utf8 -c $build $testDirectory $root
    Check ($LASTEXITCODE -eq 0) 'Could not build the source workbook'
    $app = New-Object -ComObject $Engine
    $app.DisplayAlerts = $false
    $book = $app.Workbooks.Open($source, 0, $false)
    $book.Worksheets.Item(1).Range('B42').Value2 = 'INV-002'
    $book.Save()
    $book.Close($false)
    $book = $null

    $script = Join-Path $testDirectory '../wly-invoice-organization/scripts/historical_dedup.py'
    $selection = (& $Python -B -X utf8 $script candidates $source) | ConvertFrom-Json
    $result = (& $Python -B -X utf8 $script generate $source --base $source --confirmed $selection.confirmation) | ConvertFrom-Json
    Check ($result.status -eq 'published') "Could not generate from a desktop-saved base: $($result.reason)"

    $book = $app.Workbooks.Open($result.output, 0, $true)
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
    foreach ($link in @($sources.Range('C2').Hyperlinks.Item(1), $detail.Range('K2').Hyperlinks.Item(1))) {
        $target = Join-Path (Split-Path -LiteralPath $result.output) ([uri]::UnescapeDataString($link.Address))
        Check (Test-Path -LiteralPath $target -PathType Leaf) 'Source or evidence link target'
    }
    $overview.Range('B42').Value2 = 'INV-001'
    Check ($overview.Range('R18').Value2 -eq 21 -and $detail.Range('A2').Value2 -ceq '☑') 'Group selection recalculation'
    $controls = @()
    for ($index = 1; $index -le $detail.Shapes.Count; $index++) {
        $shape = $detail.Shapes.Item($index)
        if ($shape.Type -eq 8) { $controls += $shape }
    }
    Check ($controls.Count -eq 4) 'Expected four regenerated form controls'
    $replacement = $controls | Where-Object { $_.ControlFormat.LinkedCell -eq '$AF$2' }
    Check ($null -ne $replacement -and $detail.Range('H2').Value2 -eq $true) 'Replacement checkbox link'
    $replacement.ControlFormat.Value = -4146
    Check ($detail.Range('H2').Value2 -eq $false -and $overview.Range('R16').Value2 -eq 0) 'Replacement checkbox recalculation'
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

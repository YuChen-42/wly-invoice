param(
    [Parameter(Mandatory)] [string] $Workbook,
    [ValidateSet('Excel.Application', 'ket.Application')] [string] $Engine = 'Excel.Application'
)

$ErrorActionPreference = 'Stop'
$resolved = (Resolve-Path -LiteralPath $Workbook).Path

function Check($Condition, $Message) {
    if (-not $Condition) { throw $Message }
}

$app = New-Object -ComObject $Engine
$book = $null
$alerts = $app.DisplayAlerts
try {
    $app.DisplayAlerts = $false
    $book = $app.Workbooks.Open($resolved, 0, $true)
    Check ($book.Worksheets.Count -eq 5) 'Unexpected worksheet count'
    $overview = $book.Worksheets.Item(1)
    $orders = $book.Worksheets.Item(2)
    $invoices = $book.Worksheets.Item(3)
    $metadata = $book.Worksheets.Item(5)
    Check ($metadata.Name -eq '_HTML_Review' -and $metadata.Visible -eq 0) 'Review metadata is not hidden'
    Check ($metadata.Range('B1').Value2 -eq '1' -and $metadata.Range('C4').Value2 -eq 'total') 'Invalid review metadata'
    Check ($orders.ListObjects.Count -eq 1 -and $invoices.ListObjects.Count -eq 1) 'Detail tables missing'
    $options = '未审核,核对无误,修改后确认,核对完成（存在无法确定项）,修改后确认（存在无法确定项）,审核不通过'
    foreach ($review in @($orders.Range('N2').Validation, $invoices.Range('K2').Validation)) {
        Check ($review.Type -eq 3 -and $review.Formula1 -ceq $options) 'Six-option review dropdown missing'
    }
    $states = @($orders.Range('N2').Value2, $orders.Range('N3').Value2, $invoices.Range('K2').Value2,
                $invoices.Range('K3').Value2, $invoices.Range('K4').Value2)
    $expectedStates = '核对无误,核对完成（存在无法确定项）,修改后确认（存在无法确定项）,修改后确认,审核不通过'
    Check (($states -join ',') -ceq $expectedStates) 'Review conclusions were not restored'
    $retained = ($invoices.Range('C4').Value2 -ceq '000009' -and $invoices.Range('E4').Value2 -ceq '=1+2' -and
                 !$invoices.Range('E4').HasFormula -and $invoices.Range('J4').Hyperlinks.Count -eq 1)
    Check $retained 'Rejected record values or evidence link were lost'
    Check ($orders.Range('J2').Validation.Type -eq 3) 'Substitution dropdown missing'
    Check ($orders.Range('M2').Hyperlinks.Item(1).Address -eq $orders.Range('M3').Hyperlinks.Item(1).Address) 'Same-source hyperlink diverged'
    Check ($invoices.Range('J3').Hyperlinks.Item(1).Address -match 'SRC-003') 'Nested invoice link missing'
    Check ($orders.Range('H3').Comment.Text()) 'Original comment missing'
    Check ($orders.Range('O1').EntireColumn.Hidden -and $invoices.Range('L1').EntireColumn.Hidden) 'Baseline columns are visible'
    Check ($invoices.Range('C2').Value2 -is [string] -and $invoices.Range('C2').Value2 -ceq '000007') 'Invoice number lost its text format'
    Check ($invoices.Range('M2').Value2 -ceq '00002' -and $null -eq $invoices.Range('E2').Value2) 'AI baseline or blank field changed'
    Check ($overview.Range('A10').Formula -eq '=H19+R18' -and
           $overview.Range('F10').Formula -eq '=MAX(0,H18-R16)' -and
           $invoices.Range('F2').HasFormula) 'Formulas missing'
    Check ($orders.Shapes.Count -ge 2 -and $invoices.Shapes.Count -ge 4) 'Form controls missing'
    Check ($orders.Shapes.Item(1).FormControlType -eq 1 -and $invoices.Shapes.Item(1).FormControlType -eq 1) 'Controls are not native checkboxes'
    Check ($orders.Range('A2').Value2 -is [bool] -and $invoices.Range('A2').Value2 -is [bool]) 'Checkbox Boolean values missing'
    Check ($orders.Range('H2').FormatConditions.Count -gt 0 -and $orders.Range('H2').NumberFormat -eq '#,##0.00') 'Amount format missing'

    Write-Output "$Engine $($app.Version) opened the reviewed XLSX and verified sheets, tables, formulas, formats, dropdowns, Notes, links, checkboxes and hidden AI values."
} finally {
    if ($book) { $book.Close($false) }
    $app.DisplayAlerts = $alerts
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}

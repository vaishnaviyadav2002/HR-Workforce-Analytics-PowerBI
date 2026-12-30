# Create a separate native-refresh workbook using the Excel COM object model.
# Run on Windows with desktop Excel. The existing verified workbook is never overwritten.
param([string]$Root = (Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference = 'Stop'
$rootPath = (Resolve-Path -LiteralPath $Root).Path
$source = Join-Path $rootPath 'Data_Quality_Report.xlsx'
$target = Join-Path $rootPath 'Data_Quality_Report_Refreshable.xlsx'
if (-not (Test-Path -LiteralPath $source)) { throw "Missing $source" }
if (Test-Path -LiteralPath $target) { throw "Refreshable workbook already exists. Move it aside before rerun." }
Copy-Item -LiteralPath $source -Destination $target
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Open($target)
    $m = Get-Content -LiteralPath (Join-Path $rootPath 'Audit.pq') -Raw
    $employeeM = @'
let
    Source = EmployeeAudit,
    Accepted = Table.SelectRows(Source, each [Decision] = "Accept"),
    Columns = Table.SelectColumns(Accepted, {"EmployeeID","Department","Email","Phone","DateOfBirth","HireDate","LeavingDate","EmploymentStatus","JobRole","Location"}),
    Types = Table.TransformColumnTypes(Columns, {{"EmployeeID",type text},{"Department",type text},{"Email",type text},{"Phone",type text},{"DateOfBirth",type date},{"HireDate",type date},{"LeavingDate",type date},{"EmploymentStatus",type text},{"JobRole",type text},{"Location",type text}}, "en-GB")
in
    Types
'@
    $rejectM = 'let Source = EmployeeAudit, Review = Table.SelectRows(Source, each [Decision] = "Review") in Review'
    $queries = [ordered]@{ EmployeeAudit=$m; Employees=$employeeM; Rejected=$rejectM }
    foreach ($name in $queries.Keys) {
        $null = $book.Queries.Add($name, $queries[$name])
    }
    # Keep formula references to named tables stable by using temporary output
    # sheets, then retarget the Summary formulas to the refreshed query tables.
    foreach ($name in $queries.Keys) {
        $sheet = $book.Worksheets.Item($name)
        $old = $sheet.ListObjects.Item(1)
        $old.Name = "Snapshot_$name"
        $old.Delete()
        $connection = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$name;Extended Properties=`"`""
        $list = $sheet.ListObjects.Add(0, $connection, $true, 1, $sheet.Range('A1'))
        $list.Name = $name
        $qt = $list.QueryTable
        $qt.CommandType = 2
        $qt.CommandText = "SELECT * FROM [$name]"
        $qt.BackgroundQuery = $false
        $null = $qt.Refresh($false)
        $sheet.UsedRange.Columns.AutoFit() | Out-Null
        Write-Output ("{0}: {1} rows" -f $name, $list.ListRows.Count)
    }
    $summary = $book.Worksheets.Item('Summary')
    $formulas = @('=ROWS(EmployeeAudit[EmployeeID])','=ROWS(Employees[EmployeeID])','=ROWS(Rejected[EmployeeID])','=B2-B3-B4','=SUM(EmployeeAudit[HasError])/B2','=SUM(EmployeeAudit[AfterError])/B2','=1-B6','=1-B7','=SUM(EmployeeAudit[HasError])-SUM(EmployeeAudit[AfterError])','=COUNTIF(Employees[EmploymentStatus],"Active")','=COUNTIF(Employees[EmploymentStatus],"Left")')
    for ($i=0; $i -lt $formulas.Count; $i++) { $summary.Cells.Item($i+2,2).Formula = $formulas[$i] }
    $flags = @('MissingEmail','MissingPhone','MissingDOB','BadDepartment','DuplicateID','MissingID')
    for ($i=0; $i -lt $flags.Count; $i++) {
        $flag = $flags[$i]
        $afterFlag = if ($flag -eq 'BadDepartment') { 'StillBadDepartment' } else { $flag }
        $summary.Cells.Item($i+16,2).Formula = "=SUM(EmployeeAudit[$flag])"
        $summary.Cells.Item($i+16,3).Formula = "=SUM(EmployeeAudit[$afterFlag])"
    }
    $summary.Range('D8').Value2 = 'Native Power Query tables loaded from Raw. Refresh All to rerun the saved queries.'
    $book.Worksheets.Item('ReadMe').Range('B9').Value2 = 'Native Excel queries are installed. Update the Raw table (not the original CSV), Refresh All, verify Summary, save.'
    $book.RefreshAll()
    $excel.CalculateUntilAsyncQueriesDone()
    $excel.CalculateFullRebuild()
    $expect=@{B2=503; B3=475; B4=28; B5=0;B10=18;B11=439;B12=36}
    foreach ($cell in $expect.Keys) {
        $actual=$summary.Range($cell).Value2
        if ([double]$actual -ne [double]$expect[$cell]) { throw "Validation failed at ${cell}: expected $($expect[$cell]), got $actual" }
    }
    $summary.Activate()
    $book.Save()
    Write-Output "Validated native refresh: 503 raw, 475 accepted, 28 review, 439 active"
}
finally {
    if ($null -ne $book) { $book.Close($false) }
    if ($null -ne $excel) { $excel.Quit() }
    if ($null -ne $book) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($book) }
    if ($null -ne $excel) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
}

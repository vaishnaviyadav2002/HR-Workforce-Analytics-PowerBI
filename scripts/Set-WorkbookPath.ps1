# Select the local workbook for the editable Power BI Project.
param([string]$Root=(Split-Path -Parent $PSScriptRoot))
$ErrorActionPreference='Stop'
$rootPath=(Resolve-Path -LiteralPath $Root).Path
$workbook=Join-Path $rootPath 'Data_Quality_Report_Refreshable.xlsx'
if (-not (Test-Path -LiteralPath $workbook)) { $workbook=Join-Path $rootPath 'Data_Quality_Report.xlsx' }
if (-not (Test-Path -LiteralPath $workbook)) { throw "Workbook not found." }
$modelPath=Join-Path $rootPath 'dashboard\HR.SemanticModel\model.bim'
$model=Get-Content -LiteralPath $modelPath -Raw | ConvertFrom-Json
($model.model.expressions | Where-Object name -eq 'WorkbookPath').expression='"'+$workbook.Replace('"','""')+'" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'
$json=$model | ConvertTo-Json -Depth 100
[IO.File]::WriteAllText($modelPath,$json,[Text.UTF8Encoding]::new($false))
Write-Output "Power BI workbook selected: $workbook"

# ============================================================
# Upload-ExcelToAzureTable.ps1
# Azure DevOps Release Pipeline - Azure PowerShell Task
#
# REQUIRED PIPELINE VARIABLES:
#   $(StorageAccountName)   - e.g. mystorageaccount
#   $(TableName)            - e.g. MyTable
#   $(ExcelFilePath)        - e.g. $(System.DefaultWorkingDirectory)/data/myfile.xlsx
#
# OPTIONAL PIPELINE VARIABLES:
#   $(ResourceGroupName)    - needed only if using key-based auth fallback
#
# PREREQUISITES:
#   - The pipeline agent must have the ImportExcel module available,
#     OR the script will install it automatically (requires internet access).
#   - The service connection used must have Storage Table Data Contributor
#     (or Storage Account Contributor) on the target storage account.
# ============================================================


$StorageAccountName = $env:StorageAccountName
$TableName          = $env:TableName
$ExcelFilePath      = $env:ExcelFilePath

# ── Validate inputs ──────────────────────────────────────────
if (-not $StorageAccountName) { throw "StorageAccountName is required." }
if (-not $TableName)          { throw "TableName is required." }
if (-not $ExcelFilePath)      { throw "ExcelFilePath is required." }
if (-not (Test-Path $ExcelFilePath)) { throw "Excel file not found: $ExcelFilePath" }
 
Write-Host "Storage Account : $StorageAccountName"
Write-Host "Table Name      : $TableName"
Write-Host "Excel File      : $ExcelFilePath"
 
# ── Ensure ImportExcel module is available ───────────────────
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "Installing ImportExcel module..."
    Install-Module -Name ImportExcel -Scope CurrentUser -Force -AllowClobber
}
Import-Module ImportExcel -ErrorAction Stop
 
# ── Read Excel data ──────────────────────────────────────────
Write-Host "Reading Excel file..."
 
# Discover the actual first worksheet name (avoids integer-index bug in ImportExcel)
$worksheetName = (Get-ExcelSheetInfo -Path $ExcelFilePath | Select-Object -First 1).Name
Write-Host "Using worksheet : $worksheetName"
 
# Import-Excel returns a single object (not array) when there is only one data row;
# wrap in @() to normalise to array in all cases.
$rows = @(Import-Excel -Path $ExcelFilePath -WorksheetName $worksheetName)
 
Write-Host "Rows read       : $($rows.Count)"
 
if ($rows.Count -eq 0) {
    throw "No data rows found in the Excel file. Check that the header is on row 1 and data starts on row 2."
}
 
# Detect all column names (schema) from the first row object
$allColumns = $rows[0].PSObject.Properties.Name
Write-Host "Detected columns: $($allColumns -join ', ')"
 
if ($allColumns[0] -ne "PartitionKey" -or $allColumns[1] -ne "RowKey") {
    throw "First two columns must be 'PartitionKey' and 'RowKey'. Found: '$($allColumns[0])', '$($allColumns[1])'"
}
 
$dataColumns = $allColumns | Select-Object -Skip 2
 
# ── Get storage account context (uses the ADO service connection identity) ──
Write-Host "Connecting to Storage Account..."
$storageAccount = Get-AzStorageAccount | Where-Object { $_.StorageAccountName -eq $StorageAccountName }
 
if (-not $storageAccount) {
    throw "Storage account '$StorageAccountName' not found in current subscription. Check the service connection permissions."
}
 
$ctx = $storageAccount.Context
 
# ── Ensure the table exists ──────────────────────────────────
$table = Get-AzStorageTable -Name $TableName -Context $ctx -ErrorAction SilentlyContinue
if (-not $table) {
    Write-Host "Table '$TableName' not found. Creating..."
    $table = New-AzStorageTable -Name $TableName -Context $ctx
}
$cloudTable = $table.CloudTable
 
# ── Upload rows ──────────────────────────────────────────────
$successCount = 0
$failCount    = 0
$rowIndex     = 1
 
foreach ($row in $rows) {
    $partitionKey = [string]$row.PartitionKey
    $rowKey       = [string]$row.RowKey
 
    if ([string]::IsNullOrWhiteSpace($partitionKey) -or [string]::IsNullOrWhiteSpace($rowKey)) {
        Write-Warning "Row $rowIndex skipped: PartitionKey or RowKey is empty."
        $rowIndex++
        $failCount++
        continue
    }
 
    try {
        # Build the entity
        $entity = New-Object -TypeName Microsoft.Azure.Cosmos.Table.DynamicTableEntity `
                             -ArgumentList $partitionKey, $rowKey
 
        foreach ($col in $dataColumns) {
            $value = $row.$col
            if ($null -ne $value) {
                $entity.Properties[$col] = `
                    New-Object Microsoft.Azure.Cosmos.Table.EntityProperty([string]$value)
            }
        }
 
        # Upsert (insert or replace)
        $operation = [Microsoft.Azure.Cosmos.Table.TableOperation]::InsertOrReplace($entity)
        $cloudTable.Execute($operation) | Out-Null
 
        $successCount++
    }
    catch {
        Write-Warning "Row $rowIndex (PK='$partitionKey', RK='$rowKey') failed: $_"
        $failCount++
    }
 
    $rowIndex++
}
 
# ── Summary ──────────────────────────────

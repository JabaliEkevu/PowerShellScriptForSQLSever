################################################################################
#                               GLOBAL EXCEL FILES                             #
################################################################################

$ExcelFile1  = "C:\PATH\TO\FILE\Excel_File.xlsx"
$ExcelFile2 = "C:\Path\TO\FILE\Excel_Edit_File.xlsx"




################################################################################
# === STEP 1: Open, Save, Close Each Excel Files ===
################################################################################

$excelFiles = @(
    $ExcelFile1
)

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false

foreach ($file in $excelFiles) {
    if (Test-Path $file) {
        Write-Host "Processing $file..."
        $workbook = $excel.Workbooks.Open($file)
        $workbook.Save()
        $workbook.Close()
    } else {
        Write-Warning "File not found: $file"
    }
}

$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

Write-Host "All Excel files saved successfully."



################################################################################
# === STEP 2: Update Excel Edit File ===
################################################################################

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$File = $ExcelFile2

if (Test-Path $File) {
    Write-Host "Modifying $File..."

    $workbook = $excel.Workbooks.Open($File)
    $sheet = $workbook.Sheets.Item(1)

    # Write Header and Date
    $sheet.Cells.Item(1, 1).Value2 = "Date (Started)"
    $sheet.Columns.Item(1).AutoFit()

    #Enter chosen date into cell
    $oneWeekAgo = (Get-Date).AddDays(-7).ToString("MM/dd/yy")
    $sheet.Cells.Item(2, 1).Value2 = "$oneWeekAgo"

    $workbook.Save()
    $workbook.Close()

    Write-Host "File modified and saved."
} else {
    Write-Warning "File not found: $File"
}

$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null


################################################################################
# === STEP 3: DELETE OLD DATA ===
################################################################################

$server = "YOUR SERVER NAME"
$database = "YOUR DATABASE NAME"

#Get Date
$currentDate = Get-Date
$dateFrom = $currentDate.AddDays(-7).ToString("yyyy-MM-dd")
$dateTo = $currentDate.ToString("yyyy-MM-dd")

Write-Host "Date range: From $dateFrom to $dateTo" #display dates

$deleteQuery = @"
DELETE FROM [dbo].[YOUR TABLE NAME]
WHERE [COLUMN NAME] BETWEEN '$dateFrom' AND '$dateTo';
"@

Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $deleteQuery -TrustServerCertificate
Write-Host "Old data deleted from main tableS."


################################################################################
# === STEP 4: IMPORT EXCEL_FILE1 DATA INTO STAGING TABLE ===
################################################################################

Write-Host "Importing data from: $ExcelFile1"
$excelData = Import-Excel -Path $ExcelFile1

$deleteQuery = "DELETE FROM dbo.[YOUR STAGING TABLE NAME]"
Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $deleteQuery -TrustServerCertificate
Write-Host "Staging table cleared."

foreach ($row in $excelData) {
    $ROW1 = $row.'YOUR ROW NAME' -replace "'", "''"
    $ROW2 = $row.'YOUR ROW NAME' -replace "'", "''"

    function GetValueOrNull($val) {
        if ($null -eq $val -or $val -eq "") { return "NULL" }
        elseif ($val -is [string]) { return "'$($val -replace "'", "''")'" }
        else { return $val }
    }

   
    $insertQuery = @"
INSERT INTO dbo.[YOUR STAGING TABLE]
([COL1], [COL2], [COL3])
VALUES (YOUR VALUES)
"@

    Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $insertQuery -TrustServerCertificate
}

Write-Host "Data imported into staging table."



################################################################################
# === STEP 7: IMPORT EXCEL_FILE2 DATA INTO STAGING TABLE ===
################################################################################

Write-Host "Importing data from: $ExcelFile2"
$excelData = Import-Excel -Path $ExcelFile2

$deleteQuery = "DELETE FROM dbo.[YOUR STAGING TABLE]"
Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $deleteQuery -TrustServerCertificate
Write-Host "Staging table cleared."

foreach ($row in $excelData) {
    $dateStarted = $row.'YOUR ROW' -replace "'", "''"
    $agentHours = GetValueOrNull $row.'YOUR ROW'

    $insertQuery = @"
INSERT INTO YOUR STAGING TABLE
"@

    Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $insertQuery -TrustServerCertificate
}

Write-Host "Data imported into staging table."


################################################################################
# === STEP 8: Run INSERT queries from STAGING to MAIN ===
################################################################################

# Set variables
$server = "YOUR SERVER"
$database = "YOUR DATA"

# Get today's date
$currentDate = Get-Date

# Calculate $dateFrom (7 days ago) and $dateTo (7 days from today)
$dateFrom = $currentDate.AddDays(-7).ToString("yyyy-MM-dd")
$dateTo = $currentDate.AddDays(-1).ToString("yyyy-MM-dd")

# Output the calculated dates for reference
Write-Host "Date range: From $dateFrom to $dateTo"

$insertQuery = @"
YOUR INSERT QUERY
)
SELECT 
    YOUR DATA
FROM dbo.[YOUR STAGING TABLE]
WHERE [YOUR COL] BETWEEN '$dateFrom' AND '$dateTo';

INSERT INTO dbo.[YOUR MAIN TABLE] (
    YOUR DATA
)

INSERT INTO dbo.[YOUR MAIN TABLE]

SELECT
   YOUR DATA

FROM dbo.[YOUR STAGING TABLE]
WHERE DATA MATCHES;
"@

Invoke-Sqlcmd -ServerInstance $server -Database $database -Query $insertQuery -TrustServerCertificate
Write-Host "New data inserted into MAIN tables."




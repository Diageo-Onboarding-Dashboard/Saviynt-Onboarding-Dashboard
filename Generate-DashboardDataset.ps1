# ------------------------------------------------------------
# Dashboard Excel-to-JSON Publisher
# ------------------------------------------------------------

$ExcelPath = "C:\Users\r.pal\Downloads\Diageo-App onboarding & Enhancements.xlsx"

# Change this to your local GitHub repository folder
$JsonPath = "C:\Users\r.pal\OneDrive - Simeio Solutions\Desktop\Dashboard POC\GitHub\dataset.json"

# Worksheets included in the dashboard dataset
$WorksheetNames = @(
    "Pipeline Apps",
    "Factory - Backlog"
)

Import-Module ImportExcel -ErrorAction Stop

if (-not (Test-Path $ExcelPath)) {
    Write-Error "Excel workbook was not found: $ExcelPath"
    exit 1
}

$package = Open-ExcelPackage -Path $ExcelPath

try {
    $sheets = [ordered]@{}

    foreach ($worksheetName in $WorksheetNames) {

        $worksheet = $package.Workbook.Worksheets[$worksheetName]

        if ($null -eq $worksheet) {
            Write-Warning "Worksheet not found: $worksheetName"
            continue
        }

        $rows = @()

        if ($null -ne $worksheet.Dimension) {

            $lastRow = $worksheet.Dimension.End.Row
            $lastColumn = $worksheet.Dimension.End.Column

            for ($rowNumber = 1; $rowNumber -le $lastRow; $rowNumber++) {

                $row = @()

                for (
                    $columnNumber = 1;
                    $columnNumber -le $lastColumn;
                    $columnNumber++
                ) {
                    $value = $worksheet.Cells[
                        $rowNumber,
                        $columnNumber
                    ].Value

                    if ($value -is [DateTime]) {
                        $value = $value.ToString("o")
                    }

                    $row += $value
                }

                # Remove empty values from the end of the row
                while (
                    $row.Count -gt 0 -and
                    $null -eq $row[$row.Count - 1]
                ) {
                    if ($row.Count -eq 1) {
                        $row = @()
                    }
                    else {
                        $row = $row[0..($row.Count - 2)]
                    }
                }

                $rows += ,$row
            }

            # Remove completely empty rows from the end
            while (
                $rows.Count -gt 0 -and
                $rows[$rows.Count - 1].Count -eq 0
            ) {
                if ($rows.Count -eq 1) {
                    $rows = @()
                }
                else {
                    $rows = $rows[0..($rows.Count - 2)]
                }
            }
        }

        $sheets[$worksheetName] = $rows
    }

    $dataset = [ordered]@{
        schemaVersion = 1
        generatedAt   = (Get-Date).ToUniversalTime().ToString("o")
        sourceFile    = [System.IO.Path]::GetFileName($ExcelPath)
        sheets        = $sheets
    }

    $destinationFolder = Split-Path $JsonPath -Parent

    if (-not (Test-Path $destinationFolder)) {
        New-Item `
            -ItemType Directory `
            -Path $destinationFolder `
            -Force | Out-Null
    }

    $dataset |
        ConvertTo-Json -Depth 100 -Compress |
        Set-Content -Path $JsonPath -Encoding UTF8

    Write-Host "Dataset generated successfully." -ForegroundColor Green
    Write-Host "Source: $ExcelPath"
    Write-Host "Output: $JsonPath"
    Write-Host "Generated: $($dataset.generatedAt)"
}
finally {
    Close-ExcelPackage $package -NoSave
}
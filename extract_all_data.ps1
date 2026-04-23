# Comprehensive data extraction script for all CBMS tables
$excelFile = "1102315 City of Panabo, Davao del Norte - 2024 CBMS Statistical Tables - Copy.xlsx"
$fullPath = Join-Path $PSScriptRoot $excelFile

Write-Host "Extracting data from all CBMS sheets..."

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $workbook = $excel.Workbooks.Open($fullPath)
    
    $allData = @{}
    
    # Process each sheet
    for ($i = 1; $i -le $workbook.Sheets.Count; $i++) {
        $sheet = $workbook.Sheets.Item($i)
        $sheetName = $sheet.Name
        $usedRange = $sheet.UsedRange
        $rowCount = $usedRange.Rows.Count
        $colCount = $usedRange.Columns.Count
        
        Write-Host "Processing: $sheetName ($rowCount rows, $colCount columns)"
        
        $sheetData = @{
            title = $sheetName
            headers = @()
            data = @()
            metadata = @{
                rows = $rowCount
                columns = $colCount
            }
        }
        
        # Extract headers (first non-empty row)
        $headerRow = 1
        for ($r = 1; $r -le [Math]::Min(10, $rowCount); $r++) {
            $hasData = $false
            $tempHeaders = @()
            for ($c = 1; $c -le $colCount; $c++) {
                $cellValue = $sheet.Cells.Item($r, $c).Value2
                if ($cellValue -ne $null) {
                    $hasData = $true
                    $tempHeaders += [string]$cellValue
                } else {
                    $tempHeaders += ""
                }
            }
            if ($hasData) {
                $headerRow = $r
                $sheetData.headers = $tempHeaders
                break
            }
        }
        
        # Extract data rows
        for ($r = $headerRow + 1; $r -le $rowCount; $r++) {
            $rowData = @()
            $hasRowData = $false
            for ($c = 1; $c -le $colCount; $c++) {
                $cellValue = $sheet.Cells.Item($r, $c).Value2
                if ($cellValue -ne $null) {
                    $hasRowData = $true
                    $rowData += $cellValue
                } else {
                    $rowData += $null
                }
            }
            if ($hasRowData) {
                $sheetData.data += $rowData
            }
        }
        
        $allData[$sheetName] = $sheetData
    }
    
    # Save all data as JSON
    $jsonOutput = $allData | ConvertTo-Json -Depth 10
    $jsonOutput | Out-File -FilePath "cbms_all_data.json" -Encoding UTF8
    
    $workbook.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    
    Write-Host "Data extraction complete. All data saved to cbms_all_data.json"
    
} catch {
    Write-Host "Error: $_"
}

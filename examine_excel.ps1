# Simple script to examine Excel file structure
$excelFile = "1102315 City of Panabo, Davao del Norte - 2024 CBMS Statistical Tables - Copy.xlsx"
$fullPath = Join-Path $PSScriptRoot $excelFile

Write-Host "Examining Excel file: $excelFile"

# Try to create Excel COM object
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $workbook = $excel.Workbooks.Open($fullPath)
    
    Write-Host "`n=== Excel Sheets Found ==="
    $sheets = @()
    for ($i = 1; $i -le $workbook.Sheets.Count; $i++) {
        $sheet = $workbook.Sheets.Item($i)
        $sheetName = $sheet.Name
        $sheets += $sheetName
        Write-Host "$i. $sheetName"
        
        # Get basic info about the sheet
        $usedRange = $sheet.UsedRange
        $rowCount = $usedRange.Rows.Count
        $colCount = $usedRange.Columns.Count
        Write-Host "   Rows: $rowCount, Columns: $colCount"
        
        # Show first few rows as sample
        Write-Host "   Sample data:"
        for ($row = 1; $row -le [Math]::Min(5, $rowCount); $row++) {
            $rowData = @()
            for ($col = 1; $col -le [Math]::Min(5, $colCount); $col++) {
                $cellValue = $sheet.Cells.Item($row, $col).Value2
                if ($cellValue -ne $null) {
                    $cellValue = [string]$cellValue
                    if ($cellValue.Length -gt 30) {
                        $cellValue = $cellValue.Substring(0, 30) + "..."
                    }
                } else {
                    $cellValue = "[empty]"
                }
                $rowData += $cellValue
            }
            Write-Host "   Row $row`: $($rowData -join ' | ')"
        }
        Write-Host ""
    }
    
    # Save sheet names to a text file for reference
    $sheets | Out-File -FilePath "excel_sheets.txt" -Encoding UTF8
    
    $workbook.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    
    Write-Host "Excel examination complete. Sheet names saved to excel_sheets.txt"
    
} catch {
    Write-Host "Error accessing Excel file: $_"
    Write-Host "Please ensure Excel is installed and the file exists."
}

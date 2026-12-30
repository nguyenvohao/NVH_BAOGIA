param(
    [Parameter(Mandatory = $true)][string]$TemplatePath,
    [Parameter(Mandatory = $true)][string]$DataJsonPath,
    [Parameter(Mandatory = $true)][string]$OutputPath
)

$ErrorActionPreference = "Stop"

if (-not (Test-Path -LiteralPath $TemplatePath)) {
    throw "Template not found: $TemplatePath"
}
if (-not (Test-Path -LiteralPath $DataJsonPath)) {
    throw "Data JSON not found: $DataJsonPath"
}

$data = Get-Content -LiteralPath $DataJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json

$outDir = Split-Path -Parent $OutputPath
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$tempXlsx = Join-Path $env:TEMP ("baogia_build_" + [guid]::NewGuid().ToString("N") + ".xlsx")
Copy-Item -LiteralPath $TemplatePath -Destination $tempXlsx -Force

$excel = $null
$wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $wb = $excel.Workbooks.Open($tempXlsx)

    # ---- Sheet "Dien tich" ----
    $wsDT = $wb.Worksheets.Item("Dien tich")
    $wsDT.Range("A3:H68").UnMerge()
    $wsDT.Range("A3:H68").Clear()

    $wsDT.Cells.Item(1, 1).Value2 = "STT"
    $wsDT.Cells.Item(1, 2).Value2 = "Hạng mục"
    $wsDT.Cells.Item(1, 3).Value2 = "Diện tích"
    $wsDT.Cells.Item(1, 4).Value2 = "Hệ số"
    $wsDT.Cells.Item(1, 5).Value2 = "Số lượng"
    $wsDT.Cells.Item(1, 6).Value2 = "Tổng diện tích"
    $wsDT.Cells.Item(1, 7).Value2 = "Ghi chú"
    $wsDT.Cells.Item(1, 8).Value2 = "Nguồn (Trang PDF)"
    $wsDT.Range("H1:H2").Merge()
    $wsDT.Cells.Item(2, 3).Value2 = "m2"
    $wsDT.Cells.Item(2, 4).Value2 = "-"
    $wsDT.Cells.Item(2, 5).Value2 = "-"
    $wsDT.Cells.Item(2, 6).Value2 = "m2"
    $wsDT.Range("A1:H2").Font.Bold = $true
    $wsDT.Range("A1:H2").HorizontalAlignment = -4108
    $wsDT.Range("A1:H2").VerticalAlignment = -4108
    $wsDT.Range("H1:H2").WrapText = $true

    $r = 3
    $longNoteRows = @()
    foreach ($item in $data.rows) {
        if ($item.type -eq "section") {
            $wsDT.Cells.Item($r, 1).Value2 = [string]$item.code
            $wsDT.Cells.Item($r, 2).Value2 = [string]$item.name
            $wsDT.Range("B${r}:H${r}").Merge()
            $wsDT.Range("A${r}:H${r}").Font.Bold = $true
            $wsDT.Range("A${r}:H${r}").Interior.Color = 14277081
            $wsDT.Cells.Item($r, 1).HorizontalAlignment = -4108
            $wsDT.Range("B${r}:H${r}").HorizontalAlignment = -4131
        } else {
            $wsDT.Cells.Item($r, 1).Value2 = [int]$item.stt
            $wsDT.Cells.Item($r, 2).Value2 = [string]$item.name
            $wsDT.Cells.Item($r, 3).Value2 = [double]$item.area
            $wsDT.Cells.Item($r, 4).Value2 = [double]$item.factor
            $wsDT.Cells.Item($r, 5).Value2 = [int]$item.qty
            $wsDT.Cells.Item($r, 6).Formula = "=PRODUCT(C${r}:E${r})"
            $note = [string]$item.note
            $srcPage = if ($item.source_page) { [string]$item.source_page } else { "Data Missing" }
            $wsDT.Cells.Item($r, 7).Value2 = $note
            $wsDT.Cells.Item($r, 8).Value2 = $srcPage
            $wsDT.Cells.Item($r, 1).HorizontalAlignment = -4108
            $wsDT.Range("D${r}:E${r}").HorizontalAlignment = -4108
            $wsDT.Cells.Item($r, 8).HorizontalAlignment = -4108
            if ($note.Length -gt 48 -or $srcPage.Length -gt 18) { $longNoteRows += $r }
        }
        $r++
    }

    $lastDataRow = $r - 1

    # Raw total row
    $rawTotalRow = $r
    $wsDT.Range("A${rawTotalRow}:B${rawTotalRow}").Merge()
    $wsDT.Cells.Item($rawTotalRow, 1).Value2 = "TỔNG DIỆN TÍCH SÀN GỐC (CHƯA HỆ SỐ)"
    $wsDT.Cells.Item($rawTotalRow, 3).Formula = "=SUM(C3:C${lastDataRow})"
    $wsDT.Cells.Item($rawTotalRow, 7).Value2 = [string]$data.raw_total_note
    $wsDT.Cells.Item($rawTotalRow, 8).Value2 = "SUM tự động"
    $wsDT.Range("A${rawTotalRow}:H${rawTotalRow}").Font.Bold = $true
    $wsDT.Range("A${rawTotalRow}:H${rawTotalRow}").Interior.Color = 15921906
    $wsDT.Range("A${rawTotalRow}:B${rawTotalRow}").HorizontalAlignment = -4131
    $wsDT.Range("A${rawTotalRow}:B${rawTotalRow}").WrapText = $true
    $wsDT.Cells.Item($rawTotalRow, 8).HorizontalAlignment = -4108
    $wsDT.Rows.Item($rawTotalRow).RowHeight = 34

    # Auto PDF cross-check row
    $pdfCheckRow = $rawTotalRow + 1
    $hasPdfTotal = ($null -ne $data.pdf_printed_total)
    $wsDT.Range("A${pdfCheckRow}:B${pdfCheckRow}").Merge()
    $wsDT.Cells.Item($pdfCheckRow, 1).Value2 = "CHECK LỆCH SO VỚI TỔNG IN TRONG PDF"
    $wsDT.Range("A${pdfCheckRow}:B${pdfCheckRow}").HorizontalAlignment = -4131
    $wsDT.Range("A${pdfCheckRow}:B${pdfCheckRow}").WrapText = $true
    if ($hasPdfTotal) {
        $wsDT.Cells.Item($pdfCheckRow, 3).Value2 = [double]$data.pdf_printed_total
        $wsDT.Cells.Item($pdfCheckRow, 6).Formula = "=C${rawTotalRow}-C${pdfCheckRow}"
        $wsDT.Cells.Item($pdfCheckRow, 7).Formula = "=IF(ABS(C${rawTotalRow}-C${pdfCheckRow})<0.01,""KHỚP"",""LỆCH! CẦN KIỂM TRA LẠI"")"
        $wsDT.Cells.Item($pdfCheckRow, 8).Value2 = if ($data.pdf_total_source_page) { [string]$data.pdf_total_source_page } else { "Tổng in PDF" }
        $wsDT.Cells.Item($pdfCheckRow, 7).HorizontalAlignment = -4108
        $wsDT.Cells.Item($pdfCheckRow, 8).HorizontalAlignment = -4108
        $wsDT.Range("A${pdfCheckRow}:H${pdfCheckRow}").Font.Bold = $true
        $wsDT.Range("C${pdfCheckRow}:C${pdfCheckRow}").NumberFormat = "#,##0"
        $wsDT.Range("F${pdfCheckRow}:F${pdfCheckRow}").NumberFormat = "#,##0.0"
        # Evaluate check color after calculation below
        $checkDiffRow = $pdfCheckRow
    } else {
        $wsDT.Cells.Item($pdfCheckRow, 3).Value2 = "Data Missing"
        $wsDT.Cells.Item($pdfCheckRow, 7).Value2 = "Chưa có tổng in trong PDF để đối chiếu"
        $wsDT.Cells.Item($pdfCheckRow, 8).Value2 = "N/A"
        $wsDT.Range("A${pdfCheckRow}:H${pdfCheckRow}").Interior.Color = 15921906
        $checkDiffRow = $null
    }
    $wsDT.Rows.Item($pdfCheckRow).RowHeight = 28

    # Converted total row
    $convTotalRow = $pdfCheckRow + 1
    $extraBlockFactor = [double]($data.extra_block_factor)
    $wsDT.Range("A${convTotalRow}:E${convTotalRow}").Merge()
    if ($extraBlockFactor -gt 0) {
        $wsDT.Cells.Item($convTotalRow, 1).Value2 = "TỔNG DIỆN TÍCH QUY ĐỔI 1 BLOCK (HỆ SỐ TẦNG ĐIỂN HÌNH)"
        $wsDT.Cells.Item($convTotalRow, 6).Formula = "=SUM(F3:F${lastDataRow})"
        $wsDT.Cells.Item($convTotalRow, 7).Value2 = "Tổng 1 block"
        $blockRow = $convTotalRow + 1
        $wsDT.Range("A${blockRow}:E${blockRow}").Merge()
        $wsDT.Cells.Item($blockRow, 1).Value2 = "HỆ SỐ CHO BLOCK ĐIỂN HÌNH"
        $wsDT.Cells.Item($blockRow, 6).Value2 = $extraBlockFactor
        $finalConvRow = $blockRow + 1
        $wsDT.Range("A${finalConvRow}:E${finalConvRow}").Merge()
        $wsDT.Cells.Item($finalConvRow, 1).Value2 = "TỔNG DIỆN TÍCH QUY ĐỔI TÍNH PHÍ (BAO GỒM BLOCK ĐIỂN HÌNH)"
        $wsDT.Cells.Item($finalConvRow, 6).Formula = "=F${convTotalRow}+F${convTotalRow}*F${blockRow}"
        $wsDT.Cells.Item($finalConvRow, 7).Value2 = [string]$data.conv_total_note
    } else {
        $wsDT.Cells.Item($convTotalRow, 1).Value2 = "TỔNG DIỆN TÍCH QUY ĐỔI TÍNH PHÍ (HỆ SỐ TẦNG ĐIỂN HÌNH 0.3)"
        $wsDT.Cells.Item($convTotalRow, 6).Formula = "=SUM(F3:F${lastDataRow})"
        $wsDT.Cells.Item($convTotalRow, 7).Value2 = [string]$data.conv_total_note
        $finalConvRow = $convTotalRow
    }

    $wsDT.Range("A${finalConvRow}:H${finalConvRow}").Font.Bold = $true
    $wsDT.Range("A${finalConvRow}:H${finalConvRow}").Interior.Color = 13431551
    $wsDT.Range("A${finalConvRow}:E${finalConvRow}").HorizontalAlignment = -4131
    $wsDT.Range("A${finalConvRow}:E${finalConvRow}").WrapText = $true
    $wsDT.Cells.Item($finalConvRow, 8).Value2 = "Link sang báo giá"
    $wsDT.Cells.Item($finalConvRow, 8).HorizontalAlignment = -4108
    $wsDT.Rows.Item($finalConvRow).RowHeight = 34

    # Formatting
    $wsDT.Range("C3:C${rawTotalRow}").NumberFormat = "#,##0"
    $wsDT.Range("D3:D${lastDataRow}").NumberFormat = "0.0"
    $wsDT.Range("E3:E${lastDataRow}").NumberFormat = "0"
    $wsDT.Range("F3:F${finalConvRow}").NumberFormat = "#,##0.0"

    $tbl = $wsDT.Range("A1:H${finalConvRow}")
    $tbl.Borders.LineStyle = 1
    $tbl.Borders.Weight = 2
    $wsDT.Range("G3:H${finalConvRow}").WrapText = $true
    foreach ($lr in $longNoteRows) { $wsDT.Rows.Item($lr).RowHeight = 32 }

    $wsDT.Columns.Item(1).ColumnWidth = 8
    $wsDT.Columns.Item(2).ColumnWidth = 26
    $wsDT.Columns.Item(3).ColumnWidth = 14
    $wsDT.Columns.Item(4).ColumnWidth = 10
    $wsDT.Columns.Item(5).ColumnWidth = 10
    $wsDT.Columns.Item(6).ColumnWidth = 16
    $wsDT.Columns.Item(7).ColumnWidth = 50
    $wsDT.Columns.Item(8).ColumnWidth = 18

    # Footer notes
    $fn1 = $finalConvRow + 2
    $fn2 = $finalConvRow + 3
    $wsDT.Cells.Item($fn1, 1).Value2 = [string]$data.footer_note_1
    $wsDT.Cells.Item($fn2, 1).Value2 = [string]$data.footer_note_2
    $wsDT.Range("A${fn1}:H${fn1}").Merge()
    $wsDT.Range("A${fn2}:H${fn2}").Merge()
    $wsDT.Range("A${fn1}:H${fn2}").Font.Italic = $true
    $wsDT.Range("A${fn1}:H${fn2}").WrapText = $true
    $wsDT.Rows.Item($fn1).RowHeight = 20
    $wsDT.Rows.Item($fn2).RowHeight = 34

    $wsDT.PageSetup.Orientation = 2
    $wsDT.PageSetup.Zoom = $false
    $wsDT.PageSetup.FitToPagesWide = 1
    $wsDT.PageSetup.FitToPagesTall = 1
    $wsDT.PageSetup.PrintArea = "A1:H${fn2}"

    # ---- Sheet "BAO GIA THIET KE" ----
    $wsBG = $wb.Worksheets.Item("BAO GIA THIET KE")
    $wsBG.Cells.Item(1, 1).Value2 = "BÁO GIÁ THIẾT KẾ`nCÔNG TRÌNH: " + [string]$data.project_title

    $tkcsPrice = [double]$data.tkcs_unit_price
    $tkbvtcPrice = [double]$data.tkbvtc_unit_price

    $wsBG.Cells.Item(3, 3).Formula = "='Dien tich'!F${finalConvRow}"
    $wsBG.Range("D3").Value2 = [double]$tkcsPrice
    $wsBG.Cells.Item(3, 5).Formula = "=D3*C3"

    $wsBG.Cells.Item(4, 3).Formula = "='Dien tich'!F${finalConvRow}"
    $wsBG.Range("D4").Value2 = [double]$tkbvtcPrice
    $wsBG.Cells.Item(4, 5).Formula = "=D4*C4"

    $wsBG.Rows.Item(5).Insert() | Out-Null
    $wsBG.Range("A5:B5").Merge()
    $wsBG.Cells.Item(5, 1).Value2 = "TỔNG CỘNG (CHƯA XUẤT HÓA ĐƠN)"
    $wsBG.Cells.Item(5, 3).Formula = "='Dien tich'!F${finalConvRow}"
    $wsBG.Cells.Item(5, 4).Formula = "=D3+D4"
    $wsBG.Cells.Item(5, 5).Formula = "=SUM(E3:E4)"
    $wsBG.Cells.Item(5, 6).Value2 = "CĐT: " + [string]$data.client + " | Quy mô: " + [string]$data.scale + " | Hồ sơ gốc: " + [string]$data.source_ref

    $rngTotal = $wsBG.Range("A5:H5")
    $rngTotal.Font.Bold = $true
    $rngTotal.Interior.Color = 13431551
    $rngTotal.Borders.LineStyle = 1
    $rngTotal.Borders.Weight = 2
    $wsBG.Cells.Item(5, 6).WrapText = $true
    $wsBG.Rows.Item(5).RowHeight = 52

    $wsBG.Range("C3:C5").NumberFormat = "#,##0.0"
    $wsBG.Range("D3:D5").NumberFormat = "#,##0"
    $wsBG.Range("E3:E5").NumberFormat = "#,##0"

    if ($data.bg_note_1) {
        $wsBG.Cells.Item(10, 1).Value2 = [string]$data.bg_note_1
        $wsBG.Range("A10:H10").Merge()
        $wsBG.Range("A10:H10").WrapText = $true
        $wsBG.Rows.Item(10).RowHeight = 20
    }
    if ($data.bg_note_2) {
        $wsBG.Cells.Item(11, 1).Value2 = [string]$data.bg_note_2
        $wsBG.Range("A11:H11").Merge()
        $wsBG.Range("A11:H11").WrapText = $true
        $wsBG.Rows.Item(11).RowHeight = 32
    }

    if ($wsBG.Columns.Item(3).ColumnWidth -lt 15) { $wsBG.Columns.Item(3).ColumnWidth = 15 }
    if ($wsBG.Columns.Item(4).ColumnWidth -lt 14) { $wsBG.Columns.Item(4).ColumnWidth = 14 }
    if ($wsBG.Columns.Item(5).ColumnWidth -lt 18) { $wsBG.Columns.Item(5).ColumnWidth = 18 }

    $wsBG.PageSetup.Orientation = 2
    $wsBG.PageSetup.Zoom = $false
    $wsBG.PageSetup.FitToPagesWide = 1
    $wsBG.PageSetup.FitToPagesTall = 1
    $wsBG.PageSetup.PrintArea = "A1:H11"

    $wsBG.Activate()
    $excel.CalculateFull()

    if ($null -ne $checkDiffRow) {
        $diffVal = [double]$wsDT.Cells.Item($checkDiffRow, 6).Value2
        $rngCheck = $wsDT.Range("A${checkDiffRow}:H${checkDiffRow}")
        if ([math]::Abs($diffVal) -lt 0.01) {
            # Soft green fill + dark green text (never white text)
            $rngCheck.Interior.Color = 13561798
            $wsDT.Cells.Item($checkDiffRow, 7).Font.Color = 24832
            $pdfStatus = "KHỚP (diff=0)"
        } else {
            # Soft red/pink fill + dark red text
            $rngCheck.Interior.Color = 13421823
            $wsDT.Cells.Item($checkDiffRow, 7).Font.Color = 192
            $pdfStatus = "LỆCH (diff=$diffVal)"
        }
    } else {
        $pdfStatus = "Data Missing (no pdf_printed_total)"
    }

    Write-Output "=== VERIFIED VALUES ==="
    Write-Output ("Raw Area (Dien tich!C${rawTotalRow}): " + $wsDT.Cells.Item($rawTotalRow, 3).Value2)
    Write-Output ("PDF_CHECK (Dien tich!G${pdfCheckRow}): " + $pdfStatus)
    Write-Output ("Converted Area (Dien tich!F${finalConvRow}): " + $wsDT.Cells.Item($finalConvRow, 6).Value2)
    Write-Output ("TKCS E3: " + $wsBG.Cells.Item(3, 5).Value2)
    Write-Output ("TKBVTC E4: " + $wsBG.Cells.Item(4, 5).Value2)
    Write-Output ("TONG CONG E5: " + $wsBG.Cells.Item(5, 5).Value2)

    $wb.Save()
    $wb.Close($true)
    $wb = $null

    Copy-Item -LiteralPath $tempXlsx -Destination $OutputPath -Force
    Write-Output "SAVED_TO: $OutputPath"
}
catch {
    Write-Output ("ERROR_LINE: " + $_.InvocationInfo.ScriptLineNumber)
    Write-Output ("ERROR_CODE: " + $_.InvocationInfo.Line.Trim())
    throw
}
finally {
    if ($wb -ne $null) { try { $wb.Close($false) } catch {} }
    if ($excel -ne $null) { try { $excel.Quit() } catch {} }
    if (Test-Path -LiteralPath $tempXlsx) { Remove-Item -LiteralPath $tempXlsx -Force -ErrorAction SilentlyContinue }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

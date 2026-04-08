' =============================================================
' MODULE : FixedAssets.bas
' DESCRIPTION : Fixed asset register & depreciation calculator
' AUTHOR : El Mahdi Mohtam
' VERSION : 1.0
' DATE : 2025
' =============================================================
' ⚠️ SECURITY NOTE: Uses FICTITIOUS asset data only.
' =============================================================

Option Explicit

Const SHEET_ASSETS As String = "Immobilisations"
Const SHEET_DOTATIONS As String = "Dotations"

' -------------------------------------------------------
' Calculate annual depreciation for all assets (Linear)
' -------------------------------------------------------
Sub CalculateDepreciation()
    Dim wsAssets As Worksheet
    Dim wsDot As Worksheet
    Set wsAssets = ThisWorkbook.Sheets(SHEET_ASSETS)
    Set wsDot = ThisWorkbook.Sheets(SHEET_DOTATIONS)
    
    Dim lastRow As Long
    lastRow = wsAssets.Cells(wsAssets.Rows.Count, 1).End(xlUp).Row
    
    ' Clear previous dotations
    wsDot.Rows("2:" & wsDot.Rows.Count).ClearContents
    
    Dim resultRow As Long
    resultRow = 2
    
    Dim i As Long
    For i = 2 To lastRow
        Dim assetCode As String
        Dim assetName As String
        Dim acquisitionDate As Date
        Dim costValue As Double
        Dim usefulLife As Integer
        
        assetCode = wsAssets.Cells(i, 1).Value
        assetName = wsAssets.Cells(i, 2).Value
        
        If Not IsDate(wsAssets.Cells(i, 3).Value) Then GoTo NextAsset
        acquisitionDate = CDate(wsAssets.Cells(i, 3).Value)
        costValue = wsAssets.Cells(i, 4).Value
        usefulLife = wsAssets.Cells(i, 5).Value
        
        If usefulLife <= 0 Or costValue <= 0 Then GoTo NextAsset
        
        ' Linear depreciation rate
        Dim rate As Double
        rate = 1 / usefulLife
        
        ' Annual depreciation amount
        Dim annualDep As Double
        annualDep = costValue * rate
        
        ' Net book value
        Dim age As Integer
        age = Year(Date) - Year(acquisitionDate)
        
        Dim accumulatedDep As Double
        accumulatedDep = Application.Min(age * annualDep, costValue)
        
        Dim netBookValue As Double
        netBookValue = costValue - accumulatedDep
        
        ' Write to dotations sheet
        wsDot.Cells(resultRow, 1).Value = assetCode
        wsDot.Cells(resultRow, 2).Value = assetName
        wsDot.Cells(resultRow, 3).Value = acquisitionDate
        wsDot.Cells(resultRow, 4).Value = costValue
        wsDot.Cells(resultRow, 5).Value = Format(rate, "0.00%")
        wsDot.Cells(resultRow, 6).Value = annualDep
        wsDot.Cells(resultRow, 7).Value = accumulatedDep
        wsDot.Cells(resultRow, 8).Value = netBookValue
        
        ' Color-code by status
        If netBookValue <= 0 Then
            wsDot.Rows(resultRow).Interior.Color = RGB(255, 230, 230) ' Fully depreciated
        ElseIf age >= usefulLife - 1 Then
            wsDot.Rows(resultRow).Interior.Color = RGB(255, 255, 200) ' Near end of life
        End If
        
        resultRow = resultRow + 1
NextAsset:
    Next i
    
    ' Format columns
    wsDot.Columns("C").NumberFormat = "DD/MM/YYYY"
    wsDot.Columns("D:H").NumberFormat = "#,##0.00 MAD"
    wsDot.Columns("A:H").AutoFit
    
    MsgBox "✅ Dotations calculées pour " & (resultRow - 2) & " immobilisations.", _
           vbInformation, "Immobilisations"
End Sub

' -------------------------------------------------------
' Generate asset summary report
' -------------------------------------------------------
Sub GenerateAssetReport()
    Dim wsDot As Worksheet
    Set wsDot = ThisWorkbook.Sheets(SHEET_DOTATIONS)
    
    Dim lastRow As Long
    lastRow = wsDot.Cells(wsDot.Rows.Count, 1).End(xlUp).Row
    
    Dim totalCost As Double
    Dim totalAccDep As Double
    Dim totalNBV As Double
    Dim totalAnnualDep As Double
    
    Dim i As Long
    For i = 2 To lastRow
        totalCost = totalCost + wsDot.Cells(i, 4).Value
        totalAnnualDep = totalAnnualDep + wsDot.Cells(i, 6).Value
        totalAccDep = totalAccDep + wsDot.Cells(i, 7).Value
        totalNBV = totalNBV + wsDot.Cells(i, 8).Value
    Next i
    
    ' Add totals row
    Dim totRow As Long
    totRow = lastRow + 2
    wsDot.Cells(totRow, 1).Value = "TOTAL"
    wsDot.Cells(totRow, 1).Font.Bold = True
    wsDot.Cells(totRow, 4).Value = totalCost
    wsDot.Cells(totRow, 6).Value = totalAnnualDep
    wsDot.Cells(totRow, 7).Value = totalAccDep
    wsDot.Cells(totRow, 8).Value = totalNBV
    wsDot.Rows(totRow).Font.Bold = True
    wsDot.Rows(totRow).Interior.Color = RGB(26, 60, 90)
    wsDot.Rows(totRow).Font.Color = RGB(255, 255, 255)
    
    MsgBox "📊 Rapport Immobilisations" & vbCrLf & vbCrLf & _
           "Coût brut total : " & Format(totalCost, "#,##0.00") & " MAD" & vbCrLf & _
           "Dotations annuelles : " & Format(totalAnnualDep, "#,##0.00") & " MAD" & vbCrLf & _
           "Amortissements cumulés : " & Format(totalAccDep, "#,##0.00") & " MAD" & vbCrLf & _
           "Valeur nette comptable : " & Format(totalNBV, "#,##0.00") & " MAD", _
           vbInformation, "Rapport Immobilisations"
End Sub

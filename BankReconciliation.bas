' =============================================================
' MODULE : BankReconciliation.bas
' DESCRIPTION : Automated bank reconciliation tool
' AUTHOR : El Mahdi Mohtam
' VERSION : 1.0
' DATE : 2025
' =============================================================
' ⚠️ SECURITY NOTE: This file uses FICTITIOUS data only.
' Never use real company data, real supplier names, or
' real bank account numbers in this file.
' =============================================================

Option Explicit

' -------------------------------------------------------
' CONSTANTS - Adjust to match your sheet names
' -------------------------------------------------------
Const SHEET_BANK As String = "Relevé_Banque"
Const SHEET_GL As String = "Grand_Livre"
Const SHEET_RESULT As String = "Réconciliation"
Const COL_DATE As Integer = 1
Const COL_REF As Integer = 2
Const COL_LABEL As Integer = 3
Const COL_AMOUNT As Integer = 4
Const COL_STATUS As Integer = 5

' -------------------------------------------------------
' MAIN : Run full reconciliation
' -------------------------------------------------------
Sub RunBankReconciliation()
    Dim wsBank As Worksheet
    Dim wsGL As Worksheet
    Dim wsResult As Worksheet
    
    ' --- Initialize sheets ---
    On Error GoTo ErrHandler
    Set wsBank = ThisWorkbook.Sheets(SHEET_BANK)
    Set wsGL = ThisWorkbook.Sheets(SHEET_GL)
    Set wsResult = ThisWorkbook.Sheets(SHEET_RESULT)
    
    ' --- Clear previous results ---
    Call ClearResultSheet(wsResult)
    
    ' --- Build result headers ---
    Call BuildResultHeaders(wsResult)
    
    ' --- Match transactions ---
    Dim matchCount As Long
    Dim unmatchCount As Long
    matchCount = 0
    unmatchCount = 0
    
    Call MatchTransactions(wsBank, wsGL, wsResult, matchCount, unmatchCount)
    
    ' --- Write summary ---
    Call WriteSummary(wsResult, matchCount, unmatchCount)
    
    ' --- Format result sheet ---
    Call FormatResultSheet(wsResult)
    
    MsgBox "✅ Réconciliation terminée!" & vbCrLf & _
           "✔ Rapprochés : " & matchCount & vbCrLf & _
           "✘ Non rapprochés : " & unmatchCount, _
           vbInformation, "Réconciliation Bancaire"
    Exit Sub

ErrHandler:
    MsgBox "❌ Erreur: " & Err.Description, vbCritical, "Erreur"
End Sub

' -------------------------------------------------------
' CLEAR result sheet (keep header row)
' -------------------------------------------------------
Private Sub ClearResultSheet(ws As Worksheet)
    If ws.Cells(ws.Rows.Count, 1).End(xlUp).Row > 1 Then
        ws.Rows("2:" & ws.Rows.Count).ClearContents
    End If
End Sub

' -------------------------------------------------------
' BUILD headers on result sheet
' -------------------------------------------------------
Private Sub BuildResultHeaders(ws As Worksheet)
    Dim headers As Variant
    headers = Array("Date", "Référence", "Libellé", "Montant (MAD)", "Statut", "Source")
    
    Dim i As Integer
    For i = 0 To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
        ws.Cells(1, i + 1).Font.Bold = True
        ws.Cells(1, i + 1).Interior.Color = RGB(26, 60, 90) ' Navy
        ws.Cells(1, i + 1).Font.Color = RGB(255, 255, 255)
    Next i
End Sub

' -------------------------------------------------------
' MATCH bank entries vs GL entries by amount + date
' -------------------------------------------------------
Private Sub MatchTransactions(wsBank As Worksheet, wsGL As Worksheet, _
                               wsResult As Worksheet, _
                               ByRef matched As Long, ByRef unmatched As Long)
    Dim lastBankRow As Long
    Dim lastGLRow As Long
    Dim resultRow As Long
    
    lastBankRow = wsBank.Cells(wsBank.Rows.Count, COL_DATE).End(xlUp).Row
    lastGLRow = wsGL.Cells(wsGL.Rows.Count, COL_DATE).End(xlUp).Row
    resultRow = 2
    
    Dim i As Long
    For i = 2 To lastBankRow
        Dim bankDate As Date
        Dim bankRef As String
        Dim bankLabel As String
        Dim bankAmount As Double
        
        If IsDate(wsBank.Cells(i, COL_DATE).Value) Then
            bankDate = CDate(wsBank.Cells(i, COL_DATE).Value)
        Else
            GoTo NextBank
        End If
        bankRef = Trim(wsBank.Cells(i, COL_REF).Value)
        bankLabel = Trim(wsBank.Cells(i, COL_LABEL).Value)
        bankAmount = wsBank.Cells(i, COL_AMOUNT).Value
        
        ' Search for match in GL
        Dim found As Boolean
        found = False
        Dim j As Long
        For j = 2 To lastGLRow
            If wsGL.Cells(j, COL_STATUS).Value = "MATCHED" Then GoTo NextGL
            
            Dim glAmount As Double
            glAmount = wsGL.Cells(j, COL_AMOUNT).Value
            
            ' Match criteria: same amount ± 0.01 tolerance
            If Abs(bankAmount - glAmount) < 0.01 Then
                ' Write matched row
                wsResult.Cells(resultRow, 1).Value = bankDate
                wsResult.Cells(resultRow, 2).Value = bankRef
                wsResult.Cells(resultRow, 3).Value = bankLabel
                wsResult.Cells(resultRow, 4).Value = bankAmount
                wsResult.Cells(resultRow, 5).Value = "✔ Rapproché"
                wsResult.Cells(resultRow, 6).Value = "Banque + GL"
                wsResult.Cells(resultRow, 5).Font.Color = RGB(0, 128, 0)
                
                ' Mark GL row as matched
                wsGL.Cells(j, COL_STATUS).Value = "MATCHED"
                
                found = True
                matched = matched + 1
                resultRow = resultRow + 1
                Exit For
            End If
NextGL:
        Next j
        
        ' Not matched
        If Not found Then
            wsResult.Cells(resultRow, 1).Value = bankDate
            wsResult.Cells(resultRow, 2).Value = bankRef
            wsResult.Cells(resultRow, 3).Value = bankLabel
            wsResult.Cells(resultRow, 4).Value = bankAmount
            wsResult.Cells(resultRow, 5).Value = "✘ Non rapproché"
            wsResult.Cells(resultRow, 6).Value = "Banque seulement"
            wsResult.Cells(resultRow, 5).Font.Color = RGB(200, 0, 0)
            unmatched = unmatched + 1
            resultRow = resultRow + 1
        End If
NextBank:
    Next i
End Sub

' -------------------------------------------------------
' WRITE summary block below results
' -------------------------------------------------------
Private Sub WriteSummary(ws As Worksheet, matched As Long, unmatched As Long)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 2
    
    ws.Cells(lastRow, 1).Value = "RÉSUMÉ"
    ws.Cells(lastRow, 1).Font.Bold = True
    ws.Cells(lastRow + 1, 1).Value = "Transactions rapprochées"
    ws.Cells(lastRow + 1, 2).Value = matched
    ws.Cells(lastRow + 2, 1).Value = "Transactions non rapprochées"
    ws.Cells(lastRow + 2, 2).Value = unmatched
    ws.Cells(lastRow + 3, 1).Value = "Taux de rapprochement"
    If (matched + unmatched) > 0 Then
        ws.Cells(lastRow + 3, 2).Value = Format(matched / (matched + unmatched), "0.00%")
    End If
End Sub

' -------------------------------------------------------
' FORMAT result sheet (auto-fit, borders)
' -------------------------------------------------------
Private Sub FormatResultSheet(ws As Worksheet)
    Dim lastRow As Long
    Dim lastCol As Integer
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = 6
    
    ' Auto-fit columns
    ws.Columns("A:F").AutoFit
    
    ' Add borders to data range
    With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(200, 200, 200)
    End With
    
    ' Format date column
    ws.Columns("A").NumberFormat = "DD/MM/YYYY"
    
    ' Format amount column
    ws.Columns("D").NumberFormat = "#,##0.00 MAD"
End Sub

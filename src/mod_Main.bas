Attribute VB_Name = "mod_Main"
Option Explicit

Public Sub StreamAndCalculateRisk()
    Dim FSO As Object, TextStream As Object, DictRisk As Object
    Dim FilePath As String, LineData As String
    Dim RecordArray() As String
    Dim RowCount As Long
    Dim AccountType As String
    Dim TransactionAmount As Double
    Dim RiskWeightedAmount As Double
    Dim RunOffRate As Double
    
    Set DictRisk = CreateObject("Scripting.Dictionary")
    DictRisk.CompareMode = 1 '
    
    FilePath = "C:\Users\macie\Desktop\Github\Core-Banking-EOD-Pipeline\Data\Output\account_transactions.txt"
    Set FSO = CreateObject("Scripting.FileSystemObject")
    Set TextStream = FSO.OpenTextFile(FilePath, 1, False)
    
    RowCount = 0
    Do Until TextStream.AtEndOfStream
        LineData = TextStream.ReadLine
        
        If RowCount > 0 Then
            RecordArray = Split(LineData, ",")
            If UBound(RecordArray) >= 6 Then
                AccountType = Trim(RecordArray(5))
                TransactionAmount = Val(RecordArray(6))
                Select Case UCase(AccountType)
                    Case "CSH_WDL", "MER_PAY"  ' Cash Withdrawals and Merchant Payments
                        RunOffRate = 1#        ' 100% liquidity drain
                    Case "IBK_IN"              ' Interbank Inbound (Deposits)
                        RunOffRate = 0.05      ' Stable, 5% risk weighting
                    Case "IBK_OUT"             ' Interbank Outbound
                        RunOffRate = 0.8       ' 80% risk weighting
                    Case Else
                        RunOffRate = 0.5       ' Default catch-all
                End Select
                
                RiskWeightedAmount = TransactionAmount * RunOffRate
                If DictRisk.Exists(AccountType) Then
                    DictRisk(AccountType) = DictRisk(AccountType) + RiskWeightedAmount
                Else
                    DictRisk.Add AccountType, RiskWeightedAmount
                End If
                
            End If
        End If
        
        RowCount = RowCount + 1
    Loop
    
    TextStream.Close
    
    Dim ws As Worksheet
    Dim OutputArray() As Variant
    Dim i As Long
    
    Set ws = ThisWorkbook.Sheets.Add
    ws.Name = "LCR_Report_" & Format(Now, "hhmmss")
    
    ws.Cells(1, 1).Value = "End-of-Day Liquidity Risk Summary"
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(1, 1).Font.Bold = True
    
    ws.Cells(2, 1).Value = "Execution Date:"
    ws.Cells(2, 2).Value = Now
    ws.Cells(3, 1).Value = "Total Rows Processed:"
    ws.Cells(3, 2).Value = RowCount
    
    ws.Range("A2:A3").Font.Bold = True
    ws.Range("A1:D3").Interior.Color = RGB(242, 242, 242) ' Light gray background
    
    ws.Cells(5, 1).Value = "Transaction Code"
    ws.Cells(5, 2).Value = "Stressed Outflow Exposure"
    
    ReDim OutputArray(1 To DictRisk.Count, 1 To 2)
    i = 1
    Dim CurrentKey As Variant
    For Each CurrentKey In DictRisk.Keys
        OutputArray(i, 1) = CurrentKey
        OutputArray(i, 2) = DictRisk(CurrentKey)
        i = i + 1
    Next CurrentKey
    
    ws.Range("A6").Resize(DictRisk.Count, 2).Value = OutputArray
    With ws.Range("A5:B5")
        .Font.Bold = True
        .Interior.Color = RGB(41, 128, 185) ' Dark Corporate Blue
        .Font.Color = RGB(255, 255, 255) ' White text
    End With
    
    ws.Range("B6:B" & 5 + DictRisk.Count).NumberFormat = "_([$$-409]* #,##0.00_);_([$$-409]* (#,##0.00);_([$$-409]* ""-""??_);_(@_)"
    ws.Columns("A:B").AutoFit
    ActiveWindow.DisplayGridlines = False
    Dim Key As Variant
    Debug.Print "--- LIQUIDITY RISK AGGREGATION ---"
    For Each Key In DictRisk.Keys
        Debug.Print Key & ": $" & Format(DictRisk(Key), "#,##0.00")
    Next Key
    Set DictRisk = Nothing
    Set TextStream = Nothing
    Set FSO = Nothing
    
    MsgBox "Processed " & RowCount & " rows and aggregated risk profiles successfully.", vbInformation
End Sub


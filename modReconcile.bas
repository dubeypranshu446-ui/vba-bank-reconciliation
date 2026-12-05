Attribute VB_Name = "Module1"
Sub SetupSampleData()
    Dim wsL As Worksheet, wsB As Worksheet, wsR As Worksheet
    Set wsL = ThisWorkbook.Sheets("Internal_Ledger")
    Set wsB = ThisWorkbook.Sheets("Bank_Statement")
    Set wsR = ThisWorkbook.Sheets("Reconciliation_Report")
    
    wsL.Cells.Clear
    wsB.Cells.Clear
    wsR.Cells.Clear
    
    ' Populate Internal_Ledger
    Dim ledgerData As Variant
    ledgerData = Array( _
        Array("Transaction_ID", "Date", "Description", "Amount"), _
        Array("TXN1001", "2026-11-01", "AWS Cloud Services", 1450), _
        Array("TXN1002", "2026-11-02", "Client Invoice #402", 5200.5), _
        Array("TXN1003", "2026-11-03", "Office Supplies Co", 320.75), _
        Array("TXN1004", "2026-11-04", "Vendor Payment - Apex", 2800), _
        Array("TXN1005", "2026-11-05", "Stripe Payout", 4150), _
        Array("TXN1006", "2026-11-06", "Payroll Batch #11", 12500), _
        Array("TXN1007", "2026-11-07", "Travel Reimbursement", 640.25), _
        Array("TXN1008", "2026-11-08", "Software License - Jira", 890), _
        Array("TXN1009", "2026-11-09", "Client Invoice #408", 3750), _
        Array("TXN1010", "2026-11-10", "Utility Bill - Power", 410.5), _
        Array("TXN1011", "2026-11-11", "Marketing Ad Spend", 1950), _
        Array("TXN1012", "2026-11-12", "Equipment Lease", 1100), _
        Array("TXN1013", "2026-11-13", "Vendor Payment - Zenith", 4600), _
        Array("TXN1014", "2026-11-14", "Insurance Premium", 780), _
        Array("TXN1015", "2026-11-15", "Consulting Fee - Q4", 2250) _
    )
    
    Dim i As Long
    For i = 0 To UBound(ledgerData)
        wsL.Cells(i + 1, 1).Resize(1, 4).Value = ledgerData(i)
    Next i
    
    ' Populate Bank_Statement
    Dim bankData As Variant
    bankData = Array( _
        Array("Transaction_ID", "Date", "Description", "Amount"), _
        Array("TXN1001", "2026-11-01", "AWS Cloud Services", 1450), _
        Array("TXN1002", "2026-11-02", "Client Invoice #402", 5200.5), _
        Array("TXN1003", "2026-11-03", "Office Supplies Co", 320.75), _
        Array("TXN1004", "2026-11-04", "Vendor Payment - Apex", 2750), _
        Array("TXN1005", "2026-11-05", "Stripe Payout", 4150), _
        Array("TXN1006", "2026-11-06", "Payroll Batch #11", 12500), _
        Array("TXN1008", "2026-11-08", "Software License - Jira", 890), _
        Array("TXN1009", "2026-11-09", "Client Invoice #408", 3900), _
        Array("TXN1010", "2026-11-10", "Utility Bill - Power", 410.5), _
        Array("TXN1011", "2026-11-11", "Marketing Ad Spend", 1950), _
        Array("TXN1012", "2026-11-12", "Equipment Lease", 1100), _
        Array("TXN1013", "2026-11-13", "Vendor Payment - Zenith", 4550), _
        Array("TXN1014", "2026-11-14", "Insurance Premium", 780) _
    )
    
    For i = 0 To UBound(bankData)
        wsB.Cells(i + 1, 1).Resize(1, 4).Value = bankData(i)
    Next i
    
    ' Populate Report Labels
    wsR.Range("A1").Value = "Total Matches"
    wsR.Range("A2").Value = "Amount Mismatches"
    wsR.Range("A3").Value = "Missing in Bank"
    
    wsL.Columns("A:D").AutoFit
    wsB.Columns("A:D").AutoFit
    wsR.Columns("A:E").AutoFit
    
    MsgBox "Sample data populated cleanly!", vbInformation
End Sub
Sub RunReconciliation()
    Dim wsLedger As Worksheet, wsBank As Worksheet, wsReport As Worksheet
    Dim dictBank As Object
    Dim lastRowL As Long, lastRowB As Long, r As Long, reportRow As Long
    Dim txnID As String, amtL As Double, amtB As Double
    Dim matchCount As Long, mismatchCount As Long, missingCount As Long
    
    On Error GoTo ErrHandler
    
    ' Optimize performance
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    Set wsLedger = ThisWorkbook.Sheets("Internal_Ledger")
    Set wsBank = ThisWorkbook.Sheets("Bank_Statement")
    Set wsReport = ThisWorkbook.Sheets("Reconciliation_Report")
    Set dictBank = CreateObject("Scripting.Dictionary")
    
    ' 1. Load Bank Statement into Dictionary (Key: TxnID, Value: Amount)
    lastRowB = wsBank.Cells(wsBank.Rows.Count, "A").End(xlUp).Row
    For r = 2 To lastRowB
        txnID = Trim(CStr(wsBank.Cells(r, 1).Value))
        If Not dictBank.Exists(txnID) Then
            dictBank.Add txnID, CDbl(wsBank.Cells(r, 4).Value)
        End If
    Next r
    
    ' 2. Clear previous report & set headers
    wsReport.Range("A5:E1000").ClearContents
    wsReport.Range("A5:E5").Value = Array("Transaction ID", "Ledger Amount", "Bank Amount", "Variance", "Status")
    reportRow = 6
    
    ' 3. Reconcile Ledger against Bank Dictionary
    lastRowL = wsLedger.Cells(wsLedger.Rows.Count, "A").End(xlUp).Row
    For r = 2 To lastRowL
        txnID = Trim(CStr(wsLedger.Cells(r, 1).Value))
        amtL = CDbl(wsLedger.Cells(r, 4).Value)
        
        If dictBank.Exists(txnID) Then
            amtB = dictBank(txnID)
            If Abs(amtL - amtB) < 0.01 Then
                matchCount = matchCount + 1
            Else
                mismatchCount = mismatchCount + 1
                wsReport.Cells(reportRow, 1).Resize(1, 5).Value = Array(txnID, amtL, amtB, amtL - amtB, "Amount Mismatch")
                reportRow = reportRow + 1
            End If
            dictBank.Remove txnID ' Remove matched/checked item
        Else
            missingCount = missingCount + 1
            wsReport.Cells(reportRow, 1).Resize(1, 5).Value = Array(txnID, amtL, 0, amtL, "Missing in Bank")
            reportRow = reportRow + 1
        End If
    Next r
    
    ' 4. Write KPI Summary
    wsReport.Range("B1").Value = matchCount
    wsReport.Range("B2").Value = mismatchCount
    wsReport.Range("B3").Value = missingCount
    wsReport.Columns("A:E").AutoFit
    
    ' 5. Export Report to PDF
    wsReport.ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=ThisWorkbook.Path & "\Reconciliation_Report_" & Format(Now, "yyyymmdd_hhmm") & ".pdf"
        
    MsgBox "Reconciliation Complete! Matches: " & matchCount & " | Exceptions: " & (mismatchCount + missingCount), vbInformation

CleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
    Resume CleanExit
End Sub


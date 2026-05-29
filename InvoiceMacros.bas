Attribute VB_Name = "InvoiceMacros"
' ========================================================
' OCEAN FRESH FISH MARKET - Invoice Automation Macros
' ========================================================
' HOW TO IMPORT:
' 1. Open Fish_Billing_System_v3.xlsx and Save As .xlsm
' 2. Press Alt+F11 to open VBA Editor
' 3. File > Import File > Select this InvoiceMacros.bas
' 4. Close VBA Editor, save the workbook
' 5. Use the macros from Developer tab > Macros
' ========================================================

Sub SaveAndPrintInvoice()
    Application.ScreenUpdating = False
    
    Dim wsInv As Worksheet
    Dim wsSales As Worksheet
    Dim wsFish As Worksheet
    
    Set wsInv = ThisWorkbook.Sheets("Invoice")
    Set wsSales = ThisWorkbook.Sheets("Sales_Records")
    Set wsFish = ThisWorkbook.Sheets("Fish_Products")
    
    ' Validate - at least one item
    Dim hasItems As Boolean
    hasItems = False
    Dim i As Integer
    For i = 12 To 21
        If wsInv.Cells(i, 3).Value <> "" And wsInv.Cells(i, 4).Value <> "" Then
            hasItems = True
            Exit For
        End If
    Next i
    
    If Not hasItems Then
        MsgBox "Please add at least one fish item with quantity!", vbExclamation, "No Items"
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    If wsInv.Range("F7").Value = "" Then
        MsgBox "Please select a customer name!", vbExclamation, "No Customer"
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    ' Get invoice details
    Dim invNo As String
    Dim invDate As String
    Dim custName As String
    
    invNo = wsInv.Range("C7").Value
    invDate = Format(wsInv.Range("C8").Value, "YYYY-MM-DD")
    custName = wsInv.Range("F7").Value
    
    ' Find next empty row in Sales_Records
    Dim nextRow As Long
    nextRow = wsSales.Cells(wsSales.Rows.Count, 1).End(xlUp).Row + 1
    
    ' Loop through invoice items (rows 12-21)
    For i = 12 To 21
        Dim fishName As String
        Dim qty As Double
        Dim unitPrice As Double
        Dim total As Double
        
        fishName = wsInv.Cells(i, 3).Value
        qty = Val(wsInv.Cells(i, 4).Value)
        unitPrice = Val(wsInv.Cells(i, 5).Value)
        total = Val(wsInv.Cells(i, 6).Value)
        
        If fishName <> "" And qty > 0 Then
            ' Write to Sales_Records
            wsSales.Cells(nextRow, 1).Value = invNo
            wsSales.Cells(nextRow, 2).Value = invDate
            wsSales.Cells(nextRow, 3).Value = custName
            wsSales.Cells(nextRow, 4).Value = fishName
            wsSales.Cells(nextRow, 5).Value = qty
            wsSales.Cells(nextRow, 6).Value = total
            
            wsSales.Cells(nextRow, 6).NumberFormat = "#,##0.00"
            
            ' Format cells
            With wsSales.Range(wsSales.Cells(nextRow, 1), wsSales.Cells(nextRow, 6))
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = RGB(174, 214, 241)
                
                If (nextRow - 3) Mod 2 = 1 Then
                    .Interior.Color = RGB(235, 245, 251)
                Else
                    .Interior.Color = RGB(255, 255, 255)
                End If
            End With
            
            ' Update Fish_Products last updated (col D = Last Updated)
            Dim fishRow As Long
            On Error Resume Next
            fishRow = 0
            fishRow = Application.WorksheetFunction.Match(fishName, wsFish.Range("A:A"), 0)
            On Error GoTo 0
            If fishRow > 0 Then
                wsFish.Cells(fishRow, 4).Value = Format(Now(), "YYYY-MM-DD")
            End If
            
            nextRow = nextRow + 1
        End If
    Next i
    
    ' Print the invoice
    wsInv.PageSetup.PrintArea = "B1:F28"
    wsInv.PrintOut
    
    ' Clear form and increment
    Call ClearInvoiceForm
    Call IncrementInvoiceNumber
    
    Application.ScreenUpdating = True
    MsgBox "Invoice saved, printed, and cleared for next invoice!", vbInformation, "Success"
End Sub


Sub SaveInvoice()
    ' Save invoice WITHOUT printing
    Application.ScreenUpdating = False
    
    Dim wsInv As Worksheet
    Dim wsSales As Worksheet
    Dim wsFish As Worksheet
    
    Set wsInv = ThisWorkbook.Sheets("Invoice")
    Set wsSales = ThisWorkbook.Sheets("Sales_Records")
    Set wsFish = ThisWorkbook.Sheets("Fish_Products")
    
    Dim hasItems As Boolean
    hasItems = False
    Dim i As Integer
    For i = 12 To 21
        If wsInv.Cells(i, 3).Value <> "" And wsInv.Cells(i, 4).Value <> "" Then
            hasItems = True
            Exit For
        End If
    Next i
    
    If Not hasItems Then
        MsgBox "Add at least one fish item with quantity!", vbExclamation, "No Items"
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    If wsInv.Range("F7").Value = "" Then
        MsgBox "Please select a customer!", vbExclamation, "No Customer"
        Application.ScreenUpdating = True
        Exit Sub
    End If
    
    Dim invNo As String, invDate As String, custName As String
    invNo = wsInv.Range("C7").Value
    invDate = Format(wsInv.Range("C8").Value, "YYYY-MM-DD")
    custName = wsInv.Range("F7").Value
    
    Dim nextRow As Long
    nextRow = wsSales.Cells(wsSales.Rows.Count, 1).End(xlUp).Row + 1
    
    For i = 12 To 21
        Dim fn As String, q As Double, up As Double, t As Double
        fn = wsInv.Cells(i, 3).Value
        q = Val(wsInv.Cells(i, 4).Value)
        up = Val(wsInv.Cells(i, 5).Value)
        t = Val(wsInv.Cells(i, 6).Value)
        
        If fn <> "" And q > 0 Then
            wsSales.Cells(nextRow, 1).Value = invNo
            wsSales.Cells(nextRow, 2).Value = invDate
            wsSales.Cells(nextRow, 3).Value = custName
            wsSales.Cells(nextRow, 4).Value = fn
            wsSales.Cells(nextRow, 5).Value = q
            wsSales.Cells(nextRow, 6).Value = t
            
            wsSales.Cells(nextRow, 6).NumberFormat = "#,##0.00"
            
            ' Format cells
            With wsSales.Range(wsSales.Cells(nextRow, 1), wsSales.Cells(nextRow, 6))
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = RGB(174, 214, 241)
                
                If (nextRow - 3) Mod 2 = 1 Then
                    .Interior.Color = RGB(235, 245, 251)
                Else
                    .Interior.Color = RGB(255, 255, 255)
                End If
            End With
            
            Dim fr As Long
            On Error Resume Next
            fr = 0
            fr = Application.WorksheetFunction.Match(fn, wsFish.Range("A:A"), 0)
            On Error GoTo 0
            If fr > 0 Then
                wsFish.Cells(fr, 4).Value = Format(Now(), "YYYY-MM-DD")
            End If
            
            nextRow = nextRow + 1
        End If
    Next i
    
    Call ClearInvoiceForm
    Call IncrementInvoiceNumber
    
    Application.ScreenUpdating = True
    MsgBox "Invoice saved! Form cleared for next invoice.", vbInformation, "Saved"
End Sub


Sub PrintInvoiceOnly()
    Dim wsInv As Worksheet
    Set wsInv = ThisWorkbook.Sheets("Invoice")
    wsInv.PageSetup.PrintArea = "B1:F28"
    wsInv.PrintOut
End Sub


Sub ExportToPDF()
    Dim wsInv As Worksheet
    Set wsInv = ThisWorkbook.Sheets("Invoice")
    
    Dim pdfPath As String
    Dim invNo As String
    invNo = wsInv.Range("C7").Value
    pdfPath = ThisWorkbook.Path & "\" & invNo & "_Invoice.pdf"
    
    wsInv.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=pdfPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
    
    MsgBox "PDF saved: " & pdfPath, vbInformation, "PDF Exported"
End Sub


Sub ClearInvoiceForm()
    Dim wsInv As Worksheet
    Set wsInv = ThisWorkbook.Sheets("Invoice")
    
    wsInv.Range("F7").Value = ""
    
    Dim i As Integer
    For i = 12 To 21
        wsInv.Cells(i, 3).Value = ""
        wsInv.Cells(i, 4).Value = ""
        wsInv.Cells(i, 5).Value = ""
    Next i
End Sub


Sub IncrementInvoiceNumber()
    Dim wsInv As Worksheet
    Set wsInv = ThisWorkbook.Sheets("Invoice")
    
    Dim currentInv As String
    currentInv = wsInv.Range("C7").Value
    
    Dim numPart As Long
    numPart = Val(Mid(currentInv, 5))
    numPart = numPart + 1
    
    wsInv.Range("C7").Value = "INV-" & Format(numPart, "0000")
End Sub

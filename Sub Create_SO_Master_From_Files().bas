Sub Create_SO_Master_From_Files()

    Dim folderPath As String, fileName As String
    Dim wb As Workbook, wsMain As Worksheet
    Dim wsHead As Worksheet, wsLines As Worksheet
    Dim masterHead As Worksheet, masterLines As Worksheet
    Dim lastRow As Long, destRow As Long, i As Long
    Dim startSO As String, prefix As String, numPart As Long
    Dim recDate As String, shipDate As String
    Dim cust As String, soNumber As String, itemNum As String
    Dim foundCell As Range, lineSeq As Long
    
    '=========================
    ' Ask for folder containing files
    '=========================
    folderPath = InputBox("Enter the folder path containing Excel files (e.g., C:\Dynamics\DailyFiles):")
    If folderPath = "" Then Exit Sub
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    
    '=========================
    ' Ask for starting SO number
    '=========================
    startSO = InputBox("Enter START Sales Order Number (Example: ATCC-7400):")
    If startSO = "" Then Exit Sub
    
    ' Extract prefix and numeric part
    Dim j As Long
    For j = Len(startSO) To 1 Step -1
        If IsNumeric(Mid(startSO, j, 1)) Then
            numPart = CLng(Mid(startSO, j))
        Else
            prefix = Left(startSO, j)
            Exit For
        End If
    Next j
    
    '=========================
    ' Create master sheets in THIS workbook
    '=========================
    On Error Resume Next
    Application.DisplayAlerts = False
    Sheets("Master_Header").Delete
    Sheets("Master_Lines").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set masterHead = ThisWorkbook.Sheets.Add
    masterHead.Name = "Master_Header"
    masterHead.Range("A1:E1").Value = Array("SALESORDERNUMBER", "ORDERINGCUSTOMERACCOUNTNUMBER", _
                                        "CURRENCYCODE", "REQUESTEDRECEIPTDATE", "REQUESTEDSHIPPINGDATE")
    
    Set masterLines = ThisWorkbook.Sheets.Add
    masterLines.Name = "Master_Lines"
    masterLines.Range("A1:I1").Value = Array("SALESORDERNUMBER", "ITEMNUMBER", "ORDEREDSALESQUANTITY", _
        "SHIPPINGWAREHOUSEID", "SHIPPINGSITEID", "DELIVERYADDRESSLOCATIONID", _
        "LINECREATIONSEQUENCENUMBER", "INVENTORYRESERVATIONMETHOD", "INVENTORYLOTID")
    
    Dim masterHeadRow As Long: masterHeadRow = 2
    Dim masterLinesRow As Long: masterLinesRow = 2
    Dim lineSeqGlobal As Long: lineSeqGlobal = 2
    
    '=========================
    ' Get all Excel files in folder
    '=========================
    Dim fileList() As String, fileCount As Long
    fileCount = 0
    fileName = Dir(folderPath & "*.xls*")
    Do While fileName <> ""
        fileCount = fileCount + 1
        ReDim Preserve fileList(1 To fileCount)
        fileList(fileCount) = fileName
        fileName = Dir
    Loop
    
    ' Sort files alphabetically (assumes date in filename YYYY-MM-DD for chronological order)
    Dim x As Long, y As Long, temp As String
    For x = 1 To fileCount - 1
        For y = x + 1 To fileCount
            If fileList(x) > fileList(y) Then
                temp = fileList(x)
                fileList(x) = fileList(y)
                fileList(y) = temp
            End If
        Next y
    Next x
    
    '=========================
    ' Loop through each file
    '=========================
    Dim soCounter As Long
    soCounter = numPart ' continuous SO number counter
    
    For x = 1 To fileCount
        Set wb = Workbooks.Open(folderPath & fileList(x))
        
        ' Assume first sheet is main sheet
        Set wsMain = wb.Sheets(1)
        
        ' Prompt for dates per file
        recDate = InputBox("Enter Requested Receipt Date (MM/DD/YYYY) for file: " & fileList(x))
        
        '=========================
        ' Create temporary Header and Lines sheets
        '=========================
        On Error Resume Next
        Application.DisplayAlerts = False
        wb.Sheets("SO_Header").Delete
        wb.Sheets("SO_Lines").Delete
        Application.DisplayAlerts = True
        On Error GoTo 0
        
        Set wsHead = wb.Sheets.Add
        wsHead.Name = "SO_Header"
        wsHead.Range("A1:E1").Value = Array("SALESORDERNUMBER", "ORDERINGCUSTOMERACCOUNTNUMBER", _
                                            "CURRENCYCODE", "REQUESTEDRECEIPTDATE", "REQUESTEDSHIPPINGDATE")
                                            
                                            ' Check if column A has any data
If Application.WorksheetFunction.CountA(wsMain.Columns("A")) = 0 Then
    MsgBox "Column A is empty. Nothing to process.", vbExclamation
    Exit Sub
End If

' Find the last row with data safely
lastRow = wsMain.Cells(wsMain.Rows.Count, "A").End(xlUp).Row

' Make sure we skip header rows (row 1-2)
If lastRow < 3 Then
    MsgBox "No data found below header rows.", vbExclamation
    Exit Sub
End If

        
        ' Copy customer codes (unique)
        lastRow = wsMain.Cells(wsMain.Rows.Count, "A").End(xlUp).Row
        destRow = 2
        For i = 3 To lastRow
            cust = WorksheetFunction.Trim(Application.Clean(wsMain.Cells(i, "A").Value))
            If cust <> "" Then
                wsHead.Cells(destRow, "B").Value = cust
                destRow = destRow + 1
            End If
        Next i
        wsHead.Range("B:B").RemoveDuplicates Columns:=1, Header:=xlNo
        lastRow = wsHead.Cells(wsHead.Rows.Count, "B").End(xlUp).Row
        
        ' Fill SO numbers and dates
        For i = 2 To lastRow
            wsHead.Cells(i, 1).Value = prefix & soCounter
            wsHead.Cells(i, 3).Value = "EGP"
            wsHead.Cells(i, 4).NumberFormat = "@"
            wsHead.Cells(i, 5).NumberFormat = "@"
            wsHead.Cells(i, 4).Value = recDate
            wsHead.Cells(i, 5).Value = recDate
            soCounter = soCounter + 1
        Next i
        
        '=========================
        ' Copy to Master_Header
        '=========================
        wsHead.Range("A2:E" & lastRow).Copy
        masterHead.Cells(masterHeadRow, "A").PasteSpecial xlPasteValues
        masterHeadRow = masterHead.Cells(masterHead.Rows.Count, "A").End(xlUp).Row + 1
        
        '=========================
        ' Create Lines sheet
        '=========================
        Set wsLines = wb.Sheets.Add
        wsLines.Name = "SO_Lines"
        wsLines.Range("A1:I1").Value = Array("SALESORDERNUMBER", "ITEMNUMBER", "ORDEREDSALESQUANTITY", _
            "SHIPPINGWAREHOUSEID", "SHIPPINGSITEID", "DELIVERYADDRESSLOCATIONID", _
            "LINECREATIONSEQUENCENUMBER", "INVENTORYRESERVATIONMETHOD", "INVENTORYLOTID")
        
        destRow = 2
        Dim lineSeqLocal As Long
        lineSeqLocal = 2
        
        For i = 3 To wsMain.Cells(wsMain.Rows.Count, "A").End(xlUp).Row
            cust = WorksheetFunction.Trim(Application.Clean(wsMain.Cells(i, "A").Value))
            If cust <> "" Then
                Set foundCell = wsHead.Range("B2:B" & lastRow).Find(cust, LookIn:=xlValues, LookAt:=xlWhole)
                If Not foundCell Is Nothing Then
                    soNumber = wsHead.Cells(foundCell.Row, "A").Value
                Else
                    soNumber = "NOT FOUND"
                End If
                
                itemNum = "0" & WorksheetFunction.Trim(Application.Clean(wsMain.Cells(i, "E").Value))
                
                wsLines.Cells(destRow, "A").Value = soNumber
                wsLines.Cells(destRow, "B").NumberFormat = "@"
                wsLines.Cells(destRow, "B").Value = itemNum
                wsLines.Cells(destRow, "C").Value = wsMain.Cells(i, "G").Value
                wsLines.Cells(destRow, "D").Value = "HQ"
                wsLines.Cells(destRow, "E").Value = "Technology"
                wsLines.Cells(destRow, "F").Value = "HQ"
                wsLines.Cells(destRow, "G").Value = lineSeqGlobal
                wsLines.Cells(destRow, "H").Value = "Automatic"
                wsLines.Cells(destRow, "I").Value = ""
                
                destRow = destRow + 1
                lineSeqLocal = lineSeqLocal + 1
                lineSeqGlobal = lineSeqGlobal + 1
            End If
        Next i
        
        '=========================
        ' Copy Lines to Master_Lines
        '=========================
        wsLines.Range("A2:I" & destRow - 1).Copy
        masterLines.Cells(masterLinesRow, "A").PasteSpecial xlPasteValues
        masterLinesRow = masterLines.Cells(masterLines.Rows.Count, "A").End(xlUp).Row + 1
        
        wb.Close SaveChanges:=True
        
    Next x
    
    MsgBox "All files processed successfully! Master_Header and Master_Lines sheets are ready.", vbInformation

End Sub







Attribute VB_Name = "Module1"
Option Explicit

' Entry point: run this macro
Public Sub RunAllProcessing()
    Dim sourceWorkbook As Workbook, newWorkbook As Workbook
    Dim ws As Worksheet, newWs As Worksheet
    Dim sourceRange As Range
    Dim sourceFileName As Variant, saveFileName As Variant
    Dim alertState As Boolean, screenState As Boolean, eventsState As Boolean
    Dim calcState As XlCalculation
    
    On Error GoTo ErrHandler
    
    ' Preserve app state and optimize
    screenState = Application.ScreenUpdating
    alertState = Application.DisplayAlerts
    calcState = Application.Calculation
    eventsState = Application.EnableEvents
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    ' Pick source file
    sourceFileName = Application.GetOpenFilename( _
        FileFilter:="Excel Files (*.xls;*.xlsx;*.xlsm), *.xls;*.xlsx;*.xlsm", _
        Title:="Select source Excel file")
    If sourceFileName = False Then
        MsgBox "User cancelled file selection.", vbExclamation
        GoTo Cleanup
    End If
    
    ' Open source and create new workbook
    Set sourceWorkbook = Workbooks.Open(CStr(sourceFileName), ReadOnly:=True)
    Set newWorkbook = Workbooks.Add(xlWBATWorksheet)
    
    ' Copy values-only from every sheet
    For Each ws In sourceWorkbook.Worksheets
        Set newWs = Nothing
        On Error Resume Next
        Set newWs = newWorkbook.Sheets(ws.Name)
        On Error GoTo 0
        If newWs Is Nothing Then
            Set newWs = newWorkbook.Sheets.Add(After:=newWorkbook.Sheets(newWorkbook.Sheets.Count))
            On Error Resume Next
            newWs.Name = ws.Name
            On Error GoTo 0
        End If
        
        Set sourceRange = Nothing
        On Error Resume Next
        Set sourceRange = ws.UsedRange
        On Error GoTo 0
        If Not sourceRange Is Nothing Then
            If Application.WorksheetFunction.CountA(sourceRange) > 0 Then
                newWs.Range("A1").Resize(sourceRange.Rows.Count, sourceRange.Columns.Count).value = sourceRange.value
            End If
        End If
    Next ws
    
    ' Remove any empty default sheets
    For Each ws In newWorkbook.Worksheets
        If Application.WorksheetFunction.CountA(ws.UsedRange) = 0 Then
            If newWorkbook.Worksheets.Count > 1 Then
                ws.Delete
            End If
        End If
    Next ws
    
    ' Close source (no changes)
    sourceWorkbook.Close SaveChanges:=False
    Set sourceWorkbook = Nothing
    
    ' Process the new workbook
    DeleteCoverSheets newWorkbook
    CleanSheets newWorkbook
    ProcessTemperatureColumnsInWorkbook newWorkbook
    FillCateAndSubInWorkbook newWorkbook
    ' LAST ACTION: Add columns right after "Description"
    AddColumnsAfterDescriptionInWorkbook newWorkbook
    
    ' Save As dialog
    saveFileName = Application.GetSaveAsFilename( _
        InitialFileName:="Processed.xlsx", _
        FileFilter:="Excel Workbook (*.xlsx), *.xlsx;Excel Macro-Enabled Workbook (*.xlsm), *.xlsm;Excel 97-2003 Workbook (*.xls), *.xls", _
        Title:="Save processed workbook as")
    If saveFileName <> False Then
        Dim ext As String
        ext = LCase$(Mid$(CStr(saveFileName), InStrRev(CStr(saveFileName), ".") + 1))
        Select Case ext
            Case "xlsx": newWorkbook.SaveAs Filename:=CStr(saveFileName), FileFormat:=xlOpenXMLWorkbook
            Case "xlsm": newWorkbook.SaveAs Filename:=CStr(saveFileName), FileFormat:=xlOpenXMLWorkbookMacroEnabled
            Case "xls":  newWorkbook.SaveAs Filename:=CStr(saveFileName), FileFormat:=xlExcel8
            Case Else:   newWorkbook.SaveAs Filename:=CStr(saveFileName), FileFormat:=xlOpenXMLWorkbook
        End Select
        MsgBox "File saved successfully at: " & CStr(saveFileName), vbInformation
    Else
        MsgBox "User cancelled file save.", vbExclamation
    End If
    
    GoTo Cleanup
    
ErrHandler:
    MsgBox "Error: " & Err.Description, vbCritical
    
Cleanup:
    Application.DisplayAlerts = alertState
    Application.Calculation = calcState
    Application.EnableEvents = eventsState
    Application.ScreenUpdating = screenState
    Application.CutCopyMode = False
End Sub

Private Sub DeleteCoverSheets(ByVal wb As Workbook)
    Dim i As Long
    Application.DisplayAlerts = False
    For i = wb.Sheets.Count To 1 Step -1
        If InStr(1, wb.Sheets(i).Name, "cover", vbTextCompare) > 0 Then
            wb.Sheets(i).Delete
        End If
    Next i
    Application.DisplayAlerts = True
End Sub

Private Sub CleanSheets(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim locationCell As Range, designNoteCell As Range
    Dim keepRow As Boolean
    Dim locationCol As Long
    Dim r As Long, c As Long
    Dim cellText As String
    Dim lastCol As Long, colIdx As Long
    Dim cellVal As Variant
    Dim hasCate As Boolean, hasSub As Boolean, cateCol As Long
    Dim headerVal As String
    Dim lastRow As Long
    
    For Each ws In wb.Sheets
        If ws.Visible = xlSheetVisible And InStr(1, ws.Name, "cover", vbTextCompare) = 0 Then
            With ws
                ' Find "Location"
                Set locationCell = .Cells.Find(What:="Location", LookIn:=xlValues, LookAt:=xlPart, _
                                               SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
                locationCol = 0
                If Not locationCell Is Nothing Then
                    locationCol = locationCell.Column
                    ' Delete rows above "Location", keeping those with "Measure"/"Spec."
                    If locationCell.Row > 1 Then
                        For r = locationCell.Row - 1 To 1 Step -1
                            keepRow = False
                            For c = 1 To .Columns.Count
                                If Not IsEmpty(.Cells(r, c)) Then
                                    cellText = CStr(.Cells(r, c).value)
                                    If InStr(1, cellText, "Measure", vbTextCompare) > 0 Or _
                                       InStr(1, cellText, "Spec.", vbTextCompare) > 0 Then
                                        keepRow = True
                                        Exit For
                                    End If
                                End If
                            Next c
                            If Not keepRow Then .Rows(r).Delete
                        Next r
                    End If
                End If
                
                ' Delete from "Design Application Note" down
                Set designNoteCell = .Cells.Find(What:="Design Application Note", LookIn:=xlValues, LookAt:=xlPart, _
                                                 SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
                If Not designNoteCell Is Nothing Then
                    .Range(designNoteCell, .Cells(.Rows.Count, designNoteCell.Column)).EntireRow.Delete
                End If
                
                ' Delete rows with empty "Location" (except those with "Measure"/"Spec.")
                If locationCol > 0 And Not locationCell Is Nothing Then
                    lastRow = .Cells(.Rows.Count, locationCol).End(xlUp).Row
                    For r = lastRow To locationCell.Row + 1 Step -1
                        If Trim(CStr(.Cells(r, locationCol).value)) = "" Then
                            keepRow = False
                            For c = 1 To .Columns.Count
                                If Not IsEmpty(.Cells(r, c)) Then
                                    cellText = CStr(.Cells(r, c).value)
                                    If InStr(1, cellText, "Measure", vbTextCompare) > 0 Or _
                                       InStr(1, cellText, "Spec.", vbTextCompare) > 0 Then
                                        keepRow = True
                                        Exit For
                                    End If
                                End If
                            Next c
                            If Not keepRow Then .Rows(r).Delete
                        End If
                    Next r
                End If
                
                ' Rename "Location" in row 1 to "Reference Designator"
                lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column
                For colIdx = 1 To lastCol
                    If Not .Columns(colIdx).Hidden Then
                        cellVal = .Cells(1, colIdx).value
                        If VarType(cellVal) = vbString Then
                            If StrComp(Trim(CStr(cellVal)), "Location", vbTextCompare) = 0 Then
                                .Cells(1, colIdx).value = "Reference Designator"
                                Exit For
                            End If
                        End If
                    End If
                Next colIdx
                
                ' Ensure "Cate" and "Sub"
                hasCate = False: hasSub = False: cateCol = 0
                lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column
                For colIdx = 1 To lastCol
                    headerVal = Trim(CStr(.Cells(1, colIdx).value))
                    If StrComp(headerVal, "Cate", vbTextCompare) = 0 Then
                        hasCate = True: cateCol = colIdx
                    ElseIf StrComp(headerVal, "Sub", vbTextCompare) = 0 Then
                        hasSub = True
                    End If
                Next colIdx
                
                If hasCate And hasSub Then
                    ' nothing
                ElseIf Not hasCate And Not hasSub Then
                    .Columns(1).Insert Shift:=xlToRight
                    .Cells(1, 1).value = "Cate"
                    .Columns(2).Insert Shift:=xlToRight
                    .Cells(1, 2).value = "Sub"
                ElseIf Not hasCate And hasSub Then
                    .Columns(1).Insert Shift:=xlToRight
                    .Cells(1, 1).value = "Cate"
                ElseIf hasCate And Not hasSub Then
                    lastCol = .Cells(1, .Columns.Count).End(xlToLeft).Column
                    cateCol = 0
                    For colIdx = 1 To lastCol
                        headerVal = Trim(CStr(.Cells(1, colIdx).value))
                        If StrComp(headerVal, "Cate", vbTextCompare) = 0 Then
                            cateCol = colIdx: Exit For
                        End If
                    Next colIdx
                    If cateCol > 0 Then
                        .Columns(cateCol + 1).Insert Shift:=xlToRight
                        .Cells(1, cateCol + 1).value = "Sub"
                    End If
                End If
                
                .Cells.EntireColumn.AutoFit
            End With
        End If
    Next ws
End Sub

Private Sub ProcessTemperatureColumnsInWorkbook(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim headerRow As Long, descCol As Long
    Dim i As Long, j As Long
    Dim headerText As String, subheaderText As String
    Dim tempColumns As Collection
    Dim highestAvgCol As Long
    Dim highestAvg As Double
    Dim tempAvg As Double
    Dim lastRow As Long, lastCol As Long
    Dim colValues() As Double
    Dim valueCount As Long
    Dim searchTerms As Variant
    Dim foundMatch As Boolean
    Dim adjacentColHeader As String, adjacentColSubHeader As String
    Dim tempAlreadyAdjacent As Boolean
    
    searchTerms = Array("TC Temperature (?) (Highest)", _
                        "RMS(A) with cover at max.(O.P)?", _
                        "Temperature(?) (Highest)", _
                        "TC (?)", _
                        "Tj", _
                        "TC Temperature(?) (Highest)", _
                        "TC (35?)", _
                        "Coil Temperature (?)", _
                        "TC Temperature (?)", _
                        "TC Temperature (?)(max)", _
                        "PWB Temperature (?) (Highest)")
    
    For Each ws In wb.Worksheets
        On Error Resume Next
        
        Set tempColumns = New Collection
        highestAvgCol = 0
        highestAvg = -1
        tempAlreadyAdjacent = False
        headerRow = 0: descCol = 0
        
        ' Find Description header within first 20 rows and 100 columns
        For i = 1 To 20
            For j = 1 To 100
                If UCase$(Trim$(CStr(ws.Cells(i, j).value))) = "DESCRIPTION" Then
                    headerRow = i: descCol = j
                    Exit For
                End If
            Next j
            If headerRow > 0 Then Exit For
        Next i
        If descCol = 0 Then GoTo NextSheetPT
        
        ' Is temp column already next to Description?
        If descCol < ws.Columns.Count Then
            adjacentColHeader = Trim$(CStr(ws.Cells(headerRow, descCol + 1).value))
            If headerRow < ws.Rows.Count Then
                adjacentColSubHeader = Trim$(CStr(ws.Cells(headerRow + 1, descCol + 1).value))
            Else
                adjacentColSubHeader = ""
            End If
            
            For i = LBound(searchTerms) To UBound(searchTerms)
                If adjacentColHeader = searchTerms(i) Or adjacentColSubHeader = searchTerms(i) Or _
                   InStr(1, adjacentColHeader, searchTerms(i), vbTextCompare) > 0 Or _
                   InStr(1, adjacentColSubHeader, searchTerms(i), vbTextCompare) > 0 Then
                    tempAlreadyAdjacent = True: Exit For
                End If
            Next i
            
            If Not tempAlreadyAdjacent Then
                If InStr(1, adjacentColHeader, "Temperature", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColHeader, "Temp", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColHeader, "?", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColHeader, "°C", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColHeader, "TC", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColSubHeader, "Temperature", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColSubHeader, "Temp", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColSubHeader, "?", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColSubHeader, "°C", vbTextCompare) > 0 Or _
                   InStr(1, adjacentColSubHeader, "TC", vbTextCompare) > 0 Then
                    tempAlreadyAdjacent = True
                End If
            End If
        End If
        
        If tempAlreadyAdjacent Then GoTo NextSheetPT
        
        ' Boundaries
        lastRow = ws.Cells(ws.Rows.Count, descCol).End(xlUp).Row
        lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
        
        ' Find temperature columns by header/subheader match
        For j = 1 To lastCol
            headerText = Trim$(CStr(ws.Cells(headerRow, j).value))
            If headerRow < ws.Rows.Count Then
                subheaderText = Trim$(CStr(ws.Cells(headerRow + 1, j).value))
            Else
                subheaderText = ""
            End If
            
            foundMatch = False
            For i = LBound(searchTerms) To UBound(searchTerms)
                If headerText = searchTerms(i) Or subheaderText = searchTerms(i) Or _
                   InStr(1, headerText, searchTerms(i), vbTextCompare) > 0 Or _
                   InStr(1, subheaderText, searchTerms(i), vbTextCompare) > 0 Then
                    If InStr(1, headerText, "Spec.", vbTextCompare) = 0 And _
                       InStr(1, subheaderText, "Spec.", vbTextCompare) = 0 Then
                        On Error Resume Next
                        tempColumns.Add j, CStr(j)
                        On Error GoTo 0
                        foundMatch = True
                    End If
                    If foundMatch Then Exit For
                End If
            Next i
            
            If Not foundMatch Then
                If InStr(1, headerText, "Temperature", vbTextCompare) > 0 Or _
                   InStr(1, headerText, "Temp", vbTextCompare) > 0 Or _
                   InStr(1, headerText, "?", vbTextCompare) > 0 Or _
                   InStr(1, headerText, "°C", vbTextCompare) > 0 Or _
                   InStr(1, headerText, "TC", vbTextCompare) > 0 Or _
                   InStr(1, subheaderText, "Temperature", vbTextCompare) > 0 Or _
                   InStr(1, subheaderText, "Temp", vbTextCompare) > 0 Or _
                   InStr(1, subheaderText, "?", vbTextCompare) > 0 Or _
                   InStr(1, subheaderText, "°C", vbTextCompare) > 0 Or _
                   InStr(1, subheaderText, "TC", vbTextCompare) > 0 Then
                    If InStr(1, headerText, "Spec.", vbTextCompare) = 0 And _
                       InStr(1, subheaderText, "Spec.", vbTextCompare) = 0 Then
                        On Error Resume Next
                        tempColumns.Add j, CStr(j)
                        On Error GoTo 0
                    End If
                End If
            End If
        Next j
        
        If tempColumns.Count = 0 Then GoTo NextSheetPT
        
        ' Pick the temperature column with highest average
        For i = 1 To tempColumns.Count
            Dim colNum As Long
            Dim k As Long
            Dim avgArrSize As Long
            
            colNum = CLng(tempColumns(i))
            avgArrSize = CLng(Application.Max(1, lastRow - headerRow))
            ReDim colValues(1 To avgArrSize) As Double
            valueCount = 0
            
            For k = headerRow + 1 To lastRow
                If IsNumeric(ws.Cells(k, colNum).value) Then
                    valueCount = valueCount + 1
                    colValues(valueCount) = CDbl(ws.Cells(k, colNum).value)
                End If
            Next k
            
            If valueCount > 0 Then
                ReDim Preserve colValues(1 To valueCount)
                tempAvg = Application.WorksheetFunction.Average(colValues)
                If tempAvg > highestAvg Then
                    highestAvg = tempAvg
                    highestAvgCol = colNum
                End If
            End If
        Next i
        
        If highestAvgCol > 0 Then
            ws.Columns(highestAvgCol).Copy
            ws.Columns(descCol + 1).Insert Shift:=xlToRight
            ws.Columns(descCol + 1).PasteSpecial xlPasteAll
        End If
        
NextSheetPT:
    Next ws
    
    Application.CutCopyMode = False
    On Error GoTo 0
End Sub

Private Sub FillCateAndSubInWorkbook(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim pnValue As String
    Dim firstTwoChars As String
    Dim cateCol As Long
    Dim subCol As Long
    Dim pnCol As Long
    
    For Each ws In wb.Worksheets
        cateCol = FindColumnByHeader(ws, "Cate")
        subCol = FindColumnByHeader(ws, "Sub")
        pnCol = FindColumnByHeader(ws, "P/N")
        
        If cateCol > 0 And subCol > 0 And pnCol > 0 Then
            lastRow = ws.Cells(ws.Rows.Count, pnCol).End(xlUp).Row
            For i = 2 To lastRow
                pnValue = Trim$(CStr(ws.Cells(i, pnCol).value))
                If Len(pnValue) >= 2 Then
                    firstTwoChars = Left$(pnValue, 2)
                    
                    If IsCapacitorSheetName(ws.Name) Then
                        ws.Cells(i, cateCol).value = "4"
                        If IsInList(firstTwoChars, "08,0H") Then
                            ws.Cells(i, subCol).value = 1
                        ElseIf IsInList(firstTwoChars, "78,7H") Then
                            ws.Cells(i, subCol).value = 3
                        ElseIf IsInList(firstTwoChars, "11,1A") Then
                            ws.Cells(i, subCol).value = 8
                        ElseIf IsInList(firstTwoChars, "07,0G") Then
                            ws.Cells(i, subCol).value = 10
                        ElseIf IsInList(firstTwoChars, "10,1K,80,8K") Then
                            ws.Cells(i, subCol).value = 13
                        ElseIf IsInList(firstTwoChars, "09,0J,79,7J") Then
                            ws.Cells(i, subCol).value = 16
                        ElseIf IsInList(firstTwoChars, "12,1B") Then
                            ws.Cells(i, subCol).value = 20
                        End If
                        
                    ElseIf InStr(1, ws.Name, "PCB", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "9"
                        ws.Cells(i, subCol).value = 2
                        
                    ElseIf InStr(1, ws.Name, "IC", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "1"
                        If IsInList(firstTwoChars, "03,0C,73,7C") Then
                            ws.Cells(i, subCol).value = 1
                        ElseIf IsInList(firstTwoChars, "04,0D,05,0E,74,7D,75,7E") Then
                            ws.Cells(i, subCol).value = 3
                        ElseIf IsInList(firstTwoChars, "01,0A,71,7A") Then
                            ws.Cells(i, subCol).value = 4
                        ElseIf IsInList(firstTwoChars, "02,0B,72,7B,85,8E") Then
                            ws.Cells(i, subCol).value = 5
                        ElseIf IsInList(firstTwoChars, "02,0B,72,7B") Then
                            ws.Cells(i, subCol).value = 6
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Diode", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "2"
                        If IsInList(firstTwoChars, "06,0F,83,8C") Then
                            ws.Cells(i, subCol).value = 1
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Transistor", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "2"
                        If IsInList(firstTwoChars, "84,8D,0F") Then
                            ws.Cells(i, subCol).value = 4
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Semicouductor", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "2"
                        If IsInList(firstTwoChars, "03,0C,84,8D") Then
                            ws.Cells(i, subCol).value = 5
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Resistor", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "3"
                        If IsInList(firstTwoChars, "13,1C") Then
                            ws.Cells(i, subCol).value = 1
                        ElseIf IsInList(firstTwoChars, "14,1D,63,6C") Then
                            ws.Cells(i, subCol).value = 2
                        ElseIf IsInList(firstTwoChars, "64,6D,6W") Then
                            ws.Cells(i, subCol).value = 3
                        ElseIf IsInList(firstTwoChars, "17,1G") Then
                            ws.Cells(i, subCol).value = 7
                        ElseIf IsInList(firstTwoChars, "66,6F") Then
                            ws.Cells(i, subCol).value = 8
                        ElseIf IsInList(firstTwoChars, "67,6G") Then
                            ws.Cells(i, subCol).value = 9
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Transformer", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "5"
                        If IsInList(firstTwoChars, "19,1J,2E") Then
                            ws.Cells(i, subCol).value = 1
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Inductor", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "5"
                        If IsInList(firstTwoChars, "18,1H,19,1J,68,6H") Then
                            ws.Cells(i, subCol).value = 2
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Relay", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "7"
                        If IsInList(firstTwoChars, "22,2B") Then
                            ws.Cells(i, subCol).value = 1
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Connection", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "9"
                        If IsInList(firstTwoChars, "20,2K,21,2A") Then
                            ws.Cells(i, subCol).value = 1
                        ElseIf IsInList(firstTwoChars, "22,2B") Then
                            ws.Cells(i, subCol).value = 3
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Fuse", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "10"
                        If IsInList(firstTwoChars, "26,2F") Then
                            ws.Cells(i, subCol).value = 7
                        ElseIf IsInList(firstTwoChars, "24,2D,69,6J") Then
                            ws.Cells(i, subCol).value = 6
                        End If
                        
                    ElseIf InStr(1, ws.Name, "Other", vbTextCompare) > 0 Then
                        ws.Cells(i, cateCol).value = "11"
                        ws.Cells(i, subCol).value = 1
                    End If
                End If
            Next i
        End If
    Next ws
End Sub

Private Sub AddColumnsAfterDescriptionInWorkbook(ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim descCell As Range
    Dim descCol As Long
    Dim headers As Variant
    Dim i As Long
    Dim addHeaders As Boolean
    Dim hdr As String
    
    For Each ws In wb.Worksheets
        addHeaders = False
        headers = Empty
        
        If InStr(1, ws.Name, "Diode", vbTextCompare) > 0 Then
            headers = Array("Operating power", "Power rating", "Operating voltage", "Rated voltage", "Operating current", "Rated current")
            addHeaders = True
        ElseIf InStr(1, ws.Name, "Transistor", vbTextCompare) > 0 Then
            headers = Array("Operating power", "Power rating", "Operating voltage", "Rated voltage")
            addHeaders = True
        ElseIf InStr(1, ws.Name, "Resistor", vbTextCompare) > 0 Then
            headers = Array("Resistance", "Operating power", "Power rating")
            addHeaders = True
        ElseIf IsCapacitorSheetName(ws.Name) Then
            headers = Array("Capacitance", "Applied DC voltage", "Rated voltage")
            addHeaders = True
        ElseIf IsRelaySheetName(ws.Name) Then
            headers = Array("Operating current", "Rated current")
            addHeaders = True
        End If
        
        If addHeaders Then
            If ws.ProtectContents Then
                Debug.Print "Skipped protected sheet: " & ws.Name
            Else
                Set descCell = Nothing
                Set descCell = ws.Rows(1).Find(What:="Description", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
                If Not descCell Is Nothing Then
                    descCol = descCell.Column
                    ' Insert new columns immediately to the right of "Description"
                    For i = LBound(headers) To UBound(headers)
                        hdr = Trim$(CStr(headers(i)))
                        If hdr <> "" Then
                            ws.Columns(descCol + 1).Insert Shift:=xlToRight
                            ws.Cells(1, descCol + 1).value = hdr
                            descCol = descCol + 1 ' Move insertion point right for next header
                        End If
                    Next i
                Else
                    Debug.Print "Header 'Description' not found in first row of sheet: " & ws.Name
                End If
            End If
        End If
    Next ws
End Sub

' Utilities

Private Function IsInList(ByVal value As String, ByVal list As String) As Boolean
    Dim arr As Variant
    Dim i As Long
    arr = Split(list, ",")
    For i = LBound(arr) To UBound(arr)
        If Trim$(arr(i)) = value Then
            IsInList = True
            Exit Function
        End If
    Next i
    IsInList = False
End Function

Private Function FindColumnByHeader(ByVal ws As Worksheet, ByVal headerName As String) As Long
    Dim lastCol As Long
    Dim i As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, i).value)), headerName, vbTextCompare) = 0 Then
            FindColumnByHeader = i
            Exit Function
        End If
    Next i
    FindColumnByHeader = 0
End Function

' Capacitor name handling (Cap, OS;EL-cap, Film-cap, Ceramic-cap, Capacitor, etc.)
Private Function IsCapacitorSheetName(ByVal sheetName As String) As Boolean
    Dim s As String
    s = LCase$(sheetName)
    
    ' Direct "capacitor"
    If InStr(1, s, "capacitor", vbTextCompare) > 0 Then
        IsCapacitorSheetName = True
        Exit Function
    End If
    
    ' Token "cap" (surrounded by non-alphanumerics or string edges)
    If ContainsToken(s, "cap") Then
        IsCapacitorSheetName = True
        Exit Function
    End If
    
    ' Film/ceramic variants
    If ContainsToken(s, "film-cap") Or (InStr(1, s, "film", vbTextCompare) > 0 And ContainsToken(s, "cap")) Then
        IsCapacitorSheetName = True
        Exit Function
    End If
    If ContainsToken(s, "ceramic-cap") Or (InStr(1, s, "ceramic", vbTextCompare) > 0 And ContainsToken(s, "cap")) Then
        IsCapacitorSheetName = True
        Exit Function
    End If
    
    ' Electrolytic variants: "el-cap", "elcap" and forms like "OS;EL-cap"
    If ContainsToken(s, "el-cap") Or ContainsToken(s, "elcap") Then
        IsCapacitorSheetName = True
        Exit Function
    End If
    If InStr(1, s, "el", vbTextCompare) > 0 And ContainsToken(s, "cap") Then
        IsCapacitorSheetName = True
        Exit Function
    End If
End Function

Private Function ContainsToken(ByVal s As String, ByVal token As String) As Boolean
    Dim pos As Long, tLen As Long
    Dim beforeChar As String, afterChar As String
    tLen = Len(token)
    pos = InStr(1, s, token, vbTextCompare)
    Do While pos > 0
        ' Avoid IIf to prevent evaluating invalid Mid arguments
        If pos = 1 Then
            beforeChar = ""
        Else
            beforeChar = Mid$(s, pos - 1, 1)
        End If
        
        If pos + tLen > Len(s) Then
            afterChar = ""
        Else
            afterChar = Mid$(s, pos + tLen, 1)
        End If
        
        If (beforeChar = "" Or Not IsLetterOrDigit(beforeChar)) And _
           (afterChar = "" Or Not IsLetterOrDigit(afterChar)) Then
            ContainsToken = True
            Exit Function
        End If
        pos = InStr(pos + 1, s, token, vbTextCompare)
    Loop
End Function

Private Function IsLetterOrDigit(ByVal ch As String) As Boolean
    Dim code As Integer
    If Len(ch) = 0 Then
        IsLetterOrDigit = False
        Exit Function
    End If
    code = Asc(LCase$(Left$(ch, 1)))
    IsLetterOrDigit = (code >= Asc("a") And code <= Asc("z")) Or (code >= Asc("0") And code <= Asc("9"))
End Function

' Helper aliases for new sheet detections
Private Function IsCapSheetName(ByVal sheetName As String) As Boolean
    IsCapSheetName = IsCapacitorSheetName(sheetName)
End Function

Private Function IsRelaySheetName(ByVal sheetName As String) As Boolean
    Dim s As String
    s = LCase$(sheetName)
    IsRelaySheetName = (InStr(1, s, "relay", vbTextCompare) > 0)
End Function




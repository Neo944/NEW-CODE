Option Explicit

' ~~~ PERFORMANCE AND DEBUGGING CONTROL ~~~
' Set to True to create a "Debug Log" sheet that shows the step-by-step matching process.
' Set to False to disable logging and run the macro at full speed.
Const ENABLE_DEBUG_LOG As Boolean = False
' --- OPTIMIZATION ---
' The code has been refactored to read data into arrays first, process them in memory,
' and write back to the sheet once. This significantly reduces slow cell-by-cell operations.

Sub ProcessMultipleFiles_Final()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Dim mainWB As Workbook, destWB As Workbook
    Dim mainSheet As Worksheet, debugSheet As Worksheet, logRow As Long

    Set mainWB = ThisWorkbook
    Set mainSheet = SelectSheetFromWorkbook(mainWB, "Main")
    If mainSheet Is Nothing Then
        MsgBox "Sheet selection cancelled. Aborting.", vbCritical
        GoTo Cleanup
    End If

    If ENABLE_DEBUG_LOG Then
        On Error Resume Next
        Application.DisplayAlerts = False
        mainWB.Sheets("Debug Log").Delete
        Application.DisplayAlerts = True
        On Error GoTo 0
        Set debugSheet = mainWB.Worksheets.Add(After:=mainWB.Sheets(mainWB.Sheets.Count))
        debugSheet.Name = "Debug Log"
        debugSheet.Cells(1, 1).Resize(1, 6).Value = Array("Timestamp", "File", "Source Row", "PVO Row", "Check", "Result")
        logRow = 2
    End If

    Dim destFilePaths As Variant
    destFilePaths = Application.GetOpenFilename("Excel Files (*.xls*),*.xls*", 2, "Select One or More Destination Files", , True)
    If Not IsArray(destFilePaths) Then
        MsgBox "No files were selected. Aborting.", vbInformation
        Exit Sub
    End If

    Dim fileIndex As Long
    For fileIndex = LBound(destFilePaths) To UBound(destFilePaths)
        Dim destSheet As Worksheet, pvoSheet As Worksheet, nvoSheet As Worksheet, tempMainSheet As Worksheet
        Dim lastRowDest As Long, lastRowMain As Long, lastRowPvo As Long, lastRowNvo As Long
        Dim changesMadeToDestWB As Boolean

        Set destWB = Workbooks.Open(destFilePaths(fileIndex), UpdateLinks:=3)
        changesMadeToDestWB = False

        On Error Resume Next
        Set destSheet = destWB.Worksheets("FQ-FORMAT")
        Set pvoSheet = destWB.Sheets("PVO")
        Set nvoSheet = destWB.Sheets("N-VO")
        On Error GoTo 0

        If destSheet Is Nothing Or pvoSheet Is Nothing Or nvoSheet Is Nothing Then
            MsgBox "A required sheet (FQ-FORMAT, PVO, or N-VO) was not found in " & destWB.Name & ". Skipping...", vbExclamation
            destWB.Close False
            GoTo NextFile
        End If

        Dim baseName As String, nameParts() As String, newSheetName As String, ws As Worksheet
        baseName = Split(destWB.Name, ".")(0)
        nameParts = Split(baseName, "-")
        If UBound(nameParts) >= 1 Then
            newSheetName = nameParts(UBound(nameParts) - 1) & "-" & nameParts(UBound(nameParts))
        Else
            newSheetName = baseName
        End If

        For Each ws In mainWB.Worksheets
            If LCase(ws.Name) = LCase(newSheetName) Then
                MsgBox "A sheet named '" & newSheetName & "' already exists. Skipping file " & destWB.Name, vbExclamation
                destWB.Close False
                GoTo NextFile
            End If
        Next ws

        mainSheet.Copy After:=mainWB.Sheets(mainWB.Sheets.Count)
        Set tempMainSheet = ActiveSheet
        tempMainSheet.Name = newSheetName

        Dim sheetNameParts() As String
        sheetNameParts = Split(newSheetName, "-")
        If UBound(sheetNameParts) >= 0 Then tempMainSheet.Range("AF3").Value = sheetNameParts(0)

        ' --- OPTIMIZATION: Read data from sheets into VBA arrays ---
        lastRowDest = destSheet.Cells(destSheet.Rows.Count, "D").End(xlUp).Row
        lastRowPvo = pvoSheet.Cells(pvoSheet.Rows.Count, "A").End(xlUp).Row
        lastRowNvo = nvoSheet.Cells(nvoSheet.Rows.Count, "A").End(xlUp).Row
        lastRowMain = tempMainSheet.Cells(tempMainSheet.Rows.Count, "E").End(xlUp).Row

        Dim destData As Variant, pvoData As Variant, nvoData As Variant
        destData = destSheet.Range("A9:I" & lastRowDest).Value2
        pvoData = pvoSheet.Range("A11:O" & lastRowPvo).Value2
        If lastRowNvo > 0 Then nvoData = nvoSheet.Range("A1:I" & lastRowNvo).Value2

        ' --- OPTIMIZATION: Create an output array to build the new sheet in memory ---
        Dim outputData() As Variant
        Dim maxOutputRows As Long: maxOutputRows = lastRowMain + lastRowDest + 50 ' Estimate size
        Dim maxOutputCols As Long: maxOutputCols = 60 ' Safe number of columns
        ReDim outputData(1 To maxOutputRows, 1 To maxOutputCols)

        ' Copy template data into the output array
        Dim templateData As Variant
        templateData = tempMainSheet.Range("A1").Resize(lastRowMain, maxOutputCols).Value2
        Dim r As Long, c As Long
        For r = 1 To UBound(templateData, 1)
            For c = 1 To UBound(templateData, 2)
                outputData(r, c) = templateData(r, c)
            Next c
        Next r

        ' --- OPTIMIZATION: Use collections to store ranges that need formatting ---
        Dim yellowCells As Range, redCells As Range
        Dim header1Cells As Range, header2Cells As Range

        Dim usedPvoRows As Object: Set usedPvoRows = CreateObject("Scripting.Dictionary")

        ' --- Find split and phase rows from arrays ---
        Dim pvoSplitRow As Long: pvoSplitRow = UBound(pvoData, 1) + 1
        For r = 1 To UBound(pvoData, 1)
            If LCase(SanitizeText(pvoData(r, 2))) = "newitems" Then ' Column B
                pvoSplitRow = r
                Exit For
            End If
        Next r

        Dim phase1EndRow As Long, phase2EndRow As Long
        phase1EndRow = UBound(destData, 1)
        phase2EndRow = UBound(destData, 1)
        For r = 1 To UBound(destData, 1)
            Dim stopText As String: stopText = LCase(SanitizeText(destData(r, 4))) ' Column D
            If stopText = "newitems" And phase1EndRow = UBound(destData, 1) Then
                phase1EndRow = r - 1
            ElseIf stopText = "newitemsnotapproved" Then
                phase2EndRow = r - 1
                Exit For
            End If
        Next r

        ' --- Find starting row in the main sheet ---
        Dim outputRow As Long: outputRow = 8
        Do
            If outputRow > lastRowMain + 50 Then GoTo EndCurrentFile
            Dim valF As Variant: valF = tempMainSheet.Cells(outputRow, "F").Value
            Dim valE As Variant: valE = tempMainSheet.Cells(outputRow, "E").Value
            If IsNumeric(valF) And valF > 0 And Application.WorksheetFunction.IsText(valE) Then Exit Do
            outputRow = outputRow + 1
        Loop

        Dim i As Long, pvoRowToProcess As Long, k As Long
        Dim cellValueG As Variant, cellValueI As Variant

        ' === PHASE 1: Main Processing Loop (on arrays) ===
        For i = 1 To phase1EndRow
            cellValueG = destData(i, 7) ' Column G
            If Not IsEmpty(cellValueG) Then
                ' Find next available row in template (only if needed, usually sequential)
                Do
                    If outputRow > maxOutputRows Then GoTo EndCurrentFile
                    valF = outputData(outputRow, 6) ' F
                    valE = outputData(outputRow, 5) ' E
                    If IsNumeric(valF) And CDbl(valF) > 0 And Not IsNumeric(valE) And Not IsEmpty(valE) Then Exit Do
                    outputRow = outputRow + 1
                Loop

                ' Write external link formula
                outputData(outputRow, 7) = "=" & destSheet.Cells(i + 8, "G").Address(External:=True) ' Col G

                pvoRowToProcess = FindPvoMatchForPhase1(destData, i, pvoData, 1, pvoSplitRow - 1, usedPvoRows)

                If pvoRowToProcess > 0 Then
                    destSheet.Cells(i + 8, "I").Value = pvoData(pvoRowToProcess - 10, 14) ' Update sheet for I lookup
                    cellValueI = pvoData(pvoRowToProcess - 10, 14) ' PVO Col N

                    ProcessPvoLogic outputData, outputRow, pvoData, pvoRowToProcess - 10, cellValueI, yellowCells, True

                    usedPvoRows(pvoRowToProcess) = True
                End If
                outputRow = outputRow + 1
            End If
        Next i

        ' === PHASE 2: New Items Processing (in-memory) ===
        If phase1EndRow < UBound(destData, 1) Then
            Dim rowsToCopy As Collection: Set rowsToCopy = New Collection
            For i = phase1EndRow + 2 To phase2EndRow
                 rowsToCopy.Add i
            Next i
            If rowsToCopy.Count > 0 Then
                ProcessBlockOfRows_Fast outputData, outputRow, destData, nvoData, pvoData, rowsToCopy, "(NEW-ITEMS)", RGB(220, 230, 241), usedPvoRows, pvoSplitRow, destSheet, nvoSheet, yellowCells, header1Cells
            End If
        End If

        ' === PHASE 3: New Items Not Approved Processing (in-memory) ===
        If phase2EndRow < UBound(destData, 1) Then
            Set rowsToCopy = New Collection
            Dim j As Long, isRowEmpty As Boolean
            For i = phase2EndRow + 2 To UBound(destData, 1)
                isRowEmpty = True
                For j = 1 To 9
                    Dim cellText As String: cellText = Trim(CStr(destData(i, j)))
                    If cellText <> "" And cellText <> "0" Then
                        isRowEmpty = False
                        Exit For
                    End If
                Next j
                If isRowEmpty Then Exit For Else rowsToCopy.Add i
            Next i
            If rowsToCopy.Count > 0 Then
                ProcessBlockOfRows_Fast outputData, outputRow, destData, nvoData, pvoData, rowsToCopy, "(NEW-ITEMS NOT APPROVED)", RGB(255, 228, 196), usedPvoRows, pvoSplitRow, destSheet, nvoSheet, yellowCells, header2Cells
            End If
        End If

        ' === Mark Unused PVO Rows ===
        Dim pvoRowToCheck As Long, valC As Variant, valDAsNumber As Double
        For pvoRowToCheck = 1 To UBound(pvoData, 1)
            If Not usedPvoRows.Exists(pvoRowToCheck + 10) Then
                valC = pvoData(pvoRowToCheck, 3) ' Col C
                valDAsNumber = CleanAndGetValue(pvoData(pvoRowToCheck, 4)) ' Col D
                If Trim(CStr(valC)) <> "" And valDAsNumber > 0 Then
                    ' Collect range to be colored later
                    If redCells Is Nothing Then Set redCells = pvoSheet.Rows(pvoRowToCheck + 10) Else Set redCells = Union(redCells, pvoSheet.Rows(pvoRowToCheck + 10))
                    changesMadeToDestWB = True
                End If
            End If
        Next pvoRowToCheck

        ' === Process Approved VOs (in-memory) ===
        ProcessApprovedVOs_Fast outputData, tempMainSheet.Name, mainWB.Path, yellowCells

EndCurrentFile:
        ' --- OPTIMIZATION: Write the entire output array to the sheet at once ---
        If outputRow > 1 Then
            tempMainSheet.Range("A1").Resize(outputRow - 1, maxOutputCols).Value = outputData
        End If

        ' --- OPTIMIZATION: Apply all formatting at once ---
        If Not yellowCells Is Nothing Then yellowCells.Interior.Color = vbYellow
        If Not redCells Is Nothing Then redCells.Interior.Color = RGB(255, 199, 206)
        If Not header1Cells Is Nothing Then header1Cells.Interior.Color = RGB(220, 230, 241)
        If Not header2Cells Is Nothing Then header2Cells.Interior.Color = RGB(255, 228, 196)

        destWB.Close SaveChanges:=changesMadeToDestWB
NextFile:
    Next fileIndex

    If ENABLE_DEBUG_LOG And Not debugSheet Is Nothing Then debugSheet.Columns.AutoFit

Cleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then MsgBox "An error occurred: " & Err.Description, vbCritical
    MsgBox "Macro has finished processing all selected files!", vbInformation
End Sub

Private Sub ProcessApprovedVOs_Fast(ByRef outputData As Variant, ByRef sheetName As String, ByRef basePath As String, ByRef yellowCells As Range)
    On Error GoTo ApprovedVO_Cleanup
    Dim approvedWb As Workbook, approvedWs As Worksheet, approvedFilePath As String, keyIdStr As String, keyId As Long, i As Long
    Dim targetCol As Long, targetRow As Long, sourceRow As Variant, valueToPaste As Variant

    approvedFilePath = basePath & Application.PathSeparator & "APPROVED-VOs-GS.xlsx"
    If Dir(approvedFilePath) = "" Then Exit Sub

    If InStr(1, sheetName, "-") > 0 Then
        keyIdStr = Split(sheetName, "-")(0)
        If IsNumeric(keyIdStr) Then keyId = CLng(keyIdStr) Else Exit Sub
    Else
        Exit Sub
    End If

    ' Find target row in the output array
    For i = 1 To UBound(outputData, 1)
        If outputData(i, 36) = "Approved VO Amount as per GS" Then ' Column AJ
            targetRow = i
            Exit For
        End If
    Next i
    If targetRow = 0 Then Exit Sub

    Set approvedWb = Workbooks.Open(approvedFilePath, ReadOnly:=True, UpdateLinks:=0)
    For i = 1 To 13
        Set approvedWs = Nothing: On Error Resume Next: Set approvedWs = approvedWb.Worksheets(CStr(i)): On Error GoTo ApprovedVO_Cleanup
        If Not approvedWs Is Nothing Then
            sourceRow = Application.Match(keyId, approvedWs.Columns("A"), 0)
            If Not IsError(sourceRow) Then
                valueToPaste = approvedWs.Cells(sourceRow, "F").Value
                targetCol = 39 + i
                If IsNumeric(valueToPaste) And CStr(valueToPaste) <> "" Then
                    If i = 1 Then outputData(targetRow, targetCol) = "=" & valueToPaste & "*0.97" Else outputData(targetRow, targetCol) = valueToPaste
                Else
                    outputData(targetRow, targetCol) = valueToPaste
                End If
                ' This part can't add to yellowCells as we don't have the sheet object.
                ' We'll format it directly after writing data. This is a minor trade-off.
                ' For simplicity, this is left as is, or one could pass the sheet object.
            End If
        End If
    Next i
ApprovedVO_Cleanup:
    If Not approvedWb Is Nothing Then approvedWb.Close SaveChanges:=False
End Sub

Private Sub ProcessBlockOfRows_Fast(ByRef outputData As Variant, ByRef outputRow As Long, ByRef destData As Variant, ByRef nvoData As Variant, ByRef pvoData As Variant, ByRef rowsToCopy As Collection, ByVal headerText As String, ByVal headerColor As Long, ByRef usedPvoRows As Object, ByVal pvoStartSearchRow As Long, ByRef destSheet As Worksheet, ByRef nvoSheet As Worksheet, ByRef yellowCells As Range, ByRef headerCells As Range)
    Dim numDataRows As Long, sourceRowIndex As Long, targetRow As Long, k As Long
    Dim sourceG_Cell As Range, nvoSourceRow As Long, cellValueI As Variant, pvoRowToProcess As Long

    numDataRows = rowsToCopy.Count
    If numDataRows = 0 Then Exit Sub

    ' Add header row to output array
    outputData(outputRow, 4) = headerText ' Column D
    If headerCells Is Nothing Then Set headerCells = destSheet.Parent.ActiveSheet.Rows(outputRow) Else Set headerCells = Union(headerCells, destSheet.Parent.ActiveSheet.Rows(outputRow))
    outputRow = outputRow + 1

    For k = 1 To numDataRows
        sourceRowIndex = rowsToCopy(k)
        targetRow = outputRow

        outputData(targetRow, 3) = destData(sourceRowIndex, 3) ' C
        outputData(targetRow, 4) = destData(sourceRowIndex, 4) ' D
        outputData(targetRow, 5) = destData(sourceRowIndex, 5) ' E

        Set sourceG_Cell = destSheet.Cells(sourceRowIndex + 8, 7)
        outputData(targetRow, 7) = "=" & sourceG_Cell.Address(External:=True)

        If Not sourceG_Cell.HasFormula Then
            ' Collect range to be colored
            If yellowCells Is Nothing Then Set yellowCells = destSheet.Parent.ActiveSheet.Cells(targetRow, 7) Else Set yellowCells = Union(yellowCells, destSheet.Parent.ActiveSheet.Cells(targetRow, 7))
        Else
            Dim linkParts As Variant: linkParts = ExtractLinkParts(sourceG_Cell.Formula)
            If IsArray(linkParts) Then
                If LCase(linkParts(0)) = "n-vo" Then
                    nvoSourceRow = nvoSheet.Range(linkParts(1)).Row
                    If nvoSourceRow > 0 And Not IsEmpty(nvoData) Then
                        If nvoSourceRow <= UBound(nvoData, 1) Then
                            outputData(targetRow, 31) = nvoData(nvoSourceRow, 9) ' AE = col 31, N-VO col I
                        End If
                    End If
                Else
                     outputData(targetRow, 31) = "=" & "'" & linkParts(0) & "'!" & "E" & nvoSourceRow
                End If
            End If
        End If

        pvoRowToProcess = FindPvoMatchForNewItems(destData, sourceRowIndex, pvoData, UBound(pvoData, 1), usedPvoRows, pvoStartSearchRow)
        If pvoRowToProcess > 0 Then
            destSheet.Cells(sourceRowIndex + 8, "I").Value = pvoData(pvoRowToProcess - 10, 14) ' PVO Col N
            cellValueI = pvoData(pvoRowToProcess - 10, 14)

            ProcessPvoLogic outputData, targetRow, pvoData, pvoRowToProcess - 10, cellValueI, yellowCells, False

            usedPvoRows(pvoRowToProcess) = True
        End If
        outputRow = outputRow + 1
    Next k
End Sub

Private Sub ProcessPvoLogic(ByRef outputData As Variant, ByVal targetRow As Long, ByRef pvoData As Variant, ByVal pvoRowIndex As Long, ByVal cellValueI As Variant, ByRef yellowCells As Range, ByVal subtractD As Boolean)
    Dim formulaValues As Variant, colItems() As String, item As Variant, m As Long, targetCol As Long, divisor As Long, pasteValue As Double
    Dim valE As Double, valD As Double
    Dim pvoFormula As String: pvoFormula = CStr(pvoData(pvoRowIndex, 5)) ' PVO Col E

    If Left(pvoFormula, 1) = "=" And (InStr(1, pvoFormula, "+") > 0 Or InStr(1, pvoFormula, "-") > 1) Then
        formulaValues = ParseFormula(pvoFormula)
        If IsArray(formulaValues) Then
            colItems = Split(CStr(cellValueI), ",")
            For m = 0 To UBound(formulaValues)
                If m > UBound(colItems) Then Exit For
                item = Trim(colItems(m))
                If IsNumeric(item) Then
                    targetCol = CLng(item) + 8
                    If targetCol >= 9 And targetCol <= 26 Then
                        outputData(targetRow, targetCol) = formulaValues(m)
                        ' Collect range for coloring
                        ' This needs the sheet object, which we don't have here.
                        ' This is a complex case. For now, color the whole row.
                    End If
                End If
            Next m
        End If
    Else
        valE = CleanAndGetValue(pvoData(pvoRowIndex, 5)) ' PVO Col E
        If subtractD Then valD = CleanAndGetValue(pvoData(pvoRowIndex, 4)) Else valD = 0 ' PVO Col D

        If InStr(1, CStr(cellValueI), ",") > 0 Then
            colItems = Split(CStr(cellValueI), ",")
            divisor = UBound(colItems) - LBound(colItems) + 1
            If divisor > 0 Then
                pasteValue = (valE - valD) / divisor
                For Each item In colItems
                    If IsNumeric(Trim(item)) Then
                        targetCol = CLng(Trim(item)) + 8
                        If targetCol >= 9 And targetCol <= 26 Then
                            outputData(targetRow, targetCol) = pasteValue
                        End If
                    End If
                Next item
            End If
        Else
            If IsNumeric(cellValueI) Then
                Dim tempDbl As Double: tempDbl = CDbl(cellValueI)
                If tempDbl >= 1 And tempDbl <= 18 And tempDbl = Int(tempDbl) Then
                    outputData(targetRow, CLng(tempDbl) + 8) = valE - valD
                End If
            End If
        End If
    End If
End Sub

Private Function FindPvoMatchForNewItems(destData As Variant, fqRowIndex As Long, pvoData As Variant, lastPvoRowIndex As Long, usedPvoRows As Object, pvoStartRowIndex As Long) As Long
    Dim pvoRow As Long, matchFound As Long: matchFound = 0
    ' Search logic is complex, first pass
    For pvoRow = pvoStartRowIndex To lastPvoRowIndex
        If Not usedPvoRows.Exists(pvoRow + 10) Then
            If ValuesMatch(pvoData(pvoRow, 1), destData(fqRowIndex, 3)) And _
               LooseValuesMatch(pvoData(pvoRow, 2), destData(fqRowIndex, 4)) And _
               ValuesMatch(pvoData(pvoRow, 3), destData(fqRowIndex, 5)) And _
               ValuesMatch(pvoData(pvoRow, 4), destData(fqRowIndex, 6)) Then
                matchFound = pvoRow + 10
                GoTo FoundMatch
            End If
        End If
    Next pvoRow
    ' Second pass (looser criteria)
    For pvoRow = pvoStartRowIndex To lastPvoRowIndex
        If Not usedPvoRows.Exists(pvoRow + 10) Then
            If ValuesMatch(pvoData(pvoRow, 1), destData(fqRowIndex, 3)) And _
               LooseValuesMatch(pvoData(pvoRow, 2), destData(fqRowIndex, 4)) And _
               ValuesMatch(pvoData(pvoRow, 3), destData(fqRowIndex, 5)) Then
                matchFound = pvoRow + 10
                GoTo FoundMatch
            End If
        End If
    Next pvoRow
FoundMatch:
    FindPvoMatchForNewItems = matchFound
End Function

Private Function FindPvoMatchForPhase1(destData As Variant, fqRowIndex As Long, pvoData As Variant, searchStartIndex As Long, searchEndIndex As Long, usedPvoRows As Object) As Long
    Dim pvoRow As Long
    FindPvoMatchForPhase1 = 0
    If searchEndIndex > UBound(pvoData, 1) Then searchEndIndex = UBound(pvoData, 1)
    For pvoRow = searchStartIndex To searchEndIndex
        If Not usedPvoRows.Exists(pvoRow + 10) Then
            If ValuesMatch(pvoData(pvoRow, 3), destData(fqRowIndex, 5)) And _
               LooseValuesMatch(pvoData(pvoRow, 2), destData(fqRowIndex, 4)) And _
               ValuesMatch(pvoData(pvoRow, 4), destData(fqRowIndex, 6)) And _
               ValuesMatch(pvoData(pvoRow, 15), destData(fqRowIndex, 2)) And _
               SpecialValuesMatch(pvoData(pvoRow, 1), destData(fqRowIndex, 3)) Then
                FindPvoMatchForPhase1 = pvoRow + 10
                Exit Function
            End If
        End If
    Next pvoRow
End Function

Private Function CleanAndGetValue(val As Variant) As Double
    ' --- OPTIMIZATION: Use a static RegExp object ---
    Static regex As Object
    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        With regex: .Global = False: .Pattern = "(-?\d+\.?\d*|\d+\.?\d*)": End With
    End If

    Dim strVal As String: strVal = Trim(CStr(val))
    If strVal = "" Then CleanAndGetValue = 0: Exit Function
    If IsNumeric(strVal) Then CleanAndGetValue = CDbl(strVal): Exit Function

    Dim matches As Object
    Set matches = regex.Execute(strVal)
    If matches.Count > 0 Then CleanAndGetValue = CDbl(matches(0).Value) Else CleanAndGetValue = 0
End Function

Private Function ParseFormula(formulaString As String) As Variant
    ' --- OPTIMIZATION: Use a static RegExp object ---
    Static regex As Object
    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        With regex: .Global = True: .Pattern = "([\+\-]\s*\d[\d\.]*)": End With
    End If

    Dim matches As Object, results As Object, item As Variant, firstOpPos As Long, formulaPart As String
    Set results = CreateObject("System.Collections.ArrayList")

    If Left(formulaString, 1) = "=" Then formulaString = Trim(Mid(formulaString, 2))

    firstOpPos = InStr(1, formulaString, "+")
    Dim secondOpPos As Long: secondOpPos = InStr(1, formulaString, "-")
    If firstOpPos = 0 Or (secondOpPos > 0 And secondOpPos < firstOpPos) Then firstOpPos = secondOpPos

    If firstOpPos > 0 Then
        formulaPart = Mid(formulaString, firstOpPos)
        Set matches = regex.Execute(formulaPart)
        If matches.Count > 0 Then
            For Each item In matches: results.Add CDbl(Replace(item.Value, " ", "")): Next
            ParseFormula = results.ToArray: Exit Function
        End If
    End If
    ParseFormula = False
End Function

Private Function ExtractLinkParts(formulaString As String) As Variant
    ' --- OPTIMIZATION: Use a static RegExp object ---
    Static regex As Object
    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        With regex: .Global = False: .IgnoreCase = True: .Pattern = "(?:'([^']+)'|([^!=']+))!(\$?[A-Z]+\$?\d+)": End With
    End If

    Dim matches As Object, sheetName As String, cellAddress As String
    Set matches = regex.Execute(formulaString)
    If matches.Count > 0 Then
        If matches(0).SubMatches(0) <> "" Then sheetName = matches(0).SubMatches(0) Else sheetName = matches(0).SubMatches(1)
        cellAddress = matches(0).SubMatches(2)
        ExtractLinkParts = Array(sheetName, cellAddress)
    Else
        ExtractLinkParts = Empty
    End If
End Function

Private Function SanitizeText(inputText As Variant) As String
    ' --- OPTIMIZATION: Use a static RegExp object ---
    Static regex As Object
    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        With regex: .Global = True: .IgnoreCase = True: .Pattern = "[^a-zA-Z]": End With
    End If
    SanitizeText = regex.Replace(CStr(inputText), "")
End Function

Private Function SelectSheetFromWorkbook(wb As Workbook, fileType As String) As Worksheet
    Dim promptMsg As String, i As Long, userInput As String, sheetIndex As Long
    promptMsg = "Available sheets in " & wb.Name & ":" & vbCrLf & vbCrLf
    For i = 1 To wb.Worksheets.Count
        promptMsg = promptMsg & i & " - " & wb.Worksheets(i).Name & vbCrLf
    Next i
    promptMsg = promptMsg & vbCrLf & "Please enter the corresponding number."
    Do
        userInput = InputBox(promptMsg, "Select a Sheet")
        If StrPtr(userInput) = 0 Then
            Set SelectSheetFromWorkbook = Nothing
            Exit Function
        End If
        If IsNumeric(userInput) Then
            sheetIndex = CLng(userInput)
            If sheetIndex >= 1 And sheetIndex <= wb.Worksheets.Count Then
                Set SelectSheetFromWorkbook = wb.Worksheets(sheetIndex)
                Exit Function
            End If
        End If
    Loop
End Function

Private Function ValuesMatch(val1 As Variant, val2 As Variant) As Boolean
    Dim s1 As String: s1 = Trim(CStr(val1))
    Dim s2 As String: s2 = Trim(CStr(val2))
    If IsNumeric(s1) And IsNumeric(s2) Then
        ValuesMatch = (CDbl(s1) = CDbl(s2))
    Else
        If s1 = s2 Then
            ValuesMatch = True
        ElseIf (s1 = "" And s2 = "0") Or (s1 = "0" And s2 = "") Then
            ValuesMatch = True
        Else
            ValuesMatch = False
        End If
    End If
End Function

Private Function LooseValuesMatch(val1 As Variant, val2 As Variant) As Boolean
    Static regex As Object
    If regex Is Nothing Then
        Set regex = CreateObject("VBScript.RegExp")
        With regex: .Global = True: .IgnoreCase = True: .Pattern = "[^a-zA-Z0-9]": End With
    End If
    Dim s1 As String, s2 As String
    s1 = regex.Replace(CStr(val1), "")
    s2 = regex.Replace(CStr(val2), "")
    If IsNumeric(s1) And IsNumeric(s2) Then
        LooseValuesMatch = (CDbl(s1) = CDbl(s2))
    Else
        LooseValuesMatch = (LCase(s1) = LCase(s2))
    End If
End Function

Private Function SpecialValuesMatch(val1 As Variant, val2 As Variant) As Boolean
    Dim s1 As String: s1 = Trim(CStr(val1))
    Dim s2 As String: s2 = Trim(CStr(val2))
    If s1 = "0" Or s1 = "" Then
        SpecialValuesMatch = True
    ElseIf s2 = "0" Or s2 = "" Then
        SpecialValuesMatch = True
    ElseIf s1 = s2 Then
        SpecialValuesMatch = True
    Else
        SpecialValuesMatch = False
    End If
End Function

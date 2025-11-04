'================================================================================
' NEW COMPARISON MACRO AND HELPERS
'================================================================================

' This is the main macro you will run to start the comparison process.
Public Sub RunComparison()
' --- Phase 1: Select Main & Comparison Files ---
Dim mainFilePaths As Variant, mainFileDict As Object
mainFilePaths = Application.GetOpenFilename("Excel Files (*.xls*), *.xls*", , "Please select the MAIN files", , True)
If Not IsArray(mainFilePaths) Then Exit Sub ' User cancelled

Set mainFileDict = CreateObject("Scripting.Dictionary")
Dim mainFilePath As Variant, mainKey As String
For Each mainFilePath In mainFilePaths
mainKey = ExtractKeyFromFilename(CStr(mainFilePath))
If mainKey <> "" Then
If Not mainFileDict.Exists(mainKey) Then
mainFileDict.Add mainKey, CStr(mainFilePath)
Else
MsgBox "Duplicate main file key found: '" & mainKey & "'. The file '" & GetFileName(CStr(mainFilePath)) & "' will be skipped. Please ensure main files have unique keys.", vbExclamation, "Duplicate Key"
End If
End If
Next mainFilePath

If mainFileDict.Count = 0 Then
MsgBox "No valid main files were selected or keys could not be extracted. Macro will now exit.", vbCritical, "No Main Files"
Exit Sub
End If

Dim compFilePaths As Variant
compFilePaths = Application.GetOpenFilename("Excel Files (*.xls*), *.xls*", , "Please select the COMPARISON files", , True)
If Not IsArray(compFilePaths) Then Exit Sub ' User cancelled

' --- Phase 2: Setup and Loop ---
Application.ScreenUpdating = False: Application.DisplayAlerts = False: Application.Calculation = xlCalculationManual
On Error GoTo ErrorHandler

Dim successLog As String, skippedLog As String
Dim compFilePath As Variant, compFileKey As String
Dim mainWB As Workbook, mainSheet As Worksheet
Dim compWB As Workbook, compSheet As Worksheet

For Each compFilePath In compFilePaths
Set mainWB = Nothing: Set mainSheet = Nothing
Set compWB = Nothing: Set compSheet = Nothing

compFileKey = ExtractKeyFromFilename(CStr(compFilePath))

If compFileKey = "" Then
skippedLog = skippedLog & vbCrLf & " - " & GetFileName(CStr(compFilePath)) & " (Reason: Could not determine key)"
GoTo NextFile
End If

If Not mainFileDict.Exists(compFileKey) Then
skippedLog = skippedLog & vbCrLf & " - " & GetFileName(CStr(compFilePath)) & " (Reason: No matching main file found for key '" & compFileKey & "')"
GoTo NextFile
End If

' --- Phase 3: Open Workbooks and Perform Comparison ---
Set mainWB = Workbooks.Open(mainFileDict(compFileKey), UpdateLinks:=1, ReadOnly:=False)
Set mainSheet = mainWB.Sheets(1) ' Assuming the data is always on the first sheet

Set compWB = Workbooks.Open(compFilePath, UpdateLinks:=1, ReadOnly:=False)
Set compSheet = Nothing
On Error Resume Next
Set compSheet = compWB.Sheets("A")
On Error GoTo ErrorHandler

If compSheet Is Nothing Then
skippedLog = skippedLog & vbCrLf & " - " & GetFileName(CStr(compFilePath)) & " (Reason: Could not find sheet 'A' inside)"
mainWB.Close SaveChanges:=False ' Close the main workbook if comp sheet is not found
compWB.Close SaveChanges:=False
GoTo NextFile
End If

Call PerformRowByRowComparison(mainSheet, compSheet, compFileKey)

compWB.Save
compWB.Close
mainWB.Save
mainWB.Close
successLog = successLog & vbCrLf & " - " & GetFileName(CStr(compFilePath)) & " (matched with " & GetFileName(mainFileDict(compFileKey)) & ")"

NextFile:
Next compFilePath

' --- Phase 4: Cleanup and Report ---
Cleanup:
Application.Calculation = xlCalculationAutomatic: Application.DisplayAlerts = True: Application.ScreenUpdating = True
Dim report As String
report = "Comparison process completed." & vbCrLf & vbCrLf
If successLog <> "" Then report = report & "Successfully processed and logged:" & successLog & vbCrLf & vbCrLf
If skippedLog <> "" Then report = report & "Skipped or Failed files:" & skippedLog
MsgBox report, vbInformation, "Comparison Summary"
Exit Sub

ErrorHandler:
MsgBox "A critical error occurred: " & vbCrLf & Err.Description, vbCritical, "Macro Terminated"
' Ensure any open workbooks are closed in case of an error
If Not compWB Is Nothing Then compWB.Close SaveChanges:=False
If Not mainWB Is Nothing Then mainWB.Close SaveChanges:=False
GoTo Cleanup
End Sub


Private Sub PerformRowByRowComparison(ByVal mainSheet As Worksheet, ByVal compSheet As Worksheet, ByVal fileKey As String)
' --- Phase 1: Setup and Initialization ---
Dim summaryWS As Worksheet, detailWS As Worksheet
Application.DisplayAlerts = False
On Error Resume Next
compSheet.Parent.Sheets("Summary_Log").Delete
compSheet.Parent.Sheets("Detailed_Comparison_Log").Delete
compSheet.Parent.Sheets("_Debug_Section_Map").Delete
On Error GoTo 0
Application.DisplayAlerts = True

Set summaryWS = compSheet.Parent.Sheets.Add(After:=compSheet): summaryWS.Name = "Summary_Log"
Set detailWS = compSheet.Parent.Sheets.Add(After:=summaryWS): detailWS.Name = "Detailed_Comparison_Log"

Dim summaryHeaders, detailHeaders As Variant
summaryHeaders = Array("Main Row", "Comp Row", "Section", "Final Status", "Main Value (T or M)", "Comp Value (M)", "Secondary Check", "Notes")
detailHeaders = Array("Main Row", "Comp Row", "Section", "Action", "C Match?", "D Match?", "D Score", "E Match?", "E Score", "F Match?", "G Match?/N vs G Match?", _
"Main (C) Raw", "Comp (C) Raw", "Main (D) Raw", "Comp (D) Raw", "Main (E) Raw", "Comp (E) Raw", _
"Main (F) Raw", "Comp (F) Raw", "Main (G) Raw", "Comp (G) Raw", "Main (N) Raw")

' --- Phase 2: Load Data and Map Target Sections ---
Const START_ROW As Long = 7
Dim mainEndRow As Long, compEndRow As Long, mainEndRowLog As String, compEndRowLog As String
mainEndRow = FindLastRow(mainSheet, True, mainEndRowLog)
compEndRow = FindLastRow(compSheet, False, compEndRowLog)

Dim projectType As String: projectType = GetProjectType(fileKey)
Dim sectionHeaders As Variant: sectionHeaders = GetSectionHeaders(projectType)
Dim compSectionMap As Object
If compEndRow >= START_ROW Then
Set compSectionMap = MapSheetSections(compSheet, sectionHeaders, START_ROW, compEndRow)
Call CreateDebugMapSheet(compSheet, sectionHeaders, compSectionMap)
Else
MsgBox "Comparison sheet has no data to process after row 7.", vbExclamation, "Processing Halted"
Exit Sub
End If

'--- Sheet Formatting and Data Loading ---
With summaryWS
.Range("A1").value = mainEndRowLog: .Range("A2").value = compEndRowLog
.Range("A1:H1").Merge: .Range("A2:H2").Merge: .Range("A1:A2").Font.Italic = True
.Range("A4").Resize(1, UBound(summaryHeaders) + 1).value = summaryHeaders
.Columns("A:H").NumberFormat = "@"
End With
detailWS.Range("A1").Resize(1, UBound(detailHeaders) + 1).value = detailHeaders
detailWS.Columns("A:C").NumberFormat = "@": detailWS.Columns("G").NumberFormat = "0.000": detailWS.Columns("I").NumberFormat = "0.000"

mainSheet.Range("Z" & START_ROW & ":Z" & mainEndRow).ClearContents
If mainEndRow >= 7 Then mainSheet.Range("AA7:AD7").AutoFill Destination:=mainSheet.Range("AA7:AD" & mainEndRow)
If compEndRow >= START_ROW Then compSheet.Range("A" & START_ROW & ":M" & compEndRow).Interior.ColorIndex = 0

' --- Clean and Load Data into Arrays ---
Dim mainData As Variant, compData As Variant
On Error Resume Next
mainSheet.Range("A" & START_ROW & ":T" & mainEndRow).SpecialCells(xlCellTypeConstants, xlErrors).value = ""
mainSheet.Range("A" & START_ROW & ":T" & mainEndRow).SpecialCells(xlCellTypeFormulas, xlErrors).value = ""
compSheet.Range("A" & START_ROW & ":M" & compEndRow).SpecialCells(xlCellTypeConstants, xlErrors).value = ""
compSheet.Range("A" & START_ROW & ":M" & compEndRow).SpecialCells(xlCellTypeFormulas, xlErrors).value = ""
On Error GoTo 0
mainData = mainSheet.Range("A" & START_ROW & ":T" & mainEndRow).Value2
compData = compSheet.Range("A" & START_ROW & ":M" & compEndRow).Value2

' --- Algorithm Variables ---
Dim summaryRow As Long: summaryRow = 5
Dim detailRow As Long: detailRow = 2
Dim compRowsUsed As Object: Set compRowsUsed = CreateObject("Scripting.Dictionary")
Dim mainRowsUsed As Object: Set mainRowsUsed = CreateObject("Scripting.Dictionary")
Dim mainBookmarkIdx As Long: mainBookmarkIdx = 1 ' Tracks progress in the Main sheet
Dim mainNewItemsStartRow As Long: mainNewItemsStartRow = FindNewItemsStartRow(mainSheet, mainEndRow)

' === LOGIC PHASE 1: Process all STANDARD sections ===
Dim sortedSectionKeys As Variant: sortedSectionKeys = GetSortedSectionKeys(compSectionMap)
Dim currentSectionKey As Variant, section As String, mainSearchIdx As Long, compTryIdx As Long

For Each currentSectionKey In sortedSectionKeys
section = CStr(currentSectionKey)
If LCase(section) <> "new-items" Then
Dim sectionStartIdx As Long: sectionStartIdx = compSectionMap(section)("StartRow") - START_ROW + 1
Dim sectionEndIdx As Long: sectionEndIdx = compSectionMap(section)("EndRow") - START_ROW + 1

For compTryIdx = sectionStartIdx To sectionEndIdx
If Not compRowsUsed.Exists(compTryIdx) Then
For mainSearchIdx = mainBookmarkIdx To UBound(mainData, 1)
' Stop searching standard items if we cross into the Main sheet's New-Items area
If mainNewItemsStartRow > 0 And (mainSearchIdx + START_ROW - 1) >= mainNewItemsStartRow Then Exit For

If Not mainRowsUsed.Exists(mainSearchIdx) Then
Dim currentMainRow As Long: currentMainRow = START_ROW + mainSearchIdx - 1
Dim currentCompRow As Long: currentCompRow = START_ROW + compTryIdx - 1
Dim matchC As Boolean, matchD As Boolean, matchE As Boolean, matchF As Boolean, matchG As Boolean
Dim fuzzyScoreD As Double, fuzzyScoreE As Double

matchC = TextValuesMatch(mainData(mainSearchIdx, 3), compData(compTryIdx, 3), True)
matchD = FuzzyAndEmptyMatch(mainData(mainSearchIdx, 4), compData(compTryIdx, 4), fuzzyScoreD)
matchE = FuzzyAndEmptyMatch(mainData(mainSearchIdx, 5), compData(compTryIdx, 5), fuzzyScoreE)
matchF = NumericValuesMatch(mainData(mainSearchIdx, 6), compData(compTryIdx, 6), 0.001)
matchG = NumericValuesMatch(mainData(mainSearchIdx, 7), compData(compTryIdx, 7), 0.01)

LogDetailLine detailWS, detailRow, currentMainRow, currentCompRow, section, matchC, matchD, fuzzyScoreD, matchE, fuzzyScoreE, matchF, matchG, mainData, compData, mainSearchIdx, compTryIdx
detailRow = detailRow + 1

If matchC And matchD And matchE And matchF And matchG Then
Dim mainValT, compValM, secCheck
mainValT = mainData(mainSearchIdx, 20): compValM = compData(compTryIdx, 13)
If NumericValuesMatch(mainValT, compValM, 0.01) Then secCheck = "T vs M MATCH" Else secCheck = "T vs M MISMATCH"

summaryWS.Cells(summaryRow, 1).value = CStr(currentMainRow): summaryWS.Cells(summaryRow, 2).value = CStr(currentCompRow)
summaryWS.Cells(summaryRow, 3).value = section: summaryWS.Cells(summaryRow, 4).value = "Full Match"
summaryWS.Cells(summaryRow, 5).value = CleanForLog(mainValT): summaryWS.Cells(summaryRow, 6).value = CleanForLog(compValM)
summaryWS.Cells(summaryRow, 7).value = secCheck: summaryRow = summaryRow + 1

compSheet.Rows(currentCompRow).Interior.Color = RGB(220, 255, 220)
mainSheet.Cells(currentMainRow, "Z").value = CleanForLog(compValM): mainSheet.Rows(currentMainRow).Interior.ColorIndex = 0

compRowsUsed.Add compTryIdx, True: mainRowsUsed.Add mainSearchIdx, True
If mainSearchIdx = mainBookmarkIdx Then mainBookmarkIdx = mainBookmarkIdx + 1

GoTo NextCompRow
End If
End If
Next mainSearchIdx
End If
NextCompRow:
Next compTryIdx
End If
Next currentSectionKey

' === LOGIC PHASE 2: Process the "NEW-ITEMS" section ===
Dim compNewItemsStartRow As Long: compNewItemsStartRow = FindNewItemsStartRow(compSheet, compEndRow)
If compSectionMap.Exists("NEW-ITEMS") And mainNewItemsStartRow > 0 And compNewItemsStartRow > 0 Then
For mainSearchIdx = (mainNewItemsStartRow - START_ROW + 1) To UBound(mainData, 1)
If IsValidDataRow(mainData, mainSearchIdx, "New-Items") And Not mainRowsUsed.Exists(mainSearchIdx) Then
Dim NI_foundMatch As Boolean: NI_foundMatch = False
Dim potentialMatches As Object: Set potentialMatches = CreateObject("Scripting.Dictionary")
Dim bestMatchIndex As Long: bestMatchIndex = -1: Dim lowestDifference As Double: lowestDifference = -1

For compTryIdx = (compNewItemsStartRow - START_ROW + 1) To UBound(compData, 1)
If Not compRowsUsed.Exists(compTryIdx) Then
Dim matchD_NI As Boolean, matchE_NI As Boolean, matchN_G As Boolean, fuzzyScore_D_NI As Double, fuzzyScore_E_NI As Double
matchD_NI = FuzzyAndEmptyMatch(mainData(mainSearchIdx, 4), compData(compTryIdx, 4), fuzzyScore_D_NI)
matchE_NI = FuzzyAndEmptyMatch(mainData(mainSearchIdx, 5), compData(compTryIdx, 5), fuzzyScore_E_NI)
matchN_G = NumericValuesMatch(mainData(mainSearchIdx, 14), compData(compTryIdx, 7), 0.01)

If matchD_NI And matchE_NI And matchN_G Then
potentialMatches(compTryIdx) = Abs(CDbl(CleanForLog(mainData(mainSearchIdx, 13), True)) - CDbl(CleanForLog(compData(compTryIdx, 13), True)))
End If
End If
Next compTryIdx

If potentialMatches.Count > 0 Then
Dim key As Variant
For Each key In potentialMatches.keys
If bestMatchIndex = -1 Or potentialMatches(key) < lowestDifference Then
lowestDifference = potentialMatches(key): bestMatchIndex = key
End If
Next key
End If

If bestMatchIndex <> -1 Then
NI_foundMatch = True: compRowsUsed.Add bestMatchIndex, 1: mainRowsUsed.Add mainSearchIdx, 1
Dim secCheckNI, mainValM_NI, compValM_NI, currentCompRowFinal
mainValM_NI = mainData(mainSearchIdx, 13): compValM_NI = compData(bestMatchIndex, 13)
currentCompRowFinal = START_ROW + bestMatchIndex - 1
Dim currentMainRowNI As Long: currentMainRowNI = START_ROW + mainSearchIdx - 1
If NumericValuesMatch(mainValM_NI, compValM_NI, 0.01) Then secCheckNI = "M vs M MATCH" Else secCheckNI = "M vs M MISMATCH (Diff: " & lowestDifference & ")"
summaryWS.Cells(summaryRow, 1).value = CStr(currentMainRowNI): summaryWS.Cells(summaryRow, 2).value = CStr(currentCompRowFinal): summaryWS.Cells(summaryRow, 3).value = "New-Items"
summaryWS.Cells(summaryRow, 4).value = "Full Match (Best)": summaryWS.Cells(summaryRow, 7).value = secCheckNI
summaryWS.Cells(summaryRow, 5).value = CleanForLog(mainValM_NI): summaryWS.Cells(summaryRow, 6).value = CleanForLog(compValM_NI)
compSheet.Rows(currentCompRowFinal).Interior.Color = RGB(220, 230, 255)
mainSheet.Cells(currentMainRowNI, "Z").value = CleanForLog(compValM_NI)
mainSheet.Rows(currentMainRowNI).Interior.ColorIndex = 0
End If
End If
Next mainSearchIdx
End If

' === LOGIC PHASE 3: Log all remaining UNMATCHED Main Sheet items ===
For mainSearchIdx = 1 To UBound(mainData, 1)
If Not mainRowsUsed.Exists(mainSearchIdx) Then
Dim currentMainRowUM As Long: currentMainRowUM = START_ROW + mainSearchIdx - 1
If mainNewItemsStartRow = 0 Then mainNewItemsStartRow = mainEndRow + 10 ' Ensure NI check works if no NI section exists
Dim logSection As String
If currentMainRowUM >= mainNewItemsStartRow Then logSection = "New-Items" Else logSection = "Standard"

If IsValidDataRow(mainData, mainSearchIdx, logSection) Then
Dim mainVal As Variant
If logSection = "New-Items" Then mainVal = mainData(mainSearchIdx, 13) Else mainVal = mainData(mainSearchIdx, 20)
Dim note As String
If Not IsError(mainVal) And IsNumeric(mainVal) And CDbl(mainVal) > 0 Then mainSheet.Rows(currentMainRowUM).Interior.Color = vbYellow: note = "Highlighted Yellow"
summaryWS.Cells(summaryRow, 1).value = CStr(currentMainRowUM)
summaryWS.Cells(summaryRow, 3).value = "Unmatched": summaryWS.Cells(summaryRow, 4).value = "No Match Found"
summaryWS.Cells(summaryRow, 5).value = CleanForLog(mainVal): summaryWS.Cells(summaryRow, 8).value = note
summaryRow = summaryRow + 1
End If
End If
Next mainSearchIdx

Dim finalTotalRow As Long: finalTotalRow = mainEndRow + 1
If mainSheet.Cells(finalTotalRow, "C").value <> "" Then
Dim col As Long
For col = 27 To 30
mainSheet.Cells(finalTotalRow, col).Formula = "=SUM(" & Split(mainSheet.Cells(7, col).Address(False, False), "$")(0) & "7:" & Split(mainSheet.Cells(mainEndRow, col).Address(False, False), "$")(0) & mainEndRow & ")"
Next col
End If
summaryWS.Columns.AutoFit: detailWS.Columns.AutoFit
End Sub

' --- Helper and Debugging Functions ---
Private Sub CreateDebugMapSheet(ByVal ws As Worksheet, ByVal sectionHeaders As Variant, ByVal finalMap As Object)
On Error Resume Next
Application.DisplayAlerts = False: ws.Parent.Sheets("_Debug_Section_Map").Delete: Application.DisplayAlerts = True: On Error GoTo 0
Dim dbgWS As Worksheet: Set dbgWS = ws.Parent.Sheets.Add(After:=ws): dbgWS.Name = "_Debug_Section_Map"
dbgWS.Range("A1").value = "Final Section Map Used by Macro": dbgWS.Range("A1").Font.Bold = True
Dim headers As Variant: headers = Array("Mapped Section", "Start Row", "End Row"): dbgWS.Range("A2").Resize(1, 3).value = headers
Dim i As Long: i = 3
Dim key As Variant, sortedKeys As Variant: sortedKeys = GetSortedSectionKeys(finalMap)
If IsArray(sortedKeys) Then
For Each key In sortedKeys
dbgWS.Cells(i, 1).value = key: dbgWS.Cells(i, 2).value = finalMap(key)("StartRow"): dbgWS.Cells(i, 3).value = finalMap(key)("EndRow"): i = i + 1
Next key
End If
dbgWS.Range("E1").value = "Raw Scan Log (How map was built)": dbgWS.Range("E1").Font.Bold = True
headers = Array("Row", "Cell Value", "Sanitized Value", "Matched Header"): dbgWS.Range("E2").Resize(1, 4).value = headers
Dim cell As Range, sanCellValue As String, header As Variant, sanHeader As String: i = 3
For Each cell In ws.Range("D8:D" & ws.Cells(ws.Rows.Count, "D").End(xlUp).row)
If Trim(CStr(cell.value)) <> "" Then
sanCellValue = AggressiveSanitize(cell.value)
For Each header In sectionHeaders
sanHeader = AggressiveSanitize(header)
Dim isMatch As Boolean: isMatch = False
If Len(sanHeader) > 0 And Len(sanCellValue) > 0 Then
If Len(sanCellValue) >= Len(sanHeader) Then
If InStr(1, sanCellValue, sanHeader, vbTextCompare) > 0 Then isMatch = True
Else
If InStr(1, sanHeader, sanCellValue, vbTextCompare) > 0 Then isMatch = True
End If
End If
If isMatch Then
dbgWS.Cells(i, 5).value = cell.row: dbgWS.Cells(i, 6).value = cell.value
dbgWS.Cells(i, 7).value = sanCellValue: dbgWS.Cells(i, 8).value = header: i = i + 1
Exit For
End If
Next header
End If
Next cell
dbgWS.Columns("A:H").AutoFit
End Sub
Private Function GetProjectType(ByVal sheetName As String) As String
On Error Resume Next
Dim parts As Variant: parts = Split(sheetName, "-")
If UBound(parts) >= 1 Then GetProjectType = UCase(parts(1)) Else GetProjectType = ""
On Error GoTo 0
End Function
Private Function GetSectionHeaders(ByVal projectType As String) As Variant
Select Case projectType
Case "12B": GetSectionHeaders = Array("MAIN BUILDING STRUCTURAL & ARCHITECTURAL WORK", "SANITARY WORKS - MAIN BUILDING", "ELECTRICAL WORKS - MAIN BUILDING", "MECHANICAL WORK - MAIN BUILDING", "SANITARY SERVICE ROOM", "GUARD BUILDING", "SHADED WATER STORAGE TANK", "YARD WORK", "EXTERNAL FENCE AND MAIN GATES", "STUDENT BATHROOM", "ELECTRICAL WORK - ROOM", "MECHANICAL WORK - ROOM", "NEW-ITEMS")
Case "18B": GetSectionHeaders = Array("MAIN BUILDING STRUCTURAL & ARCHITECTURAL WORK", "SANITARY WORKS - MAIN BUILDING", "ELECTRICAL WORKS - MAIN BUILDING", "MECHANICAL WORK - MAIN BUILDING", "SANITARY SERVICE ROOM", "GUARD BUILDING", "YARDS & CAR PARKING", "EXTERNAL FENCE AND MAIN GATES", "SITE WORKS/PUPIL BATHROOMSA", "ELECTRICAL WORKS - SITE WORKS", "ELECTRICAL WORKS - TANK ROOM", "ELECTRICAL WORKS - GUARD ROOM", "ELECTRICAL WORKS - BATHROOM BUILDING", "MECHANICAL INSTALLATION - SITE WORKS", "NEW-ITEMS")
Case "24B": GetSectionHeaders = Array("MAIN BUILDING STRUCTURAL & ARCHITECTURAL WORK", "SANITARY WORKS - MAIN BUILDING", "ELECTRICAL WORKS - MAIN BUILDING", "MECHANICAL WORK - MAIN BUILDING", "GUARD BUILDING", "SHADED WATER STORAGE TANK", "YARDS & CAR PARKING", "EXTERNAL FENCE AND MAIN GATES", "SANITARY WORKS (SITE WORKS", "ELECTRICAL WORKS (SITE WORKS)", "MECHANICAL WORKS (SITE WORKS", "NEW-ITEMS")
Case "24A": GetSectionHeaders = Array("MAIN BUILDING STRUCTURAL & ARCHITECTURAL WORK", "SANITARY WORKS - MAIN BUILDING", "ELECTRICAL WORKS - MAIN BUILDING", "MECHANICAL WORK - MAIN BUILDING", "GUARD BUILDING", "STORAGE TANK BASE", "YARD & WALKWAY & CAR PARKING", "EXTERNAL FENCE AND MAIN GATES", "SANITARY WORKS (SITE WORK)", "ELECTRICAL WORKS (SITE WORKS)", "ELECTRICAL WORKS -GUARD ROOM", "MECHANICAL WORKS (GUARD BUILDING)", "NEW-ITEMS")
Case Else: GetSectionHeaders = Array("NEW-ITEMS")
End Select
End Function
Private Function MapSheetSections(ByVal ws As Worksheet, ByVal sectionHeaders As Variant, ByVal startScanRow As Long, ByVal endScanRow As Long) As Object
Dim sectionMap As Object: Set sectionMap = CreateObject("Scripting.Dictionary")
Dim foundSections As Object: Set foundSections = CreateObject("Scripting.Dictionary")
sectionMap.CompareMode = vbTextCompare: foundSections.CompareMode = vbTextCompare
Dim cell As Range, sanCellValue As String, header As Variant, sanHeader As String
If endScanRow < startScanRow Then GoTo FinalizeMap
For Each cell In ws.Range("D" & startScanRow & ":D" & endScanRow)
If Trim(CStr(cell.value)) <> "" Then
sanCellValue = AggressiveSanitize(cell.value)
For Each header In sectionHeaders
sanHeader = AggressiveSanitize(header)
Dim isMatch As Boolean: isMatch = False
If Len(sanHeader) > 0 And Len(sanCellValue) > 0 Then
If Len(sanCellValue) >= Len(sanHeader) Then
If InStr(1, sanCellValue, sanHeader, vbTextCompare) > 0 Then isMatch = True
Else
If InStr(1, sanHeader, sanCellValue, vbTextCompare) > 0 Then isMatch = True
End If
End If
If isMatch Then
If Not foundSections.Exists(header) Then foundSections.Add header, cell.row
GoTo NextCell
End If
Next header
End If
NextCell:
Next cell
FinalizeMap:
If foundSections.Count = 0 Then Set MapSheetSections = sectionMap: Exit Function
Dim tempKeys() As String: ReDim tempKeys(0 To foundSections.Count - 1)
Dim i As Long: i = 0
For Each header In foundSections.keys
tempKeys(i) = CStr(header)
i = i + 1
Next header
Dim j As Long, temp As String
For i = 0 To UBound(tempKeys) - 1
For j = i + 1 To UBound(tempKeys)
If foundSections(tempKeys(j)) < foundSections(tempKeys(i)) Then
temp = tempKeys(i): tempKeys(i) = tempKeys(j): tempKeys(j) = temp
End If
Next j
Next i
For i = LBound(tempKeys) To UBound(tempKeys)
Dim currentHeader As String: currentHeader = tempKeys(i)
Dim startRow As Long: startRow = foundSections(currentHeader)
Dim endRow As Long
If i = UBound(tempKeys) Then endRow = endScanRow Else endRow = foundSections(tempKeys(i + 1)) - 1
Dim sectionDetail As Object: Set sectionDetail = CreateObject("Scripting.Dictionary")
sectionDetail.Add "StartRow", startRow: sectionDetail.Add "EndRow", endRow
sectionMap.Add currentHeader, sectionDetail
Next i
Set MapSheetSections = sectionMap
End Function
Function GetSortedSectionKeys(dict As Object) As Variant
If dict Is Nothing Or dict.Count = 0 Then GetSortedSectionKeys = Array(): Exit Function
Dim keys() As Variant: ReDim keys(0 To dict.Count - 1)
Dim itemKey As Variant, i As Long: i = 0
For Each itemKey In dict.keys: keys(i) = itemKey: i = i + 1: Next itemKey
Dim j As Long, temp As Variant
For i = 0 To UBound(keys) - 1
For j = i + 1 To UBound(keys)
If dict(keys(j))("StartRow") < dict(keys(i))("StartRow") Then
temp = keys(i): keys(i) = keys(j): keys(j) = temp
End If
Next j
Next i
GetSortedSectionKeys = keys
End Function
Private Function GetFileName(ByVal fullPath As String) As String
If InStrRev(fullPath, "\") > 0 Then GetFileName = Mid(fullPath, InStrRev(fullPath, "\") + 1) Else GetFileName = fullPath
End Function
Private Function ExtractKeyFromFilename(ByVal fullPath As String) As String
Dim fileName As String, parts As Variant: fileName = GetFileName(fullPath)
If InStrRev(fileName, ".") > 0 Then fileName = Left(fileName, InStrRev(fileName, ".") - 1)
parts = Split(fileName, "-")
If UBound(parts) >= 1 Then ExtractKeyFromFilename = Val(parts(0)) & "-" & parts(1) Else ExtractKeyFromFilename = ""
End Function
Private Function SanitizeTextForCompare(ByVal value As Variant) As String
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then SanitizeTextForCompare = "": Exit Function
Dim result As String, i As Integer, charCode As Integer, text As String
text = CStr(value): text = Replace(text, Chr(160), " "): result = "": text = UCase(Trim(text))
For i = 1 To Len(text)
charCode = Asc(Mid(text, i, 1))
If (charCode >= 65 And charCode <= 90) Or (charCode >= 48 And charCode <= 57) Or charCode = 32 Then
result = result & Chr(charCode)
Else
result = result & " "
End If
Next i
Do While InStr(result, " ") > 0: result = Replace(result, " ", " "): Loop
result = UCase(Trim(result))
If Right(result, 4) = " NO S" Then result = Left(result, Len(result) - 4) & "NO" ' Handle "X NO S" -> "X NO"
If result = "NOS" Then result = "NO"
SanitizeTextForCompare = result
End Function
Private Function AggressiveSanitize(ByVal value As Variant) As String
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then AggressiveSanitize = "": Exit Function
Dim result As String, i As Integer, charCode As Integer, text As String
result = "": text = UCase(CStr(value))
For i = 1 To Len(text)
charCode = Asc(Mid(text, i, 1))
If (charCode >= 65 And charCode <= 90) Or (charCode >= 48 And charCode <= 57) Then
result = result & Chr(charCode)
End If
Next i
AggressiveSanitize = result
End Function
Private Function ExtractLettersOnly(ByVal value As Variant) As String
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then ExtractLettersOnly = "": Exit Function
Dim result As String, i As Integer, charCode As Integer, text As String
text = CStr(value): result = "": text = UCase(Trim(text))
For i = 1 To Len(text)
charCode = Asc(Mid(text, i, 1))
If (charCode >= 65 And charCode <= 90) Then result = result & Chr(charCode) Else result = result & " "
Next i
Do While InStr(result, " ") > 0: result = Replace(result, " ", " "): Loop
result = Trim(result)
If result = "NOS" Then result = "NO"
ExtractLettersOnly = result
End Function
Private Function ExtractAndSortNumbers(ByVal value As Variant) As String
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then ExtractAndSortNumbers = "": Exit Function
Dim numList As Object: Set numList = CreateObject("System.Collections.ArrayList")
Dim i As Long, currentNum As String: currentNum = ""
Dim text As String: text = Replace(CStr(value), ",", ".") & " " ' Standardize decimal separator and add space
For i = 1 To Len(text)
Dim char As String: char = Mid(text, i, 1)
If IsNumeric(char) Or char = "." Then
currentNum = currentNum & char
Else
If currentNum <> "" Then
On Error Resume Next
numList.Add CDbl(currentNum)
On Error GoTo 0
currentNum = ""
End If
End If
Next i
If numList.Count = 0 Then ExtractAndSortNumbers = "": Exit Function
numList.Sort
Dim sortedArr As Variant: sortedArr = numList.ToArray
ExtractAndSortNumbers = Join(sortedArr, "-")
End Function
Private Function FuzzyMatchWords(ByVal sanStr1 As String, ByVal sanStr2 As String) As Double
Dim s1_words As Variant, s2_words As Variant, s1_dict As Object, s2_dict As Object, word As Variant
Set s1_dict = CreateObject("Scripting.Dictionary"): Set s2_dict = CreateObject("Scripting.Dictionary")
s1_dict.CompareMode = vbTextCompare: s2_dict.CompareMode = vbTextCompare
s1_words = Split(sanStr1, " "): s2_words = Split(sanStr2, " ")
For Each word In s1_words
If Trim(word) <> "" And Not s1_dict.Exists(word) Then s1_dict.Add word, 1
Next word
For Each word In s2_words
If Trim(word) <> "" And Not s2_dict.Exists(word) Then s2_dict.Add word, 1
Next word
If s1_dict.Count = 0 And s2_dict.Count = 0 Then FuzzyMatchWords = 1: Exit Function
If s1_dict.Count = 0 Or s2_dict.Count = 0 Then FuzzyMatchWords = 0: Exit Function
Dim intersectionCount As Long
For Each word In s1_dict.keys
If s2_dict.Exists(word) Then intersectionCount = intersectionCount + 1
Next word
FuzzyMatchWords = (2 * intersectionCount) / (s1_dict.Count + s2_dict.Count)
End Function
Private Function IsValidDataRow(ByVal dataArray As Variant, ByVal rowIndex As Long, ByVal section As String) As Boolean
On Error GoTo IsNotValid
IsValidDataRow = False
If section = "Standard" Or section = "Unmatched" Then
Dim valE As Variant: valE = dataArray(rowIndex, 5): Dim valF As Variant: valF = dataArray(rowIndex, 6)
If IsError(valE) Or IsError(valF) Then Exit Function
If Trim(CStr(valE)) = "" Then Exit Function
If IsNumeric(valF) Then
If CDbl(valF) > 0 Then IsValidDataRow = True
End If
Else ' "New-Items" rule
Dim valD As Variant: valD = dataArray(rowIndex, 4)
If IsError(valD) Then Exit Function
If Trim(CStr(valD)) <> "" Then IsValidDataRow = True
End If
Exit Function
IsNotValid:
IsValidDataRow = False
End Function
Private Function CleanForLog(ByVal value As Variant, Optional treatBlankAsZero As Boolean = False) As Variant
If IsError(value) Or IsEmpty(value) Or IsNull(value) Or value = "" Then
If treatBlankAsZero Then CleanForLog = 0 Else CleanForLog = ""
ElseIf value = 0 Then
CleanForLog = "0"
Else
CleanForLog = value
End If
End Function
Private Function IsEmptyOrZero(ByVal value As Variant) As Boolean
If IsError(value) Or IsEmpty(value) Then
IsEmptyOrZero = True
ElseIf Trim(CStr(value)) = "" Or Trim(CStr(value)) = "0" Then
IsEmptyOrZero = True
Else
IsEmptyOrZero = False
End If
End Function
Private Function NumericValuesMatch(ByVal val1 As Variant, ByVal val2 As Variant, ByVal tolerance As Double) As Boolean
NumericValuesMatch = False
On Error Resume Next
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then
NumericValuesMatch = True
ElseIf IsNumeric(val1) And IsNumeric(2) Then
If Abs(CDbl(val1) - CDbl(val2)) <= tolerance Then NumericValuesMatch = True
End If
End Function
Private Function TextValuesMatch(ByVal val1 As Variant, ByVal val2 As Variant, Optional isColumnC As Boolean = False) As Boolean
TextValuesMatch = False
On Error Resume Next
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then
TextValuesMatch = True
Exit Function
End If
Dim sanVal1 As String: sanVal1 = SanitizeTextForCompare(val1)
Dim sanVal2 As String: sanVal2 = SanitizeTextForCompare(val2)
If sanVal1 = sanVal2 Then
TextValuesMatch = True
ElseIf isColumnC And ((sanVal1 = "MDB" And sanVal2 = "") Or (sanVal1 = "" And sanVal2 = "MDB")) Then
TextValuesMatch = True
End If
End Function
Private Function FuzzyAndEmptyMatch(ByVal val1 As Variant, ByVal val2 As Variant, ByRef outScore As Double) As Boolean
outScore = 0: FuzzyAndEmptyMatch = False
On Error Resume Next
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then
FuzzyAndEmptyMatch = True: outScore = 1: Exit Function
End If
'--- NEW LOGIC: Compare text and numbers separately ---
' 1. Compare the letters first
Dim letters1 As String: letters1 = ExtractLettersOnly(val1)
Dim letters2 As String: letters2 = ExtractLettersOnly(val2)
outScore = FuzzyMatchWords(letters1, letters2)

If outScore >= 0.85 Then
' 2. If letters are a match, then compare the sorted numbers
Dim numbers1 As String: numbers1 = ExtractAndSrtNumbers(val1)
Dim numbers2 As String: numbers2 = ExtractAndSortNumbers(val2)
If numbers1 = numbers2 Then
FuzzyAndEmptyMatch = True
Else
' --- Special Case Rule for "RAFT FOUNDATIONS" ---
If InStr(1, letters1, "RAFT FOUNDATIONS", vbTextCompare) > 0 Then
Dim case1 As Boolean: case1 = (numbers1 = "3-15" And numbers2 = "1.5-3")
Dim case2 As Boolean: case2 = (numbers1 = "1.5-3" And numbers2 = "3-15")
If case1 Or case2 Then FuzzyAndEmptyMatch = True
End If
End If
End If
End Function
Private Sub LogDetailLine(ByVal ws As Worksheet, ByVal row As Long, ByVal mainRowNum As Long, ByVal compRowNum As Long, _
ByVal section As String, matchC As Boolean, matchD As Boolean, fuzzyScoreD As Double, matchE As Boolean, fuzzyScoreE As Double, matchF As Boolean, matchG As Boolean, _
mainData As Variant, compData As Variant, mainIdx As Long, compIdx As Long)
On Error Resume Next
ws.Cells(row, 1).value = CStr(mainRowNum): ws.Cells(row, 2).value = CStr(compRowNum)
ws.Cells(row, 3).value = section: ws.Cells(row, 4).value = "Comparison Attempt"
ws.Cells(row, 5).value = matchC: ws.Cells(row, 6).value = matchD: ws.Cells(row, 7).value = fuzzyScoreD
ws.Cells(row, 8).value = matchE: ws.Cells(row, 9).value = fuzzyScoreE: ws.Cells(row, 10).value = matchF
ws.Cells(row, 11).value = matchG
ws.Cells(row, 12).value = CleanForLog(mainData(mainIdx, 3)): ws.Cells(row, 13).value = CleanForLog(compData(compIdx, 3))
ws.Cells(row, 14).value = CleanForLog(mainData(mainIdx, 4)): ws.Cells(row, 15).value = CleanForLog(compData(compIdx, 4))
ws.Cells(row, 16).value = CleanForLog(mainData(mainIdx, 5)): ws.Cells(row, 17).value = CleanForLog(compData(compIdx, 5))
ws.Cells(row, 18).value = CleanForLog(mainData(mainIdx, 6)): ws.Cells(row, 19).value = CleanForLog(compData(compIdx, 6))
ws.Cells(row, 20).value = CleanForLog(mainData(mainIdx, 7)): ws.Cells(row, 21).value = CleanForLog(compData(compIdx, 7))
If LCase(section) = "new-items" Then ws.Cells(row, 22).value = CleanForLog(mainData(mainIdx, 14))
On Error GoTo 0
End Sub
Private Function FindLastRow(ByVal ws As Worksheet, ByVal useTotal As Boolean, ByRef logMessage As String) As Long
On Error Resume Next
Dim foundRow As Long
If useTotal Then
Dim findTotalCell As Range: Set findTotalCell = ws.Columns("C").Find(What:="Total", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False, SearchOrder:=xlyRows, SearchDirection:=xlPrevious)
If Not findTotalCell Is Nothing Then foundRow = findTotalCell.row - 1: logMessage = "Main Sheet End Row: Found 'Total' in C" & findTotalCell.row & ". Processing until row " & foundRow & "."
End If
If foundRow = 0 Then
foundRow = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).row
If useTotal Then logMessage = "Main Sheet End Row: 'Total' not in Col C. Using last cell: Row " & foundRow & "." Else logMessage = "Comparison Sheet End Row: Last cell with data: Row " & foundRow & "."
End If
If foundRow = 0 Then foundRow = 1
FindLastRow = foundRow
On Error GoTo 0
End Function
Private Function FindNewItemsStartRow(ByVal ws As Worksheet, ByVal lastRow As Long) As Long
Dim cell As Range
Dim sanText As String
Const NEW_ITEMS_SAN As String = "NEWITEMS"
FindNewItemsStartRow = 0
If lastRow < 8 Then Exit Function
On Error Resume Next
' --- Primary Method: Look for "NEW ITEMS" in Column D ---
For Each cell In ws.Range("D8:D" & lastRow).Cells
sanText = AggressiveSanitize(cell.value)
If InStr(1, sanText, NEW_ITEMS_SAN, vbTextCompare) > 0 Then
FindNewItemsStartRow = cell.row
Exit Function ' Found it, we are done.
End If
Next cell
' --- Secondary Method: If primary failed, look for "New-" prefix in Column A's DISPLAYED TEXT ---
If FindNewItemsStartRow = 0 Then
For Each cell In ws.Range("A8:A" & lastRow).Cells
If Left(UCase(Trim(cell.text)), 4) = "NEW-" Then
FindNewItemsStartRow = cell.row
Exit Function ' Found it via secondary method, we are done.
End If
Next cell
End If
On Error GoTo 0
End Function
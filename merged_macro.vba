'================================================================================
' NEW COMPARISON MACRO AND HELPERS
' Revised to compare two workbooks, sheet by sheet.
'================================================================================

' This is the main macro you will run to start the comparison process.
' It assumes THIS WORKBOOK is the Reference/Source file.
Public Sub RunWorkbookComparison()
' --- File Selection ---
Dim refWB As Workbook, targetWB As Workbook
Dim targetPath As Variant

Set refWB = ThisWorkbook ' The Reference workbook is the one this code is in.

MsgBox "This macro will compare the active workbook ('" & refWB.Name & "') as the Reference." & vbCrLf & vbCrLf & "Please select the Target (Comparison) workbook.", vbInformation, "Select Target File"
targetPath = Application.GetOpenFilename("Excel Files (*.xls*), *.xls*", , "Please select the Target (Comparison) file")
If targetPath = False Then Exit Sub ' User cancelled

If refWB.FullName = CStr(targetPath) Then
MsgBox "The Target file cannot be the same as this Reference file. Please run the macro again and select a different file.", vbCritical, "Files are Identical"
Exit Sub
End If

' --- Application Setup ---
Application.ScreenUpdating = False: Application.DisplayAlerts = False: Application.Calculation = xlCalculationManual
On Error GoTo ErrorHandler

' Reference workbook is already open.
Set targetWB = Workbooks.Open(targetPath, ReadOnly:=False)

' --- Main Loop ---
Dim successLog As String, skippedLog As String
Dim refSheet As Worksheet, targetSheet As Worksheet, tempSheet As Worksheet
Dim normalizedRefName As String, normalizedTargetName As String

For Each refSheet In refWB.Worksheets
Set targetSheet = Nothing ' Reset for each loop
normalizedRefName = NormalizeSheetName(refSheet.Name)

For Each tempSheet In targetWB.Worksheets
normalizedTargetName = NormalizeSheetName(tempSheet.Name)
If normalizedRefName = normalizedTargetName Then
Set targetSheet = tempSheet
Exit For ' Found match, stop searching
End If
Next tempSheet

If targetSheet Is Nothing Then
skippedLog = skippedLog & vbCrLf & " - Sheet '" & refSheet.Name & "' (Reason: No matching sheet found in Target workbook)"
Else
Call PerformRowByRowComparison(refSheet, targetSheet)
successLog = successLog & vbCrLf & " - Sheet '" & refSheet.Name & "'"
End If
Next refSheet

Cleanup:
If Not targetWB Is Nothing Then targetWB.Close SaveChanges:=True
Application.Calculation = xlCalculationAutomatic: Application.DisplayAlerts = True: Application.ScreenUpdating = True

Dim report As String
report = "Comparison process completed." & vbCrLf & vbCrLf
If successLog <> "" Then report = report & "Successfully processed and compared sheets:" & successLog & vbCrLf & vbCrLf
If skippedLog <> "" Then report = report & "Skipped sheets:" & skippedLog
MsgBox report, vbInformation, "Comparison Summary"
Exit Sub

ErrorHandler:
MsgBox "A critical error occurred: " & vbCrLf & Err.Description, vbCritical, "Macro Terminated"
GoTo Cleanup
End Sub


Private Sub PerformRowByRowComparison(ByVal refSheet As Worksheet, ByVal targetSheet As Worksheet)
' --- Phase 1: Setup and Initialization ---
Dim summaryWS As Worksheet, detailWS As Worksheet
Dim targetWB As Workbook: Set targetWB = targetSheet.Parent
Application.DisplayAlerts = False
On Error Resume Next
targetWB.Sheets("Summary_Log_" & refSheet.Name).Delete
targetWB.Sheets("Detailed_Log_" & refSheet.Name).Delete
targetWB.Sheets("_Debug_Section_Map").Delete
On Error GoTo 0
Application.DisplayAlerts = True

Set summaryWS = targetWB.Sheets.Add(After:=targetSheet): summaryWS.Name = "Summary_Log_" & refSheet.Name
Set detailWS = targetWB.Sheets.Add(After:=summaryWS): detailWS.Name = "Detailed_Log_" & refSheet.Name

Dim summaryHeaders, detailHeaders As Variant
summaryHeaders = Array("Ref Row", "Target Row", "Section", "Final Status", "Main Value (T or M)", "Comp Value (M)", "Secondary Check", "Notes")
detailHeaders = Array("Ref Row", "Target Row", "Section", "Action", "C Match?", "D Match?", "D Score", "E Match?", "E Score", "F Match?", "G Match?/N vs G Match?", _
"Main (C) Raw", "Comp (C) Raw", "Main (D) Raw", "Comp (D) Raw", "Main (E) Raw", "Comp (E) Raw", _
"Main (F) Raw", "Comp (F) Raw", "Main (G) Raw", "Comp (G) Raw", "Main (N) Raw")

' --- Phase 2: Load Data and Map Target Sections ---
Dim refBounds As Object, targetBounds As Object
Set refBounds = FindReferenceSheetBoundaries(refSheet)
Dim refStartRow As Long: refStartRow = refBounds("StartRow")
Dim refEndRow As Long: refEndRow = refBounds("LastRow")
Dim refNewItemsStartRow As Long: refNewItemsStartRow = refBounds("NewItemsRow")

Set targetBounds = FindTargetSheetBoundaries(targetSheet)
Dim targetStartRow As Long: targetStartRow = targetBounds("StartRow")
Dim targetEndRow As Long: targetEndRow = targetBounds("LastRow")
Dim targetNewItemsStartRow As Long: targetNewItemsStartRow = targetBounds("NewItemsRow")

If refEndRow < refStartRow Or targetStartRow = 0 Or targetEndRow < targetStartRow Then Exit Sub

Dim projectType As String: projectType = GetProjectType(targetSheet.Name)
Dim sectionHeaders As Variant: sectionHeaders = GetSectionHeaders(projectType)
Dim compSectionMap As Object
Set compSectionMap = MapSheetSections(targetSheet, sectionHeaders, targetStartRow, targetEndRow)
Call CreateDebugMapSheet(targetSheet, sectionHeaders, compSectionMap) ' For user debugging

Dim copyMap As Object: Set copyMap = CreateObject("Scripting.Dictionary")
Call SetupDynamicCopyColumns(copyMap, targetSheet, targetStartRow, summaryWS)

'--- CORRECT ORDER OF OPERATIONS ---
' 1. Perform structural changes that affect formulas
Call PerformStructuralChanges(refSheet, targetSheet, copyMap, targetStartRow)
' 2. Immediately rebuild formulas that were broken by the column insertions
Call ModifySummationFormulas(refSheet, copyMap, refStartRow, refEndRow)
Call ModifySubtractionFormulas(refSheet, copyMap, refStartRow, refEndRow)

'--- Sheet Formatting and Data Loading ---
With summaryWS
.Range("A1").value = "Reference Sheet ('" & refSheet.Name & "') Boundaries: Start=" & refStartRow & ", NewItems=" & IIf(refNewItemsStartRow > 0, refNewItemsStartRow, "N/A") & ", End=" & refEndRow
.Range("A2").value = "Target Sheet ('" & targetSheet.Name & "') Boundaries: Start=" & targetStartRow & ", NewItems=" & IIf(targetNewItemsStartRow > 0, targetNewItemsStartRow, "N/A") & ", End=" & targetEndRow
.Range("A1:H1").Merge: .Range("A2:H2").Merge: .Range("A1:A2").Font.Italic = True
.Range("A4").Resize(1, UBound(summaryHeaders) + 1).value = summaryHeaders
.Columns("A:H").NumberFormat = "@"
End With
detailWS.Range("A1").Resize(1, UBound(detailHeaders) + 1).value = detailHeaders
detailWS.Columns("A:C").NumberFormat = "@": detailWS.Columns("G").NumberFormat = "0.000": detailWS.Columns("I").NumberFormat = "0.000"

SafeClearContents refSheet.Range("P" & refStartRow & ":P" & refEndRow)
SafeClearContents refSheet.Range("T" & refStartRow & ":T" & refEndRow)
targetSheet.Range("A" & targetStartRow & ":DA" & targetEndRow).Interior.ColorIndex = 0

' 3. Now, load all data into memory for comparison.
Dim refData As Variant, targetData As Variant
refData = refSheet.Range("A" & refStartRow & ":DA" & refEndRow).Value2
targetData = targetSheet.Range("A" & targetStartRow & ":DA" & targetEndRow).Value2

' --- Algorithm Variables ---
Dim summaryRow As Long: summaryRow = 5
Dim detailRow As Long: detailRow = 2
Dim compRowsUsed As Object: Set compRowsUsed = CreateObject("Scripting.Dictionary")
Dim mainRowsUsed As Object: Set mainRowsUsed = CreateObject("Scripting.Dictionary")
Dim mainBookmarkIdx As Long: mainBookmarkIdx = 1

' === LOGIC PHASE 1: Process all STANDARD sections (TARGET-DRIVEN) ===
Dim sortedSectionKeys As Variant: sortedSectionKeys = GetSortedSectionKeys(compSectionMap)
Dim currentSectionKey As Variant, section As String, mainSearchIdx As Long, compTryIdx As Long

For Each currentSectionKey In sortedSectionKeys
section = CStr(currentSectionKey)
If LCase(section) <> "new-items" Then
Dim sectionStartIdx As Long: sectionStartIdx = compSectionMap(section)("StartRow") - targetStartRow + 1
Dim sectionEndIdx As Long: sectionEndIdx = compSectionMap(section)("EndRow") - targetStartRow + 1

For compTryIdx = sectionStartIdx To sectionEndIdx
If Not compRowsUsed.Exists(compTryIdx) Then
For mainSearchIdx = mainBookmarkIdx To UBound(refData, 1)
If refNewItemsStartRow > 0 And (mainSearchIdx + refStartRow - 1) >= refNewItemsStartRow Then Exit For
If Not mainRowsUsed.Exists(mainSearchIdx) Then
Dim currentMainRow As Long: currentMainRow = refStartRow + mainSearchIdx - 1
Dim currentCompRow As Long: currentCompRow = targetStartRow + compTryIdx - 1
Dim matchC As Boolean, matchD As Boolean, matchE As Boolean, matchF As Boolean, matchG As Boolean
Dim fuzzyScoreD As Double, fuzzyScoreE As Double

matchC = TextValuesMatch(refData(mainSearchIdx, 3), targetData(compTryIdx, 3))
matchD = FuzzyAndEmptyMatch(refData(mainSearchIdx, 4), targetData(compTryIdx, 4), fuzzyScoreD)
matchE = FuzzyAndEmptyMatch(refData(mainSearchIdx, 5), targetData(compTryIdx, 5), fuzzyScoreE)
matchF = NumericValuesMatch(refData(mainSearchIdx, 6), targetData(compTryIdx, 6), 0.001)
matchG = NumericValuesMatch(refData(mainSearchIdx, 7), targetData(compTryIdx, 7), 0.01)

LogDetailLine detailWS, detailRow, currentMainRow, currentCompRow, section, matchC, matchD, fuzzyScoreD, matchE, fuzzyScoreE, matchF, matchG, refData, targetData, mainSearchIdx, compTryIdx
detailRow = detailRow + 1

If matchC And matchD And matchE And matchF And matchG Then
Dim mainValT, compValM, secCheck
mainValT = refData(mainSearchIdx, 20): compValM = targetData(compTryIdx, 13)
If NumericValuesMatch(mainValT, compValM, 0.01) Then secCheck = "T vs M MATCH" Else secCheck = "T vs M MISMATCH"

summaryWS.Cells(summaryRow, 1).value = CStr(currentMainRow): summaryWS.Cells(summaryRow, 2).value = CStr(currentCompRow)
summaryWS.Cells(summaryRow, 3).value = section: summaryWS.Cells(summaryRow, 4).value = "Full Match"
summaryWS.Cells(summaryRow, 5).value = CleanForLog(mainValT): summaryWS.Cells(summaryRow, 6).value = CleanForLog(compValM)
summaryWS.Cells(summaryRow, 7).value = secCheck: summaryRow = summaryRow + 1

targetSheet.Rows(currentCompRow).Interior.Color = RGB(220, 255, 220)
Call ExecuteDataCopy(refSheet, targetData, currentMainRow, compTryIdx, copyMap, False)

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
If compSectionMap.Exists("NEW-ITEMS") And refNewItemsStartRow > 0 And targetNewItemsStartRow > 0 Then
For mainSearchIdx = (refNewItemsStartRow - refStartRow + 1) To UBound(refData, 1)
If IsValidDataRow(refData, mainSearchIdx, "New-Items") And Not mainRowsUsed.Exists(mainSearchIdx) Then
Dim NI_foundMatch As Boolean: NI_foundMatch = False
Dim potentialMatches As Object: Set potentialMatches = CreateObject("Scripting.Dictionary")
Dim bestMatchIndex As Long: bestMatchIndex = -1: Dim lowestDifference As Double: lowestDifference = -1

For compTryIdx = (targetNewItemsStartRow - targetStartRow + 1) To UBound(targetData, 1)
If Not compRowsUsed.Exists(compTryIdx) Then
Dim matchD_NI As Boolean, matchE_NI As Boolean, matchN_G As Boolean, fuzzyScore_D_NI As Double, fuzzyScore_E_NI As Double
matchD_NI = FuzzyAndEmptyMatch(refData(mainSearchIdx, 4), targetData(compTryIdx, 4), fuzzyScore_D_NI)
matchE_NI = FuzzyAndEmptyMatch(refData(mainSearchIdx, 5), targetData(compTryIdx, 5), fuzzyScore_E_NI)
matchN_G = NumericValuesMatch(refData(mainSearchIdx, 14), targetData(compTryIdx, 7), 0.01)

If matchD_NI And matchE_NI And matchN_G Then
On Error Resume Next
potentialMatches(compTryIdx) = Abs(CDbl(CleanForLog(refData(mainSearchIdx, 13), True)) - CDbl(CleanForLog(targetData(compTryIdx, 13), True)))
On Error GoTo 0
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
mainValM_NI = refData(mainSearchIdx, 13): compValM_NI = targetData(bestMatchIndex, 13)
currentCompRowFinal = targetStartRow + bestMatchIndex - 1
Dim currentMainRowNI As Long: currentMainRowNI = refStartRow + mainSearchIdx - 1
If NumericValuesMatch(mainValM_NI, compValM_NI, 0.01) Then secCheckNI = "M vs M MATCH" Else secCheckNI = "M vs M MISMATCH (Diff: " & lowestDifference & ")"
summaryWS.Cells(summaryRow, 1).value = CStr(currentMainRowNI): summaryWS.Cells(summaryRow, 2).value = CStr(currentCompRowFinal): summaryWS.Cells(summaryRow, 3).value = "New-Items"
summaryWS.Cells(summaryRow, 4).value = "Full Match (Best)": summaryWS.Cells(summaryRow, 7).value = secCheckNI
summaryWS.Cells(summaryRow, 5).value = CleanForLog(mainValM_NI): summaryWS.Cells(summaryRow, 6).value = CleanForLog(compValM_NI)
targetSheet.Rows(currentCompRowFinal).Interior.Color = RGB(220, 230, 255)
Call ExecuteDataCopy(refSheet, targetData, currentMainRowNI, bestMatchIndex, copyMap, True)
End If
End If
Next mainSearchIdx
End If

' === LOGIC PHASE 3: Log all remaining UNMATCHED Main Sheet items ===
For mainSearchIdx = 1 To UBound(refData, 1)
If Not mainRowsUsed.Exists(mainSearchIdx) Then
Dim currentMainRowUM As Long: currentMainRowUM = refStartRow + mainSearchIdx - 1
If refNewItemsStartRow = 0 Then refNewItemsStartRow = refEndRow + 10
Dim logSection As String
If currentMainRowUM >= refNewItemsStartRow Then logSection = "New-Items" Else logSection = "Standard"

If IsValidDataRow(refData, mainSearchIdx, logSection) Then
Dim mainVal As Variant
If logSection = "New-Items" Then mainVal = refData(mainSearchIdx, 13) Else mainVal = refData(mainSearchIdx, 20)
Dim note As String
If Not IsError(mainVal) And IsNumeric(mainVal) And CDbl(mainVal) > 0 Then refSheet.Rows(currentMainRowUM).Interior.Color = vbYellow: note = "Highlighted Yellow"
summaryWS.Cells(summaryRow, 1).value = CStr(currentMainRowUM)
summaryWS.Cells(summaryRow, 3).value = "Unmatched": summaryWS.Cells(summaryRow, 4).value = "No Match Found"
summaryWS.Cells(summaryRow, 5).value = CleanForLog(mainVal): summaryWS.Cells(summaryRow, 8).value = note
summaryRow = summaryRow + 1
End If
End If
Next mainSearchIdx

summaryWS.Columns.AutoFit: detailWS.Columns.AutoFit
End Sub

'================================================================================
' --- DYNAMIC COPYING, STRUCTURAL CHANGES, and FORMULA MODIFICATION ---
'================================================================================
Private Sub SetupDynamicCopyColumns(ByVal copyMap As Object, ByVal targetSheet As Worksheet, ByVal targetStartRow As Long, ByVal summaryWS As Worksheet)
Dim headerRow As Long: headerRow = targetStartRow - 1
If headerRow <= 0 Then Exit Sub

Dim markers As Variant: markers = Array("(10)", "(12)", "(12-2)", "(12-3)", "(14)")
Dim marker As Variant, colIndex As Integer, cellText As String

For Each marker In markers
For colIndex = 1 To 105
cellText = Trim(CStr(targetSheet.Cells(headerRow, colIndex).value))
If cellText = marker Then
copyMap(CStr(marker)) = colIndex
Exit For
End If
Next colIndex
Next marker

Dim missingMarkers As String: missingMarkers = ""
If Not copyMap.Exists("(10)") Then missingMarkers = missingMarkers & "(10), "
If Not copyMap.Exists("(12)") Then missingMarkers = missingMarkers & "(12), "
If Not copyMap.Exists("(12-2)") Then missingMarkers = missingMarkers & "(12-2), "
If Not copyMap.Exists("(12-3)") Then missingMarkers = missingMarkers & "(12-3), "
' Note: We don't warn if (14) is missing, as it's optional for the summation logic.

If missingMarkers <> "" Then
missingMarkers = Left(missingMarkers, Len(missingMarkers) - 2)
With summaryWS.Range("A3")
.value = "NOTICE: The following header markers were not found. No data/columns will be processed for them: " & missingMarkers
.Font.Bold = True: .Interior.Color = vbYellow: .Parent.Range("A3:H3").Merge: .Rows.AutoFit
End With
Else
summaryWS.Range("A3").value = "Success: All copy markers were found in the Target sheet header row."
End If
End Sub

Private Sub PerformStructuralChanges(ByVal refSheet As Worksheet, ByVal targetSheet As Worksheet, ByVal copyMap As Object, ByVal targetStartRow As Long)
Application.ScreenUpdating = False
Dim lastInsertedCol As Long: lastInsertedCol = 22 ' Start at Column V
Dim headerText As String, headerRow As Long: headerRow = targetStartRow - 2
Dim headerCell As Range

If copyMap.Exists("(12)") Then
Set headerCell = targetSheet.Cells(headerRow, copyMap("(12)"))
headerText = headerCell.MergeArea.Cells(1, 1).value
refSheet.Range("T5").value = headerText
End If

If copyMap.Exists("(12-2)") Then
Set headerCell = targetSheet.Cells(headerRow, copyMap("(12-2)"))
headerText = headerCell.MergeArea.Cells(1, 1).value

refSheet.Columns("T:U").Copy
refSheet.Columns(lastInsertedCol).Insert Shift:=xlToRight
Application.CutCopyMode = False
refSheet.Cells(5, lastInsertedCol).value = headerText
copyMap("(12-2)_DestCol") = lastInsertedCol
lastInsertedCol = lastInsertedCol + 2
End If

If copyMap.Exists("(12-3)") Then
Set headerCell = targetSheet.Cells(headerRow, copyMap("(12-3)"))
headerText = headerCell.MergeArea.Cells(1, 1).value

refSheet.Columns("T:U").Copy
refSheet.Columns(lastInsertedCol).Insert Shift:=xlToRight
Application.CutCopyMode = False
refSheet.Cells(5, lastInsertedCol).value = headerText
copyMap("(12-3)_DestCol") = lastInsertedCol
lastInsertedCol = lastInsertedCol + 2
End If

copyMap("TotalColsInserted") = (lastInsertedCol - 22)
Application.ScreenUpdating = True
End Sub

Private Sub ModifySummationFormulas(ByVal refSheet As Worksheet, ByVal copyMap As Object, ByVal startRow As Long, ByVal endRow As Long)
Dim totalColsInserted As Long
On Error Resume Next
totalColsInserted = CLng(copyMap("TotalColsInserted"))
If Err.Number <> 0 Or totalColsInserted = 0 Then Exit Sub
On Error GoTo 0

Dim sumColIndex As Long: sumColIndex = 25 + totalColsInserted
Dim originalWIndex As Long: originalWIndex = 23 + totalColsInserted
Dim i As Long

For i = startRow To endRow
On Error Resume Next
Dim newFormula As String

newFormula = "=SUM(" & _
refSheet.Cells(i, "Q").Address(False, False) & "," & _
refSheet.Cells(i, "S").Address(False, False) & "," & _
refSheet.Cells(i, "U").Address(False, False) & "," & _
refSheet.Cells(i, originalWIndex).Address(False, False)

If copyMap.Exists("(12-2)_DestCol") Then
newFormula = newFormula & "," & refSheet.Cells(i, copyMap("(12-2)_DestCol") + 1).Address(False, False)
End If
If copyMap.Exists("(12-3)_DestCol") Then
newFormula = newFormula & "," & refSheet.Cells(i, copyMap("(12-3)_DestCol") + 1).Address(False, False)
End If

newFormula = newFormula & ")"

refSheet.Cells(i, sumColIndex).Formula = newFormula
On Error GoTo 0
Next i
End Sub

Private Sub ModifySubtractionFormulas(ByVal refSheet As Worksheet, ByVal copyMap As Object, ByVal startRow As Long, ByVal endRow As Long)
Dim totalColsInserted As Long
On Error Resume Next
totalColsInserted = CLng(copyMap("TotalColsInserted"))
If Err.Number <> 0 Then Exit Sub
On Error GoTo 0

Dim finalDestCol As Long: finalDestCol = 22 + totalColsInserted
Dim finalSourceXCol As Long: finalSourceXCol = 24 + totalColsInserted
Dim i As Long

For i = startRow To endRow
On Error Resume Next
Dim newFormula As String

newFormula = "=" & refSheet.Cells(i, finalSourceXCol).Address(False, False) & _
"-" & refSheet.Cells(i, "P").Address(False, False) & _
"-" & refSheet.Cells(i, "R").Address(False, False) & _
"-" & refSheet.Cells(i, "T").Address(False, False)

If copyMap.Exists("(12-2)_DestCol") Then
newFormula = newFormula & "-" & refSheet.Cells(i, copyMap("(12-2)_DestCol")).Address(False, False)
End If
If copyMap.Exists("(12-3)_DestCol") Then
newFormula = newFormula & "-" & refSheet.Cells(i, copyMap("(12-3)_DestCol")).Address(False, False)
End If

refSheet.Cells(i, finalDestCol).Formula = newFormula
On Error GoTo 0
Next i
End Sub

Private Sub ExecuteDataCopy(ByVal refSheet As Worksheet, ByVal targetData As Variant, ByVal refRow As Long, ByVal targetIdx As Long, ByVal copyMap As Object, ByVal isNewItems As Boolean)
    Dim destCell As Range
    Dim srcCol As Long, destCol As Long
    Dim val14 As Double
    val14 = 0 ' Default to zero

    ' --- Get the value from column (14), if it exists. Treat blank/non-numeric as 0. ---
    If copyMap.Exists("(14)") Then
        Dim rawVal14 As Variant
        rawVal14 = targetData(targetIdx, copyMap("(14)"))
        If IsNumeric(rawVal14) Then
            val14 = CDbl(rawVal14)
        End If
    End If

    ' --- Handle column (10) separately as it is never part of the summation ---
    If copyMap.Exists("(10)") Then
        srcCol = copyMap("(10)")
        Set destCell = refSheet.Cells(refRow, "P")
        If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = CleanForLog(targetData(targetIdx, srcCol)) Else destCell.value = CleanForLog(targetData(targetIdx, srcCol))
    End If

    ' --- Handle prioritized summation for (12-3), (12-2), and (12) ---
    Dim val As Double

    If copyMap.Exists("(12-3)_DestCol") Then
        srcCol = copyMap("(12-3)"): destCol = copyMap("(12-3)_DestCol")
        If IsNumeric(targetData(targetIdx, srcCol)) Then val = CDbl(targetData(targetIdx, srcCol)) Else val = 0
        Set destCell = refSheet.Cells(refRow, destCol)
        If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = val + val14 Else destCell.value = val + val14

        ' Since (12-3) is the highest priority, we must now write the other values WITHOUT val14.
        val14 = 0
    End If

    If copyMap.Exists("(12-2)_DestCol") Then
        srcCol = copyMap("(12-2)"): destCol = copyMap("(12-2)_DestCol")
        If IsNumeric(targetData(targetIdx, srcCol)) Then val = CDbl(targetData(targetIdx, srcCol)) Else val = 0
        Set destCell = refSheet.Cells(refRow, destCol)
        If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = val + val14 Else destCell.value = val + val14

        ' If (12-2) was the summation target, ensure lower priority columns don't also add val14.
        If val14 <> 0 Then val14 = 0
    End If

    If copyMap.Exists("(12)") Then
        srcCol = copyMap("(12)")
        If IsNumeric(targetData(targetIdx, srcCol)) Then val = CDbl(targetData(targetIdx, srcCol)) Else val = 0
        Set destCell = refSheet.Cells(refRow, "T")
        If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = val + val14 Else destCell.value = val + val14
    End If

    ' --- Handle New-Items specific copy ---
    If isNewItems Then
        Set destCell = refSheet.Cells(refRow, "J")
        If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = CleanForLog(targetData(targetIdx, 9)) Else destCell.value = CleanForLog(targetData(targetIdx, 9))
    End If
End Sub

'================================================================================
' --- BOUNDARY AND SECTION IDENTIFICATION HELPERS ---
'================================================================================
Private Function FindReferenceSheetBoundaries(ByVal ws As Worksheet) As Object
Dim boundariesDict As Object: Set boundariesDict = CreateObject("Scripting.Dictionary")
boundariesDict("StartRow") = 8
Dim findTotalCell As Range, lastRow As Long
On Error Resume Next
Set findTotalCell = ws.Columns("C").Find(What:="Total", LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
If Not findTotalCell Is Nothing Then lastRow = findTotalCell.row - 1 Else lastRow = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).row
If lastRow <= 0 Then lastRow = ws.Rows.Count
On Error GoTo 0
boundariesDict("LastRow") = lastRow
Dim cell As Range, newItemsRow As Long: newItemsRow = 0
For Each cell In ws.Range("D" & boundariesDict("StartRow") & ":D" & lastRow)
If NormalizeStringForSearch(CStr(cell.value)) = "NEWITEMS" Then
newItemsRow = cell.row
Exit For
End If
Next cell
boundariesDict("NewItemsRow") = newItemsRow
Set FindReferenceSheetBoundaries = boundariesDict
End Function

Private Function FindTargetSheetBoundaries(ByVal ws As Worksheet) As Object
Dim boundariesDict As Object: Set boundariesDict = CreateObject("Scripting.Dictionary")
Dim lastRow As Long, startRow As Long, newItemsRow As Long
Dim findThreeCell As Range
Set findThreeCell = ws.Columns("D").Find(What:="(3)", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=True)
If Not findThreeCell Is Nothing Then startRow = findThreeCell.row + 1 Else startRow = 0
boundariesDict("StartRow") = startRow

If startRow = 0 Then
boundariesDict("LastRow") = 0: boundariesDict("NewItemsRow") = 0
Set FindTargetSheetBoundaries = boundariesDict
Exit Function
End If

lastRow = 0
Dim cell As Range
On Error Resume Next
For Each cell In ws.Range("B" & startRow & ":B" & ws.UsedRange.Rows.Count)
If InStr(1, NormalizeStringForSearch(CStr(cell.value)), "TOTALAMO") > 0 And cell.MergeCells And cell.MergeArea.Cells(1, 1).Address = cell.Address And cell.MergeArea.Column = 2 And cell.MergeArea.Columns.Count >= 3 Then
lastRow = cell.row - 1: Exit For
End If
Next cell
On Error GoTo 0
If lastRow = 0 Then
For Each cell In ws.Range("D" & ws.UsedRange.Rows.Count & ":D" & startRow).Cells
If InStr(1, NormalizeStringForSearch(CStr(cell.value)), "TOTALAMO") > 0 And Not cell.MergeCells Then lastRow = cell.row - 1: Exit For
Next cell
End If
If lastRow = 0 Then lastRow = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).row
boundariesDict("LastRow") = lastRow
newItemsRow = 0
For Each cell In ws.Range("D" & startRow & ":D" & lastRow)
If NormalizeStringForSearch(CStr(cell.value)) = "NEWITEMS" Then
newItemsRow = cell.row + 1
Exit For
End If
Next cell
boundariesDict("NewItemsRow") = newItemsRow
Set FindTargetSheetBoundaries = boundariesDict
End Function

'================================================================================
' --- CORE LOGIC & COMPARISON HELPERS ---
'================================================================================
Private Sub SafeClearContents(ByVal targetRange As Range)
Dim cell As Range: Application.DisplayAlerts = False
On Error Resume Next
For Each cell In targetRange
If cell.MergeCells Then cell.MergeArea.ClearContents Else cell.ClearContents
Next cell
On Error GoTo 0
Application.DisplayAlerts = True
End Sub

Private Function NormalizeSheetName(ByVal sheetName As String) As String
Dim parts As Variant: parts = Split(sheetName, "-")
Dim i As Integer
For i = LBound(parts) To UBound(parts)
If IsNumeric(parts(i)) Then parts(i) = CStr(CLng(parts(i)))
Next i
NormalizeSheetName = Join(parts, "-")
End Function

Private Function NormalizeStringForSearch(ByVal value As Variant) As String
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then NormalizeStringForSearch = "": Exit Function
Dim result As String, i As Long, charCode As Integer, text As String
result = "": text = UCase(CStr(value))
For i = 1 To Len(text)
charCode = AscW(Mid(text, i, 1))
If (charCode >= 65 And charCode <= 90) Or (charCode >= 48 And charCode <= 57) Then result = result & ChrW(charCode)
Next i
NormalizeStringForSearch = result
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
Do While InStr(result, "  ") > 0: result = Replace(result, "  ", " "): Loop
result = UCase(Trim(result))
If Right(result, 4) = " NO S" Then result = Left(result, Len(result) - 4) & "NO"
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
Do While InStr(result, "  ") > 0: result = Replace(result, "  ", " "): Loop
result = Trim(result)
If result = "NOS" Then result = "NO"
ExtractLettersOnly = result
End Function

Private Function ExtractAndSortNumbers(ByVal value As Variant) As String
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then ExtractAndSortNumbers = "": Exit Function
Dim numList As Object: Set numList = CreateObject("System.Collections.ArrayList")
Dim i As Long, currentNum As String: currentNum = ""
Dim text As String: text = Replace(CStr(value), ",", ".") & " "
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
ElseIf IsNumeric(val1) And IsNumeric(val2) Then
If Abs(CDbl(val1) - CDbl(val2)) <= tolerance Then NumericValuesMatch = True
End If
End Function

Private Function TextValuesMatch(ByVal val1 As Variant, ByVal val2 As Variant) As Boolean
On Error Resume Next: TextValuesMatch = False
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then TextValuesMatch = True: Exit Function
Dim sanVal1 As String: sanVal1 = SanitizeTextForCompare(val1)
Dim sanVal2 As String: sanVal2 = SanitizeTextForCompare(val2)
If sanVal1 = sanVal2 Then TextValuesMatch = True
End Function

Private Function FuzzyAndEmptyMatch(ByVal val1 As Variant, ByVal val2 As Variant, ByRef outScore As Double) As Boolean
outScore = 0: FuzzyAndEmptyMatch = False
On Error Resume Next
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then
FuzzyAndEmptyMatch = True: outScore = 1: Exit Function
End If
Dim letters1 As String: letters1 = ExtractLettersOnly(val1)
Dim letters2 As String: letters2 = ExtractLettersOnly(val2)
outScore = FuzzyMatchWords(letters1, letters2)
If outScore >= 0.85 Then
Dim numbers1 As String: numbers1 = ExtractAndSortNumbers(val1)
Dim numbers2 As String: numbers2 = ExtractAndSortNumbers(val2)
If numbers1 = numbers2 Then
FuzzyAndEmptyMatch = True
Else
If InStr(1, letters1, "RAFT FOUNDATIONS", vbTextCompare) > 0 Then
Dim case1 As Boolean: case1 = (numbers1 = "3-15" And numbers2 = "1.5-3")
Dim case2 As Boolean: case2 = (numbers1 = "1.5-3" And numbers2 = "3-15")
If case1 Or case2 Then FuzzyAndEmptyMatch = True
End If
End If
End If
End Function

Private Sub LogDetailLine(ByVal ws As Worksheet, ByVal row As Long, ByVal refRowNum As Long, ByVal targetRowNum As Long, _
ByVal section As String, ByVal matchC As Boolean, ByVal matchD As Boolean, ByVal fuzzyScoreD As Double, ByVal matchE As Boolean, ByVal fuzzyScoreE As Double, ByVal matchF As Boolean, ByVal matchG As Boolean, _
ByVal mainData As Variant, ByVal compData As Variant, ByVal mainIdx As Long, ByVal compIdx As Long)
On Error Resume Next
ws.Cells(row, 1).value = CStr(refRowNum): ws.Cells(row, 2).value = CStr(targetRowNum)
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

Private Function FindNewItemsStartRow(ByVal ws As Worksheet, ByVal lastRow As Long) As Long
Dim cell As Range
Dim sanText As String
Const NEW_ITEMS_SAN As String = "NEWITEMS"
FindNewItemsStartRow = 0
If lastRow < 8 Then Exit Function
On Error Resume Next
For Each cell In ws.Range("D8:D" & lastRow).Cells
sanText = AggressiveSanitize(cell.value)
If InStr(1, sanText, NEW_ITEMS_SAN, vbTextCompare) > 0 Then
FindNewItemsStartRow = cell.row
Exit Function
End If
Next cell
If FindNewItemsStartRow = 0 Then
For Each cell In ws.Range("A8:A" & lastRow).Cells
If Left(UCase(Trim(cell.Text)), 4) = "NEW-" Then
FindNewItemsStartRow = cell.row
Exit Function
End If
Next cell
End If
On Error GoTo 0
End Function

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
If Trim(CStr(cell.value)) <> "" And IsEmpty(cell.Offset(0, -1).value) And IsEmpty(cell.Offset(0, 1).value) Then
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
Case "12B": GetSectionHeaders = Array("MAIN BUILDING STRUCTURAL & ARCHITECTURAL WORK", "SANITARY WORKS - MAIN BUILDING", "ELECTRICAL WORKS - MAIN BUILDING", "MECHANICAL WORK - MAIN BUILDING", "SANITARY SERVICE ROOM - STRUCTURAL & ARCHITECTURAL WORK", "GUARD BUILDING - STRUCTURAL & ARCHITECTURAL WORK", "SHADED WATER STORAGE TANK BASE AND ANNEX FENCE WORK", "YARD WORK", "EXTERNAL FENCE AND MAIN GATES WORK", "STUDENT BATHROOM/TANK ROOM/GUARD ROOM - SANITARY WORK", "STUDENT BATHROOM BUILDING:", "ELECTRICAL WORK - ROOM", "MECHANICAL WORK - ROOM", "NEW-ITEMS")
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
If Trim(CStr(cell.value)) <> "" And IsEmpty(cell.Offset(0, -1).value) And IsEmpty(cell.Offset(0, 1).value) Then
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

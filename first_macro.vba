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
' --- Phase 1: Setup Debug Sheets in Target Workbook ---
Dim summaryWS As Worksheet, detailWS As Worksheet
Dim targetWB As Workbook: Set targetWB = targetSheet.Parent

Application.DisplayAlerts = False
On Error Resume Next
targetWB.Sheets("Summary_Log_" & refSheet.Name).Delete
targetWB.Sheets("Detailed_Log_" & refSheet.Name).Delete
On Error GoTo 0
Application.DisplayAlerts = True

Set summaryWS = targetWB.Sheets.Add(After:=targetSheet)
summaryWS.Name = "Summary_Log_" & refSheet.Name
Set detailWS = targetWB.Sheets.Add(After:=summaryWS)
detailWS.Name = "Detailed_Log_" & refSheet.Name

Dim summaryHeaders, detailHeaders As Variant
summaryHeaders = Array("Ref Row", "Target Row", "Section", "Final Status", "Main Value (Ref-M)", "Comp Value (Target-M)", "Secondary Check", "Notes")
detailHeaders = Array("Ref Row", "Target Row", "Section", "Action", "C Match?", "D Match?", "D Score", "E Match?", "E Score", "F Match?", "J(Ref) vs I(Tgt) Match?", _
"Ref (C)", "Target (C)", "Ref (D)", "Target (D)", "Ref (E)", "Target (E)", _
"Ref (F)", "Target (F)", "Ref (J)", "Target (I)", "Ref (N)")

' --- Phase 2: Find Boundaries & Setup Dynamic Copying ---
Dim refBounds As Object, targetBounds As Object
Dim refStartRow As Long, refNewItemsRow As Long, refEndRow As Long
Dim targetStartRow As Long, targetNewItemsRow As Long, targetEndRow As Long

Set refBounds = FindReferenceSheetBoundaries(refSheet)
refStartRow = refBounds("StartRow"): refNewItemsRow = refBounds("NewItemsRow"): refEndRow = refBounds("LastRow")

Set targetBounds = FindTargetSheetBoundaries(targetSheet)
targetStartRow = targetBounds("StartRow"): targetNewItemsRow = targetBounds("NewItemsRow"): targetEndRow = targetBounds("LastRow")

If refEndRow < refStartRow Or targetStartRow = 0 Or targetEndRow < targetStartRow Then Exit Sub

Dim copyMap As Object: Set copyMap = CreateObject("Scripting.Dictionary")
Call SetupDynamicCopyColumns(copyMap, targetSheet, targetStartRow, summaryWS)

'--- STRUCTURAL AND FORMULA CHANGES ---
Call PerformStructuralChanges(refSheet, targetSheet, copyMap, targetStartRow)
Call ModifySummationFormulas(refSheet, copyMap, refStartRow, refEndRow)
Call ModifySubtractionFormulas(refSheet, copyMap, refStartRow, refEndRow)

With summaryWS
.Range("A1").value = "Reference Sheet ('" & refSheet.Name & "') Boundaries: Start=" & refStartRow & ", NewItems=" & IIf(refNewItemsRow > 0, refNewItemsRow, "N/A") & ", End=" & refEndRow
.Range("A2").value = "Target Sheet ('" & targetSheet.Name & "') Boundaries: Start=" & targetStartRow & ", NewItems=" & IIf(targetNewItemsRow > 0, targetNewItemsRow, "N/A") & ", End=" & targetEndRow
.Range("A1:H1").Merge: .Range("A2:H2").Merge: .Range("A1:A2").Font.Italic = True
.Range("A5").Resize(1, UBound(summaryHeaders) + 1).value = summaryHeaders
.Columns("A:D").NumberFormat = "@"
End With

detailWS.Range("A1").Resize(1, UBound(detailHeaders) + 1).value = detailHeaders
detailWS.Columns("A:C").NumberFormat = "@": detailWS.Columns("G").NumberFormat = "0.000": detailWS.Columns("I").NumberFormat = "0.000"

' --- Clear old results ---
SafeClearContents refSheet.Range("P" & refStartRow & ":P" & refEndRow)
SafeClearContents refSheet.Range("T" & refStartRow & ":T" & refEndRow)
targetSheet.Range("A" & targetStartRow & ":DA" & targetEndRow).Interior.ColorIndex = 0

' --- Load data into memory for speed ---
Dim refData As Variant, targetData As Variant
refData = refSheet.Range("A" & refStartRow & ":DA" & refEndRow).Value2
targetData = targetSheet.Range("A" & targetStartRow & ":DA" & targetEndRow).Value2

' --- Algorithm Variables ---
Dim refIdx As Long, searchStartTgtIdx As Long, summaryRow As Long, detailRow As Long
searchStartTgtIdx = 1: summaryRow = 6: detailRow = 2
Dim targetRowsUsed As Object: Set targetRowsUsed = CreateObject("Scripting.Dictionary")

' === PART 1: Standard Items (Sequential Search with Look Back) ===
Dim refStandardEndIdx As Long: refStandardEndIdx = IIf(refNewItemsRow = 0, UBound(refData, 1), refNewItemsRow - refStartRow)
For refIdx = 1 To refStandardEndIdx
Dim currentRefRow As Long: currentRefRow = refStartRow + refIdx - 1
If Not IsValidDataRow(refData, refIdx, "Standard") Then
summaryWS.Cells(summaryRow, 1).value = CStr(currentRefRow): summaryWS.Cells(summaryRow, 3).value = "Standard": summaryWS.Cells(summaryRow, 4).value = "Skipped"
summaryRow = summaryRow + 1
GoTo NextRefStandardRow
End If

Dim foundMatch As Boolean: foundMatch = False
Dim tgtTryIdx As Long
Dim targetStandardEndIdx As Long: targetStandardEndIdx = IIf(targetNewItemsRow = 0, UBound(targetData, 1), targetNewItemsRow - targetStartRow)

For tgtTryIdx = searchStartTgtIdx To targetStandardEndIdx
Dim currentTgtRow As Long: currentTgtRow = targetStartRow + tgtTryIdx - 1
Dim matchC As Boolean, matchD As Boolean, matchE As Boolean, matchF As Boolean, matchJ_I As Boolean, fuzzyScoreD As Double, fuzzyScoreE As Double

matchC = TextValuesMatch(refData(refIdx, 3), targetData(tgtTryIdx, 3), True)
matchD = FuzzyAndEmptyMatch(refData(refIdx, 4), targetData(tgtTryIdx, 4), fuzzyScoreD)
matchE = FuzzyAndEmptyMatch(refData(refIdx, 5), targetData(tgtTryIdx, 5), fuzzyScoreE)
matchF = NumericValuesMatch(refData(refIdx, 6), targetData(tgtTryIdx, 6), 0.001)
matchJ_I = NumericValuesMatch(refData(refIdx, 10), targetData(tgtTryIdx, 9), 0.01)

LogDetailLine detailWS, detailRow, currentRefRow, currentTgtRow, "Standard", matchC, matchD, fuzzyScoreD, matchE, fuzzyScoreE, matchF, matchJ_I, refData, targetData, refIdx, tgtTryIdx

If matchC And matchD And matchE And matchF And matchJ_I Then
foundMatch = True
Call ExecuteDataCopy(refSheet, targetData, currentRefRow, tgtTryIdx, copyMap, False)
Dim refValM, tgtValM, secCheck
refValM = refData(refIdx, 13): tgtValM = targetData(tgtTryIdx, 13)
If NumericValuesMatch(refValM, tgtValM, 0.01) Then secCheck = "M vs M MATCH" Else secCheck = "M vs M MISMATCH"
summaryWS.Cells(summaryRow, 1).value = CStr(currentRefRow): summaryWS.Cells(summaryRow, 2).value = CStr(currentTgtRow): summaryWS.Cells(summaryRow, 3).value = "Standard"
summaryWS.Cells(summaryRow, 4).value = "Full Match": summaryWS.Cells(summaryRow, 7).value = secCheck
summaryWS.Cells(summaryRow, 5).value = CleanForLog(refValM): summaryWS.Cells(summaryRow, 6).value = CleanForLog(tgtValM)
targetSheet.Rows(currentTgtRow).Interior.Color = RGB(220, 255, 220)
searchStartTgtIdx = tgtTryIdx - 5
If searchStartTgtIdx < 1 Then searchStartTgtIdx = 1
Exit For
End If
detailRow = detailRow + 1
Next tgtTryIdx

If Not foundMatch Then
Dim refValH_NoMatch: refValH_NoMatch = refData(refIdx, 8)
Dim note As String
If Not IsError(refValH_NoMatch) And IsNumeric(refValH_NoMatch) And CDbl(refValH_NoMatch) > 0 Then
refSheet.Range("A" & currentRefRow & ":DA" & currentRefRow).Interior.Color = vbYellow
note = "Highlighted Yellow"
End If
summaryWS.Cells(summaryRow, 1).value = CStr(currentRefRow): summaryWS.Cells(summaryRow, 3).value = "Standard": summaryWS.Cells(summaryRow, 4).value = "No Match Found": summaryWS.Cells(summaryRow, 5).value = CleanForLog(refData(refIdx, 13)): summaryWS.Cells(summaryRow, 8).value = note
End If
summaryRow = summaryRow + 1
NextRefStandardRow:
Next refIdx

' === PART 2: New Items (Best Match Search) ===
If refNewItemsRow = 0 Or targetNewItemsRow = 0 Then GoTo AllDone

Dim refNewItemsStartIdx As Long: refNewItemsStartIdx = refNewItemsRow - refStartRow + 1
For refIdx = refNewItemsStartIdx To UBound(refData, 1)
Dim currentRefRowNI As Long: currentRefRowNI = refStartRow + refIdx - 1
If Not IsValidDataRow(refData, refIdx, "New-Items") Then
summaryWS.Cells(summaryRow, 1).value = CStr(currentRefRowNI): summaryWS.Cells(summaryRow, 3).value = "New-Items": summaryWS.Cells(summaryRow, 4).value = "Skipped"
summaryRow = summaryRow + 1
GoTo NextRefNewItemRow
End If

Dim NI_foundMatch As Boolean: NI_foundMatch = False
Dim potentialMatches As Object: Set potentialMatches = CreateObject("Scripting.Dictionary")
Dim bestMatchIndex As Long: bestMatchIndex = -1
Dim lowestDifference As Double: lowestDifference = -1
Dim tgtNewItemsStartIdx As Long: tgtNewItemsStartIdx = targetNewItemsRow - targetStartRow + 1
For tgtTryIdx = tgtNewItemsStartIdx To UBound(targetData, 1)
If targetRowsUsed.Exists(tgtTryIdx) Then GoTo NextTgtTry
Dim matchD_NI As Boolean, matchE_NI As Boolean, fuzzyScore_D_NI As Double, fuzzyScore_E_NI As Double
matchD_NI = FuzzyAndEmptyMatch(refData(refIdx, 4), targetData(tgtTryIdx, 4), fuzzyScore_D_NI)
matchE_NI = FuzzyAndEmptyMatch(refData(refIdx, 5), targetData(tgtTryIdx, 5), fuzzyScore_E_NI)
LogDetailLine detailWS, detailRow, currentRefRowNI, (targetStartRow + tgtTryIdx - 1), "New-Items", False, matchD_NI, fuzzyScore_D_NI, matchE_NI, fuzzyScore_E_NI, False, False, refData, targetData, refIdx, tgtTryIdx
detailRow = detailRow + 1
If matchD_NI And matchE_NI Then
Dim diff As Variant
On Error Resume Next
diff = Abs(CDbl(CleanForLog(refData(refIdx, 13), True)) - CDbl(CleanForLog(targetData(tgtTryIdx, 13), True)))
If Err.Number = 0 Then potentialMatches(tgtTryIdx) = diff
On Error GoTo 0
End If
NextTgtTry:
Next tgtTryIdx

If potentialMatches.Count > 0 Then
Dim key As Variant
For Each key In potentialMatches.Keys
If bestMatchIndex = -1 Or potentialMatches(key) < lowestDifference Then
lowestDifference = potentialMatches(key): bestMatchIndex = key
End If
Next key
End If

If bestMatchIndex <> -1 Then
NI_foundMatch = True: targetRowsUsed.Add bestMatchIndex, 1
Call ExecuteDataCopy(refSheet, targetData, currentRefRowNI, bestMatchIndex, copyMap, True)
Dim secCheckNI, refValM_NI, tgtValM_NI, currentTgtRowFinal
refValM_NI = refData(refIdx, 13): tgtValM_NI = targetData(bestMatchIndex, 13)
currentTgtRowFinal = targetStartRow + bestMatchIndex - 1
If NumericValuesMatch(refValM_NI, tgtValM_NI, 0.01) Then secCheckNI = "M vs M MATCH" Else secCheckNI = "M vs M MISMATCH (Diff: " & lowestDifference & ")"
summaryWS.Cells(summaryRow, 1).value = CStr(currentRefRowNI): summaryWS.Cells(summaryRow, 2).value = CStr(currentTgtRowFinal): summaryWS.Cells(summaryRow, 3).value = "New-Items"
summaryWS.Cells(summaryRow, 4).value = "Full Match (Best)": summaryWS.Cells(summaryRow, 7).value = secCheckNI
summaryWS.Cells(summaryRow, 5).value = CleanForLog(refValM_NI): summaryWS.Cells(summaryRow, 6).value = CleanForLog(tgtValM_NI)
targetSheet.Rows(currentTgtRowFinal).Interior.Color = RGB(220, 230, 255)
End If

If Not NI_foundMatch Then
Dim refValH_NI_NoMatch: refValH_NI_NoMatch = refData(refIdx, 8)
Dim noteNI As String
If Not IsError(refValH_NI_NoMatch) And IsNumeric(refValH_NI_NoMatch) And CDbl(refValH_NI_NoMatch) > 0 Then
refSheet.Range("A" & currentRefRowNI & ":DA" & currentRefRowNI).Interior.Color = vbYellow
noteNI = "Highlighted Yellow"
End If
summaryWS.Cells(summaryRow, 1).value = CStr(currentRefRowNI): summaryWS.Cells(summaryRow, 3).value = "New-Items": summaryWS.Cells(summaryRow, 4).value = "No Match Found": summaryWS.Cells(summaryRow, 5).value = CleanForLog(refData(refIdx, 13)): summaryWS.Cells(summaryRow, 8).value = noteNI
End If
summaryRow = summaryRow + 1
NextRefNewItemRow:
Next refIdx

AllDone:
summaryWS.Columns.AutoFit
detailWS.Columns.AutoFit
End Sub

'================================================================================
' --- DYNAMIC COPYING, STRUCTURAL CHANGES, and FORMULA MODIFICATION ---
'================================================================================
Private Sub SetupDynamicCopyColumns(ByVal copyMap As Object, ByVal targetSheet As Worksheet, ByVal targetStartRow As Long, ByVal summaryWS As Worksheet)
Dim headerRow As Long: headerRow = targetStartRow - 1
If headerRow <= 0 Then Exit Sub

Dim markers As Variant: markers = Array("(10)", "(12)", "(12-2)", "(12-3)")
Dim marker As Variant, colIndex As Integer, cellText As String

For Each marker In markers
For colIndex = 1 To 105 ' Search Columns A to DA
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
lastInsertedCol = lastInsertedCol + 2 ' This was the missing line that caused the error
End If

copyMap("TotalColsInserted") = (lastInsertedCol - 22)
Application.ScreenUpdating = True
End Sub

' --- ROBUST FORMULA REBUILD LOGIC ---
Private Sub ModifySummationFormulas(ByVal refSheet As Worksheet, ByVal copyMap As Object, ByVal startRow As Long, ByVal endRow As Long)
Dim totalColsInserted As Long
On Error Resume Next
totalColsInserted = CLng(copyMap("TotalColsInserted"))
If Err.Number <> 0 Or totalColsInserted = 0 Then Exit Sub
On Error GoTo 0

Dim sumColIndex As Long: sumColIndex = 25 + totalColsInserted ' Final position of original Col Y
Dim originalWIndex As Long: originalWIndex = 23 + totalColsInserted ' Final position of original Col W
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

newFormula = newFormula & ")" ' Close the SUM function

refSheet.Cells(i, sumColIndex).Formula = newFormula
On Error GoTo 0
Next i
End Sub

Private Sub ModifySubtractionFormulas(ByVal refSheet As Worksheet, ByVal copyMap As Object, ByVal startRow As Long, ByVal endRow As Long)
Dim totalColsInserted As Long
On Error Resume Next
totalColsInserted = CLng(copyMap("TotalColsInserted"))
If Err.Number <> 0 Then Exit Sub ' Exit if no columns were inserted, or any other error
On Error GoTo 0

Dim finalDestCol As Long: finalDestCol = 22 + totalColsInserted ' Final position of original Column V
Dim finalSourceXCol As Long: finalSourceXCol = 24 + totalColsInserted ' Final position of original Column X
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

If copyMap.Exists("(10)") Then
srcCol = copyMap("(10)")
Set destCell = refSheet.Cells(refRow, "P"): If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = CleanForLog(targetData(targetIdx, srcCol)) Else destCell.value = CleanForLog(targetData(targetIdx, srcCol))
End If
If copyMap.Exists("(12)") Then
srcCol = copyMap("(12)")
Set destCell = refSheet.Cells(refRow, "T"): If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = CleanForLog(targetData(targetIdx, srcCol)) Else destCell.value = CleanForLog(targetData(targetIdx, srcCol))
End If
If copyMap.Exists("(12-2)_DestCol") Then
srcCol = copyMap("(12-2)"): destCol = copyMap("(12-2)_DestCol")
Set destCell = refSheet.Cells(refRow, destCol): If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = CleanForLog(targetData(targetIdx, srcCol)) Else destCell.value = CleanForLog(targetData(targetIdx, srcCol))
End If
If copyMap.Exists("(12-3)_DestCol") Then
srcCol = copyMap("(12-3)"): destCol = copyMap("(12-3)_DestCol")
Set destCell = refSheet.Cells(refRow, destCol): If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = CleanForLog(targetData(targetIdx, srcCol)) Else destCell.value = CleanForLog(targetData(targetIdx, srcCol))
End If
If isNewItems Then
Set destCell = refSheet.Cells(refRow, "J"): If destCell.MergeCells Then destCell.MergeArea.Cells(1, 1).value = CleanForLog(targetData(targetIdx, 9)) Else destCell.value = CleanForLog(targetData(targetIdx, 9))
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
Dim result As String, i As Long, charCode As Integer, text As String
text = CStr(value): text = Replace(text, Chr(160), " "): result = "": text = UCase(Trim(text))
For i = 1 To Len(text)
charCode = Asc(Mid(text, i, 1))
If (charCode >= 65 And charCode <= 90) Or (charCode >= 48 And charCode <= 57) Or charCode = 32 Then result = result & Chr(charCode) Else result = result & " "
Next i
Do While InStr(result, " ") > 0: result = Replace(result, " ", " "): Loop
SanitizeTextForCompare = Trim(result)
End Function

Private Function FuzzyMatchWords(ByVal sanStr1 As String, ByVal sanStr2 As String) As Double
Dim s1_words As Variant, s2_words As Variant, s1_dict As Object, s2_dict As Object, word As Variant
Set s1_dict = CreateObject("Scripting.Dictionary"): Set s2_dict = CreateObject("Scripting.Dictionary")
s1_dict.CompareMode = vbTextCompare: s2_dict.CompareMode = vbTextCompare
If sanStr1 <> "" Then
s1_words = Split(sanStr1, " ")
For Each word In s1_words
If Trim(word) <> "" And Not s1_dict.Exists(word) Then s1_dict.Add word, 1
Next word
End If
If sanStr2 <> "" Then
s2_words = Split(sanStr2, " ")
For Each word In s2_words
If Trim(word) <> "" And Not s2_dict.Exists(word) Then s2_dict.Add word, 1
Next word
End If
If s1_dict.Count = 0 And s2_dict.Count = 0 Then FuzzyMatchWords = 1: Exit Function
If s1_dict.Count = 0 Or s2_dict.Count = 0 Then FuzzyMatchWords = 0: Exit Function
Dim intersectionCount As Long
For Each word In s1_dict.Keys
If s2_dict.Exists(word) Then intersectionCount = intersectionCount + 1
Next word
FuzzyMatchWords = (2 * intersectionCount) / (s1_dict.Count + s2_dict.Count)
End Function

Private Function IsValidDataRow(ByVal dataArray As Variant, ByVal rowIndex As Long, ByVal section As String) As Boolean
On Error Resume Next: IsValidDataRow = False
If section = "Standard" Then
If Trim(CStr(dataArray(rowIndex, 5))) <> "" And IsNumeric(dataArray(rowIndex, 6)) And CDbl(dataArray(rowIndex, 6)) > 0 Then IsValidDataRow = True
Else
If Trim(CStr(dataArray(rowIndex, 4))) <> "" Then IsValidDataRow = True
End If
End Function

Private Function CleanForLog(ByVal value As Variant, Optional treatBlankAsZero As Boolean = False) As Variant
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then
If treatBlankAsZero Then CleanForLog = 0 Else CleanForLog = ""
ElseIf IsNumeric(value) Then
If value = 0 Then CleanForLog = "0" Else CleanForLog = value
Else
CleanForLog = value
End If
End Function

Private Function IsEmptyOrZero(ByVal value As Variant) As Boolean
If IsError(value) Or IsEmpty(value) Or IsNull(value) Then IsEmptyOrZero = True: Exit Function
Dim strVal As String: strVal = Trim(CStr(value))
If strVal = "" Or strVal = "0" Then IsEmptyOrZero = True Else IsEmptyOrZero = False
End Function

Private Function NumericValuesMatch(ByVal val1 As Variant, ByVal val2 As Variant, ByVal tolerance As Double) As Boolean
On Error Resume Next: NumericValuesMatch = False
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then
NumericValuesMatch = True
ElseIf IsNumeric(val1) And IsNumeric(val2) Then
If Abs(CDbl(val1) - CDbl(val2)) <= tolerance Then NumericValuesMatch = True
End If
End Function

Private Function TextValuesMatch(ByVal val1 As Variant, ByVal val2 As Variant, Optional isColumnC As Boolean = False) As Boolean
On Error Resume Next: TextValuesMatch = False
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then TextValuesMatch = True: Exit Function
Dim sanVal1 As String: sanVal1 = SanitizeTextForCompare(val1)
Dim sanVal2 As String: sanVal2 = SanitizeTextForCompare(val2)
If sanVal1 = sanVal2 Then TextValuesMatch = True
End Function

Private Function FuzzyAndEmptyMatch(ByVal val1 As Variant, ByVal val2 As Variant, ByRef outScore As Double) As Boolean
outScore = 0: FuzzyAndEmptyMatch = False
If IsEmptyOrZero(val1) And IsEmptyOrZero(val2) Then FuzzyAndEmptyMatch = True: outScore = 1: Exit Function
outScore = FuzzyMatchWords(SanitizeTextForCompare(val1), SanitizeTextForCompare(val2))
If outScore >= 0.85 Then FuzzyAndEmptyMatch = True
End Function

Private Sub LogDetailLine(ByVal ws As Worksheet, ByVal row As Long, ByVal refRowNum As Long, ByVal targetRowNum As Long, _
ByVal section As String, matchC As Boolean, matchD As Boolean, fuzzyScoreD As Double, matchE As Boolean, fuzzyScoreE As Double, matchF As Boolean, matchJ_I As Boolean, _
refData As Variant, targetData As Variant, refIdx As Long, targetIdx As Long)
ws.Cells(row, 1).value = CStr(refRowNum): ws.Cells(row, 2).value = CStr(targetRowNum): ws.Cells(row, 3).value = section: ws.Cells(row, 4).value = "Comparison Attempt"
ws.Cells(row, 5).value = matchC: ws.Cells(row, 6).value = matchD: ws.Cells(row, 7).value = fuzzyScoreD: ws.Cells(row, 8).value = matchE: ws.Cells(row, 9).value = fuzzyScoreE
ws.Cells(row, 10).value = matchF: ws.Cells(row, 11).value = matchJ_I
ws.Cells(row, 12).value = CleanForLog(refData(refIdx, 3)): ws.Cells(row, 13).value = CleanForLog(targetData(targetIdx, 3))
ws.Cells(row, 14).value = CleanForLog(refData(refIdx, 4)): ws.Cells(row, 15).value = CleanForLog(targetData(targetIdx, 4))
ws.Cells(row, 16).value = CleanForLog(refData(refIdx, 5)): ws.Cells(row, 17).value = CleanForLog(targetData(targetIdx, 5))
ws.Cells(row, 18).value = CleanForLog(refData(refIdx, 6)): ws.Cells(row, 19).value = CleanForLog(targetData(targetIdx, 6))
ws.Cells(row, 20).value = CleanForLog(refData(refIdx, 10)): ws.Cells(row, 21).value = CleanForLog(targetData(targetIdx, 9)) ' Ref J / Tgt I
If section = "New-Items" Then ws.Cells(row, 22).value = CleanForLog(refData(refIdx, 14))
End Sub

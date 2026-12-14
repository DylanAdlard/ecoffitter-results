Attribute VB_Name = "MicDat117Batch"
Option Explicit

' Run this module from a COPY of the MicDat117 workbook.
' Preview processes the first input row whose Status is "approved".
' Batch processes every input row whose Status is "approved".
'
' The source file must have headers in row 1, Species, Agent, Status, and
' positive numeric MIC dilution headers. Each input row is loaded into the
' first #Datasets row, checked against #Main, and fitted without Solver dialogs.
' MICs outside #Datasets' supported range are reported as row errors.
' StepThru is temporarily disabled to prevent Solver's interactive trial-step
' dialog from pausing the batch, then restored to its original setting.

Private Const MicDatSolverLimitError As Long = vbObjectError + 215
Private Const SaveEveryDistributions As Long = 20
Private batchStopReason As Integer

Public Sub PreviewApprovedMicDat117Row()
    RunApprovedMicDat117Rows 1
End Sub

Public Sub BatchAllApprovedMicDat117Rows()
    RunApprovedMicDat117Rows 0
End Sub

Public Sub ResumeApprovedMicDat117Rows()
    RunApprovedMicDat117Rows 0, True
End Sub

Private Sub RunApprovedMicDat117Rows(ByVal maxRows As Long, Optional ByVal resumeBatch As Boolean = False)
    Dim ecoBook As Workbook, inputBook As Workbook, resultBook As Workbook
    Dim inputSheet As Worksheet, mainSheet As Worksheet
    Dim datasetsSheet As Worksheet, resultSheet As Worksheet
    Dim inputPath As Variant, outputPath As Variant
    Dim idCol As Long, speciesCol As Long, agentCol As Long, statusCol As Long
    Dim noteCol As Long, firstMICCol As Long, lastMICCol As Long, col As Long
    Dim lastRow As Long, sourceRow As Long, outRow As Long, datasetRow As Long
    Dim approvedDone As Long, totalApproved As Long, observations As Double
    Dim loadAttempt As Long, firstSourceRow As Long
    Dim callError As String, failureText As String, fitStatus As String
    Dim fitErrorNumber As Long
    Dim oldScreenUpdating As Boolean, oldEnableEvents As Boolean
    Dim oldStepThru As Variant, stepThruChanged As Boolean, saveAttempted As Boolean

    Set ecoBook = ThisWorkbook
    Set mainSheet = ecoBook.Worksheets("#Main")
    Set datasetsSheet = ecoBook.Worksheets("#Datasets")
    datasetRow = 6

    inputPath = Application.GetOpenFilename
    If VarType(inputPath) = vbBoolean Then If inputPath = False Then Exit Sub
    If resumeBatch Then
        outputPath = Application.GetOpenFilename(Title:="Open the interrupted MicDat117 results workbook")
    Else
        outputPath = Application.GetSaveAsFilename(InitialFilename:="MicDat117_results.xlsx", _
                                                   Title:="Save MicDat117 batch results")
    End If
    If VarType(outputPath) = vbBoolean Then If outputPath = False Then Exit Sub
    If LCase$(Right$(CStr(outputPath), 5)) <> ".xlsx" Then outputPath = CStr(outputPath) & ".xlsx"
    If StrComp(CStr(inputPath), CStr(outputPath), vbTextCompare) = 0 Then
        MsgBox "Choose a results workbook that is separate from the input.", vbExclamation, "MicDat117 batch"
        Exit Sub
    End If
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo BatchError

    oldStepThru = ecoBook.Worksheets("#Settings").Range("B10").Value2
    ecoBook.Worksheets("#Settings").Range("B10").Value2 = 0
    stepThruChanged = True

    Set inputBook = Workbooks.Open(Filename:=CStr(inputPath), ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    Set inputSheet = inputBook.Worksheets(1)
    speciesCol = FindHeaderColumn(inputSheet, "Species")
    agentCol = FindHeaderColumn(inputSheet, "Agent")
    statusCol = FindHeaderColumn(inputSheet, "Status")
    idCol = FindHeaderColumn(inputSheet, "Distribution ID")
    noteCol = FindHeaderColumn(inputSheet, "Comments")
    If noteCol = 0 Then noteCol = FindHeaderColumn(inputSheet, "Reject Reason")
    If speciesCol = 0 Or agentCol = 0 Or statusCol = 0 Then
        Err.Raise vbObjectError + 201, , "The selected sheet needs Species, Agent, and Status headers in row 1."
    End If

    firstMICCol = 0: lastMICCol = 0
    For col = 1 To inputSheet.Cells(1, inputSheet.Columns.Count).End(xlToLeft).Column
        If IsNumeric(inputSheet.Cells(1, col).Value2) Then
            If CDbl(inputSheet.Cells(1, col).Value2) > 0 Then
                If firstMICCol = 0 Then firstMICCol = col
                lastMICCol = col
            End If
        End If
    Next col
    If firstMICCol = 0 Then Err.Raise vbObjectError + 202, , "No positive numeric MIC headers were found in row 1."

    lastRow = inputSheet.Cells(inputSheet.Rows.Count, statusCol).End(xlUp).Row
    For sourceRow = 2 To lastRow
        If LCase$(Trim$(CStr(inputSheet.Cells(sourceRow, statusCol).Value2))) = "approved" Then totalApproved = totalApproved + 1
    Next sourceRow
    If totalApproved = 0 Then Err.Raise vbObjectError + 203, , "No rows have Status = approved."

    firstSourceRow = 2
    If resumeBatch Then
        Set resultBook = Workbooks.Open(Filename:=CStr(outputPath), UpdateLinks:=0, AddToMru:=False)
        Set resultSheet = resultBook.Worksheets("MicDat117 Results")
        If resultBook.ReadOnly Or resultSheet.Range("AK1").Value2 <> inputBook.FullName Then
            Err.Raise vbObjectError + 216, , "Resume requires a writable checkpoint for the same input workbook."
        End If
        outRow = resultSheet.Cells(resultSheet.Rows.Count, 1).End(xlUp).Row + 1
        If outRow > 2 Then
            firstSourceRow = CLng(resultSheet.Cells(outRow - 1, 1).Value2) + 1
            If resultSheet.Cells(outRow - 1, 34).Value2 = "In progress" Then
                resultSheet.Cells(outRow - 1, 34).Value2 = "Interrupted"
                resultSheet.Cells(outRow - 1, 35).Value2 = "The previous run stopped while fitting this distribution."
            End If
        End If
    Else
        Set resultBook = Workbooks.Add(xlWBATWorksheet)
        Set resultSheet = resultBook.Worksheets(1)
        resultSheet.Name = "MicDat117 Results"
        WriteResultHeaders resultSheet
        resultSheet.Range("AK1").Value2 = inputBook.FullName
        resultSheet.Columns("AK").Hidden = True
        outRow = 2
        SaveBatchResults resultBook, resultSheet, CStr(outputPath)
    End If

    ecoBook.Activate
    mainSheet.Activate
    Application.Run "'" & ecoBook.Name & "'!Reset"

    For sourceRow = firstSourceRow To lastRow
        If LCase$(Trim$(CStr(inputSheet.Cells(sourceRow, statusCol).Value2))) = "approved" Then
            approvedDone = approvedDone + 1
            If maxRows > 0 And approvedDone > maxRows Then Exit For
            Application.StatusBar = "MicDat117: fitting source row " & sourceRow & _
                                    " (distribution " & DistributionIDValue(inputSheet, sourceRow, idCol) & ")"
            failureText = vbNullString
            On Error GoTo RowError
            For loadAttempt = 1 To 2
                observations = LoadDistribution(inputSheet, sourceRow, firstMICCol, lastMICCol, datasetsSheet, datasetRow, speciesCol, agentCol)
                failureText = SelectAndCheckDistribution(ecoBook, datasetsSheet, datasetRow, mainSheet)
                If Len(failureText) = 0 Then Exit For
            Next loadAttempt

            If Len(failureText) > 0 Then
                WriteErrorResult resultSheet, outRow, inputSheet, sourceRow, idCol, speciesCol, agentCol, statusCol, noteCol, _
                                 "After two load attempts: " & failureText, "Load error"
                resultSheet.Cells(outRow, 7).Value = observations
                outRow = outRow + 1
                Application.StatusBar = "MicDat117: source row " & sourceRow & " failed to load"
                GoTo AfterRow
            End If

            callError = vbNullString
            On Error Resume Next
            AnalyzeBatchDistribution mainSheet, ecoBook.Worksheets("#Settings")
            fitErrorNumber = Err.Number
            If fitErrorNumber <> 0 Then callError = Err.Description
            Err.Clear
            Application.CalculateFull
            If Err.Number <> 0 And Len(callError) = 0 Then callError = Err.Description
            Err.Clear
            On Error GoTo BatchError

            If fitErrorNumber = MicDatSolverLimitError Then
                WriteErrorResult resultSheet, outRow, inputSheet, sourceRow, idCol, speciesCol, agentCol, statusCol, noteCol, _
                                 callError, "Solver limit"
                resultSheet.Cells(outRow, 7).Value = observations
                outRow = outRow + 1
                Application.StatusBar = "MicDat117: source row " & sourceRow & " hit a Solver limit"
                GoTo AfterRow
            End If

            fitStatus = "Completed"
            If Len(callError) > 0 Then
                fitStatus = "Solver error"
                failureText = callError
            ElseIf Not FitHasValidResult(mainSheet) Then
                fitStatus = "Review result"
                failureText = "Analyze returned without valid numeric fit outputs."
            End If
            WriteResultRow resultSheet, outRow, inputSheet, sourceRow, idCol, speciesCol, agentCol, statusCol, noteCol, observations, mainSheet, fitStatus, failureText
            outRow = outRow + 1
            'Capture the final first cutoff above, then reset as in the
            'manual one-distribution-at-a-time workflow.
            mainSheet.Activate
            Application.Run "'" & ecoBook.Name & "'!Reset"
            Application.StatusBar = "MicDat117: processed " & approvedDone & " of " & IIf(maxRows = 0, totalApproved, WorksheetFunction.Min(totalApproved, maxRows)) & " approved rows"
            GoTo AfterRow

RowError:
            failureText = Err.Description
            Err.Clear
            On Error GoTo BatchError
            WriteErrorResult resultSheet, outRow, inputSheet, sourceRow, idCol, speciesCol, agentCol, statusCol, noteCol, failureText
            outRow = outRow + 1
            Application.StatusBar = "MicDat117: source row " & sourceRow & " needs review"
AfterRow:
            On Error GoTo BatchError
            If (outRow - 2) Mod SaveEveryDistributions = 0 Then
                saveAttempted = True
                SaveBatchResults resultBook, resultSheet, CStr(outputPath)
                saveAttempted = False
            End If
        End If
    Next sourceRow

    resultSheet.Columns.AutoFit
    saveAttempted = True
    SaveBatchResults resultBook, resultSheet, CStr(outputPath)
    inputBook.Close SaveChanges:=False
    ecoBook.Worksheets("#Settings").Range("B10").Value2 = oldStepThru
    stepThruChanged = False
    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    MsgBox "Finished. Processed " & outRow - 2 & " approved distribution(s)." & vbCrLf & _
           "Results are in the workbook saved at:" & vbCrLf & resultBook.FullName, vbInformation, "MicDat117 batch"
    Exit Sub

BatchError:
    failureText = Err.Description
    On Error Resume Next
    If stepThruChanged Then ecoBook.Worksheets("#Settings").Range("B10").Value2 = oldStepThru
    If Not inputBook Is Nothing Then inputBook.Close SaveChanges:=False
    If Not saveAttempted And outRow > 2 Then
        SaveBatchResults resultBook, resultSheet, CStr(outputPath)
    End If
    Application.StatusBar = False
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    MsgBox "The batch stopped: " & failureText & vbCrLf & _
           "Any completed rows remain in the results workbook if it was created.", vbExclamation, "MicDat117 batch"
End Sub

Private Sub SaveBatchResults(ByVal resultBook As Workbook, ByVal resultSheet As Worksheet, ByVal outputPath As String)
    If resultBook Is ThisWorkbook Then
        Err.Raise vbObjectError + 212, , "The MicDat117 working workbook cannot be saved as the batch results."
    End If
    If Not (resultSheet.Parent Is resultBook) Or resultBook.Sheets.Count <> 1 _
        Or resultSheet.Name <> "MicDat117 Results" Then
        Err.Raise vbObjectError + 213, , "The workbook to save does not contain the expected batch results sheet."
    End If

    resultBook.Activate
    resultSheet.Activate
    If Len(resultBook.Path) = 0 Then
        resultBook.SaveAs Filename:=outputPath, FileFormat:=xlOpenXMLWorkbook
    Else
        resultBook.Save
    End If
    If Len(resultBook.Path) = 0 Or Not resultBook.Saved Then
        Err.Raise vbObjectError + 214, , "Excel did not confirm that it saved the batch results workbook."
    End If
End Sub

Private Function LoadDistribution(ByVal source As Worksheet, ByVal sourceRow As Long, _
                                  ByVal firstMICCol As Long, ByVal lastMICCol As Long, _
                                  ByVal target As Worksheet, ByVal datasetRow As Long, _
                                  ByVal speciesCol As Long, ByVal agentCol As Long) As Double
    Dim col As Long, mic As Double, countValue As Double, logMIC As Long, targetCol As Long, total As Double
    target.Range(target.Cells(datasetRow, 1), target.Cells(datasetRow, 27)).ClearContents
    target.Cells(datasetRow, 1).Value2 = CStr(source.Cells(sourceRow, speciesCol).Value2)
    target.Cells(datasetRow, 2).Value2 = CStr(source.Cells(sourceRow, agentCol).Value2)
    target.Range(target.Cells(datasetRow, 3), target.Cells(datasetRow, 21)).Value2 = 0

    For col = firstMICCol To lastMICCol
        If IsNumeric(source.Cells(1, col).Value2) Then
            mic = CDbl(source.Cells(1, col).Value2)
            If mic <= 0 Then Err.Raise vbObjectError + 204, , "A MIC header is not positive at source column " & col & "."
            If IsError(source.Cells(sourceRow, col).Value) Then Err.Raise vbObjectError + 205, , "A count cell contains an Excel error at source row " & sourceRow & "."
            If Len(CStr(source.Cells(sourceRow, col).Value2)) = 0 Then
                countValue = 0
            ElseIf IsNumeric(source.Cells(sourceRow, col).Value2) Then
                countValue = CDbl(source.Cells(sourceRow, col).Value2)
            Else
                Err.Raise vbObjectError + 206, , "A count cell is not numeric at source row " & sourceRow & ", column " & col & "."
            End If
            If countValue < 0 Then Err.Raise vbObjectError + 207, , "A count is negative at source row " & sourceRow & "."
            logMIC = CLng(WorksheetFunction.Round(Log(mic) / Log(2#), 0))
            targetCol = 12 + logMIC
            If targetCol < 3 Or targetCol > 21 Then
                If countValue > 0 Then Err.Raise vbObjectError + 209, , "MIC " & mic & " is outside MicDat117's #Datasets input range."
            Else
                target.Cells(datasetRow, targetCol).Value2 = CDbl(target.Cells(datasetRow, targetCol).Value2) + countValue
                total = total + countValue
            End If
        End If
    Next col
    If total <= 0 Then Err.Raise vbObjectError + 210, , "This approved row has no positive observation counts."
    target.Cells(datasetRow, 22).Value2 = total
    LoadDistribution = total
End Function

Private Function SelectAndCheckDistribution(ByVal ecoBook As Workbook, ByVal datasets As Worksheet, _
                                            ByVal datasetRow As Long, ByVal main As Worksheet) As String
    Dim obsHeader As Range
    Dim bin As Long, expected As Double, actual As Variant, binLabel As String

    On Error GoTo LoadFailed
    Application.CalculateFull
    ecoBook.Activate
    datasets.Activate
    Application.Run "'" & ecoBook.Name & "'!SelectData", datasets.Cells(datasetRow, 1)
    ecoBook.Activate
    main.Activate
    Application.CalculateFull

    'SelectData can suppress errors. Check the full histogram, since two
    'distributions can have the same total and different bin counts.
    Set obsHeader = main.Range("Nobs")
    For bin = 1 To 19
        expected = datasets.Cells(datasetRow, bin + 2).Value2
        actual = obsHeader.Offset(bin, 0).Value2
        binLabel = "MIC bin " & bin & " (" & datasets.Cells(datasetRow - 1, bin + 2).Value2 & " mg/L)"
        If IsError(actual) Or Not IsNumeric(actual) Then
            SelectAndCheckDistribution = binLabel & ": expected " & expected & " in #Main, found a nonnumeric count."
            Exit Function
        End If
        If CDbl(actual) <> expected Then
            SelectAndCheckDistribution = binLabel & ": expected " & expected & " in #Main, found " & actual & "."
            Exit Function
        End If
    Next bin
    Exit Function

LoadFailed:
    SelectAndCheckDistribution = "Could not load or check #Main: " & Err.Description
End Function

' Mirror Main.Analyze's candidate scoring and final refit, using a batch
' callback for Solver. The export reads the final fit directly from #Main.
Private Sub AnalyzeBatchDistribution(ByVal main As Worksheet, ByVal settings As Worksheet)
    Dim firstEnd As Long, candidateEnd As Long, bestEnd As Long
    Dim countDifference As Double, bestDifference As Double
    Dim endCell As Range, obsHeader As Range

    Set endCell = main.Range("To")
    Set obsHeader = main.Range("Nobs")
    firstEnd = endCell.Value2
    bestEnd = firstEnd
    bestDifference = main.Range("Ntot").Value2

    For candidateEnd = firstEnd To CLng(main.Range("Ndata").Value2)
        endCell.Value2 = candidateEnd
        FitBatchRange main, settings
        If obsHeader.Offset(candidateEnd, 0).Value2 = 0 Then Exit For

        countDifference = Abs(main.Range("Ntot").Value2 - main.Range("Nest").Value2)
        If countDifference <= bestDifference Then
            bestDifference = countDifference
            bestEnd = candidateEnd
        ElseIf settings.Range("FirstBest").Value2 <> 0 Then
            Exit For
        End If
    Next candidateEnd

    endCell.Value2 = bestEnd
    FitBatchRange main, settings
End Sub

Private Sub FitBatchRange(ByVal main As Worksheet, ByVal settings As Worksheet)
    Dim solver As TSolver
    Dim limitMessage As String, solverError As String
    Dim solverErrorNumber As Long

    If Not (Application.ActiveWorkbook Is ThisWorkbook) Then ThisWorkbook.Activate
    If Not (Application.ActiveSheet Is main) Then main.Activate
    main.Calculate
    main.Range("Params").Value2 = main.Range("Initial").Value2
    main.Calculate

    Set solver = New TSolver
    solver.ReadModel main
    solver.ReadOptions settings
    solver.AddConstraint main.Range("Mean"), Larger, settings.Range("MeanMin").Value2
    solver.AddConstraint main.Range("Mean"), Smaller, settings.Range("MeanMax").Value2
    solver.AddConstraint main.Range("Sdev"), Larger, settings.Range("SdevMin").Value2
    solver.AddConstraint main.Range("Sdev"), Smaller, settings.Range("SdevMax").Value2
    solver.AddConstraint main.Range("Nest"), Larger, settings.Range("NestMin").Value2
    solver.AddConstraint main.Range("Nest"), Smaller, settings.Range("NestMax").Value2

    batchStopReason = 0
    solver.StepThru = False
    ' Excel for Mac's Solver adds the active workbook name to ShowRef itself.
    solver.Macro = "MicDatBatchSolverStep"
    On Error Resume Next
    solver.Solve
    solverErrorNumber = Err.Number
    solverError = Err.Description
    On Error GoTo 0

    If batchStopReason = 3 Or solver.Result = 3 Then
        limitMessage = "Solver reached the iteration limit."
    ElseIf batchStopReason = 2 Or solver.Result = 10 Then
        limitMessage = "Solver reached the time limit."
    ElseIf batchStopReason <> 0 Then
        limitMessage = "Solver paused with reason " & batchStopReason & "."
    End If
    If Len(limitMessage) > 0 Then
        Err.Raise MicDatSolverLimitError, "MicDat117Batch", limitMessage & " To index: " & main.Range("To").Value2 & "."
    End If
    If solverErrorNumber <> 0 Then Err.Raise solverErrorNumber, "MicDat117Batch", solverError
End Sub

' Solver invokes this in place of the Show Trial Solution dialog.
Public Function MicDatBatchSolverStep(Reason As Integer) As Integer
    batchStopReason = Reason
    MicDatBatchSolverStep = 1
End Function

Private Function FitHasValidResult(ByVal main As Worksheet) As Boolean
    Dim meanValue As Variant, sdValue As Variant, nestValue As Variant, modeValue As Variant
    meanValue = main.Range("C3").Value2
    sdValue = main.Range("C4").Value2
    nestValue = main.Range("C5").Value2
    modeValue = main.Range("B10").Value2
    If IsError(meanValue) Or IsError(sdValue) Or IsError(nestValue) Or IsError(modeValue) Then Exit Function
    If Not IsNumeric(meanValue) Or Not IsNumeric(sdValue) Or Not IsNumeric(nestValue) Or Not IsNumeric(modeValue) Then Exit Function
    If CDbl(sdValue) <= 0 Or CDbl(nestValue) <= 0 Then Exit Function
    If IsError(main.Range("L41").Value) Or Not IsNumeric(main.Range("L41").Value2) Then Exit Function
    FitHasValidResult = True
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal wanted As String) As Long
    Dim col As Long, lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For col = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, col).Value2)), wanted, vbTextCompare) = 0 Then
            FindHeaderColumn = col
            Exit Function
        End If
    Next col
End Function

Private Sub WriteResultHeaders(ByVal ws As Worksheet)
    Dim headers As Variant, i As Long
    headers = Array("Source row", "Distribution ID", "Species", "Agent", "Source status", "Source review note", _
                    "Observations", "Mode index", "Log2 mean", "Log2 SD", "Nest", "From index", "To index", _
                    "Cutoff set 1 MIC-hi", "Cutoff set 1 log2 MIC-hi", "Cutoff set 1 log2 mean", "Cutoff set 1 log2 SD", "Cutoff set 1 Nerr", _
                    "Cutoff set 2 MIC-hi", "Cutoff set 2 log2 MIC-hi", "Cutoff set 2 log2 mean", "Cutoff set 2 log2 SD", "Cutoff set 2 Nerr", _
                    "Cutoff set 3 MIC-hi", "Cutoff set 3 log2 MIC-hi", "Cutoff set 3 log2 mean", "Cutoff set 3 log2 SD", "Cutoff set 3 Nerr", _
                    "Cutoff set 4 MIC-hi", "Cutoff set 4 log2 MIC-hi", "Cutoff set 4 log2 mean", "Cutoff set 4 log2 SD", "Cutoff set 4 Nerr", _
                    "Fit status", "Fit error")
    For i = LBound(headers) To UBound(headers): ws.Cells(1, i + 1).Value = headers(i): Next i
    ws.Rows(1).Font.Bold = True
End Sub

Private Sub WriteResultRow(ByVal out As Worksheet, ByVal outRow As Long, ByVal source As Worksheet, _
                           ByVal sourceRow As Long, ByVal idCol As Long, ByVal speciesCol As Long, ByVal agentCol As Long, _
                           ByVal statusCol As Long, ByVal noteCol As Long, ByVal observations As Double, _
                           ByVal main As Worksheet, ByVal fitStatus As String, ByVal failureText As String)
    Dim values As Variant, i As Long, setNo As Long, firstCol As Long, logMICHi As Variant
    values = Array(sourceRow, DistributionIDValue(source, sourceRow, idCol), source.Cells(sourceRow, speciesCol).Value2, _
                   source.Cells(sourceRow, agentCol).Value2, source.Cells(sourceRow, statusCol).Value2, _
                   SourceNoteValue(source, sourceRow, noteCol), observations, main.Range("B10").Value, main.Range("C3").Value, _
                   main.Range("C4").Value, main.Range("C5").Value, main.Range("B6").Value, main.Range("B7").Value)
    For i = LBound(values) To UBound(values): out.Cells(outRow, i + 1).Value = values(i): Next i
    For setNo = 1 To 4
        firstCol = 14 + (setNo - 1) * 5
        logMICHi = main.Cells(41, 11 + setNo).Value
        If IsNumeric(logMICHi) Then out.Cells(outRow, firstCol).Value = 2# ^ CDbl(logMICHi)
        out.Cells(outRow, firstCol + 1).Value = logMICHi
        out.Cells(outRow, firstCol + 2).Value = main.Cells(42, 11 + setNo).Value
        out.Cells(outRow, firstCol + 3).Value = main.Cells(43, 11 + setNo).Value
        out.Cells(outRow, firstCol + 4).Value = main.Cells(45, 11 + setNo).Value
    Next setNo
    out.Cells(outRow, 34).Value = fitStatus
    out.Cells(outRow, 35).Value = failureText
End Sub

Private Sub WriteErrorResult(ByVal out As Worksheet, ByVal outRow As Long, ByVal source As Worksheet, _
                             ByVal sourceRow As Long, ByVal idCol As Long, ByVal speciesCol As Long, ByVal agentCol As Long, _
                             ByVal statusCol As Long, ByVal noteCol As Long, ByVal failureText As String, _
                             Optional ByVal fitStatus As String = "Processing error")
    out.Cells(outRow, 1).Value = sourceRow
    out.Cells(outRow, 2).Value = DistributionIDValue(source, sourceRow, idCol)
    out.Cells(outRow, 3).Value = source.Cells(sourceRow, speciesCol).Value2
    out.Cells(outRow, 4).Value = source.Cells(sourceRow, agentCol).Value2
    out.Cells(outRow, 5).Value = source.Cells(sourceRow, statusCol).Value2
    out.Cells(outRow, 6).Value = SourceNoteValue(source, sourceRow, noteCol)
    out.Cells(outRow, 34).Value = fitStatus
    out.Cells(outRow, 35).Value = failureText
End Sub

Private Function DistributionIDValue(ByVal source As Worksheet, ByVal sourceRow As Long, ByVal idCol As Long) As Variant
    If idCol > 0 Then DistributionIDValue = source.Cells(sourceRow, idCol).Value2 Else DistributionIDValue = "No ID column"
End Function

Private Function SourceNoteValue(ByVal source As Worksheet, ByVal sourceRow As Long, ByVal noteCol As Long) As Variant
    If noteCol > 0 Then SourceNoteValue = source.Cells(sourceRow, noteCol).Value2 Else SourceNoteValue = vbNullString
End Function

Attribute VB_Name = "EcoffinderBatch"
Option Explicit

' Run this module from a COPY of the Ecoffinder .xlsm workbook.
' Preview processes the first row whose Status is "approved".
' Batch processes every approved row and saves a checkpoint every 20 rows.
' Resume appends to a checkpoint for the same source workbook.
Private Const SaveEveryDistributions As Long = 20
Private Const FitStatusColumn As Long = 18
Private Const FitErrorColumn As Long = 19
Private Const ResultsSheetName As String = "Ecoffinder Results"
Private Const SolverLimitError As Long = vbObjectError + 115
Private batchStopReason As Integer

Public Sub PreviewApprovedEcoffinderRow()
    RunApprovedEcoffinderRows 1
End Sub

Public Sub BatchAllApprovedEcoffinderRows()
    RunApprovedEcoffinderRows 0
End Sub

Public Sub ResumeApprovedEcoffinderRows()
    RunApprovedEcoffinderRows 0, True
End Sub

Private Sub RunApprovedEcoffinderRows(ByVal maxRows As Long, Optional ByVal resumeBatch As Boolean = False)
    Dim ecoBook As Workbook
    Dim inputBook As Workbook
    Dim resultBook As Workbook
    Dim inputSheet As Worksheet
    Dim entrySheet As Worksheet
    Dim analysisSheet As Worksheet
    Dim resultSheet As Worksheet
    Dim inputPath As Variant
    Dim outputPath As Variant
    Dim idCol As Long, speciesCol As Long, agentCol As Long, statusCol As Long, noteCol As Long, parkCol As Long, col As Long
    Dim firstDilutionCol As Long, lastDilutionCol As Long
    Dim lastRow As Long, sourceRow As Long, resultRow As Long, firstSourceRow As Long
    Dim approvedDone As Long, totalApproved As Long
    Dim observations As Double, totalObservations As Double
    Dim initialNest As Double, modalLog2 As Double, nestStart As Double, previousNest As Double
    Dim fitStatusText As String, fitSucceeded As Boolean, solveError As String
    Dim attempt As Long, fitAttempts As Long, solveErrorNumber As Long
    Dim startValues As Variant
    Dim oldScreenUpdating As Boolean, oldEnableEvents As Boolean, oldDisplayAlerts As Boolean
    Dim oldStatusBar As Variant
    Dim failureText As String, saveAttempted As Boolean

    Set ecoBook = ThisWorkbook

    ' Excel for Mac can raise error 1004 when GetOpenFilename is given a
    ' FileFilter. Use its native picker without optional arguments instead.
    inputPath = Application.GetOpenFilename
    If VarType(inputPath) = vbBoolean Then
        If inputPath = False Then Exit Sub
    End If

    If resumeBatch Then
        outputPath = Application.GetOpenFilename(Title:="Open the interrupted ECOFFinder results workbook")
    Else
        outputPath = Application.GetSaveAsFilename(InitialFilename:="Ecoffinder_results.xlsx", _
                                                   Title:="Save ECOFFinder batch results")
    End If
    If VarType(outputPath) = vbBoolean Then
        If outputPath = False Then Exit Sub
    End If
    If Not resumeBatch And LCase$(Right$(CStr(outputPath), 5)) <> ".xlsx" Then outputPath = CStr(outputPath) & ".xlsx"
    If StrComp(CStr(inputPath), CStr(outputPath), vbTextCompare) = 0 Then
        MsgBox "Choose a results workbook that is separate from the input.", vbExclamation, "ECOFFinder batch"
        Exit Sub
    End If

    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    oldStatusBar = Application.StatusBar
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo BatchError

    Set entrySheet = ecoBook.Worksheets("Data Entry")
    Set analysisSheet = ecoBook.Worksheets("Analysis")
    Set inputBook = Workbooks.Open(Filename:=CStr(inputPath), ReadOnly:=True, UpdateLinks:=0, AddToMru:=False)
    Set inputSheet = inputBook.Worksheets(1)
    idCol = FindHeaderColumn(inputSheet, "Distribution ID")
    speciesCol = FindHeaderColumn(inputSheet, "Species")
    agentCol = FindHeaderColumn(inputSheet, "Agent")
    statusCol = FindHeaderColumn(inputSheet, "Status")
    noteCol = FindHeaderColumn(inputSheet, "Comments")
    If noteCol = 0 Then noteCol = FindHeaderColumn(inputSheet, "Reject Reason")
    parkCol = FindHeaderColumn(inputSheet, "PARK")
    If speciesCol = 0 Or agentCol = 0 Or statusCol = 0 Then
        Err.Raise vbObjectError + 101, , "The selected sheet needs Species, Agent, and Status headers in row 1."
    End If

    firstDilutionCol = 0
    lastDilutionCol = 0
    For col = 1 To inputSheet.Cells(1, inputSheet.Columns.Count).End(xlToLeft).Column
        If IsNumeric(inputSheet.Cells(1, col).Value2) Then
            If CDbl(inputSheet.Cells(1, col).Value2) > 0 Then
                If firstDilutionCol = 0 Then firstDilutionCol = col
                lastDilutionCol = col
            End If
        End If
    Next col
    If firstDilutionCol = 0 Then Err.Raise vbObjectError + 102, , "No numeric MIC dilution headers were found in row 1."

    lastRow = inputSheet.Cells(inputSheet.Rows.Count, statusCol).End(xlUp).Row
    For sourceRow = 2 To lastRow
        If LCase$(Trim$(CStr(inputSheet.Cells(sourceRow, statusCol).Value2))) = "approved" Then
            totalApproved = totalApproved + 1
        End If
    Next sourceRow
    If totalApproved = 0 Then Err.Raise vbObjectError + 103, , "No rows have Status = approved."

    firstSourceRow = 2
    If resumeBatch Then
        Set resultBook = Workbooks.Open(Filename:=CStr(outputPath), UpdateLinks:=0, AddToMru:=False)
        Set resultSheet = resultBook.Worksheets(ResultsSheetName)
        If resultBook.ReadOnly Or resultSheet.Range("AC1").Value2 <> inputBook.FullName Then
            Err.Raise vbObjectError + 114, , "Resume requires a writable checkpoint for the same input workbook."
        End If
        resultRow = resultSheet.Cells(resultSheet.Rows.Count, 1).End(xlUp).Row + 1
        If resultRow > 2 Then firstSourceRow = CLng(resultSheet.Cells(resultRow - 1, 1).Value2) + 1
        approvedDone = resultRow - 2
    Else
        Set resultBook = Workbooks.Add(xlWBATWorksheet)
        Set resultSheet = resultBook.Worksheets(1)
        resultSheet.Name = ResultsSheetName
        WriteResultHeaders resultSheet
        resultSheet.Range("AC1").Value2 = inputBook.FullName
        resultSheet.Columns("AC").Hidden = True
        SaveBatchResults resultBook, resultSheet, CStr(outputPath)
        resultRow = 2
    End If

    For sourceRow = firstSourceRow To lastRow
        If LCase$(Trim$(CStr(inputSheet.Cells(sourceRow, statusCol).Value2))) = "approved" Then
            If maxRows > 0 And approvedDone >= maxRows Then Exit For
            approvedDone = approvedDone + 1
            Application.StatusBar = "ECOFFinder: fitting source row " & sourceRow & _
                                    " (distribution " & DistributionIDValue(inputSheet, sourceRow, idCol) & ")"

            On Error GoTo FitError
            observations = 0
            totalObservations = 0
            observations = LoadDistribution(inputSheet, sourceRow, firstDilutionCol, lastDilutionCol, _
                                            entrySheet, speciesCol, agentCol, parkCol, totalObservations)
            entrySheet.Range("Q1").Value2 = 1
            entrySheet.Range("W1").Value2 = totalObservations
            Application.CalculateFull

            ' ECOFFinder instructions request a starting nest near, but not equal to, N,
            ' the modal log2 MIC, and an SD starting value of 1 for each subset.
            initialNest = WorksheetFunction.RoundDown(observations * 0.95, 0)
            If initialNest <= 0 Or initialNest = observations Then initialNest = observations * 0.95
            If Abs(CDbl(entrySheet.Range("D24").Value2) - observations) > 0.0000001 * observations Then
                Err.Raise vbObjectError + 116, , "The workbook cumulative count does not match the loaded MIC counts."
            End If
            modalLog2 = CDbl(entrySheet.Range("J5").Value2)
            If modalLog2 >= CDbl(entrySheet.Range("J6").Value2) Or modalLog2 >= 9 Then
                Err.Raise vbObjectError + 117, , "ECOFFinder has no selectable subset above the modal MIC."
            End If

            failureText = vbNullString
            fitStatusText = "Completed"
            fitSucceeded = False
            fitAttempts = 0
            previousNest = 0
            ReDim startValues(1 To 3, 1 To 3)
            For attempt = 1 To 3
                If attempt = 1 Then
                    nestStart = initialNest
                Else
                    nestStart = CloserNestStart(observations, previousNest)
                    If nestStart <= previousNest Then Exit For
                End If
                fitAttempts = fitAttempts + 1
                startValues(fitAttempts, 1) = nestStart
                startValues(fitAttempts, 2) = modalLog2
                startValues(fitAttempts, 3) = 1#
                SetStartingValues analysisSheet, modalLog2, nestStart
                ecoBook.Activate
                analysisSheet.Activate
                DoEvents
                solveError = vbNullString
                On Error Resume Next
                FitBatchSubsets analysisSheet
                solveErrorNumber = Err.Number
                If solveErrorNumber <> 0 Then solveError = Err.Description
                Err.Clear
                On Error GoTo FitError
                If solveErrorNumber = SolverLimitError Then Exit For
                If Len(solveError) = 0 Then Application.CalculateFull

                If Len(solveError) = 0 Then
                    fitSucceeded = FitHasValidResult(entrySheet, analysisSheet)
                    If fitSucceeded And SolverStartsUnchanged(analysisSheet, nestStart, modalLog2) Then
                        fitSucceeded = False
                    End If
                End If
                If fitSucceeded Then Exit For
                previousNest = nestStart
            Next attempt

            If Not fitSucceeded Then
                fitStatusText = "No valid fit"
                failureText = "No valid fit after " & fitAttempts & " distinct Nest starting value(s)."
                If solveErrorNumber = SolverLimitError Then
                    fitStatusText = "Solver limit"
                    failureText = solveError
                ElseIf Len(solveError) > 0 Then
                    fitStatusText = "Solver error"
                    failureText = solveError
                End If
            End If

            WriteResultRow resultSheet, resultRow, inputSheet, sourceRow, idCol, speciesCol, agentCol, _
                           statusCol, noteCol, observations, entrySheet, analysisSheet, fitStatusText, failureText, startValues
            resultRow = resultRow + 1
            On Error GoTo BatchError
            Application.StatusBar = "ECOFFinder: processed " & approvedDone & " of " & _
                                    IIf(maxRows = 0, totalApproved, WorksheetFunction.Min(totalApproved, maxRows)) & " approved rows"
            GoTo AfterRow

FitError:
            failureText = Err.Description
            Resume RecordFitError

RecordFitError:
            On Error GoTo BatchError
            WriteErrorResult resultSheet, resultRow, inputSheet, sourceRow, idCol, speciesCol, agentCol, statusCol, noteCol, failureText
            resultRow = resultRow + 1
            Application.StatusBar = "Ecoffinder: row " & sourceRow & " needs review"

AfterRow:
            On Error GoTo BatchError
            If (resultRow - 2) Mod SaveEveryDistributions = 0 Then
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
    Application.StatusBar = oldStatusBar
    Application.DisplayAlerts = oldDisplayAlerts
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    MsgBox "Finished. Processed " & resultRow - 2 & " approved distribution(s)." & vbCrLf & _
           "Results are in the workbook saved at:" & vbCrLf & CStr(outputPath), vbInformation, "Ecoffinder batch"
    Exit Sub

BatchError:
    failureText = Err.Description
    On Error Resume Next
    If Not inputBook Is Nothing Then inputBook.Close SaveChanges:=False
    If Not saveAttempted And resultRow > 2 Then
        SaveBatchResults resultBook, resultSheet, CStr(outputPath)
    End If
    Application.StatusBar = oldStatusBar
    Application.DisplayAlerts = oldDisplayAlerts
    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents
    MsgBox "The batch stopped: " & failureText & vbCrLf & _
           "Any completed rows remain in the results workbook if it was created.", vbExclamation, "Ecoffinder batch"
End Sub

Private Sub SaveBatchResults(ByVal resultBook As Workbook, ByVal resultSheet As Worksheet, ByVal outputPath As String)
    If resultBook Is ThisWorkbook Then
        Err.Raise vbObjectError + 118, , "The ECOFFinder working workbook cannot be saved as the batch results."
    End If
    If Not (resultSheet.Parent Is resultBook) Or resultBook.Sheets.Count <> 1 _
        Or resultSheet.Name <> ResultsSheetName Then
        Err.Raise vbObjectError + 119, , "The workbook does not contain the expected ECOFFinder results sheet."
    End If

    If Len(resultBook.Path) = 0 Then
        resultBook.SaveAs Filename:=outputPath, FileFormat:=xlOpenXMLWorkbook
    Else
        resultBook.Save
    End If
    If Len(resultBook.Path) = 0 Or Not resultBook.Saved Then
        Err.Raise vbObjectError + 120, , "Excel did not confirm that it saved the batch results workbook."
    End If
End Sub

Private Sub WriteErrorResult(ByVal out As Worksheet, ByVal outRow As Long, ByVal source As Worksheet, _
                             ByVal sourceRow As Long, ByVal idCol As Long, ByVal speciesCol As Long, ByVal agentCol As Long, _
                             ByVal statusCol As Long, ByVal noteCol As Long, ByVal failureText As String)
    out.Cells(outRow, 1).Value = sourceRow
    out.Cells(outRow, 2).Value = DistributionIDValue(source, sourceRow, idCol)
    out.Cells(outRow, 3).Value = source.Cells(sourceRow, speciesCol).Value2
    out.Cells(outRow, 4).Value = source.Cells(sourceRow, agentCol).Value2
    out.Cells(outRow, 5).Value = source.Cells(sourceRow, statusCol).Value2
    out.Cells(outRow, 6).Value = SourceNoteValue(source, sourceRow, noteCol)
    out.Cells(outRow, FitStatusColumn).Value = "Processing error"
    out.Cells(outRow, FitErrorColumn).Value = failureText
End Sub

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal wanted As String) As Long
    Dim lastCol As Long, col As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For col = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, col).Value2)), wanted, vbTextCompare) = 0 Then
            FindHeaderColumn = col
            Exit Function
        End If
    Next col
End Function

Private Function LoadDistribution(ByVal source As Worksheet, ByVal sourceRow As Long, _
                                  ByVal firstDilutionCol As Long, ByVal lastDilutionCol As Long, _
                                  ByVal target As Worksheet, ByVal speciesCol As Long, ByVal agentCol As Long, _
                                  ByVal parkCol As Long, ByRef totalObservations As Double) As Double
    Dim col As Long, targetRow As Long, logMIC As Long, parkRow As Long
    Dim micValue As Double, countValue As Double, total As Double, parkMIC As Double
    Dim hasPark As Boolean, parkValue As Variant

    target.Range("C4:C24").ClearContents
    target.Range("I20:K40").ClearContents
    target.Range("C4:C24").Value2 = 0
    target.Range("E1").Value2 = source.Cells(sourceRow, speciesCol).Value2
    target.Range("J1").Value2 = source.Cells(sourceRow, agentCol).Value2

    If parkCol > 0 Then
        parkValue = source.Cells(sourceRow, parkCol).Value2
        If Len(Trim$(CStr(parkValue))) > 0 Then
            If Not IsNumeric(parkValue) Then Err.Raise vbObjectError + 111, , "PARK must be a numeric MIC or blank at source row " & sourceRow & "."
            parkMIC = CDbl(parkValue)
            If parkMIC <= 0 Then Err.Raise vbObjectError + 112, , "PARK must be a positive MIC or blank at source row " & sourceRow & "."
            hasPark = True
        End If
    End If
    parkRow = 20

    For col = firstDilutionCol To lastDilutionCol
        If IsNumeric(source.Cells(1, col).Value2) Then
            micValue = CDbl(source.Cells(1, col).Value2)
            If micValue <= 0 Then Err.Raise vbObjectError + 104, , "A MIC header is not positive at source column " & col & "."
            If IsError(source.Cells(sourceRow, col).Value) Then Err.Raise vbObjectError + 106, , "A count cell contains an Excel error at source row " & sourceRow & "."
            If Len(CStr(source.Cells(sourceRow, col).Value2)) = 0 Then
                countValue = 0
            ElseIf IsNumeric(source.Cells(sourceRow, col).Value2) Then
                countValue = CDbl(source.Cells(sourceRow, col).Value2)
            Else
                Err.Raise vbObjectError + 107, , "A count cell is not numeric at source row " & sourceRow & ", column " & col & "."
            End If
            totalObservations = totalObservations + countValue
            If countValue < 0 Then Err.Raise vbObjectError + 108, , "A count is negative at source row " & sourceRow & "."
            ' Follow ECOFFinder's Instructions: move values at PARK and above into
            ' its PARKED DATA table and leave them out of the main fitted distribution.
            If hasPark And micValue >= parkMIC Then
                If countValue > 0 Then
                    If parkRow > 40 Then Err.Raise vbObjectError + 113, , "The PARKED DATA area is full at source row " & sourceRow & "."
                    target.Cells(parkRow, 9).Value2 = micValue
                    target.Cells(parkRow, 10).Value2 = Log(micValue) / Log(2#)
                    target.Cells(parkRow, 11).Value2 = countValue
                    parkRow = parkRow + 1
                End If
                GoTo NextDilution
            End If
            logMIC = CLng(WorksheetFunction.Round(Log(micValue) / Log(2#), 0))
            targetRow = 14 + logMIC
            If targetRow < 4 Or targetRow > 24 Then
                If countValue > 0 Then Err.Raise vbObjectError + 105, , "MIC " & micValue & " is outside the Ecoffinder input range and has a nonzero count."
            Else
                target.Cells(targetRow, 3).Value2 = CDbl(target.Cells(targetRow, 3).Value2) + countValue
                total = total + countValue
            End If
        End If
NextDilution:
    Next col
    If total <= 0 Then Err.Raise vbObjectError + 109, , "This approved row has no positive observation counts."
    LoadDistribution = total
End Function

Private Sub SetStartingValues(ByVal analysis As Worksheet, ByVal modalLog2 As Double, ByVal initialNest As Double)
    analysis.Range("E6:N6").Value2 = initialNest
    analysis.Range("E7:N7").Value2 = modalLog2
    analysis.Range("E8:N8").Value2 = 1
End Sub

' Mirror v21 Solve1 for candidates that the workbook can select in row 36.
' Keep the workbook's objective, parameter constraint and best-subset formulas.
Private Sub FitBatchSubsets(ByVal analysis As Worksheet)
    Dim col As Long, cutoff As Variant, result As Variant
    Dim objective As String, parameters As String, sd As String
    Const SolverPrefix As String = "Solver.xlam!"

    analysis.Calculate
    For col = 5 To 14
        cutoff = analysis.Cells(4, col).Value2
        If IsError(cutoff) Then Err.Raise vbObjectError + 121, , "Invalid ECOFFinder subset header."
        If IsNumeric(cutoff) Then
            If CDbl(cutoff) <= 9 Then
                objective = analysis.Cells(34, col).Address
                parameters = analysis.Cells(6, col).Resize(3).Address
                sd = analysis.Cells(8, col).Address

                Application.Run SolverPrefix & "SolverReset"
                Application.Run SolverPrefix & "SolverOk", objective, 2, 0, parameters, 1, "GRG Nonlinear"
                ' SolverOptions arguments 5 and 12 are StepThru and AssumeNonNeg.
                Application.Run SolverPrefix & "SolverOptions", , , , , False, , , , , , , False
                Application.Run SolverPrefix & "SolverAdd", sd, 3, "0"
                batchStopReason = 0
                result = Application.Run(SolverPrefix & "SolverSolve", True, "EcoffinderBatchSolverStep")
                If IsError(result) Then Err.Raise vbObjectError + 122, , "Solver could not run for subset " & cutoff & "."
                If result = 3 Or result = 10 Then
                    Err.Raise SolverLimitError, , "Solver reached its iteration or time limit at log2 subset " & cutoff & "."
                End If
                If batchStopReason <> 0 Then
                    Err.Raise SolverLimitError, , "Solver paused with reason " & batchStopReason & " at log2 subset " & cutoff & "."
                End If
                If result <> 0 And result <> 1 And result <> 2 Then
                    Err.Raise vbObjectError + 123, , "Solver returned status " & result & " for log2 subset " & cutoff & "."
                End If
            End If
        End If
    Next col
End Sub

Public Function EcoffinderBatchSolverStep(ByVal Reason As Integer) As Integer
    batchStopReason = Reason
    EcoffinderBatchSolverStep = 1
End Function

Private Function CloserNestStart(ByVal observations As Double, ByVal currentNest As Double) As Double
    Dim nextNest As Double
    nextNest = currentNest + (observations - currentNest) / 2
    If nextNest >= observations Then nextNest = observations - 1
    CloserNestStart = nextNest
End Function

Private Function FitHasValidResult(ByVal entry As Worksheet, ByVal analysis As Worksheet) As Boolean
    Dim selectedSubset As Variant, selectedMean As Variant, selectedSD As Variant
    Dim modeLog2 As Variant, maxLog2 As Variant
    Dim ecoff975 As Variant, ecoff99 As Variant, ecoff999 As Variant

    selectedSubset = analysis.Range("P4").Value2
    selectedMean = analysis.Range("P6").Value2
    selectedSD = analysis.Range("P8").Value2
    modeLog2 = entry.Range("J5").Value2
    maxLog2 = entry.Range("J6").Value2
    ecoff975 = entry.Range("J13").Value2
    ecoff99 = entry.Range("J14").Value2
    ecoff999 = entry.Range("J16").Value2

    If IsError(selectedSubset) Or IsError(selectedMean) Or IsError(selectedSD) Then Exit Function
    If IsError(modeLog2) Or IsError(maxLog2) Then Exit Function
    If IsError(ecoff975) Or IsError(ecoff99) Or IsError(ecoff999) Then Exit Function
    If Not IsNumeric(selectedSubset) Or Not IsNumeric(selectedMean) Or Not IsNumeric(selectedSD) Then Exit Function
    If Not IsNumeric(modeLog2) Or Not IsNumeric(maxLog2) Then Exit Function
    If Not IsNumeric(ecoff975) Or Not IsNumeric(ecoff99) Or Not IsNumeric(ecoff999) Then Exit Function
    If CDbl(selectedSD) <= 0 Then Exit Function
    If CDbl(selectedSubset) < CDbl(modeLog2) + 1 Then Exit Function
    If CDbl(selectedSubset) > CDbl(maxLog2) Then Exit Function
    If CDbl(ecoff975) <= 0 Or CDbl(ecoff99) <= 0 Or CDbl(ecoff999) <= 0 Then Exit Function

    FitHasValidResult = True
End Function

Private Function SolverStartsUnchanged(ByVal analysis As Worksheet, ByVal initialNest As Double, ByVal modalLog2 As Double) As Boolean
    Dim col As Long
    For col = 5 To 14
        If Not IsNumeric(analysis.Cells(6, col).Value2) Or _
           Not IsNumeric(analysis.Cells(7, col).Value2) Or _
           Not IsNumeric(analysis.Cells(8, col).Value2) Then Exit Function
        If Abs(CDbl(analysis.Cells(6, col).Value2) - initialNest) > 0.0000001 Then Exit Function
        If Abs(CDbl(analysis.Cells(7, col).Value2) - modalLog2) > 0.0000001 Then Exit Function
        If Abs(CDbl(analysis.Cells(8, col).Value2) - 1#) > 0.0000001 Then Exit Function
    Next col
    SolverStartsUnchanged = True
End Function

Private Sub WriteResultHeaders(ByVal ws As Worksheet)
    Dim headers As Variant, i As Long
    headers = Array("Source row", "Distribution ID", "Species", "Agent", "Source status", "Source review note", "Observations", _
                    "Modal MIC", "Mode log2 MIC", "Max log2 MIC", "Selected subset log2 MIC", _
                    "Selected log2 mean", "Selected log2 SD", "CV", _
                    "ECOFF 97.5% exact", "ECOFF 99% exact", "ECOFF 99.9% exact", "Fit status", "Fit error", _
                    "Nest start 1", "Mean start 1", "SD start 1", _
                    "Nest start 2", "Mean start 2", "SD start 2", _
                    "Nest start 3", "Mean start 3", "SD start 3")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
    Next i
    ws.Rows(1).Font.Bold = True
End Sub

Private Sub WriteResultRow(ByVal out As Worksheet, ByVal outRow As Long, ByVal source As Worksheet, _
                           ByVal sourceRow As Long, ByVal idCol As Long, ByVal speciesCol As Long, ByVal agentCol As Long, _
                           ByVal statusCol As Long, ByVal noteCol As Long, ByVal observations As Double, _
                           ByVal entry As Worksheet, ByVal analysis As Worksheet, _
                           ByVal fitStatusText As String, ByVal failureText As String, ByVal startValues As Variant)
    Dim values As Variant, i As Long, attempt As Long, startCol As Long
    values = Array(sourceRow, DistributionIDValue(source, sourceRow, idCol), source.Cells(sourceRow, speciesCol).Value2, source.Cells(sourceRow, agentCol).Value2, _
                   source.Cells(sourceRow, statusCol).Value2, SourceNoteValue(source, sourceRow, noteCol), observations, _
                   entry.Range("J4").Value, entry.Range("J5").Value, entry.Range("J6").Value, _
                   analysis.Range("P4").Value, analysis.Range("P6").Value, analysis.Range("P8").Value, entry.Range("J9").Value, _
                   entry.Range("J13").Value, entry.Range("J14").Value, entry.Range("J16").Value)
    For i = LBound(values) To UBound(values)
        If i < 7 Or fitStatusText = "Completed" Then out.Cells(outRow, i + 1).Value = values(i)
    Next i
    For attempt = 1 To 3
        startCol = 20 + (attempt - 1) * 3
        out.Cells(outRow, startCol).Value = startValues(attempt, 1)
        out.Cells(outRow, startCol + 1).Value = startValues(attempt, 2)
        out.Cells(outRow, startCol + 2).Value = startValues(attempt, 3)
    Next attempt
    out.Cells(outRow, FitStatusColumn).Value = fitStatusText
    out.Cells(outRow, FitErrorColumn).Value = failureText
End Sub

Private Function DistributionIDValue(ByVal source As Worksheet, ByVal sourceRow As Long, ByVal idCol As Long) As Variant
    If idCol > 0 Then
        DistributionIDValue = source.Cells(sourceRow, idCol).Value2
    Else
        DistributionIDValue = "No ID column"
    End If
End Function

Private Function SourceNoteValue(ByVal source As Worksheet, ByVal sourceRow As Long, ByVal noteCol As Long) As Variant
    If noteCol > 0 Then
        SourceNoteValue = source.Cells(sourceRow, noteCol).Value2
    Else
        SourceNoteValue = vbNullString
    End If
End Function

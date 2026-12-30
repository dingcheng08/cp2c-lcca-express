Attribute VB_Name = "modMonteCarloPilot"
Option Explicit

' 100-trial pilot for LCCA-v8.xlsm.
' Cost/SY is sampled as Normal(mean = Treatment Database column C,
' standard deviation = column D), with non-positive draws rejected and redrawn.
' A treatment's sampled unit cost is shared by all occurrences/scenarios in a trial.
' Service life, schedule, project area, period and discount rate stay at their workbook values.
' The economics deliberately match modLCCACalculations, including its existing salvage rule.

Private Const MC_INPUT_SHEET As String = "LCCA input and calculation"
Private Const MC_DATABASE_SHEET As String = "Treatment Database"
Private Const MC_RESULTS_SHEET As String = "Simulation Results"
Private Const MC_TRIALS As Long = 100
Private Const MC_FIRST_ROW As Long = 15
Private Const MC_LAST_ROW As Long = 2682
Private Const MC_FIRST_SCENARIO_COL As Long = 1
Private Const MC_BLOCK_WIDTH As Long = 9
Private Const MC_MAX_SCENARIOS As Long = 20
Private Const MC_DB_FIRST_ROW As Long = 7
Private Const MC_RNG_VERSION As String = "Park-Miller-16807-v1"
Private Const MC_MODULUS As Double = 2147483647#
Private mMCRngState As Double

Public Sub RunMonteCarlo100()
    Dim wi As Worksheet, wd As Worksheet, wr As Worksheet
    Dim scenarioCount As Long, treatmentCount As Long
    Dim scenarioTitles() As String, scenarioStarts() As Long, scenarioNumbers() As Long
    Dim treatmentData As Variant
    Dim unitCostDraws() As Double
    Dim trialNPW() As Double, trialPVCost() As Double, trialPVSalvage() As Double
    Dim outputData() As Variant, summaryData() As Variant
    Dim seedValue As Long, trial As Long, s As Long, t As Long
    Dim period As Double, discountRate As Double, functionalUnit As Double
    Dim pvCost As Double, pvSalvage As Double, baseCost As Double, factor As Double
    Dim life As Double, workYear As Double, sampledUnitCost As Double
    Dim treatmentName As String, treatmentIndex As Long
    Dim outputStart As Long, trialStart As Long, summaryTitleRow As Long
    Dim rowOut As Long, lastOutputRow As Long
    Dim runID As String, runTime As Date
    Dim savedEvents As Boolean, savedScreen As Boolean, stateSaved As Boolean
    Dim inputText As String

    On Error GoTo Failed
    inputText = InputBox("Enter an integer random seed from 1 to 2147483646.", _
                         "100-trial Monte Carlo")
    If Len(Trim$(inputText)) = 0 Then Exit Sub
    If Not IsNumeric(inputText) Then Err.Raise vbObjectError + 700, , "Seed must be a whole number."
    If CDbl(inputText) <> Fix(CDbl(inputText)) Then _
        Err.Raise vbObjectError + 701, , "Seed must be a whole number."
    If CDbl(inputText) < 1 Or CDbl(inputText) > 2147483646# Then _
        Err.Raise vbObjectError + 702, , "Seed must be from 1 to 2147483646."
    seedValue = CLng(inputText)

    Set wi = ThisWorkbook.Worksheets(MC_INPUT_SHEET)
    Set wd = ThisWorkbook.Worksheets(MC_DATABASE_SHEET)
    scenarioCount = LoadScenarioBlocks(wi, scenarioTitles, scenarioStarts, scenarioNumbers)
    If scenarioCount = 0 Then Err.Raise vbObjectError + 703, , "No scenarios with treatment rows were found."

    functionalUnit = MCNumber(wd.Range("B2").Value2)
    If functionalUnit <= 0 Then Err.Raise vbObjectError + 704, , "Treatment Database!B2 must be greater than zero."
    treatmentData = LoadMCTreatments(wd, treatmentCount)
    If treatmentCount = 0 Then Err.Raise vbObjectError + 705, , "No treatment rows were found."

    ReDim unitCostDraws(1 To treatmentCount)
    ReDim trialNPW(1 To MC_TRIALS, 1 To scenarioCount)
    ReDim trialPVCost(1 To MC_TRIALS, 1 To scenarioCount)
    ReDim trialPVSalvage(1 To MC_TRIALS, 1 To scenarioCount)
    ReDim outputData(1 To MC_TRIALS * scenarioCount, 1 To 9)
    ReDim summaryData(1 To scenarioCount, 1 To 9)

    savedEvents = Application.EnableEvents
    savedScreen = Application.ScreenUpdating
    stateSaved = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    MCSeedRNG seedValue
    runID = Format$(Now, "yyyymmdd_hhnnss")
    runTime = Now

    For trial = 1 To MC_TRIALS
        ' One common sampled unit cost per treatment for all scenarios in this trial.
        For t = 1 To treatmentCount
            If Len(Trim$(MCText(treatmentData(t, 1)))) > 0 Then
                unitCostDraws(t) = MCSamplePositiveNormal( _
                    MCNumber(treatmentData(t, 3)), MCNumber(treatmentData(t, 4)))
            Else
                unitCostDraws(t) = 0#
            End If
        Next t

        For s = 1 To scenarioCount
            period = MCNumber(wi.Cells(8, scenarioStarts(s) + 1).Value2)
            discountRate = MCNumber(wi.Cells(8, scenarioStarts(s) + 4).Value2) / 100#
            If period <= 0 Then _
                Err.Raise vbObjectError + 706, , "Analysis period is invalid for " & scenarioTitles(s) & "."
            If discountRate <= -1 Then _
                Err.Raise vbObjectError + 707, , "Discount rate is invalid for " & scenarioTitles(s) & "."

            pvCost = 0
            pvSalvage = 0
            For t = MC_FIRST_ROW To MC_LAST_ROW
                treatmentName = MCText(wi.Cells(t, scenarioStarts(s) + 1).Value2)
                If Len(Trim$(treatmentName)) > 0 Then
                    treatmentIndex = MCFindTreatment(treatmentData, treatmentCount, treatmentName)
                    If treatmentIndex = 0 Then _
                        Err.Raise vbObjectError + 708, , "Unknown treatment in " & scenarioTitles(s) & _
                            " at row " & CStr(t) & ": " & treatmentName
                    If Not IsNumeric(wi.Cells(t, scenarioStarts(s) + 3).Value2) Then _
                        Err.Raise vbObjectError + 709, , "Year of work is blank or invalid in " & _
                            scenarioTitles(s) & " at row " & CStr(t) & "."
                    workYear = CDbl(wi.Cells(t, scenarioStarts(s) + 3).Value2)
                    If workYear < 0 Then _
                        Err.Raise vbObjectError + 710, , "Year of work cannot be negative in " & _
                            scenarioTitles(s) & " at row " & CStr(t) & "."

                    life = MCNumber(treatmentData(treatmentIndex, 7))
                    If life <= 0 Then _
                        Err.Raise vbObjectError + 711, , "Service life must be greater than zero for " & treatmentName & "."
                    If workYear <= period Then
                        sampledUnitCost = unitCostDraws(treatmentIndex)
                        baseCost = sampledUnitCost * functionalUnit
                        factor = (1# + discountRate) ^ (-workYear)
                        pvCost = pvCost + baseCost * factor

                        ' Preserve the current visible VBA calculation's salvage convention.
                        If workYear + life >= period Then
                            pvSalvage = pvSalvage - _
                                ((workYear + life - period) / life) * baseCost * factor
                        End If
                    End If
                End If
            Next t

            trialPVCost(trial, s) = pvCost
            trialPVSalvage(trial, s) = pvSalvage
            trialNPW(trial, s) = pvCost + pvSalvage
        Next s
    Next trial

    Set wr = GetOrCreateResultsSheet()
    lastOutputRow = wr.Cells(wr.Rows.Count, 1).End(xlUp).Row
    If lastOutputRow = 1 And Len(MCText(wr.Cells(1, 1).Value2)) = 0 Then
        outputStart = 1
    Else
        outputStart = lastOutputRow + 2
    End If

    wr.Cells(outputStart, 1).Value2 = "100-trial Monte Carlo pilot"
    wr.Cells(outputStart + 1, 1).Value2 = "Run ID"
    wr.Cells(outputStart + 1, 2).Value2 = runID
    wr.Cells(outputStart + 1, 3).Value2 = "Run time"
    wr.Cells(outputStart + 1, 4).Value = runTime
    wr.Cells(outputStart + 1, 5).Value2 = "Seed"
    wr.Cells(outputStart + 1, 6).Value2 = seedValue
    wr.Cells(outputStart + 1, 7).Value2 = "RNG"
    wr.Cells(outputStart + 1, 8).Value2 = MC_RNG_VERSION
    wr.Cells(outputStart + 1, 9).Value2 = "Cost model: positive-truncated normal; shared by treatment within trial"

    trialStart = outputStart + 2
    wr.Cells(trialStart, 1).Resize(1, 9).Value = Array( _
        "Trial", "Scenario number", "Scenario", "PV cost", "PV salvage", "NPW", _
        "Analysis period", "Discount rate (%)", "Seed")

    rowOut = 0
    For trial = 1 To MC_TRIALS
        For s = 1 To scenarioCount
            rowOut = rowOut + 1
            outputData(rowOut, 1) = trial
            outputData(rowOut, 2) = scenarioNumbers(s)
            outputData(rowOut, 3) = scenarioTitles(s)
            outputData(rowOut, 4) = trialPVCost(trial, s)
            outputData(rowOut, 5) = trialPVSalvage(trial, s)
            outputData(rowOut, 6) = trialNPW(trial, s)
            outputData(rowOut, 7) = MCNumber(wi.Cells(8, scenarioStarts(s) + 1).Value2)
            outputData(rowOut, 8) = MCNumber(wi.Cells(8, scenarioStarts(s) + 4).Value2)
            outputData(rowOut, 9) = seedValue
        Next s
    Next trial
    wr.Cells(trialStart + 1, 1).Resize(UBound(outputData, 1), 9).Value2 = outputData

    summaryTitleRow = trialStart + UBound(outputData, 1) + 2
    wr.Cells(summaryTitleRow, 1).Value2 = "Scenario summary (100 trials)"
    wr.Cells(summaryTitleRow + 1, 1).Resize(1, 9).Value = Array( _
        "Scenario number", "Scenario", "Mean NPW", "Median NPW", "Sample SD", _
        "Minimum NPW", "P05 NPW", "P95 NPW", "Maximum NPW")
    For s = 1 To scenarioCount
        summaryData(s, 1) = scenarioNumbers(s)
        summaryData(s, 2) = scenarioTitles(s)
        summaryData(s, 3) = MCAverage(trialNPW, s)
        summaryData(s, 4) = MCPercentile(trialNPW, s, 0.5)
        summaryData(s, 5) = MCSampleSD(trialNPW, s)
        summaryData(s, 6) = MCPercentile(trialNPW, s, 0#)
        summaryData(s, 7) = MCPercentile(trialNPW, s, 0.05)
        summaryData(s, 8) = MCPercentile(trialNPW, s, 0.95)
        summaryData(s, 9) = MCPercentile(trialNPW, s, 1#)
    Next s
    wr.Cells(summaryTitleRow + 2, 1).Resize(scenarioCount, 9).Value2 = summaryData
    wr.Columns("A:I").AutoFit
    wr.Range(wr.Cells(trialStart + 1, 4), _
             wr.Cells(trialStart + UBound(outputData, 1), 6)).NumberFormat = "$#,##0.00;-$#,##0.00"
    wr.Range(wr.Cells(summaryTitleRow + 2, 3), _
             wr.Cells(summaryTitleRow + 1 + scenarioCount, 9)).NumberFormat = "$#,##0.00;-$#,##0.00"
    wr.Activate
    wr.Cells(summaryTitleRow + 2, 1).Select

    RestoreMCState savedEvents, savedScreen
    MsgBox "100 trials completed. Results and summary were appended to '" & MC_RESULTS_SHEET & _
           "'. Re-run with the same seed and unchanged inputs to check replay.", _
           vbInformation, "Monte Carlo pilot"
    Exit Sub

Failed:
    If stateSaved Then RestoreMCState savedEvents, savedScreen
    MsgBox "Monte Carlo pilot stopped: " & Err.Description, vbExclamation, "Monte Carlo pilot"
End Sub

Private Function LoadScenarioBlocks(ByVal wi As Worksheet, ByRef titles() As String, _
                                    ByRef starts() As Long, ByRef scenarioNumbers() As Long) As Long
    Dim i As Long, c As Long, foundGap As Boolean, title As String, treatmentCol As Long
    ReDim titles(1 To MC_MAX_SCENARIOS)
    ReDim starts(1 To MC_MAX_SCENARIOS)
    ReDim scenarioNumbers(1 To MC_MAX_SCENARIOS)
    For i = 1 To MC_MAX_SCENARIOS
        c = MC_FIRST_SCENARIO_COL + (i - 1) * MC_BLOCK_WIDTH
        title = Trim$(MCText(wi.Cells(7, c + 3).Value2))
        If Len(title) = 0 Then
            foundGap = True
        Else
            If foundGap Then Err.Raise vbObjectError + 712, , "Scenario titles have a gap before " & title & "."
            treatmentCol = c + 1
            If Application.WorksheetFunction.CountA( _
                wi.Range(wi.Cells(MC_FIRST_ROW, treatmentCol), wi.Cells(MC_LAST_ROW, treatmentCol))) > 0 Then
                LoadScenarioBlocks = LoadScenarioBlocks + 1
                titles(LoadScenarioBlocks) = title
                starts(LoadScenarioBlocks) = c
                scenarioNumbers(LoadScenarioBlocks) = i
            End If
        End If
    Next i
    If LoadScenarioBlocks > 0 Then
        ReDim Preserve titles(1 To LoadScenarioBlocks)
        ReDim Preserve starts(1 To LoadScenarioBlocks)
        ReDim Preserve scenarioNumbers(1 To LoadScenarioBlocks)
    End If
End Function

Private Function LoadMCTreatments(ByVal wd As Worksheet, ByRef count As Long) As Variant
    Dim lastRow As Long
    lastRow = wd.Cells(wd.Rows.Count, 1).End(xlUp).Row
    If lastRow < MC_DB_FIRST_ROW Then Exit Function
    LoadMCTreatments = wd.Range("A" & MC_DB_FIRST_ROW & ":G" & lastRow).Value2
    count = UBound(LoadMCTreatments, 1)
End Function

Private Function MCFindTreatment(ByRef data As Variant, ByVal count As Long, _
                                 ByVal sought As String) As Long
    Dim i As Long
    For i = 1 To count
        If StrComp(Trim$(MCText(data(i, 1))), Trim$(sought), vbTextCompare) = 0 Then
            MCFindTreatment = i
            Exit Function
        End If
    Next i
End Function

Private Function MCSamplePositiveNormal(ByVal meanValue As Double, ByVal sdValue As Double) As Double
    Dim attempt As Long, draw As Double
    If meanValue <= 0 Then Err.Raise vbObjectError + 713, , "Treatment unit-cost mean must be greater than zero."
    If sdValue < 0 Then Err.Raise vbObjectError + 714, , "Treatment unit-cost standard deviation cannot be negative."
    If sdValue = 0 Then
        MCSamplePositiveNormal = meanValue
        Exit Function
    End If
    For attempt = 1 To 10000
        draw = meanValue + sdValue * MCStandardNormal()
        If draw > 0 Then
            MCSamplePositiveNormal = draw
            Exit Function
        End If
    Next attempt
    Err.Raise vbObjectError + 715, , "Could not draw a positive treatment cost after 10,000 attempts."
End Function

Private Function MCStandardNormal() As Double
    Dim u1 As Double, u2 As Double
    u1 = MCUniform()
    u2 = MCUniform()
    MCStandardNormal = Sqr(-2# * Log(u1)) * Cos(6.28318530717959# * u2)
End Function

Private Sub MCSeedRNG(ByVal seed As Long)
    mMCRngState = CDbl(seed)
End Sub

' Park-Miller minimal-standard generator with Schrage's overflow-safe step.
Private Function MCUniform() As Double
    Dim q As Double, remainder As Double, nextState As Double
    q = Int(mMCRngState / 127773#)
    remainder = mMCRngState - q * 127773#
    nextState = 16807# * remainder - 2836# * q
    If nextState <= 0 Then nextState = nextState + MC_MODULUS
    mMCRngState = nextState
    MCUniform = mMCRngState / MC_MODULUS
End Function

Private Function MCAverage(ByRef values() As Double, ByVal scenario As Long) As Double
    Dim i As Long, total As Double
    For i = LBound(values, 1) To UBound(values, 1): total = total + values(i, scenario): Next i
    MCAverage = total / (UBound(values, 1) - LBound(values, 1) + 1)
End Function

Private Function MCSampleSD(ByRef values() As Double, ByVal scenario As Long) As Double
    Dim i As Long, avg As Double, total As Double, n As Long
    n = UBound(values, 1) - LBound(values, 1) + 1
    If n < 2 Then Exit Function
    avg = MCAverage(values, scenario)
    For i = LBound(values, 1) To UBound(values, 1)
        total = total + (values(i, scenario) - avg) ^ 2
    Next i
    MCSampleSD = Sqr(total / (n - 1))
End Function

Private Function MCPercentile(ByRef values() As Double, ByVal scenario As Long, _
                              ByVal probability As Double) As Double
    Dim sorted() As Double, i As Long, j As Long, value As Double
    Dim position As Double, lowerIndex As Long, fraction As Double
    ReDim sorted(LBound(values, 1) To UBound(values, 1))
    For i = LBound(values, 1) To UBound(values, 1)
        sorted(i) = values(i, scenario)
    Next i
    For i = LBound(sorted) + 1 To UBound(sorted)
        value = sorted(i)
        j = i - 1
        Do While j >= LBound(sorted)
            If sorted(j) <= value Then Exit Do
            sorted(j + 1) = sorted(j)
            j = j - 1
        Loop
        sorted(j + 1) = value
    Next i
    If probability <= 0 Then MCPercentile = sorted(LBound(sorted)): Exit Function
    If probability >= 1 Then MCPercentile = sorted(UBound(sorted)): Exit Function
    position = LBound(sorted) + probability * (UBound(sorted) - LBound(sorted))
    lowerIndex = Int(position)
    fraction = position - lowerIndex
    MCPercentile = sorted(lowerIndex) + fraction * (sorted(lowerIndex + 1) - sorted(lowerIndex))
End Function

Private Function GetOrCreateResultsSheet() As Worksheet
    On Error Resume Next
    Set GetOrCreateResultsSheet = ThisWorkbook.Worksheets(MC_RESULTS_SHEET)
    On Error GoTo 0
    If GetOrCreateResultsSheet Is Nothing Then
        Set GetOrCreateResultsSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrCreateResultsSheet.Name = MC_RESULTS_SHEET
    End If
End Function

Private Function MCNumber(ByVal value As Variant) As Double
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    If IsNumeric(value) Then MCNumber = CDbl(value)
End Function

Private Function MCText(ByVal value As Variant) As String
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    MCText = CStr(value)
End Function

Private Sub RestoreMCState(ByVal savedEvents As Boolean, ByVal savedScreen As Boolean)
    Application.EnableEvents = savedEvents
    Application.ScreenUpdating = savedScreen
End Sub

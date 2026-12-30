Attribute VB_Name = "modLCCACalculations"
Option Explicit

' Recalculates the visible scenario blocks directly. No button and no
' Internal Calculations sheet are required.
' Keep all the code in this one module. With the button code in a second module, Excel's VBA
' engine sometimes crashed when a macro was started, once the file had been saved and reopened.
Private Const INPUT_SHEET As String = "LCCA input and calculation"
Private Const DATABASE_SHEET As String = "Treatment Database"
Private Const FIRST_DATA_ROW As Long = 15
Private Const LAST_DATA_ROW As Long = 2682
Private Const FIRST_SCENARIO_COL As Long = 1       ' A
Private Const INPUT_BLOCK_WIDTH As Long = 9
Private Const MAX_SCENARIOS As Long = 20
Private Const FIRST_ADDED_SCENARIO As Long = 2      ' Scenario 3; Scenarios 1 and 2 always stay
Private Const FIRST_TREATMENT_ROW As Long = 7
Private Const NEED_AC_FIRST_ROW As Long = 16
Private Const LOOKUP_LAST_ROW As Long = 2005
Private Const CLEAR_NAME As String = "Clear button "
Private Const REMOVE_NAME As String = "Remove button "
Private Const REMOVE_WIDTH As Double = 175
Private Const GAP_BETWEEN_BUTTONS As Double = 10
Private mLastCalculationSucceeded As Boolean

Public Sub RecalculateAllScenarios()
    Dim wi As Worksheet
    Dim wd As Worksheet
    Dim savedEvents As Boolean
    Dim savedScreen As Boolean
    Dim appStateSaved As Boolean
    Dim treatmentData As Variant
    Dim needACList As Variant
    Dim acOverlayList As Variant
    Dim treatmentCount As Long
    Dim functionalUnit As Double
    Dim scenarioIndex As Long

    On Error GoTo Failed
    mLastCalculationSucceeded = False
    Set wi = ThisWorkbook.Worksheets(INPUT_SHEET)
    Set wd = ThisWorkbook.Worksheets(DATABASE_SHEET)

    savedEvents = Application.EnableEvents
    savedScreen = Application.ScreenUpdating
    appStateSaved = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    wd.Calculate
    functionalUnit = NumberOrZero(wd.Range("B2").Value2)
    treatmentData = LoadTreatmentData(wd, treatmentCount)
    needACList = wd.Range("L" & NEED_AC_FIRST_ROW & ":L" & LOOKUP_LAST_ROW).Value2
    acOverlayList = wd.Range("N" & NEED_AC_FIRST_ROW & ":N" & LOOKUP_LAST_ROW).Value2

    For scenarioIndex = 0 To MAX_SCENARIOS - 1
        If Len(Trim$(TextOrEmpty(wi.Cells(7, 4 + scenarioIndex * INPUT_BLOCK_WIDTH).Value2))) > 0 Then
            RecalculateOneScenario wi, scenarioIndex, treatmentData, treatmentCount, _
                                   functionalUnit, needACList, acOverlayList
        End If
    Next scenarioIndex

    mLastCalculationSucceeded = True
    RestoreApplicationState savedEvents, savedScreen
    Exit Sub

Failed:
    If appStateSaved Then RestoreApplicationState savedEvents, savedScreen
    MsgBox "Scenario calculations were not completed: " & Err.Description, _
           vbExclamation, "LCCA calculations"
End Sub

Public Sub AddNextScenario()
    Dim wi As Worksheet
    Dim scenarioIndex As Long
    Dim checkIndex As Long
    Dim sourceStartCol As Long
    Dim destinationStartCol As Long
    Dim titleCell As Range
    Dim sourceBlock As Range
    Dim i As Long
    Dim message As String
    Dim savedEvents As Boolean
    Dim savedScreen As Boolean
    Dim appStateSaved As Boolean
    Dim savedCopyObjects As Boolean

    On Error GoTo Failed
    Set wi = ThisWorkbook.Worksheets(INPUT_SHEET)

    ' Find the first empty title after the consecutive scenarios already present.
    scenarioIndex = MAX_SCENARIOS
    For i = 0 To MAX_SCENARIOS - 1
        Set titleCell = wi.Cells(7, 4 + i * INPUT_BLOCK_WIDTH)
        If Len(Trim$(TextOrEmpty(titleCell.Value2))) = 0 Then
            scenarioIndex = i
            Exit For
        End If
    Next i
    If scenarioIndex = MAX_SCENARIOS Then _
        Err.Raise vbObjectError + 304, , "The 20-scenario limit has been reached."

    ' Refuse to create into a gap because that would make scenario numbers ambiguous.
    For checkIndex = scenarioIndex + 1 To MAX_SCENARIOS - 1
        If Len(Trim$(TextOrEmpty(wi.Cells(7, 4 + checkIndex * INPUT_BLOCK_WIDTH).Value2))) > 0 Then
            Err.Raise vbObjectError + 305, , _
                "There is a blank scenario slot before an existing scenario. Please fix the titles first."
        End If
    Next checkIndex

    sourceStartCol = FIRST_SCENARIO_COL
    destinationStartCol = FIRST_SCENARIO_COL + scenarioIndex * INPUT_BLOCK_WIDTH
    If destinationStartCol + INPUT_BLOCK_WIDTH - 1 > wi.Columns.Count Then _
        Err.Raise vbObjectError + 306, , "There is no room for another scenario block."

    savedEvents = Application.EnableEvents
    savedScreen = Application.ScreenUpdating
    savedCopyObjects = SetCopyObjectsWithCells(False)
    appStateSaved = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    ' Buttons are still here if the last scenario's columns were deleted by hand.
    HideScenarioButtons wi, destinationStartCol

    ' Copy cells only, so sheet buttons and shapes do not get duplicated. Deleting a copied
    ' button afterwards is not enough: Mac Excel refuses to delete the copy of the Add Scenario
    ' button while its macro runs.
    Set sourceBlock = wi.Range(wi.Cells(1, sourceStartCol), _
                               wi.Cells(LAST_DATA_ROW, sourceStartCol + INPUT_BLOCK_WIDTH - 1))
    sourceBlock.Copy Destination:=wi.Cells(1, destinationStartCol)
    SetCopyObjectsWithCells savedCopyObjects
    Application.CutCopyMode = False

    ' Number the new scenario straight away. The copy carries Scenario 1's title, which would
    ' stay if a later step failed.
    wi.Cells(7, destinationStartCol + 3).Value2 = "Scenario " & CStr(scenarioIndex + 1)
    wi.Cells(8, destinationStartCol + 7).ClearContents
    wi.Cells(10, destinationStartCol + 7).ClearContents

    ' Remove any copied form buttons from the destination block only.
    DeleteFormButtonsInScenarioBlock wi, destinationStartCol

    For i = 0 To INPUT_BLOCK_WIDTH - 1
        wi.Columns(destinationStartCol + i).ColumnWidth = _
            wi.Columns(sourceStartCol + i).ColumnWidth
    Next i

    ' Clear user inputs and all copied calculated outputs. Formatting and validation stay.
    wi.Range(wi.Cells(FIRST_DATA_ROW, destinationStartCol + 1), _
             wi.Cells(LAST_DATA_ROW, destinationStartCol + 1)).ClearContents
    wi.Range(wi.Cells(FIRST_DATA_ROW, destinationStartCol + 3), _
             wi.Cells(LAST_DATA_ROW, destinationStartCol + 3)).ClearContents
    wi.Range(wi.Cells(FIRST_DATA_ROW, destinationStartCol), _
             wi.Cells(LAST_DATA_ROW, destinationStartCol)).ClearContents
    wi.Range(wi.Cells(FIRST_DATA_ROW, destinationStartCol + 2), _
             wi.Cells(LAST_DATA_ROW, destinationStartCol + 2)).ClearContents
    wi.Range(wi.Cells(FIRST_DATA_ROW, destinationStartCol + 4), _
             wi.Cells(LAST_DATA_ROW, destinationStartCol + 8)).ClearContents

    RestoreApplicationState savedEvents, savedScreen
    RecalculateAllScenarios
    If Not mLastCalculationSucceeded Then _
        Err.Raise vbObjectError + 307, , "The new scenario was copied, but its calculation did not finish."

    message = "Scenario " & CStr(scenarioIndex + 1) & " was added. Its treatment and year inputs are blank."
    If Not ShowScenarioButtons(wi, destinationStartCol) Then _
        message = message & " Its buttons could not be shown."

    wi.Activate
    wi.Cells(7, destinationStartCol + 3).Select
    MsgBox message, vbInformation, "Add Scenario"
    Exit Sub

Failed:
    Application.CutCopyMode = False
    If appStateSaved Then
        SetCopyObjectsWithCells savedCopyObjects
        RestoreApplicationState savedEvents, savedScreen
    End If
    MsgBox "Scenario was not added: " & Err.Description, vbExclamation, "Add Scenario"
End Sub

Public Sub RemoveButtonsFromLastScenario()
    Dim wi As Worksheet
    Dim scenarioIndex As Long
    Dim i As Long

    On Error GoTo Failed
    Set wi = ThisWorkbook.Worksheets(INPUT_SHEET)
    scenarioIndex = -1

    For i = 0 To MAX_SCENARIOS - 1
        If Len(Trim$(TextOrEmpty(wi.Cells(7, 4 + i * INPUT_BLOCK_WIDTH).Value2))) > 0 Then
            scenarioIndex = i
        End If
    Next i

    If scenarioIndex < 1 Then _
        Err.Raise vbObjectError + 308, , "No added scenario block was found."

    HideScenarioButtons wi, FIRST_SCENARIO_COL + scenarioIndex * INPUT_BLOCK_WIDTH
    DeleteFormButtonsInScenarioBlock wi, FIRST_SCENARIO_COL + scenarioIndex * INPUT_BLOCK_WIDTH
    MsgBox "Form buttons were removed from Scenario " & CStr(scenarioIndex + 1) & ".", _
           vbInformation, "Scenario buttons"
    Exit Sub

Failed:
    MsgBox "Buttons were not removed: " & Err.Description, vbExclamation, "Scenario buttons"
End Sub

Private Sub DeleteFormButtonsInScenarioBlock(ByVal wi As Worksheet, ByVal firstCol As Long)
    Dim i As Long
    Dim shp As Shape

    For i = wi.Shapes.Count To 1 Step -1
        Set shp = ShapeOrNothing(wi, i)
        If Not shp Is Nothing Then
            If IsCopiedScenarioButton(shp, firstCol) Then DeleteShape shp
        End If
    Next i
End Sub

' While a Treatment cell is selected, Mac Excel counts its dropdown arrow in Shapes.Count, but
' asking for that shape fails with "The index into the specified collection is out of bounds".
Private Function ShapeOrNothing(ByVal wi As Worksheet, ByVal shapeIndex As Long) As Shape
    On Error Resume Next
    Set ShapeOrNothing = wi.Shapes(shapeIndex)
End Function

' A button Excel will not delete is left alone rather than stopping the macro.
Private Sub DeleteShape(ByVal shp As Shape)
    On Error Resume Next
    shp.Delete
End Sub

' Returns the previous setting. Leaves it unchanged if this Excel does not support it.
Private Function SetCopyObjectsWithCells(ByVal copyObjects As Boolean) As Boolean
    On Error Resume Next
    SetCopyObjectsWithCells = Application.CopyObjectsWithCells
    Application.CopyObjectsWithCells = copyObjects
End Function

' A visible button in the block, such as the copy of Scenario 1's Add Scenario button. Hidden
' buttons are the spare scenario buttons, which are kept.
Private Function IsCopiedScenarioButton(ByVal shp As Shape, ByVal firstCol As Long) As Boolean
    ' The dropdown arrow Excel shows on a Treatment cell is also a form control, and reading
    ' its properties can raise an error (on Mac even FormControlType). Such shapes are skipped.
    On Error GoTo NotAButton
    If shp.Type <> msoFormControl Then Exit Function
    If shp.FormControlType <> xlButtonControl Then Exit Function
    If Not shp.Visible Then Exit Function
    IsCopiedScenarioButton = shp.TopLeftCell.Column >= firstCol _
                             And shp.TopLeftCell.Column <= firstCol + INPUT_BLOCK_WIDTH - 1
    Exit Function

NotAButton:
    IsCopiedScenarioButton = False
End Function

Public Sub RemoveInternalCalculationsSheet()
    Dim wi As Worksheet
    Dim calcSheet As Worksheet
    Dim cell As Range
    Dim formulaCells As Range
    Dim i As Long
    Dim savedAlerts As Boolean

    On Error GoTo Failed
    Set wi = ThisWorkbook.Worksheets(INPUT_SHEET)
    Set calcSheet = ThisWorkbook.Worksheets("Internal Calculations")

    RecalculateAllScenarios
    If Not mLastCalculationSucceeded Then _
        Err.Raise vbObjectError + 303, , "Scenario recalculation failed. The old sheet is still needed."

    ' Stop if any formula on the visible input sheet still needs the old tab.
    On Error Resume Next
    Set formulaCells = wi.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo Failed
    If Not formulaCells Is Nothing Then
        For Each cell In formulaCells.Cells
            If InStr(1, cell.Formula, "Internal Calculations", vbTextCompare) > 0 Then
                Err.Raise vbObjectError + 301, , _
                    "A formula still refers to Internal Calculations at " & cell.Address(False, False)
            End If
        Next cell
    End If

    ' Remove obsolete names that pointed to the old calculation tab or were already broken.
    For i = ThisWorkbook.Names.Count To 1 Step -1
        If InStr(1, ThisWorkbook.Names(i).RefersTo, "Internal Calculations", vbTextCompare) > 0 _
           Or InStr(1, ThisWorkbook.Names(i).RefersTo, "#REF!", vbTextCompare) > 0 Then
            ThisWorkbook.Names(i).Delete
        End If
    Next i

    savedAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    calcSheet.Delete
    Application.DisplayAlerts = savedAlerts
    MsgBox "Internal Calculations was removed. The visible scenario results are now maintained by VBA.", _
           vbInformation, "LCCA calculations"
    Exit Sub

Failed:
    If savedAlerts Or Application.DisplayAlerts = False Then Application.DisplayAlerts = savedAlerts
    MsgBox "The calculation sheet was not removed: " & Err.Description, _
           vbExclamation, "LCCA calculations"
End Sub

Private Sub RecalculateOneScenario(ByVal wi As Worksheet, ByVal scenarioIndex As Long, _
                                   ByRef treatmentData As Variant, ByVal treatmentCount As Long, _
                                   ByVal functionalUnit As Double, ByRef needACList As Variant, _
                                   ByRef acOverlayList As Variant)
    Dim startCol As Long
    Dim treatmentCol As Long
    Dim yearCol As Long
    Dim period As Double
    Dim discountRate As Double
    Dim inputValues As Variant
    Dim sequenceOut() As Variant
    Dim treatmentNoOut() As Variant
    Dim inclusionOut() As Variant
    Dim npvOut() As Variant
    Dim salvageOut() As Variant
    Dim remarksOut() As Variant
    Dim annualOut() As Variant
    Dim rowCount As Long
    Dim i As Long
    Dim treatmentName As String
    Dim nextTreatmentName As String
    Dim treatmentIndex As Long
    Dim nextTreatmentIndex As Long
    Dim treatmentLife As Double
    Dim cost As Double
    Dim workYear As Double
    Dim nextWorkYear As Double
    Dim baseNPV As Double
    Dim lineNPV As Double
    Dim salvage As Double
    Dim annualCost As Double
    Dim discountFactor As Double
    Dim sequenceNumber As Long
    Dim remark As String
    Dim remarkCount As Long
    Dim totalNPV As Double
    Dim totalSalvage As Double

    startCol = FIRST_SCENARIO_COL + scenarioIndex * INPUT_BLOCK_WIDTH
    treatmentCol = startCol + 1
    yearCol = startCol + 3
    period = NumberOrZero(wi.Cells(8, startCol + 1).Value2)
    discountRate = NumberOrZero(wi.Cells(8, startCol + 4).Value2)
    rowCount = LAST_DATA_ROW - FIRST_DATA_ROW + 1
    FillYearsOfWork wi, treatmentCol, yearCol, treatmentData, treatmentCount, _
                    needACList, acOverlayList
    inputValues = wi.Range(wi.Cells(FIRST_DATA_ROW, treatmentCol), _
                           wi.Cells(LAST_DATA_ROW, yearCol)).Value2

    ReDim sequenceOut(1 To rowCount, 1 To 1)
    ReDim treatmentNoOut(1 To rowCount, 1 To 1)
    ReDim inclusionOut(1 To rowCount, 1 To 1)
    ReDim npvOut(1 To rowCount, 1 To 1)
    ReDim salvageOut(1 To rowCount, 1 To 1)
    ReDim remarksOut(1 To rowCount, 1 To 1)
    ReDim annualOut(1 To rowCount, 1 To 1)

    For i = 1 To rowCount
        treatmentName = TextOrEmpty(inputValues(i, 1))
        If Len(Trim$(treatmentName)) > 0 Then
            treatmentIndex = FindTreatment(treatmentData, treatmentCount, treatmentName)
            If treatmentIndex > 0 Then
                sequenceNumber = sequenceNumber + 1
                sequenceOut(i, 1) = sequenceNumber
                treatmentNoOut(i, 1) = treatmentData(treatmentIndex, 2)
                treatmentLife = NumberOrZero(treatmentData(treatmentIndex, 7))
                cost = NumberOrZero(treatmentData(treatmentIndex, 3)) * functionalUnit
                workYear = NumberOrZero(inputValues(i, 3))

                If workYear > period Then
                    inclusionOut(i, 1) = "No"
                    annualOut(i, 1) = 0
                Else
                    inclusionOut(i, 1) = "Yes"
                    discountFactor = (1 + discountRate / 100) ^ (-workYear)
                    lineNPV = cost * discountFactor
                    npvOut(i, 1) = lineNPV
                    baseNPV = cost

                    If workYear + treatmentLife < period Then
                        salvage = 0
                    ElseIf treatmentLife > 0 Then
                        salvage = -((workYear + treatmentLife - period) / treatmentLife) * _
                                  baseNPV * discountFactor
                    Else
                        salvageOut(i, 1) = CVErr(xlErrDiv0)
                        salvage = 0
                    End If
                    If IsEmpty(salvageOut(i, 1)) Then salvageOut(i, 1) = salvage

                    If treatmentLife > 0 Then
                        annualCost = PaymentAmount(discountRate / 100, treatmentLife, lineNPV)
                        annualOut(i, 1) = annualCost
                    Else
                        annualOut(i, 1) = CVErr(xlErrNum)
                    End If
                    totalNPV = totalNPV + lineNPV
                    totalSalvage = totalSalvage + salvage
                End If

                remark = ""
                If Len(Trim$(TextOrEmpty(inputValues(i, 3)))) = 0 Then
                    remark = "Enter year of work"
                ElseIf i < rowCount Then
                    nextTreatmentName = TextOrEmpty(inputValues(i + 1, 1))
                    nextTreatmentIndex = FindTreatment(treatmentData, treatmentCount, nextTreatmentName)
                    If nextTreatmentIndex > 0 And ContainsText(needACList, treatmentName) Then
                        If ContainsText(acOverlayList, nextTreatmentName) Then
                            nextWorkYear = NumberOrZero(inputValues(i + 1, 3))
                            If nextWorkYear <> workYear Then
                                remark = "This treatment needs AC overlay in the same year"
                            End If
                        Else
                            remark = "This treatment needs AC overlay"
                        End If
                    End If
                End If
                remarksOut(i, 1) = remark
                If Len(remark) > 0 Then remarkCount = remarkCount + 1
            End If
        End If
    Next i

    wi.Range(wi.Cells(FIRST_DATA_ROW, startCol), wi.Cells(LAST_DATA_ROW, startCol)).Value2 = sequenceOut
    wi.Range(wi.Cells(FIRST_DATA_ROW, startCol + 2), wi.Cells(LAST_DATA_ROW, startCol + 2)).Value2 = treatmentNoOut
    wi.Range(wi.Cells(FIRST_DATA_ROW, startCol + 4), wi.Cells(LAST_DATA_ROW, startCol + 4)).Value2 = inclusionOut
    wi.Range(wi.Cells(FIRST_DATA_ROW, startCol + 5), wi.Cells(LAST_DATA_ROW, startCol + 5)).Value2 = npvOut
    wi.Range(wi.Cells(FIRST_DATA_ROW, startCol + 6), wi.Cells(LAST_DATA_ROW, startCol + 6)).Value2 = salvageOut
    wi.Range(wi.Cells(FIRST_DATA_ROW, startCol + 7), wi.Cells(LAST_DATA_ROW, startCol + 7)).Value2 = remarksOut
    wi.Range(wi.Cells(FIRST_DATA_ROW, startCol + 8), wi.Cells(LAST_DATA_ROW, startCol + 8)).Value2 = annualOut

    If remarkCount > 0 Then
        wi.Cells(8, startCol + 7).Value2 = "Check Remarks"
        wi.Cells(10, startCol + 7).Value2 = "Check Remarks"
    Else
        wi.Cells(8, startCol + 7).Value2 = totalNPV + totalSalvage
        wi.Cells(10, startCol + 7).Value2 = totalSalvage
    End If
End Sub

' Fills in Year of work before a scenario is calculated. The first treatment defaults to
' year 0. Each later treatment starts when the previous one ends: the previous year of
' work + the previous life of investment.
' Calculated years are written as formulas, so a plain number is a year the user typed
' and is kept. Clearing a typed year brings the calculated one back.
Private Sub FillYearsOfWork(ByVal wi As Worksheet, ByVal treatmentCol As Long, ByVal yearCol As Long, _
                            ByRef treatmentData As Variant, ByVal treatmentCount As Long, _
                            ByRef needACList As Variant, ByRef acOverlayList As Variant)
    Dim treatmentRange As Range
    Dim yearRange As Range
    Dim treatmentNames As Variant
    Dim yearFormulas As Variant
    Dim i As Long
    Dim treatmentName As String
    Dim treatmentIndex As Long
    Dim previousRow As Long
    Dim previousName As String
    Dim previousIndex As Long
    Dim previousYearCell As String

    Set treatmentRange = wi.Range(wi.Cells(FIRST_DATA_ROW, treatmentCol), wi.Cells(LAST_DATA_ROW, treatmentCol))
    Set yearRange = wi.Range(wi.Cells(FIRST_DATA_ROW, yearCol), wi.Cells(LAST_DATA_ROW, yearCol))
    treatmentNames = treatmentRange.Value2
    yearFormulas = yearRange.Formula

    For i = 1 To UBound(yearFormulas, 1)
        If Not IsNumeric(yearFormulas(i, 1)) Then yearFormulas(i, 1) = ""

        treatmentName = TextOrEmpty(treatmentNames(i, 1))
        treatmentIndex = FindTreatment(treatmentData, treatmentCount, treatmentName)
        If treatmentIndex > 0 Then
            If yearFormulas(i, 1) = "" Then
                If previousRow = 0 Then
                    yearFormulas(i, 1) = "=0"
                ElseIf yearFormulas(previousRow, 1) <> "" Then
                    previousYearCell = yearRange.Cells(previousRow, 1).Address(False, False)
                    If ContainsText(needACList, previousName) And ContainsText(acOverlayList, treatmentName) Then
                        ' An AC overlay goes in the same year as the treatment it covers.
                        yearFormulas(i, 1) = "=" & previousYearCell
                    ElseIf NumberOrZero(treatmentData(previousIndex, 7)) > 0 Then
                        ' Every row uses the same lookup; pointing each row at its own database
                        ' cell would trigger Excel's "inconsistent formula" warning.
                        yearFormulas(i, 1) = "=" & previousYearCell & "+VLOOKUP(" & _
                            treatmentRange.Cells(previousRow, 1).Address(False, False) & _
                            ",'" & DATABASE_SHEET & "'!$A$" & FIRST_TREATMENT_ROW & _
                            ":$G$" & LOOKUP_LAST_ROW & ",7,FALSE)"
                    End If
                    ' With no life to add, the year stays blank and "Enter year of work" is shown.
                End If
            End If
            previousRow = i
            previousName = treatmentName
            previousIndex = treatmentIndex
        End If
    Next i

    yearRange.Formula = yearFormulas
    yearRange.Calculate
End Sub

Private Function LoadTreatmentData(ByVal wd As Worksheet, ByRef treatmentCount As Long) As Variant
    Dim lastRow As Long
    Dim data As Variant
    lastRow = wd.Cells(wd.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_TREATMENT_ROW Then Err.Raise vbObjectError + 302, , "No treatments were found in the database."
    data = wd.Range("A" & FIRST_TREATMENT_ROW & ":G" & lastRow).Value2
    treatmentCount = UBound(data, 1)
    LoadTreatmentData = data
End Function

Private Function FindTreatment(ByRef treatmentData As Variant, ByVal treatmentCount As Long, _
                               ByVal treatmentName As String) As Long
    Dim i As Long
    If Len(Trim$(treatmentName)) = 0 Then Exit Function
    For i = 1 To treatmentCount
        If StrComp(TextOrEmpty(treatmentData(i, 1)), Trim$(treatmentName), vbTextCompare) = 0 Then
            FindTreatment = i
            Exit Function
        End If
    Next i
End Function

Private Function ContainsText(ByRef values As Variant, ByVal sought As String) As Boolean
    Dim i As Long
    If Not IsArray(values) Then Exit Function
    For i = LBound(values, 1) To UBound(values, 1)
        If StrComp(TextOrEmpty(values(i, 1)), Trim$(sought), vbTextCompare) = 0 Then
            ContainsText = True
            Exit Function
        End If
    Next i
End Function

Private Function PaymentAmount(ByVal rate As Double, ByVal periods As Double, _
                               ByVal presentValue As Double) As Double
    If periods <= 0 Then Exit Function
    If rate = 0 Then
        PaymentAmount = presentValue / periods
    Else
        PaymentAmount = presentValue * rate / (1 - (1 + rate) ^ (-periods))
    End If
End Function

Private Function NumberOrZero(ByVal value As Variant) As Double
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    If IsNumeric(value) Then NumberOrZero = CDbl(value)
End Function

Private Function TextOrEmpty(ByVal value As Variant) As String
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    TextOrEmpty = CStr(value)
End Function

Private Sub RestoreApplicationState(ByVal savedEvents As Boolean, ByVal savedScreen As Boolean)
    Application.EnableEvents = savedEvents
    Application.ScreenUpdating = savedScreen
End Sub

' Removes an added scenario after asking. The scenarios after it move left and are renumbered.
' scenarioIndex is 0 for Scenario 1.
Private Sub RemoveScenario(ByVal scenarioIndex As Long)
    Dim wi As Worksheet
    Dim firstCol As Long
    Dim lastIndex As Long
    Dim trailingCol As Long
    Dim lastUsedCol As Long
    Dim lastUsedRow As Long
    Dim i As Long
    Dim title As String
    Dim question As String
    Dim titleCell As Range
    Dim savedEvents As Boolean
    Dim savedScreen As Boolean
    Dim appStateSaved As Boolean

    On Error GoTo Failed
    Set wi = ThisWorkbook.Worksheets(INPUT_SHEET)
    If scenarioIndex < FIRST_ADDED_SCENARIO Then _
        Err.Raise vbObjectError + 309, , "Scenarios 1 and 2 cannot be removed."
    firstCol = FIRST_SCENARIO_COL + scenarioIndex * INPUT_BLOCK_WIDTH

    lastIndex = LastScenarioIndex(wi)
    If lastIndex < scenarioIndex Then lastIndex = scenarioIndex
    trailingCol = FIRST_SCENARIO_COL + (lastIndex + 1) * INPUT_BLOCK_WIDTH
    With wi.UsedRange
        lastUsedCol = .Column + .Columns.Count - 1
        lastUsedRow = .Row + .Rows.Count - 1
    End With
    If lastUsedCol >= trailingCol Then
        If Application.WorksheetFunction.CountA(wi.Range(wi.Cells(1, trailingCol), _
                                                         wi.Cells(lastUsedRow, lastUsedCol))) > 0 Then _
            Err.Raise vbObjectError + 310, , "There is other cell content to the right of the last scenario."
    End If

    title = Trim$(TextOrEmpty(wi.Cells(7, firstCol + 3).Value2))
    If Len(title) = 0 Then title = "this scenario"
    question = "Remove " & title & "?" & vbNewLine & vbNewLine & _
               "Its treatments, years and results will be deleted. This cannot be undone."
    If scenarioIndex < lastIndex Then _
        question = question & " The scenarios after it will move left and be renumbered."
    If MsgBox(question, vbQuestion + vbYesNo + vbDefaultButton2, "Remove Scenario") <> vbYes Then Exit Sub

    savedEvents = Application.EnableEvents
    savedScreen = Application.ScreenUpdating
    appStateSaved = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False

    HideScenarioButtons wi, firstCol
    DeleteFormButtonsInScenarioBlock wi, firstCol
    wi.Range(wi.Columns(firstCol), wi.Columns(firstCol + INPUT_BLOCK_WIDTH - 1)).EntireColumn.Delete
    Application.CutCopyMode = False

    ' Automatic titles follow the scenario's position, as AddNextScenario expects. Titles the
    ' user typed are kept.
    For i = FIRST_ADDED_SCENARIO To MAX_SCENARIOS - 1
        Set titleCell = wi.Cells(7, 4 + i * INPUT_BLOCK_WIDTH)
        title = TextOrEmpty(titleCell.Value2)
        If title Like "Scenario #" Or title Like "Scenario ##" Then _
            titleCell.Value2 = "Scenario " & CStr(i + 1)
    Next i

    RestoreApplicationState savedEvents, savedScreen
    RecalculateAllScenarios

    ' Go to the scenario that took its place, or to the last one left.
    If Len(Trim$(TextOrEmpty(wi.Cells(7, firstCol + 3).Value2))) = 0 Then _
        firstCol = firstCol - INPUT_BLOCK_WIDTH
    wi.Activate
    wi.Cells(7, firstCol + 3).Select
    Exit Sub

Failed:
    Application.CutCopyMode = False
    If appStateSaved Then
        RestoreApplicationState savedEvents, savedScreen
        MsgBox "Remove Scenario did not finish: " & Err.Description, vbExclamation, "Remove Scenario"
    Else
        MsgBox "Nothing was removed: " & Err.Description, vbExclamation, "Remove Scenario"
    End If
End Sub

Private Function LastScenarioIndex(ByVal wi As Worksheet) As Long
    Dim i As Long

    LastScenarioIndex = -1
    For i = 0 To MAX_SCENARIOS - 1
        If Len(Trim$(TextOrEmpty(wi.Cells(7, 4 + i * INPUT_BLOCK_WIDTH).Value2))) > 0 Then LastScenarioIndex = i
    Next i
End Function

Public Sub DeleteLastScenario()
    RemoveScenario LastScenarioIndex(ThisWorkbook.Worksheets(INPUT_SHEET))
End Sub

' ---------------------------------------------------------------------------------------------
' The "Clear table for Scenario" and "Remove Scenario" buttons.
' This file runs in both Windows and Mac Excel, so the code avoids two things reported to fail
' on Macs: creating a button from VBA, and asking Excel which button was clicked
' (Application.Caller). Instead, all the buttons are already on the input sheet, the spare
' ones hidden, and each has its own macro.
' ---------------------------------------------------------------------------------------------
Public Sub ClearButton1(): ClearTableUnderButton 1: End Sub
Public Sub ClearButton2(): ClearTableUnderButton 2: End Sub
Public Sub ClearButton3(): ClearTableUnderButton 3: End Sub
Public Sub ClearButton4(): ClearTableUnderButton 4: End Sub
Public Sub ClearButton5(): ClearTableUnderButton 5: End Sub
Public Sub ClearButton6(): ClearTableUnderButton 6: End Sub
Public Sub ClearButton7(): ClearTableUnderButton 7: End Sub
Public Sub ClearButton8(): ClearTableUnderButton 8: End Sub
Public Sub ClearButton9(): ClearTableUnderButton 9: End Sub
Public Sub ClearButton10(): ClearTableUnderButton 10: End Sub
Public Sub ClearButton11(): ClearTableUnderButton 11: End Sub
Public Sub ClearButton12(): ClearTableUnderButton 12: End Sub
Public Sub ClearButton13(): ClearTableUnderButton 13: End Sub
Public Sub ClearButton14(): ClearTableUnderButton 14: End Sub
Public Sub ClearButton15(): ClearTableUnderButton 15: End Sub
Public Sub ClearButton16(): ClearTableUnderButton 16: End Sub
Public Sub ClearButton17(): ClearTableUnderButton 17: End Sub
Public Sub ClearButton18(): ClearTableUnderButton 18: End Sub
Public Sub ClearButton19(): ClearTableUnderButton 19: End Sub
Public Sub ClearButton20(): ClearTableUnderButton 20: End Sub

' Scenarios 1 and 2 always stay, so there is no RemoveButton1 or RemoveButton2.
Public Sub RemoveButton3(): RemoveScenarioUnderButton 3: End Sub
Public Sub RemoveButton4(): RemoveScenarioUnderButton 4: End Sub
Public Sub RemoveButton5(): RemoveScenarioUnderButton 5: End Sub
Public Sub RemoveButton6(): RemoveScenarioUnderButton 6: End Sub
Public Sub RemoveButton7(): RemoveScenarioUnderButton 7: End Sub
Public Sub RemoveButton8(): RemoveScenarioUnderButton 8: End Sub
Public Sub RemoveButton9(): RemoveScenarioUnderButton 9: End Sub
Public Sub RemoveButton10(): RemoveScenarioUnderButton 10: End Sub
Public Sub RemoveButton11(): RemoveScenarioUnderButton 11: End Sub
Public Sub RemoveButton12(): RemoveScenarioUnderButton 12: End Sub
Public Sub RemoveButton13(): RemoveScenarioUnderButton 13: End Sub
Public Sub RemoveButton14(): RemoveScenarioUnderButton 14: End Sub
Public Sub RemoveButton15(): RemoveScenarioUnderButton 15: End Sub
Public Sub RemoveButton16(): RemoveScenarioUnderButton 16: End Sub
Public Sub RemoveButton17(): RemoveScenarioUnderButton 17: End Sub
Public Sub RemoveButton18(): RemoveScenarioUnderButton 18: End Sub
Public Sub RemoveButton19(): RemoveScenarioUnderButton 19: End Sub
Public Sub RemoveButton20(): RemoveScenarioUnderButton 20: End Sub

' Clears the scenario the button sits on: treatments, years and results. The analysis period
' and discount rate stay.
Private Sub ClearTableUnderButton(ByVal buttonNumber As Long)
    Dim wi As Worksheet
    Dim firstCol As Long
    Dim savedEvents As Boolean
    Dim savedScreen As Boolean
    Dim appStateSaved As Boolean

    On Error GoTo Failed
    Set wi = ThisWorkbook.Worksheets(INPUT_SHEET)
    firstCol = BlockUnderButton(wi, CLEAR_NAME & CStr(buttonNumber))

    savedEvents = Application.EnableEvents
    savedScreen = Application.ScreenUpdating
    appStateSaved = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    wi.Range(wi.Cells(FIRST_DATA_ROW, firstCol), _
             wi.Cells(LAST_DATA_ROW, firstCol + INPUT_BLOCK_WIDTH - 1)).ClearContents
    RestoreApplicationState savedEvents, savedScreen
    RecalculateAllScenarios
    Exit Sub

Failed:
    If appStateSaved Then RestoreApplicationState savedEvents, savedScreen
    MsgBox "The table was not cleared: " & Err.Description, vbExclamation, "Clear table"
End Sub

' Removes the scenario the button sits on, after asking.
Private Sub RemoveScenarioUnderButton(ByVal buttonNumber As Long)
    Dim firstCol As Long

    On Error GoTo Failed
    firstCol = BlockUnderButton(ThisWorkbook.Worksheets(INPUT_SHEET), REMOVE_NAME & CStr(buttonNumber))
    RemoveScenario (firstCol - FIRST_SCENARIO_COL) \ INPUT_BLOCK_WIDTH
    Exit Sub

Failed:
    MsgBox "Nothing was removed: " & Err.Description, vbExclamation, "Remove Scenario"
End Sub

' First column of the scenario a button sits on. The button's position decides, not its number,
' so it is still right after other scenarios have been removed.
Private Function BlockUnderButton(ByVal wi As Worksheet, ByVal buttonName As String) As Long
    Dim shp As Shape
    Dim matchCount As Long

    For Each shp In wi.Shapes
        If shp.Name = buttonName Then
            If shp.Visible Then
                matchCount = matchCount + 1
                BlockUnderButton = BlockOf(shp)
            End If
        End If
    Next shp
    If matchCount = 0 Then _
        Err.Raise vbObjectError + 312, , "No scenario is using this button."
    ' A copied button keeps its name and macro, so the two can't be told apart.
    If matchCount > 1 Then _
        Err.Raise vbObjectError + 313, , "This button has been copied, so its scenario is unclear. Please delete the copy."
End Function

' First column of the scenario block under the middle of a button, so nudging the button
' sideways does no harm.
Private Function BlockOf(ByVal shp As Shape) As Long
    Dim middleCol As Long
    middleCol = (shp.TopLeftCell.Column + shp.BottomRightCell.Column) \ 2
    BlockOf = middleCol - (middleCol - FIRST_SCENARIO_COL) Mod INPUT_BLOCK_WIDTH
End Function

' Shows the buttons of an added scenario, in line with Scenario 1's Clear table button.
' Returns False if there is no spare button or Excel refuses to show one.
Private Function ShowScenarioButtons(ByVal wi As Worksheet, ByVal firstCol As Long) As Boolean
    Dim model As Shape
    Dim clearLeft As Double

    On Error GoTo Failed
    Set model = wi.Shapes(CLEAR_NAME & "1")
    clearLeft = model.Left + wi.Cells(1, firstCol).Left - wi.Cells(1, FIRST_SCENARIO_COL).Left
    ShowScenarioButtons = ShowSpareButton(wi, CLEAR_NAME, clearLeft, model.Top, model.Width, model.Height)
    If firstCol >= FIRST_SCENARIO_COL + FIRST_ADDED_SCENARIO * INPUT_BLOCK_WIDTH Then
        If Not ShowSpareButton(wi, REMOVE_NAME, clearLeft + model.Width + GAP_BETWEEN_BUTTONS, _
                               model.Top, REMOVE_WIDTH, model.Height) Then ShowScenarioButtons = False
    End If
    Exit Function

Failed:
    ShowScenarioButtons = False
End Function

Private Function ShowSpareButton(ByVal wi As Worksheet, ByVal namePrefix As String, _
                                 ByVal newLeft As Double, ByVal newTop As Double, _
                                 ByVal newWidth As Double, ByVal newHeight As Double) As Boolean
    Dim shp As Shape

    For Each shp In wi.Shapes
        If shp.Name Like namePrefix & "*" Then
            If Not shp.Visible Then
                ' Size comes before position because, below 100% zoom, resizing a button also
                ' shifts it sideways.
                If Abs(shp.Width - newWidth) > 1 Then shp.Width = newWidth
                If Abs(shp.Height - newHeight) > 1 Then shp.Height = newHeight
                shp.Left = newLeft
                shp.Top = newTop
                shp.Visible = True
                ShowSpareButton = True
                Exit Function
            End If
        End If
    Next shp
End Function

' Hides the buttons of a scenario block, which makes them spare ones again.
Private Sub HideScenarioButtons(ByVal wi As Worksheet, ByVal firstCol As Long)
    Dim shp As Shape

    For Each shp In wi.Shapes
        If shp.Name Like CLEAR_NAME & "*" Or shp.Name Like REMOVE_NAME & "*" Then
            If BlockOf(shp) = firstCol Then shp.Visible = False
        End If
    Next shp
End Sub

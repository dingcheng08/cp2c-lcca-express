Attribute VB_Name = "modNewScenario"
Option Explicit

Public Sub NewScenario()
    Const INPUT_SHEET As String = "LCCA input and calculation"
    Const CALC_SHEET As String = "Internal Calculations"
    Const FIRST_INPUT_COL As Long = 1       ' A
    Const INPUT_BLOCK_WIDTH As Long = 9
    Const FIRST_CALC_COL As Long = 2        ' B
    Const CALC_BLOCK_WIDTH As Long = 6
    Const FIRST_SCENARIO_ROW As Long = 7
    Const LAST_INPUT_ROW As Long = 2682
    Const LAST_CALC_ROW As Long = 2674

    Dim wi As Worksheet, wc As Worksheet
    Dim scenarioCount As Long, n As Long
    Dim srcInput As Long, dstInput As Long
    Dim srcCalc As Long, dstCalc As Long
    Dim titleCell As Range

    On Error GoTo Failed
    Set wi = ThisWorkbook.Worksheets(INPUT_SHEET)
    Set wc = ThisWorkbook.Worksheets(CALC_SHEET)

    ' Count consecutive Scenario titles at D7, M7, V7, ...
    Do While CStr(wi.Cells(FIRST_SCENARIO_ROW, 4 + scenarioCount * INPUT_BLOCK_WIDTH).Value) _
             = "Scenario " & CStr(scenarioCount + 1)
        scenarioCount = scenarioCount + 1
    Loop

    If scenarioCount < 1 Then Err.Raise vbObjectError + 1, , "No scenario template found."
    If scenarioCount >= 20 Then Err.Raise vbObjectError + 2, , "Prototype limit is 20 scenarios."

    n = scenarioCount + 1
    srcInput = FIRST_INPUT_COL + (scenarioCount - 1) * INPUT_BLOCK_WIDTH
    dstInput = FIRST_INPUT_COL + scenarioCount * INPUT_BLOCK_WIDTH
    srcCalc = FIRST_CALC_COL + (scenarioCount - 1) * CALC_BLOCK_WIDTH
    dstCalc = FIRST_CALC_COL + scenarioCount * CALC_BLOCK_WIDTH

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' Copy last input block (including formulas, formatting, and validation).
    wi.Range(wi.Cells(1, srcInput), wi.Cells(LAST_INPUT_ROW, srcInput + INPUT_BLOCK_WIDTH - 1)).Copy
    wi.Cells(1, dstInput).PasteSpecial Paste:=xlPasteAll

    ' Copy its matching internal calculation block.
    wc.Range(wc.Cells(1, srcCalc), wc.Cells(LAST_CALC_ROW, srcCalc + CALC_BLOCK_WIDTH - 1)).Copy
    wc.Cells(1, dstCalc).PasteSpecial Paste:=xlPasteAll

    ' Blank the copied user-entered treatment and year columns.
    wi.Range(wi.Cells(15, dstInput + 1), wi.Cells(LAST_INPUT_ROW, dstInput + 1)).ClearContents
    wi.Range(wi.Cells(15, dstInput + 3), wi.Cells(LAST_INPUT_ROW, dstInput + 3)).ClearContents

    ' Set the next scenario title. Titles are 3 columns into each input block.
    Set titleCell = wi.Cells(FIRST_SCENARIO_ROW, dstInput + 3)
    titleCell.Value = "Scenario " & CStr(n)

    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Scenario " & n & " was added. Check its formulas, dropdown, remarks, and totals before use.", vbInformation
    Exit Sub

Failed:
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Scenario was not added: " & Err.Description, vbExclamation
End Sub

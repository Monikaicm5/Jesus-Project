Attribute VB_Name = "SmartForecastWizard"
'==========================================================================================
' SmartForecast – OPTIONAL pop-up wizard (VBA module)                       MAN3506
'------------------------------------------------------------------------------------------
' STATUS: supplementary source code. It was written for, but NOT tested in, Microsoft Excel
'         (Excel was not available in the development environment). The main workbook
'         MAN3506_SmartForecast_Application.xlsx works fully WITHOUT this module.
'
' What it adds: the professor's suggested pop-up workflow
'   1. asks which models to run (Yes/No pop-ups)
'   2. asks how many rows of data you have
'   3. lets you select (copy) the data range
'   4. runs the forecast (recalculates)
'   5. shows only the selected model sheets + the summary sheet, and reports the recommendation
'
' How to install (Windows or Mac Excel):
'   1. Open MAN3506_SmartForecast_Application.xlsx
'   2. Press Alt+F11 (Mac: Tools > Macro > Visual Basic Editor)
'   3. File > Import File... and choose SmartForecast_Wizard.bas
'   4. Close the editor, File > Save As > "Excel Macro-Enabled Workbook (*.xlsm)"
'   5. Reopen, click "Enable Content", then Developer/View > Macros > SmartForecastWizard > Run
'      (optional: Insert > Shapes, draw a button, right-click > Assign Macro > SmartForecastWizard)
'
' Safety: the macro only writes to the workbook's own input cells (Dashboard inputs and the
' Historical Data input column C6:C505). It never deletes sheets or touches other workbooks.
'==========================================================================================
Option Explicit

Private Const DATA_SHEET As String = "Historical Data"
Private Const FIRST_DATA_ROW As Long = 6
Private Const MAX_OBS As Long = 500
Private Const MY_DATA_SOURCE As String = "My data (Historical Data sheet)"

' Entry point --------------------------------------------------------------------------------
Public Sub SmartForecastWizard()
    Dim wb As Workbook
    Set wb = ThisWorkbook
    On Error GoTo Failed

    MsgBox "Welcome to SmartForecast – Demand Forecasting & Decision Support." & vbCrLf & vbCrLf & _
           "This wizard will ask which forecasting models to run, how many rows of historical " & _
           "demand you have, and where your data is. Then it runs the forecast and recommends " & _
           "the most accurate model.", vbInformation, "SmartForecast"

    ' 1) model selection ---------------------------------------------------------------------
    Dim keys As Variant, labels As Variant, i As Long, nSelected As Long
    keys = Array("Sel_MA", "Sel_WMA", "Sel_ES", "Sel_LR")
    labels = Array("Simple Moving Average", "Weighted Moving Average", "Exponential Smoothing", "Linear Regression")
    nSelected = 0
    For i = LBound(keys) To UBound(keys)
        Select Case MsgBox("Include " & labels(i) & "?", vbYesNoCancel + vbQuestion, "Step 1 of 3 – Select models")
            Case vbYes: wb.Names(keys(i)).RefersToRange.Value = "Yes": nSelected = nSelected + 1
            Case vbNo: wb.Names(keys(i)).RefersToRange.Value = "No"
            Case Else: Exit Sub
        End Select
    Next i
    If nSelected = 0 Then
        MsgBox "Please select at least one forecasting model.", vbExclamation, "SmartForecast"
        Exit Sub
    End If

    ' 2) number of observations --------------------------------------------------------------
    Dim nObs As Variant
    nObs = Application.InputBox("How many rows (periods) of historical demand do you have?" & vbCrLf & _
                                "Enter a whole number from 4 to " & MAX_OBS & ".", _
                                "Step 2 of 3 – Number of observations", _
                                wb.Names("N_Input").RefersToRange.Value, Type:=1)
    If VarType(nObs) = vbBoolean Then Exit Sub            ' Cancel pressed
    If nObs <> Int(nObs) Or nObs < 4 Or nObs > MAX_OBS Then
        MsgBox "Please enter a whole number from 4 to " & MAX_OBS & ".", vbExclamation, "SmartForecast"
        Exit Sub
    End If

    ' 3) data range ---------------------------------------------------------------------------
    Dim src As Range
    On Error Resume Next
    Set src = Application.InputBox("Select (or copy-select) the " & nObs & " demand values, oldest first, " & _
                                   "in ONE column. You can select cells in this or another open workbook." & vbCrLf & _
                                   "Click Cancel to keep the data already on the Historical Data sheet.", _
                                   "Step 3 of 3 – Historical data", Type:=8)
    On Error GoTo Failed

    Dim inputRange As Range
    Set inputRange = wb.Worksheets(DATA_SHEET).Range("C" & FIRST_DATA_ROW & ":C" & FIRST_DATA_ROW + MAX_OBS - 1)

    If Not src Is Nothing Then
        If src.Columns.Count <> 1 Then
            MsgBox "Please select a single column of demand values.", vbExclamation, "SmartForecast"
            Exit Sub
        End If
        If src.Cells.Count <> nObs Then
            If MsgBox("You selected " & src.Cells.Count & " cells but said there are " & nObs & _
                      " observations. Use " & src.Cells.Count & " instead?", vbYesNo + vbQuestion, _
                      "SmartForecast") = vbNo Then Exit Sub
            nObs = src.Cells.Count
            If nObs > MAX_OBS Then
                MsgBox "At most " & MAX_OBS & " observations are supported.", vbExclamation, "SmartForecast"
                Exit Sub
            End If
        End If
        If MsgBox("Replace the demand values currently in 'Historical Data'!C6:C505 with your selection?", _
                  vbOKCancel + vbQuestion, "SmartForecast") <> vbOK Then Exit Sub
        inputRange.ClearContents                                ' only the app's own input column
        inputRange.Cells(1, 1).Resize(nObs, 1).Value = src.Value
        wb.Names("Data_Source").RefersToRange.Value = MY_DATA_SOURCE
    End If
    wb.Names("N_Input").RefersToRange.Value = nObs

    ' 4) run --------------------------------------------------------------------------------
    Application.CalculateFull

    ' 5) show the selected model sheets and the summary ---------------------------------------
    ShowSelectedModelSheets
    wb.Worksheets("Model Comparison").Activate

    Dim status As String
    status = wb.Worksheets("Dashboard").Range("F6").Value
    If wb.Names("AllOK").RefersToRange.Value = True Then
        MsgBox CStr(wb.Names("Rec_Text").RefersToRange.Value) & vbCrLf & vbCrLf & _
               "Historical accuracy does not guarantee future performance.", vbInformation, "SmartForecast – Recommendation"
    Else
        wb.Worksheets("Dashboard").Activate
        MsgBox "The analysis could not be completed:" & vbCrLf & status, vbExclamation, "SmartForecast"
    End If
    Exit Sub

Failed:
    MsgBox "SmartForecast wizard stopped: " & Err.Description, vbCritical, "SmartForecast"
End Sub

' Hides the worksheets of models that are not selected (never deletes anything) -------------
Public Sub ShowSelectedModelSheets()
    Dim wb As Workbook: Set wb = ThisWorkbook
    Dim keys As Variant, sheetsNames As Variant, i As Long
    keys = Array("Sel_MA", "Sel_WMA", "Sel_ES", "Sel_LR")
    sheetsNames = Array("Moving Average", "Weighted Moving Average", "Exponential Smoothing", "Linear Regression")
    For i = LBound(keys) To UBound(keys)
        If wb.Names(keys(i)).RefersToRange.Value = "Yes" Then
            wb.Worksheets(sheetsNames(i)).Visible = xlSheetVisible
        Else
            wb.Worksheets(sheetsNames(i)).Visible = xlSheetHidden
        End If
    Next i
End Sub

' Makes every model sheet visible again ------------------------------------------------------
Public Sub ShowAllModelSheets()
    Dim s As Variant
    For Each s In Array("Moving Average", "Weighted Moving Average", "Exponential Smoothing", "Linear Regression")
        ThisWorkbook.Worksheets(s).Visible = xlSheetVisible
    Next s
End Sub

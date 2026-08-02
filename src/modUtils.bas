Attribute VB_Name = "modUtils"
'=====================================================================
' modUtils.bas
' Cross-cutting utilities: performance toggles, centralized error
' handling and worksheet-based logging.
' Used by every other module in the toolkit.
'=====================================================================
Option Explicit

'--- Configuration constants ----------------------------------------
Public Const LOG_SHEET_NAME As String = "RunLog"
Public Const APP_NAME As String = "Excel VBA Reporting Toolkit"

'--- Module state (restored by RestoreAppSettings) -------------------
Private mScreenUpdating As Boolean
Private mEnableEvents As Boolean
Private mCalculation As XlCalculation

'---------------------------------------------------------------------
' Procedure : OptimizeAppSettings
' Purpose   : Snapshot current Application settings and switch Excel
'             into "batch mode" (no screen redraws, no events, manual
'             calculation). Dramatically speeds up loops over ranges.
' Notes     : ALWAYS pair with RestoreAppSettings, ideally inside the
'             error-handler cleanup block so settings are restored
'             even when the macro fails midway.
'---------------------------------------------------------------------
Public Sub OptimizeAppSettings()
    With Application
        mScreenUpdating = .ScreenUpdating
        mEnableEvents = .EnableEvents
        mCalculation = .Calculation

        .ScreenUpdating = False
        .EnableEvents = False
        .Calculation = xlCalculationManual
        .DisplayAlerts = False
    End With
End Sub

'---------------------------------------------------------------------
' Procedure : RestoreAppSettings
' Purpose   : Put Application settings back to the values captured by
'             OptimizeAppSettings. Safe to call even if optimization
'             was never applied.
'---------------------------------------------------------------------
Public Sub RestoreAppSettings()
    With Application
        .DisplayAlerts = True
        .ScreenUpdating = mScreenUpdating
        .EnableEvents = mEnableEvents
        .Calculation = mCalculation
        .StatusBar = False
    End With
End Sub

'---------------------------------------------------------------------
' Procedure : EnsureLogSheet
' Purpose   : Return the log worksheet, creating it (with headers) if
'             it does not exist yet.
' Returns   : Worksheet used as the run log.
'---------------------------------------------------------------------
Public Function EnsureLogSheet(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(LOG_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = LOG_SHEET_NAME
        ws.Range("A1:D1").Value = Array("Timestamp", "Level", "Module", "Message")
        ws.Rows(1).Font.Bold = True
        ws.Columns("A:D").AutoFit
    End If

    Set EnsureLogSheet = ws
End Function

'---------------------------------------------------------------------
' Procedure : LogMessage
' Purpose   : Append one line to the run log sheet. Logging never
'             raises errors: if the sheet cannot be written, the
'             message is still sent to the Immediate window.
' Params    : level   - INFO | WARN | ERROR
'             moduleName - calling module / procedure
'             message - free text description
'---------------------------------------------------------------------
Public Sub LogMessage(ByVal level As String, ByVal moduleName As String, ByVal message As String)
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = EnsureLogSheet(ThisWorkbook)

    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row + 1

    ws.Cells(nextRow, "A").Value = Now
    ws.Cells(nextRow, "A").NumberFormat = "yyyy-mm-dd hh:nn:ss"
    ws.Cells(nextRow, "B").Value = UCase$(level)
    ws.Cells(nextRow, "C").Value = moduleName
    ws.Cells(nextRow, "D").Value = message

    Debug.Print Format$(Now, "hh:nn:ss"), UCase$(level), moduleName, message
End Sub

'---------------------------------------------------------------------
' Procedure : HandleError
' Purpose   : Centralized error handler. Call it from the error block
'             of any public procedure: logs the error, shows a single
'             user-friendly message box and re-raises nothing, so the
'             caller stays in control of the flow.
' Params    : moduleName  - module.procedure where the error occurred
'             errNumber   - Err.Number
'             errDescription - Err.Description
'---------------------------------------------------------------------
Public Sub HandleError(ByVal moduleName As String, ByVal errNumber As Long, ByVal errDescription As String)
    LogMessage "ERROR", moduleName, "Err " & errNumber & ": " & errDescription
    MsgBox "An error occurred in " & moduleName & ":" & vbCrLf & vbCrLf & _
           "Error " & errNumber & ": " & errDescription & vbCrLf & vbCrLf & _
           "Details have been written to the '" & LOG_SHEET_NAME & "' sheet.", _
           vbExclamation, APP_NAME
End Sub

'---------------------------------------------------------------------
' Procedure : FolderExists / FileExists
' Purpose   : Thin wrappers so the rest of the code does not depend on
'             Scripting.FileSystemObject (keeps the toolkit free of
'             extra references and works under macros with restricted
'             trust settings).
'---------------------------------------------------------------------
Public Function FolderExists(ByVal folderPath As String) As Boolean
    FolderExists = (Len(Dir(folderPath, vbDirectory)) > 0)
End Function

Public Function FileExists(ByVal filePath As String) As Boolean
    FileExists = (Len(Dir(filePath, vbNormal)) > 0)
End Function

'---------------------------------------------------------------------
' Procedure : SheetExists
' Purpose   : Check whether a worksheet exists in a given workbook.
'---------------------------------------------------------------------
Public Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

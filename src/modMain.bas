Attribute VB_Name = "modMain"
'=====================================================================
' modMain.bas
' Entry point of the toolkit. RunDailyReport orchestrates the whole
' pipeline with a single top-level error handler:
'
'   Consolidate -> Clean -> Refresh -> Format -> Export PDF -> Email
'
' Every stage logs its outcome to the RunLog sheet; a failure in one
' stage never leaves Excel in a broken state (settings are restored
' in every cleanup block AND at this top level as a safety net).
'=====================================================================
Option Explicit

'---------------------------------------------------------------------
' Procedure : RunDailyReport
' Purpose   : Full daily reporting pipeline. This is the only macro a
'             user (or Windows Task Scheduler via a VBScript shim) has
'             to call.
' Returns   : Boolean - True if the pipeline completed end-to-end
'---------------------------------------------------------------------
Public Function RunDailyReport() As Boolean
    On Error GoTo PipelineFail
    Dim startTime As Double
    startTime = Timer

    LogMessage "INFO", "modMain.RunDailyReport", "===== Daily report run started ====="

    '--- 1. Consolidate today's incoming files into the master sheet
    Dim rowsImported As Long
    rowsImported = ConsolidateFolder(SOURCE_FOLDER, ThisWorkbook)
    If rowsImported = 0 Then
        LogMessage "WARN", "modMain.RunDailyReport", _
                   "No source data found in '" & SOURCE_FOLDER & "' - aborting run"
        GoTo PipelineExit
    End If

    '--- 2. Clean the consolidated master table
    If SheetExists(ThisWorkbook, MASTER_SHEET) Then
        CleanDataSheet ThisWorkbook.Worksheets(MASTER_SHEET)
    End If

    '--- 3. Refresh, format and export the report sheet to PDF
    Dim pdfPath As String
    pdfPath = BuildReport(ThisWorkbook)
    If Len(pdfPath) = 0 Then
        LogMessage "ERROR", "modMain.RunDailyReport", "PDF export failed - email skipped"
        GoTo PipelineExit
    End If

    '--- 4. Distribute the report
    If Not SendReportToDefaultList(pdfPath) Then
        LogMessage "ERROR", "modMain.RunDailyReport", "Email delivery failed"
        GoTo PipelineExit
    End If

    RunDailyReport = True

PipelineExit:
    LogMessage "INFO", "modMain.RunDailyReport", _
               "===== Run finished in " & Format$(Timer - startTime, "0.0") & "s " & _
               "(success=" & RunDailyReport & ") ====="
    ' Safety net: guarantee a sane Application state no matter what happened.
    RestoreAppSettings
    Exit Function

PipelineFail:
    HandleError "modMain.RunDailyReport", Err.Number, Err.Description
    RunDailyReport = False
    Resume PipelineExit
End Function

'---------------------------------------------------------------------
' Procedure : RunDailyReportMacro
' Purpose   : Parameterless wrapper so the pipeline can be assigned to
'             a button, a Quick Access Toolbar icon or scheduled from
'             the Macros dialog (Alt+F8), which cannot show functions.
'---------------------------------------------------------------------
Public Sub RunDailyReportMacro()
    Dim ok As Boolean
    ok = RunDailyReport()

    If ok Then
        MsgBox "Daily report generated and sent successfully.", vbInformation, APP_NAME
    Else
        MsgBox "The run finished with warnings/errors." & vbCrLf & _
               "Check the '" & LOG_SHEET_NAME & "' sheet for details.", _
               vbExclamation, APP_NAME
    End If
End Sub

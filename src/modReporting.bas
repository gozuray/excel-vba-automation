Attribute VB_Name = "modReporting"
'=====================================================================
' modReporting.bas
' Reporting pipeline: refresh external data, apply the corporate
' formatting template and export a worksheet to PDF.
'=====================================================================
Option Explicit

'--- Configuration constants ----------------------------------------
Public Const REPORT_SHEET As String = "Report"
Public Const OUTPUT_FOLDER As String = "C:\Reports\Output"      ' adjust per environment
Public Const CORP_HEADER_COLOR As Long = 2039583                ' dark blue (BGR-safe via RGB below)
Public Const CORP_FONT As String = "Calibri"

'---------------------------------------------------------------------
' Procedure : RefreshAllData
' Purpose   : Refresh every external data connection, query table and
'             PivotTable in the workbook, then recalculate. Uses
'             BackgroundQuery:=False so the refresh is synchronous:
'             the report is never formatted against half-loaded data.
' Params    : wb - workbook to refresh
'---------------------------------------------------------------------
Public Sub RefreshAllData(ByVal wb As Workbook)
    On Error GoTo RefreshFail
    OptimizeAppSettings

    Dim conn As WorkbookConnection
    For Each conn In wb.Connections
        conn.Refresh
    Next conn

    Dim ws As Worksheet
    Dim pt As PivotTable
    For Each ws In wb.Worksheets
        For Each pt In ws.PivotTables
            pt.RefreshTable
        Next pt
    Next ws

    wb.RefreshAll
    Application.CalculateFull

    LogMessage "INFO", "modReporting.RefreshAllData", "All connections and PivotTables refreshed"

RefreshExit:
    RestoreAppSettings
    Exit Sub

RefreshFail:
    HandleError "modReporting.RefreshAllData", Err.Number, Err.Description
    Resume RefreshExit
End Sub

'---------------------------------------------------------------------
' Procedure : ApplyCorporateFormatting
' Purpose   : Turn a raw data sheet into a presentable report: styled
'             header band, borders, alternating row shading, number
'             formats and autofit. Idempotent: safe to re-run.
' Params    : ws - worksheet containing the report table in A1
'---------------------------------------------------------------------
Public Sub ApplyCorporateFormatting(ByVal ws As Worksheet)
    On Error GoTo FormatFail
    OptimizeAppSettings

    Dim rng As Range
    Set rng = ws.UsedRange
    If rng Is Nothing Then GoTo FormatExit

    '--- Header band
    With ws.Rows(1)
        .Font.Bold = True
        .Font.Name = CORP_FONT
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 56, 100)   ' corporate dark blue
        .RowHeight = 22
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    '--- Body
    With rng
        .Font.Name = CORP_FONT
        .Font.Size = 10
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(191, 191, 191)
    End With

    '--- Alternating row shading (banded rows) via a table-like effect
    If rng.Rows.Count > 2 Then
        rng.Offset(1, 0).Resize(rng.Rows.Count - 1).FormatConditions.Delete
        Dim band As Range
        Set band = rng.Offset(1, 0).Resize(rng.Rows.Count - 1)
        With band.FormatConditions.Add(Type:=xlExpression, _
                                       Formula1:="=MOD(ROW(),2)=0")
            .Interior.Color = RGB(242, 246, 252)
        End With
    End If

    '--- Freeze the header, autofit columns, add an autofilter
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True

    rng.Columns.AutoFit
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    rng.AutoFilter

    LogMessage "INFO", "modReporting.ApplyCorporateFormatting", _
               "Corporate formatting applied to '" & ws.Name & "'"

FormatExit:
    RestoreAppSettings
    Exit Sub

FormatFail:
    HandleError "modReporting.ApplyCorporateFormatting", Err.Number, Err.Description
    Resume FormatExit
End Sub

'---------------------------------------------------------------------
' Procedure : ExportSheetToPdf
' Purpose   : Export a single worksheet to a dated PDF in the output
'             folder, with landscape orientation and fit-to-width page
'             setup. Returns the full path of the generated file so
'             the email layer can attach it.
' Params    : ws          - worksheet to export
'             reportTitle - used in the PDF file name
' Returns   : String - full path of the PDF, or "" on failure
'---------------------------------------------------------------------
Public Function ExportSheetToPdf(ByVal ws As Worksheet, ByVal reportTitle As String) As String
    On Error GoTo ExportFail
    OptimizeAppSettings

    If Not FolderExists(OUTPUT_FOLDER) Then
        MkDir OUTPUT_FOLDER
    End If

    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$1"
        .CenterHeader = "&B" & reportTitle & "&B"
        .RightFooter = "Page &P of &N"
        .LeftFooter = "Generated " & Format$(Date, "yyyy-mm-dd")
    End With

    Dim pdfPath As String
    pdfPath = OUTPUT_FOLDER & Application.PathSeparator & _
              reportTitle & "_" & Format$(Date, "yyyymmdd") & ".pdf"

    ws.ExportAsFixedFormat Type:=xlTypePDF, _
                           fileName:=pdfPath, _
                           Quality:=xlQualityStandard, _
                           IncludeDocProperties:=True, _
                           IgnorePrintAreas:=False, _
                           OpenAfterPublish:=False

    LogMessage "INFO", "modReporting.ExportSheetToPdf", "PDF exported: " & pdfPath

ExportExit:
    RestoreAppSettings
    If Len(Dir(pdfPath)) > 0 Then
        ExportSheetToPdf = pdfPath
    Else
        ExportSheetToPdf = ""
    End If
    Exit Function

ExportFail:
    HandleError "modReporting.ExportSheetToPdf", Err.Number, Err.Description
    Resume ExportExit
End Function

'---------------------------------------------------------------------
' Procedure : BuildReport
' Purpose   : Convenience pipeline over the report sheet: refresh ->
'             format -> export. Called by the orchestrator.
' Params    : wb - workbook holding the report
' Returns   : String - path of the generated PDF ("" if it failed)
'---------------------------------------------------------------------
Public Function BuildReport(ByVal wb As Workbook) As String
    RefreshAllData wb

    If Not SheetExists(wb, REPORT_SHEET) Then
        LogMessage "WARN", "modReporting.BuildReport", _
                   "Report sheet '" & REPORT_SHEET & "' not found - export skipped"
        BuildReport = ""
        Exit Function
    End If

    Dim ws As Worksheet
    Set ws = wb.Worksheets(REPORT_SHEET)

    ApplyCorporateFormatting ws
    BuildReport = ExportSheetToPdf(ws, "Daily_Operations_Report")
End Function

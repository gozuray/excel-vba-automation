Attribute VB_Name = "modConsolidation"
'=====================================================================
' modConsolidation.bas
' Consolidate every CSV / Excel file found in a folder into a single
' master worksheet, tagging each row with its source file.
' Typical use: daily exports from an ops tool dropped into one folder.
'=====================================================================
Option Explicit

'--- Configuration constants ----------------------------------------
Public Const SOURCE_FOLDER As String = "C:\Reports\Incoming"  ' adjust per environment
Public Const MASTER_SHEET As String = "Master"

'---------------------------------------------------------------------
' Procedure : ConsolidateFolder
' Purpose   : Loop over all *.csv / *.xlsx files in a folder, append
'             their contents below the existing master data and record
'             the source file name on every imported row.
' Params    : folderPath - folder containing the source files
'             wbMaster   - workbook that holds the master sheet
' Returns   : Long - total data rows imported
'---------------------------------------------------------------------
Public Function ConsolidateFolder(ByVal folderPath As String, ByVal wbMaster As Workbook) As Long
    On Error GoTo ConsolidateFail
    OptimizeAppSettings

    If Not FolderExists(folderPath) Then
        Err.Raise vbObjectError + 1001, , "Source folder not found: " & folderPath
    End If

    Dim wsMaster As Worksheet
    Set wsMaster = GetOrCreateMaster(wbMaster)

    Dim fileName As String
    Dim totalRows As Long

    fileName = Dir(folderPath & Application.PathSeparator & "*.csv")
    Do While Len(fileName) > 0
        totalRows = totalRows + AppendFileToMaster(folderPath & Application.PathSeparator & fileName, wsMaster)
        fileName = Dir()
    Loop

    fileName = Dir(folderPath & Application.PathSeparator & "*.xlsx")
    Do While Len(fileName) > 0
        ' Never import the master workbook into itself
        If fileName <> wbMaster.Name Then
            totalRows = totalRows + AppendFileToMaster(folderPath & Application.PathSeparator & fileName, wsMaster)
        End If
        fileName = Dir()
    Loop

    LogMessage "INFO", "modConsolidation.ConsolidateFolder", _
               "Consolidated " & totalRows & " rows from '" & folderPath & "'"

ConsolidateExit:
    RestoreAppSettings
    ConsolidateFolder = totalRows
    Exit Function

ConsolidateFail:
    HandleError "modConsolidation.ConsolidateFolder", Err.Number, Err.Description
    Resume ConsolidateExit
End Function

'---------------------------------------------------------------------
' Procedure : AppendFileToMaster  (Private)
' Purpose   : Open one source file read-only, copy its used range
'             (without the header) under the master table and stamp a
'             SourceFile column. Opens files with UpdateLinks:=False
'             and ReadOnly:=True to avoid prompts and accidental edits.
' Returns   : Long - rows imported from this file
'---------------------------------------------------------------------
Private Function AppendFileToMaster(ByVal fullPath As String, ByVal wsMaster As Worksheet) As Long
    Dim wbSource As Workbook
    Set wbSource = Workbooks.Open(fileName:=fullPath, UpdateLinks:=False, ReadOnly:=True)

    Dim wsSource As Worksheet
    Set wsSource = wbSource.Worksheets(1)

    Dim lastSourceRow As Long, lastSourceCol As Long
    lastSourceRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row
    lastSourceCol = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column

    Dim imported As Long
    If lastSourceRow >= 2 Then
        Dim targetRow As Long
        targetRow = wsMaster.Cells(wsMaster.Rows.Count, 1).End(xlUp).Row + 1

        ' On the first import, copy the header row too.
        If targetRow = 1 Then
            wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(1, lastSourceCol)).Copy _
                Destination:=wsMaster.Cells(1, 1)
            wsMaster.Cells(1, lastSourceCol + 1).Value = "SourceFile"
            wsMaster.Rows(1).Font.Bold = True
            targetRow = 2
        End If

        wsSource.Range(wsSource.Cells(2, 1), wsSource.Cells(lastSourceRow, lastSourceCol)).Copy _
            Destination:=wsMaster.Cells(targetRow, 1)

        imported = lastSourceRow - 1
        wsMaster.Range(wsMaster.Cells(targetRow, lastSourceCol + 1), _
                       wsMaster.Cells(targetRow + imported - 1, lastSourceCol + 1)).Value = _
                       Mid$(fullPath, InStrRev(fullPath, Application.PathSeparator) + 1)
    End If

    wbSource.Close SaveChanges:=False
    AppendFileToMaster = imported
End Function

'---------------------------------------------------------------------
' Procedure : GetOrCreateMaster  (Private)
' Purpose   : Return the master sheet, creating it if missing.
'---------------------------------------------------------------------
Private Function GetOrCreateMaster(ByVal wb As Workbook) As Worksheet
    Dim ws As Worksheet
    If SheetExists(wb, MASTER_SHEET) Then
        Set ws = wb.Worksheets(MASTER_SHEET)
    Else
        Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        ws.Name = MASTER_SHEET
    End If
    Set GetOrCreateMaster = ws
End Function

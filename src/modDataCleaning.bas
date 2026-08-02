Attribute VB_Name = "modDataCleaning"
'=====================================================================
' modDataCleaning.bas
' Data preparation: trimming, deduplication and normalization of
' dates and text before the reporting layer consumes the data.
'=====================================================================
Option Explicit

'---------------------------------------------------------------------
' Procedure : TrimAllTextCells
' Purpose   : Remove leading/trailing/double spaces from every text
'             cell in the used range of a worksheet. Runs on the in-
'             memory variant array (single read + single write), which
'             is orders of magnitude faster than cell-by-cell loops.
' Params    : ws - worksheet to clean
'---------------------------------------------------------------------
Public Sub TrimAllTextCells(ByVal ws As Worksheet)
    Dim rng As Range
    Set rng = ws.UsedRange
    If rng Is Nothing Then Exit Sub

    Dim data As Variant
    data = rng.Value2

    Dim r As Long, c As Long
    For r = LBound(data, 1) To UBound(data, 1)
        For c = LBound(data, 2) To UBound(data, 2)
            If VarType(data(r, c)) = vbString Then
                data(r, c) = Application.WorksheetFunction.Trim(CStr(data(r, c)))
            End If
        Next c
    Next r

    rng.Value2 = data
End Sub

'---------------------------------------------------------------------
' Procedure : RemoveDuplicateRows
' Purpose   : Deduplicate a table range in place using the built-in
'             Range.RemoveDuplicates across all columns. Returns the
'             number of rows removed for logging.
' Params    : dataRange - the table range INCLUDING its header row
' Returns   : Long - rows deleted
'---------------------------------------------------------------------
Public Function RemoveDuplicateRows(ByVal dataRange As Range) As Long
    Dim before As Long
    before = dataRange.Rows.Count

    Dim colCount As Long
    colCount = dataRange.Columns.Count

    Dim colIndexes() As Long
    ReDim colIndexes(1 To colCount)
    Dim i As Long
    For i = 1 To colCount
        colIndexes(i) = i
    Next i

    dataRange.RemoveDuplicates Columns:=colIndexes, Header:=xlYes
    RemoveDuplicateRows = before - dataRange.Rows.Count
End Function

'---------------------------------------------------------------------
' Procedure : NormalizeDateColumn
' Purpose   : Coerce a column of mixed date representations (real
'             dates, "2026-08-02" strings, "02/08/2026" strings) into
'             true Excel date values with a single display format.
' Params    : ws          - worksheet containing the data
'             columnIndex - 1-based column to normalize
'             firstDataRow - row where data starts (default 2)
'---------------------------------------------------------------------
Public Sub NormalizeDateColumn(ByVal ws As Worksheet, ByVal columnIndex As Long, _
                               Optional ByVal firstDataRow As Long = 2)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, columnIndex).End(xlUp).Row
    If lastRow < firstDataRow Then Exit Sub

    Dim rng As Range
    Set rng = ws.Range(ws.Cells(firstDataRow, columnIndex), ws.Cells(lastRow, columnIndex))

    Dim data As Variant
    data = rng.Value2

    Dim r As Long
    For r = LBound(data, 1) To UBound(data, 1)
        If Not IsEmpty(data(r, 1)) Then
            If IsDate(data(r, 1)) Then
                ' Forces re-evaluation of string dates into serial values
                data(r, 1) = CDate(data(r, 1))
            End If
        End If
    Next r

    rng.Value2 = data
    rng.NumberFormat = "yyyy-mm-dd"
End Sub

'---------------------------------------------------------------------
' Procedure : NormalizeTextCase
' Purpose   : Apply a consistent text case (proper case by default) to
'             a column. Useful for names, regions, categories.
' Params    : ws          - worksheet containing the data
'             columnIndex - 1-based column to normalize
'             useUpperCase - False (default) = Proper Case, True = UPPER
'             firstDataRow - row where data starts (default 2)
'---------------------------------------------------------------------
Public Sub NormalizeTextCase(ByVal ws As Worksheet, ByVal columnIndex As Long, _
                             Optional ByVal useUpperCase As Boolean = False, _
                             Optional ByVal firstDataRow As Long = 2)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, columnIndex).End(xlUp).Row
    If lastRow < firstDataRow Then Exit Sub

    Dim rng As Range
    Set rng = ws.Range(ws.Cells(firstDataRow, columnIndex), ws.Cells(lastRow, columnIndex))

    Dim data As Variant
    data = rng.Value2

    Dim r As Long
    For r = LBound(data, 1) To UBound(data, 1)
        If VarType(data(r, 1)) = vbString Then
            If useUpperCase Then
                data(r, 1) = UCase$(CStr(data(r, 1)))
            Else
                data(r, 1) = Application.WorksheetFunction.Proper(CStr(data(r, 1)))
            End If
        End If
    Next r

    rng.Value2 = data
End Sub

'---------------------------------------------------------------------
' Procedure : CleanDataSheet
' Purpose   : Convenience pipeline: trim everything, deduplicate the
'             whole table and log the outcome. The reporting layer
'             calls this as its "prepare" step.
' Params    : ws - worksheet with a contiguous table starting in A1
'---------------------------------------------------------------------
Public Sub CleanDataSheet(ByVal ws As Worksheet)
    On Error GoTo CleanFail
    OptimizeAppSettings

    TrimAllText ws    ' internal alias kept private below
    Dim removed As Long
    removed = RemoveDuplicateRows(ws.UsedRange)

    LogMessage "INFO", "modDataCleaning.CleanDataSheet", _
               "Cleaned '" & ws.Name & "' - duplicates removed: " & removed

CleanExit:
    RestoreAppSettings
    Exit Sub

CleanFail:
    HandleError "modDataCleaning.CleanDataSheet", Err.Number, Err.Description
    Resume CleanExit
End Sub

'---------------------------------------------------------------------
' Private alias so the public API reads naturally while the granular
' procedures stay individually callable.
'---------------------------------------------------------------------
Private Sub TrimAllText(ByVal ws As Worksheet)
    TrimAllTextCells ws
End Sub

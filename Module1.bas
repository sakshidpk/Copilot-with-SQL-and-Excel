Attribute VB_Name = "Module1"
Sub CleanData()

    Dim ws As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim rng As Range
    Dim col As Long
    Dim header As String
    Dim medianVal As Double
    Dim modeVal As String
    Dim cell As Range

    Set ws = ActiveSheet

    ' Find last used row and column
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))

    ' Remove duplicates based on all columns
    Dim arrCols() As Variant
Dim i As Long

ReDim arrCols(1 To lastCol)
For i = 1 To lastCol
    arrCols(i) = i
Next i

rng.RemoveDuplicates Columns:=arrCols, header:=xlYes
   

    ' Replace "NA" and empty-like text with blanks
    rng.Replace What:="NA", Replacement:="", LookAt:=xlWhole
    rng.Replace What:="N/A", Replacement:="", LookAt:=xlWhole

    ' Loop through columns and fill missing values
    For col = 1 To lastCol
        header = Trim(ws.Cells(1, col).Value)

        If header = "Sales" Or header = "Quantity" Or header = "Total Sales" Then
            On Error Resume Next
            medianVal = Application.WorksheetFunction.Median(ws.Range(ws.Cells(2, col), ws.Cells(lastRow, col)))
            On Error GoTo 0

            For Each cell In ws.Range(ws.Cells(2, col), ws.Cells(lastRow, col))
                If Trim(cell.Value) = "" Then
                    cell.Value = medianVal
                End If
            Next cell

        Else
            On Error Resume Next
            modeVal = Application.WorksheetFunction.Mode(ws.Range(ws.Cells(2, col), ws.Cells(lastRow, col)))
            On Error GoTo 0

            If modeVal = "" Then modeVal = "Unknown"

            For Each cell In ws.Range(ws.Cells(2, col), ws.Cells(lastRow, col))
                If Trim(cell.Value) = "" Then
                    cell.Value = modeVal
                End If
            Next cell
        End If
    Next col

    ' Format header row
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .HorizontalAlignment = xlCenter
    End With

    ' Apply borders and autofit
    With rng
        .Borders.LineStyle = xlContinuous
        .Columns.AutoFit
    End With

    MsgBox "Data cleaning completed successfully.", vbInformation

End Sub

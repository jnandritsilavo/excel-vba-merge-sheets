Attribute VB_Name = "fusion_feuilles"
Option Explicit

Sub FusionnerFeuilles()

    Dim ws As Worksheet
    Dim wsFusion As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim destRow As Long
    Dim firstSheet As Boolean

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    On Error Resume Next
    Worksheets("Fusion").Delete
    On Error GoTo 0

    Set wsFusion = Worksheets.Add
    wsFusion.Name = "Fusion"

    destRow = 1
    firstSheet = True

    For Each ws In ThisWorkbook.Worksheets

        If ws.Name <> "Fusion" Then

            lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

            If firstSheet Then
                ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Copy wsFusion.Cells(destRow, 1)
                destRow = wsFusion.Cells(wsFusion.Rows.Count, 1).End(xlUp).Row + 1
                firstSheet = False
            Else
                ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol)).Copy wsFusion.Cells(destRow, 1)
                destRow = wsFusion.Cells(wsFusion.Rows.Count, 1).End(xlUp).Row + 1
            End If

        End If

    Next ws

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "Fusion terminée"

End Sub

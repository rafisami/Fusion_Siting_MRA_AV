Option Explicit

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error GoTo Finished
    If Sh.Name = "Inputs" Then
        If Not Intersect(Target, Sh.Range("B4:B5")) Is Nothing Then
            ResizeInputTables
            MarkInputsChanged
        ElseIf Not Intersect(Target, Sh.Range("B13:W1048576")) Is Nothing Then
            MarkInputsChanged
        End If
    ElseIf Sh.Name = "Site values" Then
        If Not Intersect(Target, Sh.Range("F3:Z4")) Is Nothing Then
            MarkInputsChanged
        ElseIf Not Intersect(Target, Sh.Range("B7:Z1048576")) Is Nothing Then
            MarkInputsChanged
        End If
    End If
Finished:
End Sub

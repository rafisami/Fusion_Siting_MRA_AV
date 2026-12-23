Option Explicit

Public Sub RefreshResults()
    Dim folder As String, pythonExe As String, scriptFile As String, command As String
    Dim shell As Object
    On Error GoTo Failed
    folder = ThisWorkbook.Path
    If Len(folder) = 0 Then
        MsgBox "Save this workbook in the tool folder first.", vbInformation, "Fusion siting"
        Exit Sub
    End If
    pythonExe = folder & "\.venv\Scripts\pythonw.exe"
    scriptFile = folder & "\fusion_siting_tool.py"
    If Dir(pythonExe) = "" Or Dir(scriptFile) = "" Then
        MsgBox "Keep the workbook and Python code in the same folder. Run Setup_Tool.bat once before using Refresh.", vbInformation, "Fusion siting"
        Exit Sub
    End If
    If ThisWorkbook.Worksheets("Inputs").Range("B7").Value = "Refreshing..." Then Exit Sub
    ResizeInputTables
    ThisWorkbook.Worksheets("Inputs").Range("B7").Value = "Refreshing..."
    command = Chr(34) & pythonExe & Chr(34) & " " & Chr(34) & scriptFile & Chr(34)
    command = command & " refresh-open --workbook " & Chr(34) & ThisWorkbook.FullName & Chr(34)
    Set shell = CreateObject("WScript.Shell")
    shell.Run command, 0, False
    Exit Sub
Failed:
    ThisWorkbook.Worksheets("Inputs").Range("B7").Value = "Could not refresh: " & Err.Description
End Sub

Public Sub ResizeInputTables()
    Dim n As Variant, m As Variant, ws As Worksheet
    On Error GoTo Finished
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Inputs")
    n = ws.Range("B4").Value
    m = ws.Range("B5").Value
    If IsNumeric(n) And Len(CStr(n)) > 0 Then
        If n >= 1 And n = Fix(n) And n <= 1048564 Then
            ws.ListObjects("ExpertInputs").Resize ws.Range("A12:W" & 12 + CLng(n))
            ws.Range("A13:A" & 12 + CLng(n)).Formula = "=ROW()-12"
        End If
    End If
    If IsNumeric(m) And Len(CStr(m)) > 0 Then
        If m >= 1 And m = Fix(m) And m <= 1048570 Then
            Set ws = ThisWorkbook.Worksheets("Site values")
            ws.ListObjects("SiteInputs").Resize ws.Range("A6:Z" & 6 + CLng(m))
            ws.Range("A7:A" & 6 + CLng(m)).Formula = "=ROW()-6"
        End If
    End If
Finished:
    Application.EnableEvents = True
End Sub

Public Sub MarkInputsChanged()
    Dim ws As Worksheet, output As Worksheet
    On Error GoTo Finished
    Application.EnableEvents = False
    Set ws = ThisWorkbook.Worksheets("Inputs")
    ws.Range("B7").Value = "Inputs changed. Click Refresh results."
    For Each output In ThisWorkbook.Worksheets
        If output.Name = "Attribute ranking" Or output.Name = "Site ranking" Then
            If output.UsedRange.Rows.Count >= 7 Then
                output.Range("A7:H" & output.UsedRange.Rows.Count + 6).ClearContents
            End If
            output.Range("A3").Value = "Click Refresh results after completing the inputs."
        End If
    Next output
Finished:
    Application.EnableEvents = True
End Sub

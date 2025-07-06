Private Sub Worksheet_Change(ByVal Target As Range)
    Dim ws As Worksheet
    Set ws = Me

    Dim lastRow As Long
    Dim paramName As String
    Dim maxLUCell As Range, numLUCell As Range
    Dim i As Long
    Dim maxLUs As Long

    lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row ' Last used row in column C

    ' Step 1: Find relevant rows by parameter name
    For i = 4 To lastRow
        paramName = Trim(ws.Cells(i, 3).Value)

        Select Case paramName
            Case "Max LUs supported by device"
                Set maxLUCell = ws.Cells(i, 4)
            Case "No. of LUs to Provision"
                Set numLUCell = ws.Cells(i, 4)
        End Select
    Next i

    ' If maxLUCell not assigned, exit
    If maxLUCell Is Nothing Or numLUCell Is Nothing Then Exit Sub

    ' Trigger only if Max LU cell was changed
    If Intersect(Target, maxLUCell) Is Nothing Then Exit Sub

    ' Validate new Max LUs value
    If Not IsNumeric(maxLUCell.Value) Then
        MsgBox "Max LUs must be a number (8 or 32).", vbExclamation
        Exit Sub
    End If

    maxLUs = CLng(maxLUCell.Value)
    If maxLUs <> 8 And maxLUs <> 32 Then
        MsgBox "Only 8 or 32 are valid options for Max LUs.", vbExclamation
        Exit Sub
    End If

    ' Clear old value
    numLUCell.Value = ""

    ' Update validation on No. of LUs
    With numLUCell.Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="0", Formula2:=CStr(maxLUs)
        .IgnoreBlank = True
        .InputMessage = ""
        .ErrorMessage = "Enter a number from 0 to " & maxLUs
        .ShowError = True
    End With
End Sub
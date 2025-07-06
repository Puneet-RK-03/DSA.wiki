Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Dim ws As Worksheet
    Set ws = Me

    Dim row As Long, lastRow As Long
    Dim paramName As String
    Dim maxLUCell As Range, numLUCell As Range
    Dim maxLUs As Variant

    ' Check if user clicked in column D (Value column)
    If Target.Column <> 4 Or Target.Cells.Count > 1 Then Exit Sub

    ' Find parameter rows
    lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    For row = 4 To lastRow
        paramName = Trim(ws.Cells(row, 3).Value)

        Select Case paramName
            Case "Max LUs supported by device"
                Set maxLUCell = ws.Cells(row, 4)
            Case "No. of LUs to Provision"
                Set numLUCell = ws.Cells(row, 4)
        End Select
    Next row

    ' Exit if clicked cell is not No. of LUs to Provision
    If numLUCell Is Nothing Or Intersect(Target, numLUCell) Is Nothing Then Exit Sub

    ' Read Max LUs value
    If maxLUCell Is Nothing Or Not IsNumeric(maxLUCell.Value) Then
        MsgBox "Please enter a valid Max LUs (8 or 32) first.", vbExclamation
        Exit Sub
    End If

    maxLUs = CLng(maxLUCell.Value)
    If maxLUs <> 8 And maxLUs <> 32 Then
        MsgBox "Max LUs must be 8 or 32.", vbExclamation
        Exit Sub
    End If

    ' Apply dynamic validation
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
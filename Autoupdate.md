Private Sub Worksheet_Change(ByVal Target As Range)
    Dim ws As Worksheet
    Set ws = Me

    Dim lastRow As Long
    Dim paramName As String
    Dim row As Long
    Dim maxLUCell As Range, numLUCell As Range
    Dim maxLUs As Long
    Dim valCell As Range

    On Error GoTo Cleanup
    Application.EnableEvents = False

    ' Find rows by parameter names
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

    ' Exit if cells not found or irrelevant cell changed
    If maxLUCell Is Nothing Or numLUCell Is Nothing Then GoTo Cleanup
    If Intersect(Target, maxLUCell, numLUCell) Is Nothing Then GoTo Cleanup

    ' Refresh validation only if Max LUs was changed
    If Intersect(Target, maxLUCell) Is Nothing Then GoTo Cleanup

    ' Validate Max LUs input
    If Not IsNumeric(maxLUCell.Value) Then
        MsgBox "Max LUs must be 8 or 32.", vbExclamation
        GoTo Cleanup
    End If

    maxLUs = CLng(maxLUCell.Value)
    If maxLUs <> 8 And maxLUs <> 32 Then
        MsgBox "Only 8 or 32 are valid Max LUs.", vbExclamation
        GoTo Cleanup
    End If

    ' Clear previous value to avoid mismatch
    numLUCell.Value = ""

    ' Apply new range validation to "No. of LUs to Provision"
    With numLUCell.Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="0", Formula2:=CStr(maxLUs)
        .IgnoreBlank = True
        .InputMessage = ""
        .ErrorMessage = "Enter a number from 0 to " & maxLUs
        .ShowError = True
    End With

Cleanup:
    Application.EnableEvents = True
End Sub
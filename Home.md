Public Sub CreateConfigDescriptorTable()
    Dim ws As Worksheet
    Dim startCell As Range
    Dim tableRange As Range
    Dim lastRow As Long
    Dim numLUCell As Range

    ' Create or use Sheet1
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Sheet1")
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add
        ws.Name = "Sheet1"
    End If
    On Error GoTo 0

    ws.Cells.Clear
    Set startCell = ws.Range("B2")

    ' === Title Row ===
    With ws.Range(startCell, startCell.Offset(0, 2))
        .Merge
        .Value = "Configuration descriptor (Header and Device descriptor)"
        .Font.Bold = True
        .Interior.Color = RGB(198, 239, 206)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' === Column Headers ===
    With startCell.Offset(1, 0).Resize(1, 4)
        .Value = Array("Sl no.", "Parameter Name", "Value", "Note")
        .Font.Bold = True
        .Interior.Color = RGB(198, 239, 206)
    End With

    ' === Parameters List ===
    Dim paramList As Variant
    paramList = Array( _
        Array("Capacity of Device (GB)", "64,128,256,512,1024", ""), _
        Array("Max LUs supported by device", "8,32", "Please enter the max number of LUs supported by your device."), _
        Array("No. of LUs to Provision", "range:0-8", ""), _
        Array("UFS spec version", "3.1 or above,Below 3.1", "Enter the UFS spec version followed by your device.") _
    )

    Dim i As Long, rowStart As Long
    rowStart = 4

    For i = 0 To UBound(paramList)
        ws.Cells(rowStart + i, 2).Value = i + 1
        ws.Cells(rowStart + i, 3).Value = paramList(i)(0)
        If paramList(i)(2) <> "" Then ws.Cells(rowStart + i, 5).Value = paramList(i)(2)

        Dim rule As String
        rule = paramList(i)(1)

        If rule <> "" Then
            With ws.Cells(rowStart + i, 4).Validation
                .Delete

                If Left(rule, 6) = "range:" Then
                    Dim parts() As String
                    parts = Split(Mid(rule, 7), "-")
                    If UBound(parts) = 1 Then
                        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
                            Operator:=xlBetween, Formula1:=Trim(parts(0)), Formula2:=Trim(parts(1))
                        .IgnoreBlank = True
                        .InputMessage = ""
                        .ErrorMessage = "Enter a number between " & parts(0) & " and " & parts(1)
                        .ShowError = True
                    End If
                Else
                    .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                        Operator:=xlBetween, Formula1:=rule
                    .IgnoreBlank = True
                    .InCellDropdown = True
                    .InputMessage = ""
                    .ErrorMessage = "Select a valid option from the list."
                    .ShowError = True
                End If
            End With
        End If

        ' Capture No. of LUs cell reference
        If paramList(i)(0) = "No. of LUs to Provision" Then
            Set numLUCell = ws.Cells(rowStart + i, 4)
        End If
    Next i

    ' === Format + Protect ===
    lastRow = rowStart + UBound(paramList) - 1
    Set tableRange = ws.Range("B2", ws.Cells(lastRow, 5))
    With tableRange.Borders
        .LineStyle = xlContinuous
        .Color = vbBlack
        .Weight = xlThin
    End With

    ws.Columns("B:E").AutoFit

    ' === Sheet protection and visual disable ===
    ws.Unprotect Password:="cfglock"
    ws.Cells.Locked = True
    ws.Range("D4:D100").Locked = False

    If Not numLUCell Is Nothing Then
        numLUCell.Locked = True
        numLUCell.Interior.Color = RGB(217, 217, 217)
    End If

    ws.Protect Password:="cfglock", UserInterfaceOnly:=True
End Sub
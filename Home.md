M
M
M


Public Sub CreateConfigDescriptorTable()
    Dim ws As Worksheet
    Dim startCell As Range
    Dim tableRange As Range
    Dim lastRow As Long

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

    ' === Header Title Row ===
    With ws.Range(startCell, startCell.Offset(0, 2))
        .Merge
        .Value = "Configuration descriptor (Header and Device descriptor)"
        .Font.Bold = True
        .Interior.Color = RGB(198, 239, 206) ' Light green
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' === Column Headers ===
    With startCell.Offset(1, 0).Resize(1, 4)
        .Value = Array("Sl no.", "Parameter Name", "Value", "Note")
        .Font.Bold = True
        .Interior.Color = RGB(198, 239, 206) ' Light green
    End With

    ' === Data Rows ===
    Dim paramList As Variant
    paramList = Array( _
        Array("Capacity of Device (GB)", "64,128,256,512,1024", ""), _
        Array("Max LUs supported by device", "8,32", "Please enter the max number of LUs supported by your device."), _
        Array("No. of LUs to Provision", "range:0-$MaxLUs", ""), _
        Array("UFS spec version", "3.1 or above,Below 3.1", "Enter the UFS spec version followed by your device.") _
    )

    Dim i As Long, rowStart As Long
    rowStart = 4 ' B2 is row 2 → data starts from row 4

    Dim maxLUsValue As Long
    maxLUsValue = 8 ' default fallback if not yet set

    For i = 0 To UBound(paramList)
        With ws.Cells(rowStart + i, 2)
            .Value = i + 1 ' Sl. no.
        End With
        With ws.Cells(rowStart + i, 3)
            .Value = paramList(i)(0)
        End With

        Dim valCell As Range
        Set valCell = ws.Cells(rowStart + i, 4)

        ' Apply validation
        Dim rawValidation As String
        rawValidation = paramList(i)(1)

        If rawValidation <> "" Then
            With valCell.Validation
                .Delete

                If LCase(Left(rawValidation, 6)) = "range:" Then
                    ' Handle range validation
                    Dim rangeExpr As String
                    rangeExpr = Mid(rawValidation, 7)

                    ' Handle dynamic placeholder like $MaxLUs
                    If InStr(rangeExpr, "$MaxLUs") > 0 Then
                        Dim maxLUCell As Range
                        Set maxLUCell = ws.Cells(rowStart + 1, 4) ' Row 5, D5

                        If IsNumeric(maxLUCell.Value) Then
                            maxLUsValue = CLng(maxLUCell.Value)
                        End If

                        rangeExpr = Replace(rangeExpr, "$MaxLUs", CStr(maxLUsValue))
                    End If

                    ' Now apply as numeric range
                    Dim rangeParts() As String
                    rangeParts = Split(rangeExpr, "-")
                    If UBound(rangeParts) = 1 Then
                        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
                             Operator:=xlBetween, Formula1:=Trim(rangeParts(0)), Formula2:=Trim(rangeParts(1))
                        .IgnoreBlank = True
                        .InputMessage = ""
                        .ErrorMessage = "Enter a number from " & rangeParts(0) & " to " & rangeParts(1)
                    End If

                Else
                    ' List validation
                    .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                         Formula1:=rawValidation
                    .IgnoreBlank = True
                    .InCellDropdown = True
                    .InputTitle = ""
                    .ErrorMessage = "Select a valid option from the list."
                End If

                .ShowInput = True
                .ShowError = True
            End With
        End If

        ' Add note if present
        If paramList(i)(2) <> "" Then
            ws.Cells(rowStart + i, 5).Value = paramList(i)(2)
        End If
    Next i

    ' === Apply borders to the whole table ===
    lastRow = rowStart + UBound(paramList) - 1
    Set tableRange = ws.Range("B2", ws.Cells(lastRow, 5))
    With tableRange.Borders
        .LineStyle = xlContinuous
        .Color = vbBlack
        .Weight = xlThin
    End With

    ws.Columns("B:E").AutoFit
End Sub



M
M
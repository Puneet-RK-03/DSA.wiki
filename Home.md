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
        Array("No. of LUs to Provision", "", ""), _
        Array("UFS spec version", "3.1 or above,Below 3.1", "Enter the UFS spec version followed by your device.") _
    )

    Dim i As Long, rowStart As Long
    rowStart = 4 ' B2 is row 2 → data starts from row 4

    For i = 0 To UBound(paramList)
        With ws.Cells(rowStart + i, 2)
            .Value = i + 1 ' Sl. no.
        End With
        With ws.Cells(rowStart + i, 3)
            .Value = paramList(i)(0)
        End With

        ' Apply data validation if values are specified
        If paramList(i)(1) <> "" Then
            With ws.Cells(rowStart + i, 4).Validation
                .Delete
                .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:= _
                     xlBetween, Formula1:=paramList(i)(1)
                .IgnoreBlank = True
                .InCellDropdown = True
                .InputTitle = ""
                .ErrorTitle = ""
                .InputMessage = ""
                .ErrorMessage = "Select a valid option from the list."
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




https://github.com/Puneet-RK-03/DSA/wiki
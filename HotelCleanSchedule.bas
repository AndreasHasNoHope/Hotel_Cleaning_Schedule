Attribute VB_Name = "Module1"
Sub ProcessReservations()

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(1)

    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).row
    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim i As Long
    For i = 3 To lastRow ' Start from row 3

        ' Read values
        Dim arrivalDate As Variant: arrivalDate = ws.Cells(i, "B").Value
        Dim duration As Variant: duration = ws.Cells(i, "C").Value
        Dim people As Variant: people = ws.Cells(i, "D").Value

        ' Read and normalize room status in column E (manual Yes/No)
        Dim roomStatus As String
        roomStatus = Trim(UCase(ws.Cells(i, "E").Value))

        ' If blank or invalid, default to No and update cell
        If roomStatus <> "YES" And roomStatus <> "NO" Then
            roomStatus = "NO"
            ws.Cells(i, "E").Value = roomStatus
        End If

        Dim roomNumber As String: roomNumber = ws.Cells(i, "A").Value

        If IsDate(arrivalDate) And IsNumeric(duration) And duration > 0 Then
            Dim departureDate As Date: departureDate = DateAdd("d", CLng(duration), arrivalDate)
            Dim colArrival As Long, colDeparture As Long, j As Long

            ' Find columns matching arrival and departure dates
            For j = 6 To lastCol
                If ws.Cells(1, j).Value = arrivalDate Then colArrival = j
                If ws.Cells(1, j).Value = departureDate Then colDeparture = j
            Next j

            ' Build entry text for arrival/departure cells
            Dim entryText As String
            If roomStatus = "YES" Then
                entryText = "balc" & people
            ElseIf roomStatus = "NO" Then
                entryText = "D" & people
            Else
                entryText = people
            End If

            If colArrival > 0 Then ws.Cells(i, colArrival).Value = entryText
            If colDeparture > 0 Then ws.Cells(i, colDeparture).Value = entryText

            ' Schedule sheet changes and cleaning
            Dim sheetDays As Variant
            Select Case CLng(duration)
                Case 5: sheetDays = Array(2)
                Case 6, 7: sheetDays = Array(3)
                Case 8: sheetDays = Array(4)
                Case 9, 10: sheetDays = Array(3, 6)
                Case 11: sheetDays = Array(3, 7)
                Case 12: sheetDays = Array(4, 8)
                Case 13: sheetDays = Array(3, 6, 9)
                Case 14: sheetDays = Array(3, 7, 10)
                Case 15: sheetDays = Array(4, 8, 11)
                Case 16: sheetDays = Array(4, 8, 12)
                Case Else: sheetDays = Array()
            End Select

            Dim dayDate As Date: dayDate = DateAdd("d", 1, arrivalDate)
            Dim dayCount As Long: dayCount = 1
            Dim toggle As Boolean: toggle = True
            Dim afterSheets As Boolean: afterSheets = False

            Do While dayDate < departureDate
                Dim colDay As Long: colDay = GetColumnByDate(ws, dayDate)
                If colDay > 0 Then
                    Dim isSheetDay As Boolean: isSheetDay = False
                    Dim k As Long
                    For k = LBound(sheetDays) To UBound(sheetDays)
                        If dayCount = sheetDays(k) Then
                            isSheetDay = True
                            Exit For
                        End If
                    Next k

                    If isSheetDay Then
                        ws.Cells(i, colDay).Value = "O"  ' Sheet change mark
                        afterSheets = True
                    ElseIf afterSheets Then
                        ws.Cells(i, colDay).Value = roomNumber
                        toggle = True
                        afterSheets = False
                    Else
                        If toggle Then
                            ws.Cells(i, colDay).Value = "TOW" ' Towel change mark
                        Else
                            ws.Cells(i, colDay).Value = roomNumber
                        End If
                        toggle = Not toggle
                    End If
                End If

                dayDate = DateAdd("d", 1, dayDate)
                dayCount = dayCount + 1
            Loop
        End If
    Next i

    ' Summary row 2: count clean / O per column
    Dim col As Long, row As Long
    Dim cleanCount As Long, sheetCount As Long
    Dim cellText As String

    Dim regexClean As Object
    Set regexClean = CreateObject("VBScript.RegExp")
    regexClean.Pattern = "\bT\b"
    regexClean.Global = True
    regexClean.IgnoreCase = True

    Dim regexSheets As Object
    Set regexSheets = CreateObject("VBScript.RegExp")
    regexSheets.Pattern = "\bO\b"
    regexSheets.Global = True
    regexSheets.IgnoreCase = True

    For col = 6 To lastCol
        cleanCount = 0
        sheetCount = 0
        For row = 3 To lastRow
            cellText = LCase(ws.Cells(row, col).Value)
            If Len(Trim(cellText)) > 0 Then
                If regexClean.test(cellText) Then
                    cleanCount = cleanCount + regexClean.Execute(cellText).Count
                End If
                If regexSheets.test(cellText) Then
                    sheetCount = sheetCount + regexSheets.Execute(cellText).Count
                End If
            End If
        Next row
        ws.Cells(2, col).Value = cleanCount & "/" & sheetCount
    Next col

    MsgBox "Processing complete!"

End Sub


Function GetColumnByDate(ws As Worksheet, dt As Date) As Long
    Dim j As Long
    For j = 6 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        If IsDate(ws.Cells(1, j).Value) Then
            If ws.Cells(1, j).Value = dt Then
                GetColumnByDate = j
                Exit Function
            End If
        End If
    Next j
    GetColumnByDate = 0
End Function

Sub ProcessReservations()

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(1)

    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).row
    Dim lastCol As Long: lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    Dim i As Long
    For i = 3 To lastRow ' Start from row 3

        ' Read values
        Dim arrivalDate As Variant: arrivalDate = ws.Cells(i, "B").Value
        Dim duration As Variant: duration = ws.Cells(i, "C").Value
        Dim people As Variant: people = ws.Cells(i, "D").Value

        ' Read and normalize room status in column E (manual Yes/No)
        Dim roomStatus As String
        roomStatus = Trim(UCase(ws.Cells(i, "E").Value))

        ' If blank or invalid, default to No and update cell
        If roomStatus <> "YES" And roomStatus <> "NO" Then
            roomStatus = "NO"
            ws.Cells(i, "E").Value = roomStatus
        End If

        Dim roomNumber As String: roomNumber = ws.Cells(i, "A").Value

        If IsDate(arrivalDate) And IsNumeric(duration) And duration > 0 Then
            Dim departureDate As Date: departureDate = DateAdd("d", CLng(duration), arrivalDate)
            Dim colArrival As Long, colDeparture As Long, j As Long

            ' Find columns matching arrival and departure dates
            For j = 6 To lastCol
                If ws.Cells(1, j).Value = arrivalDate Then colArrival = j
                If ws.Cells(1, j).Value = departureDate Then colDeparture = j
            Next j

            ' Build entry text for arrival/departure cells
            Dim entryText As String
            If roomStatus = "YES" Then
                entryText = "balc" & people
            ElseIf roomStatus = "NO" Then
                entryText = "D" & people
            Else
                entryText = people
            End If

            If colArrival > 0 Then ws.Cells(i, colArrival).Value = entryText
            If colDeparture > 0 Then ws.Cells(i, colDeparture).Value = entryText

            ' Schedule sheet changes and cleaning
            Dim sheetDays As Variant
            Select Case CLng(duration)
                Case 5: sheetDays = Array(2)
                Case 6, 7: sheetDays = Array(3)
                Case 8: sheetDays = Array(4)
                Case 9, 10: sheetDays = Array(3, 6)
                Case 11: sheetDays = Array(3, 7)
                Case 12: sheetDays = Array(4, 8)
                Case 13: sheetDays = Array(3, 6, 9)
                Case 14: sheetDays = Array(3, 7, 10)
                Case 15: sheetDays = Array(4, 8, 11)
                Case 16: sheetDays = Array(4, 8, 12)
                Case Else: sheetDays = Array()
            End Select

            Dim dayDate As Date: dayDate = DateAdd("d", 1, arrivalDate)
            Dim dayCount As Long: dayCount = 1
            Dim toggle As Boolean: toggle = True
            Dim afterSheets As Boolean: afterSheets = False

            Do While dayDate < departureDate
                Dim colDay As Long: colDay = GetColumnByDate(ws, dayDate)
                If colDay > 0 Then
                    Dim isSheetDay As Boolean: isSheetDay = False
                    Dim k As Long
                    For k = LBound(sheetDays) To UBound(sheetDays)
                        If dayCount = sheetDays(k) Then
                            isSheetDay = True
                            Exit For
                        End If
                    Next k

                    If isSheetDay Then
                        ws.Cells(i, colDay).Value = "O"  ' Sheet change mark
                        afterSheets = True
                    ElseIf afterSheets Then
                        ws.Cells(i, colDay).Value = roomNumber
                        toggle = True
                        afterSheets = False
                    Else
                        If toggle Then
                            ws.Cells(i, colDay).Value = "TOW" ' Towel change mark
                        Else
                            ws.Cells(i, colDay).Value = roomNumber
                        End If
                        toggle = Not toggle
                    End If
                End If

                dayDate = DateAdd("d", 1, dayDate)
                dayCount = dayCount + 1
            Loop
        End If
    Next i

    ' Summary row 2: count clean / O per column
    Dim col As Long, row As Long
    Dim cleanCount As Long, sheetCount As Long
    Dim cellText As String

    Dim regexClean As Object
    Set regexClean = CreateObject("VBScript.RegExp")
    regexClean.Pattern = "\bT\b"
    regexClean.Global = True
    regexClean.IgnoreCase = True

    Dim regexSheets As Object
    Set regexSheets = CreateObject("VBScript.RegExp")
    regexSheets.Pattern = "\bO\b"
    regexSheets.Global = True
    regexSheets.IgnoreCase = True

    For col = 6 To lastCol
        cleanCount = 0
        sheetCount = 0
        For row = 3 To lastRow
            cellText = LCase(ws.Cells(row, col).Value)
            If Len(Trim(cellText)) > 0 Then
                If regexClean.test(cellText) Then
                    cleanCount = cleanCount + regexClean.Execute(cellText).Count
                End If
                If regexSheets.test(cellText) Then
                    sheetCount = sheetCount + regexSheets.Execute(cellText).Count
                End If
            End If
        Next row
        ws.Cells(2, col).Value = cleanCount & "/" & sheetCount
    Next col

    MsgBox "Processing complete!"

End Sub


Function GetColumnByDate(ws As Worksheet, dt As Date) As Long
    Dim j As Long
    For j = 6 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        If IsDate(ws.Cells(1, j).Value) Then
            If ws.Cells(1, j).Value = dt Then
                GetColumnByDate = j
                Exit Function
            End If
        End If
    Next j
    GetColumnByDate = 0
End Function



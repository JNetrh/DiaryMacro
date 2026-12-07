Option Explicit

' Function to determine if a year is a leap year
Function LeapYear(Year As Integer) As Integer
    If ((Year Mod 4) + (Year Mod 100) + (Year Mod 400)) = 0 Then
        LeapYear = 1
    ElseIf (Year Mod 4) = 0 And (Year Mod 100) > 0 And (Year Mod 400) > 0 Then
        LeapYear = 1
    Else
        LeapYear = 0
    End If
End Function

' Function to get the number of days in a specific month
Function DaysInMonth(Month As Integer, Year As Integer) As Integer
    Dim Days(1 To 12) As Integer

    ' Days in each month
    Days(1) = 31   ' January
    Days(2) = 28   ' February (will be adjusted for leap year)
    Days(3) = 31   ' March
    Days(4) = 30   ' April
    Days(5) = 31   ' May
    Days(6) = 30   ' June
    Days(7) = 31   ' July
    Days(8) = 31   ' August
    Days(9) = 30   ' September
    Days(10) = 31  ' October
    Days(11) = 30  ' November
    Days(12) = 31  ' December

    ' Adjust February for leap year
    If Month = 2 And LeapYear(Year) = 1 Then
        Days(2) = 29
    End If

    DaysInMonth = Days(Month)
End Function

' Function to get Czech day name
Function GetDayName(DayOfWeek As Integer) As String
    Select Case DayOfWeek
        Case 1: GetDayName = "PONDĚLÍ"
        Case 2: GetDayName = "ÚTERÝ"
        Case 3: GetDayName = "STŘEDA"
        Case 4: GetDayName = "ČTVRTEK"
        Case 5: GetDayName = "PÁTEK"
        Case 6: GetDayName = "SOBOTA"
        Case 7: GetDayName = "NEDĚLE"
    End Select
End Function

' Main macro to create the diary
'
' Parameters (read from first sheet):
'   Cell A1: Year (integer, e.g., 2025)
'   Cell B2: Header/footer height in cm (e.g., 0.5)
'   Cell C2: Margins for all sides in cm (e.g., 0.7)
'   Cell D2: Width of one unit (A+B+C = D+E = F+G, etc.) in cm (e.g., 3.35)
'   Cell E2: Row height in cm (e.g., 0.81)
'
Sub CreateDiar()
    Dim Year As Integer
    Dim ws As Worksheet
    Dim CurrentDate As Date
    Dim CurrentDay As Integer
    Dim CurrentMonth As Integer
    Dim WeekNum As Integer
    Dim StartRow As Long
    Dim i As Integer, j As Integer
    Dim DayOfWeek As Integer

    ' Parameters from first sheet (all in cm)
    Dim MarginCm As Double
    Dim HeaderFooterCm As Double
    Dim UnitWidthCm As Double
    Dim RowHeightCm As Double

    ' Read year from cell A1 in the first sheet
    Year = Sheets(1).Range("A1").Value

    ' Check if year is valid
    If Year < 1900 Or Year > 3000 Then
        MsgBox "Please enter a valid year in cell A1 of the first sheet.", vbExclamation
        Exit Sub
    End If

    ' Read parameters from first sheet (all values in cm)
    MarginCm = Sheets(1).Range("C2").Value           ' Margins for all sides
    HeaderFooterCm = Sheets(1).Range("B2").Value     ' Header/footer height
    UnitWidthCm = Sheets(1).Range("D2").Value        ' Width of A+B+C (one unit)
    RowHeightCm = Sheets(1).Range("E2").Value        ' Row height

    ' Validate parameters
    If MarginCm < 0 Or HeaderFooterCm < 0 Or UnitWidthCm < 0 Or RowHeightCm < 0 Then
        MsgBox "Invalid parameters. Please check cells B2, C2, D2, and E2 in the first sheet." & vbCrLf & _
               "All values must be positive numbers in centimeters.", vbExclamation
        Exit Sub
    End If

    ' Create or clear the diary sheet
    On Error Resume Next
    Set ws = Sheets("diář")
    If ws Is Nothing Then
        Set ws = Sheets.Add(After:=Sheets(Sheets.Count))
        ws.Name = "diář"
    Else
        ws.Cells.Clear
        ws.Cells.ClearFormats
    End If
    On Error GoTo 0

    ' Initialize starting date - find the Monday of the week containing January 1st
    CurrentDate = DateSerial(Year, 1, 1)

    ' Find what day of week Jan 1st is (1=Monday, 7=Sunday)
    DayOfWeek = Weekday(CurrentDate, vbMonday)

    ' If Jan 1st is not Monday, go back to the previous Monday
    If DayOfWeek > 1 Then
        CurrentDate = CurrentDate - (DayOfWeek - 1)
    End If

    ' Now CurrentDate is set to the Monday that starts the first week

    ' Generate 26 two-week spreads (52 weeks)
    StartRow = 1

    For WeekNum = 1 To 26
        Call CreateTwoWeekSpread(ws, CurrentDate, StartRow, Year, UnitWidthCm, RowHeightCm)

        ' Move to next two weeks (14 days)
        CurrentDate = CurrentDate + 14

        ' Move start row for next spread (accounting for spread height + gap)
        StartRow = StartRow + 26  ' Height for one spread (24 rows: 0-23) + 2 row gap
    Next WeekNum

    ' Set up page formatting
    Call SetupPageFormat(ws, MarginCm, HeaderFooterCm)

    MsgBox "Diary for year " & Year & " has been created successfully!", vbInformation
End Sub

' Subroutine to create one two-week spread
Sub CreateTwoWeekSpread(ws As Worksheet, StartDate As Date, StartRow As Long, Year As Integer, UnitWidthCm As Double, RowHeightCm As Double)
    Dim ColOffset As Integer
    Dim RowOffset As Long
    Dim TimeSlots() As String
    Dim i As Integer, j As Integer
    Dim CurrentDate As Date
    Dim DayNum As Integer
    Dim ColWidthMonth As Double
    Dim ColWidthDay As Double
    Dim RowHeightPoints As Double

    TimeSlots = Split("06,08,10,12,14,16,18,20", ",")

    ' Convert cm to Excel units
    ' UnitWidthCm is the width of A+B+C (or D+E, F+G, etc.)
    ' Month grid: 3 columns share this width
    ColWidthMonth = (UnitWidthCm / 3) * 2.83  ' cm to characters (approx 2.83 chars per cm)
    ' Day columns: 2 columns share this width
    ColWidthDay = (UnitWidthCm / 2) * 2.83
    ' Row height: cm to points
    RowHeightPoints = RowHeightCm * 28.35  ' 1 cm = 28.35 points

    ' Clear the area
    ws.Range(ws.Cells(StartRow, 1), ws.Cells(StartRow + 23, 17)).Clear

    ' === LEFT PAGE (Monday, Tuesday, Wednesday) ===
    ' Month numbers in 3 columns x 4 rows grid (top left corner, moved down 2 rows)
    ' Layout: 1  2  3
    '         4  5  6
    '         7  8  9
    '         10 11 12
    For i = 1 To 12
        Dim Row As Integer
        Dim Col As Integer
        Row = ((i - 1) \ 3)  ' Row: 0, 0, 0, 1, 1, 1, 2, 2, 2, 3, 3, 3
        Col = ((i - 1) Mod 3)  ' Column: 0, 1, 2, 0, 1, 2, 0, 1, 2, 0, 1, 2
        ws.Cells(StartRow + 3 + Row, 1 + Col).Value = i
        ws.Cells(StartRow + 3 + Row, 1 + Col).Font.Size = 14
        ws.Cells(StartRow + 3 + Row, 1 + Col).HorizontalAlignment = xlCenter
        ws.Cells(StartRow + 3 + Row, 1 + Col).VerticalAlignment = xlCenter
    Next i

    ' Days for week 1 (Mon, Tue, Wed)
    ColOffset = 4  ' Start after month grid (columns 1-3)
    For i = 0 To 2  ' Monday to Wednesday
        CurrentDate = StartDate + i
        Call CreateDayColumn(ws, CurrentDate, StartRow, ColOffset + (i * 2), TimeSlots)
    Next i

    ' === RIGHT PAGE (Thursday, Friday, Saturday, Sunday) ===
    ColOffset = 10  ' Continue after Wednesday (columns 4-9)
    For i = 3 To 6  ' Thursday to Sunday
        CurrentDate = StartDate + i
        Call CreateDayColumn(ws, CurrentDate, StartRow, ColOffset + ((i - 3) * 2), TimeSlots)
    Next i

    ' === WEEK 2 (7 days later) ===
    ' Days for week 2 (Mon, Tue, Wed)
    ColOffset = 4  ' Start after month grid (columns 1-3)
    For i = 0 To 2  ' Monday to Wednesday
        CurrentDate = StartDate + 7 + i
        Call CreateDayColumn(ws, CurrentDate, StartRow + 10, ColOffset + (i * 2), TimeSlots)
    Next i

    ' Days for week 2 (Thu, Fri, Sat, Sun)
    ColOffset = 10  ' Continue after Wednesday
    For i = 3 To 6  ' Thursday to Sunday
        CurrentDate = StartDate + 7 + i
        Call CreateDayColumn(ws, CurrentDate, StartRow + 10, ColOffset + ((i - 3) * 2), TimeSlots)
    Next i

    ' Add "MĚSÍC:" label at top left
    ws.Range(ws.Cells(StartRow + 1, 1), ws.Cells(StartRow + 1, 3)).Merge
    ws.Cells(StartRow + 1, 1).Value = "MĚSÍC:"
    ws.Cells(StartRow + 1, 1).Font.Bold = True
    ws.Cells(StartRow + 1, 1).Font.Underline = xlUnderlineStyleSingle
    ws.Cells(StartRow + 1, 1).HorizontalAlignment = xlLeft
    ws.Cells(StartRow + 1, 1).VerticalAlignment = xlCenter

    ' Add "To Do:" section - positioned at week 2 start
    ws.Cells(StartRow + 11, 1).Value = "TO DO:"
    ws.Cells(StartRow + 11, 1).Font.Bold = True
    ws.Cells(StartRow + 11, 1).Font.Underline = xlUnderlineStyleSingle
    ws.Cells(StartRow + 11, 1).HorizontalAlignment = xlLeft
    ws.Cells(StartRow + 11, 1).VerticalAlignment = xlCenter

    ' Add "POZNÁMKY:" section (3 rows down from TODO end at row 15, so row 19)
    ws.Cells(StartRow + 19, 1).Value = "POZNÁMKY:"
    ws.Cells(StartRow + 19, 1).Font.Bold = True
    ws.Cells(StartRow + 19, 1).Font.Underline = xlUnderlineStyleSingle
    ws.Cells(StartRow + 19, 1).HorizontalAlignment = xlLeft
    ws.Cells(StartRow + 19, 1).VerticalAlignment = xlCenter

    ' Add borders and formatting
    Call FormatSpread(ws, StartRow)

    ' Set column widths based on parameters
    ' UnitWidthCm is the width of A+B+C (or D+E, F+G, etc.)
    ' Month grid: 3 columns share this width
    ws.Columns(1).ColumnWidth = ColWidthMonth
    ws.Columns(2).ColumnWidth = ColWidthMonth
    ws.Columns(3).ColumnWidth = ColWidthMonth

    ' Day columns: 2 columns share the unit width
    For i = 4 To 17
        ws.Columns(i).ColumnWidth = ColWidthDay
    Next i

    ' Set row heights based on parameter (in cm, converted to points)
    For i = StartRow To StartRow + 23
        ws.Rows(i).RowHeight = RowHeightPoints
    Next i

    ' Hide the gap rows between spreads (rows 24-25 relative to StartRow)
    ws.Rows(StartRow + 24).RowHeight = 0.1
    ws.Rows(StartRow + 25).RowHeight = 0.1
End Sub

' Subroutine to create a single day column
Sub CreateDayColumn(ws As Worksheet, CurrentDate As Date, StartRow As Long, StartCol As Integer, TimeSlots() As String)
    Dim DayNum As Integer
    Dim MonthNum As Integer
    Dim DayOfWeek As Integer
    Dim i As Integer

    DayNum = Day(CurrentDate)
    MonthNum = Month(CurrentDate)
    DayOfWeek = Weekday(CurrentDate, vbMonday)  ' 1=Monday, 7=Sunday

    ' Day number and name header - merge cells across 2 columns
    ws.Range(ws.Cells(StartRow, StartCol), ws.Cells(StartRow, StartCol + 1)).Merge
    ws.Cells(StartRow, StartCol).Value = DayNum & " " & GetDayName(DayOfWeek)
    ws.Cells(StartRow, StartCol).Font.Bold = True
    ws.Cells(StartRow, StartCol).Font.Size = 10
    ws.Cells(StartRow, StartCol).HorizontalAlignment = xlCenter
    ws.Cells(StartRow, StartCol).VerticalAlignment = xlCenter

    ' Time slots (no extra rows between times)
    For i = 0 To UBound(TimeSlots)
        ' Merge time cell across both columns and set value
        ws.Range(ws.Cells(StartRow + 1 + i, StartCol), ws.Cells(StartRow + 1 + i, StartCol + 1)).Merge
        ' Format as text to preserve leading zeros
        ws.Cells(StartRow + 1 + i, StartCol).NumberFormat = "@"
        ws.Cells(StartRow + 1 + i, StartCol).Value = TimeSlots(i)
        ws.Cells(StartRow + 1 + i, StartCol).Font.Size = 12
        ws.Cells(StartRow + 1 + i, StartCol).HorizontalAlignment = xlLeft
        ws.Cells(StartRow + 1 + i, StartCol).VerticalAlignment = xlCenter
    Next i
End Sub

' Subroutine to format the spread with borders
Sub FormatSpread(ws As Worksheet, StartRow As Long)
    Dim BorderRange As Range
    Dim i As Integer
    Dim j As Integer

    ' Set white background for entire spread
    Set BorderRange = ws.Range(ws.Cells(StartRow, 1), ws.Cells(StartRow + 23, 17))
    BorderRange.Interior.Color = RGB(255, 255, 255)

    ' Clear all existing borders first
    BorderRange.Borders.LineStyle = xlNone

    ' ===== WEEK 1 FORMATTING =====
    ' Format each day individually with proper borders
    ' Day 1 (columns 4-5): Thick LEFT, TOP, BOTTOM, Thin RIGHT
    With ws.Range(ws.Cells(StartRow + 1, 4), ws.Cells(StartRow + 8, 5))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlMedium
        .Borders(xlEdgeLeft).ColorIndex = 0
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Weight = xlThin
        .Borders(xlEdgeRight).ColorIndex = 0
        .Borders(xlInsideVertical).LineStyle = xlNone
    End With

    ' Days 2-6 (columns 6-15): Thin LEFT, Thick TOP/BOTTOM, Thin RIGHT
    For j = 6 To 14 Step 2
        With ws.Range(ws.Cells(StartRow + 1, j), ws.Cells(StartRow + 8, j + 1))
            .Borders(xlEdgeLeft).LineStyle = xlContinuous
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeLeft).ColorIndex = 0
            .Borders(xlEdgeTop).LineStyle = xlContinuous
            .Borders(xlEdgeTop).Weight = xlMedium
            .Borders(xlEdgeTop).ColorIndex = 0
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlMedium
            .Borders(xlEdgeBottom).ColorIndex = 0
            .Borders(xlEdgeRight).LineStyle = xlContinuous
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlEdgeRight).ColorIndex = 0
            .Borders(xlInsideVertical).LineStyle = xlNone
        End With
    Next j

    ' Day 7 (columns 16-17): Thin LEFT, Thick TOP/BOTTOM, NO RIGHT
    With ws.Range(ws.Cells(StartRow + 1, 16), ws.Cells(StartRow + 8, 17))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThin
        .Borders(xlEdgeLeft).ColorIndex = 0
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeRight).LineStyle = xlNone
        .Borders(xlInsideVertical).LineStyle = xlNone
    End With

    ' Add dotted horizontal lines between rows in week 1
    For i = StartRow + 2 To StartRow + 8
        With ws.Range(ws.Cells(i, 4), ws.Cells(i, 17)).Borders(xlEdgeTop)
            .LineStyle = xlDot
            .ColorIndex = 0
            .TintAndShade = 0
            .Weight = xlThin
        End With
    Next i

    ' ===== WEEK 2 FORMATTING =====
    ' Format each day individually with proper borders
    ' Day 1 (columns 4-5): Thick LEFT, TOP, BOTTOM, Thin RIGHT
    With ws.Range(ws.Cells(StartRow + 11, 4), ws.Cells(StartRow + 18, 5))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlMedium
        .Borders(xlEdgeLeft).ColorIndex = 0
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Weight = xlThin
        .Borders(xlEdgeRight).ColorIndex = 0
        .Borders(xlInsideVertical).LineStyle = xlNone
    End With

    ' Days 2-6 (columns 6-15): Thin LEFT, Thick TOP/BOTTOM, Thin RIGHT
    For j = 6 To 14 Step 2
        With ws.Range(ws.Cells(StartRow + 11, j), ws.Cells(StartRow + 18, j + 1))
            .Borders(xlEdgeLeft).LineStyle = xlContinuous
            .Borders(xlEdgeLeft).Weight = xlThin
            .Borders(xlEdgeLeft).ColorIndex = 0
            .Borders(xlEdgeTop).LineStyle = xlContinuous
            .Borders(xlEdgeTop).Weight = xlMedium
            .Borders(xlEdgeTop).ColorIndex = 0
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .Borders(xlEdgeBottom).Weight = xlMedium
            .Borders(xlEdgeBottom).ColorIndex = 0
            .Borders(xlEdgeRight).LineStyle = xlContinuous
            .Borders(xlEdgeRight).Weight = xlThin
            .Borders(xlEdgeRight).ColorIndex = 0
            .Borders(xlInsideVertical).LineStyle = xlNone
        End With
    Next j

    ' Day 7 (columns 16-17): Thin LEFT, Thick TOP/BOTTOM, NO RIGHT
    With ws.Range(ws.Cells(StartRow + 11, 16), ws.Cells(StartRow + 18, 17))
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThin
        .Borders(xlEdgeLeft).ColorIndex = 0
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeRight).LineStyle = xlNone
        .Borders(xlInsideVertical).LineStyle = xlNone
    End With

    ' Add dotted horizontal lines between rows in week 2
    For i = StartRow + 12 To StartRow + 18
        With ws.Range(ws.Cells(i, 4), ws.Cells(i, 17)).Borders(xlEdgeTop)
            .LineStyle = xlDot
            .ColorIndex = 0
            .TintAndShade = 0
            .Weight = xlThin
        End With
    Next i

    ' ===== MONTH GRID FORMATTING =====
    ' NO borders around or inside month grid, just thick lines above and below

    ' Thick line 2 cells ABOVE month grid (top of row 1, month grid is at row 3)
    With ws.Range(ws.Cells(StartRow + 1, 1), ws.Cells(StartRow + 1, 3)).Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .Weight = xlMedium
    End With

    ' Thick line 2 cells BELOW month grid (bottom of row 8, month grid ends at row 6)
    With ws.Range(ws.Cells(StartRow + 8, 1), ws.Cells(StartRow + 8, 3)).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
    End With

    ' ===== TO DO SECTION (rows 11-15) =====
    ' Merge and format TO DO title row (row 11)
    ws.Range(ws.Cells(StartRow + 11, 1), ws.Cells(StartRow + 11, 3)).Merge
    With ws.Range(ws.Cells(StartRow + 11, 1), ws.Cells(StartRow + 11, 3))
        ' Top thick border
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeTop).Weight = xlMedium
        ' Bottom dotted border
        .Borders(xlEdgeBottom).LineStyle = xlDot
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeBottom).TintAndShade = 0
        .Borders(xlEdgeBottom).Weight = xlThin
        ' Right thick border
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).ColorIndex = 0
        .Borders(xlEdgeRight).Weight = xlMedium
    End With

    ' Merge and format TO DO content rows (rows 12-14)
    For i = StartRow + 12 To StartRow + 14
        ws.Range(ws.Cells(i, 1), ws.Cells(i, 3)).Merge
        With ws.Range(ws.Cells(i, 1), ws.Cells(i, 3))
            ' Dotted bottom border
            .Borders(xlEdgeBottom).LineStyle = xlDot
            .Borders(xlEdgeBottom).ColorIndex = 0
            .Borders(xlEdgeBottom).TintAndShade = 0
            .Borders(xlEdgeBottom).Weight = xlThin
            ' Right thick border
            .Borders(xlEdgeRight).LineStyle = xlContinuous
            .Borders(xlEdgeRight).ColorIndex = 0
            .Borders(xlEdgeRight).Weight = xlMedium
        End With
    Next i

    ' Merge and format last TO DO row (row 15) - dotted borders only
    ws.Range(ws.Cells(StartRow + 15, 1), ws.Cells(StartRow + 15, 3)).Merge
    With ws.Range(ws.Cells(StartRow + 15, 1), ws.Cells(StartRow + 15, 3))
        ' Dotted top border
        .Borders(xlEdgeTop).LineStyle = xlDot
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeTop).TintAndShade = 0
        .Borders(xlEdgeTop).Weight = xlThin
        ' Dotted bottom border
        .Borders(xlEdgeBottom).LineStyle = xlDot
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeBottom).TintAndShade = 0
        .Borders(xlEdgeBottom).Weight = xlThin
        ' Right thick border
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).ColorIndex = 0
        .Borders(xlEdgeRight).Weight = xlMedium
    End With

    ' ===== GAP ROWS (16-18) between TODO and POZNÁMKY =====
    ' Row 16: dotted top/bottom, thick right
    With ws.Range(ws.Cells(StartRow + 16, 1), ws.Cells(StartRow + 16, 3))
        .Borders(xlEdgeTop).LineStyle = xlDot
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeTop).TintAndShade = 0
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeBottom).LineStyle = xlDot
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeBottom).TintAndShade = 0
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).ColorIndex = 0
        .Borders(xlEdgeRight).Weight = xlMedium
    End With

    ' Row 17: merged, dotted top/bottom, thick right
    ws.Range(ws.Cells(StartRow + 17, 1), ws.Cells(StartRow + 17, 3)).Merge
    With ws.Range(ws.Cells(StartRow + 17, 1), ws.Cells(StartRow + 17, 3))
        .Borders(xlEdgeTop).LineStyle = xlDot
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeTop).TintAndShade = 0
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeBottom).LineStyle = xlDot
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeBottom).TintAndShade = 0
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).ColorIndex = 0
        .Borders(xlEdgeRight).Weight = xlMedium
    End With

    ' Row 18: merged, no left/top borders, dotted bottom, thick right
    ws.Range(ws.Cells(StartRow + 18, 1), ws.Cells(StartRow + 18, 3)).Merge
    With ws.Range(ws.Cells(StartRow + 18, 1), ws.Cells(StartRow + 18, 3))
        .Borders(xlDiagonalDown).LineStyle = xlNone
        .Borders(xlDiagonalUp).LineStyle = xlNone
        .Borders(xlEdgeLeft).LineStyle = xlNone
        .Borders(xlEdgeTop).LineStyle = xlNone
        .Borders(xlEdgeBottom).LineStyle = xlDot
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeBottom).TintAndShade = 0
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).ColorIndex = 0
        .Borders(xlEdgeRight).Weight = xlMedium
        .Borders(xlInsideVertical).LineStyle = xlNone
        .Borders(xlInsideHorizontal).LineStyle = xlNone
    End With

    ' ===== POZNÁMKY SECTION (rows 19-23) =====
    ' Merge POZNÁMKY row across full width
    ws.Range(ws.Cells(StartRow + 19, 1), ws.Cells(StartRow + 19, 17)).Merge

    ' Add thick top border and dotted bottom border for POZNÁMKY title row
    With ws.Range(ws.Cells(StartRow + 19, 1), ws.Cells(StartRow + 19, 17))
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).ColorIndex = 0
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeBottom).LineStyle = xlDot
        .Borders(xlEdgeBottom).ColorIndex = 0
        .Borders(xlEdgeBottom).TintAndShade = 0
        .Borders(xlEdgeBottom).Weight = xlThin
    End With

    ' Add dotted lines for POZNÁMKY section spanning full width (rows 20-23, 4 lines)
    For i = StartRow + 20 To StartRow + 23
        With ws.Range(ws.Cells(i, 1), ws.Cells(i, 17)).Borders(xlEdgeBottom)
            .LineStyle = xlDot
            .ColorIndex = 0
            .TintAndShade = 0
            .Weight = xlThin
        End With
    Next i
End Sub

' Subroutine to set up page format for A5 printing
Sub SetupPageFormat(ws As Worksheet, MarginCm As Double, HeaderFooterCm As Double)
    Dim i As Long

    With ws.PageSetup
        .PaperSize = xlPaperA5  ' A5 paper size
        .Orientation = xlPortrait  ' Portrait orientation
        .Zoom = 100  ' Use 100% zoom instead of fit-to-page scaling
        .LeftMargin = Application.CentimetersToPoints(MarginCm)
        .RightMargin = Application.CentimetersToPoints(MarginCm)
        .TopMargin = Application.CentimetersToPoints(MarginCm)
        .BottomMargin = Application.CentimetersToPoints(MarginCm)
        .HeaderMargin = Application.CentimetersToPoints(HeaderFooterCm)
        .FooterMargin = Application.CentimetersToPoints(HeaderFooterCm)
        .PrintGridlines = False
        .CenterHorizontally = True
        .CenterVertically = True
        .PrintArea = ""  ' Will set print area for each spread
    End With

    ' Set page breaks to create proper A5 portrait pages
    ' Column J starts the second page (columns J-Q)
    ws.Columns(10).PageBreak = xlPageBreakManual

    ' Add vertical page breaks after each 24-row spread (+ 2 row gap = 26 rows total)
    For i = 1 To 25
        ws.Rows((i * 26) + 1).PageBreak = xlPageBreakManual
    Next i
End Sub

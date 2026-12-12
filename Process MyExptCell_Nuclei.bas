Attribute VB_Name = "Module11"
Sub EXPLANATIOM()
'This module held to get puncta cout per cell
'This file has the individual macros needed
'To get results, only run the calls
End Sub
'Run the Calls only
    'CALL #1
Sub GroupedMacro1()

    Call processingcells
    
    Call SelectColumn
    
    Call CombineColumnsDC
    
    Call ApplyUniqueToColumnG
    
    Call Macro1
    
    Call CopyRangeToColumnK
    
    Call CopyTransposeAndPaste
    
    Call ApplyFilterIfL5HasValue
    
    Call Macro2

    Call CopyFormulaToEveryColumnAfterL
    
End Sub
    'CALL#2
Sub GroupedMacro2()
    Call CopyColumnsIfFifthRowHasValue
    
    Call RemoveRowsInCombinedWells14
    
    Call RemoveRowsInCombinedWells23
    
    Call ProcessCombinedWells

    Call ArrangeColumnsByRow1InNewSheet
    
    Call InsertRowAboveRow1
    
    Call GroupedMacro3

End Sub

    'add a row ontop, make sure the data start in column 1 to put the results and then run this
    'allows to account for cells with no puncta in intensity and size analysis
Sub GroupedMacro3()
    Call CountZerosInColumns
    
    
    Dim wsSource As Worksheet
    Dim wsDestination As Worksheet
    Dim lastColumn As Long

    ' Set the source and destination sheets
    Set wsSource = ThisWorkbook.Sheets("Final Combined Wells")
    On Error Resume Next
    Set wsDestination = ThisWorkbook.Sheets("Account for Cell with no Puncta")
    On Error GoTo 0
    
    ' If the destination sheet doesn't exist, create it
    If wsDestination Is Nothing Then
        Set wsDestination = ThisWorkbook.Sheets.Add
        wsDestination.Name = "Account for Cell with no Puncta"
    End If

    ' Find the last column with data in the "Final Combined Wells" sheet
    lastColumn = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column

    ' Copy the first two rows from the source sheet
    wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(2, lastColumn)).Copy

    ' Paste values (not formulas) into the destination sheet
    wsDestination.Range("A1").PasteSpecial Paste:=xlPasteValues

    ' Optional: Clear the clipboard
    Application.CutCopyMode = False

    
    Call FillZerosInColumns
End Sub
Sub InsertRowAboveRow1()

    Dim ws As Worksheet
    
    ' Set the worksheet to "Final Combined Wells"
    Set ws = ThisWorkbook.Sheets("Final Combined Wells")
    
    ' Insert a new row above row 1
    ws.Rows(1).Insert Shift:=xlDown

End Sub

    
Sub FillZerosInColumns()
    Dim col As Integer
    Dim rowCount As Long
    Dim fillCount As Long
    Dim row As Long

    ' Start from column 1 (A) and loop through columns
    col = 1
    Do While Cells(1, col).Value <> "" ' Check if row 1 in the column is empty
        ' Get the number of rows to fill based on the value in row 1 of the column
        fillCount = Cells(1, col).Value
        
        ' Ensure we don't go beyond row 5
        If fillCount >= 1 Then
            For row = 5 To (4 + fillCount)
                Cells(row, col).Value = 0
            Next row
        End If
        
        ' Move to the next column
        col = col + 1
    Loop
End Sub
    

Sub CountZerosInColumns()
    Dim rng As Range
    Dim cell As Range
    Dim zeroCount As Long
    Dim lastRow As Long
    Dim columnToCheck As Range
    Dim col As Integer

    ' Start from column 1 (A) and loop through columns
    col = 1
    Do While Cells(2, col).Value <> "" ' Check if the second row (or any row) in the column is empty
        ' Get the last row with data in the current column
        lastRow = Cells(Rows.Count, col).End(xlUp).row
        
        ' Set the range to check for this column
        Set columnToCheck = Range(Cells(2, col), Cells(lastRow, col))
        
        ' Initialize the counter for zeros
        zeroCount = 0
        
        ' Loop through each cell in the column and count zeros
        For Each cell In columnToCheck
            If cell.Value = 0 Then
                zeroCount = zeroCount + 1
            End If
        Next cell

        ' Place the result in the first row of the column (e.g., in row 1)
        Cells(1, col).Value = zeroCount
        
        ' Move to the next column
        col = col + 1
    Loop
End Sub




Sub CopyColumnsIfFifthRowHasValue()
    Dim ws As Worksheet
    Dim destWs As Worksheet
    Dim colOffset As Long
    Dim lastColumn As Long
    Dim lastRow As Long
    Dim destCol As Long
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set ws = ActiveSheet
    
    ' Check if the "Combined Wells" sheet exists, if not, create it
    On Error Resume Next
    Set destWs = ThisWorkbook.Sheets("Combined Wells")
    On Error GoTo 0
    
    ' If the sheet doesn't exist, create it
    If destWs Is Nothing Then
        Set destWs = ThisWorkbook.Sheets.Add
        destWs.Name = "Combined Wells"
    End If
    
    ' Initialize column offset (starting from column L, which is the 12th column)
    colOffset = 12  ' Column L is the 12th column
    destCol = 1  ' Start placing the copied data into column A of the destination sheet
    
    ' Find the last column in row 5 that has data
    lastColumn = ws.Cells(5, ws.Columns.Count).End(xlToLeft).Column
    
    ' Loop through all columns starting from L (column 12)
    Do While colOffset <= lastColumn
        ' Check if the cell in row 5 of the current column has a value
        If ws.Cells(5, colOffset).Value <> "" Then
            ' Find the last row with data in the current column
            lastRow = ws.Cells(ws.Rows.Count, colOffset).End(xlUp).row
            
            ' Copy the entire column from row 1 to the last row with data in that column
            ws.Range(ws.Cells(1, colOffset), ws.Cells(lastRow, colOffset)).Copy
            
            ' Paste the values only (as numbers) into the "Combined Wells" sheet starting in the appropriate column
            destWs.Cells(1, destCol).PasteSpecial Paste:=xlPasteValues
            
            ' Move the destination column to the next one (A -> B -> C -> etc.)
            destCol = destCol + 1
            
            ' Clear the clipboard to avoid the "marching ants" effect
            Application.CutCopyMode = False
        End If
        
        ' Move to the next column in the source sheet
        colOffset = colOffset + 1
    Loop
End Sub

Sub RemoveRowsInCombinedWells14()
    Dim ws As Worksheet
    
    ' Set the "Combined Wells" worksheet
    Set ws = ThisWorkbook.Sheets("Combined Wells")
    
    ' Delete rows 1 to 4
    ws.Rows("1:4").Delete

End Sub
Sub RemoveRowsInCombinedWells23()
    Dim ws As Worksheet
    
    ' Set the "Combined Wells" worksheet
    Set ws = ThisWorkbook.Sheets("Combined Wells")
    
    ' Delete rows 2 to 3
    ws.Rows("2:3").Delete

End Sub
Sub ProcessCombinedWells()

    Dim combinedWellsSheet As Worksheet
    Dim combinedWells2Sheet As Worksheet
    Dim lastColumn As Long
    Dim lastRow As Long
    Dim col As Long
    Dim headerValue As String
    Dim prefix As String
    Dim nextColumn As Long
    Dim uniquePrefixes As Collection
    Dim pasteColumn As Long
    Dim nextRow As Long
    Dim dataRange As Range

    Set uniquePrefixes = New Collection

    ' Reference the "Combined Wells" sheet
    Set combinedWellsSheet = ThisWorkbook.Sheets("Combined Wells")

    ' Check if "Combined Wells 2" sheet exists, if not create it
    On Error Resume Next
    Set combinedWells2Sheet = ThisWorkbook.Sheets("Combined Wells 2")
    On Error GoTo 0

    If combinedWells2Sheet Is Nothing Then
        Set combinedWells2Sheet = ThisWorkbook.Sheets.Add
        combinedWells2Sheet.Name = "Combined Wells 2"
    End If

    ' Clear previous content
    combinedWells2Sheet.Cells.Clear

    ' Find last column in row 1
    lastColumn = combinedWellsSheet.Cells(1, combinedWellsSheet.Columns.Count).End(xlToLeft).Column

    nextColumn = 1

    ' Loop through columns
    For col = 1 To lastColumn

        headerValue = combinedWellsSheet.Cells(1, col).Value

        ' Get prefix (before first space)
        If InStr(headerValue, " ") > 0 Then
            prefix = Left(headerValue, InStr(headerValue, " ") - 1)
        Else
            prefix = headerValue
        End If

        ' Try to add prefix to collection
        On Error Resume Next
        uniquePrefixes.Add nextColumn, prefix
        If Err.Number = 0 Then
            ' New prefix
            combinedWells2Sheet.Cells(1, nextColumn).Value = prefix
            pasteColumn = nextColumn
            nextColumn = nextColumn + 1
        Else
            ' Prefix already exists
            pasteColumn = uniquePrefixes(prefix)
            Err.Clear
        End If
        On Error GoTo 0

        ' Find last row in source column
        lastRow = combinedWellsSheet.Cells(combinedWellsSheet.Rows.Count, col).End(xlUp).row

        If lastRow >= 2 Then
            Set dataRange = combinedWellsSheet.Range( _
                combinedWellsSheet.Cells(2, col), _
                combinedWellsSheet.Cells(lastRow, col))

            ' Find next available row in target column
            nextRow = combinedWells2Sheet.Cells(combinedWells2Sheet.Rows.Count, pasteColumn).End(xlUp).row + 1

            ' Paste values
            combinedWells2Sheet.Cells(nextRow, pasteColumn).Resize(dataRange.Rows.Count, 1).Value = dataRange.Value
        End If

    Next col

End Sub


Sub ArrangeColumnsByRow1InNewSheet()
    Dim ws As Worksheet
    Dim newWs As Worksheet
    Dim lastColumn As Long
    Dim i As Long, j As Long
    Dim tempHeader As String
    Dim columnIndex As Long
    Dim columnHeaders() As String
    
    ' Set the active sheet to ws
    Set ws = ActiveSheet
    
    ' Find the last column with data in row 1 (header row)
    lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    
    ' Create a new sheet called "Final Combined Wells"
    On Error Resume Next
    Set newWs = ThisWorkbook.Sheets("Final Combined Wells")
    On Error GoTo 0
    If newWs Is Nothing Then
        Set newWs = ThisWorkbook.Sheets.Add
        newWs.Name = "Final Combined Wells"
    Else
        newWs.Cells.Clear ' Clear existing content if the sheet already exists
    End If
    
    ' Initialize an array to store the column header values from row 1
    ReDim columnHeaders(1 To lastColumn)
    
    ' Store the header values in the array
    For i = 1 To lastColumn
        columnHeaders(i) = ws.Cells(1, i).Value
    Next i
    
    ' Sort the column headers alphabetically using a simple bubble sort
    For i = 1 To lastColumn - 1
        For j = i + 1 To lastColumn
            If columnHeaders(i) > columnHeaders(j) Then
                ' Swap the headers
                tempHeader = columnHeaders(i)
                columnHeaders(i) = columnHeaders(j)
                columnHeaders(j) = tempHeader
            End If
        Next j
    Next i
    
    ' Copy the headers to the new sheet
    For i = 1 To lastColumn
        newWs.Cells(1, i).Value = columnHeaders(i)
    Next i
    
    ' Rearrange the columns based on the sorted header values
    For i = 1 To lastColumn
        ' Find the index of the column with the matching header value
        For j = 1 To lastColumn
            If ws.Cells(1, j).Value = columnHeaders(i) Then
                columnIndex = j
                Exit For
            End If
        Next j
        
        ' Copy the entire column from ws to newWs
        ws.Columns(columnIndex).Copy
        newWs.Columns(i).PasteSpecial Paste:=xlPasteValues
    Next i
    
    ' Turn off Cut/Copy Mode
    Application.CutCopyMode = False
End Sub

Sub Macro1()
'
' Macro1 Macro
'

'
    Range("I1").Select
    ActiveCell.Formula2R1C1 = "=UNIQUE(R1C7:R60000C7)"
    Range("I2").Select
End Sub

Sub Macro2()
'
' Macro2 Macro
'

'
    Range("L8").Select
    Application.CutCopyMode = False
    ActiveCell.Formula2R1C1 = "=FILTER(R2C6:R10000C6, R2C7:R10000C7=R[-3]C)"
    Range("L9").Select
End Sub


'copies over raw data to edit it
Sub processingcells()
    Dim ws As Worksheet
    ' Set reference to the active sheet
    Set ws = ActiveSheet
    ' Copy the active sheet to a new tab
    ws.Copy After:=Sheets(Sheets.Count)
End Sub
'filters and keep the neede column
Sub SelectColumn()
Dim col As Range
    Dim i As Long
    
    ' Loop through all columns from the last to the first
    For i = Columns.Count To 1 Step -1
        ' Check if the column is not A, B, I, V, or AU
        If Cells(1, i).Column <> 1 And Cells(1, i).Column <> 2 And Cells(1, i).Column <> 9 _
        And Cells(1, i).Column <> 22 And Cells(1, i).Column <> 20 And Cells(1, i).Column <> 48 And Cells(1, i).Column <> 50 And Cells(1, i).Column <> 47 And Cells(1, i).Column <> 20 Then
            Columns(i).Delete
        End If
    Next i
End Sub
'combines well and replica
Sub CombineColumnsDC()
    Dim lastRow As Long
    Dim i As Long

    ' Find the last row with data in Column C or D
    lastRow = Cells(Rows.Count, "C").End(xlUp).row
    
    ' Loop through each row and combine Column C and Column D
    For i = 1 To lastRow
        ' Combine values from Column C and Column D, and place the result in Column G
        Cells(i, "G").Value = Cells(i, "D").Value & " " & Cells(i, "C").Value  ' With a space
    Next i
    
    
    ' Place "Well_Replica" in cell G1
    Range("G1").Value = "Well_Replica"
 
End Sub
'finds unique well condition
Sub ApplyUniqueToColumnG()
    Dim lastRow As Long
    Dim rng As Range
    Dim outputRange As Range

    ' Find the last row in Column G
    lastRow = Cells(Rows.Count, "G").End(xlUp).row
    
    ' Define the range to apply the UNIQUE function to (Column G)
    Set rng = Range("G1:G" & lastRow)
    
    ' Set the output range where UNIQUE values will be placed (Column I)
    Set outputRange = Range("I1")
    
    ' Apply the UNIQUE function to Column G and output to Column I
    outputRange.formula = "=UNIQUE(" & rng.Address & ")"
End Sub
'preps the unique cells to run filter
Sub CopyRangeToColumnK()
    ' Copy the range I2:I13
    Range("I2:I300").Copy
    
    ' Paste it into Column K starting from K2
    Range("K2").PasteSpecial Paste:=xlPasteValues
End Sub
'preps to run filter
Sub CopyTransposeAndPaste()
    Dim lastRow As Long
    Dim i As Long
    Dim pasteRow As Long
    Dim pasteCol As Long
    
    ' Find the last row with data in Column K
    lastRow = Cells(Rows.Count, "K").End(xlUp).row
    
    ' Start pasting in cell L5
    pasteRow = 5
    pasteCol = 12 ' Column L (12th column)
    
    ' Loop through each cell in Column K
    For i = 1 To lastRow
        ' Copy the value from Column K
        If Not IsEmpty(Cells(i, "K").Value) Then
            ' Paste the value transposed (one by one) in Column L, 3 spaces apart
            Cells(pasteRow, pasteCol).Value = Cells(i, "K").Value
            ' Move 3 columns to the right (next paste position)
            pasteCol = pasteCol + 1
        End If
    Next i
End Sub
'this applies teh filter
Sub ApplyFilterIfL5HasValue()
    Dim ws As Worksheet
    Dim filterFormula As String
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set ws = ActiveSheet
    
    ' Check if L5 has a value
    If ws.Range("L5").Value <> "" Then
        ' Define the FILTER formula using L5 as the condition
        filterFormula = "=FILTER($F$2:$F$10000, $G$2:$G$10000=" & ws.Range("L5").Address(False, False) & ")"
        
        ' Place the formula in cell L8
        ws.Range("L8").formula = filterFormula
    Else
        ' Optionally, clear L8 if L5 is empty
        ws.Range("L8").ClearContents
    End If
End Sub
'this copies filter to all wel conditons
Sub CopyFormulaToEveryColumnAfterL()
    Dim ws As Worksheet
    Dim colOffset As Long
    Dim lastColumn As Long
    Dim outputCell As Range
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set ws = ActiveSheet
    
    ' Initialize column offset (starting from column M, which is the 13th column)
    colOffset = 13  ' Column M is the 13th column
    
    ' Set the last column to stop at (this can be adjusted based on your needs)
    lastColumn = ws.Cells(5, ws.Columns.Count).End(xlToLeft).Column  ' Last column with data in row 5
    
    ' Loop through each column after L (i.e., starting from column M) until the last column
    Do While colOffset <= lastColumn
        ' Check if the cell in row 5 of the current column has a value
        If ws.Cells(5, colOffset).Value <> "" Then
            ' Set the output cell to the corresponding cell in row 8
            Set outputCell = ws.Cells(8, colOffset)
            
            ' Copy the formula from L8 to the output cell
            ws.Range("L8").Copy Destination:=outputCell
        End If
        
        ' Move to the next column
        colOffset = colOffset + 1
    Loop
End Sub


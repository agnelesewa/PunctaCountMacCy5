Attribute VB_Name = "RawToReplicaInTab11"
Sub EXPLANATION()
'to complete the anlysis you just have to run the Calls and foollow the instructions in the "Call". These are found at the top of each section.
'there are manual steps between the call, those should not be skiped
'after openning the macro file in developer, save the excel file as an excel with embeded macro
'Call #1 takes some time to finish. Let it run the course.
 End Sub
    'Call #1
    'After running this you will has a full list of the well and conditions.
    'Prep to be able to run filter to seperate info by condition
Sub CombineMacro1()
    ' This copies the raw data into a secod tab for editing
    Call processingcells
    
    'This selects the columns with the information neded for analysis and delets the rest
    Call SelectColumn_puncta
    
    'This combines the well and the replica into a cell
    Call CombineColumnsDC_puncta
    
    'This selects unique well conditions
    Call ApplyUniqueToColumnI
    
    Call Macro1
    
    ' Copies the well/replica in form of numbers only
    Call CopyRangeToColumnM
    
    ' Seperates the well/replica so filter can be run
    Call CopyTransposeAndPaste_puncta
    
    'Apply Filter
    Call ApplyFilterIfP5HasValue
    
    Call Macro3
    
    'This seperate each replica condition into individual tabs to be processed

    'aplies filter to all well
    Call CopyRangeToEveryFourthColumn
    
    ' Copies the well/replica into their own tabs
    Call Copy4ColumnsIntoNewTabsAndNameTab
    
    ' Add more macros as needed
End Sub

    'Call #2
    'This does  calculations based on the filter based on individual cells in that well
    'run for everywell and name tabs (Well-Replica)
Sub CombineMacro2()
    
    Call RunMultipleMacrosGroup4
    
    Call RunMultipleMacrosGroup5
    
    Call RunMultipleMacrosGroup6
    
    Call RemovedUnassignedPuncta
     
End Sub
    'CALL#3
    'this combines the tabs and seperates them by area and intensity
    'after runing this, remove all the columns that are not from well base tabs ex: A4-3
Sub CombineMacro3()
    
    Call compileAverageIntensity
    
    Call insertTabName
    
    Call compileAreaPerCell
    
    Call InsertTabArea
    
End Sub
    
    'CALL#4
    'this combines the replicas into a well and seperates them by area and intensity
Sub CombineMacro4()
    
    Call OrganizeByWell
    
    Call ArrangeColumnsByRow1InNewSheet
    
    Call OrganizedByWellArea
    
    Call ArrangeColumnsByRow1InNewSheet2
    
End Sub
Sub PasteValuesAsNumbers_CurrentSheet()

    Dim ws As Worksheet
    Dim rng As Range
    Dim arr As Variant
    Dim i As Long, j As Long

    Set ws = ActiveSheet
    Set rng = ws.UsedRange

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Load data into array
    arr = rng.Value

    ' Convert numeric text to real numbers
    For i = 1 To UBound(arr, 1)
        For j = 1 To UBound(arr, 2)

            ' Skip formulas
            If Not rng.Cells(i, j).HasFormula Then
                If IsNumeric(arr(i, j)) And Not IsEmpty(arr(i, j)) Then
                    arr(i, j) = CDbl(arr(i, j))
                End If
            End If

        Next j
    Next i

    ' Paste back into same cells
    rng.Value = arr

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

End Sub


Sub compileAverageIntensity()
    Dim ws As Worksheet
    Dim intensitySheet As Worksheet
    Dim lastRow As Long
    Dim copyRange As Range
    Dim nextColumn As Long
    Dim tabExists As Boolean
    Dim intensityTab As Worksheet
    
    ' Check if "Intensity per cell" sheet exists
    tabExists = False
    For Each ws In ThisWorkbook.Sheets
        If ws.Name = "Intensity per cell" Then
            tabExists = True
            Set intensityTab = ws
            Exit For
        End If
    Next ws
    
    ' If the tab doesn't exist, create it
    If Not tabExists Then
        Set intensityTab = ThisWorkbook.Sheets.Add
        intensityTab.Name = "Intensity per cell"
    End If
    
    ' Start placing data in column A for the first sheet
    nextColumn = 1
    
    ' Loop through each sheet in the workbook
    For Each ws In ThisWorkbook.Sheets
        ' Skip the "Intensity per cell" sheet itself
        If ws.Name <> "Intensity per cell" Then
            ' Find the last row with data in column K
            lastRow = ws.Cells(ws.Rows.Count, "K").End(xlUp).Row
            
            ' Set the range to copy from column K
            Set copyRange = ws.Range("K1:K" & lastRow)
            
            ' Copy the data
            copyRange.Copy
            
            ' Paste the data into the next available column in the "Intensity per cell" sheet
            intensityTab.Cells(1, nextColumn).PasteSpecial Paste:=xlPasteValues
            
            ' Move to the next column for the next sheet
            nextColumn = nextColumn + 1
        End If
    Next ws
    
    ' Turn off copy mode
    Application.CutCopyMode = False
    
End Sub

Sub insertTabName()
    Dim ws As Worksheet
    Dim intensityTab As Worksheet
    Dim nextColumn As Long
    Dim tabExists As Boolean
    
    ' Check if "Intensity per cell" sheet exists
    tabExists = False
    For Each ws In ThisWorkbook.Sheets
        If ws.Name = "Intensity per cell" Then
            tabExists = True
            Set intensityTab = ws
            Exit For
        End If
    Next ws
    
    ' If the tab doesn't exist, create it
    If Not tabExists Then
        Set intensityTab = ThisWorkbook.Sheets.Add
        intensityTab.Name = "Intensity per cell"
    End If
    
    ' Insert a row at the top of the "Intensity per cell" sheet (row 1)
    intensityTab.Rows(1).Insert Shift:=xlDown
    
    ' Start placing data in column A for the first sheet
    nextColumn = 1
    
    ' Loop through each sheet in the workbook
    For Each ws In ThisWorkbook.Sheets
        ' Skip the "Intensity per cell" sheet itself
        If ws.Name <> "Intensity per cell" Then
            ' Place the sheet name in row 1 of the next available column
            intensityTab.Cells(1, nextColumn).Value = ws.Name
            ' Move to the next column for the next sheet
            nextColumn = nextColumn + 1
        End If
    Next ws
    
    ' Delete rows 2 to 6 after completing the task
    intensityTab.Rows("2:6").Delete Shift:=xlUp

End Sub


Sub OrganizeByWell()

    Dim intensitySheet As Worksheet
    Dim organizedSheet As Worksheet
    Dim lastColumn As Long
    Dim lastRow As Long
    Dim col As Long
    Dim wellPrefix As String
    Dim nextColumn As Long
    Dim prefixes As Collection
    Dim pasteColumn As Long
    Dim pasteRow As Long

    Set prefixes = New Collection

    ' Reference source sheet
    Set intensitySheet = ThisWorkbook.Sheets("Intensity per cell")

    ' Check if "Organized by well" sheet exists
    On Error Resume Next
    Set organizedSheet = ThisWorkbook.Sheets("Organized by well")
    On Error GoTo 0

    If organizedSheet Is Nothing Then
        Set organizedSheet = ThisWorkbook.Sheets.Add
        organizedSheet.Name = "Organized by well"
    End If

    ' Clear previous content
    organizedSheet.Cells.Clear

    ' Find last column in source sheet
    lastColumn = intensitySheet.Cells(1, intensitySheet.Columns.Count).End(xlToLeft).Column

    nextColumn = 1

    ' Loop through columns
    For col = 1 To lastColumn

        wellPrefix = intensitySheet.Cells(1, col).Value

        ' Extract text before "-"
        If InStr(wellPrefix, "-") > 0 Then
            wellPrefix = Left(wellPrefix, InStr(wellPrefix, "-") - 1)
        Else
            wellPrefix = ""
        End If

        If Len(wellPrefix) > 0 Then

            ' Try to add prefix to collection
            On Error Resume Next
            prefixes.Add nextColumn, wellPrefix

            If Err.Number = 0 Then
                ' New prefix
                organizedSheet.Cells(1, nextColumn).Value = wellPrefix
                pasteColumn = nextColumn
                nextColumn = nextColumn + 1
            Else
                ' Existing prefix
                pasteColumn = prefixes(wellPrefix)
                Err.Clear
            End If
            On Error GoTo 0

            ' Find last row in source column
            lastRow = intensitySheet.Cells(intensitySheet.Rows.Count, col).End(xlUp).Row

            If lastRow >= 4 Then
                ' Find next empty row in destination column
                pasteRow = organizedSheet.Cells(organizedSheet.Rows.Count, pasteColumn).End(xlUp).Row + 1

                ' Copy values only (no clipboard issues on Mac)
                organizedSheet.Cells(pasteRow, pasteColumn).Resize(lastRow - 3, 1).Value = _
                    intensitySheet.Cells(4, col).Resize(lastRow - 3, 1).Value
            End If

        End If

    Next col

End Sub


Sub compileAreaPerCell()
    Dim ws As Worksheet
    Dim areaSheet As Worksheet
    Dim lastRow As Long
    Dim copyRange As Range
    Dim nextColumn As Long
    Dim tabExists As Boolean
    
    ' Check if "Area per Cell" sheet exists
    tabExists = False
    For Each ws In ThisWorkbook.Sheets
        If ws.Name = "Area per Cell" Then
            tabExists = True
            Set areaSheet = ws
            Exit For
        End If
    Next ws
    
    ' If the tab doesn't exist, create it
    If Not tabExists Then
        Set areaSheet = ThisWorkbook.Sheets.Add
        areaSheet.Name = "Area per Cell"
    End If
    
    ' Clear previous content in "Area per Cell" sheet
    areaSheet.Cells.Clear
    
    ' Start placing data in column A for the first sheet
    nextColumn = 1
    
    ' Loop through each sheet in the workbook
    For Each ws In ThisWorkbook.Sheets
        ' Skip the "Area per Cell" sheet itself
        If ws.Name <> "Area per Cell" Then
            ' Find the last row with data in column I
            lastRow = ws.Cells(ws.Rows.Count, "I").End(xlUp).Row
            
            ' Set the range to copy from column I
            Set copyRange = ws.Range("I1:I" & lastRow)
            
            ' Copy the data
            copyRange.Copy
            
            ' Paste the data into the next available column in the "Area per Cell" sheet
            areaSheet.Cells(1, nextColumn).PasteSpecial Paste:=xlPasteValues
            
            ' Move to the next column for the next sheet
            nextColumn = nextColumn + 1
        End If
    Next ws
    
    ' Turn off copy mode
    Application.CutCopyMode = False
    
End Sub

Sub InsertTabArea()
    Dim ws As Worksheet
    Dim areaTab As Worksheet
    Dim nextColumn As Long
    Dim tabExists As Boolean
    
    ' Check if "Area per Cell" sheet exists
    tabExists = False
    For Each ws In ThisWorkbook.Sheets
        If ws.Name = "Area per Cell" Then
            tabExists = True
            Set areaTab = ws
            Exit For
        End If
    Next ws
    
    ' If the tab doesn't exist, create it
    If Not tabExists Then
        Set areaTab = ThisWorkbook.Sheets.Add
        areaTab.Name = "Area per Cell"
    End If
    
    ' Insert a row at the top of the "Area per Cell" sheet (row 1)
    areaTab.Rows(1).Insert Shift:=xlDown
    
    ' Start placing data in column A for the first sheet
    nextColumn = 1
    
    ' Loop through each sheet in the workbook
    For Each ws In ThisWorkbook.Sheets
        ' Skip the "Area per Cell" sheet itself
        If ws.Name <> "Area per Cell" Then
            ' Place the sheet name in row 1 of the next available column
            areaTab.Cells(1, nextColumn).Value = ws.Name
            ' Move to the next column for the next sheet
            nextColumn = nextColumn + 1
        End If
    Next ws
    
    ' Delete rows 2 to 6 after completing the task
    areaTab.Rows("2:6").Delete Shift:=xlUp
End Sub

Sub OrganizedByWellArea()

    Dim areaSheet As Worksheet
    Dim organizedSheet As Worksheet
    Dim lastColumn As Long
    Dim lastRow As Long
    Dim col As Long
    Dim wellPrefix As String
    Dim nextColumn As Long
    Dim prefixes As Collection
    Dim pasteColumn As Long
    Dim pasteRow As Long

    Set prefixes = New Collection

    ' Reference source sheet
    Set areaSheet = ThisWorkbook.Sheets("Area per Cell")

    ' Check if "Organized by Well-Area" sheet exists
    On Error Resume Next
    Set organizedSheet = ThisWorkbook.Sheets("Organized by Well-Area")
    On Error GoTo 0

    If organizedSheet Is Nothing Then
        Set organizedSheet = ThisWorkbook.Sheets.Add
        organizedSheet.Name = "Organized by Well-Area"
    End If

    ' Clear previous content
    organizedSheet.Cells.Clear

    ' Find last column in source sheet
    lastColumn = areaSheet.Cells(1, areaSheet.Columns.Count).End(xlToLeft).Column

    nextColumn = 1

    ' Loop through columns
    For col = 1 To lastColumn

        wellPrefix = areaSheet.Cells(1, col).Value

        ' Extract text before "-"
        If InStr(wellPrefix, "-") > 0 Then
            wellPrefix = Left(wellPrefix, InStr(wellPrefix, "-") - 1)
        Else
            wellPrefix = ""
        End If

        If Len(wellPrefix) > 0 Then

            ' Try to add prefix to collection
            On Error Resume Next
            prefixes.Add nextColumn, wellPrefix

            If Err.Number = 0 Then
                ' New prefix
                organizedSheet.Cells(1, nextColumn).Value = wellPrefix
                pasteColumn = nextColumn
                nextColumn = nextColumn + 1
            Else
                ' Existing prefix
                pasteColumn = prefixes(wellPrefix)
                Err.Clear
            End If
            On Error GoTo 0

            ' Find last row in source column
            lastRow = areaSheet.Cells(areaSheet.Rows.Count, col).End(xlUp).Row

            If lastRow >= 4 Then
                pasteRow = organizedSheet.Cells(organizedSheet.Rows.Count, pasteColumn).End(xlUp).Row + 1

                ' Copy values only (Mac-safe)
                organizedSheet.Cells(pasteRow, pasteColumn).Resize(lastRow - 3, 1).Value = _
                    areaSheet.Cells(4, col).Resize(lastRow - 3, 1).Value
            End If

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
    
    ' Create a new sheet called "AOrdered"
    On Error Resume Next
    Set newWs = ThisWorkbook.Sheets("AOrdered")
    On Error GoTo 0
    If newWs Is Nothing Then
        Set newWs = ThisWorkbook.Sheets.Add
        newWs.Name = "AOrdered"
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


Sub ArrangeColumnsByRow1InNewSheet2()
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
    
    ' Create a new sheet called "AOrderedArea"
    On Error Resume Next
    Set newWs = ThisWorkbook.Sheets("AOrderedArea")
    On Error GoTo 0
    If newWs Is Nothing Then
        Set newWs = ThisWorkbook.Sheets.Add
        newWs.Name = "AOrderedArea"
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
Sub Macro3()
'
' Macro3 Macro
'

'
    Range("P7").Select
    Application.CutCopyMode = False
    ActiveCell.Formula2R1C1 = "=FILTER(R2C5:R200000C8, R2C9:R200000C9=R[-2]C)"
    Range("P8").Select
End Sub

Sub Macro1()
'
' Macro1 Macro
'

'
    Range("K1").Select
    ActiveCell.Formula2R1C1 = "=UNIQUE(R1C9:R100000C9)"
    Range("K2").Select
End Sub

    'SubCall #4A
    'This Get you all the individual cells in that well
    'remove the @ sign in the unique equation before running the next call (CTRL + SHIFT + L)
Sub RunMultipleMacrosGroup4()
    ' This find each unique cell
    Call ApplyUniqueToColumnI_replicasheet
    
    Call Macro2
    
    ' Add more macros as needed
End Sub
    'SubCall #4B
    'This Get you aready to run filter on the first 2 column
    'After this is done remove the @ from filter in cell K6 (CTRL + SHIFT + M)
Sub RunMultipleMacrosGroup5()
    ' copies unique cells into number format
    Call CopyRangeToColumnG_replicasheet
    
    'This applies the spacing that allow you to run filter
    Call CopyTransposeAndPaste_puncta_replicasheet
    
    'This runs filter
    Call ApplyFilterIfJ5HasValue
    
    Call Macro4
    
    ' Add more macros as needed
End Sub
    'SubCall #4C
    'This does  calculations based on the filter, just copy over heading to H6
Sub RunMultipleMacrosGroup6()
    'this copies over filter to all the cell numbers
    Call CopyFormulaToEveryThirdCell
    
    'Add the addtional column to place results of calculations
    Call InsertSFiveColumnsAfterG
    
    'Copies over the Cell numbers in the corrct order
    Call CopyRangefromColumnGToColumnH_replicasheet
    
    Call PasteValuesAsNumbers_CurrentSheet
    
    'Calculates the average area of the puncta in that cell
    Call AverageEveryThirdColumnToGetAreaAverage
    
    'Calculates the STdv on this area
    Call StandardDeviationEveryThirdColumnToGetAreaStdev
    
    'Calculates the average intensity of the puncta in that cell
    Call AverageEveryThirdColumnToGetINTENSITYAverage
    
    'Calculates the STdv on this Intensity
    Call StandardDeviationEveryThirdColumnToGetINTENSITYStdev
    
    ' Add more macros as needed
End Sub

Sub EXPLANATION1()
'Bellow are the "sequence that are called on above
'Do not edit them
 End Sub
    'Sequence 1
Sub processingcells()
    Dim ws As Worksheet
    ' Set reference to the active sheet
    Set ws = ActiveSheet
    ' Copy the active sheet to a new tab
    ws.Copy After:=Sheets(Sheets.Count)
End Sub
    'Sequence 2
Sub SelectColumn_puncta()
Dim col As Range
    Dim i As Long
    
    ' Loop through all columns from the last to the first
    For i = Columns.Count To 1 Step -1
        ' Check if the column is not A, B, I, V, or AU
        If Cells(1, i).Column <> 1 And Cells(1, i).Column <> 2 And Cells(1, i).Column <> 9 _
        And Cells(1, i).Column <> 22 And Cells(1, i).Column <> 20 And Cells(1, i).Column <> 55 And Cells(1, i).Column <> 60 And Cells(1, i).Column <> 63 And Cells(1, i).Column <> 20 Then
            Columns(i).Delete
        End If
    Next i
End Sub
    'Sequence 3
Sub CombineColumnsDC_puncta()
    Dim lastRow As Long
    Dim i As Long

    ' Find the last row with data in Column C or D
    lastRow = Cells(Rows.Count, "C").End(xlUp).Row
    
    ' Loop through each row and combine Column C and Column D
    For i = 1 To lastRow
        ' Combine values from Column C and Column D, and place the result in Column I
        Cells(i, "I").Value = Cells(i, "D").Value & " " & Cells(i, "C").Value  ' With a space
    Next i
    
    
    ' Place "Well_Replica" in cell I1
    Range("I1").Value = "Well_Replica"
 
End Sub
    'Sequence 4
    'YOU HAVE TO MANUALLY REMOVE THE @ AFTER RUNING UNIQUE
Sub ApplyUniqueToColumnI()
    Dim lastRow As Long
    Dim rng As Range
    Dim outputRange As Range

    ' Find the last row in Column I
    lastRow = Cells(Rows.Count, "I").End(xlUp).Row
    
    ' Define the range to apply the UNIQUE function to (Column I)
    Set rng = Range("I1:I" & lastRow)
    
    ' Set the output range where UNIQUE values will be placed (Column K)
    Set outputRange = Range("K1")
    
    ' Apply the UNIQUE function to Column G and output to Column K
    outputRange.Formula = "=UNIQUE(" & rng.Address & ")"
End Sub
    'Sequence 5
    'copies over so you can prep to run filter
Sub CopyRangeToColumnM()
    ' Copy the range K2:K13
    Range("K2:K1300").Copy
    
    ' Paste it into Column M starting from M2
    Range("M2").PasteSpecial Paste:=xlPasteValues
End Sub
    'Sequence 6
Sub CopyTransposeAndPaste_puncta()
    Dim lastRow As Long
    Dim i As Long
    Dim pasteCol As Long
    
    ' Find the last row with data in Column M
    lastRow = Cells(Rows.Count, "M").End(xlUp).Row
    
    ' Start pasting in cell P5
    pasteCol = 16 ' Column P (16th column)
    
    ' Loop through each cell in Column M
    For i = 1 To lastRow
        ' Copy the value from Column M
        If Not IsEmpty(Cells(i, "M").Value) Then
            ' Paste the value transposed in Column P, 4 spaces apart
            Cells(5, pasteCol).Value = Cells(i, "M").Value
            ' Move 4 columns to the right (next paste position)
            pasteCol = pasteCol + 4
        End If
    Next i
End Sub
    'Sequence 6A
    'Aplies filter
    'remove the @ after
Sub ApplyFilterIfP5HasValue()
    Dim ws As Worksheet
    Dim filterFormula As String
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set ws = ActiveSheet
    
    ' Check if P5 has a value
    If ws.Range("P5").Value <> "" Then
        ' Define the FILTER formula using P5 as the condition
        filterFormula = "=FILTER($E$2:$H$200000, $I$2:$I$200000=" & ws.Range("P5").Address(False, False) & ")"
        
        ' Place the formula in cell P7
        ws.Range("P7").Formula = filterFormula
    Else
        ' Optionally, clear P7 if P5 is empty
        ws.Range("P7").ClearContents
    End If
End Sub
    
    'Sequence 6B
'copies filter to all the cells
Sub CopyRangeToEveryFourthColumn()
    Dim ws As Worksheet
    Dim colOffset As Long
    Dim lastColumn As Long
    Dim outputRange As Range
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set ws = ActiveSheet
    
    ' Initialize column offset (starting from column T, which is the 20th column)
    colOffset = 20  ' Column T is the 20th column
    
    ' Set the last column to stop at (this can be adjusted based on your needs)
    lastColumn = ws.Cells(6, ws.Columns.Count).End(xlToLeft).Column  ' Last column with data in row 6
    
    ' Loop through every 4th column starting from T
    Do While colOffset <= ws.Columns.Count
        ' Check if the cell in row 5 of the current column has a value
        If ws.Cells(5, colOffset).Value <> "" Then
            ' Set the output range to the corresponding range in rows 6 and 7
            Set outputRange = ws.Cells(6, colOffset)
            
            ' Copy the content from P6:S7 to the output range
            ws.Range("P6:S7").Copy Destination:=outputRange
        End If
        
        ' Move to the next 4th column (T -> X -> AB -> AF -> etc.)
        colOffset = colOffset + 4
    Loop
End Sub

    'Sequence 7
    'after last step un filter into cell P7, manual past the heading for area to parent cell into P6
    'then run this to put each replica into it's own tab
Sub Copy4ColumnsIntoNewTabsAndNameTab()
    Dim wsSource As Worksheet
    Dim wsDest As Worksheet
    Dim colOffset As Long
    Dim newTabName As String
    Dim sheetIndex As Long
    Dim sourceRange As Range
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set wsSource = ActiveSheet
    
    ' Initialize column offset (Column P is the 16th column)
    colOffset = 16  ' Column P is the 16th column
    
    ' Initialize sheet index (start numbering the new sheets)
    sheetIndex = 1
    
    ' Loop until an empty column is found
    Do While Application.WorksheetFunction.CountA(wsSource.Columns(colOffset)) > 0
        ' Get the new tab name from cell A5, modify it for each new sheet
        newTabName = wsSource.Range("A5").Value & "_Sheet" & sheetIndex
        
        ' Create a new worksheet and name it based on cell A5 and sheetIndex
        Set wsDest = ThisWorkbook.Sheets.Add
        wsDest.Name = newTabName
        
        ' Define the range for the current column (colOffset) and the next 3 columns (colOffset + 1, colOffset + 2, colOffset + 3)
        ' Copy data from row 1 to row 10000
        Set sourceRange = wsSource.Range(wsSource.Cells(1, colOffset), wsSource.Cells(10000, colOffset + 3))
        
        ' Copy the entire range (selected column + 3 columns to the right) and paste as values into the new worksheet
        sourceRange.Copy
        wsDest.Cells(1, 1).PasteSpecial Paste:=xlPasteValues
        
        ' Move to the next set of 4 columns in the source data (e.g., Column P -> T -> X -> ...)
        colOffset = colOffset + 4
        
        ' Increment the sheet index
        sheetIndex = sheetIndex + 1
    Loop
    
    ' Optionally, clear the clipboard
    Application.CutCopyMode = False
End Sub

    'Sequence 8
    'at this point each replica will be in a tab and you can apply the following to get the average area and puncta intensity per cell
Sub ApplyUniqueToColumnI_replicasheet()
    Dim lastRow As Long
    Dim rng As Range
    Dim outputRange As Range

    ' Find the last row in Column D
    lastRow = Cells(Rows.Count, "D").End(xlUp).Row
    
    ' Define the range to apply the UNIQUE function to (Column D)
    Set rng = Range("D7:D" & lastRow)
    
    ' Set the output range where UNIQUE values will be placed (Column F)
    Set outputRange = Range("F7")
    
    ' Apply the UNIQUE function to Column G and output to Column F
    outputRange.Formula = "=UNIQUE(" & rng.Address & ")"
    
End Sub
    'Sequence 8B
    'removes the @
Sub Macro2()
'
' Macro2 Macro
'
' Keyboard Shortcut: Ctrl+Shift+L
'
    Range("F7").Select
    ActiveCell.Formula2R1C1 = "=UNIQUE(R7C4:R1351C4)"
End Sub
    'Sequence 9
    'this copies the unique cells so you can start working with them
Sub CopyRangeToColumnG_replicasheet()
    ' Copy the range F to end
    Range("F7:F1000").Copy
    
    ' Paste it into Column M starting from G7
    Range("G7").PasteSpecial Paste:=xlPasteValues
End Sub
    'Sequence 10
    'sets you up to run the filter to group area/ intensity by cell, after this run it
Sub CopyTransposeAndPaste_puncta_replicasheet()
    Dim lastRow As Long
    Dim i As Long
    Dim pasteCol As Long
    
    ' Find the last row with data in Column G
    lastRow = Cells(Rows.Count, "G").End(xlUp).Row
    
    ' Start pasting in cell J7
    pasteCol = 10 ' Column J (10th column)
    
    ' Loop through each cell in Column G
    For i = 1 To lastRow
        ' Copy the value from Column G
        If Not IsEmpty(Cells(i, "G").Value) Then
            ' Paste the value transposed in Column J, 4 spaces apart
            Cells(5, pasteCol).Value = Cells(i, "G").Value
            ' Move 4 columns to the right (next paste position)
            pasteCol = pasteCol + 3
        End If
    Next i
End Sub
    
'Sequence 11
'aplies filter
Sub ApplyFilterIfJ5HasValue()
    Dim ws As Worksheet
    Dim filterFormula As String
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set ws = ActiveSheet
    
    ' Check if J5 has a value
    If ws.Range("J5").Value <> "" Then
        ' Define the FILTER formula using J5 as the condition
        filterFormula = "=FILTER($A$7:$B$10000, $D$7:$D$10000=" & ws.Range("J5").Address(False, False) & ")"
        
        ' Place the formula in cell K6
        ws.Range("K6").Formula = filterFormula
    Else
        ' Optionally, clear K6 if J5 is empty
        ws.Range("K6").ClearContents
    End If
End Sub
'Sequence 11B
'Remove @ from filter
Sub Macro4()
'
' Macro4 Macro
'
' Keyboard Shortcut: Ctrl+Shift+K
'
    Range("K6").Select
    ActiveCell.Formula2R1C1 = "=FILTER(R7C1:R10000C2, R7C4:R10000C4=R[-1]C[-1])"
    
End Sub

'Sequence 12
'copies filter to all the cells
Sub CopyFormulaToEveryThirdCell()
    Dim ws As Worksheet
    Dim colOffset As Long
    Dim lastColumn As Long
    Dim outputCell As Range
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set ws = ActiveSheet
    
    ' Initialize column offset (starting from column K, which is 11th column)
    colOffset = 11  ' Column K is the 11th column
    
    ' Set the last column to stop at (assuming you want to go up to column Z for example)
    lastColumn = 702  ' Column ZA is the 26th column
    
    ' Loop through every 3rd column starting from Column K
    Do While colOffset <= lastColumn
        ' Check if the cell one row up and one column left (like J5, M5, etc.) has a value
        If ws.Cells(5, colOffset - 1).Value <> "" Then
            ' Set the output cell to the corresponding cell in row 6 (or the row where you want to start)
            Set outputCell = ws.Cells(6, colOffset)
            
            ' Copy the content from K6 to the output cell
            ws.Range("K6").Copy Destination:=outputCell
        End If
        
        ' Move to the next 3rd column (K -> N -> Q -> T -> etc.)
        colOffset = colOffset + 3
    Loop
End Sub
    'Sequence 13
    'Run this after applying the filter function 1 columm right and one cell down from where the cell # is place
    'inserts the seven column after column G to let you set up the tables for average area per cell and Intensity percell
Sub InsertSFiveColumnsAfterG()
    Dim wsSource As Worksheet
    Set wsSource = ActiveSheet
    
    ' Insert 5 columns after Column G (Column G is the 7th column)
    wsSource.Columns("H").Resize(, 5).Insert Shift:=xlToRight
End Sub
    'Sequence 14
    'set up the table for the parent cell/area/Intensity, paste into H6
    'then run this to copy over the parent cell number
Sub CopyRangefromColumnGToColumnH_replicasheet()
    ' Copy the range F to end
    Range("F7:F130").Copy
    
    ' Paste it into Column M starting from H9
    Range("H8").PasteSpecial Paste:=xlPasteValues
End Sub
    'Sequence 15
    'run this to get average of Area per cell
Sub AverageEveryThirdColumnToGetAreaAverage()
    Dim wsSource As Worksheet
    Dim lastRow As Long
    Dim lastRow2 As Long ' Declare lastRow2 for the dynamic last row
    Dim colOffset As Long
    Dim averageRange As Range
    Dim averageResult As Double
    Dim outputCell As Range
    Dim col As Long
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set wsSource = ActiveSheet
    
    ' Find the last row with data in Column P (adjust if necessary)
    lastRow = wsSource.Cells(wsSource.Rows.Count, "P").End(xlUp).Row
    
    ' Initialize column offset (Column P is the 16th column)
    colOffset = 16  ' Column P is the 15th column
    
    ' Set the starting output cell (I8)
    Set outputCell = wsSource.Range("I8")
    
    ' Loop through every 3rd column starting from Column P (P -> S -> V -> Y -> etc.)
    Do While Application.WorksheetFunction.CountA(wsSource.Columns(colOffset)) > 0
    
        ' Find the last row with data in the current column (colOffset)
        lastRow2 = wsSource.Cells(wsSource.Rows.Count, colOffset).End(xlUp).Row
        
        ' Define the range for the current column from row 6 to the last row
        Set averageRange = wsSource.Range(wsSource.Cells(6, colOffset), wsSource.Cells(lastRow2, colOffset))
        
        ' Calculate the average for the current column
        averageResult = Application.WorksheetFunction.Average(averageRange)
        
        ' Paste the average in the current output cell (starting at I8)
        outputCell.Value = averageResult
        
        ' Move the output cell to the next row in Column I
        Set outputCell = outputCell.Offset(1, 0)
        
        ' Move to the next 3rd column (P -> S -> V -> Y -> etc.)
        colOffset = colOffset + 3
    Loop
End Sub
    'Sequence 16
     'run this to get the stdv on the Area per cell
     'No standard deviation means well will be empty
Sub StandardDeviationEveryThirdColumnToGetAreaStdev()
    Dim wsSource As Worksheet
    Dim lastRow As Long
    Dim lastRow2 As Long ' Declare lastRow2 for the dynamic last row
    Dim colOffset As Long
    Dim stdevRange As Range
    Dim stdevResult As Variant
    Dim outputCell As Range
    Dim col As Long
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set wsSource = ActiveSheet
    
    ' Find the last row with data in Column P (adjust if necessary)
    lastRow = wsSource.Cells(wsSource.Rows.Count, "P").End(xlUp).Row
    
    ' Initialize column offset (Column P is the 16th column)
    colOffset = 16  ' Column P is the 16th column
    
    ' Set the starting output cell (J8)
    Set outputCell = wsSource.Range("J8")
    
    ' Loop through every 3rd column starting from Column P (P -> S -> V -> Y -> etc.)
    Do While Application.WorksheetFunction.CountA(wsSource.Columns(colOffset)) > 0
    
        ' Find the last row with data in the current column (colOffset)
        lastRow2 = wsSource.Cells(wsSource.Rows.Count, colOffset).End(xlUp).Row
        
        ' Define the range for the current column from row 6 to the last row
        Set stdevRange = wsSource.Range(wsSource.Cells(6, colOffset), wsSource.Cells(lastRow2, colOffset))
        
        ' Check if the range has numeric data to avoid errors in StDev calculation
        On Error Resume Next
        stdevResult = Application.WorksheetFunction.StDev(stdevRange)
        On Error GoTo 0
        
        ' If an error occurs (e.g., empty range), set result to "N/A"
        If IsError(stdevResult) Then
            stdevResult = "N/A"
        End If
        
        ' Paste the standard deviation in the current output cell (starting at J8)
        outputCell.Value = stdevResult
        
        ' Move the output cell to the next row in Column J
        Set outputCell = outputCell.Offset(1, 0)
        
        ' Move to the next 3rd column (P -> S -> V -> Y -> etc.)
        colOffset = colOffset + 3
    Loop
End Sub
    'Sequence 17
     'run this to get average of Intensity per cell
Sub AverageEveryThirdColumnToGetINTENSITYAverage()

    Dim wsSource As Worksheet
    Dim lastRow2 As Long
    Dim colOffset As Long
    Dim averageRange As Range
    Dim averageResult As Variant
    Dim outputCell As Range

    ' Set the source worksheet
    Set wsSource = ActiveSheet

    ' Start from Column Q (17)
    colOffset = 17

    ' Output starts at K8
    Set outputCell = wsSource.Range("K8")

    ' Loop through every 3rd column: Q ? T ? W ? Z ? etc.
    Do While Application.WorksheetFunction.CountA(wsSource.Columns(colOffset)) > 0

        ' Find last row in current column
        lastRow2 = wsSource.Cells(wsSource.Rows.Count, colOffset).End(xlUp).Row

        ' Only calculate if there is data below row 6
        If lastRow2 >= 6 Then

            Set averageRange = wsSource.Range( _
                wsSource.Cells(6, colOffset), _
                wsSource.Cells(lastRow2, colOffset))

            ' Mac-safe average calculation
            averageResult = Application.Average(averageRange)

            ' Write result only if it's a number
            If Not IsError(averageResult) Then
                outputCell.Value = averageResult
            Else
                outputCell.Value = ""
            End If

            ' Move output down one row
            Set outputCell = outputCell.Offset(1, 0)
        End If

        ' Move to next 3rd column
        colOffset = colOffset + 3

    Loop

End Sub

    'Sequence 18
     'run this to get stdv. on intensity per cell
     'No standard deviation means well will be empty
Sub StandardDeviationEveryThirdColumnToGetINTENSITYStdev()
    Dim wsSource As Worksheet
    Dim lastRow As Long
    Dim lastRow2 As Long ' Declare lastRow2 for the dynamic last row
    Dim colOffset As Long
    Dim stdevRange As Range
    Dim stdevResult As Variant
    Dim outputCell As Range
    
    ' Set the source worksheet (assuming the active sheet is the source)
    Set wsSource = ActiveSheet
    
    ' Find the last row with data in Column Q (adjust if necessary)
    lastRow = wsSource.Cells(wsSource.Rows.Count, "Q").End(xlUp).Row
    
    ' Initialize column offset (Column Q is the 17th column)
    colOffset = 17  ' Column Q is the 17th column
    
    ' Set the starting output cell (L8)
    Set outputCell = wsSource.Range("L8")
    
    ' Loop through every 3rd column starting from Column Q (Q -> T -> W -> Z -> etc.)
    Do While Application.WorksheetFunction.CountA(wsSource.Columns(colOffset)) > 0
    
        ' Find the last row with data in the current column (colOffset)
        lastRow2 = wsSource.Cells(wsSource.Rows.Count, colOffset).End(xlUp).Row
        
        ' Define the range for the current column from row 6 to the last row
        Set stdevRange = wsSource.Range(wsSource.Cells(6, colOffset), wsSource.Cells(lastRow2, colOffset))
        
        ' Check if the range has numeric data to avoid errors in StDev calculation
        On Error Resume Next
        stdevResult = Application.WorksheetFunction.StDev(stdevRange)
        On Error GoTo 0
        
        ' If an error occurs (e.g., empty range), set result to "N/A"
        If IsError(stdevResult) Then
            stdevResult = "N/A"
        End If
        
        ' Paste the standard deviation in the current output cell (starting at L8)
        outputCell.Value = stdevResult
        
        ' Move the output cell to the next row in Column L
        Set outputCell = outputCell.Offset(1, 0)
        
        ' Move to the next 3rd column (Q -> T -> W -> Z -> etc.)
        colOffset = colOffset + 3
    Loop
End Sub
    'Sequence 19
    'removes any puncta belonging to no cells "0"
Sub RemovedUnassignedPuncta()
    Dim ws As Worksheet
    Dim i As Long
    Dim lastRow As Long

    ' Set reference to the active sheet
    Set ws = ThisWorkbook.ActiveSheet
    
    ' Find the last row in column H that has a value
    lastRow = ws.Cells(ws.Rows.Count, "H").End(xlUp).Row
    
    ' Loop through column H starting from row 8
    For i = 8 To lastRow
        ' Check if the cell in column H is "0"
        If ws.Cells(i, "H").Value = 0 Then
            ' Delete columns H to L of that row
            ws.Range(ws.Cells(i, "H"), ws.Cells(i, "L")).Delete Shift:=xlUp
        End If
        
        ' Exit the loop if an empty cell is found in column H
        If IsEmpty(ws.Cells(i, "H").Value) Then
            Exit For
        End If
    Next i
End Sub
    'Sequence 20
    'extra row is copied for some reson this removes it
Sub DeleteExtra()
    Dim lastRow As Long
    Dim i As Long
    
    ' Find the last row in column H with a value
    lastRow = Cells(Rows.Count, "H").End(xlUp).Row
    
    ' Delete cells from column H to L in the last row
    Range("H" & lastRow & ":L" & lastRow).Delete Shift:=xlUp
End Sub

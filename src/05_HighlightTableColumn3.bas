Attribute VB_Name = "HighlightTableColumn3"
Sub HighlightThirdColumnEnglishText()
    Dim tbl As Table
    Dim row As row
    Dim englishCell As cell
    
    For Each tbl In ActiveDocument.Tables
        For Each row In tbl.Rows
            If row.Cells.count >= 3 Then
                Set englishCell = row.Cells(3)
                englishCell.Range.HighlightColorIndex = wdYellow
            End If
        Next row
    Next tbl
    
    MsgBox "3rd column highlighted in all tables!", vbInformation
End Sub

Attribute VB_Name = "CopyTableColumn4To5"
Sub CopyColumn4To5_SafelyWithFormatting()
    Dim tbl As Table
    Dim i As Long
    Dim sourceRange As Range
    Dim targetRange As Range

    If ActiveDocument.Tables.count = 0 Then
        MsgBox "No tables found in this document.", vbExclamation
        Exit Sub
    End If

    For Each tbl In ActiveDocument.Tables
        If tbl.Columns.count >= 5 Then
            For i = 1 To tbl.Rows.count
                On Error Resume Next

                ' Select inner range of column 4 excluding end-of-cell marker
                Set sourceRange = tbl.cell(i, 4).Range
                sourceRange.End = sourceRange.End - 1

                ' Select inner range of column 5
                Set targetRange = tbl.cell(i, 5).Range
                targetRange.End = targetRange.End - 1

                ' Copy formatted text
                targetRange.FormattedText = sourceRange.FormattedText

                On Error GoTo 0
            Next i
        End If
    Next tbl

    MsgBox "Done!", vbInformation
End Sub

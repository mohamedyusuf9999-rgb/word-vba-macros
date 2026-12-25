Attribute VB_Name = "DeleteSecondWordPerLine"
Sub DeleteSecondWordInEveryLine()
    Dim para As Paragraph
    Dim lineText As String
    Dim words As Variant
    Dim i As Long
    
    For Each para In ActiveDocument.Paragraphs
        For i = 1 To para.Range.ComputeStatistics(wdStatisticLines)
            lineText = para.Range.Lines(i).text
            words = Split(lineText, " ")
            
            If UBound(words) >= 1 Then
                words(1) = ""
                lineText = Join(words, " ")
                para.Range.Lines(i).text = lineText
            End If
        Next i
    Next para
End Sub

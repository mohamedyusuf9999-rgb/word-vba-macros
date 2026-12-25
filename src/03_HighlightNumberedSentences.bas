Attribute VB_Name = "HighlightNumberedSentences"
Sub HighlightSentencesStartingWithNumberDotPattern()
    Dim sentence As Range
    Dim text As String
    Dim regEx As Object
    
    Set regEx = CreateObject("VBScript.RegExp")
    
    ' Pattern: one or more groups of digits followed by a dot and space (e.g., 5., 5.3., 5.3.1.)
    regEx.pattern = "^(\d+\.)+\s"
    regEx.IgnoreCase = True
    regEx.Global = False
    
    For Each sentence In ActiveDocument.Sentences
        text = Trim(sentence.text)
        If regEx.Test(text) Then
            sentence.HighlightColorIndex = wdYellow
        End If
    Next sentence
End Sub

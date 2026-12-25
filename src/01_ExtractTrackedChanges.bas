Attribute VB_Name = "ExtractTrackedChanges"
Sub ExtractAllTrackedChanges()
    Dim currentDoc As Document
    Set currentDoc = ActiveDocument

    ' Create a new document for tracked changes
    Dim newDoc As Document
    Set newDoc = Documents.Add

    ' Process main document
    ProcessRevisionsInRange currentDoc.Range, newDoc

    ' Process headers and footers
    Dim section As section
    For Each section In currentDoc.Sections
        ProcessRevisionsInRange section.Headers(wdHeaderFooterPrimary).Range, newDoc
        ProcessRevisionsInRange section.Headers(wdHeaderFooterFirstPage).Range, newDoc
        ProcessRevisionsInRange section.Headers(wdHeaderFooterEvenPages).Range, newDoc
        ProcessRevisionsInRange section.Footers(wdHeaderFooterPrimary).Range, newDoc
        ProcessRevisionsInRange section.Footers(wdHeaderFooterFirstPage).Range, newDoc
        ProcessRevisionsInRange section.Footers(wdHeaderFooterEvenPages).Range, newDoc
    Next section

    ' Process footnotes
    Dim footnote As footnote
    For Each footnote In currentDoc.Footnotes
        ProcessRevisionsInRange footnote.Range, newDoc
    Next footnote

    ' Save the new document with tracked changes
    newDoc.SaveAs2 "TrackedChangesOutput.docx"
    newDoc.Close
End Sub

Sub ProcessRevisionsInRange(rng As Range, newDoc As Document)
    Dim revision As revision
    For Each revision In rng.Revisions
        If revision.Type = wdRevisionInsert Then
            newDoc.Range.InsertAfter revision.Range.text & vbCrLf
        ElseIf revision.Type = wdRevisionDelete Then
            newDoc.Range.InsertAfter "[DELETED] " & revision.Range.text & vbCrLf
        End If
    Next revision
End Sub

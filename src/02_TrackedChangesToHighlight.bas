Attribute VB_Name = "TrackedChangesToHighlight"
Sub tracked_to_highlighted()
    Dim tempState As Boolean
    Dim Change As revision
    Dim myRange As Range

    tempState = ActiveDocument.TrackRevisions
    ActiveDocument.TrackRevisions = False
    For Each Change In ActiveDocument.Revisions
        Set myRange = Change.Range
        myRange.Revisions.AcceptAll
        myRange.HighlightColorIndex = wdGreen
    Next
    ActiveDocument.TrackRevisions = tempState
End Sub

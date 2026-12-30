Attribute VB_Name = "Links"
' DDE (compiler/DESIGN.md "DDE"): what controls and forms tell. A program without links has none of this: FormData.LinkProc is set by the first
' DdeLink and the first form that is a source.
Option Explicit

' FormData.LinkProc. What 0: the control at At has another value, 1: LinkSend of it, 2: it is gone or begins anew, 3: it is made as the one at Other,
' 4: the form at At is there, 5: it is unloaded.
Public Function LinkTell(ByVal At As LongLong, ByVal What As Long, ByVal Other As LongLong) As Long
    Dim c As Control, v As Visual                    ' (a form tells it too that it is gone)
    Select Case What
    Case 0
        ' (a picture is only sent when the program says so, as in VB6)
        Set v = VisualAt(At)
        If TypeOf v Is Control Then
            Set c = v
            If c.OleKind <> 4 Then DdeTold At
        End If
    Case 1: DdeTold At
    Case 2
        Set v = VisualAt(At)
        v.Unlink
    Case 3
        Set v = VisualAt(At)
        v.LinkAs VisualAt(Other)
    Case 4
        For Each c In FormObject(At).Items
            c.JoinLink
        Next
    Case 5: DdeGone At
    End Select
End Function

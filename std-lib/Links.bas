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

' The errors of links. (Not in FormError: a program without links has no use for the texts.)
Public Sub LinkFail(ByVal Number As Long)
    Dim s As String
    Select Case Number
    Case 282: s = "No foreign application responded to a DDE initiate"
    Case 285: s = "Foreign application won't perform DDE method or operation"
    Case 286: s = "Timeout while waiting for DDE response"
    Case 288: s = "Destination is busy"
    Case 292: s = "DDE conversation closed or changed"
    Case 293: s = "DDE Method invoked with no channel open"
    Case 297: s = "Can't set LinkMode; invalid LinkTopic"
    End Select
    Err.Raise Number, , s
End Sub

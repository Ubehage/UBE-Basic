Attribute VB_Name = "SysLinks"
' Linux has no Dynamic Data Exchange (vb6-lang/21-controls-a.md "DDE members"): nobody ever answers, as in VB6 when no program has the topic.
Option Explicit

Public Function LinkCall(ByVal L As DdeLink, ByVal Application As String, ByVal Topic As String) As Long
    LinkCall = 282
End Function

Public Sub LinkHang(ByVal L As DdeLink)
End Sub

Public Function LinkAsk(ByVal L As DdeLink, ByVal Item As String) As Long
    LinkAsk = 293
End Function

Public Function LinkFollow(ByVal L As DdeLink, ByVal Item As String, ByVal Bare As Boolean) As Long
    LinkFollow = 293
End Function

Public Sub LinkLetGo(ByVal L As DdeLink, ByVal Item As String)
End Sub

Public Function LinkPokeIt(ByVal L As DdeLink, ByVal Item As String, ByVal Value As Variant) As Long
    LinkPokeIt = 293
End Function

Public Function LinkCommand(ByVal L As DdeLink, ByVal Command As String) As Long
    LinkCommand = 293
End Function

Public Sub DdeStart(ByVal FormAt As LongLong)
End Sub

Public Sub DdeClose(ByVal FormAt As LongLong, ByVal StaysOpen As Boolean)
End Sub

Public Sub DdeGone(ByVal FormAt As LongLong)
End Sub

Public Sub DdeTold(ByVal At As LongLong)
End Sub

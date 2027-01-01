Attribute VB_Name = "SysHere"
' Linux's part of ServeThreads: there is no COM that a thread could leave. Its slot tells of its end (Runtime.ForeignEnd), and UbeLeave of the program's.
Option Explicit

Public Sub HereTellEnd(ByVal Wanted As Boolean)
End Sub

Public Function HereMayEnd() As Boolean
    HereMayEnd = True
End Function

' Whether the end of the process is a time for that: yes, for the thread that ends it, as nothing told it before.
Public Function HereEndsLate() As Boolean
    HereEndsLate = True
End Function

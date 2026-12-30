VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FarSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The data source of another program or library that a DataBinding shows: it tells when something that it gives is another thing now.
Option Explicit

Private mSource As LongLong       ' its DataSource interface
Private mEar As LongLong          ' what it tells (Givers.EarNew)

Friend Function Hear(ByVal Source As Object, ByVal Binding As LongLong) As Boolean
    Dim ear As LongLong
    mSource = Givers.SourceFace(ObjPtr(Source))
    If mSource = 0 Then Exit Function
    ear = Givers.EarNew(Binding)
    mEar = ear
    Hear = (ComCall(mSource, 6, ear) >= 0)
End Function

Private Sub Class_Terminate()
    Dim k As Long
    If mSource = 0 Then Exit Sub
    MemLongLong(mEar + 16) = 0
    k = ComCall(mSource, 7, mEar)
    k = FeRelease(mEar)
    ObjRelease mSource
End Sub

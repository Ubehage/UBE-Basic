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
Private mBinding As LongLong      ' the DataBinding, which has this object

Friend Function Hear(ByVal Source As Object, ByVal Binding As LongLong) As Boolean
    Dim ear As LongLong
    mSource = Givers.SourceFace(ObjPtr(Source))
    If mSource = 0 Then Exit Function
    ear = Givers.EarNew(Binding)
    mEar = ear
    mBinding = Binding
    If ProjectCarried Then
        ' (ADO does not bear two threads that do this at the same moment)
        Feeds.EarsKeep ObjPtr(Me)
        Feeds.JoinBegins
        Hear = (ComCall(mSource, 6, ear) >= 0)
        Feeds.JoinEnds
    Else
        Hear = (ComCall(mSource, 6, ear) >= 0)
    End If
End Function

' (Feeds.CatchUpAll) The source told something on another thread.
Friend Sub Late()
    Dim b As DataBinding
    If AtomicExchange(MemLong(mEar + 40), 0) = 0 Then Exit Sub
    ObjAddRef mBinding
    MemLongLong(VarPtr(b)) = mBinding
    b.GivenLate
End Sub

Private Sub Class_Terminate()
    Dim k As Long
    If mSource = 0 Then Exit Sub
    MemLongLong(mEar + 16) = 0
    If ProjectCarried Then
        Feeds.EarsDrop ObjPtr(Me)
        Feeds.JoinBegins
        k = ComCall(mSource, 7, mEar)
        k = FeRelease(mEar)
        ObjRelease mSource
        Feeds.JoinEnds
    Else
        k = ComCall(mSource, 7, mEar)
        k = FeRelease(mEar)
        ObjRelease mSource
    End If
End Sub

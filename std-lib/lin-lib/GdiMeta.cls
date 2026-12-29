VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiMeta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A metafile: a copy of its bytes, that GdiPlayer.cls plays.
Option Explicit
Inherits GdiThing

Private mAt As LongLong
Private mSize As Long
Private mEnhanced As Boolean

Friend Property Get Kind() As Long
    Kind = IIf(mEnhanced, 13, 9)
End Property

Private Sub Class_Terminate()
    If mAt <> 0 Then MemFree mAt
End Sub

' False: that is none.
Friend Function Take(ByVal P As LongLong, ByVal N As Long, ByVal Enhanced As Boolean) As Boolean
    If P = 0 Or N < IIf(Enhanced, 88, 18) Then Exit Function
    If Enhanced Then
        If MemLong(P) <> 1 Or MemLong(P + 40) <> &H464D4520 Or MemLong(P + 4) < 88 Then Exit Function      ' " EMF"
    Else
        If MemInteger(P) < 1 Or MemInteger(P) > 2 Or MemInteger(P + 2) <> 9 Then Exit Function
    End If
    mAt = MemAlloc(N)
    MemCopy mAt, P, N
    mSize = N: mEnhanced = Enhanced
    Take = True
End Function

Friend Property Get At() As LongLong
    At = mAt
End Property

Friend Property Get Size() As Long
    Size = mSize
End Property

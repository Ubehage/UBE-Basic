VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiRegion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A region (CreateRectRgn, CombineRgn).
Option Explicit
Inherits GdiThing

Private mRects As GdiRects

Friend Property Get Kind() As Long
    Kind = 8
End Property

Private Sub Class_Terminate()
    RectsFree mRects
End Sub

Friend Sub TakeBox(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
    RectsOne mRects, X1, Y1, X2, Y2
End Sub

Friend Sub TakeRects(R As GdiRects)
    RectsCopy mRects, R.At, R.Count
End Sub

' It becomes A and B put together (RectsCombine; 5: A alone). Either may be this one itself.
Friend Function Combine(ByVal A As GdiRegion, ByVal B As GdiRegion, ByVal Mode As Long) As Long
    Dim r As GdiRects, x As GdiRects, y As GdiRects
    A.Give x
    If Mode = 5 Then
        RectsCopy r, x.At, x.Count
    Else
        B.Give y
        RectsCombine r, x, y, Mode
    End If
    RectsFree mRects
    mRects = r
    Combine = RectsKind(mRects)
End Function

' Its rectangles, to read only.
Friend Sub Give(R As GdiRects)
    R = mRects
End Sub

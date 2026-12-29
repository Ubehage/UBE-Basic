VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiPen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A pen (CreatePen).
Option Explicit
Inherits GdiThing

Private mStyle As Long            ' PS_SOLID ... PS_INSIDEFRAME
Private mWide As Long
Private mColor As Long
Private mEnds As Long             ' ExtCreatePen: 0 round, 1 square, 2 flat
Private mJoins As Long            ' 0 round, 1 cut off, 2 sharp

Friend Property Get Kind() As Long
    Kind = 1
End Property

Friend Sub Take(ByVal Style As Long, ByVal Wide As Long, ByVal Color As Long)
    mStyle = Style: mWide = Abs(Wide): mColor = PlainColor(Color)
    If mStyle < 0 Or mStyle > 6 Then mStyle = 0
    If mStyle >= 1 And mStyle <= 4 And mWide > 1 Then mStyle = 0          ' only thin lines are dashed
End Sub

Friend Sub Shape(ByVal Ends As Long, ByVal Joins As Long)
    mEnds = Ends And 3: mJoins = Joins And 3
End Sub

Friend Property Get Edged() As Boolean
    Edged = mEnds <> 0 Or mJoins <> 0
End Property

Friend Property Get Ends() As Long
    Ends = mEnds
End Property

Friend Property Get Joins() As Long
    Joins = mJoins
End Property

Friend Property Get Style() As Long
    Style = mStyle
End Property

Friend Property Get Wide() As Long
    Wide = mWide
End Property

Friend Property Get Color() As Long
    Color = mColor
End Property

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GdiFont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A font as a program has it: what CreateFontW was given. How it looks is worked out when it is first used.
Option Explicit
Inherits GdiThing

Private mName As String
Private mHeight As Long
Private mWide As Long
Private mWeight As Long
Private mItalic As Boolean
Private mUnder As Boolean
Private mStruck As Boolean
Private mCharSet As Long
Private mLook As FontLook

Friend Property Get Kind() As Long
    Kind = 6
End Property

Friend Sub Take(ByVal Name As String, ByVal Height As Long, ByVal Wide As Long, ByVal Weight As Long, ByVal Italic As Boolean, ByVal Under As Boolean, _
    ByVal Struck As Boolean, ByVal CharSet As Long)
    mName = Name: mHeight = Height: mWide = Wide: mWeight = Weight: mItalic = Italic: mUnder = Under: mStruck = Struck: mCharSet = CharSet
    Set mLook = LookOf(Name & "|" & Height & "|" & Wide & "|" & Weight & "|" & (-Italic) & (-Under) & (-Struck) & "|" & CharSet)
End Sub

Friend Function Look() As FontLook
    mLook.Load mName, mHeight, mWide, mWeight, mItalic, mUnder, mStruck, mCharSet
    Set Look = mLook
End Function

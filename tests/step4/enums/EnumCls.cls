VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EnumCls"
Attribute VB_Creatable = True
Option Explicit
' A class's Public Enum is a name of the program (as VB6); a Private one is the class's own.

Public Enum Mood
    Calm = 100
    Angry
End Enum

Private Enum Inner
    InnerA = 5
    InnerB
End Enum

Private mMood As Mood

Public Property Get Feeling() As Mood
    Feeling = mMood
End Property

Public Property Let Feeling(ByVal Value As Mood)
    mMood = Value
End Property

Public Function InnerSum() As Long
    InnerSum = InnerA + Inner.InnerB
End Function

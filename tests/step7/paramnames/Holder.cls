VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Event Moved(Left As Single, ByVal Mid As String)
Private mAt As Long
Private mText As String

' Properties: the parameter and the value have names of functions.
Public Property Get Part(ByVal Left As Long) As String
Attribute Part.VB_UserMemId = 0
    Part = Left$(mText, Left)
End Property

Public Property Let Part(ByVal Left As Long, ByVal Right As String)
    mText = Left(Right & "....", Left) & Right(Right, 1)
End Property

Public Sub Move(ByVal Left As Single, ByVal Mid As String)
    Dim l As Single
    l = Left
    RaiseEvent Moved(l, Mid(Mid, 2))
    mAt = l
End Sub

' A function of the class itself.
Public Function Twice(ByVal N As Long) As Long
    Twice = N * 2
End Function

Public Function UseTwice(ByVal Twice As Long) As Long
    UseTwice = Twice(Twice) + Twice
End Function

Public Property Get At() As Long
    At = mAt
End Property

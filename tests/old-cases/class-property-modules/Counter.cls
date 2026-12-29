VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Counter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mValue As Long
Private mSecret As String
Private mNext As Counter
Public Tag As String

Public Property Get Value() As Long
  Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
  If (NewValue > 100) Then
    Console.WriteLine "  too big"
    Exit Property
  End If
  mValue = NewValue
End Property

Public Property Let Secret(ByVal Text As String)
  mSecret = Text
End Property

Public Function Reveal() As String
  Reveal = mSecret
End Function

Public Property Get NextOne() As Counter
  Set NextOne = mNext
End Property

Public Property Set NextOne(ByVal Item As Counter)
  Set mNext = Item
End Property

Public Property Let Twice(Number As Long)
  Number = Number * 2
  mValue = Number
End Property

Public Sub Bump()
  Value = Value + 1
  Me.Value = Me.Value + 10
End Sub

Public Sub Chain()
  If Not (mNext Is Nothing) Then
    mNext.Value = mValue + 1
    mNext.Chain
  End If
End Sub

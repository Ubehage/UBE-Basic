VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Thing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' For the Immediate window: a class with an interface and a default member that has an argument.
Option Explicit
Implements Shape
Public Number As Long
Private mWords As New Collection

Private Sub Class_Initialize()
    Number = 100
    Debug.Print "a Thing is made"
End Sub

Public Property Get Word(ByVal Key As String) As String
Attribute Word.VB_UserMemId = 0
    Word = mWords(Key)
End Property

Public Sub Keep(ByVal Text As String, ByVal Key As String)
    mWords.Add Text, Key
End Sub

Public Function Twice() As Long
    Twice = 2 * Number
End Function

Private Function Shape_Area() As Double
    Shape_Area = Number / 4
End Function

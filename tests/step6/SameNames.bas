Attribute VB_Name = "SameNames"
' A Type or an Enum may have the name of anything in its module but another Type or Enum (vb6-lang/measure/m172-same-names). Where VB6 cannot tell a
' variable from an Enum, the value is meant.
Option Explicit
Private Type Tick
    A As Long
End Type
Private Type Wave
    High As Long
End Type
Private Type Limit
    A As Long
End Type
Private Type Prop
    A As Long
End Type
Private Type OfEnum
    A As Long
End Type
Private Enum Colour
    Red = 3
    Blue = 4
End Enum
Private Enum Size
    Small = 5
End Enum
Private Enum Unit
    Unit = 6
End Enum
Private Enum Kind
    Good = 7
End Enum
Private Enum Other
    OfEnum = 8
End Enum
Private Type Rec
    Red As Long
    Deep As Long
End Type
#If Linux Then
Private Declare Function TICK Lib "libc.so.6" Alias "getppid" () As Long
#Else
Private Declare Function TICK Lib "kernel32" Alias "GetCurrentProcessId" () As Long
#End If
Private WAVE As Wave
Private Const LIMIT = 11
Private size As Long
Private kind As Rec
Private mProp As Long
Private mWrong As Long

Private Function colour() As Long
    colour = 12
End Function

Private Property Get PROP() As Long
    PROP = mProp
End Property

Private Property Let PROP(ByVal V As Long)
    mProp = V
End Property

Private Sub Check(ByVal What As String, ByVal Got As Long, ByVal Want As Long)
    If Got <> Want Then mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Got & ", not " & Want
End Sub

Sub Main()
    Dim t As Tick, w As Wave, l As Limit, p As Prop, c As Colour, s As Size, u As Unit, e As OfEnum, k As Kind
    Console.Show
    t.A = TICK(): Check "Declare", Sgn(t.A), 1
    w.High = 2: WAVE = w: Check "variable of its own Type", WAVE.High, 2
    l.A = LIMIT: Check "Const", l.A, 11
    PROP = 13: p.A = PROP: Check "Property", p.A, 13
    c = colour(): Check "Function and Enum", c, 12
    c = colour.Blue: Check "Enum.member beside a Function", c, 4
    c = Red: Check "member", c, 3
    size = 14: s = size: Check "variable and Enum", s, 14
    s = size.Small: Check "Enum.member beside a variable", s, 5
    u = Unit: Check "a member of the Enum's name", u, 6
    e.A = OfEnum: Check "a member of a Type's name", e.A, 8
    kind.Deep = 15: k = kind.Deep: Check "member of a variable with an Enum's name", k, 15
    k = kind.Good: Check "and of the Enum", k, 7
    If mWrong = 0 Then Console.WriteLine "all right"
End Sub

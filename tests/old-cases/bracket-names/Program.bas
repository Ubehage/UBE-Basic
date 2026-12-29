Option Explicit
Enum Kinds
  [_First] = 1
  Apple = 1
  [Big Pear]
  [_Last] = 2
End Enum
Enum Small: One = 1: Two: End Enum
Enum Words
  [If] = 3
  [Not] = 4
  [Then] = 7
End Enum
Enum [Named Later]
  Late = 5
End Enum
Enum Pair
  [A]
  [B]
End Enum
Type Holder
  Size As Long
End Type
Const Hello As String = "hi"
Const K As Long = 9
Function Twice(ByVal N As Long) As Long
  Twice = N * 2
End Function
Sub Go()
  Console.WriteLine "go"
End Sub
Sub Main()
  Dim X As Long
  Dim L As [Long]
  Dim P As [Pair]
  Dim R As Holder
  Console.Show
  Console.WriteLine [_First] & " " & Apple & " " & [Big Pear] & " " & [_Last] & " " & Kinds.[Big Pear] & " " & [big pear]
  Console.WriteLine One & " " & Two & " " & Small.Two
  Console.WriteLine Words.[If] & " " & [If] & " " & [Not] & " " & Late
  If [Then] Then Console.WriteLine [Then]
  X = 3: Console.WriteLine [X] & " " & [x]
  [X] = 4: Console.WriteLine X
  For [X] = 1 To 2: Next: Console.WriteLine X
  L = 6: P = [B]: Console.WriteLine L & " " & P & " " & [Pair].[B]
  Console.WriteLine [Twice](4) & " " & Len([Hello]) & " " & [K] & " " & [Len]("abc")
  Call [Go]
  R.[Size] = 7: Console.WriteLine R.[Size]
  With R: .[Size] = 8: Console.WriteLine .Size: End With
End Sub

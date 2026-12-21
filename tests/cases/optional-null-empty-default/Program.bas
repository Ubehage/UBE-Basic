Attribute VB_Name = "Program"
' Optional parameters whose default is the word Null or Empty: a Variant's default is Null or Empty (IsMissing
' False), a typed one's Empty is 0, "", False or the Date 0; in the procedure's own module, from another module
' (Mod2.bas) and through a class (Class1.cls), early and late. UBE 0.0.288 refused them ("Null" is not declared;
' Empty is a Function).
Option Explicit

Function F(Optional V As Variant = Null) As String
  F = IsNull(V) & " " & IsMissing(V) & " " & VarType(V)
End Function

Function G(Optional V = Null) As String
  G = IsNull(V) & " " & IsMissing(V) & " " & VarType(V)
End Function

Function H(Optional ByVal V As Variant = Null) As String
  H = IsNull(V) & " " & IsMissing(V) & " " & VarType(V)
End Function

Function E(Optional V As Variant = Empty, Optional W = Empty) As String
  E = IsEmpty(V) & " " & IsMissing(V) & " " & VarType(V) & " " & IsEmpty(W) & " " & VarType(W)
End Function

Function T(Optional L As Long = Empty, Optional S As String = Empty, Optional B As Boolean = Empty, Optional D As Double = Empty, Optional C As Currency = Empty, Optional A As Date = Empty) As String
  T = L & " [" & S & "] " & (StrPtr(S) <> 0) & " " & B & " " & D & " " & C & " " & A
End Function

Sub Main()
  Dim C As New Class1
  Dim O As Object
  Console.Show
  Console.WriteLine "F: " & F
  Console.WriteLine "F(1): " & F(1)
  Console.WriteLine "F(Null): " & F(Null)
  Console.WriteLine "G: " & G
  Console.WriteLine "G(): " & G()
  Console.WriteLine "H: " & H
  Console.WriteLine "H(V:=2): " & H(V:=2)
  Console.WriteLine "E: " & E
  Console.WriteLine "E(, 3): " & E(, 3)
  Console.WriteLine "T: " & T
  Console.WriteLine "Mod2.Both: " & Mod2.Both
  Console.WriteLine "Both(, 5): " & Both(, 5)
  Console.WriteLine "Mod2.Typed: " & Mod2.Typed
  Console.WriteLine "C.Both: " & C.Both
  Console.WriteLine "C.Both(4): " & C.Both(4)
  Set O = C
  Console.WriteLine "O.Both: " & O.Both
  Console.WriteLine "O.Both(7): " & O.Both(7)
  Mod2.Run
  Mod2.Run "given"
End Sub

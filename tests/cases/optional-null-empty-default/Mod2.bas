Attribute VB_Name = "Mod2"
' Null and Empty defaults of another module's procedures, called from Program.bas.
Option Explicit

Public Function Both(Optional N As Variant = Null, Optional M = Empty) As String
  Both = IsNull(N) & " " & VarType(N) & " " & IsEmpty(M) & " " & VarType(M)
End Function

Public Function Typed(Optional L As Long = Empty, Optional S As String = Empty) As String
  Typed = L & " [" & S & "]"
End Function

Public Sub Run(Optional V As Variant = Null)
  Console.WriteLine "Run: " & IsNull(V) & " " & VarType(V)
End Sub

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Class1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class whose method has Null and Empty defaults, called from Program.bas early and late.
Option Explicit

Public Function Both(Optional N As Variant = Null, Optional M = Empty) As String
  Both = IsNull(N) & " " & VarType(N) & " " & IsEmpty(M) & " " & VarType(M)
End Function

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
Private Type TK
  N As Integer
  P As TP
End Type
Private K As TK
Public Function Run() As String
  K.P.S = "class"
  K.N = 2
  Run = K.P.S & " " & CStr(Len(K))
End Function

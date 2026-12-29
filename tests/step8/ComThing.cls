VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ComThing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Name As String
Public Any1 As Variant

Public Property Get Value() As String
Attribute Value.VB_UserMemId = 0
    Value = "value of " & Name
End Property
Public Function Twice(ByVal N As Long) As Long
    Twice = N * 2
End Function
Public Property Get Cell(ByVal I As Long) As String
    Cell = "cell " & I
End Property
Public Function Self() As Object
    Set Self = Me
End Function
Public Sub Fail(ByVal N As Long)
    Err.Raise N, "Src", "my text"
End Sub
Public Function Opt(ByVal A As Long, Optional ByVal B As Long = 5, Optional C As Variant) As String
    Opt = A & "," & B & "," & IsMissing(C) & ";"
End Function
Public Function Many(ParamArray P() As Variant) As String
    Dim i As Long
    For i = 0 To UBound(P): Many = Many & TypeName(P(i)) & " ": Next
End Function
Public Function Kind(V As Variant) As String
    Kind = TypeName(V) & "/" & VarType(V) & " "
End Function

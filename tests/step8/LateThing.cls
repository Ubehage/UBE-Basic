VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "LateThing"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Name As String
Public Number As Long
Public Any1 As Variant
Public Child As Object
Public Other As LateThing
Public List As Collection
Private mV As Variant
Private mP(0 To 9) As Long
Private mObj As Object
Private mRO As Long

Public Property Get Value() As Variant
Attribute Value.VB_UserMemId = 0
    If IsObject(mV) Then Set Value = mV Else Value = mV
End Property
Public Property Let Value(ByVal V As Variant)
    mV = V
End Property
Public Property Set Value(ByVal V As Variant)
    Set mV = V
End Property

Public Property Get Cell(ByVal I As Long) As Long
    Cell = mP(I)
End Property
Public Property Let Cell(ByVal I As Long, ByVal V As Long)
    mP(I) = V
End Property

Public Property Get ReadOnly() As Long
    ReadOnly = 77
End Property
Public Property Let WriteOnly(ByVal V As Long)
    mRO = V
End Property
Public Property Set OnlySet(ByVal V As Object)
    Set mObj = V
End Property
Public Property Get Maker() As LateThing
    Set Maker = Me
End Property

Public Sub Nop()
End Sub
Public Function Twice(ByVal X As Long) As Long
    Twice = X * 2
End Function
Public Function TwiceI(ByVal X As Integer) As Integer
    TwiceI = X * 2
End Function
Public Function TwiceD(ByVal X As Double) As Double
    TwiceD = X * 2
End Function
Public Sub IncL(X As Long)
    X = X + 1
End Sub
Public Sub IncI(X As Integer)
    X = X + 1
End Sub
Public Sub IncV(X As Variant)
    X = X + 1
End Sub
Public Sub AddS(X As String)
    X = X & "!"
End Sub
Public Sub TakeObj(X As Object)
    Set X = Nothing
End Sub
Public Sub TakeThing(X As LateThing)
    Set X = New LateThing
    X.Name = "made"
End Sub
Public Sub TakeByVal(ByVal X As LateThing)
    If X Is Nothing Then Name = "nothing" Else Name = "got " & X.Name
End Sub
Public Function Kind(X As Variant) As String
    Kind = TypeName(X) & "/" & VarType(X)
End Function
Public Function KindV(ByVal X As Variant) As String
    KindV = TypeName(X) & "/" & VarType(X)
End Function
Public Function Opt(ByVal A As Long, Optional ByVal B As Long = 5, Optional ByVal C As String = "c", Optional D As Variant) As String
    Opt = A & "," & B & "," & C & "," & IsMissing(D)
End Function
Public Function Many(ByVal A As Long, ParamArray P() As Variant) As String
    Dim i As Long
    Many = A & ":" & UBound(P)
    For i = 0 To UBound(P)
        Many = Many & " " & TypeName(P(i))
    Next
    If UBound(P) >= 0 Then P(0) = 99
End Function
Public Function Arr() As Variant
    Arr = Array(10, 20, 30)
End Function
Public Function LArr() As Long()
    Dim a(0 To 2) As Long
    a(1) = 21
    LArr = a
End Function
Public Sub FillArr(A() As Long)
    A(0) = 123
End Sub
Public Function Fail(ByVal N As Long) As Long
    Err.Raise N, "Src", "my text"
End Function
Public Function Div(ByVal N As Long) As Long
    Div = 1 \ N
End Function
Public Function Gets() As Object
    Set Gets = Me
End Function
Public Function Self(ByVal S As String) As Object
    Name = Name & S
    Set Self = Me
End Function
Friend Function Hidden() As Long
    Hidden = 1
End Function
Private Function Inner() As Long
    Inner = 1
End Function
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    If Not List Is Nothing Then Set NewEnum = List.[_NewEnum]
End Function

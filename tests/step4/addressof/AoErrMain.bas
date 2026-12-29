Attribute VB_Name = "AoErrMain"
Option Explicit
' Step 4.10: AddressOf errors (compiler/DESIGN.md "AddressOf"). Only a procedure's first error is
' reported, so each case is a Sub of its own.

Private Type HasStr
    S As String
End Type

Private Type Plain
    N As Long
    M As Integer
End Type

#If Win32 Then
Private Declare Sub Sleep Lib "kernel32" (ByVal Ms As Long)
#Else
Private Declare Function Sleep Lib "libc.so.6" Alias "usleep" (ByVal Us As Long) As Long
#End If

Private Function GoodLong(ByVal A As Long, B As Integer, C As Plain, ByVal D As LongLong, E As Boolean, ByVal F As Byte) As Long
End Function
Private Function GivesString() As String
End Function
Private Function GivesObject() As AoCls
End Function
Private Function TakesString(ByVal S As String) As Long
End Function
Private Function TakesStringRef(S As String) As Long
End Function
Private Function TakesObject(ByVal O As AoCls) As Long
End Function
Private Function TakesArray(A() As Long) As Long
End Function
Private Function TakesStrType(T As HasStr) As Long
End Function
Private Function TakesDouble(ByVal D As Double) As Long
End Function
Private Property Get Value() As Long
End Property
Private Property Let Value(ByVal V As Long)
End Property

Sub Main()
    Dim p As LongPtr
    p = AddressOf GoodLong
    p = AddressOf Value
    p = AddressOf AoErrMain.GoodLong
    p = AddressOf AoOther.Twice
End Sub

Private Sub E1()
    Dim p As LongPtr
    p = AddressOf Nope
End Sub
Private Sub E2()
    Dim p As LongPtr
    p = AddressOf NoModule.Nope
End Sub
Private Sub E3()
    Dim p As LongPtr
    p = AddressOf AoOther.Nope
End Sub
Private Sub E4()
    Dim p As LongPtr
    p = AddressOf AoOther.Hidden
End Sub
Private Sub E5()
    Dim p As LongPtr
    p = AddressOf Hidden
End Sub
Private Sub E6()
    Dim p As LongPtr
    p = AddressOf Twice
End Sub
Private Sub E7()
    Dim p As LongPtr
    p = AddressOf AoCls.M
End Sub
Private Sub E8()
    Dim p As LongPtr
    p = AddressOf Sleep
End Sub
Private Sub E9()
    Dim p As LongPtr
    p = AddressOf GivesString
End Sub
Private Sub E10()
    Dim p As LongPtr
    p = AddressOf GivesObject
End Sub
Private Sub E11()
    Dim p As LongPtr
    p = AddressOf TakesString
End Sub
Private Sub E12()
    Dim p As LongPtr
    p = AddressOf TakesStringRef
End Sub
Private Sub E13()
    Dim p As LongPtr
    p = AddressOf TakesObject
End Sub
Private Sub E14()
    Dim p As LongPtr
    p = AddressOf TakesArray
End Sub
Private Sub E15()
    Dim p As LongPtr
    p = AddressOf TakesStrType
End Sub
Private Sub E17()
    Dim n As Long
    n = AddressOf GoodLong
End Sub
Private Sub E18()
    Dim n As Integer
    n = AddressOf GoodLong
End Sub
Private Sub E19()
    Dim b As Boolean
    b = AddressOf GoodLong
End Sub
Private Sub E20()
    Dim n As Long
    n = CLng(AddressOf GoodLong)
End Sub
Private Sub E22()
    Dim p As LongPtr
    p = AddressOf Len
End Sub
Private Sub E23()
    Dim p As LongPtr
    p = AddressOf AoErrMain
End Sub

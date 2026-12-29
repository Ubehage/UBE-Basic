Attribute VB_Name = "NamesMain"
' What the Immediate window knows besides variables and procedures: New, TypeOf, As New, With, Declares; and several statements on one line.
Option Explicit
#If Linux Then
Private Declare Function AbsOf Lib "libc.so.6" Alias "abs" (ByVal Number As Long) As Long
Private Declare Function TextLength Lib "libc.so.6" Alias "strlen" (ByVal Text As String) As LongPtr
Private Declare Function LengthAt Lib "libc.so.6" Alias "strlen" (ByVal Text As Any) As LongPtr
Private Declare Sub CopyBytes Lib "libc.so.6" Alias "memmove" (Target As Any, Source As Any, ByVal Bytes As LongPtr)
#Else
Private Declare Function AbsOf Lib "msvcrt" Alias "abs" (ByVal Number As Long) As Long
Private Declare Function TextLength Lib "msvcrt" Alias "strlen" (ByVal Text As String) As LongPtr
Private Declare Function LengthAt Lib "msvcrt" Alias "strlen" (ByVal Text As Any) As LongPtr
Private Declare Sub CopyBytes Lib "msvcrt" Alias "memmove" (Target As Any, Source As Any, ByVal Bytes As LongPtr)
#End If

Private Type Pair
    A As Long
    B As String
End Type

Private Shared As New Thing

Public Sub Main()
    Dim one As New Thing, many(1 To 3) As New Thing, p As Pair, n As Long, m As Long, any1 As Object
    n = 1: n = n + 1: n = n * 10
    If n > 5 Then n = n + 1: n = n + 2 Else n = 0
    For m = 1 To 2: n = n + m: Next: n = 5
    p.A = 4: p.B = "four"
    With one
        .Number = 3
        With p
            .A = .A + 1
        End With
        .Keep "a word", "first"
        n = .Number
    End With
    Set any1 = one
    With any1
        n = .Twice
    End With
    CopyBytes n, AbsOf(-7), 4
    Debug.Print n; TextLength("four"); LengthAt("seven77")
End Sub

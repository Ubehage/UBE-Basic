Attribute VB_Name = "ParamMain"
' Parameters that have the name of a function (owner, 2026-12-29): the function where only that can be meant, else the nearest definition, the
' parameter. Functions of VB6, of the library and of the program; Subs, Functions, Properties, events and Declares.
Option Explicit
Private Type Pair
    A As Long
    B As Long
End Type
Private Good As Long
Private Wrong As Long
#If Linux Then
Private Declare Function Length Lib "libc.so.6" Alias "strlen" (ByVal Left As String) As Long
#Else
Private Declare Function Length Lib "kernel32" Alias "lstrlenA" (ByVal Left As String) As Long
#End If

Private Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Expected As Variant)
    If CStr(Got) = CStr(Expected) Then
        Good = Good + 1
    Else
        Wrong = Wrong + 1
        Debug.Print "WRONG " & What & ": " & Got & " instead of " & Expected
        Console.WriteLine "WRONG " & What & ": " & Got & " instead of " & Expected
    End If
End Sub

Private Function Doubled(ByVal N As Long) As Long
    Doubled = N * 2
End Function

Private Function NewHolder() As Holder
    Set NewHolder = New Holder
    NewHolder.Part(4) = "whole"
End Function

' ---- only the function can be meant

Private Function OfNumber(ByVal Left As Single, a As String) As String
    OfNumber = Left(a, 3) & Left & Left$(a, 1) & Left(Left(a, 2), 1)
End Function

Private Sub OfRef(Left As Long, a As String)
    Left = Left + Len(Left(a, 2))
    If Left(a, 1) = "B" Then Left = Left * 10
End Sub

Private Function OfText(ByVal Mid As String, ByVal Trim As String) As String
    OfText = Mid(Mid, 2, 2) & Trim(Trim) & Mid$(Mid, 1, 1)
End Function

' (The owner's example, where Left is a number.)
Private Function OfTest(a As String, ByVal Left As Long) As Boolean
    OfTest = Left(a, 3) = "Bas" And Left = 7
End Function

Private Function OfOwn(ByVal Doubled As Long, ByVal NewHolder As Boolean) As String
    Dim h As Holder
    Set h = NewHolder()
    OfOwn = Doubled(Doubled + 1) & Doubled & NewHolder.Part(2) & NewHolder & h.Part(1)
End Function

Private Function OfBounds(LBound() As Long, ByVal UBound As Long) As String
    OfBounds = UBound(LBound) & UBound & LBound(1)
End Function

Private Function OfSuffix(ByVal Left As Variant, a As String) As String
    OfSuffix = Left$(a, 2) & Left
End Function

Private Function OfNames(ByVal Left As Variant, a As String) As String
    OfNames = Left(String:=a, Length:=2) & Left(1)
End Function

Private Function OfBlocks(ByVal Hex As Long, ByVal Abs As Long) As String
    Dim i As Long, s As String
    For i = Hex To Abs(-Hex - 1)
        Select Case Abs(-i)
        Case Hex: s = s & Hex(Hex + 10)
        Case Is > Hex: s = s & "." & Hex
        End Select
    Next
    Do While Hex < 12
        Hex = Hex + 1
        With New Holder
            .Part(Hex) = Hex(Hex)
            s = s & .Part(1)
        End With
    Loop
    OfBlocks = s & Abs
End Function

Private Function OfOptional(Optional ByVal Len1 As Long = 3, Optional ByVal Right As Long = 2) As String
    OfOptional = Right("abcdef", Right) & Len1
End Function

' ---- in doubt: the nearest definition

Private Function InArray(Left() As String) As String
    InArray = Left(1) & Left(0)
End Function

Private Function InVariant(ByVal Left As Variant) As String
    InVariant = Left(1) & Left(0)
End Function

Private Function InObject(ByVal Left As Holder, ByVal Right As Object) As String
    InObject = Left(3) & Right(2)
End Function

Private Function InParams(ParamArray Mid() As Variant) As String
    InParams = Mid(1) & Mid(0)
    Mid(0) = "new"
End Function

Private Function InType(Left As Pair) As Long
    InType = Left.A * 10 + Left.B
End Function

Private Function Alone(ByVal Now As Long, ByVal Timer As String, ByVal Date1 As Long) As String
    Alone = Now & Timer
    Now = Now + 1
    Alone = Alone & Now
End Function

' (A Mid statement writes into the text, whatever else is called Mid.)
Private Function Written(ByVal Mid As Long, ByVal a As String) As String
    Mid(a, Mid, 1) = "X"
    Written = a & Mid
End Function

' ----

Sub Main()
    Dim s As String, n As Long, t(0 To 1) As String, k(1 To 4) As Long, h As New Holder, e As New Hearer, p As Pair, v As Variant
    Console.Show
    s = "Basic"
    Check "a number", OfNumber(1.5, s), "Bas" & 1.5 & "BB"
    n = 5: OfRef n, s
    Check "ByRef", n, 70
    OfRef Left:=n, a:=s
    Check "named, ByRef", n, 720
    Check "named", OfNumber(a:=s, Left:=2), "Bas2BB"
    Check "a text", OfText("word", " x "), "orxw"
    Check "a comparison", OfTest(s, 7) & OfTest(s, 8), "TrueFalse"
    Check "the program's own", OfOwn(4, True), "104whTruew"
    k(1) = 9
    Check "bounds", OfBounds(k, 6), "469"
    Check "a type character", OfSuffix("v", s), "Bav"
    Check "names of arguments", OfNames(Array("zero", "one"), s), "Baone"
    Check "in blocks", OfBlocks(10, 1), "14.10BC1"
    Check "Optional", OfOptional() & OfOptional(Right:=1), "ef3f3"
    t(0) = "zero": t(1) = "one"
    Check "an array", InArray(t), "onezero"
    Check "a Variant", InVariant(Array("zero", "one")), "onezero"
    h.Part(5) = "holder"
    Check "an object", InObject(h, h), "holho"
    v = 1
    Check "a ParamArray", InParams(v, 2) & v, "21new"
    p.A = 4: p.B = 2
    Check "a Type", InType(p), 42
    Check "alone", Alone(1, "t", 0), "1t2"
    Check "the Mid statement", Written(2, "abc"), "aXc2"
    Set e.Of1 = h
    h.Move 6, "text"
    Check "an event", e.Heard & " " & h.At, "6extxyb 7"
    Check "a function of the class", h.UseTwice(3), 9
    Check "a Declare", Length("four") & Length(Left:="four"), "44"
    Console.WriteLine Good & " good, " & Wrong & " wrong"
End Sub

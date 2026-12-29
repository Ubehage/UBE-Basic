Attribute VB_Name = "StrErrors"
Option Explicit
' Step 3.4: what the compiler refuses in the Strings functions, the Mid statement and the conversions.
' One error in each procedure: build it and compare with StrErrors.txt.

Private Type Pair
    A As Long
End Type

Private Type Named
    A As Long
    S As String
End Type

Function Text() As String
    Text = "abc"
End Function

Sub Main()
End Sub

Sub LenArray()
    Dim a() As Long, ll As LongLong
    ll = Len(a)
End Sub

Sub LenBObject()
    Dim e As ErrObject, ll As LongLong
    ll = LenB(e)
End Sub

Sub LenTwo()
    Dim s As String, ll As LongLong
    ll = Len(s, 1)
End Sub

Sub MidCall()
    Mid(Text(), 1) = "x"
End Sub

Sub MidNumber()
    Dim n As Long
    Mid(n, 1) = "x"
End Sub

Sub MidMember()
    Dim p As Pair
    Mid(p.A, 1) = "x"
End Sub

Sub MidBStatement()
    Dim s As String
    MidB(s, 1) = "x"
End Sub

Sub MidOne()
    Dim s As String
    Mid(s) = "x"
End Sub

Sub MidFour()
    Dim s As String
    Mid(s, 1, 2, 3) = "x"
End Sub

Sub InStrCompare()
    Dim ll As LongLong
    ll = InStr(1, "a", "b", 1)
End Sub

Sub InStrOne()
    Dim ll As LongLong
    ll = InStr("a")
End Sub

Sub StringOne()
    Dim s As String
    s = String$(3)
End Sub

Sub LeftOne()
    Dim s As String
    s = Left$(s)
End Sub

Sub ChrType()
    Dim s As String, p As Pair
    s = Chr$(p)
End Sub

Sub StringType()
    Dim s As String, p As Pair
    s = String$(2, p)
End Sub

Sub LSetHoldsText()
    Dim r As Pair, q As Named
    LSet r = q
End Sub

Sub RSetType()
    Dim r As Pair, q As Pair
    RSet r = q
End Sub

Sub LSetNumber()
    Dim n As Long
    LSet n = "abc"
End Sub

Sub LSetTypeFromNumber()
    Dim r As Pair
    LSet r = 5
End Sub

Sub LSetCall()
    LSet Text() = "x"
End Sub

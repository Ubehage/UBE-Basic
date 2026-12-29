Attribute VB_Name = "Use"
' What a bare program cannot do: every procedure here has one error (Use.txt), but for Main and Fine.
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long
Private mAny(1 To 4) As Long

Public Sub Main()
    Fine
End Sub

Private Sub Fine()
    Dim n As Long, d As Double, c As Currency
    d = 2 ^ n + Abs(d) + Sqr(d) + CDbl(c) + Round(d) + Int(d)
    n = CLng(d) + CInt(c) + Len("abc") + LBound(mAny)
    Debug.Print n
    Error 5
End Sub

Private Sub Case1(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Dim s As String
    n = 1
End Sub

Private Sub Case2(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Dim v
    n = 1
End Sub

Private Sub Case3(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Static t As String
    n = 1
End Sub

Private Sub Case4(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Dim a() As Byte
    n = 1
End Sub

Private Sub Case5(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = GetTickCount()
End Sub

Private Sub Case7(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Print n
End Sub

Private Sub Case8(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    MsgBox "no"
End Sub

Private Sub Case9(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = Len(CStr(n))
End Sub

Private Sub Case10(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = Asc(Chr$(n))
End Sub

Private Sub Case11(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    If "a" & n = "a1" Then n = 1
End Sub

Private Sub Case12(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    d = Sin(d)
End Sub

Private Sub Case13(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    d = Exp(d)
End Sub

Private Sub Case14(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    d = d ^ 1.5
End Sub

Private Sub Case15(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    d = Rnd
End Sub

Private Sub Case16(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    d = Round(d, 2)
End Sub

Private Sub Case17(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    d = Val("12")
End Sub

Private Sub Case18(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    d = Timer
End Sub

Private Sub Case19(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    x = d
End Sub

Private Sub Case20(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = "12"
End Sub

Private Sub Case21(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Open "a" For Input As #1
End Sub

Private Sub Case22(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Close #1
End Sub

Private Sub Case23(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    GoSub Part
    Exit Sub
Part:
    Return
End Sub

Private Sub Case24(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    DoEvents
End Sub

Private Sub Case25(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Err.Raise 5
End Sub

Private Sub Case26(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = Err.Number
End Sub

Private Sub Case27(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    On Error GoTo Wrong
    Exit Sub
Wrong:
    Resume Next
End Sub

Private Sub Case28(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    On Error Resume Next
End Sub

Private Sub Case29(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    For x = 1 To 3
    n = n + 1
    Next
End Sub

Private Sub Case30(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    ReDim mAny(1 To 5)
End Sub

Private Sub Case31(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Dim c As New Collection
End Sub

Private Sub Case32(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = App.Major
End Sub

Private Sub Case33(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    If TypeName(n) = "Long" Then n = 1
End Sub

Private Sub Case34(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Load n
End Sub

Private Sub Case35(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Dim l As Long128
    l = "5"
End Sub

Private Sub Case36(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = FreeFile
End Sub

Private Sub Case37(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    Mid$("abc", 1) = "x"
End Sub

Private Sub Case38(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = Now
End Sub

Private Sub Case39(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    SyncLock n
    n = 1
    End SyncLock
End Sub

Private Sub Case40(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = Shell("x")
End Sub

Private Sub Case41(ByRef n As Long, ByRef d As Double, ByRef x As Decimal)
    n = Array(1, 2)(0)
End Sub

Attribute VB_Name = "QualMain"
Option Explicit
Option Base 1
' VBA., VBRUN. and the project's name before other names. VB6 compiles it too (vb6-lang/measure/m125-qualifiers).

Private Const FROM_LIB As Long = VBA.vbYes + VBRUN.vbLogToNT
Private Kept As VBA.Collection
Private Answer As VBA.VbMsgBoxResult

Private Sub Out(ByVal T As String)
#If UBE Then
    Console.WriteLine T
#Else
    Print #1, T
#End If
End Sub

Private Function Left(ByVal T As String, ByVal N As Long) As String
    Left = "own Left"
End Function

Public Function Count() As Long
    Count = 7
End Function

Sub Main()
#If UBE Then
    Console.Show
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Dim c As VBA.Collection, r As Qualifiers.Pair, k As Qualifiers.Kind, v As Variant, o As Collection
    Out Left("text", 2) & ", " & VBA.Left("text", 2) & ", " & VBA.Left$("text", 3) & ", " & VBA.Strings.Left("text", 1)
    Out VBA.Trim$("  x ") & " " & VBA.Mid$("abcdef", 2, 3) & " " & vba.UCase$("small")
    Out VBA.Len("abc") & " " & VBA.CStr(1.5) & " " & VBA.CLng("12") & " " & VBA.Conversion.Val("3x") & " " & VBA.Math.Abs(-4) & " " & VBA.IIf(True, 1, 2)
    Out VBA.vbCr & "|" & VBA.Constants.vbTab & "|" & VBA.VbDayOfWeek.vbMonday & " " & FROM_LIB
    Set c = New VBA.Collection
    c.Add 5, "five"
    VBA.Err.Clear
    Out c.Count & " " & c("five") & " " & (TypeOf c Is VBA.Collection) & " " & VBA.TypeName(c)
    Set Kept = New Collection
    Set o = Kept
    Answer = VBA.vbNo
    Out Answer & " " & Kept.Count
    v = Array(1, 2)
    Out LBound(v) & " " & UBound(v)
    v = VBA.Array(1, 2)
    Out LBound(v) & " " & UBound(v)
    Qualifiers.QualOther.Total = 3
    Qualifiers.Total = Qualifiers.Total + 1
    QUALIFIERS.QualOther.Twice Qualifiers.Total
    Out Qualifiers.QualOther.Total & " " & Total & " " & Qualifiers.Sum(1, 2) & " " & Qualifiers.Kind.kSecond & " " & Qualifiers.kSecond
    r.X = 4
    k = Qualifiers.QualOther.Kind.kThird
    Out r.X & " " & k
    Dim n As Long, t As VbVarType
    t = VarType(1.5)
    Out t & " " & (t = VBA.VbVarType.vbDouble) & " " & vbArray + vbVariant & " " & Asc(vbBack) & Asc(vbFormFeed) & Asc(VBA.vbVerticalTab)
    n = Qualifiers.Count
    Out "" & n & " " & VB.App.Major
    VBA.Randomize
    VBA.DoEvents
    If VBA.Len(VBA.Date$) = 10 And VBA.Timer > 0 Then Out "date " & VBA.Year(VBA.DateSerial(2000, 1, 1))
#If UBE Then
#Else
    Close #1
#End If
End Sub

Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Dim V As Variant
  Dim D As Date
  On Error Resume Next
  Console.Show
  Console.WriteLine "mid " & Mid(Start:=2, String:="xyz")
  Console.WriteLine "mid$ " & Mid$(Length:=1, String:="xyz", Start:=2)
  Console.WriteLine "mid in order " & Mid$("xyz", Length:=1, Start:=2)
  Console.WriteLine "left " & Left$(Length:=2, String:="xyz")
  Console.WriteLine "right " & Right(String:="xyz", Length:=1)
  Console.WriteLine "split " & Join(Split(Limit:=2, Expression:="a,b,c", Delimiter:=","), "|")
  Console.WriteLine "split2 " & Join(Split(Expression:="a b c", Limit:=2), "|")
  Console.WriteLine "split3 " & Join(Split("a;b;c", Delimiter:=";"), "|")
  Console.WriteLine "join " & Join(Delimiter:="-", SourceArray:=Split("a b"))
  Console.WriteLine "format " & Format(Format:="0.00", Expression:=1.5)
  Console.WriteLine "format2 " & Format$(Expression:=2.25)
  Console.WriteLine "format3 " & Format(Expression:=#1/7/2001#, Format:="ww", FirstDayOfWeek:=vbMonday)
  D = DateSerial(Day:=3, Month:=2, Year:=2001)
  Console.WriteLine "dateserial " & CStr(Year(Date:=D)) & " " & CStr(Month(Date:=D)) & " " & CStr(Day(Date:=D))
  Console.WriteLine "timeserial " & CStr(Hour(Time:=TimeSerial(Second:=5, Minute:=4, Hour:=3))) & " " & CStr(Minute(Time:=TimeSerial(3, 4, 5)))
  Console.WriteLine "dateadd " & CStr(Day(DateAdd(Number:=2, Date:=D, Interval:="d")))
  Console.WriteLine "datediff " & CStr(DateDiff(Date2:=#1/10/2001#, Date1:=#1/1/2001#, Interval:="d"))
  Console.WriteLine "datepart " & CStr(DatePart(Date:=#1/10/2001#, Interval:="d"))
  Console.WriteLine "weekday " & CStr(Weekday(FirstDayOfWeek:=vbMonday, Date:=#1/7/2001#))
  Console.WriteLine "weekdayname " & WeekdayName(Abbreviate:=True, Weekday:=1)
  Console.WriteLine "monthname " & MonthName(Month:=2)
  Console.WriteLine "replace " & Replace(Replace:="Q", Find:="b", Expression:="abcb", Count:=1)
  Console.WriteLine "replace start " & Replace(Expression:="abcbb", Find:="b", Replace:="X", Start:=3)
  Console.WriteLine "replace compare " & Replace(Expression:="abcbb", Find:="b", Replace:="X", Compare:=vbBinaryCompare)
  Console.WriteLine "replace gap " & Replace("abcbb", "b", "X", , 2)
  Console.WriteLine "replace gaps " & Replace("abcbb", "b", "X", , , vbBinaryCompare)
  Console.WriteLine "instrrev " & CStr(InStrRev(StringMatch:="b", StringCheck:="abcb"))
  Console.WriteLine "instrrev start " & CStr(InStrRev(StringMatch:="b", StringCheck:="abcb", Start:=3))
  Console.WriteLine "instrrev compare " & CStr(InStrRev(StringCheck:="abcb", StringMatch:="b", Compare:=vbBinaryCompare))
  Console.WriteLine "instrrev gap " & CStr(InStrRev("abcb", "b", , vbBinaryCompare))
  Console.WriteLine "chr " & Chr$(CharCode:=65) & ChrW(CharCode:=66) & Chr(CharCode:=67)
  Console.WriteLine "asc " & CStr(Asc(String:="A")) & " " & CStr(AscW(String:="B"))
  Console.WriteLine "string " & String$(Character:="x", Number:=3) & String(Number:=2, Character:=65)
  Console.WriteLine "space " & Space$(Number:=2) & "|"
  Console.WriteLine "case " & UCase$(String:="ab") & LCase(String:="CD")
  Console.WriteLine "trim [" & Trim$(String:=" a ") & "][" & LTrim(String:=" b ") & "][" & RTrim$(String:=" c ") & "]"
  Console.WriteLine "strreverse " & StrReverse(Expression:="abc")
  Console.WriteLine "hex " & Hex$(Number:=255) & " " & Hex(Number:=16)
  Console.WriteLine "oct " & Oct$(Number:=8)
  Console.WriteLine "str [" & Str$(Number:=5) & "]"
  Console.WriteLine "val " & CStr(Val(String:="12abc"))
  Console.WriteLine "iif " & CStr(IIf(FalsePart:=1, TruePart:=2, Expression:=True))
  Console.WriteLine "round " & CStr(Round(Number:=2.5)) & " " & CStr(Round(NumDigitsAfterDecimal:=0, Number:=3.5))
  Console.WriteLine "math " & CStr(Sqr(Number:=16)) & " " & CStr(Exp(Number:=0)) & " " & CStr(Log(Number:=1)) & " " & CStr(Sin(Number:=0)) & " " & CStr(Cos(Number:=0)) & " " & CStr(Tan(Number:=0)) & " " & CStr(Atn(Number:=0))
  Console.WriteLine "environ " & CStr(Len(Environ(Expression:="PATH")) > 0)
  V = Null
  Console.WriteLine "is " & CStr(IsNull(Expression:=V)) & " " & CStr(IsEmpty(Expression:=V)) & " " & CStr(IsNumeric(Expression:="12")) & " " & CStr(IsDate(Expression:="2001-02-03"))
  Console.WriteLine "vartype " & CStr(VarType(VarName:=V)) & " " & TypeName(VarName:=V)
  Console.WriteLine "datevalue " & CStr(Year(DateValue(Date:="2001-02-03"))) & " " & CStr(Hour(TimeValue(Time:="04:05:06")))
  Randomize Number:=1
  Console.WriteLine "rnd " & CStr(Rnd(Number:=-1) = Rnd(-1))
  Console.WriteLine "done"
End Sub

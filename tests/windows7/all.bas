'For tests/windows7: one program that pulls in as much of the library and the start-up code as it can (callbacks
'on the main thread and on a thread of its own, files, Variants, Decimals, dates, text, Peek and Poke, errors, colour).
Option Explicit

Private Declare Function EnumWindows Lib "user32" (ByVal F As LongPtr, ByVal P As LongPtr) As Long
Private Declare Function CreateThread Lib "kernel32" (ByVal Security As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByVal ThreadId As LongPtr) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

Private Windows As Long
Private ThreadText As String

Public Function CountWindow(ByVal H As LongPtr, ByVal P As LongPtr) As Long
  Windows = (Windows + 1)
  CountWindow = 1
End Function

Private Function Worker(ByVal Param As LongPtr) As LongPtr
  Dim V As Variant
  V = "thread " & CStr(Param)
  ThreadText = V & " " & Format(1234.5, "0.00")
  Worker = 0
End Function

Sub Main()
  Dim F As Integer
  Dim S As String
  Dim V As Variant
  Dim W As Variant
  Dim D As Variant
  Dim L As Long
  Dim T As LongPtr
  Dim Parts() As String
  Console.Show
  Console.WriteLine "start " & Command$
  'Callbacks on the main thread and on a thread of its own.
  Call EnumWindows(AddressOf CountWindow, 0)
  Console.WriteLine "windows " & CStr(Windows > 0)
  T = CreateThread(0, 0, AddressOf Worker, 7, 0, 0)
  Call WaitForSingleObject(T, 10000)
  Call CloseHandle(T)
  Console.WriteLine ThreadText
  'Files.
  F = FreeFile
  Open "all-test.txt" For Output As #F
  Print #F, "line one"
  Print #F, "line two"
  Close #F
  F = FreeFile
  Open "all-test.txt" For Input As #F
  Line Input #F, S
  Console.WriteLine "file " & S & " " & CStr(LOF(F))
  Close #F
  'Variants, Decimals, dates, text.
  V = 1.5
  W = "2"
  Console.WriteLine "variant " & CStr(V + W) & " " & TypeName(V * W)
  D = CDec("12345678901234567890.123")
  Console.WriteLine "decimal " & CStr(D * 2)
  Console.WriteLine "date " & Format(DateSerial(2026, 12, 25), "yyyy-mm-dd") & " " & MonthName(3) & " " & CStr(Year(Now) > 2000)
  Parts = Split("a,b,c", ",")
  Console.WriteLine "split " & CStr(UBound(Parts)) & " " & Join(Parts, "+") & " " & CStr(StrComp("abc", "ABC", vbTextCompare)) & " " & Replace("hello", "l", "L")
  Console.WriteLine "math " & CStr(Sqr(2) > 1.41) & " " & CStr(Round(2.5)) & " " & Hex$(255) & " " & CStr(Len(Environ$("SystemRoot")) > 0)
  'Peek and Poke, with a fault caught.
  L = 5
  PokeLong VarPtr(L), 9
  Console.WriteLine "peek " & CStr(PeekLong(VarPtr(L)))
  'Errors.
  On Error Resume Next
  Err.Raise 11
  Console.WriteLine "error " & CStr(Err.Number) & " " & Err.Description
  Err.Clear
  L = CLng("x")
  Console.WriteLine "error " & CStr(Err.Number)
  On Error GoTo 0
  Console.Color 10
  Console.WriteLine "colour"
  Console.Color 7
  Console.WriteLine "end"
End Sub

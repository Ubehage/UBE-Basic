Option Explicit
'Records in a Declare: Windows fills a STARTUPINFOW (a Long, then pointers after padding to 8 bytes, Longs,
'Integers, then handles) and a SYSTEMTIME (eight Integers). The handles of a started program's redirected
'output must read back as GetStdHandle's.

Private Type STARTUPINFOW
  cb As Long
  lpReserved As LongPtr
  lpDesktop As LongPtr
  lpTitle As LongPtr
  dwX As Long
  dwY As Long
  dwXSize As Long
  dwYSize As Long
  dwXCountChars As Long
  dwYCountChars As Long
  dwFillAttribute As Long
  dwFlags As Long
  wShowWindow As Integer
  cbReserved2 As Integer
  lpReserved2 As LongPtr
  hStdInput As LongPtr
  hStdOutput As LongPtr
  hStdError As LongPtr
End Type

Private Type SYSTEMTIME
  wYear As Integer
  wMonth As Integer
  wDayOfWeek As Integer
  wDay As Integer
  wHour As Integer
  wMinute As Integer
  wSecond As Integer
  wMilliseconds As Integer
End Type

Private Declare Sub GetStartupInfoW Lib "kernel32" (Info As STARTUPINFOW)
Private Declare Function GetStdHandle Lib "kernel32" (ByVal Which As Long) As LongPtr
Private Declare Function FileTimeToSystemTime Lib "kernel32" (Time As Currency, Parts As SYSTEMTIME) As Long

Function Main() As Long
  Console.Show
  Dim Info As STARTUPINFOW
  Dim Parts As SYSTEMTIME
  Dim Stamp As Currency
  Info.cb = LenB(Info)
  GetStartupInfoW Info
  Console.WriteLine "cb" & Str$(Info.cb) & ", uses std handles " & ((Info.dwFlags And 256) <> 0)
  Console.WriteLine "output same " & (Info.hStdOutput = GetStdHandle(-11))
  Console.WriteLine "error same " & (Info.hStdError = GetStdHandle(-12))
  'FILETIME 0 is 1601-01-01 00:00:00; 864000000000 (a day in 100 ns) as Currency is that / 10000.
  Stamp = 86400000@
  If FileTimeToSystemTime(Stamp, Parts) = 0 Then Main = 1
  Console.WriteLine "date" & Str$(Parts.wYear) & Str$(Parts.wMonth) & Str$(Parts.wDay) & Str$(Parts.wDayOfWeek) & Str$(Parts.wHour)
End Function

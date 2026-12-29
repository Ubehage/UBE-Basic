Attribute VB_Name = "Module1"
'PerThread and callbacks on other threads (T43, T42 part 2): each thread the system starts gets a context of its
'own when it first calls the program back (its own Err, LastError, stack limit and PerThread variables, all empty
'at first), kept until the thread ends; then what its PerThread variables hold is given back (its object ends).
'The main thread's values stay its own. CreateThread here; pthread_create on Linux (ModuleLinux.bas).
Option Explicit

Private Declare Function CreateThread Lib "kernel32" (ByVal Attributes As LongPtr, ByVal StackSize As LongPtr, ByVal Start As LongPtr, ByVal Param As LongPtr, ByVal Flags As Long, ByRef Id As Long) As LongPtr
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal Handle As LongPtr, ByVal Milliseconds As Long) As Long
Private Declare Function GetExitCodeThread Lib "kernel32" (ByVal Handle As LongPtr, ByRef Code As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal Handle As LongPtr) As Long

Private Sub RunThread(ByVal Param As Long, ByVal Name As String)
  Dim Handle As LongPtr
  Dim Id As Long
  Dim Code As Long
  Handle = CreateThread(0, 0, AddressOf Work, Param, 0, Id)
  Call WaitForSingleObject(Handle, 20000)
  Call GetExitCodeThread(Handle, Code)
  Call CloseHandle(Handle)
  Console.WriteLine Name & " " & Code & " seen " & Seen & " " & Report & " ended " & Ended
End Sub

Sub Main()
  Console.Show
  Count = 100
  Text = "main"
  Console.WriteLine "main " & Count & " " & Text & " " & Err.Number
  RunThread 7, "first"
  RunThread 9, "second"
  Console.WriteLine "main " & Count & " " & Text & " " & Err.Number & " " & LastError.Number
End Sub

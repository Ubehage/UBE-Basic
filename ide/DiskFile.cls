VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DiskFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the IDE knows of one file on the disk: what it read or wrote there last (ide/DESIGN.md "Files that somebody else changes").
Option Explicit

Public IsUnread As Boolean         ' IsOther could not read the file: whether somebody has changed it is not known, so it must not be written over
Private mPrint As String           ' length and check number of the bytes; "-": there was no file; "": nothing is known
Private mStamp As String           ' the file had it when its bytes were looked at: as long as it has, they are not read again

#If Linux Then
Private Declare Function CStat Lib "libc.so.6" Alias "stat" (ByVal Path As LongPtr, ByVal Buffer As LongPtr) As Long
Private Declare Function CSleep Lib "libc.so.6" Alias "usleep" (ByVal Microseconds As Long) As Long
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Private Declare Function GetFileAttributesExW Lib "kernel32" (ByVal Path As LongPtr, ByVal Level As Long, ByVal Buffer As LongPtr) As Long
#End If

' Reads the file: this is what the IDE has now. An error when it cannot be read.
Public Function Load(ByVal Path As String, ByRef Bytes() As Byte) As Long
    Dim s As String
    s = StampOf(Path)
    Load = ReadBytesFile(Path, Bytes)
    Has Bytes, Load
    mStamp = s
End Function

' The IDE has written these bytes.
Public Sub Has(ByRef Bytes() As Byte, ByVal Count As Long)
    mPrint = PrintOf(Bytes, Count)
    ' (the file is read once more when it is looked at the next time: somebody else may have written it since)
    mStamp = ""
End Sub

' The file as it is now is known, whatever it has.
Public Sub See(ByVal Path As String)
    Dim b() As Byte, n As Long
    On Error GoTo None
    If StampOf(Path) = "" Then mPrint = "-": mStamp = "": Exit Sub
    n = Load(Path, b)
None:
End Sub

' The file is another one than the IDE has read or written last, or it is gone. Fully: its bytes are compared, also when its time and length are as before.
Public Function IsOther(ByVal Path As String, ByVal Fully As Boolean) As Boolean
    Dim s As String, b() As Byte, n As Long
    IsUnread = False
    If mPrint = "" Then Exit Function
    s = StampOf(Path)
    If s = "" Then IsOther = (mPrint <> "-"): Exit Function
    If s = mStamp And Not Fully Then Exit Function
    ' (one that somebody writes just now is looked at again the next time)
    On Error GoTo Busy
    n = ReadBytesFile(Path, b)
    If PrintOf(b, n) = mPrint Then mStamp = s Else IsOther = True
    Exit Function
Busy:
    IsUnread = True
End Function

' Somebody may be writing the file just now: a moment until it is looked at again.
Public Sub Rest()
#If Linux Then
    Dim rc As Long
    rc = CSleep(100000)
#Else
    Sleep 100
#End If
End Sub

' For the list of a recovery.
Public Property Get Print1() As String
    Print1 = mPrint
End Property

Public Property Let Print1(ByVal Text As String)
    mPrint = Text
    mStamp = ""
End Property

Private Function PrintOf(ByRef Bytes() As Byte, ByVal Count As Long) As String
    Dim a As LongLong, b As LongLong, k As Long
    a = 1
    For k = 0 To Count - 1
        a = (a * 257 + Bytes(k)) Mod 2147483647
        b = (b * 65599 + Bytes(k) + 1) Mod 4294967291^
    Next
    PrintOf = Count & "." & a & "." & b
End Function

' "": there is no such file.
Private Function StampOf(ByVal Path As String) As String
    Dim n(0 To 63) As Long, rc As Long
#If Linux Then
    Dim a() As Byte
    a = CText(Path)
    If CStat(VarPtr(a(0)), VarPtr(n(0))) <> 0 Then Exit Function
    StampOf = n(2) & "." & n(12) & "." & n(13) & "." & n(22) & "." & n(24)
#Else
    If GetFileAttributesExW(StrPtr(Path), 0, VarPtr(n(0))) = 0 Then Exit Function
    StampOf = n(5) & "." & n(6) & "." & n(7) & "." & n(8)
#End If
End Function

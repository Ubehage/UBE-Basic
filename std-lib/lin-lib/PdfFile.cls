VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PdfFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A PDF file that is being written, object after object. It has no name: the system removes it as soon as nobody has it open, whatever becomes of the program.
Option Explicit

Private Declare Function COpen Lib "libc.so.6" Alias "open" (ByVal Path As LongPtr, ByVal Flags As Long, ByVal Mode As Long) As Long
Private Declare Function mkstemp Lib "libc.so.6" (ByVal Template As LongPtr) As Long
Private Declare Function unlink Lib "libc.so.6" (ByVal Path As LongPtr) As Long

Private mFile As LongLong         ' SysFiles' handle, -1 for none
Private mSize As LongLong         ' of the file
Private mOut As ByteList          ' what is not in the file yet
Private mBad As Boolean           ' something could not be written
Private mPlaces() As LongLong     ' where each object is, from 1 on
Private mCount As Long
Private mPack As Deflater
Private mStream As Long           ' the number of the object that says how long the stream is
Private mStart As LongLong

Private Sub Class_Initialize()
    mFile = -1
    ReDim mPlaces(0 To 63)
    Set mPack = New Deflater
End Sub

Private Sub Class_Terminate()
    If mFile >= 0 Then SysFileClose mFile
    BytesFree mOut
End Sub

Public Function Start() As Boolean
    Dim i As Long, folder As String
    For i = 0 To 2
        folder = Choose(i + 1, SysEnvironment("TMPDIR"), "/tmp", "/var/tmp")
        If folder <> "" Then If OpenIn(folder) Then Exit For
    Next
    If mFile < 0 Then Exit Function
    Text "%PDF-1.4" & vbLf & "%"
    BytesFour mOut, &HE2E3CFD3
    Text vbLf
    Start = True
End Function

Private Function OpenIn(ByVal Folder As String) As Boolean
    Dim p As LongLong, n As LongLong
    p = Utf8Of(Folder, n)
    mFile = COpen(p, &H490002, 384)                        ' O_TMPFILE, O_RDWR, O_CLOEXEC; only for this user
    MemFree p
    If mFile < 0 Then
        p = Utf8Of(Folder & "/ubeXXXXXX", n)               ' (a file system that cannot do that)
        mFile = mkstemp(p)
        If mFile >= 0 Then unlink p
        MemFree p
    End If
    OpenIn = mFile >= 0
End Function

Public Property Get Handle() As LongLong
    Handle = mFile
End Property

Public Property Get Size() As LongLong
    Size = mSize + mOut.Count
End Property

Public Property Get Bad() As Boolean
    Bad = mBad
End Property

Private Sub Flush()
    Dim done As LongLong
    If mOut.Count = 0 Then Exit Sub
    If SysFileWrite(mFile, mSize, mOut.At, mOut.Count, done) <> 0 Then mBad = True
    mSize = mSize + mOut.Count
    mOut.Count = 0
End Sub

' N bytes of the file from Place on go to Address.
Public Function ReadBack(ByVal Place As LongLong, ByVal N As LongLong, ByVal Address As LongLong) As Boolean
    Dim got As LongLong
    Flush
    If mBad Then Exit Function
    If SysFileRead(mFile, Place, Address, N, got) = 0 Then ReadBack = got = N
End Function

' ---------------------------------------------------------------- objects

' The number of an object that comes later.
Public Function NewId() As Long
    mCount = mCount + 1
    If mCount > UBound(mPlaces) Then ReDim Preserve mPlaces(0 To mCount * 2)
    NewId = mCount
End Function

Public Sub Begin(ByVal Id As Long)
    mPlaces(Id) = Size
    Text Id & " 0 obj" & vbLf
End Sub

Public Sub Finish()
    Text vbLf & "endobj" & vbLf
    If mOut.Count > 65536 Then Flush
End Sub

Public Sub Whole(ByVal Id As Long, ByVal What As String)
    Begin Id
    Text What
    Finish
End Sub

Public Sub Text(ByVal What As String)
    BytesText mOut, What
End Sub

Public Sub Bytes(B As ByteList)
    BytesCopy mOut, B.At, B.Count
    If mOut.Count > 65536 Then Flush
End Sub

' An object with a stream: Entries for its dictionary, then the bytes, which are packed.
Public Sub StreamBegin(ByVal Id As Long, ByVal Entries As String)
    Begin Id
    mStream = NewId()
    Text "<<" & Entries & "/Filter/FlateDecode/Length " & mStream & " 0 R>>stream" & vbLf
    mStart = Size
    mPack.Begin mOut
End Sub

Public Sub StreamBytes(ByVal Address As LongLong, ByVal N As LongLong)
    mPack.Feed Address, N, mOut
    If mOut.Count > 65536 Then Flush
End Sub

' Gives the place of the packed bytes; N: how many.
Public Function StreamEnd(ByRef N As LongLong) As LongLong
    mPack.Finish mOut
    StreamEnd = mStart
    N = Size - mStart
    Text vbLf & "endstream"
    Finish
    Whole mStream, CStr(N)
End Function

' The table of all objects and the end. False: the file could not be written.
Public Function Complete(ByVal Root As Long, ByVal Info As Long) As Boolean
    Dim i As Long, at As LongLong
    at = Size
    Text "xref" & vbLf & "0 " & mCount + 1 & vbLf & "0000000000 65535 f" & vbCrLf
    For i = 1 To mCount
        Text Right$("000000000" & mPlaces(i), 10) & " 00000 n" & vbCrLf
        If mOut.Count > 65536 Then Flush
    Next
    Text "trailer" & vbLf & "<</Size " & mCount + 1 & "/Root " & Root & " 0 R/Info " & Info & " 0 R>>" & vbLf & "startxref" & vbLf & at & vbLf & "%%EOF" & vbLf
    Flush
    Complete = Not mBad
End Function

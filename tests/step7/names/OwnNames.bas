Attribute VB_Name = "OwnNames"
' What the program has with the names of the library's things: a Type, Enums, constants, procedures and properties (README.md).
Option Explicit

Public Type Shape
    Sides As Long
    Name As String
End Type

' (many programs for VB6 have these two, for the 64 bits it lacks)
Public Type LongLong
    Low As Long
    High As Long
End Type

Public Enum LongPtr
    NoPointer = 7
End Enum

Public Enum Label
    lbWarm = 41
    lbCold
End Enum

Public Type Decimal
    Digits As String
End Type

Private mRed As Long
Private mAsm As Long

' a function of the library
Public Function Left(ByVal Steps As Long) As String
    Left = "own Left " & Steps
End Function

' a function that the compiler makes itself
Public Function UBound(ByVal Text As String) As String
    UBound = "own UBound " & Text
End Function

Public Function VarPtr(ByVal A As Long, ByVal B As Long) As Long
    VarPtr = A * B
End Function

Public Function AtomicAdd(ByVal A As String) As String
    AtomicAdd = A & "!"
End Function

' a number function whose result is no number
Public Function Round(ByVal Value As Long) As Variant
    Round = "round " & Value
End Function

' a constant of the library
Public Property Get vbRed() As Long
    vbRed = mRed
End Property

Public Property Let vbRed(ByVal Value As Long)
    mRed = Value * 2
End Property

Public Function vbCrLf() As String
    vbCrLf = "<line>"
End Function

' words that UBE has beside VB6's
Public Sub Asm()
    mAsm = mAsm + 1
End Sub

Public Function AsmCalls() As Long
    AsmCalls = mAsm
End Function

Public Sub SyncLock(ByVal Text As String)
    Console.WriteLine "own SyncLock " & Text
End Sub

' names of the library's inner procedures, which no program can know of
Public Function MemLong(ByVal A As Long) As Long
    MemLong = -A
End Function

Public Sub RaisePending()
    Console.WriteLine "own RaisePending"
End Sub

Public Sub MemCopy(ByVal Text As String)
    Console.WriteLine "own MemCopy " & Text
End Sub

Public Function StrToDouble(ByVal Text As String) As String
    StrToDouble = "own " & Text
End Function

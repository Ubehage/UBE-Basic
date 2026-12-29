Attribute VB_Name = "Module1"
'PerThread (T43; owner, 2026-12-18: "PerThread"): a module variable declared PerThread works as any module
'variable for the thread that uses it, and starts empty (0, "", Empty, Nothing). Here one thread: every kind of
'variable, read, written, passed ByRef, from another module (Public PerThread), holding an object that ends at the
'program's end. PerThread as a variable's own name (Private PerThread As Integer) is a plain variable.
Option Explicit

Private Type Pair
  Name As String
  Value As Long
End Type

Private PerThread Count As Long
Private PerThread Text As String, Values(1 To 3) As Double
Dim PerThread Mixed As Variant
Public PerThread Items() As String
Private PerThread Both As Pair
Private PerThread Big As LongLong, Tiny As Byte, Flag As Boolean, Money As Currency
Private PerThread Keeper As Class1
Private PerThread Made As New Class1
Private PerThread As Integer
Private Plain As Long

Private Sub AddOne(ByRef N As Long)
  N = N + 1
End Sub

Private Sub Bump()
  Count = Count + 10
  Text = Text & "b"
End Sub

Sub Main()
  Dim I As Long
  Console.Show
  Console.WriteLine "empty " & Count & " [" & Text & "] " & Values(2) & " " & VarType(Mixed) & " " & (Keeper Is Nothing) & " " & Big & " " & Tiny & " " & Flag & " " & Money & " [" & Both.Name & "] " & Both.Value
  Count = 5
  AddOne Count
  Bump
  Text = Text & "c"
  For I = 1 To 3
    Values(I) = I * 1.5
  Next I
  Mixed = "variant"
  Both.Name = "pair"
  Both.Value = 77
  Big = 1234567890123
  Tiny = 255
  Flag = True
  Money = 12
  PerThread = 3
  Plain = PerThread + 1
  Console.WriteLine "set " & Count & " " & Text & " " & Values(1) + Values(2) + Values(3) & " " & Mixed & " " & Both.Name & Both.Value & " " & Big & " " & Tiny & " " & Flag & " " & Money & " " & PerThread & " " & Plain
  FillItems
  Console.WriteLine "items " & UBound(Items) & " " & Items(0) & Items(UBound(Items)) & " " & ItemCount()
  Set Keeper = New Class1
  Keeper.Name = "kept"
  Made.Name = "made"
  Console.WriteLine "objects " & Keeper.Name & " " & Made.Name
End Sub

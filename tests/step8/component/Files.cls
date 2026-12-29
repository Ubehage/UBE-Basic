VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Files"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Types with members that each side of COM holds in a form of its own.
Public Type Address
    Street As String
    Number As Integer
    Town As String
End Type

Public Type Person
    Active As Boolean
    FullName As String
    Home As Address
    Nicks(1 To 3) As String
    Grid(0 To 1, 2 To 3) As Integer
    Marks() As Double
    Words() As String
    Extra As Variant
    Exact As Decimal
    Thing As Object
    Born As Date
End Type

Private mKept As Person
Private mLines() As String

Public Function Make(ByVal Name As String) As Person
    Make.Active = True
    Make.FullName = Name
    Make.Home.Street = "Main St"
    Make.Home.Number = 7
    Make.Home.Town = "Ålborg"
    Make.Nicks(1) = "a": Make.Nicks(3) = "ccc"
    Make.Grid(1, 2) = 12: Make.Grid(0, 3) = 3
    ReDim Make.Marks(0 To 2)
    Make.Marks(2) = 2.5
    ReDim Make.Words(1 To 2)
    Make.Words(1) = "one": Make.Words(2) = "two"
    Make.Extra = Array(1, "x")
    Make.Exact = CDec("12345678901234567890.5")
    Set Make.Thing = New Gauge
    Make.Thing.Label = "inside"
    Make.Born = #12/29/2001#
End Function

Public Function Tell(ByRef P As Person) As String
    Dim i As Long
    Tell = P.Active & "|" & P.FullName & "|" & P.Home.Street & " " & P.Home.Number & " " & P.Home.Town & "|"
    For i = 1 To 3: Tell = Tell & P.Nicks(i) & ",": Next
    Tell = Tell & "|" & P.Grid(1, 2) & " " & P.Grid(0, 3) & "|" & P.Marks(2) & "|" & P.Words(1) & P.Words(2) & "|"
    Tell = Tell & P.Extra(1) & "|" & P.Exact & "|" & P.Thing.Label & "|" & Year(P.Born)
End Function

Public Sub Change(ByRef P As Person)
    P.FullName = P.FullName & " changed"
    P.Home.Town = ""
    P.Nicks(2) = "new"
    ReDim Preserve P.Words(1 To 3)
    P.Words(3) = "three"
    Set P.Thing = Nothing
    P.Extra = "text"
End Sub

Public Sub Break(ByRef P As Person)
    P.FullName = "broken"
    Err.Raise 1234, "Files", "Broken with " & P.Home.Town
End Sub

Public Property Get Kept() As Person
    Kept = mKept
End Property

Public Property Let Kept(ByRef P As Person)
    mKept = P
End Property

Public Property Get Lines() As String()
    Lines = mLines
End Property

Public Property Let Lines(ByRef L() As String)
    mLines = L
End Property

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ArrHolder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Arrays as fields: a fixed one made at first use, a dynamic one, both freed with the object.
Private mFixed(3) As String
Private mList() As ArrItem
Public Sub Fill(ByVal Tag As String)
    Dim i As Long
    For i = 0 To 3
        mFixed(i) = Tag & i
    Next
    ReDim mList(1)
    Set mList(0) = New ArrItem
    mList(0).Name = Tag & "-item"
End Sub
Public Function Text() As String
    Text = mFixed(0) & "," & mFixed(3) & "," & mList(0).Name & " ubound " & UBound(mList)
End Function

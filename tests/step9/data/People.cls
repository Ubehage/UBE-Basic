VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 1  'vbDataSource
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "People"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A class that is a data source.
Option Explicit
Public Men As New Rows
Public Women As New Rows

Private Sub Class_Initialize()
    DataMembers.Add "Men"
    DataMembers.Add "Women"
    Men.Add "Adam", 5&, True: Men.Add "Bob", 6&, False: Men.Current = 1
    Women.Add "Eve", 7&, True: Women.Current = 1
End Sub

Private Sub Class_GetDataMember(DataMember As String, Data As Object)
    Tell "asked for " & DataMember
    If DataMember = "Women" Then Set Data = Women Else Set Data = Men
End Sub

' (as in VB6, only the class itself sees its DataMembers)
Public Function Names() As String
    Names = DataMembers.Count & " " & DataMembers(2) & " " & DataMembers("Men")
End Function

Public Sub GoTo1(ByVal Number As Long)
    Men.Current = Number
    DataMemberChanged "Men"
End Sub

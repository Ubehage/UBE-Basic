VERSION 5.00
Begin VB.Form ControlNames
   Caption = "Controls with a form's names"
   ClientHeight = 3300
   ClientWidth = 4000
   LinkTopic = "ControlNames"
   ScaleHeight = 3300
   ScaleWidth = 4000
   Begin VB.TextBox Font
      Height = 285
      Left = 100
      TabIndex = 0
      Text = "box Font"
      Top = 100
      Width = 1500
   End
   Begin VB.TextBox Picture
      Height = 285
      Left = 100
      TabIndex = 1
      Text = "box Picture"
      Top = 430
      Width = 1500
   End
   Begin VB.TextBox Caption
      Height = 285
      Left = 100
      TabIndex = 2
      Text = "box Caption"
      Top = 760
      Width = 1500
   End
   Begin VB.TextBox Width
      Height = 285
      Left = 100
      TabIndex = 3
      Text = "box Width"
      Top = 1090
      Width = 1500
   End
   Begin VB.TextBox Left
      Height = 285
      Left = 100
      TabIndex = 4
      Text = "box Left"
      Top = 1420
      Width = 1500
   End
   Begin VB.TextBox Visible
      Height = 285
      Left = 100
      TabIndex = 5
      Text = "box Visible"
      Top = 1750
      Width = 1500
   End
   Begin VB.TextBox Refresh
      Height = 285
      Left = 100
      TabIndex = 6
      Text = "box Refresh"
      Top = 2080
      Width = 1500
   End
   Begin VB.TextBox Controls
      Height = 285
      Left = 100
      TabIndex = 7
      Text = "box Controls"
      Top = 2410
      Width = 1500
   End
   Begin VB.TextBox Date
      Height = 285
      Left = 100
      TabIndex = 8
      Text = "box Date"
      Top = 2740
      Width = 1500
   End
   Begin VB.TextBox Tag
      Height = 285
      Index = 0
      Left = 2000
      TabIndex = 9
      Text = "tag 0"
      Top = 100
      Width = 1500
   End
   Begin VB.TextBox Tag
      Height = 285
      Index = 1
      Left = 2000
      TabIndex = 10
      Text = "tag 1"
      Top = 430
      Width = 1500
   End
   Begin Names.NameBox NameBox1
      Height = 600
      Left = 2000
      TabIndex = 20
      Top = 1000
      Width = 1500
   End
End
Attribute VB_Name = "ControlNames"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Controls with the names of a form's members: the name is still the form's member, inside and outside of the form; Me!Name, Me("Name"),
' Controls("Name") and For Each give the control, and its events come (as VB6, vb6-lang/measure/m168-control-names).

Private Sub Say(ByVal What As String, ByVal V As String)
    Print #1, What & ": " & V
End Sub

Public Sub Try()
    Dim c As Control, o As Object, f As Form, s As String, n As Long
    On Error Resume Next
    Say "Font", TypeName(Font) & " " & TypeName(Me.Font)
    Font.Bold = True
    Say "Font.Bold", Me.FontBold
    Say "Picture", TypeName(Picture)
    Say "Caption", Caption & ", " & Me.Caption
    Width = Width + 300
    Say "Width", TypeName(Width) & " " & (Width > 1000)
    Say "Left", TypeName(Left) & " " & Left$("abc", 2) & " " & Left("abc", 1)
    Tag = "the form's"
    Say "Tag", Tag & " " & Me.Tag
    Say "Visible", TypeName(Visible)
    Set o = Me
    Say "As Object", TypeName(o.Caption) & " " & TypeName(o.Font)
    Set f = Me
    Say "As Form", TypeName(f.Caption) & " " & TypeName(f.Font)
    Say "Me!Caption", TypeName(Me!Caption) & " " & Me!Caption.Text
    Say "Me!Font", Me!Font.Text
    Say "Me(Width)", Me("Width").Text
    Say "Controls(Left)", Me.Controls("Left").Text
    Say "Me!Tag(1)", Me!Tag(1).Text & " " & Me.Controls("Tag")(0).Text
    Say "Date", Me!Date.Text & " " & (Date > 5)
    Err.Clear
    For Each c In Me.Controls
        s = s & c.Name & " ": n = n + 1
    Next
    Say "all", n & " " & s
    Me.Refresh
    Me!Caption.Text = "new"
    Me!Font.Text = "new"
    Me!Refresh.Text = "new"
    Me!Tag(1).Text = "new"
    Me!Date.Text = "new"
    Say "UserControl", NameBox1.Report & ", " & NameBox1.Changed
    Say "error", Err.Number & " " & Err.Description
End Sub

Private Sub Caption_Change()
    Say "event", "Caption_Change " & Me!Caption.Text
End Sub

Private Sub Font_Change()
    Say "event", "Font_Change"
End Sub

Private Sub Refresh_Change()
    Say "event", "Refresh_Change"
End Sub

Private Sub Date_Change()
    Say "event", "Date_Change"
End Sub

Private Sub Tag_Change(Index As Integer)
    Say "event", "Tag_Change " & Index
End Sub

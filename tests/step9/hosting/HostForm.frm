VERSION 5.00
Object = "{00000000-0000-0000-0000-000000000000}#1.0#0"; "UbeKnobs.ocx"
Begin VB.Form HostForm 
   Caption         =   "Hosting"
   ClientHeight    =   5400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   5400
   ScaleWidth      =   9600
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton First 
      Caption         =   "&First"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin UbeKnobs.Knob Knob1 
      Height          =   1500
      Left            =   120
      TabIndex        =   1
      Tag             =   "a tag"
      Top             =   600
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   2646
      Value           =   7
      Caption         =   "from the form"
      BackColor       =   12648384
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin UbeKnobs.Quiet Quiet1 
      Left            =   1560
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin VB.TextBox Last 
      Height          =   315
      Left            =   120
      TabIndex        =   2
      Text            =   "last"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   2055
      Left            =   120
      TabIndex        =   3
      Top             =   2760
      Width           =   3255
      Begin UbeKnobs.Knob Group 
         Height          =   1500
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   360
         Width           =   3000
         _ExtentX        =   5292
         _ExtentY        =   2646
         Value           =   20
         Caption         =   "group"
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   2400
      Top             =   120
   End
End
Attribute VB_Name = "HostForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mNotes As String
Private mLog As UbeKnobs.KnobLog
Private WithEvents Early As UbeKnobs.Knob
Attribute Early.VB_VarHelpID = -1
Private WithEvents Added As VBControlExtender
Attribute Added.VB_VarHelpID = -1

Private Sub Note(ByVal Text As String)
    mNotes = Trim$(mNotes & " " & Text)
End Sub

Private Function Notes() As String
    Notes = mNotes
    mNotes = ""
End Function

Private Sub Form_Load()
    Set mLog = New UbeKnobs.KnobLog
    Check "notes at start", mLog.Take, "Initialize ReadProperties Resize Initialize ReadProperties Resize"
    Check "properties of the .frm", Knob1.Value & "," & Knob1.Caption & "," & Hex$(Knob1.BackColor) & "," & Knob1.Font.Name & "," & Knob1.Font.Size & "," & Knob1.Font.Bold, _
        "7,from the form,C0FFC0,Arial,12,True"
    Check "extender", Knob1.Name & "," & Knob1.Left & "," & Knob1.Top & "," & Knob1.Width & "," & Knob1.Height & "," & Knob1.Tag & "," & Knob1.TabIndex & "," & _
        Knob1.Visible & "," & Knob1.Container.Name & "," & Knob1.Parent.Name, "Knob1,120,600,3000,1500,a tag,1,True,HostForm,HostForm"
    Check "TypeName", TypeName(Knob1) & "," & TypeName(Knob1.Object) & "," & (TypeOf Knob1 Is UbeKnobs.Knob) & "," & (TypeOf Knob1 Is VBControlExtender), "Knob,Knob,True,True"
    Check "Ambient", Knob1.Around, "name=Knob1 mode=True back=8000000F font=MS Sans Serif size=8"
    Check "Extender of the control", Knob1.OuterName & "," & Knob1.Size, "Knob1,200x100"
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Members
    Sizes
    Looks
    Arrays
    AddedOnes
    Focus
    More
    Say Good & " good, " & Wrong & " wrong"
    Caption = Good & " good, " & Wrong & " wrong"
    Settle 4
    Unload Me
End Sub

Private Sub More()
    Dim k As Long, o As Object, s As String
    For k = 1 To 2
        MoreForm.Show
        Settle 1
        Check "picture from the .frx", MoreForm.Pictured.Picture.Type & "," & (MoreForm.Pictured.Picture.Width > 0), "1,True"
        Check "OleObjectBlob", MoreForm.Streamed.Value & "," & MoreForm.Streamed.Caption, "33,from a stream"
        MoreForm.Wrap1.Value = 61
        Check "on a UserControl", MoreForm.Heard & "," & MoreForm.Wrap1.Value & "," & MoreForm.Wrap1.Around, "61,61,name=Inner mode=True back=8000000F font=MS Sans Serif size=8"
        s = mLog.Take
        Set o = MoreForm.Streamed.Object
        Unload MoreForm
        Settle 0.1
        Check "unloaded", mLog.Take, "Hide Terminate Hide Hide Terminate Enter Command1+"
        Check "an object that lives on", CStr(o.Value), "33"
        Set o = Nothing
        Check "and ends", mLog.Take, "Terminate"
    Next
End Sub

Private Sub Members()
    Dim o As Object, k As UbeKnobs.Knob, c As Control, n As Long
    Check "Show", mLog.Take, "Show Show"
    mNotes = ""
    Knob1.Value = 8
    Check "event with a variable", Notes & "," & Knob1.Value, "Changed7/8,80"
    Set o = Knob1
    o.Value = o.Value + 1
    Check "late bound", o.Value & "," & o.Left & "," & CallByName(o, "Caption", VbGet) & "," & o.Object.Value, "81,120,from the form,81"
    Set k = Knob1
    k.Caption = "early"
    Check "a variable of the class", k.Caption & "," & Knob1.Caption & "," & (k Is Knob1), "early,early,True"
    Check "default property", o & "," & Knob1, "81,81"
    With Knob1
        .Value = 30
        Check "With", .Value & .Name, "30Knob1"
    End With
    For Each c In Controls
        If TypeOf c Is UbeKnobs.Knob Then n = n + 1
    Next
    Check "Controls", n & "," & Controls("Knob1").Value, "2,30"
    Set Early = Knob1
    mNotes = ""
    Knob1.Value = 31
    Check "WithEvents", Notes, "Changed30/31 Early30/31"
    Set Early = Nothing
    Quiet1.Tag = "x"
    Check "invisible at run time", TypeName(Quiet1) & Quiet1.Tag, "Quietx"
    On Error Resume Next
    o.Nonsense = 1
    Check "no such member", CStr(Err.Number), "438"
    Err.Clear
    Knob1.Align = 1
    Check "Align", CStr(Err.Number), "438"
End Sub

Private Sub Sizes()
    Dim s As String
    s = mLog.Take
    Knob1.Width = 3300
    Settle 0.1
    Check "a new size", Knob1.Size & "," & mLog.Take, "220x100,Resize"
    Knob1.Grow 180, 90
    Settle 0.1
    Check "a size of its own", Knob1.Size & "," & Knob1.Width & "," & Knob1.Height & "," & mLog.Take, "180x90,2700,1350,Resize"
    Knob1.Move 240, 600, 3000, 1500
    Check "Move", Knob1.Size & "," & Knob1.Left, "200x100,240"
    s = mLog.Take
    Knob1.Visible = False
    Settle 0.1
    Knob1.Visible = True
    Settle 0.1
    Check "Hide and Show", mLog.Take, "Hide Show"
End Sub

Private Sub Looks()
    Dim f As New StdFont, p As StdPicture, back As StdPicture
    f.Name = "Courier New": f.Size = 10
    Set Knob1.Font = f
    Check "a font into it", Knob1.Font.Name & Knob1.Font.Size, "Courier New9.75"
    Knob1.Font.Size = 14
    Check "its font", CStr(Knob1.Font.Size), "14.25"
    Set f = Knob1.Font
    f.Size = 18
    Check "a StdFont that is the control's", f.Name & "," & Knob1.Font.Size, "Courier New,18"
    Knob1.Font.Size = 14
    Set p = Me.Icon
    Set Knob1.Picture = p
    Set back = Knob1.Picture
    Check "a picture into it", back.Type & "," & (back.Width > 0), p.Type & ",True"
    Set Knob1.Picture = Nothing
    BackColor = &HC0E0FF
    Check "ambient color", mLog.Take, "Ambient:BackColor Ambient:BackColor"
    Font.Size = 12
End Sub

Private Sub Arrays()
    Load Group(1)
    Set Group(1).Container = Me
    Group(1).Move 3600, 600
    Group(1).Visible = True
    mNotes = ""
    Group(1).Value = 40
    Check "a control array", Notes & "," & Group(0).Value & "," & Group(1).Value & "," & Group(1).Caption & "," & Group.UBound, "Group(1)20/40,20,40,group,1"
    Check "its name", Group(1).Around, "name=Group(1) mode=True back=C0E0FF font=MS Sans Serif size=12"
    Settle 0.1
End Sub

Private Sub AddedOnes()
    Dim o As Object, k As UbeKnobs.Knob, s As String
    s = mLog.Take
    Set k = Controls.Add("UbeKnobs.Knob", "Dyn")
    Check "Controls.Add", k.Name & "," & k.Caption & "," & k.Width & "x" & k.Height & "," & k.Visible & "," & mLog.Take, "Dyn,Dyn,3000x1500,False,Initialize InitProperties Resize"
    k.Move 3600, 2400
    k.Visible = True
    Settle 0.1
    Check "it is shown", mLog.Take, "Show"
    Set Added = k
    mNotes = ""
    k.Value = 50
    Check "ObjectEvent", Notes & "," & k.Value, "Changed:OldValue=0,NewValue=50,,55"
    Set Added = Nothing
    Controls.Remove "Dyn"
    Settle 0.1
    Check "Controls.Remove", mLog.Take, "Hide Terminate"
    On Error Resume Next
    Set o = Controls.Add("No.Such", "Dyn2")
    Check "no such class", CStr(Err.Number), "711"
End Sub

Private Sub Press(ByVal Keys As String)
    SendKeys Keys, True
    Settle 0.2
End Sub

Private Sub Focus()
    Dim s As String
    AppActivate Caption
    Settle 1
    First.SetFocus
    Settle 0.2
    mNotes = "": s = mLog.Take
    Press "{TAB}"
    Check "Tab into it", mLog.Take & "," & Notes & "," & ActiveControl.Name, "Ambient:DisplayAsDefault Enter Text1+,Knob1+,Knob1"
    Press "x"
    Check "a letter", Left$(Knob1.Text, 1), "x"
    Press "{TAB}"
    Check "Tab inside it", mLog.Take & "," & Notes, "Text1- Command1+,"
    Press "{TAB}"
    Check "Tab out of it", mLog.Take & "," & Notes & "," & ActiveControl.Name, "Ambient:DisplayAsDefault Command1- Exit,Knob1- Last+,Last"
    Press "+{TAB}"
    Check "Tab back into it", mLog.Take & "," & Notes, "Ambient:DisplayAsDefault Enter Command1+,Last- Knob1+"
    Press "%f"
    Check "a letter of the form", Notes & "," & ActiveControl.Name, "First Knob1-,First"
    s = mLog.Take
    Knob1.Value = 1
    mNotes = ""
    Press "%m"
    Check "a letter of the control", mLog.Take & "," & Knob1.Value, "Ambient:DisplayAsDefault More Enter Command1+,2"
    Last.SetFocus
    Settle 0.2
    Knob1.Default = True
    s = mLog.Take
    Press "{ENTER}"
    Check "Enter", mLog.Take, "Access13"
    Knob1.Default = False
    Knob1.Cancel = True
    s = mLog.Take
    Press "{ESC}"
    Check "Esc", mLog.Take, "Access27"
    Knob1.SetFocus
    Settle 0.2
    Check "SetFocus", ActiveControl.Name & "," & mLog.Take, "Knob1,Ambient:DisplayAsDefault Enter Command1+"
End Sub

Private Sub First_Click()
    Note "First"
End Sub

Private Sub Knob1_Changed(ByVal OldValue As Long, NewValue As Long)
    Note "Changed" & OldValue & "/" & NewValue
    If NewValue = 8 Then NewValue = 80
End Sub

Private Sub Early_Changed(ByVal OldValue As Long, NewValue As Long)
    Note "Early" & OldValue & "/" & NewValue
End Sub

Private Sub Group_Changed(Index As Integer, ByVal OldValue As Long, NewValue As Long)
    Note "Group(" & Index & ")" & OldValue & "/" & NewValue
End Sub

Private Sub Added_ObjectEvent(Info As EventInfo)
    Dim p As EventParameter
    Note Info.Name & ":"
    For Each p In Info.EventParameters
        mNotes = mNotes & p.Name & "=" & p.Value & ","
    Next
    If Info.Name = "Changed" Then Info.EventParameters("NewValue").Value = 55
End Sub

Private Sub Knob1_GotFocus()
    Note "Knob1+"
End Sub

Private Sub Knob1_LostFocus()
    Note "Knob1-"
End Sub

Private Sub Last_GotFocus()
    Note "Last+"
End Sub

Private Sub Last_LostFocus()
    Note "Last-"
End Sub

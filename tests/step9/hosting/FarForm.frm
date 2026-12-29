VERSION 5.00
Object = "{EAB22AC0-30C1-11CF-A7EB-0000C05BAE0B}#1.1#0"; "ieframe.dll"
Object = "{6BF52A50-394A-11D3-B153-00C04F79FAA6}#1.0#0"; "wmp.dll"
Begin VB.Form FarForm 
   Caption         =   "Foreign"
   ClientHeight    =   5400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   5400
   ScaleWidth      =   9600
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox First 
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Text            =   "first"
      Top             =   120
      Width           =   1215
   End
   Begin SHDocVwCtl.WebBrowser Web 
      Height          =   2175
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   4455
      ExtentX         =   7858
      ExtentY         =   3836
      ViewMode        =   0
      Offline         =   0
      Silent          =   0
      RegisterAsBrowser=   0
      RegisterAsDropTarget=   1
      AutoArrange     =   0   'False
      NoClientEdge    =   0   'False
      AlignLeft       =   0   'False
      NoWebView       =   0   'False
      HideFileNames   =   0   'False
      SingleClick     =   0   'False
      SingleSelection =   0   'False
      NoFolders       =   0   'False
      Transparent     =   0   'False
      ViewID          =   "{0057D0E0-3573-11CF-AE69-08002B2E1262}"
      Location        =   ""
   End
   Begin WMPLibCtl.WindowsMediaPlayer Player 
      Height          =   2175
      Left            =   4800
      TabIndex        =   2
      Top             =   600
      Width           =   4575
      URL             =   ""
      rate            =   1
      balance         =   0
      currentPosition =   0
      defaultFrame    =   ""
      playCount       =   1
      autoStart       =   -1  'True
      currentMarker   =   0
      invokeURLs      =   -1  'True
      baseURL         =   ""
      volume          =   30
      mute            =   0   'False
      uiMode          =   "full"
      stretchToFit    =   0   'False
      windowlessVideo =   0   'False
      enabled         =   -1  'True
      enableContextMenu=   -1  'True
      fullScreen      =   0   'False
      SAMIStyle       =   ""
      SAMILang        =   ""
      SAMIFilename    =   ""
      captioningID    =   ""
      enableErrorDialogs=   0   'False
      _cx             =   8070
      _cy             =   3836
   End
   Begin VB.TextBox Last 
      Height          =   315
      Left            =   120
      TabIndex        =   3
      Text            =   "last"
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   2400
      Top             =   120
   End
End
Attribute VB_Name = "FarForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mNotes As String
Private WithEvents Other As VBControlExtender
Attribute Other.VB_VarHelpID = -1

Private Sub Note(ByVal Text As String)
    mNotes = Trim$(mNotes & " " & Text)
End Sub

Private Function Notes() As String
    Notes = mNotes
    mNotes = ""
End Function

Private Function Has(ByVal Text As String) As Boolean
    Has = InStr(mNotes, Text) > 0
End Function

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    Browser
    Media
    Unknown
    Say Good & " good, " & Wrong & " wrong"
    Caption = Good & " good, " & Wrong & " wrong"
    Settle 4
    Unload Me
End Sub

Private Sub Press(ByVal Keys As String)
    SendKeys Keys, True
    Settle 0.3
End Sub

Private Sub Browser()
    Dim w As WebBrowser, html As String, k As Long
    Check "class", TypeName(Web) & "," & Web.Name & "," & Web.Width & "," & Web.TabIndex, "WebBrowser,Web,4455,1"
    mNotes = ""
    Web.Navigate "about:blank"
    Do While Web.ReadyState <> READYSTATE_COMPLETE And k < 100
        Settle 0.05
        k = k + 1
    Loop
    Check "navigation", Has("Before:about:blank") & "," & Has("Complete:about:blank") & "," & Web.LocationURL, "True,True,about:blank"
    Set w = Web
    html = "<html><head><title>A page</title></head><body bgcolor=#ffffcc><b>Hello</b> from a page <input id=box value=in></body></html>"
    w.Document.write html
    w.Document.Close
    Settle 0.5
    Check "its document", Web.Document.body.innerText & "," & Web.Document.getElementById("box").Value, "Hello from a page ,in"
    Check "title", CStr(Has("Title:A page")), "True"
    mNotes = ""
    Web.Navigate "about:stop"
    Settle 0.3
    Check "Cancel in an event", Has("Before:about:stop") & "," & Has("Complete:about:stop"), "True,False"
    Web.Width = 4200
    Settle 0.2
    Check "size", CStr(Web.Document.body.parentElement.offsetWidth > 240), "True"
    AppActivate Caption
    First.SetFocus
    Settle 0.5
    mNotes = ""
    Web.SetFocus
    Settle 0.3
    Web.Document.getElementById("box").Focus
    Settle 0.3
    Check "focus", ActiveControl.Name & "," & Notes, "Web,First- Web+"
    Press "abc"
    Check "keys", CStr(InStr(Web.Document.getElementById("box").Value, "abc") > 0), "True"
    Press "{TAB}"
    Press "{TAB}"
    Check "Tab out of it", CStr(ActiveControl.Name <> "Web"), "True"
End Sub

Private Sub Media()
    Dim k As Long
    Check "player", TypeName(Player) & "," & (Val(Player.versionInfo) >= 10) & "," & Player.settings.volume & "," & Player.uiMode, "WindowsMediaPlayer,True,30,full"
    mNotes = ""
    Player.settings.volume = 0
    Player.URL = Environ$("SystemRoot") & "\Media\Windows Logon.wav"
    Do While Not Has("Play1") And k < 100
        Settle 0.1
        k = k + 1
    Loop
    Check "it plays", Has("Play3") & "," & Has("Play1"), "True,True"
    Check "its media", Player.currentMedia.Name, "Windows Logon"
End Sub

Private Sub Unknown()
    Dim o As Object, k As Long
    Set o = Controls.Add("Shell.Explorer.2", "Late1")
    o.Move 4800, 2880, 4575, 2200
    o.Visible = True
    Set Other = o
    mNotes = ""
    o.Navigate2 "about:blank"
    Do While Not Has("DocumentComplete") And k < 100
        Settle 0.05
        k = k + 1
    Loop
    o.Document.write "<body bgcolor=#ccffcc>made when the program runs</body>"
    Check "a class known at run time", o.Name & "," & o.Document.body.innerText, "Late1,made when the program runs"
    Check "ObjectEvent", CStr(Has("DocumentComplete(pDisp,URL)=about:blank")), "True"
End Sub

Private Sub Other_ObjectEvent(Info As EventInfo)
    If Info.Name = "DocumentComplete" Then Note Info.Name & "(" & Info.EventParameters(0).Name & "," & Info.EventParameters(1).Name & ")=" & Info.EventParameters("URL").Value
End Sub

Private Sub Player_PlayStateChange(ByVal NewState As Long)
    Note "Play" & NewState
End Sub

Private Sub Web_BeforeNavigate2(ByVal pDisp As Object, URL As Variant, Flags As Variant, TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)
    Note "Before:" & URL
    If URL = "about:stop" Then Cancel = True
End Sub

Private Sub Web_DocumentComplete(ByVal pDisp As Object, URL As Variant)
    Note "Complete:" & URL
End Sub

Private Sub Web_TitleChange(ByVal Text As String)
    Note "Title:" & Text
End Sub

Private Sub First_LostFocus()
    Note "First-"
End Sub

Private Sub Web_GotFocus()
    Note "Web+"
End Sub

Private Sub Web_LostFocus()
    Note "Web-"
End Sub

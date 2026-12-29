Attribute VB_Name = "Every"
' Every property of every class of the designer, each with another value than its default: forms that UBE and VB6 must read without a word (README.md).
' Every.com <folder> <a small bitmap> <an icon>
Option Explicit

Private mDesk As Desk
Private mExe As String, mOcx As String, mDll As String
Private mPicture As String, mIcon As String

Private Function Letters(ByVal Path As String) As String
    Dim b() As Byte, n As Long, k As Long
    n = ReadBytesFile(Path, b)
    Letters = String$(n, 32)
    For k = 1 To n: Mid$(Letters, k, 1) = ChrW$(b(k - 1)): Next
End Function

Public Sub Main()
    Dim w() As String, c As Variant, folder As String
    Console.Show
    w = Split(Replace(Command$, """", ""), " ")
    folder = w(0): mPicture = Letters(w(1)): mIcon = Letters(w(2))
    For Each c In Split(ToolClasses(), "|"): One folder, "form", CStr(c): Next
    One folder, "form", ""
    One folder, "mdiform", ""
    One folder, "usercontrol", ""
    One folder, "propertypage", ""
    One folder, "userdocument", ""
    Project folder, "Every", "Exe", mExe & "Startup=""FNone""" & vbCrLf
    Project folder, "EveryOcx", "Control", mOcx & "Startup=""(None)""" & vbCrLf
    Project folder, "EveryDll", "OleDll", mDll & "Startup=""(None)""" & vbCrLf
End Sub

Private Sub Project(ByVal Folder As String, ByVal Name As String, ByVal Kind As String, ByVal Lines As String)
    Dim enc As Long
    SaveText JoinPath(Folder, Name & ".vbp"), "Type=" & Kind & vbCrLf & Lines & "Name=""" & Name & """" & vbCrLf & "ExeName32=""" & Name & "." & IIf(Kind = "Exe", "exe", IIf(Kind = "Control", "ocx", "dll")) & """" & vbCrLf, enc
End Sub

Private Sub One(ByVal Folder As String, ByVal Kind As String, ByVal Class As String)
    Dim d As Designer, nm As String, start As String, k As Long, info As PropInfo, cls As String, s As String, v As String, w() As String, b() As Byte, n As Long, enc As Long, h As String, e As String
    Dim said As String, it As FormItem, ending As String
    Set mDesk = New Desk
    Set d = mDesk.Design
    nm = "F" & IIf(Class = "", IIf(Kind = "form", "None", "Root" & Kind), Class)
    start = NewModuleText(IIf(Kind = "mdiform", "form", Kind), nm)
    start = Left$(start, HeadSize(start, k))
    If Kind = "mdiform" Then start = Replace(Replace(Replace(start, "VB.Form", "VB.MDIForm"), "   ScaleHeight     =   3195" & vbCrLf, ""), "   ScaleWidth      =   4680" & vbCrLf, "")
    Select Case Kind
    Case "form", "mdiform": ending = "frm": e = "frx"
    Case "usercontrol": ending = "ctl": e = "ctx"
    Case "propertypage": ending = "pag": e = "pgx"
    Case Else: ending = "dob": e = "dox"
    End Select
    d.BinName = nm & "." & e
    s = d.Take(start)
    If s <> "" Then Console.WriteLine nm & ": " & s: Exit Sub
    If Class = "" Then
        cls = d.Root.OwnClass1
        d.AddControl IIf(Kind = "mdiform", "VB.PictureBox", "VB.Label"), d.Root, 0, 0, 600, 600
        d.Pick Nothing
    Else
        cls = Class
        d.AddControl "VB." & Class, d.Root, 240, 240, 1200, 900
    End If
    For k = 0 To PropCount(cls) - 1
        info = PropAt(cls, k)
        v = ""
        Select Case info.Kind
        Case PK_FLAG: v = IIf(info.Default = "-1", "False", "True")
        Case PK_CHOICE
            w = Split(info.Values, "|")
            v = CStr(Val(w(UBound(w))))
            If v = info.Default Then v = CStr(Val(w(0)))
        Case PK_NUMBER: v = "3"
        Case PK_TEXT, PK_LINES: v = "x"
        Case PK_COLOR: v = "&H000000FF&"
        Case PK_ITEMS: v = "a" & vbCrLf & "b"
        Case PK_INDEX: v = "2"
        End Select
        ' (what forbids another value of the same control, or shows something while VB6 builds)
        If info.Name = "MultiSelect" And cls = "ListBox" Then v = ""
        If info.Name = "MDIChild" Or (info.Name = "LinkMode" And Class <> "") Then v = ""
        If info.Name = "Class" Or (Class = "OLE" And Left$(info.Name, 4) = "Data") Or Left$(info.Name, 6) = "Source" Or info.Name = "Windowless" Or info.Name = "ControlContainer" Or (info.Name = "RightToLeft" And Right$(Class, 9) = "ScrollBar") Then v = ""
        If info.Name = "LinkTopic" And Class <> "" Then v = "a|b"
        If info.Kind = PK_FONT Then
            d.SetFont "Arial", 12, 0, 700, True, True, False
        ElseIf info.Kind = PK_PICTURE Then
            d.SetPicture info.Name, IIf(info.Name = "Icon" Or info.Name = "MouseIcon" Or info.Name = "DragIcon", mIcon, mPicture)
        ElseIf v <> "" Then
            s = d.SetProp(info.Name, v)
            If s <> "" Then said = said & info.Name & " (" & s & ") "
        End If
    Next
    h = d.Bin.Compact(d.Head, nm & "." & e, b, n)
    If n > 0 Then WriteBytesFile JoinPath(Folder, nm & "." & e), b, n
    If Kind <> "form" And Kind <> "mdiform" Then
        ' (public, as a project of components needs one)
        h = Replace(h, "Attribute VB_Exposed = False", "Attribute VB_Exposed = True"): h = Replace(h, "Attribute VB_Creatable = False", "Attribute VB_Creatable = True")
    End If
    SaveText JoinPath(Folder, nm & "." & ending), h & "Option Explicit" & vbCrLf, enc
    Select Case Kind
    Case "form", "mdiform": mExe = mExe & "Form=" & nm & ".frm" & vbCrLf
    Case "usercontrol": mOcx = mOcx & "UserControl=" & nm & ".ctl" & vbCrLf
    Case "propertypage": mOcx = mOcx & "PropertyPage=" & nm & ".pag" & vbCrLf
    Case Else: mDll = mDll & "UserDocument=" & nm & ".dob" & vbCrLf
    End Select
    Console.WriteLine nm & IIf(said = "", "", ": not taken: " & said)
End Sub

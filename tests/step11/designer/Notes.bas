Attribute VB_Name = "Notes"
' Tools > Procedure Attributes without its window: what ProcNotes reads from the Attribute lines of a module, and the lines that it writes.
Option Explicit

Private mGood As Long, mWrong As Long
Private b As TextBuffer, n As ProcNotes

Private Sub Same(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    Found = Replace(Found, vbCrLf, "/")
    If Found = Expected Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Found & " | expected " & Expected
End Sub

Private Sub Take(ParamArray Lines() As Variant)
    Dim v As Variant, s As String
    For Each v In Lines
        s = s & v & vbCrLf
    Next
    Set b = New TextBuffer
    b.Take s
    Set n = New ProcNotes
    n.Load b
End Sub

Private Function Members() As String
    Dim k As Long
    For k = 0 To n.Count - 1
        Members = Members & IIf(k = 0, "", ", ") & n.Kind(k) & " " & n.Name(k)
    Next
End Function

' The lines from First on, Count of them, with / between.
Private Function Lines(ByVal First As Long, ByVal Count As Long) As String
    Dim k As Long
    For k = First To First + Count - 1
        Lines = Lines & IIf(k = First, "", "/") & b.Item(k)
    Next
End Function

Public Sub Main()
    Dim whole As String, k As Long
    Console.Show
    ' ---- the members
    Take "Option Explicit", "Public Event Done(ByVal A As Long, B As String)", "Event Plain()", "Private Const X = 1", "Public Const Y = 2", "Public Enum E", "    Z = 1", "End Enum", _
        "Public A As Long, B(1 To 3, 2) As String, C$ ' and, D", "Public WithEvents W As Form", "Dim Q As Long", "Public Declare Function F Lib ""x"" () As Long", _
        "Public Sub One(ByVal A As Long, _", "    ByVal B As Long)", "    Dim z", "    Public2 = 1", "End Sub", "Private Sub Two()", "End Sub", "Friend Function Three%()", "End Function", _
        "Property Get Four() As Long", "End Property", "Public Property Let Four(ByVal v As Long)", "End Property", "Public Property Set Five(ByVal v As Object)", "End Property"
    Same "members", Members(), "event Done, event Plain, variable A, variable B, variable C, variable W, sub One, function Three, property get Four, property set Five"
    ' ---- new lines, in VB6's order and places
    n.Description(n.Find("one")) = "Does ""one"" thing"
    n.Apply
    Same "after a header of two lines", Lines(12, 4), "Public Sub One(ByVal A As Long, _/    ByVal B As Long)/Attribute One.VB_Description = ""Does """"one"""" thing""/    Dim z"
    n.Description(n.Find("Four")) = "4": n.HelpId(n.Find("Four")) = "40": n.PutPage n.Find("Four"), "StandardColor", "Appearance": n.Id(n.Find("Four")) = "0"
    n.Flags(n.Find("Four")) = nfUIDefault Or nfBindable Or nfDefaultBind
    n.PutPage n.Find("Five"), "", "Data": n.PutPage n.Find("A"), "", "Misc"
    n.Description(n.Find("A")) = "The first": n.Description(n.Find("C")) = "The third": n.Description(n.Find("Done")) = "It is done"
    n.Apply
    Same "an event", After("Public Event Done"), "Attribute Done.VB_Description = ""It is done"""
    Same "variables", After("Public A"), "Attribute A.VB_VarDescription = ""The first""/Attribute A.VB_VarProcData = "";Misc""/Attribute C.VB_VarDescription = ""The third"""
    Same "all five", After("Property Get Four"), "Attribute Four.VB_Description = ""4""/Attribute Four.VB_HelpID = 40/Attribute Four.VB_ProcData.VB_Invoke_Property = ""StandardColor;Appearance""/Attribute Four.VB_UserMemId = 0/Attribute Four.VB_MemberFlags = ""224"""
    Same "nothing at the Let", After("Public Property Let Four"), ""
    Same "a Set", After("Public Property Set Five"), "Attribute Five.VB_ProcData.VB_Invoke_PropertyPutRef = "";Data"""
    ' ---- read again
    whole = b.Whole()
    n.Load b
    k = n.Find("four")
    Same "read", n.Description(k) & "|" & n.HelpId(k) & "|" & n.Page(k) & "|" & n.Category(k) & "|" & n.Id(k) & "|" & Hex$(n.Flags(k)), "4|40|StandardColor|Appearance|0|224"
    Same "read a variable", n.Description(n.Find("A")) & "|" & n.Category(n.Find("A")) & "|" & n.Page(n.Find("A")), "The first|Misc|"
    Same "read quotes", n.Description(n.Find("One")), "Does ""one"" thing"
    Same "nothing to do", IIf(n.Changed, "changed", "no"), "no"
    ' ---- what only one member can be
    n.Id(n.Find("Five")) = "0": n.Flags(n.Find("Five")) = nfUIDefault
    n.Apply
    Same "one default only", After("Property Get Four"), "Attribute Four.VB_Description = ""4""/Attribute Four.VB_HelpID = 40/Attribute Four.VB_ProcData.VB_Invoke_Property = ""StandardColor;Appearance""/Attribute Four.VB_MemberFlags = ""24"""
    Same "the other one", After("Public Property Set Five"), "Attribute Five.VB_ProcData.VB_Invoke_PropertyPutRef = "";Data""/Attribute Five.VB_UserMemId = 0/Attribute Five.VB_MemberFlags = ""200"""
    ' ---- taken away; one step of Undo
    k = n.Find("Four")
    n.Description(k) = "": n.HelpId(k) = "0": n.PutPage k, "", "": n.Flags(k) = 0
    n.Apply
    Same "nothing left", After("Property Get Four"), ""
    b.Undo 0, 0: b.Undo 0, 0
    Same "undone", IIf(b.Whole() = whole, "as before", "not"), "as before"
    ' ---- lines that are not ours stay
    Take "Public Property Get P() As Long", "Attribute P.VB_Ext_KEY = ""a"" ,""b""", "Attribute P.VB_Description = ""old""", "    P = 1", "End Property"
    n.Description(0) = "new"
    n.Apply
    Same "others stay", After("Public Property"), "Attribute P.VB_Description = ""new""/Attribute P.VB_Ext_KEY = ""a"" ,""b"""
    Take "Public Sub Last()"
    n.Description(0) = "x": n.Apply
    Same "the last line", After("Public Sub"), "Attribute Last.VB_Description = ""x"""
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub

' The Attribute lines that follow the line that begins with Text.
Private Function After(ByVal Text As String) As String
    Dim k As Long
    For k = 0 To b.Count - 1
        If Left$(b.Item(k), Len(Text)) = Text Then Exit For
    Next
    For k = k + 1 To b.Count - 1
        If Left$(b.Item(k), 10) <> "Attribute " Then Exit Function
        After = After & IIf(After = "", "", "/") & b.Item(k)
    Next
End Function

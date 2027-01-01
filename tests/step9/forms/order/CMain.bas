Attribute VB_Name = "CMain"
Option Explicit
' The order of Controls, and Move and Width of controls whose height is their font's (README.md).
Private Sub Say(ByVal What As String)
    Print #1, What & ": " & Err.Number & " " & Err.Description
    Err.Clear
End Sub
Private Sub Order(ByVal What As String)
    Dim c As Control, s As String, i As Long
    For Each c In FOrder.Controls
        s = s & " " & c.Name
        If TypeOf c Is Label Or TypeOf c Is CommandButton Then
            If Left$(c.Name, 6) = "Label3" Or c.Name = "Command1" Then s = s & "(" & c.Index & ")"
        End If
    Next
    Print #1, What & " each:" & s
    s = ""
    For i = 0 To FOrder.Controls.Count - 1
        s = s & " " & FOrder.Controls(i).Name
    Next
    Print #1, What & " index:" & s
End Sub
Private Sub Box(ByVal Nm As String)
    Dim c As Control, v As Variant, o As Object, h As Single
    On Error Resume Next
    Set c = FOrder.Controls(Nm): Set o = c
    c.Width = c.Width + 15: h = c.Height        ' (until then VB6 tells the height of the .frm)
    c.Move 30, 45: Say Nm & " Move l t": At1 c
    c.Move 60, 75, 900: Say Nm & " Move l t w": At1 c
    c.Move 90, 105, 1050, c.Height: Say Nm & " Move own height": At1 c
    c.Move 120, 135, 1200, 900: Say Nm & " Move other height": At1 c
    c.Move 150, 165, 1350, -15: Say Nm & " Move height -15": At1 c
    c.Move 150, 165, -15, 300: Say Nm & " Move width -15 and height": At1 c
    c.Move 150, 165, -15: Say Nm & " Move width -15": At1 c
    c.Move 180, , , 900: Say Nm & " Move left and height": At1 c
    o.Move 210, 225, 1500, 900: Say Nm & " late Move height": At1 c
    o.Move 210, 225, 1500: Say Nm & " late Move": At1 c
    c.Move 240, Height:=600: Say Nm & " Move named height": At1 c
    CallByName c, "Move", VbMethod, 270, 285, 1500, 900: Say Nm & " CallByName Move": At1 c
    c.Move 240, 240, 1500, "x": Say Nm & " Move height x": At1 c
    c.Move 240, 240, "x", 900: Say Nm & " Move width x": At1 c
    c.Move "x", 240, 1500, 900: Say Nm & " Move left x": At1 c
    c.Height = c.Height: Say Nm & " own Height": At1 c
    ' (how narrow they become differs: VB6 stops at 390 and 270)
    For Each v In Array(1500, 600, 390, 100, 15, 7, 1, 0, 600, 0)
        c.Width = v: Say Nm & " Width " & v
        Print #1, "    the height is " & IIf(c.Height = h, "the same", c.Height & " and was " & h)
    Next
    c.Move 300, 300, 0: Say Nm & " Move width 0"
    Print #1, "    the height is " & IIf(c.Height = h, "the same", c.Height & " and was " & h)
    c.Move 300, 300, 1200: Say Nm & " Move width 1200"
    Print #1, "    " & c.Left & " " & c.Top & " " & c.Width & ", the height is " & IIf(c.Height = h, "the same", c.Height & " and was " & h)
End Sub
Private Sub At1(ByVal c As Control)
    Print #1, "    " & c.Left & " " & c.Top & " " & c.Width
    Err.Clear
End Sub
Sub Main()
    Dim v As Variant
    Open App.Path & "/order.txt" For Output As #1
    On Error Resume Next
    FOrder.Show
    DoEvents
    Err.Clear
    Order "loaded"
    FOrder.Text1.ZOrder 1: FOrder.Label1.ZOrder 0: FOrder.Combo1.ZOrder 0
    Order "after ZOrder"
    Load FOrder.Label3(2): Load FOrder.Command1(1): Say "load"
    Order "after Load"
    FOrder.Controls.Add "VB.Label", "NewLabel": FOrder.Controls.Add "VB.TextBox", "NewText": FOrder.Controls.Add "VB.Image", "NewImage", FOrder.Frame1: FOrder.Controls.Add "VB.Timer", "NewTimer": Say "add"
    Order "after Add"
    Set FOrder.FLabel.Container = FOrder.Picture1: Set FOrder.FText.Container = FOrder: Say "container"
    Order "after Container"
    Unload FOrder.Label3(2): FOrder.Controls.Remove "NewText"
    Order "after Unload"
    For Each v In Array("Combo1", "Combo3", "Drive1")
        Box v
    Next
    Print #1, "end"
    Close #1
    If Command$ = "show" Then
        v = Timer
        Do While Timer < v + 4: DoEvents: Loop
    End If
    Unload FOrder
End Sub

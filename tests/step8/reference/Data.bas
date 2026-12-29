Attribute VB_Name = "Data"
' ActiveX Data Objects through typed variables: a recordset without a database, saved and opened again.
Option Explicit

Private Sub Say(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Public Sub Main()
#If UBE Then
    Console.Show
#Else
    Open App.Path & "\Data.txt" For Output As #1
#End If
    Dim rs As ADODB.Recordset, f As ADODB.Field, cn As Connection, st As New ADODB.Stream, cp As ADODB.Recordset, v As Variant, i As Long, cm As ADODB.Command, p As Parameter
    Set rs = New ADODB.Recordset
    rs.Fields.Append "Name", adVarWChar, 40, adFldIsNullable
    rs.Fields.Append "Age", adInteger
    rs.Fields.Append "Paid", adCurrency
    rs.Fields.Append "Born", adDate, , adFldIsNullable
    rs.CursorLocation = adUseClient
    rs.Open LockType:=adLockOptimistic, CursorType:=adOpenStatic
    rs.AddNew
    rs!Name = "Anna"
    rs!Age = 31
    rs("Paid") = 12.5@
    rs.Fields("Born").Value = #5/6/1990#
    rs.Update
    rs.AddNew Array("Name", "Age", "Paid"), Array("Bo", 7, 0.25@)
    rs.AddNew
    rs.Fields(0) = "Carl"
    rs.Fields.Item(1).Value = 55
    rs(2).Value = 3
    rs.Update
    Say rs.RecordCount & " " & rs.Fields.Count & " " & rs.EOF & " " & rs.State
    rs.MoveFirst
    Do Until rs.EOF
        Say rs.AbsolutePosition & " " & rs!Name & " " & rs!Age * 2 & " " & (rs!Paid = 12.5) & " " & IsNull(rs!Born) & " " & TypeName(rs!Paid.Value)
        rs.MoveNext
    Loop
    rs.Sort = "Age DESC"
    rs.MoveFirst
    Say rs!Name
    rs.Filter = "Age > 10"
    Say rs.RecordCount & " " & rs.Filter
    rs.Filter = adFilterNone
    rs.Find "Name = 'Bo'", , adSearchForward, adBookmarkFirst
    Say rs!Age & " " & rs.EOF
    For Each f In rs.Fields
        Say f.Name & " " & f.Type & " " & f.DefinedSize & " " & (f.Attributes And adFldIsNullable)
    Next
    rs.MoveFirst
    v = rs.GetRows(2, , Array("Name", "Age"))
    Say UBound(v, 1) & " " & UBound(v, 2) & " " & v(0, 1) & " " & v(1, 0)
    rs.MoveFirst
    Say Replace(Replace(rs.GetString(adClipString, 2, ";", "|"), ",", "."), "-", ".")
    Set cp = rs.Clone(adLockReadOnly)
    Say cp.RecordCount & " " & (cp Is rs) & " " & TypeName(cp)
    rs.Save st, adPersistXML
    st.Position = 0
    Say (st.Size > 500) & " " & Left$(st.ReadText(10), 4)
    rs.Close
    On Error Resume Next
    rs.MoveNext
    Say Err.Number & " " & Err.Description & " | " & Err.Source
    Err.Clear
    Set cn = New Connection
    cn.Open "Provider=nothing.at.all"
    Say Err.Number & " " & Err.Source & " " & cn.State & " " & cn.Errors.Count
    Err.Clear
    Set cm = New Command
    Set p = cm.CreateParameter("p1", adInteger, adParamInput, , 5)
    cm.Parameters.Append p
    Say cm.Parameters("p1").Value & " " & cm.Parameters.Count & " " & p.Direction
    cm.CommandText = "select 1"
    cm.Execute
    Say Err.Number & " " & Err.Description
    Err.Clear
    Set cm.ActiveConnection = Nothing
    Say Err.Number & " " & (cm.ActiveConnection Is Nothing)
    Say "end"
End Sub

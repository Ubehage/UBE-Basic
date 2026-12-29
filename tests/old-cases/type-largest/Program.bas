Type T0
  V As LongLong
End Type
Type T1
  M1 As T0
  M2 As T0
  M3 As T0
  M4 As T0
  M5 As T0
  M6 As T0
  M7 As T0
  M8 As T0
  M9 As T0
  M10 As T0
  M11 As T0
  M12 As T0
  M13 As T0
  M14 As T0
  M15 As T0
  M16 As T0
End Type
Type T2
  M1 As T1
  M2 As T1
  M3 As T1
  M4 As T1
  M5 As T1
  M6 As T1
  M7 As T1
  M8 As T1
  M9 As T1
  M10 As T1
  M11 As T1
  M12 As T1
  M13 As T1
  M14 As T1
  M15 As T1
  M16 As T1
End Type
Type T3
  M1 As T2
  M2 As T2
  M3 As T2
  M4 As T2
  M5 As T2
  M6 As T2
  M7 As T2
  M8 As T2
  M9 As T2
  M10 As T2
  M11 As T2
  M12 As T2
  M13 As T2
  M14 As T2
  M15 As T2
  M16 As T2
End Type
Type T4
  M1 As T3
  M2 As T3
End Type
Dim G As T4
Function Make() As T4
  Make.M2.M16.M16.M16.V = 20
End Function
Function Main() As Long
  Dim X As T4
  X = Make()
  G = X
  G.M1.M1.M1.M1.V = 2
  Main = G.M2.M16.M16.M16.V + X.M2.M16.M16.M16.V + G.M1.M1.M1.M1.V
End Function

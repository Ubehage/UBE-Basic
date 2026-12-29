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
  M3 As T3
  M4 As T3
  M5 As T3
  M6 As T3
  M7 As T3
  M8 As T3
  M9 As T3
  M10 As T3
  M11 As T3
  M12 As T3
  M13 As T3
  M14 As T3
  M15 As T3
  M16 As T3
End Type
Type T5
  M1 As T4
  M2 As T4
  M3 As T4
  M4 As T4
  M5 As T4
  M6 As T4
  M7 As T4
  M8 As T4
  M9 As T4
  M10 As T4
  M11 As T4
  M12 As T4
  M13 As T4
  M14 As T4
  M15 As T4
  M16 As T4
End Type
Type T6
  M1 As T5
  M2 As T5
  M3 As T5
  M4 As T5
  M5 As T5
  M6 As T5
  M7 As T5
  M8 As T5
  M9 As T5
  M10 As T5
  M11 As T5
  M12 As T5
  M13 As T5
  M14 As T5
  M15 As T5
  M16 As T5
End Type
Type T7
  M1 As T6
  M2 As T6
  M3 As T6
  M4 As T6
  M5 As T6
  M6 As T6
  M7 As T6
  M8 As T6
  M9 As T6
  M10 As T6
  M11 As T6
  M12 As T6
  M13 As T6
  M14 As T6
  M15 As T6
  M16 As T6
End Type
Type T8
  M1 As T7
  M2 As T7
  M3 As T7
  M4 As T7
  M5 As T7
  M6 As T7
  M7 As T7
  M8 As T7
  M9 As T7
  M10 As T7
  M11 As T7
  M12 As T7
  M13 As T7
  M14 As T7
  M15 As T7
  M16 As T7
End Type
Dim X As T8
Function Main() As Long
  X.M16.M16.M16.M16.M16.M16.M16.M16.V = 3
  Main = X.M16.M16.M16.M16.M16.M16.M16.M16.V
End Function

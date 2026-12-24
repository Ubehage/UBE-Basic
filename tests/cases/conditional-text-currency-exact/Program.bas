Option Explicit
#Const K1 = "0.00005"
#Const K2 = "0.000050000000000000001"
#Const K3 = "0.000049"
#Const K4 = "0.000051"
#Const K5 = "-0.00005"
#Const K6 = "0.00015"
#Const KM = "922337203685477.5806"
#Const KB = "1E20"
#Const KN = "-1E20"
#Const KR = "922337203685477.58075"
#Const KC = 0@
#Const KH = "-1E400"
#Const KP = "1E400"
#Const KD = "-1E400"
Sub Main()
  Console.Show
#If "0.00005" = 0@ Then
  Console.WriteLine "lit 0.00005 = 0@ T"
#Else
  Console.WriteLine "lit 0.00005 = 0@ F"
#End If
#If K1 = 0@ Then
  Console.WriteLine "var 0.00005 = 0@ T"
#Else
  Console.WriteLine "var 0.00005 = 0@ F"
#End If
#If 0@ = K1 Then
  Console.WriteLine "var 0@ = 0.00005 T"
#Else
  Console.WriteLine "var 0@ = 0.00005 F"
#End If
#If "0.00005" < 0@ Then
  Console.WriteLine "lit 0.00005 < 0@ T"
#Else
  Console.WriteLine "lit 0.00005 < 0@ F"
#End If
#If K1 < 0@ Then
  Console.WriteLine "var 0.00005 < 0@ T"
#Else
  Console.WriteLine "var 0.00005 < 0@ F"
#End If
#If 0@ < K1 Then
  Console.WriteLine "var 0@ < 0.00005 T"
#Else
  Console.WriteLine "var 0@ < 0.00005 F"
#End If
#If "0.00005" > 0@ Then
  Console.WriteLine "lit 0.00005 > 0@ T"
#Else
  Console.WriteLine "lit 0.00005 > 0@ F"
#End If
#If K1 > 0@ Then
  Console.WriteLine "var 0.00005 > 0@ T"
#Else
  Console.WriteLine "var 0.00005 > 0@ F"
#End If
#If 0@ > K1 Then
  Console.WriteLine "var 0@ > 0.00005 T"
#Else
  Console.WriteLine "var 0@ > 0.00005 F"
#End If
#If "0.00005" = 0.0001@ Then
  Console.WriteLine "lit 0.00005 = 0.0001@ T"
#Else
  Console.WriteLine "lit 0.00005 = 0.0001@ F"
#End If
#If K1 = 0.0001@ Then
  Console.WriteLine "var 0.00005 = 0.0001@ T"
#Else
  Console.WriteLine "var 0.00005 = 0.0001@ F"
#End If
#If 0.0001@ = K1 Then
  Console.WriteLine "var 0.0001@ = 0.00005 T"
#Else
  Console.WriteLine "var 0.0001@ = 0.00005 F"
#End If
#If "0.00005" < 0.0001@ Then
  Console.WriteLine "lit 0.00005 < 0.0001@ T"
#Else
  Console.WriteLine "lit 0.00005 < 0.0001@ F"
#End If
#If K1 < 0.0001@ Then
  Console.WriteLine "var 0.00005 < 0.0001@ T"
#Else
  Console.WriteLine "var 0.00005 < 0.0001@ F"
#End If
#If 0.0001@ < K1 Then
  Console.WriteLine "var 0.0001@ < 0.00005 T"
#Else
  Console.WriteLine "var 0.0001@ < 0.00005 F"
#End If
#If "0.00005" > 0.0001@ Then
  Console.WriteLine "lit 0.00005 > 0.0001@ T"
#Else
  Console.WriteLine "lit 0.00005 > 0.0001@ F"
#End If
#If K1 > 0.0001@ Then
  Console.WriteLine "var 0.00005 > 0.0001@ T"
#Else
  Console.WriteLine "var 0.00005 > 0.0001@ F"
#End If
#If 0.0001@ > K1 Then
  Console.WriteLine "var 0.0001@ > 0.00005 T"
#Else
  Console.WriteLine "var 0.0001@ > 0.00005 F"
#End If
#If "0.000050000000000000001" = 0@ Then
  Console.WriteLine "lit 0.000050000000000000001 = 0@ T"
#Else
  Console.WriteLine "lit 0.000050000000000000001 = 0@ F"
#End If
#If K2 = 0@ Then
  Console.WriteLine "var 0.000050000000000000001 = 0@ T"
#Else
  Console.WriteLine "var 0.000050000000000000001 = 0@ F"
#End If
#If 0@ = K2 Then
  Console.WriteLine "var 0@ = 0.000050000000000000001 T"
#Else
  Console.WriteLine "var 0@ = 0.000050000000000000001 F"
#End If
#If "0.000050000000000000001" < 0@ Then
  Console.WriteLine "lit 0.000050000000000000001 < 0@ T"
#Else
  Console.WriteLine "lit 0.000050000000000000001 < 0@ F"
#End If
#If K2 < 0@ Then
  Console.WriteLine "var 0.000050000000000000001 < 0@ T"
#Else
  Console.WriteLine "var 0.000050000000000000001 < 0@ F"
#End If
#If 0@ < K2 Then
  Console.WriteLine "var 0@ < 0.000050000000000000001 T"
#Else
  Console.WriteLine "var 0@ < 0.000050000000000000001 F"
#End If
#If "0.000050000000000000001" > 0@ Then
  Console.WriteLine "lit 0.000050000000000000001 > 0@ T"
#Else
  Console.WriteLine "lit 0.000050000000000000001 > 0@ F"
#End If
#If K2 > 0@ Then
  Console.WriteLine "var 0.000050000000000000001 > 0@ T"
#Else
  Console.WriteLine "var 0.000050000000000000001 > 0@ F"
#End If
#If 0@ > K2 Then
  Console.WriteLine "var 0@ > 0.000050000000000000001 T"
#Else
  Console.WriteLine "var 0@ > 0.000050000000000000001 F"
#End If
#If "0.000050000000000000001" = 0.0001@ Then
  Console.WriteLine "lit 0.000050000000000000001 = 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000050000000000000001 = 0.0001@ F"
#End If
#If K2 = 0.0001@ Then
  Console.WriteLine "var 0.000050000000000000001 = 0.0001@ T"
#Else
  Console.WriteLine "var 0.000050000000000000001 = 0.0001@ F"
#End If
#If 0.0001@ = K2 Then
  Console.WriteLine "var 0.0001@ = 0.000050000000000000001 T"
#Else
  Console.WriteLine "var 0.0001@ = 0.000050000000000000001 F"
#End If
#If "0.000050000000000000001" < 0.0001@ Then
  Console.WriteLine "lit 0.000050000000000000001 < 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000050000000000000001 < 0.0001@ F"
#End If
#If K2 < 0.0001@ Then
  Console.WriteLine "var 0.000050000000000000001 < 0.0001@ T"
#Else
  Console.WriteLine "var 0.000050000000000000001 < 0.0001@ F"
#End If
#If 0.0001@ < K2 Then
  Console.WriteLine "var 0.0001@ < 0.000050000000000000001 T"
#Else
  Console.WriteLine "var 0.0001@ < 0.000050000000000000001 F"
#End If
#If "0.000050000000000000001" > 0.0001@ Then
  Console.WriteLine "lit 0.000050000000000000001 > 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000050000000000000001 > 0.0001@ F"
#End If
#If K2 > 0.0001@ Then
  Console.WriteLine "var 0.000050000000000000001 > 0.0001@ T"
#Else
  Console.WriteLine "var 0.000050000000000000001 > 0.0001@ F"
#End If
#If 0.0001@ > K2 Then
  Console.WriteLine "var 0.0001@ > 0.000050000000000000001 T"
#Else
  Console.WriteLine "var 0.0001@ > 0.000050000000000000001 F"
#End If
#If "0.000049" = 0@ Then
  Console.WriteLine "lit 0.000049 = 0@ T"
#Else
  Console.WriteLine "lit 0.000049 = 0@ F"
#End If
#If K3 = 0@ Then
  Console.WriteLine "var 0.000049 = 0@ T"
#Else
  Console.WriteLine "var 0.000049 = 0@ F"
#End If
#If 0@ = K3 Then
  Console.WriteLine "var 0@ = 0.000049 T"
#Else
  Console.WriteLine "var 0@ = 0.000049 F"
#End If
#If "0.000049" < 0@ Then
  Console.WriteLine "lit 0.000049 < 0@ T"
#Else
  Console.WriteLine "lit 0.000049 < 0@ F"
#End If
#If K3 < 0@ Then
  Console.WriteLine "var 0.000049 < 0@ T"
#Else
  Console.WriteLine "var 0.000049 < 0@ F"
#End If
#If 0@ < K3 Then
  Console.WriteLine "var 0@ < 0.000049 T"
#Else
  Console.WriteLine "var 0@ < 0.000049 F"
#End If
#If "0.000049" > 0@ Then
  Console.WriteLine "lit 0.000049 > 0@ T"
#Else
  Console.WriteLine "lit 0.000049 > 0@ F"
#End If
#If K3 > 0@ Then
  Console.WriteLine "var 0.000049 > 0@ T"
#Else
  Console.WriteLine "var 0.000049 > 0@ F"
#End If
#If 0@ > K3 Then
  Console.WriteLine "var 0@ > 0.000049 T"
#Else
  Console.WriteLine "var 0@ > 0.000049 F"
#End If
#If "0.000049" = 0.0001@ Then
  Console.WriteLine "lit 0.000049 = 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000049 = 0.0001@ F"
#End If
#If K3 = 0.0001@ Then
  Console.WriteLine "var 0.000049 = 0.0001@ T"
#Else
  Console.WriteLine "var 0.000049 = 0.0001@ F"
#End If
#If 0.0001@ = K3 Then
  Console.WriteLine "var 0.0001@ = 0.000049 T"
#Else
  Console.WriteLine "var 0.0001@ = 0.000049 F"
#End If
#If "0.000049" < 0.0001@ Then
  Console.WriteLine "lit 0.000049 < 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000049 < 0.0001@ F"
#End If
#If K3 < 0.0001@ Then
  Console.WriteLine "var 0.000049 < 0.0001@ T"
#Else
  Console.WriteLine "var 0.000049 < 0.0001@ F"
#End If
#If 0.0001@ < K3 Then
  Console.WriteLine "var 0.0001@ < 0.000049 T"
#Else
  Console.WriteLine "var 0.0001@ < 0.000049 F"
#End If
#If "0.000049" > 0.0001@ Then
  Console.WriteLine "lit 0.000049 > 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000049 > 0.0001@ F"
#End If
#If K3 > 0.0001@ Then
  Console.WriteLine "var 0.000049 > 0.0001@ T"
#Else
  Console.WriteLine "var 0.000049 > 0.0001@ F"
#End If
#If 0.0001@ > K3 Then
  Console.WriteLine "var 0.0001@ > 0.000049 T"
#Else
  Console.WriteLine "var 0.0001@ > 0.000049 F"
#End If
#If "0.000051" = 0@ Then
  Console.WriteLine "lit 0.000051 = 0@ T"
#Else
  Console.WriteLine "lit 0.000051 = 0@ F"
#End If
#If K4 = 0@ Then
  Console.WriteLine "var 0.000051 = 0@ T"
#Else
  Console.WriteLine "var 0.000051 = 0@ F"
#End If
#If 0@ = K4 Then
  Console.WriteLine "var 0@ = 0.000051 T"
#Else
  Console.WriteLine "var 0@ = 0.000051 F"
#End If
#If "0.000051" < 0@ Then
  Console.WriteLine "lit 0.000051 < 0@ T"
#Else
  Console.WriteLine "lit 0.000051 < 0@ F"
#End If
#If K4 < 0@ Then
  Console.WriteLine "var 0.000051 < 0@ T"
#Else
  Console.WriteLine "var 0.000051 < 0@ F"
#End If
#If 0@ < K4 Then
  Console.WriteLine "var 0@ < 0.000051 T"
#Else
  Console.WriteLine "var 0@ < 0.000051 F"
#End If
#If "0.000051" > 0@ Then
  Console.WriteLine "lit 0.000051 > 0@ T"
#Else
  Console.WriteLine "lit 0.000051 > 0@ F"
#End If
#If K4 > 0@ Then
  Console.WriteLine "var 0.000051 > 0@ T"
#Else
  Console.WriteLine "var 0.000051 > 0@ F"
#End If
#If 0@ > K4 Then
  Console.WriteLine "var 0@ > 0.000051 T"
#Else
  Console.WriteLine "var 0@ > 0.000051 F"
#End If
#If "0.000051" = 0.0001@ Then
  Console.WriteLine "lit 0.000051 = 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000051 = 0.0001@ F"
#End If
#If K4 = 0.0001@ Then
  Console.WriteLine "var 0.000051 = 0.0001@ T"
#Else
  Console.WriteLine "var 0.000051 = 0.0001@ F"
#End If
#If 0.0001@ = K4 Then
  Console.WriteLine "var 0.0001@ = 0.000051 T"
#Else
  Console.WriteLine "var 0.0001@ = 0.000051 F"
#End If
#If "0.000051" < 0.0001@ Then
  Console.WriteLine "lit 0.000051 < 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000051 < 0.0001@ F"
#End If
#If K4 < 0.0001@ Then
  Console.WriteLine "var 0.000051 < 0.0001@ T"
#Else
  Console.WriteLine "var 0.000051 < 0.0001@ F"
#End If
#If 0.0001@ < K4 Then
  Console.WriteLine "var 0.0001@ < 0.000051 T"
#Else
  Console.WriteLine "var 0.0001@ < 0.000051 F"
#End If
#If "0.000051" > 0.0001@ Then
  Console.WriteLine "lit 0.000051 > 0.0001@ T"
#Else
  Console.WriteLine "lit 0.000051 > 0.0001@ F"
#End If
#If K4 > 0.0001@ Then
  Console.WriteLine "var 0.000051 > 0.0001@ T"
#Else
  Console.WriteLine "var 0.000051 > 0.0001@ F"
#End If
#If 0.0001@ > K4 Then
  Console.WriteLine "var 0.0001@ > 0.000051 T"
#Else
  Console.WriteLine "var 0.0001@ > 0.000051 F"
#End If
#If "-0.00005" = 0@ Then
  Console.WriteLine "lit -0.00005 = 0@ T"
#Else
  Console.WriteLine "lit -0.00005 = 0@ F"
#End If
#If K5 = 0@ Then
  Console.WriteLine "var -0.00005 = 0@ T"
#Else
  Console.WriteLine "var -0.00005 = 0@ F"
#End If
#If 0@ = K5 Then
  Console.WriteLine "var 0@ = -0.00005 T"
#Else
  Console.WriteLine "var 0@ = -0.00005 F"
#End If
#If "-0.00005" < 0@ Then
  Console.WriteLine "lit -0.00005 < 0@ T"
#Else
  Console.WriteLine "lit -0.00005 < 0@ F"
#End If
#If K5 < 0@ Then
  Console.WriteLine "var -0.00005 < 0@ T"
#Else
  Console.WriteLine "var -0.00005 < 0@ F"
#End If
#If 0@ < K5 Then
  Console.WriteLine "var 0@ < -0.00005 T"
#Else
  Console.WriteLine "var 0@ < -0.00005 F"
#End If
#If "-0.00005" > 0@ Then
  Console.WriteLine "lit -0.00005 > 0@ T"
#Else
  Console.WriteLine "lit -0.00005 > 0@ F"
#End If
#If K5 > 0@ Then
  Console.WriteLine "var -0.00005 > 0@ T"
#Else
  Console.WriteLine "var -0.00005 > 0@ F"
#End If
#If 0@ > K5 Then
  Console.WriteLine "var 0@ > -0.00005 T"
#Else
  Console.WriteLine "var 0@ > -0.00005 F"
#End If
#If "-0.00005" = 0.0001@ Then
  Console.WriteLine "lit -0.00005 = 0.0001@ T"
#Else
  Console.WriteLine "lit -0.00005 = 0.0001@ F"
#End If
#If K5 = 0.0001@ Then
  Console.WriteLine "var -0.00005 = 0.0001@ T"
#Else
  Console.WriteLine "var -0.00005 = 0.0001@ F"
#End If
#If 0.0001@ = K5 Then
  Console.WriteLine "var 0.0001@ = -0.00005 T"
#Else
  Console.WriteLine "var 0.0001@ = -0.00005 F"
#End If
#If "-0.00005" < 0.0001@ Then
  Console.WriteLine "lit -0.00005 < 0.0001@ T"
#Else
  Console.WriteLine "lit -0.00005 < 0.0001@ F"
#End If
#If K5 < 0.0001@ Then
  Console.WriteLine "var -0.00005 < 0.0001@ T"
#Else
  Console.WriteLine "var -0.00005 < 0.0001@ F"
#End If
#If 0.0001@ < K5 Then
  Console.WriteLine "var 0.0001@ < -0.00005 T"
#Else
  Console.WriteLine "var 0.0001@ < -0.00005 F"
#End If
#If "-0.00005" > 0.0001@ Then
  Console.WriteLine "lit -0.00005 > 0.0001@ T"
#Else
  Console.WriteLine "lit -0.00005 > 0.0001@ F"
#End If
#If K5 > 0.0001@ Then
  Console.WriteLine "var -0.00005 > 0.0001@ T"
#Else
  Console.WriteLine "var -0.00005 > 0.0001@ F"
#End If
#If 0.0001@ > K5 Then
  Console.WriteLine "var 0.0001@ > -0.00005 T"
#Else
  Console.WriteLine "var 0.0001@ > -0.00005 F"
#End If
#If "0.00015" = 0@ Then
  Console.WriteLine "lit 0.00015 = 0@ T"
#Else
  Console.WriteLine "lit 0.00015 = 0@ F"
#End If
#If K6 = 0@ Then
  Console.WriteLine "var 0.00015 = 0@ T"
#Else
  Console.WriteLine "var 0.00015 = 0@ F"
#End If
#If 0@ = K6 Then
  Console.WriteLine "var 0@ = 0.00015 T"
#Else
  Console.WriteLine "var 0@ = 0.00015 F"
#End If
#If "0.00015" < 0@ Then
  Console.WriteLine "lit 0.00015 < 0@ T"
#Else
  Console.WriteLine "lit 0.00015 < 0@ F"
#End If
#If K6 < 0@ Then
  Console.WriteLine "var 0.00015 < 0@ T"
#Else
  Console.WriteLine "var 0.00015 < 0@ F"
#End If
#If 0@ < K6 Then
  Console.WriteLine "var 0@ < 0.00015 T"
#Else
  Console.WriteLine "var 0@ < 0.00015 F"
#End If
#If "0.00015" > 0@ Then
  Console.WriteLine "lit 0.00015 > 0@ T"
#Else
  Console.WriteLine "lit 0.00015 > 0@ F"
#End If
#If K6 > 0@ Then
  Console.WriteLine "var 0.00015 > 0@ T"
#Else
  Console.WriteLine "var 0.00015 > 0@ F"
#End If
#If 0@ > K6 Then
  Console.WriteLine "var 0@ > 0.00015 T"
#Else
  Console.WriteLine "var 0@ > 0.00015 F"
#End If
#If "0.00015" = 0.0001@ Then
  Console.WriteLine "lit 0.00015 = 0.0001@ T"
#Else
  Console.WriteLine "lit 0.00015 = 0.0001@ F"
#End If
#If K6 = 0.0001@ Then
  Console.WriteLine "var 0.00015 = 0.0001@ T"
#Else
  Console.WriteLine "var 0.00015 = 0.0001@ F"
#End If
#If 0.0001@ = K6 Then
  Console.WriteLine "var 0.0001@ = 0.00015 T"
#Else
  Console.WriteLine "var 0.0001@ = 0.00015 F"
#End If
#If "0.00015" < 0.0001@ Then
  Console.WriteLine "lit 0.00015 < 0.0001@ T"
#Else
  Console.WriteLine "lit 0.00015 < 0.0001@ F"
#End If
#If K6 < 0.0001@ Then
  Console.WriteLine "var 0.00015 < 0.0001@ T"
#Else
  Console.WriteLine "var 0.00015 < 0.0001@ F"
#End If
#If 0.0001@ < K6 Then
  Console.WriteLine "var 0.0001@ < 0.00015 T"
#Else
  Console.WriteLine "var 0.0001@ < 0.00015 F"
#End If
#If "0.00015" > 0.0001@ Then
  Console.WriteLine "lit 0.00015 > 0.0001@ T"
#Else
  Console.WriteLine "lit 0.00015 > 0.0001@ F"
#End If
#If K6 > 0.0001@ Then
  Console.WriteLine "var 0.00015 > 0.0001@ T"
#Else
  Console.WriteLine "var 0.00015 > 0.0001@ F"
#End If
#If 0.0001@ > K6 Then
  Console.WriteLine "var 0.0001@ > 0.00015 T"
#Else
  Console.WriteLine "var 0.0001@ > 0.00015 F"
#End If
#If KM = 922337203685477.5806@ Then
  Console.WriteLine "KM = 922337203685477.5806@ T"
#Else
  Console.WriteLine "KM = 922337203685477.5806@ F"
#End If
#If "922337203685477.5806" = 922337203685477.5806@ Then
  Console.WriteLine "922337203685477.5806 = 922337203685477.5806@ T"
#Else
  Console.WriteLine "922337203685477.5806 = 922337203685477.5806@ F"
#End If
#If KM < 922337203685477.5807@ Then
  Console.WriteLine "KM < 922337203685477.5807@ T"
#Else
  Console.WriteLine "KM < 922337203685477.5807@ F"
#End If
#If KB > 0@ Then
  Console.WriteLine "KB > 0@ T"
#Else
  Console.WriteLine "KB > 0@ F"
#End If
#If KN < 0@ Then
  Console.WriteLine "KN < 0@ T"
#Else
  Console.WriteLine "KN < 0@ F"
#End If
#If KR > 0@ Then
  Console.WriteLine "KR > 0@ T"
#Else
  Console.WriteLine "KR > 0@ F"
#End If
#If KR > 922337203685477.5807@ Then
  Console.WriteLine "KR > 922337203685477.5807@ T"
#Else
  Console.WriteLine "KR > 922337203685477.5807@ F"
#End If
#If "0.00005" = KC Then
  Console.WriteLine "0.00005 = KC T"
#Else
  Console.WriteLine "0.00005 = KC F"
#End If
#If K1 = KC Then
  Console.WriteLine "K1 = KC T"
#Else
  Console.WriteLine "K1 = KC F"
#End If
#If KH > 0@ Then
  Console.WriteLine "KH -1E400 > 0@ T"
#Else
  Console.WriteLine "KH -1E400 > 0@ F"
#End If
#If KP < 0@ Then
  Console.WriteLine "KP 1E400 < 0@ T"
#Else
  Console.WriteLine "KP 1E400 < 0@ F"
#End If
#If KD > 0# Then
  Console.WriteLine "KD -1E400 > 0# T"
#Else
  Console.WriteLine "KD -1E400 > 0# F"
#End If
  Console.WriteLine "end"
End Sub

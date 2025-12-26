Attribute VB_Name = "vbMath2"
Option Explicit

Global Const PI = 3.14159265358979
Global Const INFINITY = 1E+300


Public Function Odd(x As Double) As Double
  Select Case Sgn(x)
  Case -1
    Odd = Fix(x / 2) * 2 - 1
  Case 0
    Odd = 1
  Case 1
    Odd = Fix(x / 2) * 2 + 1
  End Select
End Function

Public Function Even(x As Double) As Double
  Select Case Sgn(x)
  Case -1
    Even = Fix((x - 1) / 2) * 2
  Case 0
    Even = 0
  Case 1
    Even = Fix((x + 1) / 2) * 2
  End Select
End Function


'============ LOGARITMI ============

Public Function Log10(x As Double) As Double
  On Error Resume Next
  Log10 = Log(x) / Log(10)
End Function

Public Function LogB(x As Double, b As Double) As Double
  On Error Resume Next
  LogB = Log(x) / Log(b)
End Function

    
'============ KOMBINATORIKA ============

Public Function Fact(x As Double) As Double
  On Error Resume Next
  Dim y As Double
  Dim i As Integer
  If x >= 0 Then
    y = 1
    For i = 1 To x
      y = y * i
    Next i
  Else
    y = 1 / 0
  End If
  Fact = y
End Function

Public Function Combin(n As Double, r As Double) As Double
  On Error Resume Next
  Dim y As Double
  Dim i As Integer
  If n > r Then
    y = 1
    For i = r + 1 To n
      y = y * i
    Next i
    Combin = y / Fact(n - r)
  ElseIf n = r Then
    Combin = 1
  Else
    Combin = 1 / 0
  End If
End Function

Public Function Variat(n As Double, r As Double) As Double
  On Error Resume Next
  If n > r Then
    Variat = Fact(n) / Fact(n - r)
  ElseIf n = r Then
    Variat = Fact(n)
  Else
    Variat = 1 / 0
  End If
End Function


'============ TRIGONOMETRIJA ============

Public Function Radians(x As Double) As Double
  On Error Resume Next
  Radians = PI * x / 180
End Function

Public Function Degrees(x As Double) As Double
  On Error Resume Next
  Degrees = 180 * x / PI
End Function

Public Function Ctg(x As Double) As Double
  On Error Resume Next
  Ctg = Cos(x) / Sin(x)
End Function

Public Function Asin(x As Double) As Double
  On Error Resume Next
  If Abs(x) < 1 Then
    Asin = Atn(x / Sqr(1 - x ^ 2))
  ElseIf Abs(x) = 1 Then
    Asin = Sgn(x) * PI / 2
  Else
    Asin = 1 / 0
  End If
End Function

Public Function Acos(x As Double) As Double
  On Error Resume Next
  If Abs(x) < 1 Then
    Acos = -Atn(x / Sqr(1 - x ^ 2)) + PI / 2
  ElseIf x = 1 Then
    Acos = 0
  ElseIf x = -1 Then
    Acos = PI
  Else
    Acos = 1 / 0
  End If
End Function

Public Function Actg(x As Double) As Double
  On Error Resume Next
  Actg = PI / 2 - Atn(x)
End Function

Public Function SinH(x As Double) As Double
  On Error Resume Next
  SinH = (Exp(x) - Exp(-x)) / 2
End Function

Public Function CosH(x As Double) As Double
  On Error Resume Next
  CosH = (Exp(x) + Exp(-x)) / 2
End Function

Public Function TanH(x As Double) As Double
  On Error Resume Next
  TanH = (Exp(x) - Exp(-x)) / (Exp(x) + Exp(-x))
End Function

Public Function AsinH(x As Double) As Double
  On Error Resume Next
  AsinH = Log(x + Sqr(x ^ 2 + 1))
End Function

Public Function AcosH(x As Double) As Double
  On Error Resume Next
  If x >= 1 Then
    AcosH = Log(x + Sqr(x ^ 2 - 1))
  Else
    AcosH = 1 / 0
  End If
End Function

Public Function AtanH(x As Double) As Double
  On Error Resume Next
  If Abs(x) < 1 Then
    AtanH = 1 / 2 * Log((1 + x) / (1 - x))
  Else
    AtanH = 1 / 0
  End If
End Function


'============ RAZLOMCI ============

Public Function Dec2Frac(x As Double, lCmax As Long, ByVal dMinErr As Double, a, b, c) As Double
  '06.11.2004
  Dim bt As Double
  Dim ct As Long
  Dim ax As Double
  Dim tg As Double
  Dim mg As Double
'  On Error Resume Next
  
  If dMinErr <= 0 Then dMinErr = 0.001
  If dMinErr > 0.5 Then dMinErr = 0.5
  
  a = Fix(x)
  ax = x - a
  
  mg = 1
  ct = 0
  While ct < lCmax And mg > dMinErr
    ct = ct + 1
    bt = ax * ct
    tg = Abs(bt - Round(bt))
    If tg < mg Then
      mg = tg
      b = Round(bt)
      c = ct
    End If
  Wend
  
  If Abs(b) = 1 And c = 1 Then
    a = a + Sgn(a)
    b = 0
    c = 1
  End If
  
  Dec2Frac = ax - b / c
  
  If Abs(a) >= 1 Then _
    b = Sgn(b) * b

End Function



'Public Function Funkcija(x As Double) As Double
'  On Error Resume Next
'
'End Function

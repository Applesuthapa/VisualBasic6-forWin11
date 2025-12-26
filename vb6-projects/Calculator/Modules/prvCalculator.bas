Attribute VB_Name = "prvCalculator"
Option Explicit


Public Function CalcBinOper(dVal1 As Double, dVal2 As Double, sOper As String, sErr As String, dValY As Double) As Double
On Error GoTo Greska
  Dim dVal As Double
  
  sErr = ""
  dVal = dVal2
  
  Select Case UCase(sOper)
  Case "+"
    dVal = dVal1 + dVal2
  Case "-"
    dVal = dVal1 - dVal2
  Case "×"
    dVal = dVal1 * dVal2
  Case "÷"
    dVal = dVal1 / dVal2
  Case "X^Y"
    dVal = dVal1 ^ dVal2
  Case "_X^Y"
    dVal = dVal1 ^ (1 / dVal2)
  Case "_+"
    dVal = Sqr(dVal1 ^ 2 + dVal2 ^ 2)
    dValY = Atn(dVal2 / dVal1)
    If CalcAngl = "DEG" Then
      dValY = Degrees(dValY)
    ElseIf CalcAngl = "GRA" Then
      dValY = Degrees(dValY) / 360 * 400
    End If
  Case "_-"
    If CalcAngl = "DEG" Then
      dVal2 = Radians(dVal2)
    ElseIf CalcAngl = "GRA" Then
      dVal2 = Radians(dVal2 / 360 * 400)
    End If
    dVal = dVal1 * Cos(dVal2)
    dValY = dVal1 * Sin(dVal2)
  Case "_×"
    dVal = Variat(dVal1, dVal2)
  Case "_÷"
    dVal = Combin(dVal1, dVal2)
  Case "AND"
    dVal = dVal1 And dVal2
  Case "OR"
    dVal = dVal1 Or dVal2
  Case "XOR"
    dVal = dVal1 Xor dVal2
  End Select
  
  CalcBinOper = dVal
Exit Function
Greska:
  CalcBinOper = 0
  sErr = "- E -"
End Function



Public Function CalcUnOper(dVal1 As Double, sOper As String, sErr As String)
On Error GoTo Greska
  Dim dVal As Double
  
  sErr = ""
  dVal = dVal1
  
  Select Case UCase(sOper)
  Case "SIN", "COS", "TAN"
    If CalcAngl = "DEG" Then
      dVal1 = Radians(dVal1)
    ElseIf CalcAngl = "GRA" Then
      dVal1 = Radians(dVal1 / 360 * 400)
    End If
  End Select
  
  Select Case UCase(sOper)
  Case "SQR"
    If dVal > 0 Then
      dVal = Sqr(dVal1)
    Else
      sErr = "- E -"
    End If
  Case "_SQR"
    dVal = dVal1 ^ 2
  Case "LOG"
    If dVal > 0 Then
      dVal = Log10(dVal1)
    Else
      sErr = "- E -"
    End If
  Case "_LOG"
    dVal = 10 ^ dVal1
  Case "LN"
    If dVal > 0 Then
      dVal = Log(dVal1)
    Else
      sErr = "- E -"
    End If
  Case "_LN"
    dVal = 2.7182818284 ^ dVal1
  Case "SIN"
    dVal = Sin(dVal1)
  Case "_SIN"
    dVal = Asin(dVal1)
  Case "HYPSIN"
    dVal = SinH(dVal1)
  Case "HYP_SIN"
    dVal = AsinH(dVal1)
  Case "COS"
    dVal = Cos(dVal1)
  Case "_COS"
    dVal = Acos(dVal1)
  Case "HYPCOS"
    dVal = CosH(dVal1)
  Case "HYP_COS"
    dVal = AcosH(dVal1)
  Case "TAN"
    dVal = Tan(dVal1)
  Case "_TAN"
    dVal = Atn(dVal1)
  Case "HYPTAN"
    dVal = TanH(dVal1)
  Case "HYP_TAN"
    dVal = AtanH(dVal1)
  Case "_+/-"
    dVal = Sgn(dVal1) * Abs(dVal1) ^ (1 / 3)
  Case "_M IN"
    dVal = 1 / dVal1
  Case "_MR"
    dVal = Fact(dVal1)
  End Select
  
  Select Case UCase(sOper)
  Case "_SIN", "_COS", "_TAN"
    If CalcAngl = "DEG" Then
      dVal = Degrees(dVal)
    ElseIf CalcAngl = "GRA" Then
      dVal = Degrees(dVal) / 360 * 400
    End If
  End Select
  
  CalcUnOper = dVal
Exit Function
Greska:
  CalcUnOper = 0
  sErr = "- E -"
End Function



Public Function CalcNum2Str(ByVal dVal As Double, sFormat As String) As String
  Dim dVarA As Double
  Dim dVarB As Double
  Dim dVarC As Double
  Dim sOut As String
  
  Select Case UCase(Left(sFormat, 3))
  Case "A/B"
    Dec2Frac dVal, 999, 0.001, dVarA, dVarB, dVarC
    If dVarA = 0 Then
      sOut = CStr(dVarB) + "/" + CStr(dVarC)
    Else
      sOut = CStr(dVarA) + "/" + CStr(dVarB) + "/" + CStr(dVarC)
    End If
  Case "ANG"
    dVal = dVal + 0.00001 * Sgn(dVal)
    dVarA = Abs(Fix(dVal))
    dVarB = Fix((Abs(dVal) - dVarA) * 60)
    dVarC = Fix(((Abs(dVal) - dVarA) * 60 - dVarB) * 60)
    sOut = CStr(Sgn(dVal) * dVarA) + "°" + CStr(dVarB) + "°" + CStr(dVarC)
  Case "FIX"
    sOut = Format(dVal, "0." + String(Val(Mid(sFormat, 4)), "0"))
  Case "BIN"
    sOut = Bin(dVal)
  Case "OCT"
    sOut = Oct(dVal)
  Case "HEX"
    sOut = Hex(dVal)
  Case Else
    sOut = Str2(dVal, frmMain.lLocaleID)
  End Select
  
  CalcNum2Str = sOut
End Function


Public Function CalcStr2Num(ByVal sVal As String, sFormat As String) As Double
On Error GoTo Greska
  Dim dVarA As Double
  Dim dVarB As Double
  Dim dVarC As Double
  Dim dOut As Double
  Dim lTmp As Long
  
  sVal = Trim(sVal)
  dOut = Val2(sVal, frmMain.lLocaleID)
  
  Select Case UCase(sFormat)
  Case "BIN"
    dOut = Val2("&B" + sVal, 0)
  Case "OCT"
    dOut = Val2("&O" + sVal, 0)
  Case "HEX"
    dOut = Val2("&H" + sVal, 0)
  Case Else
    If sVal Like "#*/#*/#*" Or sVal Like "-#*/#*/#*" Then
      dVarA = Val(sVal)
      lTmp = InStr(1, sVal, "/") + 1
      dVarB = Val(Mid(sVal, lTmp))
      dVarC = Val(Mid(sVal, InStr(lTmp, sVal, "/") + 1))
      dOut = (Abs(dVarA) + dVarB / dVarC) * Sgn(dVarA)
    ElseIf sVal Like "#*/#*" Then
      dVarB = Val(sVal)
      dVarC = Val(Mid(sVal, InStr(1, sVal, "/") + 1))
      dOut = dVarB / dVarC
    ElseIf sVal Like "#*°#*°#*" Or sVal Like "-#*°#*°#*" Then
      dVarA = Val(sVal)
      lTmp = InStr(1, sVal, "°") + 1
      dVarB = Val(Mid(sVal, lTmp)) / 60
      dVarC = Val(Mid(sVal, InStr(lTmp, sVal, "°") + 1)) / 3600
      dOut = (Abs(dVarA) + dVarB + dVarC) * Sgn(dVarA)
    ElseIf sVal Like "#*°#*" Then
      dVarB = Val(sVal)
      dVarC = Val(Mid(sVal, InStr(1, sVal, "°") + 1)) / 60
      dOut = dVarB + dVarC
    End If
  
  End Select
  
  CalcStr2Num = dOut
Exit Function
Greska:
  CalcStr2Num = 0
End Function


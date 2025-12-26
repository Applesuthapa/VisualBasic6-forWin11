Attribute VB_Name = "prvKeyboard"
Option Explicit

Public bINV As Boolean
Public dMemo As Double
Public sMemoFormat As String
Public bRpt As Boolean
Public bHyp As Boolean
Public sAngl As String
Public sCalcFormat As String
Public sMode As String


Public Function CalcInv() As Boolean
  CalcInv = bINV
End Function

Public Function CalcMemo() As Double
  CalcMemo = dMemo
End Function

Public Function CalcMemoSet(dVal As Double)
  dMemo = dVal
End Function

Public Function CalcRpt() As Boolean
  CalcRpt = bRpt
End Function

Public Function CalcAngl() As String
  CalcAngl = sAngl
End Function

Public Function CalcFormat() As String
  CalcFormat = sCalcFormat
End Function

Public Function CalcFormatSet(sString As String)
  sCalcFormat = sString
End Function

Public Function CalcMode() As String
  CalcMode = sMode
End Function

Public Function CalcModeSet(sString As String)
  sMode = sString
End Function



Public Function SetKeyboardMode(ByVal sMode As String, ByVal sFormat As String)
  sFormat = UCase(sFormat)
  sMode = UCase(sMode)
  
  Select Case sMode
  Case "MODE"
    SetLabRow 38, "| inv|    |    |    |    |    |"
    SetKeyRow 38, "|    |MODE| Def|    |    |    |"
    SetLabRow 32, "|    |    |    |    |    |    |"
    SetKeyRow 32, "|Calc|Math|Unit| Cmp|    |    |"
    SetLabRow 26, "|    |    |    |    |    |    |"
    SetKeyRow 26, "|Clck|    |    |    |    |    |"
    SetLabRow 20, "|    |    |    |    |    |    |"
    SetKeyRow 20, "|Dict|Tran| Ans|    |    |    |"
    SetLabRow 15, "|    |    |    |    |    |"
    SetKeyRow 15, "| FIX| SCI| NRM|  C |  AC|"
    SetLabRow 10, "|    |    |    |    |    |"
    SetKeyRow 10, "| DEG| RAD| GRA|    |    |"
     SetLabRow 5, "|    |    |    |    |    |"
     SetKeyRow 5, "| BIN| OCT| HEX|    |    |"
     SetLabRow 0, "|    |    |    |    |    |"
     SetKeyRow 0, "| DEC| SD |    |    |    |"
  Case "CALC", "CALC-DEC", "CALC-BIN", "CALC-OCT", "CALC-HEX"
    SetLabRow 38, "| inv|    |    |    |    | dx |"
    SetKeyRow 38, "|    |MODE| Def|  _ |root|intg|"
    SetLabRow 32, "|    |    |    |    |    |    |"
    SetKeyRow 32, "| var|f(x)| sqr| log| ln | x^y|"
    SetLabRow 26, "|    | <--|    |    |    |    |"
    SetKeyRow 26, "| a/b|°" + Chr(146) + " " + Chr(148) + "| hyp| sin| cos| tan|"
    SetLabRow 20, "| 3rt| X-M|    |    | 1/x| x! |"
    SetKeyRow 20, "| +/-| X-Y|(---|---)|M in| MR |"
    SetLabRow 15, "| ~x | Qn |Qn-1|    |    |"
    SetKeyRow 15, "|  7 |  8 |  9 |  C |  AC|"
    SetLabRow 10, "|SumS|SumX|  n | nPr| nCr|"
    SetKeyRow 10, "|  4 |  5 |  6 |  × |  ÷ |"
     SetLabRow 5, "|  i |    |    | R>P| P>R|"
     SetKeyRow 5, "|  1 |  2 |  3 |  + |  - |"
     SetLabRow 0, "| rnd| ran| pi |  % | M- |"
     SetKeyRow 0, "|  0 |  . | EXP|  = | M+ |"
  End Select
  
  If sMode = "CALC" And (sFormat = "BIN" Or sFormat = "OCT" Or sFormat = "HEX") Then
    SetKeyRow 32, "| var|f(x)| AND| OR | XOR| x^y|"
    Select Case sFormat
    Case "BIN"
      SetKeyRow 15, "|    |    |    |  C |  AC|"
      SetKeyRow 10, "|    |    |    |  × |  ÷ |"
       SetKeyRow 5, "|  1 |    |    |  + |  - |"
    Case "OCT"
      SetKeyRow 15, "|  7 |    |    |  C |  AC|"
    Case "HEX"
      SetKeyRow 26, "|  A |  B |  C |  D |  E |  F |"
    End Select
  End If
  
  frmMain.cmdKey(18).Tag = "CE"
  frmMain.cmdKey(38).Tag = "INV"
End Function


Public Function SetKeyRow(iStart As Integer, sKeys As String)
  Dim i As Integer
  For i = 0 To (Len(sKeys) - 1) / 5 - 1
    SetKey iStart + i, Trim(Mid(sKeys, i * 5 + 2, 4)), True
  Next
End Function

Public Function SetLabRow(iStart As Integer, sKeys As String)
  Dim i As Integer
  For i = 0 To (Len(sKeys) - 1) / 5 - 1
    SetKey iStart + i, Trim(Mid(sKeys, i * 5 + 2, 4)), False
  Next
End Function


Public Function SetKey(iIndex As Integer, sChar As String, bKey As Boolean)
  Dim sSym As String
  
  Select Case sChar
  Case "pi"
    sSym = Chr(112)
  Case "sqr"
    sSym = Chr(214)
  Case "3rt"
    sSym = "3" + Chr(214)
  Case "intg"
    sSym = Chr(242)
  Case "<--"
    sSym = Chr(172)
  Case "SumS"
    sSym = Chr(83) + Chr(180) + "2"
  Case "SumX"
    sSym = Chr(83) + Chr(180)
  Case "~x"
    sSym = Chr(216) + Chr(180)
  Case "Qn"
    sSym = Chr(115) + Chr(104)
  Case "Qn-1"
    sSym = Chr(115) + Chr(104) + "-1"
  Case Else
    sSym = ""
  End Select
  
  With frmMain
    If bKey Then .cmdKey(iIndex).Tag = sChar
    If sSym <> "" Then
      If bKey Then
        .cmdKey(iIndex).FontName = "Symbol"
        .cmdKey(iIndex).Caption = sSym
      Else
        .lblKey(iIndex).FontName = "Symbol"
        .lblKey(iIndex).Caption = sSym
      End If
    Else
      If bKey Then
        .cmdKey(iIndex).FontName = "Arial"
        .cmdKey(iIndex).FontName = "Arial"
        .cmdKey(iIndex).Caption = sChar
      Else
        .lblKey(iIndex).FontName = "Arial"
        .lblKey(iIndex).Caption = sChar
      End If
    End If
  End With
  
End Function


'========================================================

Public Function CalcFunc(ByVal sKey As String) As String
  Static lSec As Long
  
  sKey = UCase(sKey)
  
  Select Case sKey
  Case "MODE"
    sMode = sKey
    SetKeyboardMode sMode, sCalcFormat
  Case "DEG", "RAD", "GRA"
    sMode = "CALC"
    sCalcFormat = "DEC"
    SetKeyboardMode sMode, sCalcFormat
    sAngl = sKey
  Case "FIX" ', "SCI"
    lSec = 1
    sMode = "CALC"
    sCalcFormat = sKey
    SetKeyboardMode sMode, sCalcFormat
  Case "CALC", "NRM", "DEC", "BIN", "OCT", "HEX"
    sMode = "CALC"
    If sAngl = "" Then sAngl = "DEG"
    If sCalcFormat = "" Then sCalcFormat = "DEC"
    If sKey <> "CALC" Then sCalcFormat = sKey
    If sKey = "NRM" Then sCalcFormat = "DEC"
    SetKeyboardMode sMode, sCalcFormat
  Case "SD", "SCI", "MATH", "UNIT", "CMP", "CLCK", "DICT", "TRAN", "ANS"
    MsgBox "Under construction", vbInformation, App.Title
  End Select
  
  If lSec > 0 Then
    Select Case sKey
    Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9"
      lSec = lSec - 1
      If sCalcFormat = "FIX" Then sCalcFormat = "FIX" + sKey
      sKey = ""
    Case "AC"
      If sCalcFormat = "FIX" Then sCalcFormat = "DEC"
      lSec = lSec - 1
    End Select
  End If
  
  If lSec = 0 Then CalcFunc = CalcKey(sKey)
End Function


Public Function CalcKey(ByVal sKey As String) As String
  Dim sErr As String
  Dim i As Long
  Dim iTmp As Long
  Static sDisp As String
  Static sLastKey As String
  Static dLastVal As Double
  Static sLastOper As String
  Static iTypeKey As Integer
  Static dValY As Double
  Static dRpt As Double
  Static dVal As Double
  Static lReg As Long
  Static lBrc As Long
  Static dRegVal(20) As Double
  Static sRegOper(20) As String
  
  sKey = UCase(sKey)
  sDisp = frmMain.txtDisplay.Text
'  dVal = CalcStr2Num(sDisp, sCalcFormat)
  
  If sKey = "HYP" Then bHyp = True
  If bINV Then
    sKey = "_" + sKey
    If Not bHyp Then bINV = False
  End If
  
  Select Case sKey
  
  Case "INV"
    bINV = True
  Case "_INV"
    bINV = False
  
  Case "AC"
    If sCalcFormat = "A/B" Or sCalcFormat = "DEC->A/B" Then sCalcFormat = "DEC"
    bRpt = False
    bHyp = False
    dVal = 0
    dValY = 0
    dLastVal = 0
    sLastOper = ""
    lReg = 0
    lBrc = 0
    iTypeKey = 0
  Case "CE"
    bHyp = False
    dVal = 0
    iTypeKey = 0
  
  Case "X-Y"
    Swap dVal, dValY
    iTypeKey = 0
  Case "_X-Y"
    Swap dVal, dMemo
    iTypeKey = 0
  Case "M IN"
    sMemoFormat = sCalcFormat
    dMemo = dVal
  Case "MR"
    If sMemoFormat = "A/B" Then sCalcFormat = "A/B"
    dVal = dMemo
  Case "M+"
    sMemoFormat = sCalcFormat
    dMemo = dMemo + dVal
  Case "_M+"
    sMemoFormat = sCalcFormat
    dMemo = dMemo - dVal
  
  Case "+/-", "EXP", "I", ".", "0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "A", "B", "C", "D", "E", "F"
    If iTypeKey <> 1 Or Left(sDisp, 1) = "(" Then
      sDisp = ""
      If sKey = "EXP" Then
        dVal = PI
        sKey = ""
        iTypeKey = 2
      End If
    End If
    If sKey = "+/-" And Right(sDisp, 1) = "E" Then
      sKey = "-"
    ElseIf sKey = "+/-" Then
      dVal = -dVal
      sKey = ""
      iTypeKey = 2
    End If
    If sKey <> "" Then
      If sKey = "I" Then sKey = "i"
      If sKey = "EXP" Then sKey = "E"
      If sKey = "E" And Right(sDisp, 1) = "E" Then sKey = ""
      sDisp = sDisp + sKey
      dVal = CalcStr2Num(sDisp, sCalcFormat)
      iTypeKey = 1
    End If
    
  Case "A/B"
    If iTypeKey = 1 Then
      sDisp = sDisp + "/"
      sCalcFormat = "A/B"
    Else
      If sCalcFormat <> "A/B" Then
        sCalcFormat = "A/B"
      Else
        sCalcFormat = "DEC"
      End If
      sDisp = CalcNum2Str(dVal, sCalcFormat)
    End If
  
  Case "°’ ”"
    If iTypeKey = 1 Then
      sDisp = sDisp + "°"
      sCalcFormat = "DEC"
    End If
  
  Case "_°’ ”"
    sCalcFormat = "ANG"
    iTypeKey = 0
  
  Case "SIN", "_SIN", "COS", "_COS", "TAN", "_TAN"
    If bHyp Then
      sKey = "HYP" + sKey
      bHyp = False
      bINV = False
    End If
    dVal = CalcUnOper(dVal, sKey, sErr)
    iTypeKey = 2
  
  Case "_SQR", "SQR", "LOG", "_LOG", "LN", "_LN", "_+/-", "_M IN", "_MR"
    dVal = CalcUnOper(dVal, sKey, sErr)
    iTypeKey = 2
  
  Case "+", "-", "×", "÷", "X^Y", "_X^Y", "_+", "_-", "_×", "_÷", "AND", "OR", "XOR"
    iTmp = OperPri(sKey) - OperPri(sLastOper)
    If iTmp > 0 And sLastOper <> "" Then
      For i = 1 To iTmp
        lReg = lReg + 1
        If lReg <= 20 Then
          dRegVal(lReg) = dLastVal
          sRegOper(lReg) = sLastOper
          sLastOper = ""
        End If
      Next
    ElseIf iTmp < 0 And sLastOper <> "" And bRpt = False Then
      For i = 1 To -iTmp
        If lReg > 0 Then
          dVal = CalcBinOper(dLastVal, dVal, sLastOper, sErr, dValY)
          dLastVal = dRegVal(lReg)
          sLastOper = sRegOper(lReg)
          lReg = lReg - 1
        End If
      Next
      dVal = CalcBinOper(dLastVal, dVal, sLastOper, sErr, dValY)
    Else
      If sLastOper = sLastKey And sKey = sLastKey Then
        bRpt = Not (bRpt)
        dRpt = dVal
      ElseIf sLastOper <> sLastKey Then
        If Not bRpt Then dVal = CalcBinOper(dLastVal, dVal, sLastOper, sErr, dValY)
        bRpt = False
      Else
        bRpt = False
      End If
    End If
    sLastOper = sKey
    dLastVal = dVal
    iTypeKey = 3
  
  Case "(---"
    lReg = lReg + 1
    lBrc = lBrc + 1
    If lReg <= 20 Then
      dRegVal(lReg) = dVal
      sRegOper(lReg) = sLastOper
      sLastOper = ""
      sDisp = "( '" + CStr(lBrc) + "'     "
    End If
    iTypeKey = 1
    
  Case "---)"
    If lReg > 0 Then
      While lReg > lBrc
        dVal = CalcBinOper(dLastVal, dVal, sLastOper, sErr, dValY)
        dLastVal = dRegVal(lReg)
        sLastOper = sRegOper(lReg)
        lReg = lReg - 1
      Wend
      dVal = CalcBinOper(dLastVal, dVal, sLastOper, sErr, dValY)
      dLastVal = dRegVal(lReg)
      sLastOper = sRegOper(lReg)
      lReg = lReg - 1
    End If
    iTypeKey = 3
  
  End Select
  
  If sKey = "=" Then
    If bRpt Then
      dLastVal = dVal
      dVal = dRpt
    End If
    While lReg > 0
      dVal = CalcBinOper(dLastVal, dVal, sLastOper, sErr, dValY)
      dLastVal = dRegVal(lReg)
      sLastOper = sRegOper(lReg)
      lReg = lReg - 1
    Wend
    lReg = 0
    dVal = CalcBinOper(dLastVal, dVal, sLastOper, sErr, dValY)
    If Not bRpt Then sLastOper = ""
    iTypeKey = 3
  End If
  sLastKey = sKey
  
  Select Case sMode
  Case "CALC"
    If sErr <> "" Then
      CalcKey = sErr
    ElseIf iTypeKey <> 1 Then
      CalcKey = CalcNum2Str(dVal, sCalcFormat)
      If sCalcFormat = "ANG" Then sCalcFormat = "DEC"
    Else
      CalcKey = sDisp
    End If
  Case Else
    CalcKey = sDisp
  End Select

End Function


Public Function OperPri(sOper As String) As Long
  Dim lPri As Long
  Select Case UCase(sOper)
  Case "+", "-", "AND"
    lPri = 1
  Case "×", "÷", "*", "/", "OR", "XOR"
    lPri = 2
  Case "X^Y", "_X^Y"
    lPri = 3
  Case "_+", "_-", "_×", "_÷"
    lPri = 4
  End Select
  OperPri = lPri
End Function

Attribute VB_Name = "mthComplex"
Option Explicit

Public Type xComplex
  r As Double 'Real
  i As Double 'Imag
End Type


Public Function CxStr2(cVal As xComplex, lLocaleID As Long) As String
  Dim dReal As Double
  Dim dImag As Double
  Dim sOut As String
  
  dReal = cVal.r
  dImag = cVal.i
  
  If dReal <> 0 And dImag = 0 Then
    sOut = CStr(dReal)
  ElseIf dReal <> 0 And dImag <> 0 Then
    If dImag > 0 Then
      sOut = CStr(dReal) + " + " + CStr(dImag) + "i"
    Else
      sOut = CStr(dReal) + " - " + CStr(-dImag) + "i"
    End If
  ElseIf dReal = 0 And dImag <> 0 Then
    sOut = CStr(dImag) + "i"
  ElseIf dReal = 0 And dImag = 0 Then
    sOut = "0"
  End If
  
  sOut = Replace(sOut, "1i", "i")
  
  Select Case lLocaleID
  Case &H409, &H809 'ENU/ENG
    sOut = Trim(Replace(sOut, ",", "."))
  Case Else
    sOut = Trim(Replace(sOut, ".", ","))
  End Select

CxStr2 = sOut
End Function


Public Function CxVal2(ByVal sString, lLocaleID As Long) As xComplex
  Dim sReal As String
  Dim sImag As String
  Dim lTmp1 As Long
  Dim lTmp2 As Long
  
  sString = LCase(Trim(sString))
  sString = Replace(sString, " ", "")
  
  Select Case lLocaleID
  Case &H409, &H809 'ENU/ENG
  Case Else
    sString = Replace(sString, ",", ".")
  End Select
  
  If Left(sString, 1) <> "-" And Left(sString, 1) <> "+" Then sString = "+" + sString
  
  lTmp1 = InStr(2, sString, "+") + InStr(2, sString, "-")
  lTmp2 = InStr(1, sString, "i")
  
  If lTmp1 = 0 And lTmp2 = 0 Then
    sReal = sString
    sImag = ""
  ElseIf lTmp1 > 0 And lTmp2 > 0 Then
    sReal = Left(sString, lTmp1 - 1)
    sImag = Mid(sString, lTmp1)
  ElseIf lTmp1 = 0 And lTmp2 > 0 Then
    sReal = ""
    sImag = sString
  End If
    
  If sImag = "+i" Then sImag = "+1i"
  If sImag = "-i" Then sImag = "-1i"
  
  CxVal2.r = Val(sReal)
  CxVal2.i = Val(sImag)
End Function



Public Function CxAdd(cVal1 As xComplex, cVal2 As xComplex) As xComplex
  CxAdd.r = cVal1.r + cVal2.r
  CxAdd.i = cVal1.i + cVal2.i
End Function

Public Function CxSub(cVal1 As xComplex, cVal2 As xComplex) As xComplex
  CxSub.r = cVal1.r - cVal2.r
  CxSub.i = cVal1.i - cVal2.i
End Function

Public Function CxMul(cVal1 As xComplex, cVal2 As xComplex) As xComplex
  CxMul.r = cVal1.r * cVal2.r
  CxMul.i = cVal1.i * cVal2.i '!!!
End Function

Public Function CxDiv(cVal1 As xComplex, cVal2 As xComplex) As xComplex
  CxDiv.r = cVal1.r / cVal2.r
  CxDiv.i = cVal1.i / cVal2.i '!!!
End Function

Public Function CxSqrt(cVal As xComplex) As xComplex
  If cVal.r >= 0 Then
    cVal.r = Sqr(Abs(cVal.r))
    cVal.i = 0
  Else
    cVal.i = Sqr(Abs(cVal.r))
    cVal.r = 0
  End If
  CxSqrt = cVal
End Function


'------------------------------------------------------------

Public Function sAdd(sStr1 As String, sStr2 As String) As String
  sAdd = CxStr2(CxAdd(CxVal2(sStr1, 0), CxVal2(sStr2, 0)), 0)
End Function

Public Function sMul(sStr1 As String, sStr2 As String) As String
  sMul = CxStr2(CxMul(CxVal2(sStr1, 0), CxVal2(sStr2, 0)), 0)
End Function

Public Function sSqrt(sStr As String) As String
  sSqrt = CxStr2(CxSqrt(CxVal2(sStr, 0)), 0)
End Function


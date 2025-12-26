Attribute VB_Name = "vbStrings2"
Option Explicit

' FUNCTIONS:

' MidR; CutR; SntCase; FromTo; StrFromTo; ReplaceStrFromTo; FindNum;

' --- Test ---
' IsVoc

' --- Locale ---
' LocaleID; Language
' DecSym; MonthName2; WeekdayName2

' --- Conversion ---
' String2Array; Array2String
' Bin; Val2; Str2; Str2Num
' Str2DateSerial; IntlStr2Date
' dbSqlDate; dbSqlNum; dbCStr
' Roman
' Uni2Ascii; Str2IP
' Phone2dbl

' --- Format ---
' Format2
' GetFormat2

'============================================================

Public Function MidR(sString As String, lStart As Long, lLength As Long) As String
  '21.12.2003
  MidR = Left(Right(sString, lStart), lLength)
End Function

Public Function CutR(sString As String, lLength As Long) As String
  '21.12.2003
  Dim lStrLen As Long
  lStrLen = Len(sString)
  
  If lStrLen >= lLength Then
    CutR = Left(sString, lStrLen - lLength)
  Else
    CutR = ""
  End If
End Function

Public Function SntCase(sString As String) As String
  '28.07.2003
  SntCase = UCase(Left(sString, 1)) + LCase(Mid(sString, 2))
End Function

Public Function FromTo(sString As String, lFrom As Long, lTo As Long) As String
  '04.01.2002.
  FromTo = Mid(sString, lFrom, lTo - lFrom + 1)
End Function

Public Function StrFromTo(lStart As Long, sString As String, sFrom As String, sTo As String) As String
  '03.01.2002.
  Dim lFrom, lTo As Long
  
  lFrom = InStr(lStart, sString, sFrom) + Len(sFrom)
  If lFrom > Len(sFrom) Then
    lTo = InStr(lFrom, sString, sTo)
    If lTo <> 0 Then
      StrFromTo = Mid(sString, lFrom, lTo - lFrom)
    Else
      StrFromTo = ""
    End If
  Else
    StrFromTo = ""
  End If
End Function

Public Function ReplaceStrFromTo(lStart As Long, sString As String, sFrom As String, sTo As String, sReplace As String) As String
  '03.01.2002.
  Dim lFrom, lTo As Long
  
  lFrom = InStr(1, sString, sFrom) + Len(sFrom)
  If lFrom > Len(sFrom) Then
    lTo = InStr(lFrom, sString, sTo)
    If lTo <> 0 Then
      ReplaceStrFromTo = Mid(sString, lStart, lFrom - lStart) + sReplace + Mid(sString, lTo)
    Else
      ReplaceStrFromTo = sString
    End If
  Else
    ReplaceStrFromTo = sString
  End If
End Function

Public Function FindNum(sString As String, sDec As String, lFrom As Long, lTo As Long) As Double
  '18.06.2003.
  Dim bFndStart As Boolean
  Dim bFndEnd As Boolean
  Dim sNum As String
  Dim i As Long
  Dim sChr As String
  Dim lf As Long
  Dim sVal As String
    
  sNum = "01234567890"
  
  bFndStart = False
  bFndEnd = False
  
  If lFrom > Len(sString) Then lFrom = Len(sString)
  If lFrom <= 0 Then lFrom = 1
  If lTo <= 0 Then lTo = Len(sString)
  If lTo > Len(sString) Then lTo = Len(sString)
  
  For i = lFrom To lTo
    sChr = Mid(sString, i, 1)
    lf = InStr(1, sNum + sDec, sChr)
    If lf <> 0 And bFndStart = False Then
      bFndStart = True
      lFrom = i
    End If
    If lf = 0 And bFndStart = True And bFndEnd = False Then
      bFndEnd = True
      lTo = i - 1
    End If
  Next i
  
  If bFndStart = True And bFndEnd = False Then
    lTo = Len(sString)
  End If
  
  If lFrom > 1 Then
    sChr = Mid(sString, lFrom - 1, 1)
    If sChr = "+" Or sChr = "-" Then
      lFrom = lFrom - 1
    End If
  End If
  
  If bFndStart = True Then
    sVal = Mid(sString, lFrom, lTo - lFrom + 1)
    If sDec = "," Then
      lf = InStr(1, sVal, ",")
      If lf <> 0 Then
        sVal = Mid(sVal, 1, lf - 1) + "." + Mid(sVal, lf + 1)
      End If
    End If
    FindNum = Val(sVal)
  Else
    lFrom = 0 'Num not found
  End If
  
End Function




Public Function IsVoc(ByVal sChar As String, lLocaleID As Long) As Boolean
  '19.08.2002.
  '25.06.2005. > New
  sChar = Left(StrConv(sChar, vbUpperCase, lLocaleID), 1)
  
  Select Case lLocaleID
  Case &HC1A
    IsVoc = (sChar = "À" Or sChar = "Å" Or sChar = "È" Or sChar = "Î" Or sChar = "Ó")
  Case Else
    IsVoc = (sChar = "A" Or sChar = "E" Or sChar = "I" Or sChar = "O" Or sChar = "U")
  End Select
  
End Function




Public Function LocaleID(sLanguage As String) As Long
  '25.06.2005 ; > 20.07.2005 Case -> Str
  Dim iTmp As Integer
  iTmp = InStr(1, ArrayLanguage, "|" + sLanguage + "  |", vbTextCompare)
  If iTmp > 0 Then
    LocaleID = Val(Mid(ArrayLocaleID, iTmp + 1, 5))
  Else
    LocaleID = 0
  End If
End Function

Public Function Language(lLocaleID As Long) As String
  '20.07.2005
  Dim iTmp As Integer
  iTmp = InStr(1, ArrayLocaleID, "|" + Format(lLocaleID, "00000") + "|")
  If iTmp > 0 Then
    Language = Mid(ArrayLanguage, iTmp + 1, 3)
  Else
    Language = ""
  End If
End Function

Private Function ArrayLocaleID() As String
  ArrayLocaleID = "|02057|01033|10266|02074|03098|01050|01031|"
End Function

Private Function ArrayLanguage() As String
  ArrayLanguage = "|ENG  |ENU  |MNL  |SRL  |SRB  |HRV  |DEU  |"
End Function

Public Function DecSym(lLocaleID As Long) As String
  '16.08.2002.
  Select Case lLocaleID
  Case 2074, 3098, 10266, 1050, 1031 'SRL, SRB, MNL, HRV, DEU
    DecSym = ","
  Case Else
    DecSym = "."
  End Select
End Function

Public Function MonthName2(ByVal lMonth As Long, bAbbreviate As Boolean, ByVal lLocaleID As Long) As String
  Dim sMonths As String
  Dim iTmp As Integer
  Dim sTmp As String
  
  If lLocaleID = 0 Then lLocaleID = GetLocLocaleID
  Select Case lLocaleID
  Case 2057, 1033: sMonths = "01january|02february|03march|04april|05may|06june|07july|08august|09september|10october|11november|12december|"
  Case 2074, 10266: sMonths = "01januar|02februar|03mart|04april|05maj|06jun|07jul|08avgust|09septembar|10oktobar|11novembar|12decembar|"
  Case Else: sMonths = ""
  End Select
  If sMonths <> "" And lMonth >= 1 And lMonth <= 12 Then
    iTmp = InStr(1, sMonths, Format(lMonth, "00"))
    sTmp = Mid(sMonths, iTmp + 2, InStr(iTmp + 2, sMonths, "|") - iTmp - 2)
  Else
    sTmp = "???"
  End If
  
  If bAbbreviate Then
    MonthName2 = Left(sTmp, 3)
  Else
    MonthName2 = sTmp
  End If
End Function

Public Function WeekdayName2(ByVal lWeekday As Long, bAbbreviate As Boolean, ByVal lFirstDayOfWeek As VbDayOfWeek, ByVal lLocaleID As Long) As String
  Dim sDays As String
  Dim iTmp As Integer
  Dim sTmp As String
  
  If lLocaleID = 0 Then lLocaleID = GetLocLocaleID
  Select Case lLocaleID
  Case 2057, 1033: sDays = "01Monday|02Tuesday|03Wednesday|04Thursday|05Friday|06Saturday|07Sunday|"
  Case 10266: sDays = "01ponedeljak|02utorak|03srijeda|04èetvrtak|05petak|06subota|07nedelja|"
  Case 2074: sDays = "01ponedeljak|02utorak|03sreda|04èetvrtak|05petak|06subota|07nedelja|"
  Case Else: sDays = ""
  End Select
  If sDays <> "" And lWeekday >= 1 And lWeekday <= 7 Then
    If lFirstDayOfWeek <= 0 Then lFirstDayOfWeek = GetLocFirstDayOfWeek + 2
    lWeekday = lWeekday + lFirstDayOfWeek - 2
    If lWeekday = 0 Then lWeekday = 7
    If lWeekday > 7 Then lWeekday = lWeekday - 7
    iTmp = InStr(1, sDays, Format(lWeekday, "00"))
    sTmp = Mid(sDays, iTmp + 2, InStr(iTmp + 2, sDays, "|") - iTmp - 2)
  Else
    sTmp = "???"
  End If
  
  If bAbbreviate Then
    WeekdayName2 = Left(sTmp, 3)
  Else
    WeekdayName2 = sTmp
  End If
End Function




Public Function String2Array(sString As String, sCR As String, sArray() As String) As Long
  '08.01.1999.; 04.11.2004.
  Dim iCR As Integer
  Dim f As Long
  Dim lf As Long
  Dim n As Long
  
  iCR = Len(sCR)
  
  n = 0
  f = InStr(1, sString, sCR)
  If f <> 0 Then
    lf = 1
    Do
      n = n + 1
      sArray(n) = Mid(sString, lf, f - lf)
      lf = f + iCR
      f = InStr(lf, sString, sCR)
    Loop Until f = 0
  End If
  
  sArray(0) = Str(n)
  String2Array = n
End Function

Public Function Array2String(sArray() As String, sCR As String) As String
  '08.01.1999.; 04.11.2004.
  Dim i As Long
  Dim sOut As String
  
  sOut = ""
  For i = 1 To Val(sArray(0))
    sOut = sOut + sArray(i) + sCR
  Next i
  
  Array2String = sOut
End Function

Public Function Bin(ByVal dNumber As Double) As String
  '20.02.2005.
  Dim sBin As String
  Dim dTmp As Double
  
  dTmp = dNumber
  If dTmp = 0 Then sBin = "0"
  While Int(dTmp) > 0
    dTmp = dTmp / 2
    If dTmp - Int(dTmp) < 0.5 Then
      sBin = "0" + sBin
    Else
      sBin = "1" + sBin
    End If
  Wend
  
  Bin = sBin
End Function

Public Function Val2(ByVal sString As String, lLocaleID As Long) As Double
  '04.12.2005.
  Dim i As Long
  Dim dVal As Double
  
  Select Case lLocaleID
  Case 1033, 2057 'ENU/ENG
  Case Else
    sString = Replace(sString, ",", ".")
  End Select
  
  If Left(sString, 2) = "&B" Then
    sString = Mid(sString, 3)
    For i = 1 To Len(sString)
      dVal = dVal + 2 ^ (Len(sString) - i) * IIf(Mid(sString, i, 1) = "1", 1, 0)
    Next
    Val2 = dVal
  Else
    Val2 = Val(sString)
  End If
  
End Function

Public Function Str2(ByVal dNumber As Double, lLocaleID As Long) As String
  Select Case lLocaleID
  Case 1033, 2057 'ENU/ENG
    Str2 = Trim(Replace(Str(dNumber), ",", "."))
  Case Else
    Str2 = Trim(Replace(Str(dNumber), ".", ","))
  End Select
  If Left(Str2, 1) = "," Then
    Str2 = "0" + Str2
  ElseIf Left(Str2, 2) = "-," Then
    Str2 = "-0" + Mid(Str2, 2)
  End If
End Function

Public Function Str2Num(sString As String, sDec As String) As Double
  '29.11.2004.
  Str2Num = Val(Replace(sString, sDec, "."))
End Function

Public Function Str2DateSerial(ByVal sString As String, sFormat As String) As Variant
  '18.07.2005. Rewrite
  '16.04.2006. + Time format
  Dim lDate As Long
  Dim iYear As Integer
  Dim iMonth As Integer
  Dim iDay As Integer
  Dim dTime As Double
  Dim iHour As Integer
  Dim iMin As Integer
  Dim iSec As Integer
  Dim bTime As Boolean
  Dim iTmp As Integer
  
  bTime = False
  sString = Trim(sString)
  sString = Replace(sString, "/", ".")
  sString = Replace(sString, ":", ".")
  iTmp = InStr(1, sString, ".")
  If iTmp = 2 Then
    sString = "0" + sString
  End If
  iTmp = InStr(iTmp + 2, sString, ".")
  If iTmp = 5 Then
    sString = Left(sString, 3) + "0" + Mid(sString, 4)
  End If
  
  Select Case sFormat
  
  Case "ddmmyyyy"
    iYear = Val(Mid(sString, 5, 4))
    iMonth = Val(Mid(sString, 3, 2))
    iDay = Val(Mid(sString, 1, 2))
  
  Case "ddmmyy"
    iYear = Val(Mid(sString, 5, 2))
    If iYear > 30 Then
      iYear = iYear + 1900
    Else
      iYear = iYear + 2000
    End If
    iMonth = Val(Mid(sString, 3, 2))
    iDay = Val(Mid(sString, 1, 2))
  
  Case "dd.mm.yyyy", "dd/mm/yyyy", "d.m.yyyy", "d/m/yyyy"
    iYear = Val(Mid(sString, 7, 4))
    iMonth = Val(Mid(sString, 4, 2))
    iDay = Val(Mid(sString, 1, 2))
  
  Case "dd.mm.yy", "dd/mm/yy", "d.m.yy", "d/m/yy"
    iYear = Val(Mid(sString, 7, 2))
    If iYear > 30 Then
      iYear = iYear + 1900
    Else
      iYear = iYear + 2000
    End If
    iMonth = Val(Mid(sString, 4, 2))
    iDay = Val(Mid(sString, 1, 2))
  
  Case "mm/dd/yyyy", "m/d/yyyy"
    iYear = Val(Mid(sString, 7, 4))
    iMonth = Val(Mid(sString, 1, 2))
    iDay = Val(Mid(sString, 4, 2))
  
  Case "mm/dd/yy", "m/d/yy"
    iYear = Val(Mid(sString, 7, 4))
    If iYear > 30 Then
      iYear = iYear + 1900
    Else
      iYear = iYear + 2000
    End If
    iMonth = Val(Mid(sString, 1, 2))
    iDay = Val(Mid(sString, 4, 2))
  
  Case "hh:mm", "hh:mm am", "hh:mm pm"
    bTime = True
    iHour = Val(Mid(sString, 1, 2))
    iMin = Val(Mid(sString, 4, 2))
    iSec = 0
    
  End Select
  
  If bTime Then
    If Right(sFormat, 2) = "pm" Then iHour = iHour + 12
    dTime = TimeSerial(iHour, iMin, iSec)
    Str2DateSerial = dTime
    If iHour = CInt(Hour(dTime)) And iMin = CInt(Minute(dTime) And iSec = CInt(Second(dTime))) Then
      Str2DateSerial = dTime
    Else
      Str2DateSerial = -1000000
    End If
  Else
    lDate = DateSerial(iYear, iMonth, iDay)
    If iYear = CInt(Year(lDate)) And iMonth = CInt(Month(lDate)) And iDay = CInt(Day(lDate)) Then
      Str2DateSerial = lDate
    Else
      Str2DateSerial = -1000000
    End If
  End If

End Function

Public Function IntlStr2Date(ByVal sString As String) As Date
  Dim iDay As Integer
  Dim iMonth As Integer
  Dim iYear As Integer
  Dim iTmp As Integer
  Dim lTmp As Long
  Dim sTmp As String
  Dim tDate As Date
  Dim bUsFormat As Boolean
  
  bUsFormat = (InStr(1, sString, "/") > 0)
  sString = Trim(sString)
  sString = Replace(sString, "  ", " ")
  sString = Replace(sString, "'", "")
  sString = Replace(sString, "/", ".")
  sString = Replace(sString, "-", ".")
  sString = Replace(sString, ",", ".")
  sString = Replace(sString, " ", ".")
  If Right(sString, 1) = "." Then sString = CutR(sString, 1)
  
  sTmp = ""
  tDate = 1
  lTmp = InStr(1, sString, ".")
  
  If sString Like "####" Or sString Like "######" Or sString Like "########" Then
    iDay = Val(Left(sString, 2))
    iMonth = Val(Mid(sString, 3, 2))
    sTmp = Mid(sString, 5, 4)
  ElseIf sString Like "##.##" Or sString Like "##.##.##" Or sString Like "##.##.####" Then
    iDay = Val(Left(sString, lTmp - 1))
    iMonth = Val(Mid(sString, lTmp + 1, 2))
    lTmp = InStr(lTmp + 1, sString, ".")
    If lTmp > 0 Then sTmp = Mid(sString, lTmp + 1, 4)
  Else
    tDate = 0
  End If
    
  If tDate > 0 Then
    If iMonth > 12 Or (iDay <= 12 And bUsFormat) Then
      iTmp = iMonth: iMonth = iDay: iDay = iTmp
    End If
    
    If sTmp = "" Then sTmp = Str(Year(Now))
    iYear = Val(sTmp)
    
    If iYear < 30 Then
      iYear = iYear + 2000
    ElseIf iYear > 30 And iYear < 100 Then
      iYear = iYear + 1900
    End If
  
    tDate = DateSerial(iYear, iMonth, iDay)
    If Not (iYear = CInt(Year(tDate)) And iMonth = CInt(Month(tDate)) And iDay = CInt(Day(tDate))) Then tDate = 0
  End If
  
  IntlStr2Date = tDate
End Function


Public Function dbSqlDate(ByVal lDateSerial As Long, iType) As String
  If iType = 0 Then 'ACCESS (mm/dd/yyyy)
    dbSqlDate = Format(Month(lDateSerial), "00") + "/" + Format(Day(lDateSerial), "00") + "/" + Format(Year(lDateSerial), "0000")
    dbSqlDate = "#" + dbSqlDate + "#"
  Else 'SQL Server (dd.mm.yyyy)
    dbSqlDate = Format(Year(lDateSerial), "0000") + "-" + Format(Month(lDateSerial), "00") + "-" + Format(Day(lDateSerial), "00")
    dbSqlDate = "CONVERT(DATETIME, '" + dbSqlDate + "', 102)"
  End If
End Function

Public Function dbSqlNum(ByVal dValue As Variant) As Variant
  If IsNull(dValue) Then
    dbSqlNum = Null
  Else
    dbSqlNum = Replace(CStr(dValue), ",", ".")
  End If
End Function

Public Function dbCStr(vValue As Variant) As String
  If IsNull(vValue) Then vValue = "<NULL>"
  dbCStr = CStr(vValue)
End Function


Public Function Roman(lNumber As Long) As String
  Dim sNum As String
  If lNumber > 0 And lNumber < 4000 Then
    sNum = Format(lNumber, "0000")
    Roman = RTrim(Mid("     M    MM   MMM  IV   V    VI   VII  VIII IX   ", Val(Mid(sNum, 1, 1)) * 5 + 1, 5)) + _
            RTrim(Mid("     C    CC   CCC  CD   D    DC   DCC  DCCC CM   ", Val(Mid(sNum, 2, 1)) * 5 + 1, 5)) + _
            RTrim(Mid("     X    XX   XXX  XL   L    LX   LXX  LXXX XC   ", Val(Mid(sNum, 3, 1)) * 5 + 1, 5)) + _
            RTrim(Mid("     I    II   III  IV   V    VI   VII  VIII IX   ", Val(Mid(sNum, 4, 1)) * 5 + 1, 5))
  Else
    Roman = "#VALUE!"
  End If
End Function


Public Function Uni2Ascii(ByVal sString As String) As String
  Dim i As Long
  Dim sConv1 As String
  Dim sConv2 As String
  sConv1 = "š ð è æ ž Š Ð È Æ Ž "
  sConv2 = "s djc c z S DJC C Z "
  For i = 1 To Len(sConv1) Step 2
    sString = Replace(sString, RTrim(Mid(sConv1, i, 2)), RTrim(Mid(sConv2, i, 2)))
  Next
  Uni2Ascii = sString
End Function


Public Function Str2IP(sString) As Double
  '18.07.2005; * 29.01.2007
  Dim i1 As Double
  Dim i2 As Double
  Dim i3 As Double
  Dim i4 As Double
  
  i1 = InStr(1, sString, ".")
  i2 = InStr(i1 + 1, sString, ".")
  i3 = InStr(i2 + 1, sString, ".")
  
  i4 = Int(Val(Mid(sString, i3 + 1)))
  i3 = Int(Val(Mid(sString, i2 + 1)))
  i2 = Int(Val(Mid(sString, i1 + 1)))
  i1 = Int(Val(Left(sString, i1 - 1)))
  
  If i1 >= 0 And i1 <= 255 And i2 >= 0 And i2 <= 255 And i3 >= 0 And i3 <= 255 And i4 >= 0 And i4 <= 255 Then
    Str2IP = i1 * 16777216 + i2 * 65536 + i3 * 256 + i4
  Else
    Str2IP = -1
  End If

End Function


Public Function Phone2Dbl(sString As String, sCountry As String) As Double
  '17.07.2007
  Dim sOut As String
  sOut = Replace(sString, " ", "")
  sOut = Replace(sOut, "(", "")
  sOut = Replace(sOut, ")", "")
  sOut = Replace(sOut, "-", "")
  sOut = Replace(sOut, "/", "")
  If Left(sOut, 1) = "0" Then sOut = sCountry + Mid(sOut, 2)
  Phone2Dbl = Val(sOut)
End Function




Public Function Format2(ByVal dExpr As Double, sFormat As String) As String
  Dim iTmp As Integer
  Dim sTmp As String
  Dim sOut As String
  
  sTmp = Mid(sFormat, 3, 1)
  If sTmp <> "." And sTmp <> "/" And sTmp <> ":" Then
    sTmp = Mid(sFormat, 2, 1)
  End If
  
  Select Case sFormat
  
  Case "dd.mm.yy", "dd/mm/yy"
    sOut = Format(Day(dExpr), "00") + sTmp + Format(Month(dExpr), "00") + sTmp + Mid(Format(Year(dExpr), "00"), 3)
  Case "d.m.yy", "d/m/yy"
    sOut = Format(Day(dExpr), "0") + sTmp + Format(Month(dExpr), "0") + sTmp + Mid(Format(Year(dExpr), "00"), 3)
  Case "dd.mm.yyyy", "dd/mm/yyyy"
    sOut = Format(Day(dExpr), "00") + sTmp + Format(Month(dExpr), "00") + sTmp + Format(Year(dExpr), "0000")
  Case "d.m.yyyy", "d/m/yyyy"
    sOut = Format(Day(dExpr), "0") + sTmp + Format(Month(dExpr), "0") + sTmp + Format(Year(dExpr), "0000")
  Case "mm/dd/yyyy"
    sOut = Format(Month(dExpr), "00") + sTmp + Format(Day(dExpr), "00") + sTmp + Format(Year(dExpr), "0000")
  Case "m/d/yyyy"
    sOut = Format(Month(dExpr), "0") + sTmp + Format(Day(dExpr), "0") + sTmp + Format(Year(dExpr), "0000")
  
  Case "hh:mm"
    sOut = Format(Hour(dExpr), "00") + ":" + Format(Minute(dExpr), "00")
  Case "hh:mm tt"
    iTmp = Hour(dExpr)
    If iTmp < 12 Then
      sTmp = "AM"
    Else
      sTmp = "PM"
      iTmp = iTmp - 12
    End If
    If iTmp = 0 Then iTmp = 12
    sOut = Format(iTmp, "00") + ":" + Format(Minute(dExpr), "00") + " " + sTmp
  Case "hh:mm:ss"
    sOut = Format(Hour(dExpr), "00") + ":" + Format(Minute(dExpr), "00") + ":" + Format(Second(dExpr), "00")
  
  Case "+nnnnnn"
    sOut = "+" + CStr(dExpr)
  Case "+nnn nnn"
    sTmp = "+" + CStr(dExpr)
    sOut = Mid(sTmp, 1, 4) + " " + Mid(sTmp, 5, 2) + " " + Mid(sTmp, 7, 3) + " " + Mid(sTmp, 10)
  Case "(nnn) nnn-nnn"
    sOut = Mid(CStr(dExpr), 4)
    If Len(sOut) < 8 Then
      sOut = "(0" + Mid(sOut, 1, 2) + ")  " + Mid(sOut, 3, 2) + "-" + Mid(sOut, 5)
    Else
      sOut = "(0" + Mid(sOut, 1, 2) + ") " + Mid(sOut, 3, 3) + "-" + Mid(sOut, 6)
    End If
  Case "(nnn)nnn-nnn"
    sOut = Mid(CStr(dExpr), 4)
    If Len(sOut) < 8 Then
      sOut = "(0" + Mid(sOut, 1, 2) + ")" + Mid(sOut, 3, 2) + "-" + Mid(sOut, 5)
    Else
      sOut = "(0" + Mid(sOut, 1, 2) + ")" + Mid(sOut, 3, 3) + "-" + Mid(sOut, 6)
    End If
  Case "nnn/nnn-nnn"
    sOut = Mid(CStr(dExpr), 4)
    If Len(sOut) < 8 Then
      sOut = "0" + Mid(sOut, 1, 2) + "/" + Mid(sOut, 3, 2) + "-" + Mid(sOut, 5)
    Else
      sOut = "0" + Mid(sOut, 1, 2) + "/" + Mid(sOut, 3, 3) + "-" + Mid(sOut, 6)
    End If
    
  Case Else
    sOut = Format(dExpr, sFormat)
  End Select

  Format2 = sOut
End Function


Public Function GetFormat2(sString As String, dVal As Double, lLocaleID As Long) As String
  Dim sWrd As String
  Dim iCnt As Integer
  Dim lLoc As Long
  Dim i As Integer
  Dim sChr As String
  Dim sChrPrev As String
  Dim sFmt As String
  Dim sTmp1 As String
  Dim sTmp2 As String
  
  sWrd = sString
  lLoc = lLocaleID
  If lLoc = 10266 Then lLoc = 2074
  
  '--------- Characters ----------
  sFmt = ""
  sChrPrev = ""
  iCnt = 0
  For i = 1 To Len(sWrd)
    sChr = Mid(sWrd, i, 1)
    sTmp1 = StrConv(sChr, vbLowerCase, lLoc)
    sTmp2 = StrConv(sChr, vbUpperCase, lLoc)
    
    If sChr >= "0" And sChr <= "9" Then
      sChr = "n" ' cifra
    ElseIf (sChr = sTmp1) And (sChr <> sTmp2) Then
      sChr = "a" ' malo slovo
    ElseIf (sChr = sTmp2) And (sChr <> sTmp1) Then
      sChr = "A" ' veliko slovo
    End If
    
    If sChrPrev = sChr Or sChrPrev = "" Then
      iCnt = iCnt + 1
    Else
      sFmt = sFmt + sChrPrev + Format(iCnt, "00")
      iCnt = 1
    End If
    sChrPrev = sChr
  Next
  sFmt = sFmt + sChrPrev + Format(iCnt, "00")
  
  
  '--------- Format ----------
  Select Case sFmt
  Case "a##": sFmt = "aaa"
  Case "A##"
  End Select
  
  GetFormat2 = sFmt
End Function

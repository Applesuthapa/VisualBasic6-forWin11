Attribute VB_Name = "vbPhysics"
Option Explicit

Global Const phG = 9.81
Global Const phC = 299792458
Global Const phEps0 = 0.00000000000885
Global Const phMik0 = 1.25663706143592E-06


Public Function ConvertUnit(ByVal sFromUnit As String, lFromLocaleID As Long, sToUnit As String, lToLocaleID As Long, ByVal dValue As Double) As Double
  Dim sTo As String
  Dim dConv As Double
  
  sFromUnit = Trim(sFromUnit)
  
  '------------ Translate ------------
  Select Case lToLocaleID
  Case 2074, 10266
    If LCase(sFromUnit) = "hp" Then sFromUnit = "KS"
  Case 1033, 2057
    If LCase(sFromUnit) = "ks" Then sFromUnit = "HP"
  End Select
  
  
  If LCase(Trim(sToUnit)) = sFromUnit Then
    sTo = sFromUnit
  End If
  
  
  '------------ Old -> SI ------------
  
  If sTo = "" Then
    Select Case LCase(sFromUnit) + ">" + LCase(sToUnit)
    
    Case "cal>j"
      dConv = dValue * 4.1868
      sTo = "j"
    Case "kcal>kj"
      dConv = dValue * 4.1868
      sTo = "kJ"
    
    Case "hp>kw", "ks>kw"
      dConv = dValue * 0.73549875
      sTo = "kW"
    
    End Select
  End If
  
  
  '------------ Imperial -> Metric ------------
  
  If sTo = "" And (InStr(1, "|in|inch|inches|ft|foot|foots|mile|miles|mph|lb|gal|oz|°f|", "|" + LCase(sFromUnit) + "|") > 0 And (lToLocaleID <> 2057 And lToLocaleID <> 1033)) Then
    Select Case LCase(sFromUnit)
    
    Case "in", "inch", "inches"
      dConv = dValue * 2.54
      sTo = "cm"
    Case "ft", "foot", "foots"
      dConv = dValue * 0.3048
      sTo = "m"
    Case "mile", "miles"
      dConv = dValue * 1.6093
      sTo = "km"
    
    Case "mph"
      dConv = dValue * 1.6093
      sTo = "km/h"
    
    Case "lb"
      dConv = dValue * 0.4536
      sTo = "kg"
'    Case "oz"
'      dConv = dValue * 28.35
'      sTo = "g"
    
    Case "gal"
      If lFromLocaleID = 2057 Then
        dConv = dValue * 4.546 'UK
      Else
        dConv = dValue * 3.7854 'US
      End If
      sTo = "l"
    
    Case "oz"
      If lFromLocaleID = 2057 Then
        dConv = dValue * 28.41 'UK
      Else
        dConv = dValue * 29.574 'US
      End If
      sTo = "cc"
    
    Case "°f"
      dConv = (dValue - 32) / 1.8
      sTo = "°C"
    End Select
  End If
  
  
  '------------ Metric -> Imperial ------------
  
  If sTo = "" And (InStr(1, "|mm|cm|m|km|kg|l|cc|°c|", "|" + LCase(sFromUnit) + "|") > 0 And (lToLocaleID = 0 Or lToLocaleID = 2057 Or lToLocaleID = 1033)) Then
    Select Case LCase(sFromUnit)
    
    Case "mm"
      dConv = dValue / 25.4
      sTo = "in"
    Case "cm"
      dConv = dValue / 2.54
      sTo = "in"
    Case "m"
      dConv = dValue / 0.3048
      sTo = "ft"
    Case "km"
      dConv = dValue / 1.6093
      sTo = "mile"
    
    Case "km/h"
      dConv = dValue / 1.6093
      sTo = "mph"
    
    Case "kg"
      dConv = dValue / 0.4536
      sTo = "lb"
'    Case "g"
'      dConv = dValue / 28.35
'      sTo = "oz"
    
    Case "l"
      If lToLocaleID = 2057 Then
        dConv = dValue / 4.546 'UK
      Else
        dConv = dValue / 3.7854 'US
      End If
      sTo = "gal"
    
    Case "cc"
      If lToLocaleID = 2057 Then
        dConv = dValue / 28.41 'UK
      Else
        dConv = dValue / 29.574 'US
      End If
      sTo = "oz"
    
    Case "°c"
      dConv = dValue * 1.8 + 32
      sTo = "°F"
    
    End Select
  End If
  
  
  If sTo <> "" Then
    sToUnit = sTo
    ConvertUnit = dConv
  Else
    sToUnit = sFromUnit
    ConvertUnit = dValue
  End If

End Function

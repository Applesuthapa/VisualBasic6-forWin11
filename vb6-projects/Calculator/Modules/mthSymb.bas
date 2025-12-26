Attribute VB_Name = "mthSymb"
Option Explicit

Public Function Eval2(ByVal sString As String, sDecSym As String) As Variant
On Error GoTo Greska
  Dim Script As Object
  Set Script = CreateObject("ScriptControl")
  Script.Language = "VBScript"
  
  If sDecSym = "," Then sString = Replace(sString, ",", ".")
  
  Eval2 = Script.Eval(sString)

Exit Function
Greska:
  Eval2 = sString
End Function


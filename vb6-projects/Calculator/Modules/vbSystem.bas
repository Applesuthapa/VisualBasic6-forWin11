Attribute VB_Name = "vbSystem"
Option Explicit

' *** Registry ***
' RegUpdateKey; RegGetKey; LoadSett; SaveSett

' *** Misc. ***
' ShowOnTop
' Swap; Pause; Sort_i; Sort_i2;
' FullPath2FileName; FullPath2FilePath; FileName2Name; FileName2Ext;
' TipOfDay; FileExists; DatabaseExists;

' *** Locale ***
' GetLocLocaleID; GetLocLanguage; GetLocDateShort; GetLocDateLong;
' GetLocCurrency

' *** SysInfo ***
' GetWindowsDir; GetSystemDir; GetTempDir; GetComputerName; GetUserName;
' VolumeInfo; GetVolumes; GetFreeDrives; Unix2WinPath; VirtualDrive; RemVirtualDrive

' References: OLE Automation



'====================== REGISTRY ======================

Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long
Private Declare Function RegCreateKeyEx Lib "advapi32" Alias "RegCreateKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal Reserved As Long, ByVal lpClass As String, ByVal dwOptions As Long, ByVal samDesired As Long, ByRef lpSecurityAttributes As SECURITY_ATTRIBUTES, ByRef phkResult As Long, ByRef lpdwDisposition As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As Long) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, ByRef lpType As Long, ByVal lpData As String, ByRef lpcbData As Long) As Long
Private Declare Function RegSetValueEx Lib "advapi32" Alias "RegSetValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal Reserved As Long, ByVal dwType As Long, ByVal lpData As String, ByVal cbData As Long) As Long

Const REG_SZ = 1                     ' Unicode nul terminated string
Const REG_EXPAND_SZ = 2              ' Unicode nul terminated string
Const REG_DWORD = 4                  ' 32-bit number

' Reg Create Type Values...
Const REG_OPTION_NON_VOLATILE = 0    ' Key is preserved when system is rebooted

' Reg Key Security Options...
Const READ_CONTROL = &H20000
Const KEY_QUERY_VALUE = &H1
Const KEY_SET_VALUE = &H2
Const KEY_CREATE_SUB_KEY = &H4
Const KEY_ENUMERATE_SUB_KEYS = &H8
Const KEY_NOTIFY = &H10
Const KEY_CREATE_LINK = &H20
Const KEY_READ = KEY_QUERY_VALUE + KEY_ENUMERATE_SUB_KEYS + KEY_NOTIFY + READ_CONTROL
Const KEY_WRITE = KEY_SET_VALUE + KEY_CREATE_SUB_KEY + READ_CONTROL
Const KEY_EXECUTE = KEY_READ
Const KEY_ALL_ACCESS = KEY_QUERY_VALUE + KEY_SET_VALUE + _
                       KEY_CREATE_SUB_KEY + KEY_ENUMERATE_SUB_KEYS + _
                       KEY_NOTIFY + KEY_CREATE_LINK + READ_CONTROL
                     
' Reg Key ROOT Types...
Const HKEY_CLASSES_ROOT = &H80000000
Const HKEY_CURRENT_USER = &H80000001
Const HKEY_LOCAL_MACHINE = &H80000002
Const HKEY_USERS = &H80000003
Const HKEY_PERFORMANCE_DATA = &H80000004

' Return Value...
Const ERROR_NONE = 0
Const ERROR_BADKEY = 2
Const ERROR_ACCESS_DENIED = 8
Const ERROR_SUCCESS = 0

' Registry Security Attributes TYPE...
Private Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Boolean
End Type


'====================== SYSINFO ======================

Public Type typVolumeInfo
  Name As String
  BufferSize As Long
  Serial As Long
  MaxFileLen As Long
  FileSysFlags As Long
  FileSys As String
  FileSysBufSize As Long
  lVolumeType As Long
End Type

Private Declare Function apiGetVolumeInformation _
   Lib "Kernel32" _
   Alias "GetVolumeInformationA" _
  (ByVal sPath As String, _
   ByVal sNameBuffer As String, _
   ByVal lVolumeNameSize As Long, _
   lVolSerialNo As Long, _
   MaxFileLen As Long, _
   lSystemFlags As Long, _
   ByVal sSysNamebuffer As String, _
   ByVal lSysNameBufSize As Long) As Long

Private Declare Function GetDriveType _
  Lib "Kernel32" Alias "GetDriveTypeA" _
  (ByVal nDrive As String) As Long

Private Declare Function GetLogicalDriveStrings _
  Lib "Kernel32" Alias "GetLogicalDriveStringsA" _
  (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Private Declare Function apiGetWindowsDirectory _
  Lib "Kernel32" Alias "GetWindowsDirectoryA" _
  (ByVal sReturnBuffer As String, ByVal lBuffSize As Long) As Long

Private Declare Function apiGetSystemDirectory _
  Lib "Kernel32" Alias "GetSystemDirectoryA" _
  (ByVal sReturnBuffer As String, ByVal BufferSize As Long) As Long

Private Declare Function apiGetTempPath _
  Lib "Kernel32" Alias "GetTempPathA" _
  (ByVal BufferSize As Long, ByVal sReturnBuffer As String) As Long

Private Declare Function apiGetUserName _
  Lib "advapi32" Alias "GetUserNameA" _
  (ByVal sBuffer As String, BufferSize As Long) As Long

Private Declare Function apiGetComputerName _
  Lib "Kernel32" Alias "GetComputerNameA" _
  (ByVal sBuffer As String, BufferSize As Long) As Long


'=================== ShowOnTop ======================
Private Declare Function SetWindowPos _
                Lib "user32" _
               (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

'========================================================


Public Declare Sub Pause Lib "Kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)

'==========================================================



'=================== REGISTRY ======================

Public Function RegUpdateKey(sKeyName As String, SubKeyName As String, RegType As String, SubKeyValue As String) As Boolean
  '15.09.2004.
  '16.09.2004. + regType
  Dim rc As Long                                      ' Return Code
  Dim hKey As Long                                    ' Handle To A Registry Key
  Dim hDepth As Long                                  '
  Dim lpAttr As SECURITY_ATTRIBUTES                   ' Registry Security Type
  Dim KeyRoot As Long
  Dim lRegType As Long
  Dim KeyName As String
  Dim lTmp As Long
  
  lTmp = InStr(1, sKeyName, "\")
  
  Select Case UCase(Left(sKeyName, lTmp - 1))
  Case "HKEY_CLASSES_ROOT"
    KeyRoot = HKEY_CLASSES_ROOT
  Case "HKEY_CURRENT_USER"
    KeyRoot = HKEY_CURRENT_USER
  Case "HKEY_LOCAL_MACHINE"
    KeyRoot = HKEY_LOCAL_MACHINE
  Case "HKEY_USERS"
    KeyRoot = HKEY_USERS
  Case "HKEY_PERFORMANCE_DATA"
    KeyRoot = HKEY_PERFORMANCE_DATA
  Case Else
    RegUpdateKey = False
    Exit Function
  End Select
  KeyName = Mid(sKeyName, lTmp + 1)
  
  Select Case UCase(RegType)
  Case "REG_SZ"
    lRegType = 1 ' Unicode nul terminated string
  Case "REG_EXPAND_SZ"
    lRegType = 2 ' Unicode nul terminated string
  Case "REG_DWORD"
    lRegType = 4 ' 32-bit number
  Case Else
    lRegType = 1
  End Select
  
  
  lpAttr.nLength = 50                                 ' Set Security Attributes To Defaults...
  lpAttr.lpSecurityDescriptor = 0                     ' ...
  lpAttr.bInheritHandle = True                        ' ...

  'Create/Open Registry Key...
  rc = RegCreateKeyEx(KeyRoot, KeyName, _
                      0, lRegType, _
                      REG_OPTION_NON_VOLATILE, KEY_ALL_ACCESS, lpAttr, _
                      hKey, hDepth)                   ' Create/Open //KeyRoot//KeyName
  
  If (rc <> ERROR_SUCCESS) Then GoTo CreateKeyError   ' Handle Errors...
  
  'Create/Modify Key Value...
  If (SubKeyValue = "") Then SubKeyValue = " "        ' A Space Is Needed For RegSetValueEx() To Work...
  
  rc = RegSetValueEx(hKey, SubKeyName, _
                     0, lRegType, _
                     SubKeyValue, LenB(StrConv(SubKeyValue, vbFromUnicode)))
                     
  If (rc <> ERROR_SUCCESS) Then GoTo CreateKeyError   ' Handle Error
  rc = RegCloseKey(hKey)                              ' Close Key
  
  RegUpdateKey = True                                    ' Return Success
  Exit Function                                       ' Exit
CreateKeyError:
  RegUpdateKey = False                                   ' Set Error Return Code
  rc = RegCloseKey(hKey)                              ' Attempt To Close Key
End Function


Public Function RegGetKey(sKeyName As String, SubKeyRef As String, DefaultVal As String) As String
  '15.09.2004.
  Dim i As Long               ' Loop Counter
  Dim rc As Long              ' Return Code
  Dim hKey As Long            ' Handle To An Open Registry Key
  Dim hDepth As Long          '
  Dim sKeyVal As String
  Dim lKeyValType As Long     ' Data Type Of A Registry Key
  Dim tmpVal As String        ' Tempory Storage For A Registry Key Value
  Dim KeyValSize As Long      ' Size Of Registry Key Variable
  Dim KeyRoot As Long
  Dim KeyName As String
  Dim lTmp As Long
  
  lTmp = InStr(1, sKeyName, "\")
  
  Select Case UCase(Left(sKeyName, lTmp - 1))
  Case "HKEY_CLASSES_ROOT"
    KeyRoot = HKEY_CLASSES_ROOT
  Case "HKEY_CURRENT_USER"
    KeyRoot = HKEY_CURRENT_USER
  Case "HKEY_LOCAL_MACHINE"
    KeyRoot = HKEY_LOCAL_MACHINE
  Case "HKEY_USERS"
    KeyRoot = HKEY_USERS
  Case "HKEY_PERFORMANCE_DATA"
    KeyRoot = HKEY_PERFORMANCE_DATA
  Case Else
    RegGetKey = False
    Exit Function
  End Select
  KeyName = Mid(sKeyName, lTmp + 1)
    
  ' Open RegKey Under KeyRoot {HKEY_LOCAL_MACHINE...}
  rc = RegOpenKeyEx(KeyRoot, KeyName, 0, KEY_ALL_ACCESS, hKey) ' Open Registry Key
  
  If (rc <> ERROR_SUCCESS) Then GoTo GetKeyError        ' Handle Error...
  
  tmpVal = String$(1024, 0)                             ' Allocate Variable Space
  KeyValSize = 1024                                     ' Mark Variable Size
  
  ' Retrieve Registry Key Value...
  rc = RegQueryValueEx(hKey, SubKeyRef, 0, _
                       lKeyValType, tmpVal, KeyValSize) ' Get/Create Key Value
                      
  If (rc <> ERROR_SUCCESS) Then GoTo GetKeyError        ' Handle Errors
    
  tmpVal = Left$(tmpVal, InStr(tmpVal, Chr(0)) - 1)

  ' Determine Key Value Type For Conversion...
  Select Case lKeyValType                               ' Search Data Types...
  Case REG_SZ, REG_EXPAND_SZ                            ' String Registry Key Data Type
      sKeyVal = tmpVal                                  ' Copy String Value
  Case REG_DWORD                                        ' Double Word Registry Key Data Type
      For i = Len(tmpVal) To 1 Step -1                  ' Convert Each Bit
          sKeyVal = sKeyVal + Hex(Asc(Mid(tmpVal, i, 1))) ' Build Value Char. By Char.
      Next
      sKeyVal = Format$("&h" + sKeyVal)                 ' Convert Double Word To String
  End Select
  
  RegGetKey = sKeyVal                                   ' Return Value
  rc = RegCloseKey(hKey)                                  ' Close Registry Key
  Exit Function                                           ' Exit
  
GetKeyError:    ' Cleanup After An Error Has Occured...
  RegGetKey = DefaultVal   ' Set Return Val To Default Value
'  RegGetKey = vbNullString ' Set Return Val To Empty String
  rc = RegCloseKey(hKey)                                  ' Close Registry Key
End Function

Public Function LoadSett(sKeyName As String, SubKeyRef As String, DefaultVal As String) As String
  '15.09.2004.
  LoadSett = RegGetKey("HKEY_CURRENT_USER\Software\" + App.CompanyName + "\" + App.ProductName + "\" + sKeyName, SubKeyRef, DefaultVal)
End Function

Public Function SaveSett(sKeyName As String, SubKeyName As String, SubKeyValue As String) As Boolean
  '15.09.2004.
  SaveSett = RegUpdateKey("HKEY_CURRENT_USER\Software\" + App.CompanyName + "\" + App.ProductName + "\" + sKeyName, SubKeyName, "", SubKeyValue)
End Function

'==========================================================




'====================== MISC ======================

Public Sub ShowOnTop(oForm As Form, bOnTop As Boolean)
  '04.11.2004.
  Const SWP_NOMOVE = &H2
  Const SWP_NOSIZE = &H1
  Const FLAGS = SWP_NOMOVE Or SWP_NOSIZE
  Dim HWND_TOPMOST
  
  If bOnTop Then
    HWND_TOPMOST = -1
  Else
    HWND_TOPMOST = -2
  End If
  
  If SetWindowPos(oForm.hWnd, HWND_TOPMOST, 0, 0, 0, 0, FLAGS) = True Then
    SetWindowPos oForm.hWnd, HWND_TOPMOST, 0, 0, 0, 0, FLAGS
  End If
End Sub


Public Sub Swap(vVar1, vVar2)
  '05.11.2004.
  Dim vTmp As Variant
  vTmp = vVar1
  vVar1 = vVar2
  vVar2 = vTmp
End Sub

Public Function Sort_i(iSort() As Integer, bAscending As Boolean) As Boolean
  '26.09.2004.
  Dim i As Integer
  Dim j As Integer
  Dim iTmp As Integer
  
  If iSort(0) > 0 Then
    If bAscending Then
      For i = 1 To iSort(0) - 1
        For j = i + 1 To iSort(0)
          If iSort(i) > iSort(j) Then
            iTmp = iSort(i)
            iSort(i) = iSort(j)
            iSort(j) = iTmp
          End If
        Next j
      Next i
    Else
      For i = 1 To iSort(0) - 1
        For j = i + 1 To iSort(0)
          If iSort(i) < iSort(j) Then
            iTmp = iSort(i)
            iSort(i) = iSort(j)
            iSort(j) = iTmp
          End If
        Next j
      Next i
    End If
    Sort_i = True
  Else
    Sort_i = False
  End If

End Function

Public Function Sort_i2(iSort() As Integer, iFollow() As Integer, bAscending As Boolean) As Boolean
  '26.09.2004.
  Dim i As Integer
  Dim j As Integer
  Dim iTmp As Integer
  
  If iSort(0) > 0 Then
    If bAscending Then
      For i = 1 To iSort(0) - 1
        For j = i + 1 To iSort(0)
          If iSort(i) > iSort(j) Then
            iTmp = iSort(i)
            iSort(i) = iSort(j)
            iSort(j) = iTmp
            iTmp = iFollow(i)
            iFollow(i) = iFollow(j)
            iFollow(j) = iTmp
          End If
        Next j
      Next i
    Else
      For i = 1 To iSort(0) - 1
        For j = i + 1 To iSort(0)
          If iSort(i) < iSort(j) Then
            iTmp = iSort(i)
            iSort(i) = iSort(j)
            iSort(j) = iTmp
            iTmp = iFollow(i)
            iFollow(i) = iFollow(j)
            iFollow(j) = iTmp
          End If
        Next j
      Next i
    End If
    Sort_i2 = True
  Else
    Sort_i2 = False
  End If

End Function

Public Function FullPath2FileName(sPath As String) As String
  '23.10.2004.
  FullPath2FileName = Mid(sPath, InStrRev(sPath, "\") + 1)
End Function

Public Function FullPath2FilePath(sPath As String) As String
  '23.10.2004.
  FullPath2FilePath = Left(sPath, InStrRev(sPath, "\"))
End Function

Public Function FileName2Name(sFileName As String) As String
  On Error Resume Next
  Dim i As Long
  i = InStrRev(sFileName, ".") - 1
  If i < 0 Then i = Len(sFileName)
  FileName2Name = Left(sFileName, i)
End Function

Public Function FileName2Ext(sFileName As String) As String
  If InStr(1, sFileName, ".") > 0 Then
    FileName2Ext = Mid(sFileName, InStrRev(sFileName, ".") + 1)
  Else
    FileName2Ext = ""
  End If
End Function

Public Function TipOfDay(sFileName As String, sRule As String) As String
  '18.09.2004.
  Dim dbTips As New Collection
  Dim iFile As Integer
  Dim sTip As String
  
  If FileExists(sFileName) Then
    iFile = FreeFile
    Open sFileName For Input As iFile
    While Not EOF(iFile)
      Line Input #iFile, sTip
      dbTips.Add sTip
    Wend
    Close iFile
    
    If LCase(Left(sRule, 4)) = "tip:" Then
      TipOfDay = Trim(Mid(sRule, 5))
    ElseIf LCase(sRule) = "date" Then
      '
    ElseIf LCase(sRule) = "first" Then
      '
    Else
      Randomize
      TipOfDay = dbTips.Item(Int((dbTips.Count * Rnd) + 1))
    End If
  
  Else
    TipOfDay = ""
    MsgBox "TipOfDay file " + sFileName + " not found", vbCritical, "Tip of Day"
  End If

End Function

Public Function FileExists(sFilePath As String) As Boolean
  '13.09.2004.
  Dim oFS As Object
  Set oFS = CreateObject("Scripting.FileSystemObject")
  FileExists = oFS.FileExists(sFilePath)
End Function

Public Function DatabaseExists(sName As String, sTyp As String, sCON As String) As String
  '13.11.2004.
  '31.07.2005. > "C:\..." -> "System:\..."
  
  'sTyp = "DSN", "MsAccess", "SQL Server"
  
'  Dim sCON As String
  Dim CON As ADODB.Connection
  Dim RS As ADODB.Recordset
  Dim sSQL As String
  
  Set RS = CreateObject("ADODB.Recordset")
  Set CON = CreateObject("ADODB.Connection")
  
  On Error Resume Next
  
  Select Case UCase(sTyp)
  
  Case "DSN" 'DSN (SQL Server, Access, Excel, ...)
    sCON = "DSN=" + sName + ";MaxBufferSize=2048;PageTimeout=5;UID=admin;"
    CON.Open sCON
    If CON.State = adStateOpen Then
      sSQL = "SELECT * FROM _INFO WHERE Properties = 'Version'"
      RS.LockType = adLockOptimistic
      RS.Open sSQL, sCON, 1   ' 1 = adOpenKeyset
      DatabaseExists = "Version: " + RS!Value
      RS.Close
      Set RS = Nothing
      Set CON = Nothing
    Else
      sCON = ""
      DatabaseExists = "NOT FOUND"
    End If

  Case "MSACCESS"
    sCON = "DRIVER={Microsoft Access Driver (*.mdb)};" & _
           "DefaultDir=" & App.Path & ";" & _
           "UID=admin;PWD=password ;DBQ=" + sName + ".mdb;"
    CON.Open sCON
    If CON.State = adStateOpen Then
      sSQL = "SELECT * FROM _INFO WHERE Properties = 'Version'"
      RS.LockType = adLockOptimistic
      RS.Open sSQL, sCON, 1   ' 1 = adOpenKeyset
      DatabaseExists = "Version: " + RS!Value
      RS.Close
      Set RS = Nothing
      Set CON = Nothing
    Else
      sCON = ""
      DatabaseExists = "NOT FOUND"
    End If
  
  Case "SQL SERVER"
    Stop
    
  End Select
  
End Function

'==========================================================




'=================== LOCALE ======================

'05.06.2005. > iLangCode -> sLang
'            - Function LangCode
'            + Function GetLocLanguage()
'            + Function GetLocCurrency()
'25.06.2005. + Function GetLocLanguageID()
'19.11.2005. + Function GetLocDateShort(); GetLocDateLong()
'04.12.2005. + Function Val2(String, lLocaleID)

Public Function GetLocLocaleID() As Long
  GetLocLocaleID = CLng("&H" + RegGetKey("HKEY_CURRENT_USER\Control Panel\International", "Locale", "0"))
End Function

Public Function GetLocLanguage() As String
  GetLocLanguage = RegGetKey("HKEY_CURRENT_USER\Control Panel\International", "sLanguage", "Auto.")
End Function

Public Function GetLocDateShort() As String
  GetLocDateShort = RegGetKey("HKEY_CURRENT_USER\Control Panel\International", "sShortDate", "dd.mm.yyyy")
End Function

Public Function GetLocDateLong() As String
  GetLocDateLong = RegGetKey("HKEY_CURRENT_USER\Control Panel\International", "sLongDate", "d. MMMM yyyy")
End Function

Public Function GetLocFirstDayOfWeek() As Long
  GetLocFirstDayOfWeek = Val(RegGetKey("HKEY_CURRENT_USER\Control Panel\International", "iFirstDayOfWeek", 0))
End Function

Public Function GetLocCurrency()
  GetLocCurrency = RegGetKey("HKEY_CURRENT_USER\Control Panel\International", "sCurrency", "€")
End Function

'==========================================================




'====================== SYSINFO ======================

Public Function GetWindowsDir() As String
  '29.10.2004.
  Dim sWinDir As String * 260
  Dim lWinDirSize As Long
  Dim lRet As Long
  
  sWinDir = String(260, " ")
  lWinDirSize = Len(sWinDir)
  lRet = apiGetWindowsDirectory(sWinDir, lWinDirSize)
  GetWindowsDir = Left(sWinDir, lRet) + "\"
End Function

Public Function GetSystemDir() As String
  '29.10.2004.
  Dim sSysDir As String * 260
  Dim lSize As Long
  Dim lRet As Long
  
  sSysDir = String(260, " ")
  lSize = Len(sSysDir)
  lRet = apiGetSystemDirectory(sSysDir, lSize)
  GetSystemDir = Left(sSysDir, lRet) + "\"
End Function

Public Function GetTempDir() As String
  '29.10.2004.
  Dim sTempDir As String * 260
  Dim lSize As Long
  Dim lRetLength As Long
  
  sTempDir = String(260, " ")
  lSize = Len(sTempDir)
  lRetLength = apiGetTempPath(lSize, sTempDir)
  GetTempDir = Left(sTempDir, lRetLength)
End Function

Public Function GetComputerName() As String
  '29.10.2004.
  Dim sComputerName As String * 255
  Dim lNameSize As Long
  Dim lRet As Long
    
  sComputerName = String(255, " ")
  lNameSize = Len(sComputerName)
  lRet = apiGetComputerName(sComputerName, lNameSize)
  GetComputerName = Left(sComputerName, lNameSize)
End Function

Public Function GetUserName() As String
  '29.10.2004.
  Dim sUserName As String * 255
  Dim lNameSize As Long
  Dim lRet As Long
    
  sUserName = String(255, " ")
  lNameSize = Len(sUserName)
  lRet = apiGetUserName(sUserName, lNameSize)
  GetUserName = Left(sUserName, lNameSize - 1)
End Function


Public Function VolumeInfo(sVolume As String) As typVolumeInfo
  '29.10.2004.
  Dim lRet As Long
  Dim xVolInfo As typVolumeInfo
  
  sVolume = Left(sVolume, 1) + ":\"
  
  xVolInfo.Name = String(255, " ")
  xVolInfo.FileSys = String(255, " ")
  xVolInfo.BufferSize = 255
  xVolInfo.FileSysBufSize = 255
  
  lRet = apiGetVolumeInformation( _
     sVolume, _
     xVolInfo.Name, _
     xVolInfo.BufferSize, _
     xVolInfo.Serial, _
     xVolInfo.MaxFileLen, _
     xVolInfo.FileSysFlags, _
     xVolInfo.FileSys, _
     xVolInfo.FileSysBufSize)
  
  xVolInfo.Name = Trim(xVolInfo.Name)
  xVolInfo.Name = Left(xVolInfo.Name, Abs(Len(xVolInfo.Name) - 1))
  
  xVolInfo.FileSys = Trim(xVolInfo.FileSys)
  xVolInfo.FileSys = Left(xVolInfo.FileSys, Abs(Len(xVolInfo.FileSys) - 1))
  
  ' Return value
  '  1 - Not Found
  '  2 - REMOVABLE
  '  3 - FIXED
  '  4 - REMOTE
  '  5 - CDROM
  '  6 - RAMDISK
  xVolInfo.lVolumeType = GetDriveType(Left(sVolume, 1) + ":\" + Chr(0))
  
  VolumeInfo = xVolInfo

End Function 'VolumeInfo

Public Function GetVolumes(iType As Integer) As String
  '12.08.2003.
  '22.08.2003. + CDvolumes
  '31.08.2004. > GetCDVolumes -> GetVolumes(iType)
  '03.09.2004. + iType = 0

'  ----- Volume Types:  (iType) -----
'        ALL_DRIVES      = 0
'  Const DRIVE_UNKNOWN = 0
'  Const DRIVE_NOT_AVAILABLE = 1
'  Const DRIVE_REMOVABLE = 2
'  Const DRIVE_FIXED = 3
'  Const DRIVE_REMOTE = 4
'  Const DRIVE_CDROM = 5
'  Const DRIVE_RAMDISK = 6
  
  Dim lRes As Long
  Dim sAllDrives As String
  Dim sJustOneDrive As String
  Dim sDriveType As String
  Dim lPos As Integer
  Dim sVolumes As String
  
  If (iType < 2 Or iType > 6) And iType <> 0 Then
    MsgBox "GetVolumes(0-ALL, 2-Removable, 3-Fixed, 4-Network, 5-CD, 6-RAM)", vbCritical, "ERROR"
    sVolumes = ""
  Else
    
    'pad the string with spaces
    sAllDrives = Space(64)
    
    'the API to get the string containing all drives
    lRes = GetLogicalDriveStrings(Len(sAllDrives), sAllDrives)
    
    'trim off trailing chr$(0)'s.  sAllDrives
    'now contains all the drive letters.
    sAllDrives = Left(sAllDrives, lRes)
    sVolumes = ""
    
    'begin a loop
    Do
      
      'find the first separating chr$(0)
      lPos = InStr(sAllDrives, Chr(0))
      
      'if there's one, then...
      If lPos Then
        'extract the drive up to the chr$(0)
        sJustOneDrive = Left(sAllDrives, lPos)
        
        'and remove that from the Alldrives string,
        'so it won't be checked again
        sAllDrives = Mid(sAllDrives, lPos + 1, Len(sAllDrives))
        
        'with the one drive, the API to
        'determine the drive type
        sDriveType = GetDriveType(sJustOneDrive)
        
        If (sDriveType = iType) Or iType = 0 Then
          sVolumes = sVolumes & Left(UCase(sJustOneDrive), 1)
        End If
      
      End If
    Loop Until sAllDrives = ""
  End If
  
  GetVolumes = sVolumes
End Function

Public Function GetFreeDrives() As String
  '22.08.2003
  Dim lRes As Long
  Dim sAllDrives As String
  Dim i As Long
  Dim lFrom As Long
  Dim sDrives As String
  Dim sFreeDrives As String
  
  sFreeDrives = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
  
  'pad the string with spaces
   sAllDrives = Space(64)
  
  'the API to get the string containing all drives
   lRes = GetLogicalDriveStrings(Len(sAllDrives), sAllDrives)
  
  sAllDrives = Left(sAllDrives, lRes)
  For i = 1 To Len(sAllDrives) Step 4
    sDrives = sDrives & Mid(sAllDrives, i, 1)
  Next i
  
  For i = 1 To Len(sDrives)
    lFrom = InStr(1, sFreeDrives, Mid(sDrives, i, 1))
    If lFrom <> 0 Then
      sFreeDrives = Left(sFreeDrives, lFrom - 1) + Mid(sFreeDrives, lFrom + 1)
    End If
  Next i

  GetFreeDrives = sFreeDrives
End Function

Public Function Unix2WinPath(ByVal sPath As String) As String
  Dim sPartPath As String
  Dim sVol As String
  Dim sAll As String
  Dim i As Integer
  
  sPath = Replace(sPath, "/", "\")
  If Left(sPath, 1) = "\" And Mid(sPath, 2, 1) <> "\" Then sPath = "C:\" + Mid(sPath, 2)
  
  i = InStr(1, sPath, ":")
  If i = 0 Then
    sVol = sPath
    sPartPath = ""
  Else
    If Mid(sPath, i + 1, 1) <> "\" Then sPath = Left(sPath, i) + "\" + Mid(sPath, i + 1)
    sVol = Left(sPath, i - 1)
    sPartPath = Mid(sPath, i)
  End If
  
  sAll = GetVolumes(0)
  If Left(sAll, 1) = "A" Then sAll = Mid(sAll, 2)
  If Left(sAll, 1) = "B" Then sAll = Mid(sAll, 2)
  
  i = 1
  While i <= Len(sAll) And LCase(VolumeInfo(Mid(sAll, i, 1)).Name) <> LCase(sVol)
    i = i + 1
  Wend
  If i <= Len(sAll) Then sVol = Mid(sAll, i, 1)
  
  Unix2WinPath = sVol + sPartPath
End Function

Public Function VirtualDrive(sDrive As String, sFolderPath As String)
  '21.08.2003
  Shell "Subst " & Left(sDrive, 1) & ": " & Chr(34) & sFolderPath & Chr(34)
End Function

Public Function RemVirtualDrive(sDrive As String)
  '21.08.2003
  Shell "Subst " & Left(sDrive, 1) & ": " & " /d"
End Function

'==========================================================


Attribute VB_Name = "ModRechBC"
Option Explicit

Declare Function GetPrivateProfileInt Lib "kernel32" Alias "GetPrivateProfileIntA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal nDefault As Long, ByVal lpFileName As String) As Long
Declare Function GetPrivateProfileSection Lib "kernel32" Alias "GetPrivateProfileSectionA" (ByVal lpAppName As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Declare Function WriteProfileSection Lib "kernel32" Alias "WriteProfileSectionA" (ByVal lpAppName As String, ByVal lpString As String) As Long
Declare Function WriteProfileString Lib "kernel32" Alias "WriteProfileStringA" (ByVal lpszSection As String, ByVal lpszKeyName As String, ByVal lpszString As String) As Long

Global OffsetX As Integer
Global OffsetY As Integer
Global DeltaBC  As Integer
Global CountX As Integer
Global CountY As Integer
Global LastNumber As Long
Global MaxSheet As Integer
Global iSumme As Integer
Global SheetDefault As Integer
Global INI_File As String
Global stxtStart As Variant
Global stxtBlatt As Variant
Global slblAnzahl As Variant

Function GetPrivProfInt(INI_File As String, section, Key, Default) As Integer

'---------------------------------------------------
'   Retrieves settings from .INI file via API call
'---------------------------------------------------

    GetPrivProfInt = GetPrivateProfileInt(ByVal section, ByVal Key, Default, INI_File)
End Function


Function GetPrivProfStr(INI_File As String, section, ByVal Key As String, Default)
'---------------------------------------------------
'   Get settings from .INI file
'---------------------------------------------------
    Dim retval  As String
    Dim AppName As String
    Dim worked  As Integer
    

    retval = String$(255, 0)
    worked = GetPrivateProfileString(section, Key, Default, retval, Len(retval), INI_File)
    GetPrivProfStr = Left(retval, worked)
End Function

Function WriPrivProfStr(INI_File As String, section As String, Key As String, SChar As String) As Integer
'e.g. Aufruf
'ios = WriPrivProfStr("x.ini", "komdbclt", "dataxx", "uhu")

    Dim retval As String, AppName As String, worked As Integer
    
    WriPrivProfStr = WritePrivateProfileString(ByVal section, ByVal Key, ByVal SChar, ByVal INI_File)
End Function



Attribute VB_Name = "Registry"
Option Explicit

Public Const HKEY_CLASSES_ROOT As Long = &H80000000
Public Const HKEY_CURRENT_USER As Long = &H80000001
Public Const HKEY_LOCAL_MACHINE As Long = &H80000002
Public Const HKEY_USERS As Long = &H80000003
Public Const HKEY_PERFORMANCE_DATA As Long = &H80000004
Public Const HKEY_CURRENT_CONFIG As Long = &H80000005
Public Const HKEY_DYN_DATA As Long = &H80000006

Public Const REG_KEYSEP As String = "\"
Public Const REG_NOREFCOUNT As Long = -1&
Public Const REG_MAXKEYLEN As Long = 300&
Public Const REG_ERRSUCCESS As Long = 0&
Public Const REG_ERRNOMOREITEMS As Long = 259&

Private Const READ_CONTROL As Long = &H20000
Private Const SYNCHRONIZE As Long = &H100000

Private Const STANDARD_RIGHTS_READ As Long = READ_CONTROL
Private Const STANDARD_RIGHTS_WRITE As Long = READ_CONTROL
Private Const STANDARD_RIGHTS_ALL As Long = &H1F0000

Private Const KEY_CREATE_LINK As Long = &H20&
Private Const KEY_CREATE_SUB_KEY As Long = &H4&
Private Const KEY_ENUMERATE_SUB_KEYS As Long = &H8&
Private Const KEY_NOTIFY As Long = &H10&
Private Const KEY_QUERY_VALUE As Long = &H1&
Private Const KEY_SET_VALUE As Long = &H2&
Private Const KEY_READ As Long = ((STANDARD_RIGHTS_READ Or KEY_QUERY_VALUE Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY) And (Not SYNCHRONIZE))
Private Const KEY_EXECUTE As Long = (KEY_READ And (Not SYNCHRONIZE))
Private Const KEY_WRITE As Long = ((STANDARD_RIGHTS_WRITE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY) And (Not SYNCHRONIZE))
Private Const KEY_ALL_ACCESS As Long = ((STANDARD_RIGHTS_ALL Or KEY_QUERY_VALUE Or KEY_SET_VALUE Or KEY_CREATE_SUB_KEY Or KEY_ENUMERATE_SUB_KEYS Or KEY_NOTIFY Or KEY_CREATE_LINK) And (Not SYNCHRONIZE))

Private Const REG_NONE As Long = 0&
Private Const REG_SZ As Long = 1&
Private Const REG_EXPAND_SZ As Long = 2&
Private Const REG_BINARY As Long = 3&
Private Const REG_DWORD As Long = 4&
Private Const REG_DWORD_LITTLE_ENDIAN As Long = 4&
Private Const REG_DWORD_BIG_ENDIAN As Long = 5&
Private Const REG_LINK As Long = 6&
Private Const REG_MULTI_SZ As Long = 7&
Private Const REG_RESOURCE_LIST As Long = 8&
Private Const REG_FULL_RESOURCE_DESCRIPTOR As Long = 9&
Private Const REG_RESOURCE_REQUIREMENTS_LIST As Long = 10&

Private Const REG_OPTION_RESERVED As Long = &H0&
Private Const REG_OPTION_NON_VOLATILE As Long = &H0&
Private Const REG_OPTION_VOLATILE As Long = &H1&
Private Const REG_OPTION_CREATE_LINK As Long = &H2&
Private Const REG_OPTION_BACKUP_RESTORE As Long = &H4&
Private Const REG_OPTION_OPEN_LINK As Long = &H8&
Private Const REG_LEGAL_OPTION As Long = (REG_OPTION_RESERVED Or REG_OPTION_NON_VOLATILE Or REG_OPTION_VOLATILE Or REG_OPTION_CREATE_LINK Or REG_OPTION_BACKUP_RESTORE Or REG_OPTION_OPEN_LINK)

Private Const REG_CREATED_NEW_KEY As Long = &H1&
Private Const REG_OPENED_EXISTING_KEY As Long = &H2&

Private Const SECURITY_DESCRIPTOR_MIN_LENGTH As Long = 20&

' ???
Private Type SecurityAttributes
    rlLength As Long
    rySecurityDescriptor(SECURITY_DESCRIPTOR_MIN_LENGTH) As Byte
    rlInheritHandle As Long
End Type

Private Declare Function OSRegCreateKeyEx Lib "advapi32.dll" Alias "RegCreateKeyExA" (ByVal plHKey As Long, ByVal psSubKey As String, ByVal plReserved As Long, ByVal psClass As String, ByVal plOptions As Long, ByVal plAccess As Long, puSecurity As SecurityAttributes, plHSubKey As Long, plDisposition As Long) As Long
Private Declare Function OSRegOpenKey Lib "advapi32.dll" Alias "RegOpenKeyA" (ByVal plHKey As Long, ByVal psSubKey As String, plHSubKey As Long) As Long
Private Declare Function OSRegCloseKey Lib "advapi32.dll" Alias "RegCloseKey" (ByVal plHKey As Long) As Long
Private Declare Function OSRegEnumKey Lib "advapi32.dll" Alias "RegEnumKeyA" (ByVal plHKey As Long, ByVal plIndex As Long, ByVal psSubKey As String, ByVal plSize As Long) As Long
Private Declare Function OSRegQueryValueEx Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal plHKey As Long, ByVal psValueName As String, ByVal plReserved As Long, plValueType As Long, pzValue As Any, plSize As Long) As Long
Private Declare Function OSRegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal plHKey As Long, ByVal psValueName As String, ByVal plReserved As Long, ByVal plValueType As Long, pzValue As Any, ByVal plSize As Long) As Long
Private Declare Function OSRegCreateKey Lib "advapi32.dll" Alias "RegCreateKeyA" (ByVal plHKey As Long, ByVal psSubKey As String, plHSubKey As Long) As Long
Private Declare Function OSRegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal plHKey As Long, ByVal psSubKey As String) As Long

Public Function RegCloseKey(ByVal plHKey As Long) As Long
On Error GoTo abort
    Dim plResult As Long

    If plHKey <> 0& Then
        plResult = OSRegCloseKey(plHKey)
        If plResult = REG_ERRSUCCESS Then
            plResult = True
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
    
    RegCloseKey = plResult
    Exit Function
abort:
    RegCloseKey = False
End Function
Public Function RegCreateKey(ByVal plHKey As Long, ByVal psSubKey As String, plHSubKey As Long) As Long
On Error GoTo abort
    Dim plResult As Long
    
    If psSubKey <> "" Then
        If plHKey <> 0& Then
            plResult = OSRegCreateKey(plHKey, psSubKey, plHSubKey)
            If plResult = REG_ERRSUCCESS Then
                plResult = True
            Else
                plResult = False
            End If
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
        
    RegCreateKey = plResult
    Exit Function
abort:
    RegCreateKey = False
End Function
Public Function RegDeleteKey(ByVal plHKey As Long, ByVal psSubKey As String) As Long
On Error GoTo abort
    Dim plResult As Long
    If plHKey <> 0& Then
        plResult = OSRegDeleteKey(plHKey, psSubKey)
        If plResult = REG_ERRSUCCESS Then
            plResult = True
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
    
    RegDeleteKey = plResult
    Exit Function
abort:
    RegDeleteKey = False
End Function
Public Function RegEnumKey(ByVal plHKey As Long, ByVal plIndex As Long, psKey As String) As Long
On Error GoTo abort
    Dim psResult As String
    Dim plResult As Long

    If plHKey <> 0& Then
        psResult = String(REG_MAXKEYLEN, " ")
        plResult = OSRegEnumKey(plHKey, plIndex, psResult, Len(psResult))
        psKey = StripNull(psResult)
        If plResult = REG_ERRSUCCESS Then
            plResult = True
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
        
    RegEnumKey = plResult
    Exit Function
abort:
    RegEnumKey = False
End Function
Public Function RegOpenKey(ByVal plHKey As Long, ByVal psSubKey As String, plHSubKey As Long) As Long
On Error GoTo abort
    Dim plResult As Long

    If plHKey <> 0& Then
        plResult = OSRegOpenKey(plHKey, psSubKey, plHSubKey)
        If plResult = REG_ERRSUCCESS Then
            plResult = True
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
    
    RegOpenKey = plResult
    Exit Function
abort:
    RegOpenKey = False
End Function
Public Function RegQueryNumericValue(ByVal plHKey As Long, ByVal psValueName As String, plValue As Long) As Long
On Error GoTo abort
    Dim plResult As Long
    Dim plValueType As Long
    Dim plNewValue As Long
    Dim plSize As Long

    If plHKey <> 0& Then
        plSize = 4
        plResult = OSRegQueryValueEx(plHKey, psValueName, 0&, plValueType, plNewValue, plSize)
        If plResult = REG_ERRSUCCESS Then
            If plValueType = REG_DWORD Then
                plValue = plNewValue
                plResult = True
            Else
                plResult = False
            End If
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
    
    RegQueryNumericValue = plResult
    Exit Function
abort:
    RegQueryNumericValue = False
End Function
Public Function RegQueryStringValue(ByVal plHKey As Long, ByVal psValueName As String, psValue As String) As Long
On Error GoTo abort
    Dim plResult As Long
    Dim plValueType As Long
    Dim psNewValue As String
    Dim plSize As Long

    If plHKey <> 0& Then
        ' Get length/data type
        plResult = OSRegQueryValueEx(plHKey, psValueName, 0&, plValueType, ByVal 0&, plSize)
        If plResult = REG_ERRSUCCESS Then
            If plValueType = REG_SZ Then
                psNewValue = String(plSize, " ")
                plResult = OSRegQueryValueEx(plHKey, psValueName, 0&, 0&, ByVal psNewValue, plSize)
                If plResult = REG_ERRSUCCESS Then
                    psValue = StripNull(psNewValue)
                    plResult = True
                Else
                    plResult = False
                End If
            Else
                If plValueType = REG_MULTI_SZ Or plValueType = REG_EXPAND_SZ Then
                    psNewValue = String(plSize, " ")
                    plResult = OSRegQueryValueEx(plHKey, psValueName, 0&, 0&, ByVal psNewValue, plSize)
                    If plResult = REG_ERRSUCCESS Then
                        psValue = psNewValue
                        plResult = True
                    Else
                        plResult = False
                    End If
                Else
                    plResult = False
                End If
            End If
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
        
    RegQueryStringValue = plResult
    Exit Function
abort:
    RegQueryStringValue = False
End Function
Public Function RegQueryRefCount(ByVal plHKey As Long, ByVal psValueName As String, plRefCount As Long) As Long
On Error GoTo abort
    Dim plResult As Long
    Dim plValueType As Long
    Dim plNewRefCount As Long
    Dim plSize As Long
    Dim psNewRefCount As String

    If plHKey <> 0& Then
        plSize = 4
        plResult = OSRegQueryValueEx(plHKey, psValueName, 0&, plValueType, plNewRefCount, plSize)
        If plResult = REG_ERRSUCCESS Then
            Select Case plValueType
                Case REG_DWORD
                    plRefCount = plNewRefCount
                    plResult = True
                Case REG_BINARY
                    If plSize = 4 Then
                        plRefCount = plNewRefCount
                        plResult = True
                    Else
                        plResult = False
                    End If
                Case REG_SZ
                    plResult = RegQueryStringValue(plHKey, psValueName, psNewRefCount)
                    If plResult Then
                        plRefCount = Val(psNewRefCount)
                    Else
                        plRefCount = REG_NOREFCOUNT
                    End If
            End Select
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
    
    RegQueryRefCount = plResult
    Exit Function
abort:
    RegQueryRefCount = False
End Function
Public Function RegSetNumericValue(ByVal plHKey As Long, ByVal psValueName As String, ByVal plValue As Long) As Long
On Error GoTo abort
    Dim plResult As Long

    If plHKey <> 0& Then
        plResult = OSRegSetValueEx(plHKey, psValueName, 0&, REG_DWORD, plValue, 4)
        
        If plResult = REG_ERRSUCCESS Then
            plResult = True
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If

    RegSetNumericValue = plResult
    Exit Function
abort:
    RegSetNumericValue = False
End Function
Public Function RegSetStringValue(ByVal plHKey As Long, ByVal psValueName As String, ByVal psValue As String) As Long
On Error GoTo abort
    Dim plResult As Long

    If plHKey <> 0& Then
        plResult = OSRegSetValueEx(plHKey, psValueName, 0&, REG_SZ, ByVal psValue, LenB(StrConv(psValue, vbFromUnicode)))
        If plResult = REG_ERRSUCCESS Then
            plResult = True
        Else
            plResult = False
        End If
    Else
        plResult = False
    End If
    
    RegSetStringValue = plResult

    Exit Function
abort:
    RegSetStringValue = False
End Function
Private Function RegGetHKEYString(ByVal plHKey As Long) As String
    Dim psResult As String

    Select Case plHKey
        Case HKEY_CLASSES_ROOT
            psResult = "HKEY_CLASSES_ROOT"
        Case HKEY_CURRENT_USER
            psResult = "HKEY_CURRENT_USER"
        Case HKEY_LOCAL_MACHINE
            psResult = "HKEY_LOCAL_MACHINE"
        Case HKEY_USERS
            psResult = "HKEY_USERS"
    End Select
    
    RegGetHKEYString = psResult
End Function
Public Function RegKey(psKey As String, Optional pvFlags As Variant) As String
    Dim psNewKey As String
    Dim plFlags As Long
    
    If Not IsMissing(pvFlags) Then
        If VarType(pvFlags) = vbBoolean Then
            plFlags = CBool(pvFlags)
        Else
            plFlags = Val(pvFlags)
        End If
    Else
        plFlags = True
    End If
    
    If plFlags Then
        If Right$(psKey, 1) <> REG_KEYSEP Then
            psNewKey = psKey & REG_KEYSEP
        Else
            psNewKey = psKey
        End If
    Else
        If Right$(psKey, 1) = REG_KEYSEP Then
            psNewKey = Left$(psKey, Len(psKey) - 1)
        Else
            psNewKey = psKey
        End If
        If Left$(psNewKey, 1) = REG_KEYSEP Then
            psNewKey = Right$(psNewKey, Len(psNewKey) - 1)
        End If
    End If
    
    RegKey = psNewKey
End Function

Public Function StripNull(ByVal psStr As String) As String
On Error GoTo abort
    Dim plSepPos As Long
    Dim psResult As String
    
    plSepPos = InStr(1&, psStr, vbNullChar)
    
    If plSepPos <> 0& Then
        psResult = Left$(psStr, plSepPos - 1&)
    Else
        psResult = psStr
    End If
    
    StripNull = psResult
    Exit Function
abort:
    StripNull = ""
End Function


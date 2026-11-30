Attribute VB_Name = "KrakenCredentials"
Option Explicit
Option Private Module

Private Const CRED_TYPE_GENERIC As Long = 1
#If Win64 Then
Private Const BLOB_SIZE_OFFSET As Long = 32
Private Const BLOB_POINTER_OFFSET As Long = 40
Private Const POINTER_BYTES As Long = 8
#Else
Private Const BLOB_SIZE_OFFSET As Long = 24
Private Const BLOB_POINTER_OFFSET As Long = 28
Private Const POINTER_BYTES As Long = 4
#End If

Private Declare PtrSafe Function CredReadW Lib "advapi32.dll" ( _
    ByVal TargetName As LongPtr, ByVal CredentialType As Long, _
    ByVal Flags As Long, ByRef credential As LongPtr) As Long

Private Declare PtrSafe Sub CredFree Lib "advapi32.dll" (ByVal Buffer As LongPtr)

Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, ByRef Source As Any, ByVal Length As LongPtr)

Public Sub ReadKrakenCredentials( _
    ByRef apiKey As String, _
    ByRef apiSecret() As Byte, _
    Optional ByVal credentialName As String = "KrakenExcel")

    Dim privateValue As String

    apiKey = vbNullString
    Erase apiSecret

    apiKey = ReadCredentialPassword(credentialName & "_PublicKey")
    privateValue = ReadCredentialPassword(credentialName & "_PrivateKey")

    ' Decode the Base64 text into the raw secret bytes.
    ValidateCredentialText apiKey, credentialName & "_PublicKey"
    ValidateCredentialText privateValue, credentialName & "_PrivateKey"
    apiSecret = ByteEncoding.Base64ToBytes(privateValue)
    If ByteEncoding.byteCount(apiSecret) = 0 Then
        Err.Raise vbObjectError + 2103, "ReadKrakenCredentials", "Decoded secret is empty."
    End If
End Sub

Private Sub ValidateCredentialText(ByVal text As String, ByVal target As String)
    Dim i As Long, code As Long
    ' Do not silently trim or alter credentials. Never include their values in errors.
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If Not ((code >= 48 And code <= 57) Or _
                (code >= 65 And code <= 90) Or _
                (code >= 97 And code <= 122) Or _
                code = 43 Or code = 47 Or code = 61) Then
            Err.Raise vbObjectError + 2104, "ReadKrakenCredentials", _
                "Unexpected whitespace or character in '" & target & _
                "'. Store the exact key as UTF-16 text in the password field."
        End If
    Next i
End Sub

Private Function ReadCredentialPassword(ByVal target As String) As String
    Dim credential As LongPtr, blob As LongPtr, byteCount As Long
    Dim winError As Long, errorNumber As Long, errorText As String
    Dim value As String

    On Error GoTo Failed
    If CredReadW(StrPtr(target), CRED_TYPE_GENERIC, 0, credential) = 0 Then
        winError = Err.LastDllError
        Err.Raise vbObjectError + 2100, , _
            "Cannot read credential '" & target & "'. Windows error " & CStr(winError)
    End If

    CopyMemory byteCount, ByVal (credential + BLOB_SIZE_OFFSET), 4
    CopyMemory blob, ByVal (credential + BLOB_POINTER_OFFSET), POINTER_BYTES

    ' Both named entries store the value as UTF-16 text in the password field.
    If blob = 0 Or byteCount <= 0 Or byteCount Mod 2 <> 0 Then
        Err.Raise vbObjectError + 2101, , "Invalid credential text in '" & target & "'."
    End If
    value = String$(byteCount \ 2, vbNullChar)
    CopyMemory ByVal StrPtr(value), ByVal blob, byteCount
    Do While Right$(value, 1) = vbNullChar
        value = Left$(value, Len(value) - 1)
    Loop
    If Len(value) = 0 Then
        Err.Raise vbObjectError + 2102, , "Empty credential in '" & target & "'."
    End If

    CredFree credential
    credential = 0
    ReadCredentialPassword = value
    Exit Function

Failed:
    errorNumber = Err.Number
    errorText = Err.Description
    If credential <> 0 Then CredFree credential
    Err.Raise errorNumber, "KrakenCredentials.ReadCredentialPassword", errorText
End Function



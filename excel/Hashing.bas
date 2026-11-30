Attribute VB_Name = "Hashing"
Option Private Module
Option Explicit

Private Const BCRYPT_ALG_HANDLE_HMAC_FLAG As Long = &H8
Private Const PROV_RSA_AES As Long = 24
Private Const CRYPT_VERIFYCONTEXT As Long = &HF0000000
Private Const CALG_SHA_256 As Long = &H800C&
Private Const HP_HASHVAL As Long = 2

Private Declare PtrSafe Function CryptAcquireContext Lib "advapi32.dll" _
    Alias "CryptAcquireContextA" (phProv As LongPtr, _
                                   ByVal pszContainer As String, _
                                   ByVal pszProvider As String, _
                                   ByVal dwProvType As Long, _
                                   ByVal dwFlags As Long) As Long

Private Declare PtrSafe Function CryptCreateHash Lib "advapi32.dll" _
    (ByVal hProv As LongPtr, _
     ByVal AlgID As Long, _
     ByVal hKey As LongPtr, _
     ByVal dwFlags As Long, _
     phHash As LongPtr) As Long

Private Declare PtrSafe Function CryptHashData Lib "advapi32.dll" _
    (ByVal hHash As LongPtr, _
     pbData As Any, _
     ByVal dwDataLen As Long, _
     ByVal dwFlags As Long) As Long

Private Declare PtrSafe Function CryptGetHashParam Lib "advapi32.dll" _
    (ByVal hHash As LongPtr, _
     ByVal dwParam As Long, _
     pbData As Any, _
     pdwDataLen As Long, _
     ByVal dwFlags As Long) As Long

Private Declare PtrSafe Function CryptDestroyHash Lib "advapi32.dll" _
    (ByVal hHash As LongPtr) As Long

Private Declare PtrSafe Function CryptReleaseContext Lib "advapi32.dll" _
    (ByVal hProv As LongPtr, _
     ByVal dwFlags As Long) As Long

Private Declare PtrSafe Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" ( _
    ByRef provider As LongPtr, ByVal algorithmName As LongPtr, _
    ByVal implementation As LongPtr, ByVal Flags As Long) As Long

Private Declare PtrSafe Function BCryptHash Lib "bcrypt.dll" ( _
    ByVal provider As LongPtr, ByVal keyPointer As LongPtr, ByVal keySize As Long, _
    ByVal dataPointer As LongPtr, ByVal dataSize As Long, _
    ByVal outputPointer As LongPtr, ByVal outputSize As Long) As Long

Private Declare PtrSafe Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" ( _
    ByVal provider As LongPtr, ByVal Flags As Long) As Long

Public Function SHA256Hash(ByVal text As String) As Byte()

    Dim hProv As LongPtr
    Dim hHash As LongPtr
    Dim hashBytes(0 To 31) As Byte ' SHA-256 produces 32 bytes
    Dim hashLen As Long
    Dim ret As Long
    Dim windowsError As Long

    Dim dataBytes() As Byte

    dataBytes = Utf8Bytes(text)

    ' Acquire a cryptographic provider context.
    ret = CryptAcquireContext( _
              hProv, vbNullString, vbNullString, _
              PROV_RSA_AES, CRYPT_VERIFYCONTEXT)

    If ret = 0 Then
        windowsError = Err.LastDllError

        Err.Raise vbObjectError + 1, "SHA256Hash", _
                  "CryptAcquireContext failed. Windows error: " & _
                  CStr(windowsError)
    End If

    ' Create a hash object.
    ret = CryptCreateHash(hProv, CALG_SHA_256, 0, 0, hHash)

    If ret = 0 Then
        windowsError = Err.LastDllError

        CryptReleaseContext hProv, 0
        hProv = 0

        Err.Raise vbObjectError + 2, "SHA256Hash", _
                  "CryptCreateHash failed. Windows error: " & _
                  CStr(windowsError)
    End If

    ' Hash the UTF-8 data.
    ' An empty string produces the SHA-256 empty-message digest.
    If Len(text) > 0 Then

        ret = CryptHashData( _
                  hHash, dataBytes(0), UBound(dataBytes) + 1, 0)

        If ret = 0 Then
            windowsError = Err.LastDllError

            CryptDestroyHash hHash
            hHash = 0

            CryptReleaseContext hProv, 0
            hProv = 0

            Err.Raise vbObjectError + 3, "SHA256Hash", _
                      "CryptHashData failed. Windows error: " & _
                      CStr(windowsError)
        End If

    End If

    ' Retrieve the hash value.
    hashLen = 32

    ret = CryptGetHashParam( _
              hHash, HP_HASHVAL, hashBytes(0), hashLen, 0)

    If ret = 0 Then
        windowsError = Err.LastDllError

        CryptDestroyHash hHash
        hHash = 0

        CryptReleaseContext hProv, 0
        hProv = 0

        Err.Raise vbObjectError + 4, "SHA256Hash", _
                  "CryptGetHashParam failed. Windows error: " & _
                  CStr(windowsError)
    End If

    ' Release resources.
    CryptDestroyHash hHash
    hHash = 0

    CryptReleaseContext hProv, 0
    hProv = 0

    ' Return the 32 raw digest bytes.
    SHA256Hash = hashBytes

End Function

Public Function HMAC_SHA512(ByRef message() As Byte, ByRef KeyBytes() As Byte) As Byte()
    Dim provider As LongPtr, dataPointer As LongPtr, keyPointer As LongPtr
    Dim dataSize As Long, keySize As Long, status As Long, closeStatus As Long
    Dim result() As Byte

    ReDim result(0 To 64 - 1)
    dataSize = ByteEncoding.byteCount(message)
    keySize = ByteEncoding.byteCount(KeyBytes)
    If dataSize > 0 Then dataPointer = VarPtr(message(LBound(message)))
    If keySize > 0 Then keyPointer = VarPtr(KeyBytes(LBound(KeyBytes)))

    status = BCryptOpenAlgorithmProvider(provider, StrPtr("SHA512"), 0, BCRYPT_ALG_HANDLE_HMAC_FLAG)
    CheckStatus status, "BCryptOpenAlgorithmProvider"
    status = BCryptHash(provider, keyPointer, keySize, dataPointer, dataSize, _
                        VarPtr(result(0)), 64)
    closeStatus = BCryptCloseAlgorithmProvider(provider, 0)
    CheckStatus status, "BCryptHash"
    CheckStatus closeStatus, "BCryptCloseAlgorithmProvider"
    HMAC_SHA512 = result
End Function

Private Sub CheckStatus(ByVal status As Long, ByVal operation As String)
    If status <> 0 Then
        Err.Raise vbObjectError + 100, operation, _
            operation & " failed (NTSTATUS 0x" & Right$("00000000" & Hex$(status), 8) & ")"
    End If
End Sub

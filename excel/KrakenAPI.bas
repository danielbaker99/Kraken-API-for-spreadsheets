Attribute VB_Name = "KrakenAPI"
Option Explicit
Option Private Module

Private Type SystemTime
    Year As Integer
    Month As Integer
    DayOfWeek As Integer
    Day As Integer
    Hour As Integer
    Minute As Integer
    Second As Integer
    Milliseconds As Integer
End Type

Private Declare PtrSafe Sub GetSystemTime Lib "kernel32" (ByRef value As SystemTime)

Public Function KAPIPublic(ByVal URIPath As String, _
    Optional ByVal body As Object = Nothing) As String
    Dim path As String, query As String, emptyBody() As Byte, headers As Object
    path = URIPath
    If Left$(path, 8) = "/public/" Then path = "/0" & path
    If Left$(path, 10) <> "/0/public/" Then Err.Raise vbObjectError + 2206, "KAPIPublic", "Expected /0/public/ path."
    query = FlatQuery(body)
    If Len(query) > 0 Then path = path & "?" & query
    KAPIPublic = http_request.SendKrakenRequest("GET", path, headers, emptyBody)
End Function

Public Function KAPIPrivate( _
  ByVal method As String, _
  ByVal URIPath As String, _
  ByVal PublicKey As String, _
  ByRef SecretKey() As Byte, _
  Optional ByVal body As Object = Nothing _
) As String
    Dim nonce As String, bodyText As String, headers As Object
    Dim key As Variant, bodyBytes() As Byte
    If Left$(URIPath, 11) <> "/0/private/" Or InStr(URIPath, "?") > 0 Then
        Err.Raise vbObjectError + 2206, "KAPIPrivate", _
        "Expected /0/private/ path without a query."
    End If
    
    nonce = NextKrakenNonce()
    If body Is Nothing Then Set body = New Dictionary
    body.Add "nonce", nonce
    bodyText = JsonConverter.ConvertToJson(body)
    bodyBytes = ByteEncoding.Utf8Bytes(bodyText)
    Set headers = CreateObject("Scripting.Dictionary")
    headers.Add "API-Key", PublicKey
    headers.Add "API-Sign", KrakenSignature(URIPath, nonce, bodyText, SecretKey)
    headers.Add "Content-Type", "application/json"
    KAPIPrivate = http_request.SendKrakenRequest( _
        method, URIPath, headers, bodyBytes)
End Function

Public Function KAPIFunding( _
  ByVal method As String, _
  ByVal path As String, _
  ByVal PublicKey As String, _
  ByRef SecretKey() As Byte, _
  Optional ByVal query As Dictionary = Nothing, _
  Optional ByVal body As Dictionary = Nothing, _
  Optional ByVal nested_query = False _
) As String
    Dim nonce As String
    Dim SignedPath As String
    Dim bodyText As String, result As String
    Dim bodyBytes() As Byte
    Dim headers As Object
    If Left$(path, 9) <> "/funding/" Or InStr(path, "?") > 0 Then
        Err.Raise vbObjectError + 2206, "KAPIFunding", "Pass a /funding/ path and a separate query dictionary."
    End If
    method = UCase$(method)
    If (method = "GET" Or method = "HEAD") And Not body Is Nothing Then
        Err.Raise vbObjectError + 2206, "KAPIFunding", "GET/HEAD requests must not have a body."
    End If
    nonce = NextKrakenNonce()
    SignedPath = path '"https://api.kraken.com" &
    If Not query Is Nothing Then
      If query.Count > 0 Then
        SignedPath = SignedPath & "?"
        If nested_query Then
          SignedPath = SignedPath & NestedQuery(query)
        Else
          SignedPath = SignedPath & FlatQuery(query)
        End If
      End If
    End If
    Set headers = CreateObject("Scripting.Dictionary")
    If Not body Is Nothing Then
        bodyText = JsonConverter.ConvertToJson(body)
        bodyBytes = ByteEncoding.Utf8Bytes(bodyText)
        headers.Add "contentType", "application-json"
    End If

    headers.Add "API-Key", PublicKey
    headers.Add "API-Sign", KrakenSignature(SignedPath, nonce, bodyText, SecretKey)
    headers.Add "API-Nonce", nonce
    result = http_request.SendKrakenRequest( _
      method, _
      SignedPath, _
      headers, _
      bodyBytes _
    )
    KAPIFunding = result
End Function

Private Function NextKrakenNonce() As String
    ' Monotonic within this VBA session, not across other apps using this key.
    Static lastNonce As Double
    Dim utc As SystemTime, candidate As Double
    GetSystemTime utc
    candidate = CDbl(DateDiff("d", DateSerial(1970, 1, 1), _
        DateSerial(utc.Year, utc.Month, utc.Day))) * 86400000#
    candidate = candidate + CDbl(utc.Hour) * 3600000# + _
        CDbl(utc.Minute) * 60000# + CDbl(utc.Second) * 1000# + utc.Milliseconds
    If candidate <= lastNonce Then candidate = lastNonce + 1
    lastNonce = candidate
    NextKrakenNonce = Format$(candidate, "0")
End Function

Private Function FormEncode(ByVal value As Variant) As String
    Dim text As String, bytes() As Byte, i As Long, b As Long, result As String
    Select Case VarType(value)
        Case vbNull, vbEmpty
            Exit Function
        Case vbBoolean
            If value Then text = "true" Else text = "false"
        Case vbString
            text = value
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            text = Trim$(Str$(value))
            If Left$(text, 1) = "." Then text = "0" & text
            If Left$(text, 2) = "-." Then text = "-0" & Mid$(text, 2)
        Case 20 ' vbLongLong in 64-bit VBA
            text = Trim$(Str$(value))
        Case Else
            Err.Raise vbObjectError + 2202, "FormEncode", "Unsupported value type: " & TypeName(value)
    End Select
    bytes = ByteEncoding.Utf8Bytes(text)
    If ByteEncoding.byteCount(bytes) = 0 Then Exit Function
    For i = LBound(bytes) To UBound(bytes)
        b = bytes(i)
        Select Case b
            Case 48 To 57, 65 To 90, 97 To 122, 42, 45, 46, 95
                result = result & Chr$(b)
            Case 32
                result = result & "+"
            Case Else
                result = result & "%" & Right$("0" & Hex$(b), 2)
        End Select
    Next i
    FormEncode = result
End Function

Private Function NestedQuery(ByVal parameters As Object) As String
    Dim key As Variant, query As String
    If parameters Is Nothing Then Exit Function
    'RequireDictionary parameters
    For Each key In parameters.Keys
        AddQueryValue query, CStr(key), parameters.Item(key)
    Next key
    NestedQuery = query
End Function

Private Sub AddQueryValue( _
    ByRef query As String, _
    ByVal key As String, _
    ByVal value As Variant)

    Dim childKey As Variant
    Dim children As Object

    ' Omit Null and uninitialised values.
    If IsNull(value) Or IsEmpty(value) Then Exit Sub

    If IsArray(value) Then
        Err.Raise vbObjectError + 2200, "NestedQuery", _
                  "Array encoding is not defined for '" & key & "'."
    End If

    If IsObject(value) Then
        If value Is Nothing Then Exit Sub

        If TypeName(value) <> "Dictionary" Then
            Err.Raise vbObjectError + 2201, "NestedQuery", _
                      "Unsupported object for '" & key & "': " & _
                      TypeName(value)
        End If

        Set children = value

        For Each childKey In children.Keys
            AddQueryValue query, _
                          key & "[" & CStr(childKey) & "]", _
                          children.Item(childKey)
        Next childKey
    Else
        If Len(query) > 0 Then query = query & "&"

        query = query & FormEncode(key) & "=" & FormEncode(value)
    End If
End Sub

Private Function FlatQuery(ByVal parameters As Object) As String
    Dim key As Variant, query As String
    If parameters Is Nothing Then Exit Function
    'RequireDictionary parameters
    For Each key In parameters.Keys
        If IsObject(parameters(key)) Or IsArray(parameters(key)) Then
            Err.Raise vbObjectError + 2201, "FlatQuery", "Use NestedQuery for objects; arrays require endpoint-specific handling."
        End If
        If Not IsNull(parameters(key)) And Not IsEmpty(parameters(key)) Then
            If Len(query) > 0 Then query = query & "&"
            query = query & FormEncode(key) & "=" & FormEncode(parameters(key))
        End If
    Next key
    FlatQuery = query
End Function

Private Function KrakenSignature( _
  ByVal SignedPath As String, _
  ByVal nonce As String, _
  ByVal bodyText As String, _
  ByRef SecretKey() As Byte _
) As String
    Dim digest() As Byte, pathBytes() As Byte, message() As Byte, mac() As Byte
    If ByteEncoding.byteCount(SecretKey) = 0 Then
        Err.Raise vbObjectError + 2205, "KrakenSignature", _
        "The decoded secret key is empty."
    End If
    digest = Hashing.SHA256Hash(nonce & bodyText)
    pathBytes = ByteEncoding.Utf8Bytes(SignedPath)
    message = ByteEncoding.ConcatBytes(pathBytes, digest)
    mac = Hashing.HMAC_SHA512(message, SecretKey)
    KrakenSignature = ByteEncoding.BytesToBase64(mac)
End Function


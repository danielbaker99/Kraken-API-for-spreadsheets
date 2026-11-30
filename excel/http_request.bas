Attribute VB_Name = "http_request"
Option Explicit
Option Private Module


Public Function SendKrakenRequest( _
    ByVal method As String, _
    ByVal SignedPath As String, _
    ByVal headers As Object, _
    ByRef bodyBytes() As Byte _
)
    Dim http As Object, key As Variant
    Dim status As Long, responseText As String, retryAfter As String
    Dim savedNumber As Long, savedDescription As String
    If Left$(SignedPath, 1) <> "/" Or Left$(SignedPath, 2) = "//" Then
        Err.Raise vbObjectError + 2300, "SendKrakenRequest", "Use a relative API path beginning with /."
    End If

    On Error GoTo TransportFailed
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 10000, 10000, 15000, 30000
    http.Open UCase$(method), "https://api.kraken.com" & SignedPath, False
    ' Do not forward signed authentication headers to a redirect destination.
    http.Option(6) = False
    http.SetRequestHeader "Accept", "application/json"
    If Not headers Is Nothing Then
        For Each key In headers.Keys
            http.SetRequestHeader CStr(key), CStr(headers(key))
        Next key
    End If

    If ByteEncoding.byteCount(bodyBytes) > 0 Then
        http.Send bodyBytes
    Else
        http.Send
    End If
    status = http.status
    responseText = http.responseText
    If status = 429 Then retryAfter = OptionalHeader(http, "Retry-After")
    On Error GoTo 0

    If status < 200 Or status >= 300 Then
        savedDescription = "Kraken HTTP " & CStr(status)
        If Len(retryAfter) > 0 Then savedDescription = savedDescription & vbCrLf & "Retry-After: " & retryAfter
        Debug.Print vbObjectError + status, "SendKrakenRequest", savedDescription & vbCrLf & responseText
        Err.Raise vbObjectError + status, "SendKrakenRequest", savedDescription & vbCrLf & responseText
    End If
    SendKrakenRequest = responseText
    Exit Function

TransportFailed:
    savedNumber = Err.Number
    savedDescription = Err.Description
    Err.Raise savedNumber, "SendKrakenRequest", "Transport/request error: " & savedDescription
End Function

Private Function OptionalHeader(ByVal http As Object, ByVal name As String) As String
    On Error Resume Next
    OptionalHeader = http.GetResponseHeader(name)
    Err.Clear
End Function

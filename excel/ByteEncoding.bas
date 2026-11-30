Attribute VB_Name = "ByteEncoding"
Option Explicit
Option Private Module

Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByRef Destination As Any, _
    ByRef Source As Any, _
    ByVal Length As LongPtr)
    
Public Function Utf8Bytes(ByVal sIn As String) As Byte()
    Dim stream As Object
    Dim emptyBytes() As Byte

    If Len(sIn) = 0 Then
        Utf8Bytes = emptyBytes
        Exit Function
    End If

    Set stream = CreateObject("ADODB.Stream")
    With stream
        .Type = 2                 ' Text mode
        .Open
        .Charset = "utf-8"
        .WriteText sIn
        .Position = 0
        .Type = 1                 ' Binary mode
        .Position = 3             ' Skip the UTF-8 byte order mark
        Utf8Bytes = .Read
        .Close
    End With
End Function

Public Function Utf8ToString(ByRef bytes() As Byte) As String
    Dim stream As Object
    If byteCount(bytes) = 0 Then Exit Function
    Set stream = CreateObject("ADODB.Stream")

    With stream
        .Type = 1              ' Binary mode
        .Open
        .Write bytes
        .Position = 0          ' Return to the start before switching mode
        .Type = 2              ' Text mode
        .Charset = "utf-8"
        Utf8ToString = .ReadText
        .Close
    End With
End Function

Public Function Base64ToBytes(ByVal encoded As String) As Byte()
    Dim doc As Object, node As Object
    Dim emptyBytes() As Byte
    If Len(encoded) = 0 Then
        Base64ToBytes = emptyBytes
        Exit Function
    End If
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set node = doc.createElement("base64")
    node.DataType = "bin.base64"
    node.text = encoded
    Base64ToBytes = node.nodeTypedValue
End Function

Public Function BytesToBase64(ByRef bytes() As Byte) As String
    Dim doc As Object
    Dim node As Object
    If byteCount(bytes) = 0 Then Exit Function

    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set node = doc.createElement("base64")

    node.DataType = "bin.base64"
    node.nodeTypedValue = bytes

    ' Return a single line suitable for the API-Sign header.
    BytesToBase64 = Replace(Replace(node.text, vbCr, ""), vbLf, "")
End Function

Public Function BytesToHex(ByRef bytes() As Byte) As String
    Dim i As Long
    Dim result As String
    If byteCount(bytes) = 0 Then Exit Function
    For i = LBound(bytes) To UBound(bytes)
        result = result & LCase(Right("0" & Hex(bytes(i)), 2))
    Next i
    BytesToHex = result
End Function

Public Function ConcatBytes(ByRef arr1() As Byte, _
      ByRef arr2() As Byte) As Byte()
    Dim len1 As Long, len2 As Long
    Dim result() As Byte

    len1 = byteCount(arr1)
    len2 = byteCount(arr2)

    If len1 + len2 > 0 Then
        ReDim result(0 To len1 + len2 - 1)

        If len1 > 0 Then CopyMemory result(0), arr1(LBound(arr1)), len1
        If len2 > 0 Then CopyMemory result(len1), arr2(LBound(arr2)), len2
    End If

    ' If both inputs are empty, the returned array is unallocated.
    ConcatBytes = result
End Function

Public Function byteCount(ByRef bytes() As Byte) As Long
    ' An unallocated array has no bounds and represents empty input.
    On Error Resume Next
    byteCount = UBound(bytes) - LBound(bytes) + 1
End Function


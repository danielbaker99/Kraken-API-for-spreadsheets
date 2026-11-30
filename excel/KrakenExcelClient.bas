Attribute VB_Name = "KrakenExcelClient"
Option Explicit
Option Private Module

Private Function GetAccountBalance()
'https://docs.kraken.com/api-reference/account-data/get-account-balance
  Dim apiKey As String, secret() As Byte
  Dim result As String
  KrakenCredentials.ReadKrakenCredentials apiKey, secret, "KrakenExcel"
  result = KAPIPrivate( _
    "POST", _
    "/0/private/Balance", _
    apiKey, _
    secret _
  )
  Debug.Print JsonConverter.ConvertToJson( _
    JsonConverter.ParseJson(result), Whitespace:=2 _
  )
End Function

Private Sub GetServerTime()
'https://docs.kraken.com/api-reference/market-data/get-server-time
    Debug.Print KAPIPublic("/0/public/Time")
End Sub

Private Sub GetWithdrawalMethods()
'https://docs.kraken.com/api-reference/funding/get-withdrawal-methods?playground=open
    Dim query As Scripting.Dictionary
    Dim result As String
    Dim PublicKey As String, SecretKey() As Byte
    KrakenCredentials.ReadKrakenCredentials PublicKey, SecretKey, "KrakenExcel"
    Set query = JsonConverter.ParseJson( _
     "{'asset': {'class': 'currency', 'name': 'BTC'}}" _
    )
    result = KAPIFunding( _
      "GET", _
      "/funding/v1/methods/withdraw", _
      PublicKey, _
      SecretKey, _
      query, _
      nested_query:=True _
    )
    Debug.Print JsonConverter.ConvertToJson( _
    JsonConverter.ParseJson(result) _
    , Whitespace:=2)
End Sub

Private Sub CreateFundingWithdrawal()
' https://docs.kraken.com/api-reference/funding-beta/create-funding-withdrawal
  Dim body As Scripting.Dictionary
  Dim PublicKey As String, SecretKey() As Byte
  Dim result As String
  KrakenCredentials.ReadKrakenCredentials PublicKey, SecretKey, "KrakenExcel"

  Set body = JsonConverter.ParseJson( _
    "{'scope': {'method_id': '4009215f-1d7e-462b-948a-a0af1d292157'}, 'address_id': 'AB6VFFC-XJIVH-5HUFRY', 'amount': {'asset_amount': {'asset': {'class': 'currency', 'name': 'USDC'}, 'amount': '1'}}, 'fee': {'fee_included': true, 'quoted_fee': {'token': 'AAAAAAAAAAHIicafLDC5zu93IAC,NKqSxP1muIQRAe0_EycXogfvjuhi0KlLX,T2dh6DU,msNHT8Q7QYX0ke5mBQorLQtERbvAvhSv_NUTrmjdkE7vUYju7m7MtswfEOUT,0aF6F3gRVJjuRQN1Tp_LB3,xfOOyIhOvzMX8yMeZYtqxco5ojizUH205OM9l3yKT__n2Fm8RspIrtQCIwvN4O2TiyIVV_iJvTjxE6JR8RwM4tkHbbFQpOIGGAGu6sD8vair_kAWt8l_e8QUtWWTopAnfV5vFQ9DccT3Edzldlsz8zBG23o54,EtzAJLo37tGeD9EVMIs5XkUvMIWX92gyI5G_eAwxE0RHxAi98bItEqzySRRyhdBNp_qGHv2N6aFnwqYNpgT,JyK_wHwbSMJRITIaBEMXZNi,ULk3DAn3HT0Nc4,H2_pHW_oOlymqqMAB2tiMikJjEJUYSa7ADGB_eNbMZJD_thcBh0fEGCyKmGSpJv,,'}}}" _
  )

  result = KAPIFunding( _
    "POST", _
    "/funding/v1/withdrawals", _
    PublicKey, _
    SecretKey, _
    body:=body _
  )
End Sub

Private Sub UpdateSolanaSheet()
  Dim sheet As Worksheet
  Dim body, query, response As Scripting.Dictionary
  Dim PublicKey As String, SecretKey() As Byte
  Dim result, value As String
  Set sheet = Worksheets("USDC Solana")
  KrakenCredentials.ReadKrakenCredentials PublicKey, SecretKey, "KrakenExcel"

  Set query = JsonConverter.ParseJson( _
    "{'amount':" & sheet.Range("B2").value & "}" _
  )
  result = KAPIFunding( _
      "GET", _
      "/funding/v1/fees/4009215f-1d7e-462b-948a-a0af1d292157", _
      PublicKey, _
      SecretKey, _
      query _
  )
  Set response = JsonConverter.ParseJson(result)
  sheet.Range("b7").value = response("fee")("amount")
  sheet.Range("b8").value = response("gross_amount")("amount")
  Set query = JsonConverter.ParseJson("{'pair': 'USDC/GBP'}")
  sheet.Range("b1").value = JsonConverter.ParseJson( _
    KAPIPublic("/0/public/Ticker", query) _
  )("result")("USDC/GBP")("a")(1)
  Set response = JsonConverter.ParseJson( _
      KAPIPrivate( _
      "POST", _
      "/0/private/Balance", _
      PublicKey, _
      SecretKey _
    ) _
  )
  value = response("result")("USDC")
  If Len(value) = 0 Then value = "0"
  sheet.Range("b3").value = value
  value = response("result")("ZGBP")
  If Len(value) = 0 Then value = "0"
  sheet.Range("b5").value = value
  Set body = JsonConverter.ParseJson("{'pair': 'USDCGBP'}")
  Set response = JsonConverter.ParseJson( _
    KAPIPrivate( _
      "POST", _
      "/0/private/TradeVolume", _
      PublicKey, _
      SecretKey, _
      body _
    ) _
  )
  sheet.Range("b17").value = CDbl(response("result")("fees_maker")("USDCGBP")("fee")) / 100
  sheet.Range("b18").value = CDbl(response("result")("fees")("USDCGBP")("fee")) / 100
End Sub


Private Sub UpdateLightningSheet()
  Dim sheet As Worksheet
  Dim body, query, response As Scripting.Dictionary
  Dim PublicKey As String, SecretKey() As Byte
  Dim result, value As String
  Set sheet = Worksheets("Bitcoin lightning")
  KrakenCredentials.ReadKrakenCredentials PublicKey, SecretKey, "KrakenExcel"

  Set query = JsonConverter.ParseJson( _
    "{'amount':" & sheet.Range("d2").value & "}" _
  )
  result = KAPIFunding( _
      "GET", _
      "/funding/v1/fees/1ac8da36-8eec-4ed0-977a-82e4b50f2e49", _
      PublicKey, _
      SecretKey, _
      query _
  )
  Set response = JsonConverter.ParseJson(result)
  sheet.Range("b7").value = CDbl( _
    response("fee_details")("fee_percentage") / 100 _
  )
  sheet.Range("b8").value = response("gross_amount")("amount")
  Set query = JsonConverter.ParseJson("{'pair': 'BTC/GBP'}")
  sheet.Range("b1").value = JsonConverter.ParseJson( _
    KAPIPublic("/0/public/Ticker", query) _
  )("result")("BTC/GBP")("a")(1)
  Set response = JsonConverter.ParseJson( _
      KAPIPrivate( _
      "POST", _
      "/0/private/Balance", _
      PublicKey, _
      SecretKey _
    ) _
  )
  value = response("result")("BTC")
  If Len(value) = 0 Then value = "0"
  sheet.Range("b3").value = value
  value = response("result")("ZGBP")
  If Len(value) = 0 Then value = "0"
  sheet.Range("b5").value = value
  Set body = JsonConverter.ParseJson("{'pair': 'BTCGBP'}")
  Set response = JsonConverter.ParseJson( _
    KAPIPrivate( _
      "POST", _
      "/0/private/TradeVolume", _
      PublicKey, _
      SecretKey, _
      body _
    ) _
  )
  sheet.Range("b17").value = CDbl(response("result")("fees_maker")("XXBTZGBP")("fee")) / 100
  sheet.Range("b18").value = CDbl(response("result")("fees")("XXBTZGBP")("fee")) / 100
End Sub

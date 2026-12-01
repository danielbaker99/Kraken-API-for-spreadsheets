Create generic credentials using windows credential manager
Key Name: KrakenExcel_PrivateKey
Username: Kraken
Password: Kraken API private key value

Key Name: KrakenExcel_PublicKey
Username: Kraken
Password: Kraken API public key value

Open the spreadsheet "Kraken crypto purchase.xlsm"
enter amount in invoice total
optional enter a safety margin amount
optional select wether you are applying a maker or taker fee in cell B6
Click the button kraken API

alternatively the spreadsheet can be created:
create a xlsm workbook
Open visual basic for applications
in the tools, references menu select: Microsoft Scripting Runtime, Microsoft XML, v6.0
Import the .bas modules
the examples that use the Kraken API public, private and funding endpoints can be found in the module KrakenExcelClient

To use the add-in create a workbook and add a reference to the add in file
Example function:
Private Function test()
Dim result As Scripting.Dictionary
Set result = KrakenProject.ParseJson(KrakenProject.KAPIPublic("/0/public/Time"))
test = result("result")("unixtime")
End Function

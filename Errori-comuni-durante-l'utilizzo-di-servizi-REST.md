# Protocollo di comunicazione TLS 1.2 #
Ricordiamo che FTWEB **non supporta il protocollo TLS 1.0** e si raccomanda di implementare le chiamate RESTful abilitando il protocollo **TLS 1.2**.


## Utilizzo di client Microsoft based ##
Durante l'utilizzo di client di connessione basati su tecnologia Microsoft potrebbero verificarsi degli errori di comunicazione che impediscano il corretto collegamento con la piattaforma FTWEB.

***

Se usate la classe **RestSharp** (C#) dovete procedere con l'inserimento di queste due righe prima della chiamata RESTful verso FTWEB:\
`ServicePointManager.Expect100Continue = false;`\
`ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls;`

***

Se usate un **client VB** che sfrutta l'oggetto **Msxml2.DOMDocument.6.0** potete provare a sostituire un esempio di chiamata implementata nel seguente modo:\
\
**`Set XMLReceive = CreateObject("Msxml2.DOMDocument.6.0")`**\
`Set XMLServer = CreateObject("Msxml2.ServerXMLHTTP.6.0")`\
`XMLServer.setTimeouts ResolveTimeoutMs, ConnectTimeoutMs, SendTimeoutMs, ReceiveTimeoutMs`\
\
`XMLServer.setRequestHeader "User-Agent", "My XML App V1.0"`\
`XMLServer.setRequestHeader "Content-type", "text/xml"`\
`XMLServer.Open "POST", Server_Address, False`\
`XMLServer.send (My_XML_Request_String_or_XML_Document)`\
`Failure = (XMLServer.Status <> 200)`\
`If Not Failure Then XMLReceive.loadXML (XMLServer.ResponseXML.XML)`\
\
con la seguente:\
\
**`Set XMLServer = CreateObject("WinHttp.WinHttpRequest.5.1")`**\
`Set XMLReceive = CreateObject("Msxml2.DOMDocument.6.0")`\
`XMLServer.setTimeouts ResolveTimeoutMs, ConnectTimeoutMs, SendTimeoutMs, ReceiveTimeoutMs`\
\
**`'force TLS 1.2`**\
**`XMLServer.Option(9) = 2048`**\
**`XMLServer.Option(6) = True`**\
\
`XMLServer.Open "POST", Server_Address, False`\
`XMLServer.setRequestHeader "User-Agent", "My XML App V1.0"`\
`XMLServer.setRequestHeader "Content-type", "text/xml"`\
`XMLServer.send (My_XML_Request_String_or_XML_Document)`\
`Failure = (XMLServer.Status <> 200)`\
`If Not Failure Then XMLReceive.loadXML (XMLServer.ResponseText)`\
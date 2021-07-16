# Protocollo di comunicazione TLS 1.2 #
Ricordiamo che FTWEB **non supporta il protocollo TLS 1.0** e si raccomanda di implementare le chiamate RESTful abilitando il protocollo **TLS 1.2**.


## Utilizzo di client Microsoft based ##
Durante l'utilizzo di client di connessione basati su tecnologia Microsoft potrebbero verificarsi degli errori di comunicazione che impediscano il corretto collegamento con la piattaforma FTWEB.
Se si utilizza un client basato su Windows 7 (o Windows Server 2008) e non si riesce a contattare FTWEB bisogna procedere con l'installazione di un aggiornamento di windows dettagliato in questa [pagina](https://support.microsoft.com/it-it/topic/aggiornamento-per-abilitare-tls-1-1-e-tls-1-2-come-protocolli-sicuri-predefiniti-in-winhttp-in-windows-c4bd73d2-31d7-761e-0178-11268bb10392), dato che è di difficile individuazione il file da scaricare e installare è il [seguente](https://download.microsoft.com/download/0/6/5/0658B1A7-6D2E-474F-BC2C-D69E5B9E9A68/MicrosoftEasyFix51044.msi).


***

Se usate la classe **RestSharp** (C#) dovete procedere con l'inserimento di queste due righe prima della chiamata RESTful verso FTWEB:\
`ServicePointManager.Expect100Continue = false;`\
`ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls;`

***

Se usate un **client VB** che sfrutta l'oggetto **Msxml2.DOMDocument.6.0** potrebbe essere necessario (ma non indispensabile) provare a sostituire un esempio di chiamata implementata nel seguente modo:\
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

Se invece aveste necessità di prendere dalla chiamata di autenticazione i cookies e metterli in un'unica variabile (VBA) potreste utilizzare la seguente istruzione:\
   `Dim cookieAux as variant`
   `Dim Cookie as String`\
   `...`\
   `cookieAux = http.GetAllResponseHeaders`\
    `cookieAux = Strings.Split(cookieAux, Chr(13) & Chr(10))`\
    `For i = 0 To UBound(cookieAux) - 1`\
       `Debug.Print cookieAux(i)`\
        `If InStr(cookieAux(i), "Set-Cookie: ") > 0 Then`\
            `Cookie = Cookie + Mid(cookieAux(i), Len("Set-Cookie: "), InStr(cookieAux(i), ";") - Len("Set-Cookie: ")) + "; "`\
        `End If`\
    `Next i`\
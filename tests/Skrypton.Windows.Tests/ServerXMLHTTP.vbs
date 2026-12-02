' Msxml2.ServerXMLHTTP.6.0: the test runs this script with cscript and with the command line tool against the same loopback HTTP server (its URL
' is the argument; TestHttpServer) and compares the output - requests, responses, headers, readyState, onreadystatechange, options, proxy,
' timeouts, the errors of MSXML and WinHTTP, asynchronous requests
On Error Resume Next
base = WScript.Arguments(0)
Sub Show(l) : WScript.Echo l & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Replace(Replace(Err.Description, vbCrLf, "\n"), vbLf, "\n") & "] [" & Err.Source & "]" : Err.Clear : End Sub
Dim changes
Sub Changed() : changes = changes & h.readyState & " " : End Sub
Set h = CreateObject("Msxml2.ServerXMLHTTP.6.0")
WScript.Echo "TypeName " & TypeName(h) & " readyState " & h.readyState
x = h.status : Show "status before open"
x = h.responseText : Show "responseText before open"
h.send : Show "send before open"
h.setRequestHeader "A", "1" : Show "setRequestHeader before open"
x = h.getResponseHeader("X") : Show "getResponseHeader before open"
h.open "GET", base & "/text", False : Show "open"
WScript.Echo "readyState " & h.readyState
x = h.status : Show "status before send"
x = h.getAllResponseHeaders : Show "getAllResponseHeaders before send"
h.send : Show "send"
WScript.Echo "status " & h.status & " " & TypeName(h.status) & " [" & h.statusText & "] [" & h.responseText & "] " & TypeName(h.responseBody) & " readyState " & h.readyState
WScript.Echo "header [" & h.getResponseHeader("x-test") & "] missing [" & h.getResponseHeader("nope") & "] " & TypeName(h.getResponseHeader("nope"))
Show "getResponseHeader missing"
WScript.Echo "all [" & Replace(h.getAllResponseHeaders, vbCrLf, "\n") & "]"
h.setRequestHeader "A", "1" : Show "setRequestHeader after send"
Set s = h.responseStream : Show "responseStream"
WScript.Echo "responseStream " & TypeName(s)
WScript.Echo "responseXML " & TypeName(h.responseXML) & " [" & h.responseXML.xml & "]"
h.open "GET", base & "/notfound", False : h.send
WScript.Echo "notfound " & h.status & " [" & h.statusText & "] [" & h.responseText & "]"
h.open "GET", base & "/redirect", False : h.send
WScript.Echo "redirect " & h.status & " [" & h.responseText & "]"
h.open "POST", base & "/echo", False : h.setRequestHeader "X-A", "1" : h.send "body text"
WScript.Echo "echo [" & h.responseText & "]"
h.open "POST", base & "/echo", False : h.send
WScript.Echo "echo empty [" & h.responseText & "]"
h.open "GET", base & "/auth", False, "u", "p" : h.send
WScript.Echo "auth " & h.status & " [" & h.responseText & "]"
h.open "GET", base & "/binary", False : h.send
WScript.Echo "binary " & TypeName(h.responseBody) & " " & (UBound(h.responseBody) + 1)
For i = -1 To 4
  v = h.getOption(i)
  If Err.Number <> 0 Then
    WScript.Echo "getOption " & i & " err " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "\n") & "]" : Err.Clear
  Else
    WScript.Echo "getOption " & i & " " & TypeName(v) & " [" & v & "]"
  End If
Next
h.setOption 2, 13056 : Show "setOption 2"
WScript.Echo "getOption 2 " & h.getOption(2)
h.setOption 9, 1 : Show "setOption 9"
h.setProxy 2, "127.0.0.1:1", "" : Show "setProxy"
h.setProxy 5 : Show "setProxy 5"
h.setProxyCredentials "u", "p" : Show "setProxyCredentials"
h.setProxy 1 : Show "setProxy 1"
h.setTimeouts 1000, 1000, 1000, 1000 : Show "setTimeouts"
h.setTimeouts 0, 60000, 30000, 30000
h.open "GET", "http://127.0.0.1:1/x", False : h.send : Show "send refused"
h.open "GET", "nonsense", False : Show "open nonsense"
h.open "GET", "http://no.such.host.invalid/", False : h.send : Show "send unknown host"
h.open "BAD METHOD", base & "/text", False : Show "open bad method"
WScript.Echo "waitForResponse sync " & h.waitForResponse & " " & h.waitForResponse(0)
Set a = CreateObject("Msxml2.ServerXMLHTTP.6.0")
a.onreadystatechange = GetRef("Changed") : Show "onreadystatechange"
changes = ""
a.open "GET", base & "/text", True : Show "open async"
WScript.Echo "after open " & a.readyState
a.send : Show "send async"
WScript.Echo "after send " & a.readyState
r = a.waitForResponse : Show "waitForResponse" ' no timeout: the first request of a process can take seconds on a busy agent
WScript.Echo "waited " & r & " " & a.readyState & " " & a.status & " [" & a.responseText & "] changes [" & changes & "]"
a.open "GET", base & "/slow", True : a.send
WScript.Echo "waitForResponse(1) " & a.waitForResponse(1) & " readyState " & a.readyState
x = a.status : Show "status while pending"
x = a.responseText : Show "responseText while pending"
a.abort : Show "abort"
WScript.Echo "after abort " & a.readyState
x = a.status : Show "status after abort"
a.open "GET", "http://127.0.0.1:1/x", True : a.send : Show "async refused send"
r = a.waitForResponse : Show "waitForResponse refused" ' no timeout: how long a refused connection takes depends on the machine
WScript.Echo r & " " & a.readyState
x = a.status : Show "status after refused"
changes = ""
Set b = CreateObject("Msxml2.ServerXMLHTTP.6.0")
b.onreadystatechange = GetRef("Changed2")
b.open "GET", base & "/text", False : b.send
WScript.Echo "sync changes [" & changes & "]"
Sub Changed2() : changes = changes & b.readyState & " " : End Sub
' more errors and options
Set h = CreateObject("Msxml2.ServerXMLHTTP.6.0")
x = h.statusText : Show "statusText 0"
x = h.responseBody : Show "responseBody 0"
Set x = h.responseXML : Show "responseXML 0"
Set x = h.responseStream : Show "responseStream 0"
x = h.getAllResponseHeaders : Show "getAllResponseHeaders 0"
x = h.waitForResponse(1) : Show "waitForResponse 0"
h.abort : Show "abort 0"
h.open "GET", "", False : Show "open empty url"
h.open "", base & "/text", False : Show "open empty method"
h.open "GET", base & "/text", False
x = h.responseBody : Show "responseBody 1"
x = h.responseText : Show "responseText 1"
Set x = h.responseXML : Show "responseXML 1"
h.send
h.send : Show "send twice"
x = h.status : Show "status after send twice"
h.setOption 4, 1 : Show "setOption 4"
h.setOption -1, "x" : Show "setOption -1"
h.setOption 0, 1252 : Show "setOption 0"
h.setOption 3, "x" : Show "setOption 3"
WScript.Echo h.getOption(0) & " [" & h.getOption(3) & "]"
h.setTimeouts -2, 0, 0, 0 : Show "setTimeouts -2"
h.open "GET", base & "/text", "yes" : Show "open async yes"
h.open "GET", base & "/text", False, "u" : Show "open user only"
h.setProxyCredentials "u", "p" : Show "setProxyCredentials opened"
Set g = CreateObject("Msxml2.ServerXMLHTTP.6.0")
g.setProxyCredentials "u", "p" : Show "setProxyCredentials fresh"
g.setProxy 2, "x:1" : Show "setProxy fresh"

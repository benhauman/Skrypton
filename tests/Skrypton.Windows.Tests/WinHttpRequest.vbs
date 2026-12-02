' WinHttp.WinHttpRequest.5.1: the test runs this script with cscript and with the command line tool against the same loopback HTTP server (its URL
' is the argument; TestHttpServer) and compares the output - requests, responses, headers, redirects, credentials, options, timeouts, the
' WinHTTP errors, asynchronous requests. No events: cscript crashes when the events of WinHttpRequest are connected.
On Error Resume Next
base = WScript.Arguments(0)
Sub Show(l) : WScript.Echo l & ": " & Err.Number & " " & Hex(Err.Number) & " [" & Replace(Replace(Err.Description, vbCrLf, "\n"), vbLf, "\n") & "] [" & Err.Source & "]" : Err.Clear : End Sub
Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
WScript.Echo "TypeName " & TypeName(h)
x = h.Status : Show "Status before Open"
x = h.ResponseText : Show "ResponseText before Open"
h.Send : Show "Send before Open"
h.Open "GET", base & "/text", False : Show "Open"
x = h.Status : Show "Status before Send"
h.Send : Show "Send"
WScript.Echo "Status " & h.Status & " " & TypeName(h.Status) & " [" & h.StatusText & "] [" & h.ResponseText & "] " & TypeName(h.ResponseBody) & " " & (UBound(h.ResponseBody) + 1)
WScript.Echo "Header [" & h.GetResponseHeader("x-test") & "] Content-Type [" & h.GetResponseHeader("Content-Type") & "]"
x = h.GetResponseHeader("nope") : Show "GetResponseHeader nope"
WScript.Echo "All [" & Replace(h.GetAllResponseHeaders, vbCrLf, "\n") & "]"
Set s = h.ResponseStream : Show "ResponseStream"
WScript.Echo "ResponseStream " & TypeName(s)
Set st = CreateObject("ADODB.Stream") : st.Type = 1 : st.Open
st.Write h.ResponseStream : Show "ADODB Stream.Write ResponseStream"
st.Write h.ResponseBody : Show "ADODB Stream.Write ResponseBody"
WScript.Echo "stream size " & st.Size
h.Open "GET", base & "/notfound", False : h.Send
WScript.Echo "notfound " & h.Status & " [" & h.StatusText & "] [" & h.ResponseText & "]"
h.Open "GET", base & "/redirect", False : h.Send
WScript.Echo "redirect " & h.Status & " [" & h.ResponseText & "] Option(1) " & Replace(h.Option(1), base, "<b>")
h.Option(6) = False
h.Open "GET", base & "/redirect", False : h.Send
WScript.Echo "redirect disabled " & h.Status & " Location " & h.GetResponseHeader("Location")
h.Option(6) = True
h.Open "POST", base & "/echo", False : h.SetRequestHeader "X-A", "1" : h.Send "body text"
WScript.Echo "echo [" & h.ResponseText & "]"
h.Open "GET", base & "/auth", False : h.Send
WScript.Echo "auth " & h.Status
h.Open "GET", base & "/auth", False : h.SetCredentials "u", "p", 0 : h.Send : Show "SetCredentials"
WScript.Echo "auth with credentials " & h.Status & " [" & h.ResponseText & "]"
h.Open "GET", base & "/binary", False : h.Send
b = h.ResponseBody
WScript.Echo "binary " & TypeName(b) & " " & (UBound(b) + 1) & " " & AscB(MidB(b, 4, 1))
h.SetAutoLogonPolicy 0 : Show "SetAutoLogonPolicy 0"
h.SetAutoLogonPolicy 9 : Show "SetAutoLogonPolicy 9"
h.SetClientCertificate "LOCAL_MACHINE\Personal\No Such Cert" : Show "SetClientCertificate"
h.SetProxy 2, "127.0.0.1:1", "" : Show "SetProxy"
h.Open "GET", base & "/text", False : h.Send : Show "Send through bad proxy"
h.SetProxy 1 : Show "SetProxy 1"
h.SetTimeouts 1000, 1000, 1000, 1000 : Show "SetTimeouts"
h.SetTimeouts 0, 60000, 30000, 30000
h.Open "GET", "http://127.0.0.1:1/x", False : h.Send : Show "Send refused"
h.Open "GET", "nonsense", False : Show "Open nonsense"
h.Open "GET", "http://no.such.host.invalid/", False : h.Send : Show "Send unknown host"
WScript.Echo "Option(0) " & h.Option(0) & " Option(2) " & TypeName(h.Option(2)) & " " & h.Option(2) & " Option(4) " & h.Option(4) & " Option(6) " & h.Option(6)
x = h.Option(99) : Show "Option(99)"
w.Open "GET", base & "/text", True : Show "Open async"
w.Send : Show "Send async"
WScript.Echo "after async Send " & w.WaitForResponse & " " & w.Status ' no timeout: the first request of a process can take seconds on a busy agent
w.Open "GET", base & "/slow", True : w.Send
Set w = CreateObject("WinHttp.WinHttpRequest.5.1")
w.Open "GET", base & "/text", True : Show "Open async"
w.Send : Show "Send async"
r = w.WaitForResponse : Show "WaitForResponse"
WScript.Echo "after async Send " & r & " " & w.Status & " [" & w.ResponseText & "]"
w.Open "GET", base & "/slow", True : w.Send
WScript.Echo "WaitForResponse(1) " & w.WaitForResponse(1)
x = w.Status : Show "Status while pending"
w.Abort : Show "Abort"
x = w.Status : Show "Status after Abort"
w.Open "GET", "http://127.0.0.1:1/x", True : w.Send : Show "async refused Send"
r = w.WaitForResponse : Show "WaitForResponse refused" ' no timeout: how long a refused connection takes depends on the machine
w.Open "GET", base & "/text", False : w.Send
WScript.Echo "WaitForResponse sync " & w.WaitForResponse & " " & w.WaitForResponse(0)
' the options and the arguments
Set h = CreateObject("WinHttp.WinHttpRequest.5.1")
For i = 0 To 22
  v = h.Option(i)
  If Err.Number <> 0 Then
    WScript.Echo i & ": err " & Hex(Err.Number) : Err.Clear
  Else
    WScript.Echo i & ": " & TypeName(v) & " [" & v & "]"
  End If
  h.Option(i) = v
  If Err.Number <> 0 Then WScript.Echo "   set err " & Hex(Err.Number) : Err.Clear
Next
h.Option(2) = "x" : WScript.Echo "set 2 x " & Hex(Err.Number) : Err.Clear
h.Option(6) = 5 : WScript.Echo "set 6 5 " & Hex(Err.Number) & " " & h.Option(6) : Err.Clear
h.Option(0) = "agent" : WScript.Echo h.Option(0)
h.Open "GET", base & "/text", False
WScript.Echo "after Open Option(1) " & h.Option(1)
h.Open "GET", "ftp://127.0.0.1/x", False : WScript.Echo "ftp " & Hex(Err.Number) : Err.Clear
h.Open "GET", "", False : WScript.Echo "empty " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
h.Open "BAD METHOD", base & "/text", False : WScript.Echo "bad method " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
h.Open "GET", base & "/text" : WScript.Echo "2 args " & Hex(Err.Number) : Err.Clear
h.SetRequestHeader "Bad Header", "x" : WScript.Echo "bad header " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
h.Send : WScript.Echo h.Status
h.SetRequestHeader "X", "1" : WScript.Echo "header after Send " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
WScript.Echo "WaitForResponse sync " & h.WaitForResponse & " " & h.WaitForResponse(0)
h.Abort : x = h.ResponseText : WScript.Echo "after Abort " & Hex(Err.Number) : Err.Clear
h.SetTimeouts -2, 0, 0, 0 : WScript.Echo "SetTimeouts -2 " & Hex(Err.Number) : Err.Clear
h.SetCredentials "u", "p", 0 : WScript.Echo "SetCredentials before Open " & Hex(Err.Number) & " [" & Err.Description & "]" : Err.Clear
h.SetCredentials "u", "p", 5 : WScript.Echo "SetCredentials 5 " & Hex(Err.Number) : Err.Clear
h.SetProxy 5 : WScript.Echo "SetProxy 5 " & Hex(Err.Number) : Err.Clear
h.SetAutoLogonPolicy 2 : WScript.Echo "SetAutoLogonPolicy 2 " & Hex(Err.Number) : Err.Clear

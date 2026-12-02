' GetObject("LDAP://RootDSE") (ADSI): the test runs this script with cscript and the command line tool and compares the output - the properties
' of IADs, Get / GetEx of the attributes of the domain (or, on a machine without a domain, the same error), an attribute that is not there,
' the attributes by name, Schema of RootDSE, GetInfo, Put, SetInfo (the server does not change RootDSE)
On Error Resume Next
Sub R(l) : WScript.Echo l & " " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "") & "] " & Err.Source : Err.Clear : End Sub
Dim rd : Set rd = GetObject("LDAP://RootDSE") : R "GetObject"
WScript.Echo "TypeName " & TypeName(rd) & " VarType " & VarType(rd)
WScript.Echo "Name " & rd.Name & " | Class [" & rd.Class & "] | ADsPath " & rd.ADsPath & " | Parent " & rd.Parent & " | GUID " & rd.GUID : R "properties"
Dim s : s = rd.Schema : R "Schema"
Dim a, v
For Each a In Array("defaultNamingContext", "rootDomainNamingContext", "configurationNamingContext", "schemaNamingContext", "dnsHostName", "serverName", "domainFunctionality", "isGlobalCatalogReady", "subschemaSubentry", "dsServiceName", "namingContexts", "supportedLDAPVersion", "noSuchAttribute")
  Err.Clear : v = rd.Get(a)
  If Err.Number <> 0 Then
    R "Get " & a
  ElseIf IsArray(v) Then
    WScript.Echo "Get " & a & " " & TypeName(v) & " " & (UBound(v) + 1)
  Else
    WScript.Echo "Get " & a & " " & TypeName(v) & " [" & v & "]"
  End If
Next
v = rd.GetEx("dnsHostName") : WScript.Echo "GetEx " & TypeName(v) & " " & UBound(v) & " [" & v(0) & "]" : R "GetEx"
v = rd.GetEx("noSuchAttribute") : R "GetEx missing"
WScript.Echo "by name " & rd.defaultNamingContext & " | " & rd.DNSHOSTNAME : R "by name"
v = rd.noSuchAttribute : R "by name missing"
rd.GetInfo : R "GetInfo"
rd.GetInfoEx Array("defaultNamingContext"), 0 : R "GetInfoEx"
rd.Put "skryptonTest", "x" : R "Put"
WScript.Echo "after Put [" & rd.Get("skryptonTest") & "]" : R "Get after Put"
rd.SetInfo : R "SetInfo"
Dim lower : Set lower = GetObject("ldap://rootdse") : WScript.Echo "lower case " & (lower.Get("dnsHostName") = rd.Get("dnsHostName")) : R "lower case"
Dim byServer : Set byServer = GetObject("LDAP://" & rd.Get("dnsHostName") & "/RootDSE") : WScript.Echo "by server " & byServer.ADsPath : R "by server"
Dim domain : Set domain = GetObject("LDAP://" & rd.Get("defaultNamingContext")) : WScript.Echo "domain " & TypeName(domain) & " " & domain.Class & " " & (domain.Name <> "") : R "domain"
Dim missing : Set missing = GetObject("LDAP://CN=NoSuchObject,CN=Users," & rd.Get("defaultNamingContext")) : R "no such object"
' a user validated as scripts do it: OpenDSObject of GetObject("LDAP:") with the credentials (here those of the process, then a wrong password of a
' user that does not exist: 0x8007052E = -2147023570)
Function ValidateADUser(strUser, strPassword, ByRef strLog)
    On Error Resume Next
    ValidateADUser = 99
    Dim objRootDSE : Set objRootDSE = GetObject("LDAP://RootDSE")
    Dim strBaseDN : strBaseDN = objRootDSE.Get("defaultNamingContext")
    Dim objConn : Set objConn = GetObject("LDAP:")
    Dim objUser : Set objUser = objConn.OpenDSObject("LDAP://" & strBaseDN, strUser, strPassword, 1)
    If Err.Number = 0 Then
        ValidateADUser = 0 : strLog = "bound " & objUser.Class
    ElseIf Err.Number = -2147023570 Then
        ValidateADUser = 20 : strLog = Err.Description & " | " & Err.Source
    Else
        ValidateADUser = 40 : strLog = Err.Number & ": " & Err.Description
    End If
End Function
Dim log, result
Dim ns : Set ns = GetObject("LDAP:") : WScript.Echo "namespace " & TypeName(ns) & " " & ns.Name & " " & ns.Class : R "namespace"
result = ValidateADUser(vbNullString, vbNullString, log) : WScript.Echo "ValidateADUser current " & result & " " & log
result = ValidateADUser("skrypton-no-such-user", "wrong", log) : WScript.Echo "ValidateADUser wrong " & result & " " & log

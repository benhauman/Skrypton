' ADO with the provider of ADSI (ADsDSOObject), as scripts in production use it: the test runs this script with cscript and the command line tool
' and compares the output - the connection (its properties, Open "Active Directory Provider" / "Provider=ADsDSOObject;"), the search properties of a
' command, the LDAP dialect with RecordCount, the SQL dialect with attributes of several values into a disconnected Recordset, the errors of a query
On Error Resume Next
Sub R(l) : WScript.Echo l & " " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "") & "]" : Err.Clear : End Sub
Dim objRootDSE : Set objRootDSE = GetObject("LDAP://RootDSE")
Dim strDNSDomain : strDNSDomain = objRootDSE.Get("defaultNamingContext")
Dim strDomaincontoller : strDomaincontoller = objRootDSE.Get("dnsHostName")
Dim strUserID : strUserID = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%USERNAME%")
' 1. the LDAP dialect with a Command, RecordCount
Dim strCommand : strCommand = "<LDAP://" & strDomaincontoller & "/" & strDNSDomain & ">;(&(objectCategory=person)(objectClass=user)(samAccountName=" & strUserID & "));adspath;subtree"
Dim objConnection : Set objConnection = CreateObject("ADODB.Connection")
objConnection.Open "Provider=ADsDSOObject;" : R "open"
Dim objCommand : Set objCommand = CreateObject("ADODB.Command")
objCommand.ActiveConnection = objConnection : R "ActiveConnection"
objCommand.CommandText = strCommand
Dim objRecordSet : Set objRecordSet = objCommand.Execute : R "Execute"
WScript.Echo "RecordCount " & objRecordSet.RecordCount & " EOF " & objRecordSet.EOF & " Fields " & objRecordSet.Fields.Count & " " & objRecordSet.Fields(0).Name & " Type " & objRecordSet.Fields(0).Type
WScript.Echo "found " & (InStr(objRecordSet("adspath"), "LDAP://" & strDomaincontoller & "/CN=") = 1)
WScript.Echo "CursorType " & objRecordSet.CursorType & " LockType " & objRecordSet.LockType & " CursorLocation " & objRecordSet.CursorLocation : R "cursor"
Set objRecordSet = objConnection.Execute("<LDAP://" & strDNSDomain & ">;(&(objectCategory=person)(samAccountName=skrypton-no-such-user));adspath;subtree")
WScript.Echo "none RecordCount " & objRecordSet.RecordCount & " EOF " & objRecordSet.EOF : R "none"
' 2. the SQL dialect, multi-valued attributes into a disconnected recordset
Dim objConn : Set objConn = CreateObject("ADODB.Connection")
Dim objRSlokal : Set objRSlokal = CreateObject("ADODB.Recordset")
objConn.Open "Provider=ADsDSOObject;"
Dim strSQL : strSQL = "SELECT displayName,name,mailNickname,mail,proxyAddresses,member,objectClass " & _
    "FROM 'LDAP://" & strDNSDomain & "' WHERE samAccountName='" & strUserID & "'"
Dim objRSAD : Set objRSAD = objConn.Execute(strSQL) : R "sql"
Dim i, s : s = ""
For i = 0 To objRSAD.Fields.Count - 1 : s = s & objRSAD.Fields(i).Name & ":" & objRSAD.Fields(i).Type & " " : Next
WScript.Echo "sql fields " & s
Dim classes : classes = objRSAD("objectClass").Value
WScript.Echo "proxyAddresses " & TypeName(objRSAD("proxyAddresses").Value) & " objectClass " & TypeName(classes) & " " & classes(0) & " member " & TypeName(objRSAD("member").Value) & " mail " & TypeName(objRSAD("mail").Value)
objRSlokal.Fields.Append "Mailadresse", 202, 255
objRSlokal.Fields.Append "name", 202, 255
objRSlokal.Open
' (only with a Recordset: on a machine without a domain the query fails - with On Error Resume Next "Do Until objRSAD.EOF" would never end)
Dim guard : guard = 0
If TypeName(objRSAD) = "Recordset" Then
    Do Until objRSAD.EOF Or (guard > 1000)
        guard = guard + 1
        If (Not IsNull(objRSAD("mail"))) And objRSAD("mail") <> "" Then
            objRSlokal.AddNew
            objRSlokal("Mailadresse") = objRSAD("mail")
            objRSlokal("name") = objRSAD("displayName")
            objRSlokal.Update
        End If
        objRSAD.MoveNext
    Loop
End If
objRSlokal.Sort = "Mailadresse"
WScript.Echo "lokal " & objRSlokal.RecordCount & " " & (Len(CStr(objRSlokal.Fields(0).Value)) > 0) : R "lokal"
Set objRSAD = objConn.Execute("SELECT name FROM 'LDAP://" & strDNSDomain & "' WHERE objectCategory='person' AND name='zzz-no-such*'") : R "sql none"
WScript.Echo "sql none EOF " & objRSAD.EOF & " " & objRSAD.RecordCount
Set objRSAD = objConn.Execute("<LDAP://" & strDNSDomain & ">;(bad filter;name;subtree") : R "bad filter"
WScript.Echo "bad filter errors " & objConn.Errors.Count & " " & objConn.Errors(0).Source : R "errors"
Set objRSAD = objConn.Execute("<LDAP://CN=NoSuch," & strDNSDomain & ">;(name=*);name;base") : R "no such object"
' the connection and the command of the provider
Dim cn : Set cn = CreateObject("ADODB.Connection") : cn.Provider = "ADsDSOObject"
WScript.Echo "cn properties " & cn.Properties("User ID").Value & "|" & cn.Properties("Encrypt Password").Value & "|" & cn.Properties("ADSI Flag").Value : R "cn properties"
cn.Open "Active Directory Provider" : R "Open Active Directory Provider"
WScript.Echo "connection " & cn.Provider & " " & cn.State & " [" & cn.ConnectionString & "]"
Dim cmd : Set cmd = CreateObject("ADODB.Command")
x = cmd.Properties("Page Size") : R "Page Size without a connection"
Set cmd.ActiveConnection = cn
cmd.Properties("Page Size") = 1000 : cmd.Properties("Searchscope") = 2 : cmd.Properties("Timeout") = 30 : R "search properties"
WScript.Echo "Page Size " & cmd.Properties("Page Size") & " SearchScope " & cmd.Properties("SearchScope") & " Sort On [" & cmd.Properties("Sort On") & "] Cache Results " & cmd.Properties("Cache Results")
cmd.CommandText = "<GC://" & strDNSDomain & ">;(&(objectCategory=computer)(dNSHostName=" & strDomaincontoller & "));name,dNSHostName;subtree"
Set objRecordSet = cmd.Execute : R "GC query"
WScript.Echo "GC " & objRecordSet.RecordCount & " " & (LCase(objRecordSet("dNSHostName")) = LCase(strDomaincontoller))

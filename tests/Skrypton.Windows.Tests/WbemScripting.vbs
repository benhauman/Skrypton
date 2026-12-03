' WbemScripting (WMI): the test runs this script with cscript and with the command line tool and compares the output - SWbemLocator,
' SWbemServicesEx, SWbemObjectSet, SWbemObjectEx and its sets, paths, security, SWbemDateTime, the errors of WMI (the WMI of the machine)
On Error Resume Next
Sub Show(l) : WScript.Echo l & ": " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "\n") & "] [" & Err.Source & "]" : Err.Clear : End Sub
Function V(x)
  If IsObject(x) Then
    If x Is Nothing Then V = "Nothing" Else V = TypeName(x)
  ElseIf IsNull(x) Then
    V = "Null"
  ElseIf IsArray(x) Then
    V = TypeName(x) & "(" & (UBound(x) + 1) & ")"
  Else
    V = TypeName(x) & "[" & x & "]"
  End If
End Function
Set l = CreateObject("WbemScripting.SWbemLocator")
WScript.Echo "Locator " & TypeName(l) & " Security_ " & TypeName(l.Security_) & " imp " & l.Security_.ImpersonationLevel & " auth " & l.Security_.AuthenticationLevel & " privileges " & TypeName(l.Security_.Privileges) & " " & l.Security_.Privileges.Count
Set s = l.ConnectServer(".", "root\cimv2")
WScript.Echo "Services " & TypeName(s) & " Security_ " & TypeName(s.Security_)
Set c = s.Get("Win32_OperatingSystem")
WScript.Echo "class " & TypeName(c) & " Path_ " & TypeName(c.Path_) & " Rel [" & c.Path_.RelPath & "] Class " & c.Path_.Class & " IsClass " & c.Path_.IsClass & " Namespace " & c.Path_.Namespace & " IsSingleton " & c.Path_.IsSingleton
WScript.Echo "Derivation_ " & V(c.Derivation_) & " " & Join(c.Derivation_, ",")
WScript.Echo "Properties_ " & TypeName(c.Properties_) & " " & (c.Properties_.Count > 10) & " Methods_ " & TypeName(c.Methods_) & " " & c.Methods_.Count & " Qualifiers_ " & TypeName(c.Qualifiers_)
Set p = c.Properties_("Caption")
WScript.Echo "Property " & TypeName(p) & " " & p.Name & " CIMType " & p.CIMType & " IsArray " & p.IsArray & " IsLocal " & p.IsLocal & " Origin " & p.Origin & " Value " & V(p.Value) & " Qualifiers " & TypeName(p.Qualifiers_)
Set m = c.Methods_("Reboot")
WScript.Echo "Method " & TypeName(m) & " " & m.Name & " Origin " & m.Origin & " In " & V(m.InParameters) & " Out " & V(m.OutParameters) & " " & m.OutParameters.Properties_.Count
Show "class"
Set os = s.InstancesOf("Win32_OperatingSystem")
WScript.Echo "InstancesOf " & TypeName(os) & " " & os.Count & " Security_ " & TypeName(os.Security_)
For Each o In os
  WScript.Echo "  " & TypeName(o) & " " & TypeName(o.Caption) & " IsClass " & o.Path_.IsClass & " Keys " & TypeName(o.Path_.Keys) & " " & o.Path_.Keys.Count
  WScript.Echo "  ItemIndex " & TypeName(os.ItemIndex(0)) & " Item " & TypeName(os.Item(o.Path_.RelPath))
  WScript.Echo "  CompareTo_ " & o.CompareTo_(o) & " Clone " & TypeName(o.Clone_) & " text " & (InStr(o.GetObjectText_, "instance of Win32_OperatingSystem") > 0)
Next
Show "instances"
Set ps = s.ExecQuery("SELECT Name, ProcessId FROM Win32_Process WHERE ProcessId = 4")
WScript.Echo "ExecQuery " & TypeName(ps) & " " & ps.Count
For Each pr In ps : WScript.Echo "  " & pr.Name & " " & pr.ProcessId & " " & V(pr.ExecutablePath) & " Properties_ " & pr.Properties_.Count : Next
Show "query"
Set bad = s.ExecQuery("SELECT * FROM NoSuchClass")
x = bad.Count : Show "query bad class"
Set bad2 = s.ExecQuery("garbage")
x = bad2.Count : Show "query bad syntax"
Set g = s.Get("Win32_Process.Handle=""4""")
WScript.Echo "Get instance " & TypeName(g) & " " & g.Name & " " & g.Path_.RelPath
Set g2 = s.Get("NoSuchClass") : Show "Get bad"
Set g3 = s.Get("Win32_Process.Handle=""999999""") : Show "Get missing instance"
Set sub1 = s.SubclassesOf("CIM_LogicalDisk")
WScript.Echo "SubclassesOf " & TypeName(sub1) & " " & (sub1.Count > 0)
Show "subclasses"
Set mo = GetObject("winmgmts:\\.\root\cimv2:Win32_Process.Handle=""4""")
WScript.Echo "moniker object " & TypeName(mo) & " " & mo.Name
Set cls = GetObject("winmgmts:Win32_Process")
WScript.Echo "moniker class " & TypeName(cls) & " IsClass " & cls.Path_.IsClass
Set inst = cls.Instances_
WScript.Echo "Instances_ " & TypeName(inst) & " " & (inst.Count > 1)
Set ass = s.AssociatorsOf("Win32_Process.Handle=""4""", "Win32_SystemProcesses") ' the association class: all associations of a process take seconds (CI time)
WScript.Echo "AssociatorsOf " & TypeName(ass) & " " & ass.Count
Show "associators"
Set refs = s.ReferencesTo("Win32_Process.Handle=""4""", "Win32_SystemProcesses")
WScript.Echo "ReferencesTo " & TypeName(refs) & " " & refs.Count
Show "references"
For Each o In ass : WScript.Echo "associator class " & o.Path_.Class : Next
For Each o In refs : WScript.Echo "reference class " & o.Path_.Class & " " & (InStr(o.Path_.RelPath, "PartComponent=") > 0) : Next
WScript.Echo "ResultClass " & s.AssociatorsOf("Win32_Process.Handle=""4""", , "Win32_ComputerSystem").Count & " ClassesOnly " & s.AssociatorsOf("Win32_Process.Handle=""4""", "Win32_SystemProcesses", , , , True).ItemIndex(0).Path_.IsClass
WScript.Echo "Associators_ " & mo.Associators_("Win32_SystemProcesses").Count & " References_ " & mo.References_("Win32_SystemProcesses").Count
Show "association filters"
Set sp = s.Get("Win32_Process").SpawnInstance_
WScript.Echo "SpawnInstance_ " & TypeName(sp) & " " & V(sp.Name) & " Path [" & sp.Path_.Path & "]"
Show "spawn"
Set inP = s.Get("Win32_Process").Methods_("Create").InParameters.SpawnInstance_
WScript.Echo "InParameters " & TypeName(inP) & " " & inP.Properties_.Count
Set outP = s.ExecMethod("Win32_Process.Handle=""4""", "GetOwner")
WScript.Echo "ExecMethod " & TypeName(outP) & " " & V(outP.ReturnValue)
Show "ExecMethod"
r = s.Get("Win32_Process.Handle=""4""").GetOwner(u, d)
WScript.Echo "direct method " & V(r) & " " & V(u)
Show "direct method"
x = g.NoSuchProperty : Show "missing property"
g.Name = "x" : Show "set property"
g.Put_ : Show "Put_ on a process"
s.Delete "Win32_Process.Handle=""999999""" : Show "Delete missing"
Set ns = s.ExecNotificationQuery("SELECT * FROM __InstanceCreationEvent WITHIN 1 WHERE TargetInstance ISA 'Win32_Process'")
WScript.Echo "ExecNotificationQuery " & TypeName(ns)
Show "notification"
Set k = CreateObject("WbemScripting.SWbemSink")
WScript.Echo "Sink " & TypeName(k)
Show "sink"
Set nv = CreateObject("WbemScripting.SWbemNamedValueSet")
WScript.Echo "NamedValueSet " & TypeName(nv)
Set dt = CreateObject("WbemScripting.SWbemDateTime")
dt.SetVarDate #1/2/2020 3:04:05 AM#, True
WScript.Echo "DateTime " & TypeName(dt) & " " & Left(dt.Value, 21)
Set op = CreateObject("WbemScripting.SWbemObjectPath")
op.Path = "\\.\root\cimv2:Win32_Process.Handle=""4"""
WScript.Echo "ObjectPath " & TypeName(op) & " " & op.Class & " " & op.RelPath & " " & op.Namespace & " Keys " & op.Keys.Count & " " & op.Keys("Handle").Name & "=" & op.Keys("Handle").Value
Set bs = l.ConnectServer(".", "root\nosuch") : Show "ConnectServer bad namespace"
' SWbemDateTime
Set dt = CreateObject("WbemScripting.SWbemDateTime")
WScript.Echo "new [" & dt.Value & "] " & dt.Year & " " & dt.YearSpecified & " UTC " & dt.UTC & " " & dt.IsInterval
dt.SetVarDate #1/2/2020 3:04:05 AM#, True
WScript.Echo "[" & dt.Value & "] " & dt.Year & "-" & dt.Month & "-" & dt.Day & " " & dt.Hours & ":" & dt.Minutes & ":" & dt.Seconds & "." & dt.Microseconds & " UTC " & dt.UTC
WScript.Echo "GetVarDate " & dt.GetVarDate & " " & dt.GetVarDate(False) & " " & TypeName(dt.GetVarDate)
dt.SetVarDate #1/2/2020 3:04:05 AM#, False
WScript.Echo "utc [" & dt.Value & "]"
dt.Value = "20211231235959.123456-300"
WScript.Echo "parsed " & dt.Year & " " & dt.Microseconds & " " & dt.UTC & " " & dt.GetVarDate(False)
dt.Value = "garbage" : WScript.Echo "bad " & Hex(Err.Number) & " " & Err.Description & " " & Err.Source : Err.Clear
dt.Value = "00000001020304.000000:000"
WScript.Echo "interval " & dt.IsInterval & " " & dt.Day & " " & dt.Hours
dt.SetFileTime "132223599450000000", False
WScript.Echo "SetFileTime [" & dt.Value & "]"
dt.Year = 2030 : WScript.Echo "Year= [" & dt.Value & "]"
dt.YearSpecified = False : WScript.Echo "unspecified [" & dt.Value & "]"
dt.Value = "00000001020304.000000:000"
x = dt.GetFileTime : WScript.Echo Hex(Err.Number) & " [" & Err.Description & "] " & Err.Source : Err.Clear
x = dt.GetVarDate : WScript.Echo Hex(Err.Number) & " [" & Err.Description & "] " & Err.Source : Err.Clear
dt.SetVarDate #1/2/2020 3:04:05 AM#, False
WScript.Echo dt.GetFileTime(False) & " " & dt.GetFileTime
' the security of a locator
Set l2 = CreateObject("WbemScripting.SWbemLocator")
x = l2.Security_.ImpersonationLevel : WScript.Echo "imp " & x & " " & Hex(Err.Number) : Err.Clear
x = l2.Security_.AuthenticationLevel : WScript.Echo "auth " & x & " " & Hex(Err.Number) & " " & Err.Description & Err.Source : Err.Clear
x = l2.Security_.Privileges.Count : WScript.Echo "priv " & x & " " & Hex(Err.Number) : Err.Clear
l2.Security_.AuthenticationLevel = 6 : WScript.Echo "set auth " & Hex(Err.Number) : Err.Clear
x = l2.Security_.AuthenticationLevel : WScript.Echo "auth2 " & x & " " & Hex(Err.Number) : Err.Clear
Set s2 = l2.ConnectServer
WScript.Echo "svc " & s2.Security_.ImpersonationLevel & " " & s2.Security_.AuthenticationLevel & " " & Hex(Err.Number)

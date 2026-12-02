# Coverage

How much of the documented behaviour of Windows VBScript, MSScriptControl and the COM components that `CreateObject` provides Skrypton implements - per member, with the parity tests that compare it with Windows (`cscript.exe` and the real components).

Coverage = (implemented + partial / 2) / (members - not applicable). Implemented means: present and behaving as documented in the tested paths - not that every argument combination was compared with Windows. Each page names its basis (which members of the documentation it counts) and its parity tests.

The parity scripts (`tests/Skrypton.Tests/VbsResources/ComParity_*.vbs`, the expected output captured with `cscript.exe`) run on both runtimes that Skrypton ships for: on .NET in Skrypton.Tests and on .NET Framework (Skrypton.Windows.NetFx, x86 in production) in Skrypton.Windows.NetFx.Tests (`CliParityTests.ParityScriptOnNetFramework`) - reflection and number formatting differ between them (#388: element.attributes failed on .NET Framework only). A parity test counts for "Parity test: yes" only when the script calls the member - a fix of a member adds the call to a parity script.

Keep the pages up to date with each change of a component or of the language (same pull request). New page: copy [TEMPLATE.md](TEMPLATE.md).

## Language and host

| Area | Members | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|---|
| [VBScript language](vbscript-language.md) (functions, statements, objects) | 126 | 126 | 0 | 0 | 0 | 100% |
| [MSScriptControl.ScriptControl](scriptcontrol.md) | 19 | 16 | 1 | 2 | 0 | 87% |
| [WScript](com/WScript.md) (Windows Script Host object) | 33 | 30 | 3 | 0 | 0 | 95% |

## COM objects

| ProgID | Members | Implemented | Partial | Not implemented | Not applicable | Coverage |
|---|---|---|---|---|---|---|
| [VBScript.RegExp](com/VBScript.RegExp.md) | 15 | 15 | 0 | 0 | 0 | 100% |
| [Scripting.Dictionary](com/Scripting.Dictionary.md) | 10 | 10 | 0 | 0 | 0 | 100% |
| [Msxml2.ServerXMLHTTP](com/Msxml2.ServerXMLHTTP.md) (also Msxml2.XMLHTTP, Microsoft.XMLHTTP) | 20 | 20 | 0 | 0 | 0 | 100% |
| [Scripting.FileSystemObject](com/Scripting.FileSystemObject.md) | 92 | 92 | 0 | 0 | 0 | 100% |
| [ADODB.Stream](com/ADODB.Stream.md) | 22 | 22 | 0 | 0 | 0 | 100% |
| [WinHttp.WinHttpRequest.5.1](com/WinHttp.WinHttpRequest.md) | 22 | 22 | 0 | 0 | 0 | 100% |
| [ADODB.Command](com/ADODB.Command.md) | 30 | 30 | 0 | 0 | 0 | 100% |
| [Msxml2.DOMDocument](com/Msxml2.DOMDocument.md) (also `Microsoft.XMLDOM`) | 100 | 94 | 6 | 0 | 0 | 97% |
| [WScript.Shell](com/WScript.Shell.md) | 41 | 41 | 0 | 0 | 0 | 100% |
| [InternetExplorer.Application](com/InternetExplorer.Application.md) | 47 | 15 | 32 | 0 | 0 | 66% |
| [MAPI.Session](com/MAPI.Session.md) (member list partly unverified) | 39 | 9 | 6 | 24 | 0 | 31% |
| [CDO.Message](com/CDO.Message.md) | 60 | 56 | 2 | 0 | 2 | 98% |
| [ADODB.Connection](com/ADODB.Connection.md) | 30 | 30 | 0 | 0 | 0 | 100% |
| [CDO.Configuration](com/CDO.Configuration.md) | 26 | 25 | 0 | 0 | 1 | 100% |
| [ADODB.Recordset](com/ADODB.Recordset.md) | 87 | 87 | 0 | 0 | 0 | 100% |
| [Outlook.Application](com/Outlook.Application.md) | 676 | 85 | 8 | 583 | 0 | 13% |
| [WbemScripting.SWbemLocator](com/WbemScripting.SWbemLocator.md) (also `GetObject("winmgmts:")`) | 51 | 49 | 2 | 0 | 0 | 98% |
| [Excel.Application](com/Excel.Application.md) | 890 | 53 | 11 | 826 | 0 | 7% |
| [Scriptlet.TypeLib](com/Scriptlet.TypeLib.md) | 9 | 9 | 0 | 0 | 0 | 100% |
| [htmlfile](com/htmlfile.md) | 120 | 109 | 11 | 0 | 0 | 95% |
| [Word.Application](com/Word.Application.md) | 903 | 38 | 5 | 860 | 0 | 5% |
| [Shell.Application](com/Shell.Application.md) | 69 | 66 | 0 | 0 | 3 | 100% |
| [LDAP://RootDSE](com/LDAP.RootDSE.md) (ADSI, `GetObject("LDAP://..")`, `GetObject("LDAP:").OpenDSObject`) | 14 | 14 | 0 | 0 | 0 | 100% |

The Office applications (Word, Excel, Outlook) have very large object models: their pages count every documented member of the objects that scripts use, so the percentages are low although the common script paths (open / read / write / save a document, send a mail, query a WMI class) work. The pages list which members those are.

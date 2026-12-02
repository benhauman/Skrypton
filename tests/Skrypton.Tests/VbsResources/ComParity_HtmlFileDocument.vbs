' Parity script: the expected output (ComParity_HtmlFileDocument.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' htmlfile: the document and the window without a page - properties, collections, the errors of MSHTML, createElement, the commands (issue: coverage of htmlfile)
On Error Resume Next
Sub R(l) : Out l & " " & Hex(Err.Number) & " [" & Replace(Err.Description, vbCrLf, "") & "]" : Err.Clear : End Sub
Dim h : Set h = CreateObject("htmlfile")
Dim w : Set w = h.parentWindow
Dim x
Out "[" & h.mimeType & "]|" & h.protocol & "|" & h.charset & "|" & h.defaultCharset & "|[" & h.cookie & "]|" & h.designMode & "|" & h.expando
Out "[" & h.fileUpdatedDate & "]|[" & h.nameProp & "]|" & h.security & "|" & h.readyState & "|[" & h.referrer & "]|[" & h.title & "]|" & h.URL
Out h.alinkColor & "|" & h.bgColor & "|" & h.fgColor & "|" & h.linkColor & "|" & h.vlinkColor
Out TypeName(h.onclick) & "|" & TypeName(h.onreadystatechange) & "|" & TypeName(h.onmouseover) & "|" & TypeName(w.onload) & "|" & TypeName(w.onblur)
x = h.domain : R "domain"
x = h.fileSize : R "fileSize"
x = h.fileCreatedDate : R "fileCreatedDate"
x = h.fileModifiedDate : R "fileModifiedDate"
Out TypeName(h.activeElement) & "|" & TypeName(h.body) & "|" & TypeName(h.all) & "|" & h.all.length & "|" & h.forms.length & "|" & h.images.length & "|" & h.links.length & "|" & h.anchors.length
Out TypeName(h.applets) & "|" & TypeName(h.embeds) & "|" & TypeName(h.plugins) & "|" & TypeName(h.scripts) & "|" & TypeName(h.all(0)) & "|" & TypeName(h.all.tags("p")) & "|" & h.all.tags("p").length
Out TypeName(h.styleSheets) & "|" & h.styleSheets.length & "|" & TypeName(h.frames) & "|" & (h.frames Is w) & "|" & TypeName(h.selection) & "|" & h.selection.type
Out TypeName(h.location) & "|" & h.location & "|" & h.location.href & "|" & h.location.protocol & "|" & h.location.pathname & "|[" & h.location.host & "]"
h.write "<p>x</p>" : R "write"
h.writeln "<p>x</p>" : R "writeln"
h.open : R "open"
h.close : R "close"
h.clear : R "clear"
h.title = "abc" : R "title set"
Out h.execCommand("Bold") & "|" & h.execCommandShowHelp("Bold") & "|" & h.queryCommandSupported("Bold") & "|" & h.queryCommandSupported("Nonsense")
Out h.queryCommandEnabled("Bold") & "|" & h.queryCommandState("Bold") & "|" & h.queryCommandIndeterm("Bold") & "|" & h.queryCommandValue("Bold") & "|[" & h.queryCommandText("Bold") & "]"
x = h.queryCommandEnabled("Nonsense") : R "queryCommandEnabled Nonsense"
x = h.queryCommandValue("Nonsense") : R "queryCommandValue Nonsense"
x = h.queryCommandText("Nonsense") : R "queryCommandText Nonsense"
Out TypeName(h.elementFromPoint(1, 1))
Set x = h.createStyleSheet() : R "createStyleSheet"
Out TypeName(h.createElement("div")) & "|" & TypeName(h.createElement("span")) & "|" & TypeName(h.createElement("b")) & "|" & TypeName(h.createElement("table")) & "|" & TypeName(h.createElement("foo")) & "|" & TypeName(h.createElement("a")) & "|" & TypeName(h.createElement("p"))
Dim e : Set e = h.createElement("div")
e.innerText = "a<b & c"
e.innerHTML = "<i>ignored</i>"
e.id = "q" : e.className = "c"
Out e.tagName & "|" & e.innerText & "|" & e.innerHTML & "|" & e.id & "|" & e.className & "|" & Replace(e.outerHTML, vbCrLf, "\n")
h.alinkColor = "#123456" : h.bgColor = "red" : h.fgColor = "blue" : h.vlinkColor = 255 : h.linkColor = "#ABC"
Out h.alinkColor & "|" & h.bgColor & "|" & h.fgColor & "|" & h.vlinkColor & "|" & h.linkColor
h.designMode = "On" : Out h.designMode
h.designMode = "x" : Out "designMode x " & Hex(Err.Number) : Err.Clear
h.cookie = "a=1" : Out "[" & h.cookie & "]"
h.onclick = "x" : Out TypeName(h.onclick) & "|" & h.onclick
Out w.closed & "|[" & w.defaultStatus & "]|" & w.length & "|[" & w.name & "]|" & w.offscreenBuffering & "|[" & w.status & "]|" & TypeName(w.opener)
Out TypeName(w.parent) & "|" & (w.parent Is w) & "|" & (w.self Is w) & "|" & (w.top Is w) & "|" & TypeName(w.document) & "|" & TypeName(w.location) & "|" & TypeName(w.event)
w.status = "s" : w.defaultStatus = "d" : w.name = "n"
Out "[" & w.status & "]|[" & w.defaultStatus & "]|" & w.name
x = w.setTimeout("x = 1", 10) : Out TypeName(x) & "|" & x
w.clearTimeout x : R "clearTimeout"
x = w.setInterval("x = 1", 10) : Out x
w.clearInterval x : R "clearInterval"
w.navigate "about:blank" : R "navigate"
Set x = w.item(0) : R "item"
w.focus : w.blur : w.moveTo 1, 1 : w.moveBy 1, 1 : w.resizeTo 1, 1 : w.resizeBy 1, 1 : w.scroll 1, 1 : w.scrollTo 1, 1 : w.scrollBy 1, 1 : w.showHelp "x" : R "window methods"
Dim cd : Set cd = w.clipboardData
cd.dropEffect = "copy"
Out "[" & cd.dropEffect & "]|[" & cd.effectAllowed & "]"

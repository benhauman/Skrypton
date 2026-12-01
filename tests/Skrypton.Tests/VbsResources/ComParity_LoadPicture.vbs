' Parity script: the expected output (ComParity_LoadPicture.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' LoadPicture: the StdPicture (Picture, default property Handle, HIMETRIC sizes) and its errors - VBScript in a Nutshell (O'Reilly), LoadPicture Function: https://www.oreilly.com/library/view/vbscript-in-a/1565927206/re128.html
Function Bytes(list)
  Dim s, b
  For Each b In Split(list, ",")
    s = s & Chr(CInt(b))
  Next
  Bytes = s
End Function
Dim fso : Set fso = CreateObject("Scripting.FileSystemObject")
Dim folder : folder = fso.GetSpecialFolder(2) & "\"
Dim bmp : bmp = folder & "skrypton_loadpicture_" & fso.GetTempName() & ".bmp"
Dim bad : bad = folder & "skrypton_loadpicture_" & fso.GetTempName() & ".bmp"
' a bitmap of 2 x 1 pixels, 24 bits (62 bytes - all bytes < 128, the same in every code page)
Dim f : Set f = fso.CreateTextFile(bmp, True)
f.Write Bytes("66,77,62,0,0,0,0,0,0,0,54,0,0,0,40,0,0,0,2,0,0,0,1,0,0,0,1,0,24,0,0,0,0,0,8,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,127,0,127,0,0,0")
f.Close
Set f = fso.CreateTextFile(bad, True)
f.Write "this is not a picture"
f.Close

Dim p : Set p = LoadPicture(bmp)
Out "TypeName=" & TypeName(p) & " VarType=" & VarType(p)
Out "Type=" & p.Type & " Width=" & p.Width & " Height=" & p.Height
Out "Handle<>0=" & (p.Handle <> 0) & " hPal=" & p.hPal & " default=Handle " & (p = p.Handle)
Dim h : h = LoadPicture(bmp)
Out "Let: TypeName=" & TypeName(h)

On Error Resume Next
p.Width = 5
Out "read-only Width: " & Err.Number & " " & Err.Description : Err.Clear
Set p = LoadPicture("")
Out "empty name: " & Err.Number & " " & Err.Description : Err.Clear
Set p = LoadPicture(folder & "skrypton_loadpicture_missing.bmp")
Out "missing file: " & Err.Number & " " & Err.Description : Err.Clear
Set p = LoadPicture(bad)
Out "not a picture: " & Err.Number & " " & Err.Description : Err.Clear
Set p = LoadPicture(Null)
Out "Null: " & Err.Number & " " & Err.Description : Err.Clear
On Error GoTo 0

fso.DeleteFile bmp
fso.DeleteFile bad

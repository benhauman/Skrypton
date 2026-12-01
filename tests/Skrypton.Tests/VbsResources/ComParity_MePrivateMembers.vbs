' Parity script: the expected output (ComParity_MePrivateMembers.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' Me.Member and other.Member do not reach Private members (error 438) (issue #244)
Class K
  Private p
  Public q
  Private Sub Class_Initialize
    p = 1 : q = 2
  End Sub
  Private Function PF() : PF = "pf" : End Function
  Public Function F() : F = "f" : End Function
  Public Property Get Prop : Prop = "prop" : End Property
  Public Sub Run()
    On Error Resume Next
    Out Me.F() & " " & Me.Prop & " " & Me.q & " " & F() & " " & PF()
    Out "1 " & Err.Number : Err.Clear
    Out Me.p
    Out "2 " & Err.Number : Err.Clear
    Out Me.PF
    Out "3 " & Err.Number : Err.Clear
    Me.q = 5
    Out "4 " & Err.Number & " " & q : Err.Clear
    Dim other : Set other = New K
    Out other.PF()
    Out "5 " & Err.Number : Err.Clear
    Out TypeName(Me)
  End Sub
End Class
Dim kk : Set kk = New K
kk.Run

' Parity script: the expected output (ComParity_ExecuteCreatesGlobalInProcedure.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' A name that the code of Execute in a procedure creates is a global variable that another procedure sees - also when no statement of the script uses it; a member (o.Prop), a Dim and a procedure call keep their meaning (issue #256)
Class C : Public Prop : End Class
Sub Hello(n) : Out "Hello " & n : End Sub
Sub Q
  Dim o : Set o = New C
  Dim loc
  Execute "ng = 3 : o.Prop = 7 : loc = 1 : Hello ng"
  Out "Q o.Prop=" & o.Prop & " loc=" & loc
End Sub
Sub R : Out "R ng=[" & ng & "] loc=[" & loc & "]" : End Sub
R
Q
R

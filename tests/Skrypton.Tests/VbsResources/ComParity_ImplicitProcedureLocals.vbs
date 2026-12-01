' Parity script: the expected output (ComParity_ImplicitProcedureLocals.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' An undeclared name in a procedure: the global variable if it exists when the procedure is called, otherwise a local variable of the call (UC1b-UC16) (issue #226)
' UC1b: a name only a procedure has used is a local variable of the call
Sub S1 : a = 5 : Out "UC1b inside [" & a & "]" : End Sub
S1 : Out "UC1b outside [" & a & "] " & TypeName(a)
' UC2: a global variable that exists is used by the procedure
b = 1
Sub S2 : b = 5 : End Sub
S2 : Out "UC2 [" & b & "]"
' UC3: local in the 1st call, the global in the 2nd (after the script used it)
Sub S3 : c = 5 : End Sub
S3 : c = 7 : S3 : Out "UC3 [" & c & "]"
' UC4: read before and after the global exists
Sub S4 : Out "UC4 [" & d & "]" : End Sub
S4 : d = 9 : S4
' UC5: a new local variable for each call
Function F5 : e = e + 1 : F5 = e : End Function
Out "UC5 " & F5() & F5()
' UC6: each procedure has its own local variables
Sub S6 : g = 1 : S6b : End Sub
Sub S6b : Out "UC6 [" & g & "]" : End Sub
S6
' UC7: a method of a class
Class K
  Sub M : h = 3 : End Sub
End Class
Dim kk : Set kk = New K : kk.M : Out "UC7 [" & h & "]"
' UC8: a statement of the script that did not run does not create the global variable
If False Then i = 1
Sub S8 : i = 8 : End Sub
S8 : Out "UC8 [" & i & "]"
' UC9: ReDim in a procedure
Sub S9 : ReDim j(2) : End Sub
S9 : Out "UC9 " & IsEmpty(j)
' UC10: the example of the issue
Sub S10 : tmp = 5 : End Sub
S10 : Out "UC10 [" & tmp & "]"
' UC11: the example of the issue
Sub Count : cnt = cnt + 1 : Out "UC11 " & cnt : End Sub
Count : Count
' UC12: the same procedure, local in the 1st call, the global in the 2nd
Sub S12 : m = 5 : End Sub
S12 : Out "UC12 1st [" & m & "]" : S12 : Out "UC12 2nd [" & m & "]"
' UC15: an error in the procedure ends its call (the local variables are gone)
Sub S15 : n = 5 : Err.Raise 1000 : End Sub
On Error Resume Next
S15 : Out "UC15 " & Err.Number & " [" & n & "]" : Err.Clear
On Error GoTo 0
' UC16: recursion - each call has its own local variable
Function R16(level) : p = level : If level < 3 Then R16 = R16(level + 1) & p Else R16 = p
End Function
Out "UC16 " & R16(1) & " [" & p & "]"

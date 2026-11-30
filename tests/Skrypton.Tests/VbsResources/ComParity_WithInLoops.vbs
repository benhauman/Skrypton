' Parity script: the expected output (ComParity_WithInLoops.expected.txt) was captured with Windows cscript.exe.
' The test runs this script through Skrypton (Out writes a line) and compares the output line by line.
' With block members inside loops and Select Case, members as arguments of calls without brackets (issue #249)
Class Bag
    Public Items, Count
    Sub Add(v) : Items = Items & v & ";" : Count = Count + 1 : End Sub
End Class
Dim b, i, x : Set b = New Bag
With b
    For i = 1 To 3 : .Add i : Next
    For Each x In Array("a", "b") : .Add x : Next
    i = 0
    Do While .Count < 7 : .Add "d" : i = i + 1 : Loop
    Do : .Add "u" : Loop Until .Count >= 8
    While .Count < 9 : .Add "w" : Wend
    Select Case .Count
        Case 9 : .Add "nine"
    End Select
    If .Count > 5 Then
        For i = 1 To 1
            If True Then .Add "deep"
        Next
    End If
    Out .Items & " " & .Count
End With
Dim lines : Set lines = New Bag
With lines
    For i = 1 To 2 : .Add "line " & i : Next
    Out .Items
End With
Sub InSub(o)
    Dim k
    With o
        For k = 1 To 2 : .Add "s" & k : Next
        Out .Count
    End With
End Sub
InSub b
Dim c : Set c = New Bag
With c
    .Add .Count
    Call .Add(.Count)
    x = .Count + .Count
    .Add x
    .Add "v" & .Count
    Out .Items
End With

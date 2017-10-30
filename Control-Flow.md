# Decision Structures
Visual Basic lets you test conditions and perform different operations depending on the results of that test. 
<p align="center">
  <img src="https://docs.microsoft.com/en-us/dotnet/visual-basic/programming-guide/language-features/control-flow/media/ifthenelse.gif" height="250" align="center">
</p>


## `If ... Then ... Else ... EndIf`

### Basic Usage:

```vb
Dim age as Integer = 18
If age < 18 Then
    Console.WriteLine("Person is underage")
ElseIf age > 18 Then
    Console.WriteLine("Person is overage")
Else
    Console.WriteLine("Person is overage and eighteen")
End If
```

### Nesting

```vb
Dim age as Integer = 18
If age <= 0 Then
    Console.WriteLine("Person is not born yet")
Else 'if age is greater than 0
    If age < 18 Then
        Console.WriteLine("Person is underage")
    Else
        Console.WriteLine("Person is overage")
    End If
End If
```

### Chaining

```vb
Dim age as Integer = 18
If age >= 0 AND age < 18 Then
    Console.WriteLine("Person is underage")
ElseIf age < 18 AND age < 100 Then
    Console.WriteLine("Person is overage and maybe alive")
Else
    Console.WriteLine("Person is unborn or long dead!")
End If
```

## `Select Case`
Runs one of several groups of statements, depending on the value of an expression.

```vb
Dim number As Integer = 8
Select Case number
    Case 1 To 5
        Debug.WriteLine("Between 1 and 5, inclusive")
        ' The following is the only Case clause that evaluates to True.
    Case 6, 7, 8
        Debug.WriteLine("Between 6 and 8, inclusive")
    Case 9 To 10
        Debug.WriteLine("Equal to 9 or 10")
    Case Else
        Debug.WriteLine("Not between 1 and 10, inclusive")
End Select
```

# Loop Structures

Visual Basic loop structures allow you to run one or more lines of code repetitively. 

<p align="center">
  <img src="https://docs.microsoft.com/en-us/dotnet/visual-basic/programming-guide/language-features/control-flow/media/dountilloop.gif" width="400" align="center">
</p>

## `For`

```vb
For index As Integer = 1 To 5
    Debug.Write(index.ToString & " ")
Next
Debug.WriteLine("")
' Output: 1 2 3 4 5
```

Or, with a custom step:

```vb
For number As Double = 2 To 0 Step -0.25
    Debug.Write(number.ToString & " ")
Next
Debug.WriteLine("")
' Output: 2 1.75 1.5 1.25 1 0.75 0.5 0.25 0 
```
## `For Each`

```vb
' Create a list of strings by using a
' collection initializer.
Dim lst As New List(Of String) _ 'the _ is used to break the line
    From {"abc", "def", "ghi"}

' Iterate through the list.
For Each item As String In lst
    Debug.Write(item & " ")
Next
Debug.WriteLine("")
'Output: abc def ghi
```

## `Do`

```vb
Dim index As Integer = 0
Do
    Debug.Write(index.ToString & " ")
    index += 1
Loop Until index > 10

Debug.WriteLine("")
' Output: 0 1 2 3 4 5 6 7 8 9 10
```

## `While`

```vb
Dim index As Integer = 0
While index <= 10
    Debug.Write(index.ToString & " ")
    index += 1
End While

Debug.WriteLine("")
' Output: 0 1 2 3 4 5 6 7 8 9 10 
```

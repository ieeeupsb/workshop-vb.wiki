# I/O

## MsgBox

```vb
' The following example requires that Option Infer be set to On.

' Define the message you want to see inside the message box.
Dim msg = "Do you want to continue?"

' Display a simple message box.
MsgBox(msg)

' Define a title for the message box.
Dim title = "MsgBox Demonstration"

' Add the title to the display.
MsgBox(msg, , title)

' Now define a style for the message box. In this example, the
' message box will have Yes and No buttons, the default will be
' the No button, and a Critical Message icon will be present.
Dim style = MsgBoxStyle.YesNo Or MsgBoxStyle.DefaultButton2 Or
            MsgBoxStyle.Critical

' Display the message box and save the response, Yes or No.
Dim response = MsgBox(msg, style, title)

' Take some action based on the response.
If response = MsgBoxResult.Yes Then
    MsgBox("YES, continue!!", , title)
Else
    MsgBox("NO, stop!!", , title)
End If
```

## InputBox
```vb
Dim message, title, defaultValue As String
Dim myValue As Object
' Set prompt.
message = "Enter a value between 1 and 3"
' Set title.
title = "InputBox Demo"
defaultValue = "1"   ' Set default value.

' Display message, title, and default value.
myValue = InputBox(message, title, defaultValue)
' If user has clicked Cancel, set myValue to defaultValue
If myValue Is "" Then myValue = defaultValue

' Display dialog box at position 100, 100.
myValue = InputBox(message, title, defaultValue, 100, 100)
' If user has clicked Cancel, set myValue to defaultValue
If myValue Is "" Then myValue = defaultValue
```

## Files

### Basic File handling:
```vb
FileOpen(1, "myFile.txt", OpenMode.Input)
' Close before reopening in another mode.
FileClose(1)
```

### Writing to a file:
```vb
FileOpen(1, "myFile.txt", OpenMode.Output)
    Write(1, "New contents of file")
FileClose(1)

' Or simply: (False means not appending but overiding)
My.Computer.FileSystem.WriteAllText("file.txt", "content", False)
```

### Reading from a file:
```vb
' Read entire contents of file1.txt into a String.
Dim contents = System.IO.File.ReadAllText("file1.txt")

' Read entire contents of file1.txt into an array.
Dim file1 As String() = System.IO.File.ReadAllLines("file1.txt")

Dim Words As New List(Of List Of (String))
For Each line In file1
    ' Break apart the string by spaces and take the second index (word).
    secondWords.Add(line.Split(" "))
Next
```

## Console

Writing to the console:

```vb
Dim A As Integer = 100
Dim B As Double = 0.123456789
Dim Message As String = "Hello, VB World!"

Console.WriteLine(A)
Console.WriteLine("The value of A is " & A)
Console.WriteLine(B)
Console.WriteLine(B & " plus " & A & " = " & B + A)
Console.WriteLine(Message)
```

Reading from the console:

```vb
Dim input = Console.ReadLine()
Dim tokens As String() = input.Split(" ")
```
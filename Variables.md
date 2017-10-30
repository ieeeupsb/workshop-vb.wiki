# Variables
Variables are the core of every programming language. VB variables are declared using `Dim`, like so:
```vb
Dim variableName As variableType
```
Variables cannot be re-declared, so don't `Dim` the same variable twice. 

You can declare more than one variable of the same type simultaneously:
```vb.net
Dim var1, var2 = 20, var3 As Integer
```


## Variable types [docs](https://docs.microsoft.com/en-us/dotnet/visual-basic/language-reference/data-types/data-type-summary)
Here are some of the most common VB variables:
 * **Boolean** - `True` or `False`;
 * **Char** - a single character;
 * **Integer** - a number with no decimal part;
 * **Long** - a larger version of `Integer`;
 * **Double** - a number with decimal part;
 * **Decimal** - a larger version of `Double` (The `Decimal` data type is the *slowest* of all the numeric types.);
 * **String** - a variable for letters, words, sentences, texts, ...
 * **Date** - a date object that helps developers deal with time;
```vb
'Variable Declaration examples:

'Boolean
Dim workshopStarted As Boolean
workshopStarted = True
'The same as:
Dim workshopStarted As Boolean = True


'Char
'Notice the C after at the end -> tells vb this is not a string, but a character
Dim theLetterA As Char = "A"C


'Integer
Dim year As Integer 'Default is 0
year = 2020


'Long
Dim numberOfCells as Long
number=fCells = 4294967296
'You can use underscores for more readability
numberOfCells = 4_294_967_296

'Double
Dim pi As Double = 3.14159265
pi = 3.0
pi = 3R 'the same as 3.0

'Decimal
Dim bigDec1 As Decimal = 9223372036854775807   ' No overflow.  
Dim bigDec2 As Decimal = 9223372036854775808   ' Overflow.  
Dim bigDec3 As Decimal = 9223372036854775808D  ' No overflow.  

'String
Dim myName As String = "John Doe"
myName = myName & "da Silva" 'John Doe da Silva


'Date
Dim now As Date 'could also be DateTime
now = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss")

'create date only with day, month and year
Dim today As Date
today = DateTime.Now.ToString("yyyy/MM/dd")
MsgBox("Today: " + today)

Dim tomorrow As Date = today.AddDays(1)
MsgBox("Tomorrow: " + tomorrow)

```
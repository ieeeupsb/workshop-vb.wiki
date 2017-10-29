# Variables
Variables are the core of every programming language. VB variables are declared using `Dim`, like so:
```vb
Dim variableName As variableType
```
Variables cannot be redeclared, so don't `Dim` the same variable twice
## Variable types [docs](https://docs.microsoft.com/en-us/dotnet/visual-basic/language-reference/data-types/data-type-summary)
Here are some of the most common VB variables:
 * **Boolean** - `True` or `False`;
 * **Char** - a single character;
 * **Integer** - a number with no decimal part;
 * **Long** - a larger version of `Integer`;
 * **Double** - a number with decimal part;
 * **Decimal** - a larger version of `Double`;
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
# Form Web - Phase 4

Build something like this:

<p align="center"><img src="https://github.com/ieeeupsb/workshop-vb/raw/master/images/form_web.png" ></p>

# Requirements:
 1. When the user presses the button the program should fetch the name and the photo of the feup teacher with that id;
 2. If the id starts with `up` or `UP` the id should be cleaned before used;
 3. If the user clicks the button and the `TextBox` is empty then an error should be displayed;
 4. You can use the functions below to make your life easier:
```vb
'Call getRequest to get the html from a url
Function getRequest(ByVal url As String) As String
    Dim webClient As New System.Net.WebClient
    Return webClient.DownloadString(url)
End Function

'Call this function with the html from a page and it will try to find the teacher name
Function getNameFromSigarra(ByRef html As String) As String
    'rudimentary way of doing this
    Dim index As Integer = html.IndexOf("<td class=""formulario-legenda"">Name:</td>")
    If index = -1 Then
        Return "Not Found"
    End If
    Dim nameIsHere As String = Mid(html, index, 200)
    Dim nameRegex As String = "<b>(.*)</b>"
    Dim tempName As String = regexFirstMatch(nameIsHere, nameRegex)
    Return tempName.Replace("<b>", "").Replace("</b>", "")
End Function

'You don't need to call this function directly
Function regexFirstMatch(ByRef text As String, ByVal rg As String) As String
    Dim mc As MatchCollection = Regex.Matches(text, rg)
    If mc.Count Then
        Return mc(0).ToString()
    End If
    Return "Not Found"
End Function
```

When you need to display an image in a `PictureBox` from an url, you can call this function:
```vb
Function displayImage(ByRef pc As PictureBox, ByVal url As String)
    Using wc As New System.Net.WebClient()
        Try
            pc.Image = Image.FromStream(wc.OpenRead(url))
        Catch ex As Exception
            MsgBox("Unable to download picture")
        End Try
    End Using
    Return Nothing
End Function
```
The useful urls, for the id **12345** are:
```vb
"https://sigarra.up.pt/feup/en/func_geral.formview?p_codigo=12345" ' homepage
"https://sigarra.up.pt/feup/en/FOTOGRAFIAS_SERVICE.foto?pct_cod=12345" ' picture
```
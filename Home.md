# Welcome to the IEEE UP SB Visual Basic Workshop Wiki

<p align="center">
   <img src="http://www.i18nwithvb.com/wp-content/uploads/2016/02/vs_logo.jpg" alt="Visual Basic logo" width="auto" height="100px"/>
   <img src="http://up.ieee-pt.org/assets/images/ieee.png" alt="IEEE UP SB logo" width="auto" height="110px"/>
</p>

Start by downloading [the repository](https://github.com/ieeeupsb/workshop-vb/archive/master.zip) or ,if you **just** want the presentation, download it [here](#).

### The [History](https://en.wikipedia.org/wiki/Visual_Basic) of Visual Basic

# Playgrounds
This is where you'll find **examples** to learn faster and to solve the exercises, they are a reference for the Visual Basic language. The available playgrounds are:

1. [Variables](https://github.com/ieeeupsb/workshop-vb/wiki/Variables) - declare and use basic types
1. [Control Flow](https://github.com/ieeeupsb/workshop-vb/wiki/Control-Flow) - `If`, `For`, `While`, ...
1. [Functions](https://github.com/ieeeupsb/workshop-vb/wiki/Functions) - declare, `ByRef`, `ByVal`, Math, String, ...
1. [I/O](https://github.com/ieeeupsb/workshop-vb/wiki/I-O) - Console, MsgBox, InputBox, ...
1. [Forms](https://github.com/ieeeupsb/workshop-vb/wiki/Forms) - VB interface for UI
1. [Classes](https://github.com/ieeeupsb/workshop-vb/wiki/Classes) - Object Oriented Perspective, Inheritance, ...

# Project
See [this section](https://github.com/ieeeupsb/workshop-vb/wiki/project) to find the exercise that will put your VB skills to the test!

We advise you to use your computer with **Visual Studio**, if you are accustomed to [VBA](https://www.tutorialspoint.com/vba/vba_overview.htm) on excel you can use it too, but [online testing](https://www.tutorialspoint.com/compile_vb.net_online.php) is also an option!

# Useful links
 * [Download Visual Studio](https://www.visualstudio.com/)
 * [Visual Basic Documentation](https://docs.microsoft.com/en-us/dotnet/visual-basic/language-reference/)
 * [Visual Studio Documentation](https://docs.microsoft.com/en-us/visualstudio/ide/visual-studio-ide)
### University of Porto Downloads
To Download Visual Studio with the University of Porto license, go to [this page](https://sigarra.up.pt/up/en/web_base.gera_pagina?p_pagina=p%C3%A1gina%20est%C3%A1tica%20gen%C3%A9rica%201785) and, after you are **authenticated**, click on the right side link that says [MSDNAA Software Centre](https://sigarra.up.pt/up/en/msdnup.elms_iuv).

This will take you to **Microsoft Imagine X** website. From there choose the Microsoft Products that you want (Visual Studio Community 2017 **OR** Visual Studio Enterprise 2017).

Add to cart -> Download -> Install -> Insert Verification Key -> Use Visual Studio 2017!

---

# VBA - Visual Basic for Aplications
The same pattern that we are using in this workshop can be used in Microsoft Excel (and other products that support VBA).

In Excel, press `F11` to access the developer tools. The file should be saved as a _Macros Enabled Document_.

A useful starting command is: 
```vb
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    'cell in Line 1, Column 2 is clicked
    If Not Intersect(Cells(1, 2), Target) Is Nothing Then 
	MsgBox("Hello World!")
    End If
End Sub
```

### Check the childish implementation of a [Maze](https://github.com/ieeeupsb/workshop-vb/blob/master/maze_2014_msramalho.xlsm) in VBA!

# More Hardcore Exercises
Check out [this  exams :file_folder:](https://github.com/ieeeupsb/workshop-vb/tree/master/exams)

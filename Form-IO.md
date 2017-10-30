# Form IO - Phase 3

Build something like this:

<p align="center"><img src="https://github.com/ieeeupsb/workshop-vb/raw/master/images/form_io.png" ></p>

# Requirements:
 1. The Back `Button` should take the user back to the `Form_Home` Form;
 2. The "Choose File" `Button` should open an [OpenFileDialog](https://stackoverflow.com/questions/27854443/how-to-use-openfiledialog) to select the file;
 3. The `TextBox` starts with `Enable` set to `False` and becomes `True` when a file is chosen;
 4. When a file is selected, it's contents are read into the `TextBox` and it is enabled;
 5. The `Label` next to the button should display `File: <pathToFile>`;
 6. Everytime the `TextBox`'s text changes you should write the contents of the textbox into the file. 
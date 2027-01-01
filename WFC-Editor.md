# WFC Editor

WFC Editor is a standalone Windows application written as a Visual Basic 6
project and compiled by WFC. It uses [WFC
UI](https://github.com/Thewafflication/wfc-ui), [WFC
Lint](https://github.com/Thewafflication/wfc-lint) and [WFC
Git](https://github.com/Thewafflication/wfc-git), which have to be beside this
repository, as all are in WFC's `tools` folder. Build and start it there:

```powershell
wfc build tools/wfc-editor/wfceditor.vbp -o out/wfceditor.exe --gui
.\out\wfceditor.exe
```

![WFC Editor with a form in Design view](images/wfc-editor-design.png)

You can pass the full path of a `.vbp`, `.frm`, or `.bas` file when
launching. The Windows
install opens the Visual Basic file types this way, with an icon for each; a
type that another program already has stays with it and lists the editor
under **Open with**.

During development, run the project directly with `wfc tools/wfc-editor/wfceditor.vbp`.

Choose **File → Open…** or press Ctrl+O to open an existing `.vbp`. **Project
files** shows it as a tree, as VB6's Project Explorer does: forms, modules,
class modules and the other kinds in folders of their own. Double-click a file,
or press Enter on it, to open it. A right click offers **View Code**, **View
Object**, **Add File…** and **Remove File…**. You can also open a form or
module on its own.

Each file opens in a tab, and a `*` marks one with unsaved changes. Drag a tab
beside the source to see two files at once, or out of the window to float it.
Close a tab with its close box, the middle mouse button, or Ctrl+F4; Ctrl+F6
goes to the next file, and the **Window** menu lists them all. **Run**,
**Build** and **Debug** save every open file first.

**File → New Project…** writes a project and its startup form beside it, then
opens the form in Design view. Choose a location where both names are unused.
**File → New Form…** writes a new form and adds it to the open project.
**Window → New Window** opens a second editor on the current project. The
first window keeps its unsaved edits. The project name appears in the title.

Use **File → Save** or Ctrl+S to save the active file, and **Save All**
(Ctrl+Shift+S) to save every open one. The status bar
shows the latest editor message and whether you are in Design or Source view.

For a form, **View → Design** shows the layout and **View → Source** its code;
the toolbar has buttons for both. Select an object on the canvas or in the list
over the properties, and drag it to move it. **Edit → Delete Control**, or Del,
removes it. **Edit → Undo Layout** takes back the last change, and the ones
before it. **Save** writes the changed form.

The full path of a file is the tooltip of its tab; that of the project, the
tooltip of **Project files**.

The form appears in the window it has when it runs: title bar, icon, buttons,
border and menu bar, as its properties set them and as Windows draws them.
Click the frame to select the form. Drag its right edge, bottom edge or corner
to size it. Click a menu to open it; choosing an item goes to its `Click`
procedure in the source, and writes an empty one when there is none. An MDI
child shows its menus on itself here; when the program runs they are on the MDI
form.

The editor patches the form header and preserves event code, resource
references and properties it does not know. The designer uses Windows controls
for buttons, text boxes, lists, scrollbars, and selected common controls. It
draws shapes and lines and loads supported pictures, text, and list data from
the companion `.frx`. Nonvisual components appear below the form. Controls it
cannot draw show their name and class without loading the component. Preview
content added by application code only appears at run time.

The source shows keywords, comments, strings and numbers in colors. **View →
Syntax Colors** turns them off. The line where a program stands has a yellow
background.

## Properties

The **Properties** panel lists every property of the selected form or control,
with its value. Names and values in bold differ from the default. A change
applies at once, and **Undo Layout** takes it back.

- A property with fixed values, such as `BorderStyle` or `Enabled`, has a list
  to choose from. A double click on the row takes the next value.
- **...** opens a dialog: fonts, colors, pictures and icons, the items of a
  list, or a text of several lines.
- Del on a row gives it back its default.
- Type the first letters of a name to go to its row, and press Enter to edit
  the value. Esc gives back the value the row had.

The properties of a control from an added library come from the library itself,
if it is on the PC; otherwise the list has what the form file says. Renaming a
control does not change the code that uses it. The property pages that some
libraries have are not shown.

## Toolbox

The **Toolbox** panel, beside the files in Design view, has a button for each
control, by library: Visual Basic's own, those of the libraries the project
uses, and the project's UserControls. Click a button and draw the control on
the form, or click the form for one of the usual size; one drawn in a frame or
picture box belongs to it. Hold Ctrl to draw several. A double click on the
button puts one in the middle. Esc goes back to the pointer.

**+** at the end opens [Components](#components-and-references), which adds a
library, such as WFC's own `gauge32.ocx`.

## Problems

[WFC Lint](https://github.com/Thewafflication/wfc-lint) looks at the files of
the project when it opens, and at the file you type in when you pause. What it
finds has a wavy line in the source and a row in the **Problems** panel, behind
the console. Double-click a row to go to the place. A `.vb6lint` file in the
folder of the project, or in one around it, turns rules off or changes how
serious they are. **Tools → Check Code** turns the linter off and on.

![The Problems panel](images/wfc-editor-problems.png)

## Project properties

**Project → Properties…** changes the project file: its type, startup object,
name, resource file, program name, version and version information. **All
Lines** lists every line of the file and sets those the other pages do not
have. Lines the dialog does not change stay as they are.

![Project Properties](images/wfc-editor-project.png)

## Components and references

**Project → Components…** (Ctrl+T) lists the control libraries (`.ocx`) that
are registered on the PC, and **Browse…** takes one from a file. **Add** writes
it to the project, and the toolbox of the designer then has its controls. The
column **WFC runs it** says which ones work in a program that WFC compiles:
MSCOMCTL, MSCOMCT2, COMDLG32 and MSWINSCK, which WFC brings itself, so they need
no `.ocx` file. The others, WFC's `gauge32.ocx` too, can be designed with, but
only VB6 runs them. A library whose controls a form uses cannot be removed.

**Project → References…** does the same for type libraries.

![Components](images/wfc-editor-components.png)

## Binary data

Pictures, icons and lists of a form are in a binary file beside it: `.frx`,
`.ctx`, `.pgx` or `.dox`. Right-click the form and choose **Binary Data…** to
see them by property, or open the file itself. The dialog shows pictures, texts
and lists, and other data in hexadecimal. **Save As…** writes an entry to a
file, **Replace…** takes a new one from a file, and **Apply Text** writes the
text you changed. To fill another property, write its name, such as
`Picture1.Picture`, and choose **Add File…**.

A resource file (`.res`) opens the same way. Its bitmaps and icons come out as
`.bmp` and `.ico` files, and a string table as lines `number=text`. To add one,
write a type and a name, such as `BITMAP 101` or `ICON logo`. Each change is
written at once.

![Binary Data](images/wfc-editor-binary.png)

## Source control

With Git for Windows on the PC, **View → Source Control** opens a panel for the
repository the project is in. It lists the changed files. **Stage** takes the
selected one into the next commit, **Unstage** leaves it out, and **Changes**
shows its differences. Write a message and choose **Commit**; with nothing
staged, it asks whether to commit every change. The list at the top goes to
another branch. **…** has the rest: fetch, pull, push, a new branch, the
history, discarding changes, and creating a repository for a project that has
none. The editor uses your Git settings and sign-in. **Tools → Use Git** takes
the panel away for those who do not want it.

![Source Control](images/wfc-editor-git.png)

## Toolbar and panels

The toolbar works as in Word 2003. Its buttons light up under the pointer and
their tooltips name the keys. Drag the dotted grip along an edge of the window,
to another edge, or away from the edges to float it; hold Ctrl to keep it from
docking. Double-click the grip to float it. When the window is too narrow, the
chevron at its end lists the buttons that do not fit, and **Add or Remove
Buttons** there chooses which buttons the toolbar has. The icons come from
Windows.

Drag the gap between two panels to size them; a line shows the new place until
you let go. Drag a panel's header to move the panel: to a side of the window,
beside another panel, or onto a panel's middle or header to share its place as a
tab. A see-through sheet shows where it will land, and Esc cancels. Let go in
the middle of the source, or outside the window, and the panel floats; so it
does anywhere while you hold Ctrl.
Double-click the header to switch between floating and docked.

A panel's close box hides it. The **View** menu, or a right click on the menu
bar or a header, brings it back. **View → Collapse Side**, or a double click on
the gap beside the source, puts a whole side away and back. **View → Reset
Layout** restores the first arrangement. The editor remembers the arrangement
and its other choices in `%APPDATA%\WFC\wfceditor.ini`. The docking is part of
the [WFC UI library](https://github.com/Thewafflication/wfc-ui), for use in
other projects.

![Two files side by side](images/wfc-editor-docking.png)

## Run, build and debug

The console records editor activity and streams standard output and errors from
builds.

**Run**, **Build…**, **Debug**, and **End** work as the VB6 IDE's Start, Make,
and End do. They use the `wfc.exe` beside the editor; **Tools → Options…**
chooses another one, and the editor remembers it. While a program runs, the title shows
`[run]`, Run, Build, and Debug are unavailable, and its output and run-time
errors appear in the console. **End** stops it. When it ends, the title shows
the project again and the console reports the exit code.

**Build…** writes the program beside the project, named by the project's
`ExeName32`, or after the project when there is none. The console shows the
compiler's output. When WFC cannot compile the project to machine code, the
program it builds runs in the interpreter. The warning names the file and
line that stopped the compiler.

The **Debug** menu has the commands and keys of the VB6 IDE. **Start** (F5)
runs the project under WFC's debugger inside the editor. At a breakpoint or a
run-time error, the title shows `[break]`, and the file it stopped in comes to
the front with the line selected.
**Continue** (F5), **Step Into** (F8), **Step Over** (Shift+F8), **Step Out**
(Ctrl+Shift+F8), and **Run To Cursor** (Ctrl+F8) move on, and **End** stops
the program. **Show Next Statement** goes back to the line where the program
stands. The source is read-only until the program ends.

**Debug → On Another Machine…** makes **Start** run the program on another
machine, whatever its processor. That machine runs `wfc debug --listen 4711`
(WFC 0.9.22 or later), which accepts connections from itself only: reach it
through an SSH tunnel (`ssh -N -L 4711:127.0.0.1:4711 user@machine`) and leave
the address at `127.0.0.1:4711`. A server on any other address asks for a
token, and the connection to it is not encrypted. The project's files are sent
each time; name the files and folders the program reads besides. Its windows
open on the other machine. Breakpoints, stepping, watches, the command line,
and **End** work as with a program on this one. **Run** and **Build** stay
here.

Double-click a line number to set a breakpoint on that line, or to clear it.
A red dot marks it, and a yellow arrow marks the line where the program
stands. **Toggle Breakpoint** (F9) does the same for the line of the caret,
and **Clear All Breakpoints** (Ctrl+Shift+F9) clears them all. Breakpoints
move with their lines while you edit. **View → Line Numbers** hides or shows
the numbers; breakpoints stay set either way.

**Debug → Add Watch…** opens the **Watches** pane with the name at the caret.
Type any expression and choose **Add**. The pane shows each value and type
when the program stops. An expression that has no value shows why in angle
brackets, such as `<Division by zero>`. **Edit Watch…** (Ctrl+W) changes the
selected one, and **Quick Watch** (Shift+F9) prints the value of the selected
text or the name at the caret in the console. **View → Watches** hides or
shows the pane.

The console's **Output** tab shows what the editor and the debugger print.
**View → New Shell Tab**, or **+** beside the tabs, opens a Command Prompt,
Windows PowerShell, PowerShell 7, Git Bash, WSL, MSYS2, or Cygwin in a tab of
its own, in the folder of the project. Only the installed ones are listed. The
tabs need Windows 10 version 1809 or later and are left out on an older
Windows. Drag to select text and right-click to copy it; right-click without a
selection, or press Ctrl+V, to paste. Shift+Page Up scrolls back. **View →
Close Shell Tab**, **x**, or `exit` closes a tab. Closing a tab or the editor
ends the shell and every program it started.

![WFC Editor in break mode](images/wfc-editor-debug.png)

Type debugger commands such as `print total`, `info locals`, or
`backtrace` in the line below the console and press Enter.

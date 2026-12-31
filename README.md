# WFC Editor

A Windows editor for Visual Basic 6 projects, written in Visual Basic 6 and
compiled by [WFC](https://github.com/Thewafflication/wfc). It shows a project
as a tree, opens its files in tabs that dock and float, designs forms with a
toolbox and a list of all properties, and runs, builds and debugs the project.
It colors the source and checks it as you type, edits project files, `.frx` and
`.res` files in dialogs, adds control libraries, and has a panel for Git.

![WFC Editor](images/wfc-editor-design.png)

![Source in colors, with the Problems panel](images/wfc-editor-problems.png)

- [WFC-Editor.md](WFC-Editor.md) is the guide.
- [vb6proj.md](vb6proj.md) describes `vb6proj` and `vb6projw`, the tools in
  this repository that look inside the files of a project, the binary ones too,
  and edit them.

The Windows packages of WFC contain all three programs.

## Build

The repository is WFC's submodule `tools/wfc-editor`, and needs
[WFC UI](https://github.com/Thewafflication/wfc-ui), [WFC
Lint](https://github.com/Thewafflication/wfc-lint) and [WFC
Git](https://github.com/Thewafflication/wfc-git) beside it. From a clone of
WFC:

```powershell
git submodule update --init tools/wfc-ui tools/wfc-lint tools/wfc-git tools/wfc-editor
wfc build tools/wfc-editor/wfceditor.vbp -o out/wfceditor.exe --gui
```

| Project | Program |
|---|---|
| `wfceditor.vbp` | WFC Editor |
| `vb6proj.vbp` | `vb6proj`, for the command line |
| `vb6projw.vbp` | `vb6projw`, the same in a window |

## Tests

WFC's build runs the tests in `tests`. From a WFC build folder:

```powershell
ctest -C Debug -L "editor|vb6proj"
```

## License

GPL-3.0, as WFC itself: see [LICENSE](LICENSE).

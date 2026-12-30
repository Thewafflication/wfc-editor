# WFC Editor

A Windows editor for Visual Basic 6 projects, written in Visual Basic 6 and
compiled by [WFC](https://github.com/Thewafflication/wfc). It shows a project
as a tree, opens its files in tabs that dock and float, designs forms, and
runs, builds and debugs the project.

![WFC Editor](images/wfc-editor-design.png)

- [WFC-Editor.md](WFC-Editor.md) is the guide.
- [vb6proj.md](vb6proj.md) describes `vb6proj` and `vb6projw`, the tools in
  this repository that look inside the files of a project, the binary ones too,
  and edit them.

The Windows packages of WFC contain all three programs.

## Build

The repository is WFC's submodule `tools/wfc-editor`, and needs
[WFC UI](https://github.com/Thewafflication/wfc-ui) beside it. From a clone of
WFC with both:

```powershell
git submodule update --init tools/wfc-ui tools/wfc-editor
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

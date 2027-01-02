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

## Install on its own

The Windows packages of WFC have all three programs already. This is for a PC without
WFC, to look at projects and edit them.
Each release is a signed [WPM](https://github.com/Thewafflication/wpm) repository,
with packages for x86, x64 and ARM64:

```powershell
curl.exe -LO https://github.com/Thewafflication/wfc-editor/releases/latest/download/wfc-release.public
wpm trust add wfc-release.public
wpm repo add https://github.com/Thewafflication/wfc-editor/releases/latest/download
wpm update
wpm install wfc-editor
```

The programs are in a folder of their own:

```powershell
& "$env:LOCALAPPDATA\Programs\WFC Editor\wfceditor.exe"
```

It adds no command, Start menu entry or file type, and does not touch the copy
that comes with WFC.

Running, building and debugging a project, and the shells, need
[WFC](https://github.com/Thewafflication/wfc). The editor says so when it finds
none, and uses an installed one by itself.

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

## Release

`scripts/package.psd1` names the versions of WFC UI, WFC Lint and WFC Git.
Raise `VERSION`, write `docs/releases/<version>.md`, and push a tag with the
version. The workflow Release tests, builds, signs and publishes the packages, and
installs them from the public address. Started by hand it publishes nothing.

## License

GPL-3.0, as WFC itself: see [LICENSE](LICENSE).

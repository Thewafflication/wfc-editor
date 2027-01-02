# What the release has; the scripts beside this file read it.
@{
    Name = 'wfc-editor'
    # The folder under %LOCALAPPDATA%\Programs.
    Title = 'WFC Editor'
    About = 'An editor for Visual Basic 6 projects, with a form designer'
    Tags = 'editor,vb6,visual-basic,ide'
    License = 'GPL-3.0-only'
    # Each <name>.vbp, and how wfc builds it.
    Programs = @{
        'wfceditor' = '--gui'
        'vb6proj' = '--console'
        'vb6projw' = '--gui'
    }
    # The repositories that have to be beside this one, and their versions.
    Parts = @{
        'wfc-ui' = '0.1.0'
        'wfc-lint' = '0.1.0'
        'wfc-git' = '0.1.0'
    }
    # What goes with the programs: patterns of `git ls-files`.
    Files = @('README.md', 'WFC-Editor.md', 'vb6proj.md', 'images', 'LICENSE')
}

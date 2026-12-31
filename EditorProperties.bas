Attribute VB_Name = "EditorProperties"
Option Explicit

' What the properties of a form and its controls are: their names, kinds and
' defaults, their values in the form file, and what the file says after a
' change. The controls of Visual Basic have tables here; those of a library
' come from its type library, with the defaults that are known here.

Public Type PropertyInfo
    Name As String
    ' s text, t text of more lines, n number, b Boolean, e one of some values,
    ' c color, f font, p picture, l list, i the numbers of a list, k shortcut,
    ' r only to read
    Kind As String
    Choices As String       ' for e: `0|None;1|Fixed Single`
    Known As Boolean        ' the default is known
    Default As String       ' as in the file, text without its quotes
    Missing As String       ' what a file without the line means
    InFile As Boolean
    Raw As String           ' the value in the file, or the lines of a group
    Group As Boolean
End Type

Public Properties() As PropertyInfo
Public PropertyCount As Long

Private tableKind As String     ' the class whose table was asked for last
Private tableText As String

' ---- Tables: `Name:kind:default`, and for e the name of the values with it.
' A third part is what a file without the line means, when that differs.

Private Function EnumText(ByVal name As String) As String
    Select Case name
    Case "Look": EnumText = "0|Flat;1|3D"
    Case "Border": EnumText = "0|None;1|Fixed Single"
    Case "FormBorder"
        EnumText = "0|None;1|Fixed Single;2|Sizable;3|Fixed Dialog;" & _
            "4|Fixed ToolWindow;5|Sizable ToolWindow"
    Case "Align": EnumText = "0|Left Justify;1|Right Justify;2|Center"
    Case "Side": EnumText = "0|Left Justify;1|Right Justify"
    Case "Dock": EnumText = "0|None;1|Align Top;2|Align Bottom;3|Align Left;4|Align Right"
    Case "Back": EnumText = "0|Transparent;1|Opaque"
    Case "Draw"
        EnumText = "1|Blackness;2|Not Merge Pen;3|Mask Not Pen;4|Not Copy Pen;" & _
            "5|Mask Pen Not;6|Invert;7|Xor Pen;8|Not Mask Pen;9|Mask Pen;10|Not Xor Pen;" & _
            "11|Nop;12|Merge Not Pen;13|Copy Pen;14|Merge Pen Not;15|Merge Pen;16|Whiteness"
    Case "Pen"
        EnumText = "0|Solid;1|Dash;2|Dot;3|Dash-Dot;4|Dash-Dot-Dot;5|Transparent;" & _
            "6|Inside Solid"
    Case "Line"
        EnumText = "0|Transparent;1|Solid;2|Dash;3|Dot;4|Dash-Dot;5|Dash-Dot-Dot;" & _
            "6|Inside Solid"
    Case "Fill"
        EnumText = "0|Solid;1|Transparent;2|Horizontal Line;3|Vertical Line;" & _
            "4|Upward Diagonal;5|Downward Diagonal;6|Cross;7|Diagonal Cross"
    Case "Mouse"
        EnumText = "0|Default;1|Arrow;2|Cross;3|I-Beam;4|Icon;5|Size;6|Size NE SW;" & _
            "7|Size N S;8|Size NW SE;9|Size W E;10|Up Arrow;11|Hourglass;12|No Drop;" & _
            "13|Arrow and Hourglass;14|Arrow and Question;15|Size All;99|Custom"
    Case "Scale"
        EnumText = "0|User;1|Twip;2|Point;3|Pixel;4|Character;5|Inch;6|Millimeter;7|Centimeter"
    Case "Start": EnumText = "0|Manual;1|CenterOwner;2|CenterScreen;3|Windows Default"
    Case "State": EnumText = "0|Normal;1|Minimized;2|Maximized"
    Case "Palette": EnumText = "0|Halftone;1|UseZOrder;2|Custom"
    Case "FormLink": EnumText = "0|None;1|Source"
    Case "Link": EnumText = "0|None;1|Automatic;2|Manual;3|Notify"
    Case "Drop": EnumText = "0|None;1|Manual"
    Case "Drop3": EnumText = "0|None;1|Manual;2|Automatic"
    Case "Drag": EnumText = "0|Manual;1|Automatic"
    Case "Scroll": EnumText = "0|None;1|Horizontal;2|Vertical;3|Both"
    Case "Button": EnumText = "0|Standard;1|Graphical"
    Case "Check": EnumText = "0|Unchecked;1|Checked;2|Grayed"
    Case "Combo": EnumText = "0|Dropdown Combo;1|Simple Combo;2|Dropdown List"
    Case "List": EnumText = "0|Standard;1|Checkbox"
    Case "Multi": EnumText = "0|None;1|Simple;2|Extended"
    Case "Shape"
        EnumText = "0|Rectangle;1|Square;2|Oval;3|Circle;4|Rounded Rectangle;5|Rounded Square"
    Case "Merge": EnumText = "0|None;1|Left;2|Middle;3|Right"
    Case "Way": EnumText = "0|Horizontal;1|Vertical"
    Case "Smooth": EnumText = "0|Standard;1|Smooth"
    Case "Edit": EnumText = "0|Automatic;1|Manual"
    Case "Lines": EnumText = "0|Tree Lines;1|Root Lines"
    Case "Tree"
        EnumText = "0|Text Only;1|Picture & Text;2|Plus/Minus & Text;" & _
            "3|Plus/Minus, Picture & Text;4|Treelines & Text;5|Treelines, Picture & Text;" & _
            "6|Treelines, Plus/Minus & Text;7|Treelines, Plus/Minus, Picture & Text"
    Case "View": EnumText = "0|Icon;1|Small Icon;2|List;3|Report"
    Case "Order": EnumText = "0|Ascending;1|Descending"
    Case "Arrange": EnumText = "0|None;1|Left;2|Top"
    Case "Bar": EnumText = "0|Normal;1|Single Panel Simple Text"
    Case "Tabs": EnumText = "0|Tabs;1|Buttons;2|Flat Buttons"
    Case "TabSide": EnumText = "0|Top;1|Bottom;2|Left;3|Right"
    Case "TabWide": EnumText = "0|Justified;1|Non-Justified;2|Fixed"
    Case "Ticks": EnumText = "0|Bottom/Right;1|Top/Left;2|Both;3|No Ticks"
    Case "Above": EnumText = "0|Above/Left;1|Below/Right"
    Case "Tools": EnumText = "0|Standard;1|Flat"
    Case "Under": EnumText = "0|Bottom;1|Right"
    Case "Date": EnumText = "0|Long Date;1|Short Date;2|Time;3|Custom"
    Case "UpDown": EnumText = "0|Vertical;1|Horizontal"
    Case "Hand": EnumText = "0|Left;1|Right"
    Case "Protocol": EnumText = "0|TCP;1|UDP"
    Case "Gauge": EnumText = "0|Horizontal Bar;1|Vertical Bar;2|Semi Needle;3|Full Needle"
    End Select
End Function

' What nearly every control has.
Private Function MouseText() As String
    MouseText = " DragIcon:p: DragMode:eDrag:0 MouseIcon:p: MousePointer:eMouse:0"
End Function

Private Function SeenText() As String
    SeenText = " Enabled:b:-1 Height:n Left:n Tag:s: ToolTipText:s: Top:n Visible:b:-1" & _
        " Width:n Index:n: WhatsThisHelpID:n:0"
End Function

Private Function KeysText() As String
    KeysText = " CausesValidation:b:-1 HelpContextID:n:0 TabIndex:n TabStop:b:-1"
End Function

Private Function DataText() As String
    DataText = " DataField:s: DataMember:s: DataSource:s:"
End Function

Private Function LinkText() As String
    LinkText = " LinkItem:s: LinkMode:eLink:0 LinkTimeout:n:50 LinkTopic:s:"
End Function

Private Function DrawText() As String
    DrawText = " AutoRedraw:b:0 ClipControls:b:-1 DrawMode:eDraw:13 DrawStyle:ePen:0" & _
        " DrawWidth:n:1 FillColor:c:0 FillStyle:eFill:1 Font:f FontTransparent:b:-1" & _
        " HasDC:b:-1 Picture:p: RightToLeft:b:0 ScaleHeight:n ScaleLeft:n:0" & _
        " ScaleMode:eScale:1 ScaleTop:n:0 ScaleWidth:n"
End Function

Private Function ButtonText() As String
    ButtonText = " Appearance:eLook:1 BackColor:c:&H8000000F Caption:s DisabledPicture:p:" & _
        " DownPicture:p: Font:f MaskColor:c:&HC0C0C0 OLEDropMode:eDrop:0 Picture:p:" & _
        " RightToLeft:b:0 Style:eButton:0 UseMaskColor:b:0"
End Function

Private Function ListText() As String
    ListText = " Appearance:eLook:1 BackColor:c:&H80000005 Font:f ForeColor:c:&H80000008" & _
        " OLEDragMode:eDrag:0 OLEDropMode:eDrop:0"
End Function

Private Function VisualBasicTable(ByVal kind As String) As String
    Select Case kind
    Case "form", "mdiform"
        VisualBasicTable = "Caption:s Enabled:b:-1 Visible:b:-1 HelpContextID:n:0 Icon:p:" & _
            " LinkMode:eFormLink:0 LinkTopic:s MouseIcon:p: MousePointer:eMouse:0" & _
            " Moveable:b:-1 OLEDropMode:eDrop:0 StartUpPosition:eStart:3:0 Tag:s:" & _
            " WhatsThisHelp:b:0 WindowState:eState:0 ClientHeight:n ClientWidth:n" & _
            " Appearance:eLook:1"
        If kind = "form" Then
            VisualBasicTable = VisualBasicTable & DrawText() & _
                " BackColor:c:&H8000000F BorderStyle:eFormBorder:2 ControlBox:b:-1" & _
                " ForeColor:c:&H80000012 KeyPreview:b:0 MaxButton:b:-1 MDIChild:b:0" & _
                " MinButton:b:-1 NegotiateMenus:b:-1 Palette:p: PaletteMode:ePalette:0" & _
                " ShowInTaskbar:b:-1 WhatsThisButton:b:0"
        Else
            VisualBasicTable = VisualBasicTable & " AutoShowChildren:b:-1" & _
                " BackColor:c:&H8000000C NegotiateToolbars:b:-1 Picture:p: RightToLeft:b:0" & _
                " ScrollBars:b:-1"
        End If
    Case "commandbutton"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & ButtonText() & _
            " Cancel:b:0 Default:b:0"
    Case "checkbox", "optionbutton"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & ButtonText() & _
            " Alignment:eSide:0 ForeColor:c:&H80000012" & _
            IIf(kind = "checkbox", " Value:eCheck:0" & DataText(), " Value:b:0")
    Case "label"
        VisualBasicTable = SeenText() & MouseText() & DataText() & LinkText() & _
            " Alignment:eAlign:0 Appearance:eLook:1 AutoSize:b:0 BackColor:c:&H8000000F" & _
            " BackStyle:eBack:1 BorderStyle:eBorder:0 Caption:s Font:f" & _
            " ForeColor:c:&H80000012 OLEDropMode:eDrop:0 RightToLeft:b:0 TabIndex:n" & _
            " UseMnemonic:b:-1 WordWrap:b:0"
    Case "textbox"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & DataText() & LinkText() & _
            " Alignment:eAlign:0 Appearance:eLook:1 BackColor:c:&H80000005" & _
            " BorderStyle:eBorder:1 Font:f ForeColor:c:&H80000008 HideSelection:b:-1" & _
            " Locked:b:0 MaxLength:n:0 MultiLine:b:0 OLEDragMode:eDrag:0" & _
            " OLEDropMode:eDrop3:0 PasswordChar:s: RightToLeft:b:0 ScrollBars:eScroll:0 Text:t:"
    Case "frame"
        VisualBasicTable = SeenText() & MouseText() & " Appearance:eLook:1" & _
            " BackColor:c:&H8000000F BorderStyle:eBorder:1 Caption:s ClipControls:b:-1" & _
            " Font:f ForeColor:c:&H80000012 HelpContextID:n:0 OLEDropMode:eDrop:0" & _
            " RightToLeft:b:0 TabIndex:n"
    Case "picturebox"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & DataText() & LinkText() & _
            DrawText() & " Align:eDock:0 Appearance:eLook:1 AutoSize:b:0" & _
            " BackColor:c:&H8000000F BorderStyle:eBorder:1 ForeColor:c:&H80000012" & _
            " Negotiate:b:0 OLEDragMode:eDrag:0 OLEDropMode:eDrop:0"
    Case "listbox"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & DataText() & ListText() & _
            " Columns:n:0 IntegralHeight:b:-1 ItemData:i: List:l: MultiSelect:eMulti:0" & _
            " RightToLeft:b:0 Sorted:b:0 Style:eList:0"
    Case "combobox"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & DataText() & ListText() & _
            " IntegralHeight:b:-1 ItemData:i: List:l: Locked:b:0 RightToLeft:b:0" & _
            " Sorted:b:0 Style:eCombo:0 Text:s"
    Case "drivelistbox", "dirlistbox"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & ListText()
    Case "filelistbox"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & ListText() & _
            " Archive:b:-1 Hidden:b:0 MultiSelect:eMulti:0 Normal:b:-1 Pattern:s:*.*" & _
            " ReadOnly:b:-1 System:b:0"
    Case "hscrollbar", "vscrollbar"
        VisualBasicTable = SeenText() & MouseText() & KeysText() & " LargeChange:n:1" & _
            " Max:n:32767 Min:n:0 RightToLeft:b:0 SmallChange:n:1 Value:n:0"
    Case "image"
        VisualBasicTable = SeenText() & MouseText() & DataText() & " Appearance:eLook:1" & _
            " BorderStyle:eBorder:0 OLEDragMode:eDrag:0 OLEDropMode:eDrop:0 Picture:p:" & _
            " Stretch:b:0"
    Case "shape"
        VisualBasicTable = "BackColor:c:&H80000005 BackStyle:eBack:0" & _
            " BorderColor:c:&H80000008 BorderStyle:eLine:1 BorderWidth:n:1" & _
            " DrawMode:eDraw:13 FillColor:c:0 FillStyle:eFill:1 Height:n Index:n: Left:n" & _
            " Shape:eShape:0 Tag:s: Top:n Visible:b:-1 Width:n"
    Case "line"
        VisualBasicTable = "BorderColor:c:&H80000008 BorderStyle:eLine:1 BorderWidth:n:1" & _
            " DrawMode:eDraw:13 Index:n: Tag:s: Visible:b:-1 X1:n X2:n Y1:n Y2:n"
    Case "timer"
        VisualBasicTable = "Enabled:b:-1 Index:n: Interval:n:0 Left:n Tag:s: Top:n"
    Case "menu"
        VisualBasicTable = "Caption:s Checked:b:0 Enabled:b:-1 HelpContextID:n:0 Index:n:" & _
            " NegotiatePosition:eMerge:0 Shortcut:k: Tag:s: Visible:b:-1 WindowList:b:0"
    Case Else
        VisualBasicTable = SeenText() & MouseText() & KeysText()
    End Select
End Function

' What is known of the controls of some libraries, by their documentation.
Private Function LibraryTable(ByVal kind As String) As String
    Dim pointer As String
    pointer = " Enabled:b:-1 MouseIcon:p: MousePointer:eMouse:0 OLEDropMode:eDrop:0"
    Select Case kind
    Case "mscomctllib.slider"
        LibraryTable = "BorderStyle:eBorder:0 LargeChange:n:5 Max:n:10 Min:n:0" & _
            " Orientation:eWay:0 SelectRange:b:0 SelLength:n:0 SelStart:n:0 SmallChange:n:1" & _
            " TextPosition:eAbove:0 TickFrequency:n:1 TickStyle:eTicks:0 Value:n:0" & pointer
    Case "mscomctllib.progressbar"
        LibraryTable = "Appearance:eLook:1 BorderStyle:eBorder:0 Max:n:100 Min:n:0" & _
            " Orientation:eWay:0 Scrolling:eSmooth:0 Value:n:0" & pointer
    Case "mscomctllib.treeview"
        LibraryTable = "Appearance:eLook:1 BorderStyle:eBorder:0 Checkboxes:b:0 Font:f" & _
            " FullRowSelect:b:0 HideSelection:b:-1 HotTracking:b:0 ImageList:s: Indentation:n" & _
            " LabelEdit:eEdit:0 LineStyle:eLines:0 OLEDragMode:eDrag:0 PathSeparator:s:\" & _
            " Scroll:b:-1 SingleSel:b:0 Sorted:b:0 Style:eTree:7" & pointer
    Case "mscomctllib.listview"
        LibraryTable = "AllowColumnReorder:b:0 Appearance:eLook:1 Arrange:eArrange:0" & _
            " BackColor:c:&H80000005 BorderStyle:eBorder:0 Checkboxes:b:0 FlatScrollBar:b:0" & _
            " Font:f ForeColor:c:&H80000008 FullRowSelect:b:0 GridLines:b:0" & _
            " HideColumnHeaders:b:0 HideSelection:b:-1 HotTracking:b:0 HoverSelection:b:0" & _
            " LabelEdit:eEdit:0 LabelWrap:b:-1 MultiSelect:b:0 OLEDragMode:eDrag:0 Picture:p:" & _
            " Sorted:b:0 SortKey:n:0 SortOrder:eOrder:0 TextBackground:eBack:0 View:eView:0" & _
            pointer
    Case "mscomctllib.imagelist"
        LibraryTable = "BackColor:c:&H80000005 ImageHeight:n:0 ImageWidth:n:0" & _
            " MaskColor:c:&HC0C0C0 UseMaskColor:b:-1"
    Case "mscomctllib.imagecombo"
        LibraryTable = "BackColor:c:&H80000005 Font:f ForeColor:c:&H80000008 Indentation:n:0" & _
            " Locked:b:0 OLEDragMode:eDrag:0 Text:s:" & pointer
    Case "mscomctllib.statusbar"
        LibraryTable = "Font:f ShowTips:b:-1 SimpleText:s: Style:eBar:0" & pointer
    Case "mscomctllib.tabstrip"
        LibraryTable = "Font:f HotTracking:b:0 ImageList:s: MultiRow:b:0 MultiSelect:b:0" & _
            " Placement:eTabSide:0 Separators:b:0 ShowTips:b:-1 Style:eTabs:0" & _
            " TabFixedHeight:n:0 TabFixedWidth:n:0 TabWidthStyle:eTabWide:0" & pointer
    Case "mscomctllib.toolbar"
        LibraryTable = "AllowCustomize:b:-1 Appearance:eLook BorderStyle:eBorder:0" & _
            " ButtonHeight:n ButtonWidth:n ImageList:s: ShowTips:b:-1 Style:eTools:0" & _
            " TextAlignment:eUnder:0 Wrappable:b:-1" & pointer
    Case "mscomctl2.dtpicker"
        LibraryTable = "CheckBox:b:0 CustomFormat:s: Font:f Format:eDate:1 UpDown:b:0" & pointer
    Case "mscomctl2.monthview"
        LibraryTable = "Appearance:eLook BackColor:c BorderStyle:eBorder Font:f ForeColor:c" & _
            " MaxSelCount:n:7 MonthColumns:n:1 MonthRows:n:1 MultiSelect:b:0 ScrollRate:n:0" & _
            " ShowToday:b:-1 ShowWeekNumbers:b:0" & pointer
    Case "mscomctl2.updown"
        LibraryTable = "Alignment:eHand:1 AutoBuddy:b:0 BuddyControl:s: BuddyProperty:s:" & _
            " Enabled:b:-1 Increment:n:1 Max:n:10 Min:n:0 OLEDropMode:eDrop:0" & _
            " Orientation:eUpDown:0 SyncBuddy:b:0 Value:n:0 Wrap:b:0"
    Case "mscomctl2.animation"
        LibraryTable = "AutoPlay:b:0 BackColor:c BackStyle:eBack:0 Center:b:-1 Enabled:b:-1" & _
            " OLEDropMode:eDrop:0"
    Case "mscomctl2.flatscrollbar"
        LibraryTable = "LargeChange:n:1 Max:n:32767 Min:n:0 SmallChange:n:1 Value:n:0" & pointer
    Case "mscomdlg.commondialog"
        LibraryTable = "CancelError:b:0 Color:c:0 Copies:n:1 DefaultExt:s: DialogTitle:s:" & _
            " FileName:s: Filter:s: FilterIndex:n:0 Flags:n:0 FontBold:b:0 FontItalic:b:0" & _
            " FontName:s: FontSize:n FontStrikethru:b:0 FontUnderline:b:0 FromPage:n:0" & _
            " HelpCommand:n:0 HelpContext:n:0 HelpFile:s: HelpKey:s: InitDir:s: Max:n:0" & _
            " MaxFileSize:n:260 Min:n:0 PrinterDefault:b:-1 ToPage:n:0"
    Case "mswinsocklib.winsock"
        LibraryTable = "LocalPort:n:0 Protocol:eProtocol:0 RemoteHost:s: RemotePort:n:0"
    Case "gaugelib.gauge"
        LibraryTable = "Autosize:b:0 BackColor:c Enabled:b:-1 ForeColor:c InnerBottom:n:5" & _
            " InnerLeft:n:5 InnerRight:n:5 InnerTop:n:5 Max:n:100 Min:n:0 MouseIcon:p:" & _
            " MousePointer:eMouse:0 NeedleWidth:n:1 Picture:p: Style:eGauge:0 Value:n:0"
    End Select
End Function

' The table of a class. `librarySource` is the file its library or its user
' control is in, or "".
Private Function ClassTable(ByVal kind As String, ByVal source As String) As String
    Dim lines() As String, parts() As String, i As Long, known As String, entry As String
    Dim at As Long, width As Long, height As Long, seen As String
    If Left$(LCase$(kind), 3) = "vb." Then
        ClassTable = VisualBasicTable(LCase$(Mid$(kind, 4)))
        Exit Function
    End If
    If LCase$(kind & "|" & source) = tableKind Then ClassTable = tableText: Exit Function
    known = " " & LibraryTable(LCase$(kind)) & " "
    ControlSize kind, width, height
    If width = 0 Then
        seen = " Index:n: Left:n Tag:s: Top:n "
    Else
        seen = " CausesValidation:b:-1 DragIcon:p: DragMode:eDrag:0 Height:n" & _
            " HelpContextID:n:0 Index:n: Left:n TabIndex:n TabStop:b:-1 Tag:s: ToolTipText:s:" & _
            " Top:n Visible:b:-1 WhatsThisHelpID:n:0 Width:n "
        If LCase$(kind) = "mscomctllib.toolbar" Or LCase$(kind) = "mscomctllib.statusbar" Then
            seen = seen & "Align:eDock:0 "
        End If
    End If
    ClassTable = seen
    If ExtensionOf(source) = "ctl" Then
        lines = Split(UserControlProperties(source), vbLf)
    ElseIf Len(source) > 0 Then
        lines = Split(ReadControlProperties(source, kind), vbLf)
    Else
        lines = Split("")
    End If
    For i = 0 To UBound(lines)
        parts = Split(lines(i), vbTab)
        If UBound(parts) >= 2 Then
            If InStr(1, seen, " " & parts(0) & ":", vbTextCompare) = 0 Then
                at = InStr(1, known, " " & parts(0) & ":", vbTextCompare)
                If at > 0 Then
                    entry = Mid$(known, at + 1, InStr(at + 1, known, " ") - at - 1)
                    known = Replace(known, " " & entry & " ", " ")
                ElseIf parts(1) = "e" Then
                    ' The values themselves, with their blanks and colons out of the way.
                    entry = parts(0) & ":e=" & Replace(Replace(parts(2), " ", vbTab), ":", "")
                Else
                    entry = parts(0) & ":" & parts(1)
                    If parts(1) = "p" Then entry = entry & ":"
                End If
                ClassTable = ClassTable & entry & " "
            End If
        End If
    Next i
    ' (Without its type library, the known ones are all there is.)
    If UBound(lines) < 1 Then ClassTable = ClassTable & known
    tableKind = LCase$(kind & "|" & source)
    tableText = ClassTable
End Function

' After the project or its libraries changed.
Public Sub ForgetClasses()
    tableKind = ""
End Sub

' The properties that a user control's source declares, in the lines of
' ReadControlProperties.
Private Function UserControlProperties(ByVal path As String) As String
    Dim text As String, lines() As String, i As Long, line As String, name As String
    Dim at As Long, type_ As String, kind As String, names As String, values As String
    If Not ReadFileText(path, text) Then Exit Function
    lines = Split(Replace(Replace(text, vbCr, ""), " _" & vbLf, " "), vbLf)
    names = vbLf
    For i = 0 To UBound(lines)
        line = Trim$(lines(i))
        If LCase$(Left$(line, 7)) = "public " Then line = Mid$(line, 8)
        If LCase$(Left$(line, 13)) = "property let " Or _
           LCase$(Left$(line, 13)) = "property set " Then
            at = InStr(line, "(")
            If at > 0 Then
                name = Trim$(Mid$(line, 14, at - 14))
                line = Mid$(line, at + 1)
                If InStrRev(line, ")") > 0 Then line = Left$(line, InStrRev(line, ")") - 1)
                type_ = ""
                at = InStrRev(LCase$(line), " as ")
                If at > 0 Then type_ = LCase$(Trim$(Mid$(line, at + 4)))
                kind = ""
                values = ""
                Select Case type_
                Case "string", "variant", "": kind = "s"
                Case "boolean": kind = "b"
                Case "ole_color": kind = "c"
                Case "byte", "integer", "long", "single", "double", "currency": kind = "n"
                Case "stdfont", "font", "ifontdisp": kind = "f"
                Case "stdpicture", "picture", "ipicturedisp": kind = "p"
                Case Else
                    values = SourceEnum(lines, type_)
                    If Len(values) > 0 Then kind = "e"
                End Select
                ' (A property with an index is not one for the designer.)
                If InStr(line, ",") > 0 Then kind = ""
                If Len(kind) > 0 And InStr(names, vbLf & LCase$(name) & vbLf) = 0 Then
                    names = names & LCase$(name) & vbLf
                    UserControlProperties = UserControlProperties & name & vbTab & kind & _
                        vbTab & values & vbLf
                End If
            End If
        End If
    Next i
End Function

Private Function SourceEnum(lines() As String, ByVal name As String) As String
    Dim i As Long, line As String, inside As Boolean, value As Long, at As Long
    For i = 0 To UBound(lines)
        line = Trim$(lines(i))
        If InStr(line, "'") > 0 Then line = Trim$(Left$(line, InStr(line, "'") - 1))
        If inside Then
            If LCase$(line) = "end enum" Then Exit Function
            at = InStr(line, "=")
            If at > 0 Then
                If Not IsNumeric(Trim$(Mid$(line, at + 1))) Then SourceEnum = "": Exit Function
                value = CLng(Trim$(Mid$(line, at + 1)))
                line = Trim$(Left$(line, at - 1))
            End If
            If Len(line) > 0 Then
                If Len(SourceEnum) > 0 Then SourceEnum = SourceEnum & ";"
                SourceEnum = SourceEnum & CStr(value) & "|" & line
                value = value + 1
            End If
        ElseIf LCase$(line) = "enum " & name Or LCase$(line) = "public enum " & name Then
            inside = True
        End If
    Next i
End Function

' ---- The properties of an item of the form

Private Sub AddProperty(ByVal name As String, ByVal kind As String)
    If PropertyCount = 0 Then
        ReDim Properties(0 To 79)
    ElseIf PropertyCount > UBound(Properties) Then
        ReDim Preserve Properties(0 To PropertyCount * 2)
    End If
    Properties(PropertyCount).Name = name
    Properties(PropertyCount).Kind = kind
    Properties(PropertyCount).Choices = ""
    Properties(PropertyCount).Known = False
    Properties(PropertyCount).Default = ""
    Properties(PropertyCount).Missing = ""
    Properties(PropertyCount).InFile = False
    Properties(PropertyCount).Raw = ""
    Properties(PropertyCount).Group = False
    PropertyCount = PropertyCount + 1
End Sub

Public Function PropertyIndex(ByVal name As String) As Long
    Dim i As Long
    PropertyIndex = -1
    For i = 0 To PropertyCount - 1
        If StrComp(Properties(i).Name, name, vbTextCompare) = 0 Then PropertyIndex = i
    Next i
End Function

' Fills Properties for the item `id` of the form whose text was read last by
' ReadLayout. `source` is the file of its library or user control, or "".
Public Sub ReadProperties(ByVal text As String, ByVal id As Long, ByVal source As String)
    Dim entries() As String, parts() As String, i As Long, last As Long
    PropertyCount = 0
    If ItemCount = 0 Then Exit Sub
    entries = Split(Trim$(ClassTable(Items(id).Kind, source)), " ")
    For i = 0 To UBound(entries)
        If Len(entries(i)) > 0 Then
            parts = Split(entries(i), ":")
            ' (`\` after a colon is a default as well.)
            If PropertyIndex(parts(0)) < 0 Then
                AddProperty parts(0), Left$(parts(1), 1)
                last = PropertyCount - 1
                If Mid$(parts(1), 2, 1) = "=" Then
                    Properties(last).Choices = Replace(Mid$(parts(1), 3), vbTab, " ")
                ElseIf Properties(last).Kind = "e" Then
                    Properties(last).Choices = EnumText(Mid$(parts(1), 2))
                End If
                If UBound(parts) >= 2 Then
                    Properties(last).Known = True
                    Properties(last).Default = parts(2)
                    Properties(last).Missing = parts(UBound(parts))
                End If
            End If
        End If
    Next i
    ReadOwnLines text, id
    If PropertyIndex("Font") >= 0 Then Properties(PropertyIndex("Font")).Known = True
    SortProperties
End Sub

' The values the file has; what the table does not know is added.
Private Sub ReadOwnLines(ByVal text As String, ByVal id As Long)
    Dim lines() As String, at As Long, line As String, lower As String, depth As Long
    Dim children As Long, index As Long, key As String, value As String, equalAt As Long
    lines = Split(text, vbLf)
    index = -1
    For at = Items(id).First + 1 To Items(id).Last - 1
        line = Trim$(Replace(Replace(lines(at), vbCr, ""), vbTab, " "))
        lower = LCase$(line)
        If depth > 0 Then
            If lower = "endproperty" Then depth = depth - 1
            If Left$(lower, 14) = "beginproperty " Then depth = depth + 1
            If depth > 0 And index >= 0 Then
                Properties(index).Raw = Properties(index).Raw & line & vbLf
            End If
        ElseIf Left$(lower, 6) = "begin " Then
            children = children + 1
        ElseIf lower = "end" Then
            children = children - 1
        ElseIf Left$(lower, 14) = "beginproperty " Then
            depth = 1
            index = -1
            If children = 0 Then
                key = Split(Trim$(Mid$(line, 15)) & " ", " ")(0)
                index = PropertyIndex(key)
                If index < 0 Then
                    AddProperty key, IIf(InStr(1, key, "Font", vbTextCompare) > 0, "f", "r")
                    index = PropertyCount - 1
                End If
                If Properties(index).Kind <> "f" Then Properties(index).Kind = "r"
                Properties(index).InFile = True
                Properties(index).Group = True
            End If
        ElseIf children = 0 Then
            equalAt = InStr(line, "=")
            If equalAt > 1 Then
                key = Trim$(Left$(line, equalAt - 1))
                value = LineValue(lines(at))
                index = PropertyIndex(key)
                If index < 0 And Left$(key, 1) <> "_" Then
                    AddProperty key, KindOfValue(value)
                    index = PropertyCount - 1
                End If
                If index >= 0 Then
                    Properties(index).InFile = True
                    Properties(index).Raw = value
                End If
            End If
        End If
    Next at
End Sub

' What a value looks like, for a property nothing is known of.
Private Function KindOfValue(ByVal value As String) As String
    Dim reference As BinaryReference
    KindOfValue = "r"
    If ParseBinaryReference(value, reference) Then
        If reference.IsString Then KindOfValue = "s"
    ElseIf Left$(value, 1) = """" Then
        KindOfValue = "s"
    ElseIf IsNumeric(NumberText(value)) Then
        KindOfValue = "n"
    End If
End Function

Private Function NumberText(ByVal value As String) As String
    NumberText = Trim$(value)
    If Right$(NumberText, 1) = "&" Then NumberText = Left$(NumberText, Len(NumberText) - 1)
End Function

Private Sub SortProperties()
    Dim i As Long, j As Long, item As PropertyInfo
    For i = 1 To PropertyCount - 1
        item = Properties(i)
        j = i - 1
        Do While j >= 0
            If StrComp(Properties(j).Name, item.Name, vbTextCompare) <= 0 Then Exit Do
            Properties(j + 1) = Properties(j)
            j = j - 1
        Loop
        Properties(j + 1) = item
    Next i
End Sub

' ---- What the user sees

Private Function LongOf(ByVal value As String) As Long
    Dim number As Double
    value = NumberText(value)
    If LCase$(value) = "true" Then LongOf = -1: Exit Function
    If Not IsNumeric(value) Then Exit Function
    If UCase$(Left$(value, 2)) = "&H" Then
        LongOf = CLng(Val("&H" & Mid$(value, 3) & "&"))
    Else
        number = CDbl(value)
        If Abs(number) < 2147483647# Then LongOf = CLng(number)
    End If
End Function

Private Function ColorText(ByVal value As String) As String
    ColorText = "&H" & Right$("00000000" & Hex$(LongOf(value)), 8) & "&"
End Function

Private Function PlainText(ByVal value As String, ByVal formPath As String) As String
    Dim reference As BinaryReference
    If ParseBinaryReference(value, reference) Then
        PlainText = ResourceText(formPath, value)
    Else
        PlainText = Replace(Unquote(value), """""", """")
    End If
End Function

' A line of a font's group.
Private Function FontPart(ByVal group As String, ByVal key As String) As String
    Dim lines() As String, i As Long, at As Long
    lines = Split(group, vbLf)
    For i = 0 To UBound(lines)
        at = InStr(lines(i), "=")
        If at > 0 Then
            If LCase$(Trim$(Left$(lines(i), at - 1))) = LCase$(key) Then
                FontPart = Unquote(LineValue(lines(i)))
            End If
        End If
    Next i
End Function

Public Function ShownProperty(ByVal index As Long, ByVal formPath As String) As String
    Dim value As String, pairs() As String, i As Long
    value = Properties(index).Raw
    If Not Properties(index).InFile Then value = Properties(index).Missing
    Select Case Properties(index).Kind
    Case "s", "t"
        If Properties(index).InFile Then ShownProperty = PlainText(value, formPath) _
            Else ShownProperty = value
    Case "b"
        If Len(value) > 0 Then ShownProperty = IIf(LongOf(value) <> 0, "True", "False")
    Case "e"
        ShownProperty = value
        pairs = Split(Properties(index).Choices, ";")
        For i = 0 To UBound(pairs)
            If IsNumeric(NumberText(value)) Then
                If Split(pairs(i), "|")(0) = CStr(LongOf(value)) Then
                    ShownProperty = Replace(pairs(i), "|", " - ")
                End If
            End If
        Next i
    Case "c": If Len(value) > 0 Then ShownProperty = ColorText(value)
    Case "f"
        ShownProperty = "MS Sans Serif"
        If Properties(index).Group Then ShownProperty = FontPart(Properties(index).Raw, "Name")
    Case "p"
        ShownProperty = "(None)"
        If Properties(index).InFile Then ShownProperty = PictureName(formPath, value)
    Case "l", "i": ShownProperty = "(List)"
    Case "k": ShownProperty = IIf(Len(value) = 0, "(None)", ShortcutName(value))
    Case "r": ShownProperty = IIf(Properties(index).Group, "(Collection)", "(Binary)")
    Case Else: ShownProperty = value
    End Select
End Function

' Whether the value is another one than the default. Of a property whose
' default is not known, nobody can say: it is not.
Public Function PropertyDiffers(ByVal index As Long, ByVal id As Long, _
                                ByVal formPath As String) As Boolean
    Dim shown As String, value As String
    If Not Properties(index).InFile Then
        PropertyDiffers = Properties(index).Known And _
            Properties(index).Missing <> Properties(index).Default
        Exit Function
    End If
    value = Properties(index).Raw
    Select Case Properties(index).Kind
    Case "f"
        PropertyDiffers = FontPart(value, "Name") <> "MS Sans Serif" Or _
            Val(FontPart(value, "Size")) <> 8.25 Or Val(FontPart(value, "Weight")) > 500 Or _
            LongOf(FontPart(value, "Italic")) <> 0 Or LongOf(FontPart(value, "Underline")) <> 0
    Case "p", "l", "i", "r": PropertyDiffers = True
    Case "s", "t"
        shown = PlainText(value, formPath)
        If Properties(index).Known Then
            PropertyDiffers = shown <> Properties(index).Default
            ' (A new text box has its name as its text.)
        ElseIf Properties(index).Name = "Caption" Or Properties(index).Name = "Text" Then
            PropertyDiffers = shown <> Items(id).Name
        End If
    Case "k": PropertyDiffers = Len(value) > 0
    Case Else
        If Not Properties(index).Known Then Exit Function
        If Len(Properties(index).Default) = 0 Then
            PropertyDiffers = Len(value) > 0
        ElseIf Properties(index).Kind = "b" Then
            PropertyDiffers = (LongOf(value) <> 0) <> (LongOf(Properties(index).Default) <> 0)
        ElseIf Properties(index).Kind = "n" Then
            PropertyDiffers = Val(value) <> Val(Properties(index).Default)
        Else
            PropertyDiffers = LongOf(value) <> LongOf(Properties(index).Default)
        End If
    End Select
End Function

' The kind of its row in a WfcPropertyGrid.
Public Function PropertyRow(ByVal index As Long, ByVal shown As String) As String
    Select Case Properties(index).Kind
    Case "b", "k": PropertyRow = "list"
    Case "e": PropertyRow = IIf(Len(Properties(index).Choices) > 0, "list", "text")
    Case "c", "t": PropertyRow = "textmore"
    Case "f", "p", "l", "i": PropertyRow = "more"
    Case "r": PropertyRow = "readonly"
    Case Else: PropertyRow = "text"
    End Select
    ' A row has one line; a text of several is for the dialog.
    If (Properties(index).Kind = "s" Or Properties(index).Kind = "t") And _
       InStr(shown, vbLf) > 0 Then PropertyRow = "more"
End Function

Public Function PropertyChoices(ByVal index As Long) As String
    Select Case Properties(index).Kind
    Case "b": PropertyChoices = "True" & vbLf & "False"
    Case "e"
        PropertyChoices = Replace(Replace(Properties(index).Choices, "|", " - "), ";", vbLf)
    Case "k": PropertyChoices = ShortcutNames()
    End Select
End Function

Public Function PropertySwatch(ByVal index As Long) As Long
    Dim value As String
    PropertySwatch = -1
    If Properties(index).Kind <> "c" Then Exit Function
    value = Properties(index).Raw
    If Not Properties(index).InFile Then value = Properties(index).Missing
    If Len(value) > 0 Then PropertySwatch = PreviewColor(LongOf(value))
End Function

Public Function PropertyColor(ByVal index As Long) As Long
    PropertyColor = LongOf(IIf(Properties(index).InFile, Properties(index).Raw, _
                               Properties(index).Missing))
End Function

' ---- Shortcuts of menus: `^{F5}` in the file, Ctrl+F5 for the user.

Private Function ShortcutCodes() As String
    Dim i As Long, before As Variant
    For i = 65 To 90
        ShortcutCodes = ShortcutCodes & vbLf & "^" & Chr$(i)
    Next i
    For Each before In Array("", "^", "+", "^+")
        For i = 1 To 12
            If Not (i = 10 And Len(before) = 0) Then
                ShortcutCodes = ShortcutCodes & vbLf & before & "{F" & CStr(i) & "}"
            End If
        Next i
    Next before
    ShortcutCodes = ShortcutCodes & vbLf & "^{INSERT}" & vbLf & "+{INSERT}" & vbLf & _
        "{DEL}" & vbLf & "+{DEL}" & vbLf & "%{BKSP}"
    ShortcutCodes = Mid$(ShortcutCodes, 2)
End Function

Private Function ShortcutName(ByVal code As String) As String
    Dim key As String
    key = code
    If Left$(key, 1) = "%" Then ShortcutName = "Alt+": key = Mid$(key, 2)
    If Left$(key, 1) = "+" And Mid$(key, 2, 1) = "^" Then key = "^+" & Mid$(key, 3)
    If Left$(key, 1) = "^" Then ShortcutName = "Ctrl+": key = Mid$(key, 2)
    If Left$(key, 1) = "+" Then ShortcutName = ShortcutName & "Shift+": key = Mid$(key, 2)
    key = Replace(Replace(key, "{", ""), "}", "")
    Select Case key
    Case "INSERT": key = "Ins"
    Case "DEL": key = "Del"
    Case "BKSP": key = "Bksp"
    End Select
    ShortcutName = ShortcutName & UCase$(Left$(key, 1)) & Mid$(key, 2)
End Function

Private Function ShortcutNames() As String
    Dim codes() As String, i As Long
    codes = Split(ShortcutCodes(), vbLf)
    ShortcutNames = "(None)"
    For i = 0 To UBound(codes)
        ShortcutNames = ShortcutNames & vbLf & ShortcutName(codes(i))
    Next i
End Function

' ---- Changes

Private Function IsWord(ByVal name As String) As Boolean
    Dim i As Long, code As Long
    If Len(name) = 0 Or Len(name) > 40 Then Exit Function
    For i = 1 To Len(name)
        code = Asc(LCase$(Mid$(name, i, 1)))
        If code < 97 Or code > 122 Then
            If i = 1 Then Exit Function
            If code <> 95 And (code < 48 Or code > 57) Then Exit Function
        End If
    Next i
    IsWord = True
End Function

' Gives an item another name; `problem` says why not. The code is left alone.
Public Function RenamedItem(ByVal text As String, ByVal id As Long, ByVal name As String, _
                            problem As String) As String
    Dim lines() As String, i As Long, at As Long, line As String
    RenamedItem = text
    name = Trim$(name)
    problem = ""
    If name = Items(id).Name Then Exit Function
    If Not IsWord(name) Then
        problem = "A name starts with a letter; letters, digits and _ follow, at most 40."
        Exit Function
    End If
    For i = 0 To ItemCount - 1
        If i <> id And LCase$(Items(i).Name) = LCase$(name) Then
            If i = 0 Or id = 0 Or LCase$(Items(i).Kind) <> LCase$(Items(id).Kind) Or _
               Len(Items(i).Index) = 0 Or Items(i).Index = Items(id).Index Or _
               Len(Items(id).Index) = 0 Then
                problem = "There is another " & Items(i).Name & _
                    ". For a control array, give each an Index first."
                Exit Function
            End If
        End If
    Next i
    lines = Split(text, vbLf)
    line = lines(Items(id).First)
    at = InStrRev(line, Items(id).Name)
    lines(Items(id).First) = Left$(line, at - 1) & name & Mid$(line, at + Len(Items(id).Name))
    If id = 0 Then
        For i = Items(0).Last + 1 To UBound(lines)
            If LCase$(Left$(lines(i), 17)) = "attribute vb_name" Then
                lines(i) = "Attribute VB_Name = """ & name & """" & _
                    IIf(Right$(lines(i), 1) = vbCr, vbCr, "")
                Exit For
            End If
        Next i
    End If
    RenamedItem = Join(lines, vbLf)
End Function

Private Function WholeNumber(ByVal value As String, ByVal least As Double, _
                             ByVal most As Double) As Boolean
    Dim number As Double
    If Not IsNumeric(value) Then Exit Function
    number = CDbl(value)
    WholeNumber = number >= least And number <= most And number = Fix(number)
End Function

Private Function TruthLine(ByVal text As String, ByVal id As Long, ByVal key As String, _
                           ByVal value As Boolean) As String
    TruthLine = ChangeLayoutValue(text, id, key, IIf(value, "-1", "0"), _
                                  IIf(value, "True", "False"))
End Function

' The form's text with another value for a property; the text as it was, and
' why in `problem`, when the value is not one for it. `choice` is the number
' of the row's choice, or -1. ReadLayout and ReadProperties were for this text.
Public Function ChangedProperty(ByVal text As String, ByVal id As Long, _
    ByVal index As Long, ByVal value As String, ByVal choice As Long, _
    problem As String) As String
    Dim name As String, pair() As String, i As Long, before As Long, after As Long
    Dim number As String
    ChangedProperty = text
    problem = ""
    name = Properties(index).Name
    number = Trim$(value)
    Select Case Properties(index).Kind
    Case "s", "t"
        If InStr(value, vbLf) > 0 Then Exit Function
        ChangedProperty = ChangeLayoutValue(text, id, name, _
            """" & Replace(value, """", """""") & """")
    Case "b"
        ChangedProperty = TruthLine(text, id, name, choice = 0)
        If choice = 0 And (name = "Default" Or name = "Cancel") Then
            ' Only one button of a form is.
            For i = 1 To ItemCount - 1
                If i <> id And LCase$(Items(i).Kind) = "vb.commandbutton" Then
                    If LongOf(LayoutValue(ChangedProperty, i, name)) <> 0 Then
                        ChangedProperty = TruthLine(ChangedProperty, i, name, False)
                    End If
                End If
            Next i
        End If
    Case "e"
        If choice < 0 Then
            If Not WholeNumber(number, -2147483648#, 2147483647#) Then
                problem = name & " takes a whole number."
                Exit Function
            End If
            ChangedProperty = ChangeLayoutValue(text, id, name, number)
        Else
            pair = Split(Split(Properties(index).Choices, ";")(choice), "|")
            ChangedProperty = ChangeLayoutValue(text, id, name, pair(0), pair(1))
            If id = 0 And name = "BorderStyle" Then
                ' As in VB6, only a sizable window has the buttons unless told so.
                ChangedProperty = TruthLine(ChangedProperty, 0, "MaxButton", choice = 2)
                ChangedProperty = TruthLine(ChangedProperty, 0, "MinButton", choice = 2)
            End If
        End If
    Case "c"
        If Not IsNumeric(NumberText(value)) Then
            problem = "A color is a number, as &H00FF0000& for blue."
            Exit Function
        End If
        ChangedProperty = ChangeLayoutValue(text, id, name, ColorText(value))
    Case "k"
        If choice <= 0 Then
            ChangedProperty = WithoutLayoutValue(text, id, name)
        Else
            ChangedProperty = ChangeLayoutValue(text, id, name, _
                                                Split(ShortcutCodes(), vbLf)(choice - 1))
        End If
    Case "n"
        Select Case name
        Case "Left", "Top", "Width", "Height", "ClientWidth", "ClientHeight"
            i = -32768
            If name <> "Left" And name <> "Top" Then i = 1
            If Not WholeNumber(number, i, 32767) Then
                problem = name & IIf(i = 1, " must be a positive whole number of twips.", _
                                     " must be a whole number of twips.")
                Exit Function
            End If
            number = CStr(CLng(number))
            If id = 0 And name = "ClientWidth" Then
                ChangedProperty = ResizeForm(text, number, CStr(Items(0).H))
                Exit Function
            ElseIf id = 0 And name = "ClientHeight" Then
                ChangedProperty = ResizeForm(text, CStr(Items(0).W), number)
                Exit Function
            End If
        Case "Index"
            If Len(number) = 0 Then
                ChangedProperty = WithoutLayoutValue(text, id, name)
                Exit Function
            End If
            If Not WholeNumber(number, 0, 32767) Then
                problem = "Index is empty, or a whole number from 0."
                Exit Function
            End If
        Case "TabIndex"
            If Not WholeNumber(number, 0, 32767) Then
                problem = "TabIndex is a whole number from 0."
                Exit Function
            End If
            ' The others make room, as in VB6.
            before = Items(id).TabOrder
            after = CLng(number)
            For i = 1 To ItemCount - 1
                If i <> id And before >= 0 And Items(i).TabOrder >= 0 Then
                    If Items(i).TabOrder > before And Items(i).TabOrder <= after Then
                        ChangedProperty = ChangeLayoutValue(ChangedProperty, i, name, _
                                                            CStr(Items(i).TabOrder - 1))
                    ElseIf Items(i).TabOrder < before And Items(i).TabOrder >= after Then
                        ChangedProperty = ChangeLayoutValue(ChangedProperty, i, name, _
                                                            CStr(Items(i).TabOrder + 1))
                    End If
                End If
            Next i
        Case Else
            If Not IsNumeric(number) Then problem = name & " takes a number.": Exit Function
        End Select
        ChangedProperty = ChangeLayoutValue(ChangedProperty, id, name, number)
    End Select
End Function

' The property back to its default: its line goes away.
Public Function ResetProperty(ByVal text As String, ByVal id As Long, _
                              ByVal index As Long) As String
    ResetProperty = text
    If Not Properties(index).InFile Then Exit Function
    Select Case Properties(index).Name
    Case "Left", "Top", "Width", "Height", "ClientWidth", "ClientHeight", "TabIndex", _
         "ScaleWidth", "ScaleHeight", "X1", "X2", "Y1", "Y2", "ClientLeft", "ClientTop"
        Exit Function
    End Select
    If Properties(index).Kind = "r" Then Exit Function
    ResetProperty = WithoutLayoutValue(text, id, Properties(index).Name)
End Function

' ---- Values that a dialog gives

Public Sub FontToDialog(ByVal index As Long, ByVal dialog As Object)
    Dim group As String
    group = Properties(index).Raw
    dialog.FontName = "MS Sans Serif"
    dialog.FontSize = 8.25
    dialog.FontBold = False
    dialog.FontItalic = False
    dialog.FontUnderline = False
    dialog.FontStrikethru = False
    If Len(group) = 0 Then Exit Sub
    dialog.FontName = FontPart(group, "Name")
    dialog.FontSize = Val(FontPart(group, "Size"))
    dialog.FontBold = Val(FontPart(group, "Weight")) > 500
    dialog.FontItalic = LongOf(FontPart(group, "Italic")) <> 0
    dialog.FontUnderline = LongOf(FontPart(group, "Underline")) <> 0
    dialog.FontStrikethru = LongOf(FontPart(group, "Strikethrough")) <> 0
End Sub

Public Function WithFont(ByVal text As String, ByVal id As Long, ByVal index As Long, _
    ByVal name As String, ByVal size As Double, ByVal bold As Boolean, _
    ByVal italic As Boolean, ByVal underline As Boolean, ByVal strike As Boolean) As String
    Dim group As String, charset As String, key As String
    charset = FontPart(Properties(index).Raw, "Charset")
    If Len(charset) = 0 Then charset = "0"
    group = "Name            =   """ & name & """" & vbLf & _
        "Size            =   " & Trim$(Str$(size)) & vbLf & _
        "Charset         =   " & charset & vbLf & _
        "Weight          =   " & IIf(bold, "700", "400") & vbLf & _
        "Underline       =   " & IIf(underline, "-1  'True", "0   'False") & vbLf & _
        "Italic          =   " & IIf(italic, "-1  'True", "0   'False") & vbLf & _
        "Strikethrough   =   " & IIf(strike, "-1  'True", "0   'False")
    key = Properties(index).Name
    If LCase$(Left$(Items(id).Kind, 3)) <> "vb." Then
        key = key & " {0BE35203-8F91-11CE-9DE3-00AA004BB851}"
    End If
    WithFont = WithLayoutGroup(text, id, Properties(index).Name, key, group)
End Function

' Puts data (a picture's file, the lines of a list, a long text) at the end of
' the form's .frx and names its place in the text. What the .frx has stays, so
' that Undo still finds it.
Public Function WithBinary(ByVal text As String, ByVal id As Long, ByVal index As Long, _
    ByVal formPath As String, ByVal data As String, problem As String) As String
    Dim body As String, all As String, companion As String, value As String
    Dim lines() As String, i As Long, count As Long
    WithBinary = text
    problem = ""
    Select Case Properties(index).Kind
    Case "p"
        If Len(ImageKind(data)) = 0 Then
            problem = "This is not a picture that Visual Basic loads (bitmap, icon, " & _
                "cursor, GIF, JPEG, metafile)."
            Exit Function
        End If
        body = "lt" & Chr$(0) & Chr$(0) & DWordBytes(Len(data)) & data
    Case "l", "i"
        data = Replace(data, vbCrLf, vbLf)
        Do While Right$(data, 1) = vbLf
            data = Left$(data, Len(data) - 1)
        Loop
        If Len(data) = 0 Then
            WithBinary = WithoutLayoutValue(text, id, Properties(index).Name)
            Exit Function
        End If
        lines = Split(data, vbLf)
        count = UBound(lines) + 1
        If count > 32767 Then problem = "A list holds at most 32767 lines.": Exit Function
        body = WordBytes(count)
        For i = 0 To count - 1
            If Properties(index).Kind = "l" Then
                body = body & WordBytes(Len(lines(i))) & lines(i)
            ElseIf WholeNumber(Trim$(lines(i)), -2147483648#, 2147483647#) Then
                body = body & DWordBytes(CLng(Trim$(lines(i))))
            Else
                problem = "Line " & CStr(i + 1) & " is not a whole number."
                Exit Function
            End If
        Next i
    Case Else
        body = data
    End Select
    companion = Left$(formPath, InStrRev(formPath, ".")) & "frx"
    If FileExists(companion) Then
        If Not ReadFileText(companion, all) Then
            problem = "Cannot read " & FileTitle(companion) & "."
            Exit Function
        End If
    End If
    value = """" & FileTitle(companion) & """:" & HexOffset(Len(all))
    If Properties(index).Kind = "s" Or Properties(index).Kind = "t" Then value = "$" & value
    If Not WriteFileText(companion, all & DWordBytes(Len(body)) & body) Then
        problem = "Cannot write " & FileTitle(companion) & "."
        Exit Function
    End If
    WithBinary = ChangeLayoutValue(text, id, Properties(index).Name, value)
End Function

' The lines of a List or ItemData.
Public Function ListLines(ByVal index As Long, ByVal formPath As String) As String
    Dim reference As BinaryReference, size As Long, p As Long, n As Long, i As Long
    If Not Properties(index).InFile Then Exit Function
    If Not ParseBinaryReference(Properties(index).Raw, reference) Then Exit Function
    size = ReadFileBytes(ResolvePath(FolderOf(formPath), reference.FileName))
    p = reference.Offset + 6
    If reference.Offset < 0 Or p > size Then Exit Function
    For i = 1 To WordAt(p - 2)
        If Properties(index).Kind = "i" Then
            If p + 4 > size Then Exit Function
            ListLines = ListLines & CStr(DWordAt(p)) & vbCrLf
            p = p + 4
        Else
            If p + 2 > size Then Exit Function
            n = WordAt(p)
            If p + 2 + n > size Then Exit Function
            ListLines = ListLines & BytesText(p + 2, n) & vbCrLf
            p = p + 2 + n
        End If
    Next i
End Function

Private Function PictureName(ByVal formPath As String, ByVal value As String) As String
    Dim reference As BinaryReference, size As Long, at As Long
    PictureName = "(Picture)"
    If Not ParseBinaryReference(value, reference) Then Exit Function
    size = ReadFileBytes(ResolvePath(FolderOf(formPath), reference.FileName))
    at = reference.Offset + 12
    If reference.Offset < 0 Or at + 48 > size Then Exit Function
    Select Case ImageKind(BytesText(at, 48))
    Case "bitmap", "GIF", "JPEG": PictureName = "(Bitmap)"
    Case "icon", "cursor": PictureName = "(Icon)"
    Case "metafile", "enhanced metafile": PictureName = "(Metafile)"
    End Select
End Function

VERSION 5.00
Begin VB.UserControl CPUView 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   EditAtDesignTime=   -1  'True
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   11.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00E0E0E0&
   ScaleHeight     =   3600
   ScaleWidth      =   4800
   Begin VB.Timer UpdateTimer
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "CPUView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const PROPNAME_AUTOUPDATE As String = "AutoUpdate"
Private Const PROPNAME_UPDATEINTERVAL As String = "UpdateInterval"
Private Const PROPNAME_AUTOSIZE As String = "AutoSize"

Private Const CPU_UPDATE_INTERVAL As Long = 1000

Private Const CPUVIEW_TITLE As String = "CPU Overview"

Private Const TOP_INDENT As Long = 23
Private Const KERNEL_PIXEL_WIDTH As Long = 20
Private Const KERNEL_PIXEL_HEIGHT As Long = 40
Private Const KERNEL_PIXEL_SPACING As Long = 7
Private Const KERNEL_PIXEL_INDENT = 5
Private Const PACKAGE_PIXEL_PAD As Long = 4   'Space between a package frame and its cores.
Private Const CORE_PIXEL_GAP As Long = 6      'Space between core tiles.
Private Const CORE_PIXEL_PAD As Long = 3      'Space between a core tile's edge and its bars.
Private Const BAR_PIXEL_GAP As Long = 2       'Space between the bars of one core.

Private Const HISTORY_STORE As Long = 1024    'Load samples kept per logical processor (one per pixel column).
Private Const NEWEST_PX As Long = 3           'Width of the newest sample's column: 3 times a sample's (owner, 2026-12-06).
Private Const GRAPH_MIN_PX As Long = 12       'Narrower bars show only the newest sample.

Public Enum CPUView_Autosize
  NoAutoSize = &H0
  FixedSize = &H1
  ViewAutoSize = &H2
End Enum

Private Const PINFAIL_EDGE_PX As Long = 3   'Width of the edge on a processor that could not be used (CPUIsPinFailed).
Private Const MENU_CLICK_MS As Double = 300   'A press this soon after the right-click menu closed is the one that closed it.

Private Enum ViewFont
  vfTitle = 0     'FONT_MAIN, FONTSIZE_MAIN, bold
  vfCPUName = 1   'FONT_SECONDARY, FONTSIZE_SECONDARY, bold
  vfLoad = 2      'FONT_SECONDARY, FONTSIZE_SECONDARY
End Enum

Private Enum BarShade
  bsNormal = 0
  bsHover = 1
  bsPressed = 2
End Enum

Dim m_AutoUpdate As Boolean
Dim m_UpdateInterval As Long
Dim m_AutoSize As CPUView_Autosize

Dim cpuRECTs() As RECT      'Per logical processor (1-based): its bar.
Dim CoreRECTs() As RECT     'Per physical core: its tile.
Dim PackageRECTs() As RECT  'Per package: its frame.
Dim MaxThreadsPerCore As Long
Dim HasGroupLayout As Boolean 'CoreRECTs/PackageRECTs are allocated.
Dim CPULoad() As Double
Dim History() As Single     'Load history, HISTORY_STORE slots per logical processor: ((CPU - 1) * HISTORY_STORE) + slot.
Dim HistHead As Long        'Slot the next sample goes to (the same for all processors).
Dim HistCount As Long       'Valid samples, 0 to HISTORY_STORE.
Dim CPUBusy() As Boolean
Dim CPUHibernating() As Boolean
Dim CPUPinFailed() As Boolean  'The processor's worker could not be pinned to it: a thick COLOR_PINFAIL edge until the main window clears it.
Dim CPUScript() As Boolean    'The processor has a user script assigned: its bar gets the "S" tag.

Dim m_HoverIndex As Long     'Bar under the cursor, 0 = none.
Dim m_PressedIndex As Long   'Bar the left button went down on, 0 = not pressed.
Dim m_RightIndex As Long     'The same for the right button.
Dim m_LastButton As Integer  'The button of the last MouseDown.
Dim m_LastX As Single
Dim m_LastY As Single
Dim m_MenuIsOpen As Boolean
Dim m_MenuClosedAt As Double 'PreciseMs

Dim m_DisplayCPUName As String

Dim FixedWindowSize As POINTAPI
Dim HasLoadText As Boolean   'The bars are large enough for the load as text.

Dim gHasData As Boolean

Dim m_Fonts(0 To 2) As StdFont

Public Event Click(Index As Long)
Public Event RightClick(Index As Long)  'Right button pressed and released on the same bar.

Public Property Get AutoUpdate() As Boolean
  AutoUpdate = m_AutoUpdate
End Property
Public Property Get UpdateInterval() As Long
  UpdateInterval = m_UpdateInterval
End Property
Public Property Get AutoSizeView() As CPUView_Autosize
  AutoSizeView = m_AutoSize
End Property
Public Property Get CPUIsBusy(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUIsBusy = CPUBusy(Index)
End Property
Public Property Get CPUIsHibernating(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUIsHibernating = CPUHibernating(Index)
End Property
Public Property Get CPUIsPinFailed(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUIsPinFailed = CPUPinFailed(Index)
End Property
'The right-click menu is open (set by the main window): a press on the view then only closes it.
Public Property Let MenuIsOpen(New_MenuIsOpen As Boolean)
  If (m_MenuIsOpen = True) And (New_MenuIsOpen = False) Then m_MenuClosedAt = PreciseMs()
  m_MenuIsOpen = New_MenuIsOpen
End Property
Public Property Get CPUHasScript(Index As Long) As Boolean
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  CPUHasScript = CPUScript(Index)
End Property
Public Property Let AutoUpdate(New_AutoUpdate As Boolean)
  If m_AutoUpdate = New_AutoUpdate Then Exit Property
  m_AutoUpdate = New_AutoUpdate
  UserControl.PropertyChanged PROPNAME_AUTOUPDATE
  ShiftAutoUpdate
End Property
Public Property Let UpdateInterval(New_UpdateInterval As Long)
  If (m_UpdateInterval = New_UpdateInterval Or New_UpdateInterval = 0) Then Exit Property
  m_UpdateInterval = New_UpdateInterval
  UserControl.PropertyChanged PROPNAME_UPDATEINTERVAL
  UpdateTimer.Interval = m_UpdateInterval
End Property
Public Property Let AutoSizeView(New_AutoSize As CPUView_Autosize)
  If m_AutoSize = New_AutoSize Then Exit Property
  m_AutoSize = New_AutoSize
  UserControl.PropertyChanged PROPNAME_AUTOSIZE
  DoAutoSize
End Property
Public Property Let CPUIsBusy(Index As Long, New_Busy As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUBusy(Index) = New_Busy Then Exit Property
  CPUBusy(Index) = New_Busy
  DrawCPURect Index
End Property
Public Property Let CPUIsHibernating(Index As Long, New_Hibernating As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUHibernating(Index) = New_Hibernating Then Exit Property
  CPUHibernating(Index) = New_Hibernating
  DrawCPURect Index
End Property
Public Property Let CPUIsPinFailed(Index As Long, New_PinFailed As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUPinFailed(Index) = New_PinFailed Then Exit Property
  CPUPinFailed(Index) = New_PinFailed
  DrawCPURect Index
End Property

Public Property Let CPUHasScript(Index As Long, New_HasScript As Boolean)
  If (Index < 1 Or Index > TotalCores) Then Exit Property
  If CPUScript(Index) = New_HasScript Then Exit Property
  CPUScript(Index) = New_HasScript
  DrawCPURect Index
End Property

Public Sub Refresh()
  UserControl.Cls
  DrawBorderAndTitle
  DrawCPUName
  DrawGroupFrames
  DrawCPURects
End Sub

'Package frames and core tiles behind the bars.
Private Sub DrawGroupFrames()
  Dim i As Long
  If HasGroupLayout = False Then Exit Sub
  For i = LBound(PackageRECTs) To UBound(PackageRECTs)
    With PackageRECTs(i)
      If .Right > .Left Then FrameTw .Left, .Top, .Right, .Bottom, COLOR_OUTLINE
    End With
  Next
  For i = LBound(CoreRECTs) To UBound(CoreRECTs)
    With CoreRECTs(i)
      If .Right > .Left Then FillTw .Left, .Top, .Right, .Bottom, COLOR_CONTROLS
    End With
  Next
End Sub

'--- Drawing. Everything goes to the control's own picture (AutoRedraw). The layout works in twips, with the right and bottom
'--- edges inside; the graphs are drawn in pixels.

Private Function TwToPxX(ByVal Twips As Long) As Long
  TwToPxX = ((Twips + (Screen.TwipsPerPixelX \ 2)) \ Screen.TwipsPerPixelX)
End Function

Private Function TwToPxY(ByVal Twips As Long) As Long
  TwToPxY = ((Twips + (Screen.TwipsPerPixelY \ 2)) \ Screen.TwipsPerPixelY)
End Function

'The rectangle in pixels, right and bottom outside it.
Private Sub GetPxRect(X1 As Long, Y1 As Long, X2 As Long, Y2 As Long, r As RECT)
  r.Left = TwToPxX(X1)
  r.Top = TwToPxY(Y1)
  r.Right = (TwToPxX(X2) + 1)
  r.Bottom = (TwToPxY(Y2) + 1)
End Sub

Private Sub FillPx(r As RECT, ByVal Color As Long)
  If (r.Right <= r.Left) Or (r.Bottom <= r.Top) Then Exit Sub
  UserControl.Line ((r.Left * Screen.TwipsPerPixelX), (r.Top * Screen.TwipsPerPixelY))-(((r.Right - 1) * Screen.TwipsPerPixelX), ((r.Bottom - 1) * Screen.TwipsPerPixelY)), Color, BF
End Sub

Private Sub FramePx(r As RECT, ByVal Color As Long)
  If (r.Right <= r.Left) Or (r.Bottom <= r.Top) Then Exit Sub
  UserControl.Line ((r.Left * Screen.TwipsPerPixelX), (r.Top * Screen.TwipsPerPixelY))-(((r.Right - 1) * Screen.TwipsPerPixelX), ((r.Bottom - 1) * Screen.TwipsPerPixelY)), Color, B
End Sub

Private Sub FillTw(X1 As Long, Y1 As Long, X2 As Long, Y2 As Long, ByVal Color As Long)
  Dim r As RECT
  GetPxRect X1, Y1, X2, Y2, r
  FillPx r, Color
End Sub

Private Sub FrameTw(X1 As Long, Y1 As Long, X2 As Long, Y2 As Long, ByVal Color As Long)
  Dim r As RECT
  GetPxRect X1, Y1, X2, Y2, r
  FramePx r, Color
End Sub

'Text with its top-left corner at a pixel, in the font selected last.
Private Sub PrintPx(ByVal X As Long, ByVal Y As Long, Text As String, ByVal Color As Long)
  UserControl.ForeColor = Color
  UserControl.CurrentX = (X * Screen.TwipsPerPixelX)
  UserControl.CurrentY = (Y * Screen.TwipsPerPixelY)
  UserControl.Print Text;
End Sub

'Size of Text in pixels; selects the font.
Private Function TextSizePx(Text As String, ByVal FontIndex As ViewFont) As POINTAPI
  SelectViewFont FontIndex
  TextSizePx.X = CLng(UserControl.TextWidth(Text) / Screen.TwipsPerPixelX)
  TextSizePx.Y = CLng(UserControl.TextHeight(Text) / Screen.TwipsPerPixelY)
End Function

Private Sub SelectViewFont(ByVal FontIndex As ViewFont)
  Dim i As Long
  If m_Fonts(vfTitle) Is Nothing Then
    For i = vfTitle To vfLoad
      Set m_Fonts(i) = New StdFont
      m_Fonts(i).Name = IIf((i = vfTitle), FONT_MAIN, FONT_SECONDARY)
      m_Fonts(i).Size = IIf((i = vfTitle), FONTSIZE_MAIN, FONTSIZE_SECONDARY)
      m_Fonts(i).Bold = (i <> vfLoad)
    Next
  End If
  Set UserControl.Font = m_Fonts(FontIndex)
End Sub

Public Sub UpdateView()
  Dim HadData As Boolean
  HadData = gHasData
  GetCPULoads
  If HadData = False Then Exit Sub 'The first read only starts the counters.
  AddHistorySample
  DrawCPURects
End Sub

Private Sub AddHistorySample()
  Dim i As Long
  If TotalCores < 1 Then Exit Sub
  For i = 0 To (TotalCores - 1)
    History((i * HISTORY_STORE) + HistHead) = CSng(CPULoad(i))
  Next
  HistHead = ((HistHead + 1) Mod HISTORY_STORE)
  If HistCount < HISTORY_STORE Then HistCount = (HistCount + 1)
End Sub

Private Sub ClearHistory()
  HistHead = 0
  HistCount = 0
End Sub

'Load of a logical processor (1-based) Age samples ago (0 = newest). Age must be below HistCount.
Private Function GetHistoryLoad(CPUIndex As Long, Age As Long) As Single
  GetHistoryLoad = History(((CPUIndex - 1) * HISTORY_STORE) + (((HistHead - 1) - Age + (HISTORY_STORE * 2)) Mod HISTORY_STORE))
End Function

Private Sub DrawBorderAndTitle()
  DrawBorder
  DrawTitle
End Sub

Private Sub DrawBorder()
  Dim cY As Long
  With UserControl
    cY = (Screen.TwipsPerPixelY * 10)
    FrameTw 0, cY, (.ScaleWidth - Screen.TwipsPerPixelX), (.ScaleHeight - Screen.TwipsPerPixelY), COLOR_OUTLINE
    FrameTw Screen.TwipsPerPixelX, (cY + Screen.TwipsPerPixelY), (.ScaleWidth - (Screen.TwipsPerPixelX * 2)), (.ScaleHeight - (Screen.TwipsPerPixelY * 2)), COLOR_OUTLINE
  End With
End Sub

Private Sub DrawTitle()
  SelectViewFont vfTitle
  PrintPx 10, 1, CPUVIEW_TITLE, COLOR_TEXT
End Sub

Private Sub DrawCPUName()
  Dim s As POINTAPI, t As POINTAPI
  t = TextSizePx(CPUVIEW_TITLE, vfTitle)
  s = TextSizePx(m_DisplayCPUName, vfCPUName)
  PrintPx (((UserControl.ScaleWidth \ Screen.TwipsPerPixelX) - s.X) \ 2), (t.Y + 2), m_DisplayCPUName, COLOR_TEXT
End Sub

'Where the bars may begin, below the title and the processor's name.
Private Function GetViewTop() As Long
  Dim s As POINTAPI, t As POINTAPI
  t = TextSizePx(CPUVIEW_TITLE, vfTitle)
  s = TextSizePx(m_DisplayCPUName, vfCPUName)
  GetViewTop = ((t.Y + s.Y + 3) * Screen.TwipsPerPixelY)
End Function

Private Sub DrawCPURects()
  Dim i As Long
  For i = 1 To TotalCores
    DrawCPURect i
  Next
End Sub

Private Sub DrawCPURect(ByVal RectIndex As Long)
  If (RectIndex <= 0 Or RectIndex > TotalCores) Then Exit Sub
  With cpuRECTs(RectIndex)
    FillTw .Left, .Top, .Right, .Bottom, GetCPUBackColor(RectIndex)
    If HistCount > 0 Then DrawCPUGraph RectIndex
    If m_AutoUpdate = True Then DrawCPULoadText RectIndex
    If CPUScript(RectIndex) = True Then DrawScriptTag RectIndex
    FrameTw .Left, .Top, .Right, .Bottom, GetCPUBorderColor(RectIndex)
    If CPUPinFailed(RectIndex) = True Then DrawPinFailEdge RectIndex
  End With
End Sub

'A processor that could not be used: an edge PINFAIL_EDGE_PX pixels wide in COLOR_PINFAIL, inside the bar, over
'its normal edge. A bar too small for all of it gets as many pixels as fit.
Private Sub DrawPinFailEdge(CPUIndex As Long)
  Dim r As RECT, i As Long
  With cpuRECTs(CPUIndex)
    GetPxRect .Left, .Top, .Right, .Bottom, r
  End With
  For i = 1 To PINFAIL_EDGE_PX
    If ((r.Right - r.Left) < 3) Or ((r.Bottom - r.Top) < 3) Then Exit For
    FramePx r, COLOR_PINFAIL
    r.Left = (r.Left + 1)
    r.Top = (r.Top + 1)
    r.Right = (r.Right - 1)
    r.Bottom = (r.Bottom - 1)
  Next
End Sub

'Area graph of the load history inside the bar's frame: oldest sample left, newest right, one pixel
'column per sample. The newest sample gets its own 3-pixel column at the right in a brighter shade, one pixel apart.
Private Sub DrawCPUGraph(CPUIndex As Long)
  Dim r As RECT, gL As Long, gB As Long, gW As Long, gH As Long, nW As Long, hW As Long
  Dim n As Long, Age As Long, lvl As Single, colH As Long, colC As Long
  Dim runAge As Long, runW As Long, runH As Long, runC As Long
  Dim Shade As BarShade, NewShade As BarShade
  With cpuRECTs(CPUIndex)
    GetPxRect .Left, .Top, .Right, .Bottom, r
  End With
  gL = (r.Left + 1)
  gB = (r.Bottom - 1)
  gW = ((r.Right - 1) - gL)
  gH = (gB - (r.Top + 1))
  If (gW < 1 Or gH < 1) Then Exit Sub
  Shade = GetCPUShade(CPUIndex)
  If Shade = bsPressed Then
    NewShade = bsNormal
  Else
    NewShade = bsHover
  End If
  If gW >= GRAPH_MIN_PX Then
    nW = NEWEST_PX
    hW = (gW - (nW + 1))
  Else
    nW = gW
    hW = 0
  End If
  lvl = CSng(CPULoad(CPUIndex - 1))
  FillColumns ((gL + gW) - nW), nW, gB, GetLevelHeight(lvl, gH), GetLoadColor(lvl, NewShade)
  If hW < 1 Then Exit Sub
  'One pixel column per sample, no averaging: the sample before the newest is the rightmost history
  'column, older ones go left as far as the width (or the stored history) reaches.
  'Neighbouring columns of the same height and color are filled as one rectangle.
  n = (HistCount - 1)
  If n > hW Then n = hW
  For Age = 1 To n
    lvl = GetHistoryLoad(CPUIndex, Age)
    colH = GetLevelHeight(lvl, gH)
    colC = GetLoadColor(lvl, Shade)
    If (runW > 0 And colH = runH And colC = runC) Then
      runW = (runW + 1)
    Else
      If runW > 0 Then FillColumns (((gL + hW) - runAge) - (runW - 1)), runW, gB, runH, runC
      runAge = Age
      runW = 1
      runH = colH
      runC = colC
    End If
  Next
  If runW > 0 Then FillColumns (((gL + hW) - runAge) - (runW - 1)), runW, gB, runH, runC
End Sub

'Fills W pixel columns from X, H pixels high, standing on Bottom (exclusive).
Private Sub FillColumns(X As Long, W As Long, Bottom As Long, H As Long, Color As Long)
  Dim r As RECT
  If (W < 1 Or H < 1) Then Exit Sub
  r.Left = X
  r.Right = (X + W)
  r.Top = (Bottom - H)
  r.Bottom = Bottom
  FillPx r, Color
End Sub

'Height in pixels of a load level in a graph Height pixels high.
Private Function GetLevelHeight(ByVal Level As Single, ByVal Height As Long) As Long
  Dim h As Long
  h = Int(((Height * Level) / 100) + 0.5)
  If h > Height Then h = Height
  If h < 0 Then h = 0
  GetLevelHeight = h
End Function

Private Sub DrawCPULoadText(CPUIndex As Long)
  Dim t As String, s As POINTAPI, r As RECT, X As Long, Y As Long, dx As Long, dy As Long
  If HasLoadText = False Then Exit Sub
  t = (Int(CPULoad(CPUIndex - 1)) & "%")
  s = TextSizePx(t, vfLoad)
  With cpuRECTs(CPUIndex)
    GetPxRect .Left, .Top, .Right, .Bottom, r
  End With
  X = (r.Left + (((r.Right - 1 - r.Left) - s.X) \ 2))
  Y = (r.Bottom - 1 - (s.Y + 2))
  'A one-pixel black outline keeps the text readable on top of the graph.
  For dy = -1 To 1
    For dx = -1 To 1
      If (dx <> 0 Or dy <> 0) Then PrintPx (X + dx), (Y + dy), t, vbBlack
    Next
  Next
  PrintPx X, Y, t, COLOR_TEXT
End Sub

'A small blue tag with an "S" in the top right corner of a bar: this processor runs a user script.
'A bar too narrow for the letter gets a plain blue square.
Private Sub DrawScriptTag(CPUIndex As Long)
  Dim r As RECT, t As RECT, s As POINTAPI
  With cpuRECTs(CPUIndex)
    GetPxRect .Left, .Top, .Right, .Bottom, r
  End With
  s = TextSizePx("S", vfLoad)
  If ((r.Right - r.Left) >= (s.X + 10)) And ((r.Bottom - r.Top) >= (s.Y + 6)) Then
    t.Right = (r.Right - 2)
    t.Left = (t.Right - (s.X + 4))
    t.Top = (r.Top + 2)
    t.Bottom = (t.Top + s.Y)
    FillPx t, COLOR_SCRIPT_TAG
    PrintPx (t.Left + 2), t.Top, "S", vbWhite
  ElseIf ((r.Right - r.Left) >= 7) And ((r.Bottom - r.Top) >= 7) Then
    t.Right = (r.Right - 1)
    t.Left = (t.Right - 4)
    t.Top = (r.Top + 1)
    t.Bottom = (t.Top + 4)
    FillPx t, COLOR_SCRIPT_TAG
  End If
End Sub

Private Function GetCPUBorderColor(CPUIndex As Long) As Long
  If CPUHibernating(CPUIndex) = True Then
    GetCPUBorderColor = COLOR_YELLOW
  ElseIf CPUBusy(CPUIndex) = True Then
    GetCPUBorderColor = COLOR_TEXT
  Else
    GetCPUBorderColor = COLOR_OUTLINE_LIGHT
  End If
End Function

Private Function GetCPUShade(CPUIndex As Long) As BarShade
  If m_PressedIndex = CPUIndex Then
    GetCPUShade = bsPressed
  ElseIf m_HoverIndex = CPUIndex Then
    GetCPUShade = bsHover
  Else
    GetCPUShade = bsNormal
  End If
End Function

Private Function GetLoadColor(ByVal Level As Single, ByVal Shade As BarShade) As Long
  Select Case Level
    Case Is >= 90
      If Shade = bsPressed Then
        GetLoadColor = COLOR_RED_PRESSED
      ElseIf Shade = bsHover Then
        GetLoadColor = COLOR_RED_HOVER
      Else
        GetLoadColor = COLOR_RED
      End If
    Case Is >= 70
      If Shade = bsPressed Then
        GetLoadColor = COLOR_YELLOW_PRESSED
      ElseIf Shade = bsHover Then
        GetLoadColor = COLOR_YELLOW_HOVER
      Else
        GetLoadColor = COLOR_YELLOW
      End If
    Case Else
      If Shade = bsPressed Then
        GetLoadColor = COLOR_GREEN_PRESSED
      ElseIf Shade = bsHover Then
        GetLoadColor = COLOR_GREEN_HOVER
      Else
        GetLoadColor = COLOR_GREEN
      End If
  End Select
End Function

Private Function GetCPUBackColor(CPUIndex As Long) As Long
  If m_PressedIndex = CPUIndex Then
    GetCPUBackColor = COLOR_BUTTON_PRESSED
  Else
    If m_HoverIndex = CPUIndex Then
      GetCPUBackColor = COLOR_BUTTON_HOVER
    Else
      GetCPUBackColor = COLOR_BACKGROUND
    End If
  End If
End Function

Private Sub GetCPULoads()
  ReadCPULoads CPUInfo, TotalCores, (Not gHasData), CPULoad
  gHasData = True
End Sub

Private Sub ClearCPULoads()
  Dim i As Long
  For i = LBound(CPULoad) To UBound(CPULoad)
    CPULoad(i) = 0
  Next
End Sub

'Lays out packages (stacked vertically), the core tiles of each package in a grid, and the bars of
'each core's logical processors side by side inside its tile.
Private Sub SetCPURECTs()
  Dim p As Long, nPkg As Long, aX As Long, aY As Long, aW As Long, aH As Long, pH As Long
  If TotalCores < 1 Or CPUInfo.PhysicalCores < 1 Then Exit Sub
  nPkg = CPUInfo.Packages
  If nPkg < 1 Then nPkg = 1
  ReDim PackageRECTs(1 To nPkg) As RECT
  ReDim CoreRECTs(1 To CPUInfo.PhysicalCores) As RECT
  HasGroupLayout = True
  aX = (Screen.TwipsPerPixelX * KERNEL_PIXEL_INDENT)
  aY = GetViewTop()
  aW = (UserControl.ScaleWidth - (aX * 2))
  aH = (UserControl.ScaleHeight - (aY + (Screen.TwipsPerPixelY * KERNEL_PIXEL_INDENT)))
  pH = ((aH - ((nPkg - 1) * (Screen.TwipsPerPixelY * CORE_PIXEL_GAP))) \ nPkg)
  For p = 1 To nPkg
    LayoutPackage p, aX, (aY + ((p - 1) * (pH + (Screen.TwipsPerPixelY * CORE_PIXEL_GAP)))), aW, pH
  Next
  With cpuRECTs(1)
    HasLoadText = ((((.Right - .Left) \ Screen.TwipsPerPixelX) > 8) And (((.Bottom - .Top) \ Screen.TwipsPerPixelY) > 8))
  End With
End Sub

Private Sub LayoutPackage(Pkg As Long, X As Long, Y As Long, W As Long, H As Long)
  Dim cores() As Long, k As Long, c As Long, i As Long, b As Long, t As Long, n As Long
  Dim tpx As Long, tpy As Long, padX As Long, padY As Long, gapX As Long, gapY As Long
  Dim cpadX As Long, cpadY As Long, bgap As Long, nThreads As Long
  Dim innerX As Long, innerY As Long, innerW As Long, innerH As Long
  Dim cols As Long, rows As Long, cc As Long, rr As Long, cellW As Long, cellH As Long
  Dim barW As Long, barH As Long, bw As Long, bh As Long, score As Long, best As Long
  Dim gridW As Long, gridH As Long, offX As Long, startX As Long
  ReDim cores(1 To CPUInfo.PhysicalCores) As Long
  For c = 1 To CPUInfo.PhysicalCores
    If CPUInfo.CorePackage(c) = Pkg Then
      k = (k + 1)
      cores(k) = c
    End If
  Next
  If k = 0 Then Exit Sub
  tpx = Screen.TwipsPerPixelX: tpy = Screen.TwipsPerPixelY
  padX = (tpx * PACKAGE_PIXEL_PAD): padY = (tpy * PACKAGE_PIXEL_PAD)
  gapX = (tpx * CORE_PIXEL_GAP): gapY = (tpy * CORE_PIXEL_GAP)
  cpadX = (tpx * CORE_PIXEL_PAD): cpadY = (tpy * CORE_PIXEL_PAD)
  bgap = (tpx * BAR_PIXEL_GAP)
  nThreads = MaxThreadsPerCore
  If nThreads < 1 Then nThreads = 1
  innerX = (X + padX): innerY = (Y + padY)
  innerW = (W - (padX * 2)): innerH = (H - (padY * 2))

  If m_AutoSize = ViewAutoSize Then
    'Pick the column count that gives the largest bars, keeping a bar about twice as tall as wide.
    best = -1
    For cc = 1 To k
      rr = ((k + cc - 1) \ cc)
      cellW = ((innerW - ((cc - 1) * gapX)) \ cc)
      cellH = ((innerH - ((rr - 1) * gapY)) \ rr)
      bw = ((cellW - (cpadX * 2) - ((nThreads - 1) * bgap)) \ nThreads)
      bh = (cellH - (cpadY * 2))
      If (bw > 0 And bh > 0) Then
        score = bw
        If (bh \ 2) < score Then score = (bh \ 2)
        If score > best Then
          best = score
          cols = cc
          barW = bw
          barH = bh
        End If
      End If
    Next
    If best < 0 Then 'Too small to draw properly; keep the layout valid anyway.
      cols = k: barW = tpx: barH = tpy
    End If
  Else
    barW = (tpx * KERNEL_PIXEL_WIDTH)
    barH = (tpy * KERNEL_PIXEL_HEIGHT)
    cols = GetFixedColumns(k)
  End If

  cellW = ((nThreads * barW) + ((nThreads - 1) * bgap) + (cpadX * 2))
  cellH = (barH + (cpadY * 2))
  rows = ((k + cols - 1) \ cols)
  gridW = ((cols * cellW) + ((cols - 1) * gapX))
  gridH = ((rows * cellH) + ((rows - 1) * gapY))
  If m_AutoSize = ViewAutoSize Then offX = ((innerW - gridW) \ 2)
  If offX < 0 Then offX = 0

  For i = 1 To k
    c = cores(i)
    With CoreRECTs(c)
      .Left = (innerX + offX + (((i - 1) Mod cols) * (cellW + gapX)))
      .Top = (innerY + (((i - 1) \ cols) * (cellH + gapY)))
      .Right = (.Left + cellW)
      .Bottom = (.Top + cellH)
      n = CPUInfo.KernelsPerCore(c)
      startX = (.Left + cpadX + (((nThreads - n) * (barW + bgap)) \ 2)) 'Center cores with fewer threads.
      t = 0
      For b = 1 To TotalCores 'The worker slots of this core's logical processors.
        If CPUInfo.SlotCore(b) = c Then
          cpuRECTs(b).Left = (startX + (t * (barW + bgap)))
          cpuRECTs(b).Top = (.Top + cpadY)
          cpuRECTs(b).Right = (cpuRECTs(b).Left + barW)
          cpuRECTs(b).Bottom = (cpuRECTs(b).Top + barH)
          t = (t + 1)
        End If
      Next
    End With
  Next
  With PackageRECTs(Pkg)
    .Left = (innerX + offX - padX)
    .Top = Y
    .Right = (innerX + offX + gridW + padX)
    .Bottom = (innerY + gridH + padY)
  End With
End Sub

'Column count for the fixed-size modes: about twice as many columns as rows (the old layout rule).
Private Function GetFixedColumns(Count As Long) As Long
  Dim tCols As Long, tRows As Long, nCols As Long, nRows As Long
  nCols = Count
  nRows = 1
  Do
    tCols = (nCols / 2)
    tRows = (nRows * 2)
    If tRows > tCols Then Exit Do
    nCols = tCols
    nRows = tRows
  Loop
  If (nCols * nRows) < Count Then nCols = (nCols + 1)
  If nCols < 1 Then nCols = 1
  GetFixedColumns = nCols
End Function

Private Sub InitCPUInfo()
  GetCPUInfo
  SetCPURECTs
End Sub

Private Sub GetCPUInfo()
  Dim cCap As CPU_Capabilities, i As Long
  FillCPUInfo
  ReDim cpuRECTs(1 To TotalCores) As RECT
  ReDim CPULoad(TotalCores - 1) As Double
  ReDim History(0 To ((TotalCores * HISTORY_STORE) - 1)) As Single
  ReDim CPUBusy(1 To TotalCores) As Boolean
  ReDim CPUHibernating(1 To TotalCores) As Boolean
  ReDim CPUPinFailed(1 To TotalCores) As Boolean
  ReDim CPUScript(1 To TotalCores) As Boolean
  MaxThreadsPerCore = 1
  For i = 1 To CPUInfo.PhysicalCores
    If CPUInfo.KernelsPerCore(i) > MaxThreadsPerCore Then MaxThreadsPerCore = CPUInfo.KernelsPerCore(i)
  Next
  cCap = GetCPUCapabilities()
  m_DisplayCPUName = CPUInfo.Name & " (" & GetCPUTechString(cCap) & ")"
End Sub

Private Function GetCPUTechString(TechCapabilities As CPU_Capabilities) As String
  Select Case TechCapabilities
    Case CPU_Capabilities.ccFMA
      GetCPUTechString = "FMA/YMM"
    Case CPU_Capabilities.ccAVX_YMM
      GetCPUTechString = "AVX/YMM"
    Case CPU_Capabilities.ccAVX
      GetCPUTechString = "AVX"
    Case CPU_Capabilities.ccSSE2
      GetCPUTechString = "SSE2"
  End Select
End Function

Private Function GetCPURectsTotalSize() As POINTAPI
  Dim i As Long, w As Long, h As Long
  For i = 1 To TotalCores
    With cpuRECTs(i)
      If .Right > w Then w = .Right
      If .Bottom > h Then h = .Bottom
    End With
  Next
  If HasGroupLayout = True Then
    For i = LBound(PackageRECTs) To UBound(PackageRECTs)
      With PackageRECTs(i)
        If .Right > w Then w = .Right
        If .Bottom > h Then h = .Bottom
      End With
    Next
  End If
  With GetCPURectsTotalSize
    .X = w
    .Y = h
  End With
End Function

Private Sub SetFixedWindowSize()
  With GetCPURectsTotalSize
    FixedWindowSize.X = (.X + (Screen.TwipsPerPixelX * KERNEL_PIXEL_SPACING))
    FixedWindowSize.Y = (.Y + (Screen.TwipsPerPixelY * KERNEL_PIXEL_SPACING))
  End With
End Sub

Private Sub DoAutoSize()
  SetCPURECTs
  If m_AutoSize = FixedSize Then
    SetFixedWindowSize
    UserControl_Resize
  ElseIf m_AutoSize = ViewAutoSize Then
    Refresh
  End If
End Sub

Private Sub ShiftAutoUpdate()
  gHasData = False
  ClearCPULoads
  ClearHistory
  If m_AutoUpdate = True Then
    UpdateTimer.Interval = m_UpdateInterval
    UpdateTimer.Enabled = True
  Else
    UpdateTimer.Enabled = False
    DrawCPURects
  End If
End Sub

'Bar (1-based) at a point of the control in twips, 0 if none.
Private Function GetCPUIndexAt(ByVal X As Single, ByVal Y As Single) As Long
  Dim i As Long
  For i = 1 To TotalCores
    With cpuRECTs(i)
      If (X >= .Left) And (X <= .Right) And (Y >= .Top) And (Y <= .Bottom) Then
        GetCPUIndexAt = i
        Exit For
      End If
    End With
  Next
End Function

'--- The mouse ---

'While a button is held the control gets every mouse event, also from outside it, and MouseLeave comes only after the release.
Private Sub TrackHover(ByVal X As Single, ByVal Y As Single)
  Dim t As Long, n As Long
  n = GetCPUIndexAt(X, Y)
  If n = m_HoverIndex Then Exit Sub
  t = m_HoverIndex
  m_HoverIndex = n
  DrawCPURect t
  DrawCPURect n
End Sub

Private Sub PressDown(ByVal X As Single, ByVal Y As Single)
  'A press while the right-click menu is open, or the one that just closed it, does nothing here.
  If (m_MenuIsOpen = True) Or (Abs(PreciseMs() - m_MenuClosedAt) < MENU_CLICK_MS) Then Exit Sub
  If m_LastButton = vbRightButton Then
    m_RightIndex = GetCPUIndexAt(X, Y)
  ElseIf m_LastButton = vbLeftButton Then
    m_PressedIndex = GetCPUIndexAt(X, Y)
    DrawCPURect m_PressedIndex
  End If
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  m_LastButton = Button
  m_LastX = X
  m_LastY = Y
  PressDown X, Y
End Sub

'The second press of a double-click comes as DblClick, not as MouseDown.
Private Sub UserControl_DblClick()
  PressDown m_LastX, m_LastY
End Sub

Private Sub UserControl_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  m_LastX = X
  m_LastY = Y
  TrackHover X, Y
End Sub

Private Sub UserControl_MouseLeave()
  TrackHover -1, -1
End Sub

'A click counts when the button goes down and up on the same bar.
Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim i As Long
  If Button = vbRightButton Then
    i = m_RightIndex
    m_RightIndex = 0
    If (i > 0) And (GetCPUIndexAt(X, Y) = i) Then RaiseEvent RightClick(i)
  ElseIf Button = vbLeftButton Then
    i = m_PressedIndex
    m_PressedIndex = 0
    DrawCPURect i
    If (i > 0) And (GetCPUIndexAt(X, Y) = i) Then RaiseEvent Click(i)
  End If
End Sub

Private Sub UpdateTimer_Timer()
  UpdateView
End Sub

Private Sub UserControl_Initialize()
  InitCPUInfo
  SetFixedWindowSize
  ShiftAutoUpdate
End Sub

Private Sub UserControl_InitProperties()
  m_AutoUpdate = False
  m_UpdateInterval = CPU_UPDATE_INTERVAL
  m_AutoSize = CPUView_Autosize.ViewAutoSize
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  m_AutoUpdate = PropBag.ReadProperty(PROPNAME_AUTOUPDATE, False)
  m_UpdateInterval = PropBag.ReadProperty(PROPNAME_UPDATEINTERVAL, CPU_UPDATE_INTERVAL)
  m_AutoSize = PropBag.ReadProperty(PROPNAME_AUTOSIZE, CPUView_Autosize.ViewAutoSize)
  DoAutoSize
End Sub

Private Sub UserControl_Resize()
  If m_AutoSize = FixedSize Then
    If UserControl.ScaleWidth <> FixedWindowSize.X Then UserControl.Width = ((UserControl.Width - UserControl.ScaleWidth) + FixedWindowSize.X): Exit Sub
    If UserControl.ScaleHeight <> FixedWindowSize.Y Then UserControl.Height = ((UserControl.Height - UserControl.ScaleHeight) + FixedWindowSize.Y): Exit Sub
  ElseIf m_AutoSize = ViewAutoSize Then
    DoAutoSize
  End If
  Refresh
End Sub

Private Sub UserControl_Terminate()
  UpdateTimer.Enabled = False
  EndCPULoads
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  PropBag.WriteProperty PROPNAME_AUTOUPDATE, m_AutoUpdate, False
  PropBag.WriteProperty PROPNAME_UPDATEINTERVAL, m_UpdateInterval, CPU_UPDATE_INTERVAL
  PropBag.WriteProperty PROPNAME_AUTOSIZE, m_AutoSize, CPUView_Autosize.ViewAutoSize
End Sub

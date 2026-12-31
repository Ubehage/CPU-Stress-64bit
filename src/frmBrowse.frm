VERSION 5.00
Begin VB.Form frmBrowse
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   Caption         =   "CPU-Stress-64bit"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   10200
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   10200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtFolder
      Appearance      =   0  'Flat
      BackColor       =   &H00202020&
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   315
      Left            =   150
      TabIndex        =   1
      Top             =   150
      Width           =   6000
   End
   Begin CPUStress64.Button cmdUp
      Height          =   315
      Left            =   150
      TabIndex        =   2
      Top             =   150
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Up"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPUStress64.Button cmdHome
      Height          =   315
      Left            =   150
      TabIndex        =   3
      Top             =   150
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Home"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPUStress64.ListView lvItems
      Height          =   5400
      Left            =   150
      TabIndex        =   0
      Top             =   600
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   9525
   End
   Begin CPUStress64.CheckBox chkAll
      Height          =   285
      Left            =   150
      TabIndex        =   4
      Top             =   6150
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   503
      Caption         =   "All files"
   End
   Begin VB.TextBox txtName
      Appearance      =   0  'Flat
      BackColor       =   &H00202020&
      BeginProperty Font
         Name            =   "Consolas"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   315
      Left            =   150
      TabIndex        =   5
      Top             =   6150
      Width           =   6000
   End
   Begin CPUStress64.Button cmdNewFolder
      Height          =   315
      Left            =   150
      TabIndex        =   6
      Top             =   6600
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "New folder"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPUStress64.Button cmdOK
      Height          =   315
      Left            =   150
      TabIndex        =   7
      Top             =   6600
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Choose"
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin CPUStress64.Button cmdCancel
      Height          =   315
      Left            =   150
      TabIndex        =   8
      Top             =   6600
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Cancel"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmBrowse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The dialog that picks a script file to open or to save to (modDialogsLinux; Windows has its own dialogs).
'  - The folder box takes a typed path (Enter); a double-click or Enter on a folder goes into it, Backspace goes up.
'  - Only folders and scripts are listed; "All files" shows everything, hidden files too.
'  - The place is remembered while the program runs.

Private Type BROWSE_ITEM
  Name As String
  IsFolder As Boolean
  Size As Double
  Written As Date
End Type

Private Const MARGIN_PX As Long = 10
Private Const GAP_PX As Long = 6
Private Const ROW_PX As Long = 21
Private Const COL_NAME As Long = 0
Private Const COL_SIZE As Long = 1
Private Const COL_WRITTEN As Long = 2
Private Const COLS_FIXED_PX As Long = 260      'size and date

Dim m_ForSave As Boolean
Dim m_Folder As String
Dim m_Items() As BROWSE_ITEM
Dim m_Count As Long
Dim m_SortCol As Long
Dim m_SortUp As Boolean
Dim m_Chosen As String
Dim m_LastFolder As String      'where the dialog was last (kept when the form is unloaded)
Dim m_Note As String            'why something could not be done; shown at the bottom

'The full path that was chosen, "" = cancelled.
Friend Property Get Chosen() As String
  Chosen = m_Chosen
End Property

'StartFolder: the folder to begin in, "" for the last one. FileName: the name offered (ForSave).
Friend Sub Setup(ByVal ForSave As Boolean, StartFolder As String, FileName As String)
  m_ForSave = ForSave
  m_Chosen = ""
  m_SortUp = True
  Me.Caption = IIf(ForSave, "Save script", "Open script")
  SetWindowIcon Me.hWnd
  With lvItems
    .AddColumn "Name", 300
    .AddColumn "Size", 100, lvaRight
    .AddColumn "Changed", 150
    .HasIcons = True
    .MultiSelect = False
    .SortColumn = m_SortCol
    .SortAscending = m_SortUp
  End With
  txtName.Visible = ForSave
  txtName.Text = FileName
  cmdNewFolder.Visible = ForSave
  cmdOK.Caption = IIf(ForSave, "Save", "Open")
  If FolderExists(StartFolder) Then
    ShowFolder StartFolder
  ElseIf FolderExists(m_LastFolder) Then
    ShowFolder m_LastFolder
  Else
    ShowFolder HomeFolder()
  End If
  Form_Resize
End Sub

Private Function HomeFolder() As String
  HomeFolder = Environ$("HOME")
  If FolderExists(HomeFolder) = False Then HomeFolder = PATH_SEP
End Function

Private Function FolderExists(Path As String) As Boolean
  On Error Resume Next
  If Len(Path) > 0 Then FolderExists = ((GetAttr(Path) And vbDirectory) <> 0)
End Function

Private Function PathExists(Path As String) As Boolean
  Dim a As Long
  On Error Resume Next
  a = GetAttr(Path)
  PathExists = (Err.Number = 0)
End Function

Private Function JoinPath(Folder As String, FileName As String) As String
  If Right$(Folder, 1) = PATH_SEP Then JoinPath = (Folder & FileName) Else JoinPath = (Folder & PATH_SEP & FileName)
End Function

Private Function FolderAbove(Path As String) As String
  Dim k As Long
  k = InStrRev(Path, PATH_SEP)
  If k > 1 Then FolderAbove = Left$(Path, (k - 1)) Else FolderAbove = PATH_SEP
End Function

'A typed path as a full one: "~" is the home folder, a relative path starts at the folder shown; "." and ".." are taken out.
Private Function FullPath(ByVal Path As String) As String
  Dim p() As String, i As Long, r As String
  If (Path = "~") Or (Left$(Path, 2) = "~/") Then Path = (HomeFolder() & Mid$(Path, 2))
  If Left$(Path, 1) <> PATH_SEP Then Path = (m_Folder & PATH_SEP & Path)
  p = Split(Path, PATH_SEP)
  For i = 0 To UBound(p)
    Select Case p(i)
      Case "", "."
      Case ".."
        If Len(r) > 0 Then r = Left$(r, (InStrRev(r, PATH_SEP) - 1))
      Case Else
        r = (r & PATH_SEP & p(i))
    End Select
  Next
  If Len(r) = 0 Then r = PATH_SEP
  FullPath = r
End Function

'Lists a folder. When it can't be read the old one stays.
Private Sub ShowFolder(ByVal Path As String)
  Dim names As New Collection, n As String, v As Variant, it As BROWSE_ITEM, all As Boolean, old As String
  Path = FullPath(Path)
  old = CurDir$
  On Error Resume Next
  ChDir Path            'Refused for a folder that does not exist or may not be opened.
  If Err.Number = 0 Then ChDir old
  If Err.Number = 0 Then n = Dir$(JoinPath(Path, "*"), (vbDirectory Or vbHidden Or vbSystem Or vbReadOnly))
  If Err.Number <> 0 Then
    m_Note = (Path & ": " & Err.Description)
    On Error GoTo 0
    If (Len(m_Folder) = 0) And (Path <> PATH_SEP) Then
      ShowFolder PATH_SEP
    Else
      txtFolder.Text = m_Folder
      DrawNote
    End If
    Exit Sub
  End If
  Do While Len(n) > 0
    If (n <> ".") And (n <> "..") Then names.Add n
    n = Dir$()
  Loop
  m_Note = ""
  m_Folder = Path
  m_LastFolder = Path
  m_Count = 0
  all = (chkAll.Value = vbChecked)
  ReDim m_Items(0 To names.Count)
  For Each v In names
    it.Name = v
    n = JoinPath(Path, it.Name)
    it.IsFolder = FolderExists(n)
    If (all = True) Or ((Left$(it.Name, 1) <> ".") And ((it.IsFolder = True) Or (LCase$(Right$(it.Name, (Len(SCRIPT_EXTENSION) + 1))) = ("." & SCRIPT_EXTENSION)))) Then
      it.Size = 0
      it.Written = 0
      If it.IsFolder = False Then it.Size = FileLen(n)
      it.Written = FileDateTime(n)
      m_Items(m_Count) = it
      m_Count = (m_Count + 1)
    End If
  Next
  On Error GoTo 0
  txtFolder.Text = m_Folder
  If m_Count > 1 Then SortItems 0, (m_Count - 1)
  lvItems.EmptyText = IIf(all, "Nothing in here.", "No scripts in here.")
  lvItems.RowCount = m_Count
  lvItems.ClearSelection
  lvItems.TopRow = 0
  lvItems.Refresh
  UpdateButtons
  DrawNote
End Sub

'--- The list ---

'Folders first; then by the sorted column, and by name where that is equal.
Private Function Compare(A As BROWSE_ITEM, B As BROWSE_ITEM) As Long
  Dim r As Long
  If A.IsFolder <> B.IsFolder Then
    If A.IsFolder Then Compare = -1 Else Compare = 1
    Exit Function
  End If
  If m_SortCol = COL_SIZE Then
    r = Sgn(A.Size - B.Size)
  ElseIf m_SortCol = COL_WRITTEN Then
    If A.Written < B.Written Then r = -1 Else If A.Written > B.Written Then r = 1
  End If
  If r = 0 Then r = StrComp(A.Name, B.Name, vbTextCompare)
  If r = 0 Then r = StrComp(A.Name, B.Name, vbBinaryCompare)
  If m_SortUp Then Compare = r Else Compare = -r
End Function

Private Sub SortItems(ByVal First As Long, ByVal Last As Long)
  Dim i As Long, j As Long, p As BROWSE_ITEM, t As BROWSE_ITEM
  Do While First < Last
    i = First
    j = Last
    p = m_Items((First + Last) \ 2)
    Do While i <= j
      Do While Compare(m_Items(i), p) < 0
        i = (i + 1)
      Loop
      Do While Compare(m_Items(j), p) > 0
        j = (j - 1)
      Loop
      If i <= j Then
        t = m_Items(i)
        m_Items(i) = m_Items(j)
        m_Items(j) = t
        i = (i + 1)
        j = (j - 1)
      End If
    Loop
    'The shorter part first, so a long list needs little stack.
    If (j - First) < (Last - i) Then
      SortItems First, j
      First = i
    Else
      SortItems i, Last
      Last = j
    End If
  Loop
End Sub

Private Sub lvItems_GetCell(ByVal Row As Long, ByVal Column As Long, Text As String, Icon As Long)
  If (Row < 0) Or (Row >= m_Count) Then Exit Sub
  With m_Items(Row)
    Select Case Column
      Case COL_NAME
        Text = .Name
        Icon = SmallIconIndex(.Name, .IsFolder)
      Case COL_SIZE
        If .IsFolder = False Then Text = SizeText(.Size)
      Case COL_WRITTEN
        If .Written <> 0 Then Text = Format$(.Written, "yyyy-mm-dd hh:nn")
    End Select
  End With
End Sub

Private Function SizeText(ByVal Bytes As Double) As String
  If Bytes < 1024# Then
    SizeText = (Bytes & " B")
  ElseIf Bytes < 1048576# Then
    SizeText = (Format$((Bytes / 1024#), "0.0") & " KB")
  ElseIf Bytes < 1073741824# Then
    SizeText = (Format$((Bytes / 1048576#), "0.0") & " MB")
  Else
    SizeText = (Format$((Bytes / 1073741824#), "0.0") & " GB")
  End If
End Function

Private Sub lvItems_ColumnClick(ByVal Column As Long)
  If m_SortCol = Column Then
    m_SortUp = Not m_SortUp
  Else
    m_SortCol = Column
    m_SortUp = True
  End If
  lvItems.SortColumn = m_SortCol
  lvItems.SortAscending = m_SortUp
  lvItems.ClearSelection
  If m_Count > 1 Then SortItems 0, (m_Count - 1)
  lvItems.Refresh
  UpdateButtons
End Sub

Private Sub lvItems_SelectionChanged()
  Dim r As Long
  r = lvItems.NextSelected(-1)
  If (m_ForSave = True) And (r >= 0) Then
    If m_Items(r).IsFolder = False Then txtName.Text = m_Items(r).Name
  End If
  UpdateButtons
End Sub

Private Sub lvItems_ItemDblClick(ByVal Row As Long)
  OpenRow Row
End Sub

Private Sub lvItems_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      OpenRow lvItems.NextSelected(-1)
    Case vbKeyBack
      cmdUp_Click
  End Select
End Sub

'Goes into a folder, or chooses the file.
Private Sub OpenRow(ByVal Row As Long)
  If (Row < 0) Or (Row >= m_Count) Then Exit Sub
  If m_Items(Row).IsFolder Then
    ShowFolder JoinPath(m_Folder, m_Items(Row).Name)
  Else
    cmdOK_Click
  End If
End Sub

'--- Buttons ---

Private Sub UpdateButtons()
  Dim r As Long, ok As Boolean
  r = lvItems.NextSelected(-1)
  If m_ForSave = True Then
    ok = (Len(Trim$(txtName.Text)) > 0)
  ElseIf r >= 0 Then
    ok = (m_Items(r).IsFolder = False)
  End If
  cmdOK.Enabled = ok
  cmdUp.Enabled = (m_Folder <> PATH_SEP)
End Sub

Private Sub cmdOK_Click()
  Dim p As String
  If cmdOK.Enabled = False Then Exit Sub
  If m_ForSave = False Then
    m_Chosen = JoinPath(m_Folder, m_Items(lvItems.NextSelected(-1)).Name)
    Me.Hide
    Exit Sub
  End If
  p = FullPath(Trim$(txtName.Text))
  If FolderExists(p) Then
    ShowFolder p
    Exit Sub
  End If
  If FolderExists(FolderAbove(p)) = False Then
    m_Note = (FolderAbove(p) & ": there is no such folder.")
    DrawNote
    Exit Sub
  End If
  If InStr(Mid$(p, (InStrRev(p, PATH_SEP) + 1)), ".") = 0 Then p = (p & "." & SCRIPT_EXTENSION)
  If PathExists(p) Then
    If MsgBox(ScriptFileTitle(p) & " already exists." & vbCrLf & "Do you want to replace it?", vbYesNo Or vbExclamation, "Save script") <> vbYes Then Exit Sub
  End If
  m_Chosen = p
  Me.Hide
End Sub

Private Sub cmdCancel_Click()
  m_Chosen = ""
  Me.Hide
End Sub

Private Sub cmdUp_Click()
  Dim old As String, i As Long
  If m_Folder = PATH_SEP Then Exit Sub
  old = Mid$(m_Folder, (InStrRev(m_Folder, PATH_SEP) + 1))
  ShowFolder FolderAbove(m_Folder)
  'The folder it came from is selected.
  For i = 0 To (m_Count - 1)
    If m_Items(i).IsFolder And (m_Items(i).Name = old) Then
      lvItems.Selected(i) = True
      lvItems.FocusRow = i
      lvItems.EnsureVisible i
      Exit For
    End If
  Next
  UpdateButtons
End Sub

Private Sub cmdHome_Click()
  ShowFolder HomeFolder()
End Sub

Private Sub chkAll_Click()
  ShowFolder m_Folder
End Sub

Private Sub cmdNewFolder_Click()
  Dim n As String, p As String, i As Long
  n = "New folder"
  i = 1
  Do While PathExists(JoinPath(m_Folder, n))
    i = (i + 1)
    n = ("New folder " & i)
  Loop
  n = Trim$(InputBox("The name of the new folder:", "CPU-Stress-64bit", n))
  If Len(n) = 0 Then Exit Sub
  p = JoinPath(m_Folder, n)
  On Error Resume Next
  If InStr(n, PATH_SEP) = 0 Then MkDir p Else Err.Raise 76
  If Err.Number = 0 Then
    On Error GoTo 0
    ShowFolder p
  Else
    m_Note = (p & ": " & Err.Description)
    DrawNote
  End If
End Sub

Private Sub txtName_Change()
  UpdateButtons
End Sub

Private Sub txtFolder_KeyPress(KeyAscii As Integer)
  If KeyAscii <> vbKeyReturn Then Exit Sub
  KeyAscii = 0
  ShowFolder Trim$(txtFolder.Text)
End Sub

Private Sub txtName_KeyPress(KeyAscii As Integer)
  If KeyAscii <> vbKeyReturn Then Exit Sub
  KeyAscii = 0
  cmdOK_Click
End Sub

'--- The window ---

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyEscape Then
    KeyCode = 0
    cmdCancel_Click
  End If
End Sub

Private Sub Form_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
  lvItems.Wheel Delta
End Sub

Private Sub Form_Activate()
  On Error Resume Next
  If m_ForSave = True Then txtName.SetFocus Else lvItems.SetFocus
  On Error GoTo 0
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    cmdCancel_Click
  End If
End Sub

'Everything keeps its place at the edges; the list takes the rest.
Private Sub Form_Resize()
  Dim pX As Long, pY As Long, w As Long, h As Long, y As Long, b As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  w = (Me.ScaleWidth \ pX)
  h = (Me.ScaleHeight \ pY)
  If w < 480 Then w = 480
  If h < 260 Then h = 260
  cmdHome.Move ((w - MARGIN_PX - 60) * pX), (MARGIN_PX * pY), (60 * pX), (ROW_PX * pY)
  cmdUp.Move ((w - MARGIN_PX - 60 - GAP_PX - 50) * pX), (MARGIN_PX * pY), (50 * pX), (ROW_PX * pY)
  txtFolder.Move (MARGIN_PX * pX), (MARGIN_PX * pY), ((w - (2 * MARGIN_PX) - 116 - GAP_PX) * pX), (ROW_PX * pY)
  b = (h - MARGIN_PX - 32)
  cmdNewFolder.Move (MARGIN_PX * pX), (b * pY), (110 * pX), (32 * pY)
  cmdCancel.Move ((w - MARGIN_PX - 110) * pX), (b * pY), (110 * pX), (32 * pY)
  cmdOK.Move ((w - MARGIN_PX - 110 - GAP_PX - 140) * pX), (b * pY), (140 * pX), (32 * pY)
  b = (b - GAP_PX - ROW_PX)
  chkAll.Move (MARGIN_PX * pX), (b * pY)
  y = (MARGIN_PX + 150)
  txtName.Move (y * pX), (b * pY), ((w - MARGIN_PX - y) * pX), (ROW_PX * pY)
  y = (MARGIN_PX + ROW_PX + GAP_PX)
  lvItems.Move (MARGIN_PX * pX), (y * pY), ((w - (2 * MARGIN_PX)) * pX), ((b - GAP_PX - y) * pY)
  If lvItems.ColumnCount > 0 Then lvItems.ColumnWidth(COL_NAME) = ((w - (2 * MARGIN_PX)) - COLS_FIXED_PX - 20)
  DrawNote
End Sub

'Why something could not be done, between the buttons.
Private Sub DrawNote()
  Dim f As StdFont, w As Long, h As Long
  w = (Me.ScaleWidth \ Screen.TwipsPerPixelX)
  h = (Me.ScaleHeight \ Screen.TwipsPerPixelY)
  Set f = New StdFont
  f.Name = "Consolas"
  f.Size = 9
  Me.Cls
  PaintLine Me, m_Note, (MARGIN_PX + 110 + GAP_PX), (h - MARGIN_PX - 32), (w - MARGIN_PX - 110 - (2 * GAP_PX) - 140), (h - MARGIN_PX), f, COLOR_YELLOW, , True
End Sub

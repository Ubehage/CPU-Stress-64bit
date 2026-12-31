Attribute VB_Name = "modWindowLinux"
Option Explicit

'What the program's windows need beyond VB's own forms, on Linux; the same public procedures as modWindow.bas (Windows).
'A form's hWnd is its X window. This module talks to the X server over a connection of its own, and asks the window manager
'as a taskbar or another tool would.

Private Const CLIENT_MESSAGE As Long = 33
Private Const TO_MANAGER As Long = &H180000     'SubstructureNotify, SubstructureRedirect
Private Const STATE_REMOVE As Long = 0
Private Const STATE_ADD As Long = 1

Private Declare Function XOpenDisplay Lib "libX11.so.6" (ByVal Name As LongPtr) As LongPtr
Private Declare Function XDefaultRootWindow Lib "libX11.so.6" (ByVal Dpy As LongPtr) As LongPtr
Private Declare Function XDefaultScreen Lib "libX11.so.6" (ByVal Dpy As LongPtr) As Long
Private Declare Function XDisplayWidth Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal ScreenNumber As Long) As Long
Private Declare Function XDisplayHeight Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal ScreenNumber As Long) As Long
Private Declare Function XInternAtom Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Name As String, ByVal OnlyIfExists As Long) As LongPtr
Private Declare Function XSendEvent Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, ByVal Propagate As Long, ByVal Mask As LongPtr, ByVal Ev As LongPtr) As Long
Private Declare Function XSync Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Discard As Long) As Long
Private Declare Function XQueryPointer Lib "libX11.so.6" (ByVal Dpy As LongPtr, ByVal Window As LongPtr, Root As LongPtr, Child As LongPtr, RootX As Long, RootY As Long, WinX As Long, WinY As Long, Mask As Long) As Long

Dim m_Dpy As LongPtr
Dim m_Root As LongPtr

Private Function HasDisplay() As Boolean
  If m_Dpy = 0 Then
    m_Dpy = XOpenDisplay(0)
    If m_Dpy <> 0 Then m_Root = XDefaultRootWindow(m_Dpy)
  End If
  HasDisplay = (m_Dpy <> 0)
End Function

'Asks the window manager for something about Window.
Private Sub Ask(ByVal Window As LongPtr, What As String, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong)
  Dim e(0 To 23) As LongLong
  e(0) = CLIENT_MESSAGE
  e(4) = Window
  e(5) = XInternAtom(m_Dpy, What, 0)
  e(6) = 32
  e(7) = A
  e(8) = B
  e(9) = C
  e(10) = D
  Call XSendEvent(m_Dpy, m_Root, 0, TO_MANAGER, VarPtr(e(0)))
  Call XSync(m_Dpy, 0)
End Sub

'The program's icon: the windows have the icon of the project already.
Public Sub SetWindowIcon(ByVal hWnd As LongPtr)
End Sub

'Only works for a window that is shown: the window manager doesn't know the others.
Public Sub WindowOnTop(ByVal hWnd As LongPtr, ByVal OnTop As Boolean)
  If HasDisplay() = False Then Exit Sub
  Ask hWnd, "_NET_WM_STATE", IIf(OnTop, STATE_ADD, STATE_REMOVE), XInternAtom(m_Dpy, "_NET_WM_STATE_ABOVE", 0), 0, 1
End Sub

'(2: asked for by the user, through another window than this one.)
Public Sub WindowToFront(ByVal hWnd As LongPtr)
  If HasDisplay() Then Ask hWnd, "_NET_ACTIVE_WINDOW", 2, 0, 0, 0
End Sub

'The cursor on the screen, pixels.
Public Sub ReadCursorPos(p As POINTAPI)
  Dim r As LongPtr, c As LongPtr, x As Long, y As Long, m As Long
  If HasDisplay() Then Call XQueryPointer(m_Dpy, m_Root, r, c, p.X, p.Y, x, y, m)
End Sub

'All monitors together, pixels.
Public Sub ReadScreenRect(r As RECT)
  If HasDisplay() = False Then Exit Sub
  r.Left = 0
  r.Top = 0
  r.Right = XDisplayWidth(m_Dpy, XDefaultScreen(m_Dpy))
  r.Bottom = XDisplayHeight(m_Dpy, XDefaultScreen(m_Dpy))
End Sub

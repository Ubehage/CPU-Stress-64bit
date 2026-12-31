Attribute VB_Name = "modWindow"
Option Explicit

'What the program's windows need from Windows beyond VB's own forms. The Linux version has a module with the same
'public procedures (modWindowLinux.bas); the forms call only these.

Private Const WM_SETICON As Long = &H80
Private Const ICON_SMALL As Long = 0
Private Const ICON_BIG As Long = 1
Private Const IMAGE_ICON As Long = 1
Private Const HWND_TOPMOST As Long = -1
Private Const HWND_NOTOPMOST As Long = -2
Private Const SWP_KEEP As Long = &H13           'SWP_NOSIZE, SWP_NOMOVE, SWP_NOACTIVATE
Private Const SM_XVIRTUALSCREEN As Long = 76
Private Const SM_YVIRTUALSCREEN As Long = 77
Private Const SM_CXVIRTUALSCREEN As Long = 78
Private Const SM_CYVIRTUALSCREEN As Long = 79

Private Declare Function LoadImageW Lib "user32" (ByVal hInst As LongPtr, ByVal lpszName As LongPtr, ByVal uType As Long, ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal fuLoad As Long) As LongPtr
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cX As Long, ByVal cY As Long, ByVal wFlags As Long) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long

'The program's icon (the EXE's first icon) in the title bar and the taskbar.
Public Sub SetWindowIcon(ByVal hWnd As LongPtr)
  Dim h As LongPtr
  h = LoadImageW(App.hInstance, 1, IMAGE_ICON, 16, 16, 0)
  If h <> 0 Then Call SendMessageW(hWnd, WM_SETICON, ICON_SMALL, h)
  h = LoadImageW(App.hInstance, 1, IMAGE_ICON, 32, 32, 0)
  If h <> 0 Then Call SendMessageW(hWnd, WM_SETICON, ICON_BIG, h)
End Sub

'Only works for a window that is shown (Linux).
Public Sub WindowOnTop(ByVal hWnd As LongPtr, ByVal OnTop As Boolean)
  Call SetWindowPos(hWnd, IIf(OnTop, HWND_TOPMOST, HWND_NOTOPMOST), 0, 0, 0, 0, SWP_KEEP)
End Sub

Public Sub WindowToFront(ByVal hWnd As LongPtr)
  Call SetForegroundWindow(hWnd)
End Sub

'The cursor on the screen, pixels.
Public Sub ReadCursorPos(p As POINTAPI)
  Call GetCursorPos(p)
End Sub

'All monitors together, pixels.
Public Sub ReadScreenRect(r As RECT)
  r.Left = GetSystemMetrics(SM_XVIRTUALSCREEN)
  r.Top = GetSystemMetrics(SM_YVIRTUALSCREEN)
  r.Right = (r.Left + GetSystemMetrics(SM_CXVIRTUALSCREEN))
  r.Bottom = (r.Top + GetSystemMetrics(SM_CYVIRTUALSCREEN))
End Sub

Attribute VB_Name = "modDialogsLinux"
Option Explicit

'The dialog that asks for a script file, on Linux; the same public procedure as modDialogs.bas (Windows). Linux has no
'dialogs that are always there, so the program has its own (frmBrowse), and draws its own two icons.

Private Const ICON_FILE As Long = 0
Private Const ICON_FOLDER As Long = 1

'Shows the open or save dialog for a script file. Returns the chosen path, "" = cancelled.
Public Function ScriptAskFileName(Owner As Form, ByVal ForSave As Boolean, InitialName As String) As String
  Dim k As Long, folder As String
  k = InStrRev(InitialName, PATH_SEP)
  If k > 0 Then folder = Left$(InitialName, k)
  Load frmBrowse
  frmBrowse.Setup ForSave, folder, Mid$(InitialName, (k + 1))
  frmBrowse.Show vbModal, Owner
  ScriptAskFileName = frmBrowse.Chosen
  Unload frmBrowse
End Function

'Draws icon Icon (SmallIconIndex), 16 x 16, at (X, Y) in pixels on a form or user control with AutoRedraw.
Public Sub DrawSmallIcon(Canvas As Object, ByVal Icon As Long, ByVal X As Long, ByVal Y As Long)
  If Icon = ICON_FOLDER Then
    Box Canvas, (X + 1), (Y + 2), (X + 6), (Y + 4), COLOR_YELLOW_PRESSED
    Box Canvas, (X + 1), (Y + 4), (X + 14), (Y + 13), COLOR_YELLOW_PRESSED
    Box Canvas, (X + 2), (Y + 6), (X + 13), (Y + 12), COLOR_YELLOW
  Else
    Box Canvas, (X + 3), (Y + 1), (X + 12), (Y + 14), COLOR_TEXT_DISABLED
    Box Canvas, (X + 4), (Y + 2), (X + 11), (Y + 13), COLOR_TEXT
    Box Canvas, (X + 6), (Y + 5), (X + 9), (Y + 5), COLOR_TEXT_DISABLED
    Box Canvas, (X + 6), (Y + 7), (X + 9), (Y + 7), COLOR_TEXT_DISABLED
    Box Canvas, (X + 6), (Y + 9), (X + 9), (Y + 9), COLOR_TEXT_DISABLED
  End If
End Sub

'A filled box in pixels, inclusive.
Private Sub Box(Canvas As Object, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  Canvas.Line ((X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY))-((X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY)), Color, BF
End Sub

Public Function SmallIconIndex(Path As String, ByVal IsFolder As Boolean) As Long
  If IsFolder Then SmallIconIndex = ICON_FOLDER Else SmallIconIndex = ICON_FILE
End Function

Attribute VB_Name = "modDialogs"
Option Explicit

'The dialog that asks for a script file, on Windows. The Linux version has a module with the same public procedure
'(modDialogsLinux.bas).

Private Const OFN_OVERWRITEPROMPT As Long = &H2&
Private Const OFN_HIDEREADONLY As Long = &H4&
Private Const OFN_PATHMUSTEXIST As Long = &H800&
Private Const OFN_FILEMUSTEXIST As Long = &H1000&
Private Const OFN_EXPLORER As Long = &H80000
Private Const NAME_ROOM As Long = 4096

Private Type OPENFILENAME
  lStructSize As Long
  hwndOwner As LongPtr
  hInstance As LongPtr
  lpstrFilter As LongPtr
  lpstrCustomFilter As LongPtr
  nMaxCustFilter As Long
  nFilterIndex As Long
  lpstrFile As LongPtr
  nMaxFile As Long
  lpstrFileTitle As LongPtr
  nMaxFileTitle As Long
  lpstrInitialDir As LongPtr
  lpstrTitle As LongPtr
  Flags As Long
  nFileOffset As Integer
  nFileExtension As Integer
  lpstrDefExt As LongPtr
  lCustData As LongPtr
  lpfnHook As LongPtr
  lpTemplateName As LongPtr
  pvReserved As LongPtr
  dwReserved As Long
  FlagsEx As Long
End Type

Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (pOpenfilename As OPENFILENAME) As Long
Private Declare Function GetSaveFileNameW Lib "comdlg32.dll" (pOpenfilename As OPENFILENAME) As Long

'Shows the open or save dialog for a script file. Returns the chosen path, "" = cancelled.
Public Function ScriptAskFileName(Owner As Form, ByVal ForSave As Boolean, InitialName As String) As String
  Dim ofn As OPENFILENAME, r As Long, filter As String, file As String, title As String, ext As String
  filter = ("CPU-Stress scripts (*." & SCRIPT_EXTENSION & ")" & vbNullChar & "*." & SCRIPT_EXTENSION & vbNullChar & _
            "All files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  file = (InitialName & String$(NAME_ROOM, vbNullChar))
  ext = SCRIPT_EXTENSION
  title = IIf(ForSave, "Save script", "Open script")
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = Owner.hWnd
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(file)
    .nMaxFile = NAME_ROOM
    .lpstrDefExt = StrPtr(ext)
    .lpstrTitle = StrPtr(title)
    .Flags = (OFN_EXPLORER Or OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST Or IIf(ForSave, OFN_OVERWRITEPROMPT, OFN_FILEMUSTEXIST))
  End With
  If ForSave = True Then r = GetSaveFileNameW(ofn) Else r = GetOpenFileNameW(ofn)
  If r <> 0 Then ScriptAskFileName = Left$(file, (InStr(file, vbNullChar) - 1))
End Function

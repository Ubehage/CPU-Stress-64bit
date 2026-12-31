Attribute VB_Name = "modMain"
Option Explicit

Private Const CMD_SEP_COMMAND As String = ";"
Private Const CMD_SEP_VALUE As String = ":"
Private Const CMD_RUN As String = "uigbfhs"
Private Const CMD_INDEX As String = "uygbrf"

Global Const SETTINGS_APPNAME As String = "UbesCPUStress"
Global Const SETTINGS_SECTION As String = "Settings"
Global Const SETTINGS_ONTOP As String = "OnTop"
Global Const SETTINGS_LIVEUPDATE As String = "LiveUpdate"
Global Const SETTINGS_UPDATEINTERVAL As String = "UpdateInterval"
Global Const SETTINGS_LEFT As String = "WindowLeft"
Global Const SETTINGS_TOP As String = "WindowTop"
Global Const SETTINGS_WIDTH As String = "WindowWidth"
Global Const SETTINGS_HEIGHT As String = "WindowHeight"

Global Const APP_NAME As String = "Ubehage's CPU-Stress-64bit (v%vma.%vmi.%vre)"

Global Const FONT_MAIN As String = "Segoe UI"
Global Const FONT_SECONDARY As String = "Consolas"
Global Const FONTSIZE_MAIN As Integer = 11
Global Const FONTSIZE_SECONDARY As Integer = 9

Global Const COLOR_BACKGROUND As Long = 2105376
Global Const COLOR_CONTROLS As Long = 2763306
Global Const COLOR_BUTTON_HOVER As Long = 3684408
Global Const COLOR_BUTTON_PRESSED As Long = 3289650
Global Const COLOR_BACKGROUND_DISABLED As Long = 5263440

Global Const COLOR_TEXT As Long = 14737632
Global Const COLOR_TEXT_HOVER As Long = 15790320
Global Const COLOR_TEXT_DISABLED As Long = 7895160
Global Const COLOR_TEXT_ONGREEN As Long = 15463654
Global Const COLOR_TEXT_ONRED As Long = 15395579
Global Const COLOR_TEXT_DISABLED_ONGREEN As Long = 12571832 '#B8D4BF (T8.1)
Global Const COLOR_TEXT_DISABLED_ONRED As Long = 11053264 '#D0A8A8 (T8.1)

Global Const COLOR_GREEN As Long = 5023791
Global Const COLOR_GREEN_HOVER As Long = 6339651
Global Const COLOR_GREEN_PRESSED As Long = 4033061
Global Const COLOR_GREEN_DISABLED As Long = 6455130
Global Const COLOR_YELLOW As Long = 4965861
Global Const COLOR_YELLOW_HOVER As Long = 6673645
Global Const COLOR_YELLOW_PRESSED As Long = 3710156
Global Const COLOR_YELLOW_DISABLED As Long = 7112080
Global Const COLOR_RED As Long = 4539862
Global Const COLOR_RED_HOVER As Long = 6513642
Global Const COLOR_RED_PRESSED As Long = 3223992
Global Const COLOR_RED_DISABLED As Long = 6776730
Global Const COLOR_SCRIPT_TAG As Long = &HD07F2F  'Blue tag on a processor that runs a user script.
Global Const COLOR_PINFAIL As Long = 14696672  '#E040E0 magenta edge, 2 s, on a processor whose worker could not be pinned (owner, T10.4).
Global Const COLOR_OUTLINE As Long = 3815994
Global Const COLOR_OUTLINE_LIGHT As Long = 7368816

Public Enum XorY_Enum
  xyX = &H1
  xyY = &H2
End Enum

Private Enum Start_Code
  scNone = &H0
  scMainWindow = &H1
  scStressWorker = &H2
End Enum

Dim DoRun As Boolean

Global ChangedByCode As Boolean

Global ScriptEditorLoaded As Boolean  'frmScript is loaded (asking the form itself would load it).
Global MenuFormLoaded As Boolean      'frmMenu is loaded.

Sub Main()
  Select Case Start()
    Case Start_Code.scMainWindow
      Load frmMain
      frmMain.SetForm
    Case Start_Code.scStressWorker
      RunWorker
  End Select
End Sub

Private Function Start() As Start_Code
  Call ReadCommandLine(Command)
  If DoRun <> (SharedMemOffset <> 0) Then
    MsgBox "Invalid command parameters!" & vbCrLf & "This program will now exit.", vbOKOnly Or vbInformation, "Invalid command parameters"
    Exit Function
  End If
  'A worker only opens the memory the main window made. If it is gone, the main window is too.
  If OpenSharedMemory(Not DoRun) = False Then
    If DoRun = False Then MsgBox "Could not open shared memory!" & vbCrLf & "This program cannot continue.", vbOKOnly Or vbCritical, "Error opening shared memory"
    Exit Function
  End If
  If DoRun = True Then
    Start = scStressWorker
  Else
    If ClaimMainSlot() = False Then
      MsgBox "You can only run one instance of this program!", vbOKOnly Or vbInformation, GetApplicationName
      CloseSharedMemory
      Exit Function
    End If
    Call ClearAllSharedScripts  'No user script is active until the user chooses one.
    Start = scMainWindow
  End If
End Function

Private Sub ReadCommandLine(CommandLine As String)
  Dim i As Long, cArr() As String, c As String, v As String, vArr() As String
  cArr() = Split(CommandLine, CMD_SEP_COMMAND)
  For i = LBound(cArr) To UBound(cArr)
    c = cArr(i)
    vArr = Split(c, CMD_SEP_VALUE)
    If UBound(vArr) = 1 Then
      c = vArr(0)
      v = vArr(1)
    End If
    Select Case c
      Case CMD_RUN
        DoRun = True
      Case CMD_INDEX
        If (Val(v) >= 1) And (Val(v) <= SHAREDMEM_LAST_SLOT) Then SharedMemOffset = CLng(Val(v))
    End Select
  Next
End Sub

Private Function GetNewCommandLineParameters(CPUIndex As Long) As String
  GetNewCommandLineParameters = CMD_RUN & CMD_SEP_COMMAND & _
                                CMD_INDEX & CMD_SEP_VALUE & CStr(CPUIndex)
End Function

'Starts the worker of slot Index.
Public Sub LaunchNewStresser(ByVal Index As Long)
  Dim pid As Long, errNo As Long
  Call ReadFromSharedMemory(False, Index)
  With SharedMemory.Instances(Index)
    .mProcessID = -1
    .mAssignedCore = Index
    .mCommand = MEMMSG_RUNSTRESS
    .mStatus = 0
  End With
  Call WriteToSharedMemory(False, Index)
  Do
    pid = StartOwnProgram(GetNewCommandLineParameters(Index), errNo)
    If pid <> 0 Then
      SetStartedProcess Index, pid
      Exit Sub
    End If
    If MsgBox("There was an error trying to launch a new process." & vbCrLf & "System error " & errNo & ".", vbRetryCancel Or vbCritical, "Error - " & GetApplicationName) <> vbRetry Then Exit Do
  Loop
  ClearSharedMemoryIndex Index
End Sub

Public Function GetApplicationName() As String
  GetApplicationName = Replace$(Replace$(Replace$(APP_NAME, "%vma", CStr(App.Major)), "%vmi", CStr(App.Minor)), "%vre", CStr(App.Revision))
End Function

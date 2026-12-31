Attribute VB_Name = "modScripts"
Option Explicit

'The main window's list of loaded user scripts. Each loaded script sits in one entry of the script
'library in the shared memory (modSharedMemory); a logical processor (slot) runs the entry it has been
'assigned, or the built-in stress code. The script editor and the right-click menu of the CPU view
'both work through this module.

Global Const SCRIPT_EXTENSION As String = "ucs"

Private Type SCRIPT_ITEM
  Used As Boolean
  Key As String     'Full path (lower-case where the system ignores case) of the script's file; "" = the editor's script that has no file yet.
  Title As String   'What the user sees: the file name without its folder.
End Type

Dim Items(1 To 16) As SCRIPT_ITEM   '1 To SHAREDSCRIPT_ENTRIES

'--- Files ---

'Reads a script file. Line ends become CR+LF (a text box needs them; the assembler takes any).
Public Function ScriptReadFile(FileName As String, Text As String) As Boolean
  Dim f As Integer
  On Error GoTo Failed
  f = FreeFile
  Open FileName For Binary Access Read As #f
  Text = Space$(LOF(f))
  Get #f, , Text
  Close #f
  Text = Replace$(Replace$(Text, vbCrLf, vbLf), vbCr, vbLf)
  Text = Replace$(Text, vbLf, vbCrLf)
  ScriptReadFile = True
  Exit Function
Failed:
  On Error Resume Next
  Close #f
End Function

'The file name without its folder.
Public Function ScriptFileTitle(FileName As String) As String
  ScriptFileTitle = Mid$(FileName, (InStrRev(FileName, PATH_SEP) + 1))
End Function

'--- The list ---

Public Function ScriptIsLoaded(ByVal Entry As Long) As Boolean
  If (Entry < 1) Or (Entry > SHAREDSCRIPT_ENTRIES) Then Exit Function
  ScriptIsLoaded = Items(Entry).Used
End Function

Public Function ScriptTitleOf(ByVal Entry As Long) As String
  If (Entry < 1) Or (Entry > SHAREDSCRIPT_ENTRIES) Then Exit Function
  ScriptTitleOf = Items(Entry).Title
End Function

'True when a logical processor has the entry assigned.
Private Function EntryIsAssigned(ByVal Entry As Long) As Boolean
  Dim i As Long
  For i = 1 To TotalCores
    If GetSharedScriptAssignment(i) = Entry Then
      EntryIsAssigned = True
      Exit Function
    End If
  Next
End Function

'The entry for a script: the one it already has, else a free one, else one no processor runs. 0 = none.
Private Function FindEntryFor(Key As String) As Long
  Dim i As Long
  For i = 1 To SHAREDSCRIPT_ENTRIES
    If (Items(i).Used = True) And (Items(i).Key = Key) Then
      FindEntryFor = i
      Exit Function
    End If
  Next
  For i = 1 To SHAREDSCRIPT_ENTRIES
    If Items(i).Used = False Then
      FindEntryFor = i
      Exit Function
    End If
  Next
  For i = 1 To SHAREDSCRIPT_ENTRIES
    If EntryIsAssigned(i) = False Then
      FindEntryFor = i
      Exit Function
    End If
  Next
End Function

'Assembles Source, checks it against this CPU and publishes it to the workers. FileName "" = the
'editor's script without a file. Returns its library entry (1 to SHAREDSCRIPT_ENTRIES); 0 = failed,
'then ErrorText says why and ErrorLine is the line of the script (0 = not tied to a line).
'Info receives a short description ("23 bytes of code, 150 ms per run, uses SSE, SSE2").
Public Function ScriptPublish(FileName As String, Source As String, ErrorText As String, ErrorLine As Long, Optional Info As String) As Long
  Dim res As ASM_RESULT, kernel() As Byte, size As Long, missing As Long, e As Long, k As String
  ErrorText = ""
  ErrorLine = 0
  If AsmAssemble(Source, res) = False Then
    ErrorText = res.ErrorText
    ErrorLine = res.ErrorLine
    Exit Function
  End If
  missing = (res.Features And (Not GetCPUScriptFeatures()))
  If missing <> 0 Then
    ErrorText = "This CPU cannot run the script. It lacks: " & AsmFeatureNames(missing) & "."
    Exit Function
  End If
  size = AsmBuildKernel(res, kernel)
  If FILENAMES_IGNORE_CASE Then k = LCase$(FileName) Else k = FileName
  e = FindEntryFor(k)
  If e = 0 Then
    ErrorText = "All " & SHAREDSCRIPT_ENTRIES & " places for scripts are in use by processors. Switch a processor back to 'Built-in' first."
    Exit Function
  End If
  If WriteSharedScript(e, kernel, size, res.Features, res.TargetMs) = 0 Then
    ErrorText = "The script could not be passed to the stressers."
    Exit Function
  End If
  Items(e).Used = True
  Items(e).Key = k
  If FileName = "" Then Items(e).Title = "unsaved script" Else Items(e).Title = ScriptFileTitle(FileName)
  Info = (res.InitSize + res.LoopSize) & " bytes of code, " & res.TargetMs & " ms per run"
  If res.Features <> 0 Then Info = Info & ", uses " & AsmFeatureNames(res.Features)
  ScriptPublish = e
End Function

'Reads a script file and publishes it (see ScriptPublish).
Public Function ScriptLoadFile(FileName As String, ErrorText As String, ErrorLine As Long) As Long
  Dim t As String
  If ScriptReadFile(FileName, t) = False Then
    ErrorText = "Could not read " & FileName
    ErrorLine = 0
    Exit Function
  End If
  ScriptLoadFile = ScriptPublish(FileName, t, ErrorText, ErrorLine)
End Function

'--- Assignments ---

'One logical processor runs library entry Entry (0 = the built-in stress code).
Public Sub ScriptAssign(ByVal Slot As Long, ByVal Entry As Long)
  If (Slot < 1) Or (Slot > TotalCores) Then Exit Sub
  SetSharedScriptAssignment Slot, Entry
End Sub

Public Sub ScriptAssignAll(ByVal Entry As Long)
  Dim i As Long
  For i = 1 To TotalCores
    SetSharedScriptAssignment i, Entry
  Next
End Sub

'What the processors run, for display: "" = all the built-in stress code, a script's title when all
'run that script, otherwise "mixed".
Public Function ScriptSummary() As String
  Dim i As Long, first As Long, a As Long
  If TotalCores < 1 Then Exit Function
  first = GetSharedScriptAssignment(1)
  For i = 2 To TotalCores
    a = GetSharedScriptAssignment(i)
    If a <> first Then
      ScriptSummary = "mixed"
      Exit Function
    End If
  Next
  If first <> 0 Then ScriptSummary = ScriptTitleOf(first)
End Function

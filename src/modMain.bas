Attribute VB_Name = "modMain"
Option Explicit

Global Const APP_NAME = "Ubehage's Bit Manipulator"

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

Global ChangedByCode As Boolean

Sub Main()
  'The common-controls standard of every PowerTool (VB6.md): keep comctl32.dll loaded until the process ends,
  'so that it cannot unload while the windows still use it when the program closes. Never freed.
  Call LoadLibrary("comctl32.dll")
  'ccStandard_Classes is left out on purpose (VB6.md). The VB6 runtime frees the DLLs of its Declare
  'statements while the program ends. With this flag nothing else held comctl32.dll, so it was unloaded
  'while VB's windows still used it, and the program crashed on closing (0xC000041D, event 1000
  '"comctl32.DLL_unloaded"; proven 2026-12-23).
  Call InitCommonControls(ccAll_Classes And Not ccStandard_Classes)
  Randomize Timer
  LoadForm
End Sub

Private Sub LoadForm()
  Load frmMain
  frmMain.SetForm
End Sub

Public Function ShowErrorMessage(ErrorOperation As String, ErrorMessage As String, ErrorCode As Long, Optional Path As String, Optional MsgButtons As MessageBoxButtons = mbbRetry Or mbbCancel) As MessageBoxButtons
  Dim mMain As String, mDescription As String
  mMain = ErrorOperation & " failed."
  mDescription = "Error Description: " & ErrorMessage & vbCrLf & _
                  "Error Code: " & CStr(ErrorCode)
  If Path <> "" Then mDescription = mDescription & vbCrLf & "Path: " & Path
  ShowErrorMessage = ShowMessageBox(APP_NAME & " encountered a critical error!", mMain, mDescription, mbsShieldError, MsgButtons)
End Function

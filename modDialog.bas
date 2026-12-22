Attribute VB_Name = "modDialog"
Option Explicit

'Windows' file dialogs (GetOpenFileNameW / GetSaveFileNameW), after ../EasyCopy/modShellUI.bas.

Private Const MAX_PATH_W As Long = 32768
Private Const OFN_EXPLORER As Long = &H80000
Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_HIDEREADONLY As Long = &H4
Private Const OFN_NOCHANGEDIR As Long = &H8
Private Const OFN_PATHMUSTEXIST As Long = &H800
Private Const OFN_OVERWRITEPROMPT As Long = &H2

Private Type OPENFILENAMEW
  lStructSize As Long
  hwndOwner As Long
  hInstance As Long
  lpstrFilter As Long
  lpstrCustomFilter As Long
  nMaxCustFilter As Long
  nFilterIndex As Long
  lpstrFile As Long
  nMaxFile As Long
  lpstrFileTitle As Long
  nMaxFileTitle As Long
  lpstrInitialDir As Long
  lpstrTitle As Long
  Flags As Long
  nFileOffset As Integer
  nFileExtension As Integer
  lpstrDefExt As Long
  lCustData As Long
  lpfnHook As Long
  lpTemplateName As Long
End Type

Private Declare Function GetOpenFileNameW Lib "comdlg32" (ofn As OPENFILENAMEW) As Long
Private Declare Function GetSaveFileNameW Lib "comdlg32" (ofn As OPENFILENAMEW) As Long

'Windows' "Open" dialog, one existing file. Returns its full path, or "" when cancelled.
Public Function BrowseOpenFile(ByVal hWndOwner As Long, Title As String) As String
  Dim ofn As OPENFILENAMEW, buf As String, filter As String, i As Long
  buf = String$(MAX_PATH_W, vbNullChar)
  filter = ("All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .Flags = (OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR)
  End With
  If GetOpenFileNameW(ofn) = 0 Then Exit Function
  i = InStr(buf, vbNullChar)
  If i > 0 Then BrowseOpenFile = Left$(buf, (i - 1)) Else BrowseOpenFile = buf
End Function

'Windows' "Save as" dialog; asks before replacing a file. Returns the full path, or "" when cancelled.
Public Function BrowseSaveFile(ByVal hWndOwner As Long, Title As String, DefaultName As String) As String
  Dim ofn As OPENFILENAMEW, buf As String, filter As String, ext As String, i As Long
  buf = (DefaultName & String$((MAX_PATH_W - Len(DefaultName)), vbNullChar))
  filter = ("Binary files (*.bin)" & vbNullChar & "*.bin" & vbNullChar & "All files" & vbNullChar & "*.*" & vbNullChar & vbNullChar)
  ext = "bin"
  With ofn
    .lStructSize = LenB(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = StrPtr(filter)
    .nFilterIndex = 1
    .lpstrFile = StrPtr(buf)
    .nMaxFile = MAX_PATH_W
    .lpstrTitle = StrPtr(Title)
    .lpstrDefExt = StrPtr(ext)
    .Flags = (OFN_EXPLORER Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY Or OFN_NOCHANGEDIR Or OFN_OVERWRITEPROMPT)
  End With
  If GetSaveFileNameW(ofn) = 0 Then Exit Function
  i = InStr(buf, vbNullChar)
  If i > 0 Then BrowseSaveFile = Left$(buf, (i - 1)) Else BrowseSaveFile = buf
End Function

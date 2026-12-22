Attribute VB_Name = "modWindow"
Option Explicit

'Messages of the main window that VB does not offer (WORKPLAN T3.6): the mouse wheel scrolls the drive list,
'and the window cannot be made smaller than its default size. modMouse subclasses the controls but has no
'wheel; Windows passes an unhandled WM_MOUSEWHEEL from the window under the cursor up to its parents, so
'the form gets it here. Not in the IDE: there a subclass keeps the IDE from ending a run cleanly.

Private Type POINTAPI
  X As Long
  Y As Long
End Type

Private Type MINMAXINFO
  ptReserved As POINTAPI
  ptMaxSize As POINTAPI
  ptMaxPosition As POINTAPI
  ptMinTrackSize As POINTAPI
  ptMaxTrackSize As POINTAPI
End Type

Private Const GWL_WNDPROC As Long = -4
Private Const WM_GETMINMAXINFO As Long = &H24
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WHEEL_DELTA As Long = 120

Public MinTrackWidth As Long    'the smallest window size, pixels (0 = no limit)
Public MinTrackHeight As Long

Private OldProc As Long
Private HookedWnd As Long

Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function DefWindowProcW Lib "user32" (ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Const WM_SETTEXT As Long = &HC

'The text a control shows, as its window text (WM_SETTEXT through DefWindowProcW, so VB never sees it): our
'controls draw their text themselves, and a window without a caption bar shows none of it. Tests in the VM
'find a control by it, and read what it shows (owner, 2026-12-21: tests must not click blindly).
Public Sub SetHiddenText(ByVal hWnd As Long, Text As String)
  If hWnd = 0 Then Exit Sub
  Call DefWindowProcW(hWnd, WM_SETTEXT, 0, StrPtr(Text))
End Sub

Public Sub WindowHook(ByVal hWnd As Long)
  If IsRunningInIDE Or (HookedWnd <> 0) Then Exit Sub
  OldProc = SetWindowLong(hWnd, GWL_WNDPROC, AddressOf WindowProc)
  If OldProc <> 0 Then HookedWnd = hWnd
End Sub

'Call before the window closes.
Public Sub WindowUnhook()
  If HookedWnd = 0 Then Exit Sub
  Call SetWindowLong(HookedWnd, GWL_WNDPROC, OldProc)
  HookedWnd = 0
End Sub

Public Function WindowProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim mmi As MINMAXINFO, d As Long
  Select Case uMsg
    Case WM_MOUSEWHEEL
      'The high word of wParam is the signed distance: 120 per notch, positive away from the user.
      d = ((wParam And &HFFFF0000) \ &H10000)
      frmMain.WheelScroll (d / WHEEL_DELTA)
      Exit Function
    Case WM_GETMINMAXINFO
      WindowProc = CallWindowProc(OldProc, hWnd, uMsg, wParam, lParam)
      If MinTrackWidth > 0 Then
        Call CopyMemory(mmi, ByVal lParam, Len(mmi))
        mmi.ptMinTrackSize.X = MinTrackWidth
        mmi.ptMinTrackSize.Y = MinTrackHeight
        Call CopyMemory(ByVal lParam, mmi, Len(mmi))
      End If
      Exit Function
  End Select
  WindowProc = CallWindowProc(OldProc, hWnd, uMsg, wParam, lParam)
End Function

Attribute VB_Name = "modTextBoxW"
Option Explicit

'The window procedures of TextBoxW.ctl (WORKPLAN T1.10). Each box has two windows subclassed here: its
'EDIT window (a Unicode window: subclassed through SetWindowLongW and CallWindowProcW, or Windows would make
'it an ANSI window and lose the characters the box is for) and the UserControl's own window, the EDIT's
'parent (an ANSI window like every VB window), which gets WM_CTLCOLOREDIT and WM_COMMAND. The old procedure
'and the box that owns a window are kept as window properties, so any number of boxes can be hooked. The
'box gets each message first (EditMessage, HostMessage) and says whether it handled it.
'Not in the IDE: there a subclass keeps the IDE from ending a run cleanly (as modWindow).

Private Const GWL_WNDPROC As Long = -4
Private Const WM_NCDESTROY As Long = &H82

Private Const PROP_PROC As String = "TextBoxW.Proc"
Private Const PROP_OWNER As String = "TextBoxW.Owner"
Private Const PROP_EDIT As String = "TextBoxW.Edit"

Private Const WH_GETMESSAGE As Long = 3
Private Const HC_ACTION As Long = 0
Private Const PM_REMOVE As Long = 1
Private Const WM_NULL As Long = &H0
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const VK_PRIOR As Long = &H21
Private Const VK_DOWN As Long = &H28

Private Type TB_MSG
  hWnd As Long
  message As Long
  wParam As Long
  lParam As Long
  time As Long
  ptX As Long
  ptY As Long
End Type

Private m_KeyHook As Long   'the thread's WH_GETMESSAGE hook while any box has an EDIT
Private m_Edits As Long     'how many EDITs are hooked

Private Declare Function TB_SetWindowLongA Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function TB_SetWindowLongW Lib "user32" Alias "SetWindowLongW" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function TB_CallWindowProcA Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function TB_CallWindowProcW Lib "user32" Alias "CallWindowProcW" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function TB_SetProp Lib "user32" Alias "SetPropA" (ByVal hWnd As Long, ByVal lpString As String, ByVal hData As Long) As Long
Private Declare Function TB_GetProp Lib "user32" Alias "GetPropA" (ByVal hWnd As Long, ByVal lpString As String) As Long
Private Declare Function TB_RemoveProp Lib "user32" Alias "RemovePropA" (ByVal hWnd As Long, ByVal lpString As String) As Long
Private Declare Sub TB_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function TB_SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function TB_UnhookWindowsHookEx Lib "user32" Alias "UnhookWindowsHookEx" (ByVal hHook As Long) As Long
Private Declare Function TB_CallNextHookEx Lib "user32" Alias "CallNextHookEx" (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function TB_GetCurrentThreadId Lib "kernel32" Alias "GetCurrentThreadId" () As Long
Private Declare Function TB_SendMessageW Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

'Subclasses a box's EDIT window (IsEdit) or its UserControl window. Owner is kept as a plain pointer (no
'reference): the box unhooks both windows before it ends.
Public Sub TBHook(ByVal hWnd As Long, ByVal Owner As TextBoxW, ByVal IsEdit As Boolean)
  Dim old As Long
  If IsRunningInIDE Or (hWnd = 0) Then Exit Sub
  If TB_GetProp(hWnd, PROP_PROC) <> 0 Then Exit Sub
  Call TB_SetProp(hWnd, PROP_OWNER, ObjPtr(Owner))
  If IsEdit Then
    old = TB_SetWindowLongW(hWnd, GWL_WNDPROC, AddressOf TBEditProc)
  Else
    old = TB_SetWindowLongA(hWnd, GWL_WNDPROC, AddressOf TBHostProc)
  End If
  If old = 0 Then
    Call TB_RemoveProp(hWnd, PROP_OWNER)
  Else
    Call TB_SetProp(hWnd, PROP_PROC, old)
    If IsEdit Then
      Call TB_SetProp(hWnd, PROP_EDIT, 1)
      m_Edits = (m_Edits + 1)
      If m_KeyHook = 0 Then m_KeyHook = TB_SetWindowsHookEx(WH_GETMESSAGE, AddressOf TBGetMsgProc, 0, TB_GetCurrentThreadId())
    End If
  End If
End Sub

Public Sub TBUnhook(ByVal hWnd As Long, ByVal IsEdit As Boolean)
  Dim old As Long
  If hWnd = 0 Then Exit Sub
  old = TB_GetProp(hWnd, PROP_PROC)
  If old = 0 Then Exit Sub
  If IsEdit Then
    Call TB_SetWindowLongW(hWnd, GWL_WNDPROC, old)
  Else
    Call TB_SetWindowLongA(hWnd, GWL_WNDPROC, old)
  End If
  Call TB_RemoveProp(hWnd, PROP_PROC)
  Call TB_RemoveProp(hWnd, PROP_OWNER)
  If IsEdit Then
    Call TB_RemoveProp(hWnd, PROP_EDIT)
    m_Edits = (m_Edits - 1)
    If (m_Edits <= 0) And (m_KeyHook <> 0) Then
      Call TB_UnhookWindowsHookEx(m_KeyHook)
      m_KeyHook = 0
      m_Edits = 0
    End If
  End If
End Sub

'VB's message loop takes the arrow keys (proven: Left in the box moved the focus to the radio button before
'the EDIT got the key, run de-t110-3) and the page keys as keys that move between controls. This hook sees
'each message as it leaves the queue, before VB's loop: a navigation key for a box's EDIT is sent to the
'EDIT directly, and VB's loop gets a WM_NULL in its place. Tab and Shift+Tab stay VB's: they move the focus.
Public Function TBGetMsgProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim m As TB_MSG
  If (nCode = HC_ACTION) And (wParam = PM_REMOVE) And (lParam <> 0) Then
    TB_CopyMemory m, ByVal lParam, LenB(m)
    If (m.message = WM_KEYDOWN) Or (m.message = WM_KEYUP) Then
      If (m.wParam >= VK_PRIOR) And (m.wParam <= VK_DOWN) Then
        If TB_GetProp(m.hWnd, PROP_EDIT) <> 0 Then
          Call TB_SendMessageW(m.hWnd, m.message, m.wParam, m.lParam)
          m.message = WM_NULL
          TB_CopyMemory ByVal lParam, m, LenB(m)
        End If
      End If
    End If
  End If
  TBGetMsgProc = TB_CallNextHookEx(m_KeyHook, nCode, wParam, lParam)
End Function

'The EDIT's own handling of a message (for a box that handles a message before or after it).
Public Function TBEditDefault(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  TBEditDefault = TB_CallWindowProcW(TB_GetProp(hWnd, PROP_PROC), hWnd, uMsg, wParam, lParam)
End Function

'The box that owns a window, as a counted reference while a message is handled.
Private Function OwnerOf(ByVal hWnd As Long) As TextBoxW
  Dim p As Long, o As TextBoxW
  p = TB_GetProp(hWnd, PROP_OWNER)
  If p = 0 Then Exit Function
  TB_CopyMemory o, p, 4&
  Set OwnerOf = o
  TB_CopyMemory o, 0&, 4&
End Function

Public Function TBEditProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim o As TextBoxW, old As Long, handled As Boolean, r As Long
  old = TB_GetProp(hWnd, PROP_PROC)
  If uMsg = WM_NCDESTROY Then
    TBUnhook hWnd, True
    TBEditProc = TB_CallWindowProcW(old, hWnd, uMsg, wParam, lParam)
    Exit Function
  End If
  Set o = OwnerOf(hWnd)
  If Not (o Is Nothing) Then
    r = o.EditMessage(uMsg, wParam, lParam, handled)
    If handled Then
      TBEditProc = r
      Exit Function
    End If
  End If
  TBEditProc = TB_CallWindowProcW(old, hWnd, uMsg, wParam, lParam)
End Function

Public Function TBHostProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim o As TextBoxW, old As Long, handled As Boolean, r As Long
  old = TB_GetProp(hWnd, PROP_PROC)
  If uMsg = WM_NCDESTROY Then
    TBUnhook hWnd, False
    TBHostProc = TB_CallWindowProcA(old, hWnd, uMsg, wParam, lParam)
    Exit Function
  End If
  Set o = OwnerOf(hWnd)
  If Not (o Is Nothing) Then
    r = o.HostMessage(uMsg, wParam, lParam, handled)
    If handled Then
      TBHostProc = r
      Exit Function
    End If
  End If
  TBHostProc = TB_CallWindowProcA(old, hWnd, uMsg, wParam, lParam)
End Function

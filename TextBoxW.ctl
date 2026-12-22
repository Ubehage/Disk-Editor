VERSION 5.00
Begin VB.UserControl TextBoxW
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   ClientHeight    =   315
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00E0E0E0&
   ScaleHeight     =   21
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   160
End
Attribute VB_Name = "TextBoxW"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'A one-line text box that holds every Unicode character, typed, pasted or from an IME (WORKPLAN T1.10). A VB
'TextBox is an ANSI window: what is not in the code page becomes "?". This control is a Unicode EDIT window
'(CreateWindowExW) inside a UserControl, with the look of a flat VB TextBox (Design.md): the same EDIT with a
'one-pixel window-frame border, background #202020, text #E0E0E0, Consolas 9 bold.
'The EDIT is not a VB control: VB raises no events for it, and keys typed in it do not reach the form's
'KeyPreview. The box raises Change and KeyDown itself (modTextBoxW subclasses the EDIT and the UserControl).
'VB's message loop would take the arrow and page keys as keys that move between controls, and turn typed
'characters into its code page: modTextBoxW's message hook and PassChars hand both to the EDIT directly.
'In the IDE nothing is subclassed (as modWindow): the box then has system colors and raises no events.

Public Event Change()
'Every key pressed in the box, before the box handles it. KeyCode set to 0 = the box ignores the key (and
'the character it would type). Enter, Esc and Tab never type a character.
Public Event KeyDown(KeyCode As Integer, Shift As Integer)

Private Const PROPNAME_TEXT As String = "Text"
Private Const PROPNAME_MAXLENGTH As String = "MaxLength"
Private Const PROPNAME_ENABLED As String = "Enabled"
Private Const PROPNAME_LOCKED As String = "Locked"
Private Const EM_SETREADONLY As Long = &HCF

Private Const WS_CHILD As Long = &H40000000
Private Const WS_VISIBLE As Long = &H10000000
Private Const WS_BORDER As Long = &H800000
Private Const ES_AUTOHSCROLL As Long = &H80

Private Const WM_SETFONT As Long = &H30
Private Const WM_KEYDOWN As Long = &H100
Private Const WM_KEYUP As Long = &H101
Private Const WM_CHAR As Long = &H102
Private Const WM_SYSKEYUP As Long = &H105
Private Const PM_REMOVE As Long = &H1
Private Const WM_COMMAND As Long = &H111
Private Const WM_CTLCOLOREDIT As Long = &H133
Private Const WM_CTLCOLORSTATIC As Long = &H138
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const EM_GETSEL As Long = &HB0
Private Const EM_SETSEL As Long = &HB1
Private Const EM_LIMITTEXT As Long = &HC5
Private Const EM_SETMARGINS As Long = &HD3
Private Const EC_LEFTMARGIN As Long = &H1
Private Const EC_RIGHTMARGIN As Long = &H2
Private Const EN_CHANGE As Long = &H300

Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12

Private Type MSG_TYPE
  hWnd As Long
  message As Long
  wParam As Long
  lParam As Long
  time As Long
  ptX As Long
  ptY As Long
End Type

Private Declare Function PeekMessageW Lib "user32" (lpMsg As MSG_TYPE, ByVal hWnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function MoveWindow Lib "user32" (ByVal hWnd As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SendMessageRefW Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, wParam As Long, lParam As Long) As Long
Private Declare Function GetWindowTextLengthW Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As Long, ByVal lpString As Long, ByVal nMaxCount As Long) As Long
Private Declare Function SetWindowTextW Lib "user32" (ByVal hWnd As Long, ByVal lpString As Long) As Long
Private Declare Function EnableWindow Lib "user32" (ByVal hWnd As Long, ByVal bEnable As Long) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As Long, ByVal lpRect As Long, ByVal bErase As Long) As Long
Private Declare Function TBW_GetFocus Lib "user32" Alias "GetFocus" () As Long
Private Declare Function TBW_SetFocus Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare Function SetTextColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long
Private Declare Function SetBkColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal crColor As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Private m_Edit As Long          'the EDIT window (0 until made, and at design time)
Private m_Brush As Long         'its background
Private m_Text As String        'the text while there is no EDIT
Private m_MaxLength As Long
Private m_EatChar As Boolean    'the WM_CHAR of a key that KeyDown set to 0
Private m_Locked As Boolean

'---- Properties

Public Property Get Text() As String
  Dim n As Long, s As String
  If m_Edit = 0 Then
    Text = m_Text
    Exit Property
  End If
  n = GetWindowTextLengthW(m_Edit)
  If n <= 0 Then Exit Property
  s = String$(n, vbNullChar)
  n = GetWindowTextW(m_Edit, StrPtr(s), (n + 1))
  Text = Left$(s, n)
End Property
Public Property Let Text(ByVal New_Text As String)
  m_Text = New_Text
  If m_Edit <> 0 Then Call SetWindowTextW(m_Edit, StrPtr(New_Text))
  PropertyChanged PROPNAME_TEXT
  If Not Ambient.UserMode Then DrawDesign
End Property

'Most characters the user can type (0 = no limit). Text set by code may be longer.
Public Property Get MaxLength() As Long
  MaxLength = m_MaxLength
End Property
Public Property Let MaxLength(ByVal New_MaxLength As Long)
  If New_MaxLength < 0 Then New_MaxLength = 0
  m_MaxLength = New_MaxLength
  If m_Edit <> 0 Then Call SendMessageW(m_Edit, EM_LIMITTEXT, m_MaxLength, 0)
  PropertyChanged PROPNAME_MAXLENGTH
End Property

'Read-only (WORKPLAN T1.11): the box keeps the focus and its text can be selected and copied, but not
'changed. It looks as when it is off (grey text), and typed characters are ignored without a beep.
Public Property Get Locked() As Boolean
  Locked = m_Locked
End Property
Public Property Let Locked(ByVal New_Locked As Boolean)
  m_Locked = New_Locked
  If m_Edit <> 0 Then
    Call SendMessageW(m_Edit, EM_SETREADONLY, IIf(m_Locked, 1, 0), 0)
    Call InvalidateRect(m_Edit, 0, 1)
  End If
  PropertyChanged PROPNAME_LOCKED
End Property

Public Property Get Enabled() As Boolean
Attribute Enabled.VB_UserMemId = -514
  Enabled = UserControl.Enabled
End Property
Public Property Let Enabled(ByVal New_Enabled As Boolean)
  UserControl.Enabled = New_Enabled
  If m_Edit <> 0 Then Call EnableWindow(m_Edit, IIf(New_Enabled, 1, 0))
  PropertyChanged PROPNAME_ENABLED
End Property

'Selection, in UTF-16 units like Len() (as a VB TextBox).
Public Property Get SelStart() As Long
  Dim s As Long, e As Long
  If m_Edit = 0 Then Exit Property
  Call SendMessageRefW(m_Edit, EM_GETSEL, s, e)
  SelStart = s
End Property
Public Property Let SelStart(ByVal New_SelStart As Long)
  If m_Edit = 0 Then Exit Property
  If New_SelStart < 0 Then New_SelStart = 0
  Call SendMessageW(m_Edit, EM_SETSEL, New_SelStart, New_SelStart)
End Property

Public Property Get SelLength() As Long
  Dim s As Long, e As Long
  If m_Edit = 0 Then Exit Property
  Call SendMessageRefW(m_Edit, EM_GETSEL, s, e)
  SelLength = (e - s)
End Property
Public Property Let SelLength(ByVal New_SelLength As Long)
  Dim s As Long, e As Long
  If m_Edit = 0 Then Exit Property
  If New_SelLength < 0 Then New_SelLength = 0
  Call SendMessageRefW(m_Edit, EM_GETSEL, s, e)
  Call SendMessageW(m_Edit, EM_SETSEL, s, (s + New_SelLength))
End Property

Public Property Get hWnd() As Long
  hWnd = UserControl.hWnd
End Property

'The EDIT window (the one that has the focus while the box has it).
Public Property Get EditHwnd() As Long
  EditHwnd = m_Edit
End Property

'The box has the keyboard focus.
Public Property Get HasFocus() As Boolean
  If m_Edit = 0 Then Exit Property
  HasFocus = (TBW_GetFocus() = m_Edit)
End Property

'---- The EDIT window

Private Sub MakeEdit()
  Dim f As IFont
  If (m_Edit <> 0) Or (Not Ambient.UserMode) Then Exit Sub
  m_Edit = CreateWindowExW(0, StrPtr("EDIT"), StrPtr(m_Text), (WS_CHILD Or WS_VISIBLE Or WS_BORDER Or ES_AUTOHSCROLL), 0, 0, UserControl.ScaleWidth, UserControl.ScaleHeight, UserControl.hWnd, 0, App.hInstance, 0)
  If m_Edit = 0 Then Exit Sub
  Set f = UserControl.Font
  Call SendMessageW(m_Edit, WM_SETFONT, f.hFont, 1)
  'No margins, as a VB TextBox (WM_SETFONT gives the EDIT margins from the font: the text stood 3 px further
  'right than in the VB TextBox, run de-t110-1).
  Call SendMessageW(m_Edit, EM_SETMARGINS, (EC_LEFTMARGIN Or EC_RIGHTMARGIN), 0)
  Call SendMessageW(m_Edit, EM_LIMITTEXT, m_MaxLength, 0)
  If Not UserControl.Enabled Then Call EnableWindow(m_Edit, 0)
  If m_Locked Then Call SendMessageW(m_Edit, EM_SETREADONLY, 1, 0)
  m_Brush = CreateSolidBrush(COLOR_BACKGROUND)
  TBHook UserControl.hWnd, Me, False
  TBHook m_Edit, Me, True
End Sub

'Called by modTextBoxW for each message to the EDIT window. Handled = True: the EDIT does not get it.
Friend Function EditMessage(ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
  Dim kc As Integer, sh As Integer
  Select Case uMsg
    Case WM_KEYDOWN
      m_EatChar = False
      kc = CInt(wParam And &HFFFF&)
      If GetKeyState(VK_SHIFT) < 0 Then sh = (sh Or vbShiftMask)
      If GetKeyState(VK_CONTROL) < 0 Then sh = (sh Or vbCtrlMask)
      If GetKeyState(VK_MENU) < 0 Then sh = (sh Or vbAltMask)
      RaiseEvent KeyDown(kc, sh)
      If kc = 0 Then
        m_EatChar = True
        Handled = True
      ElseIf (kc = vbKeyA) And (sh = vbCtrlMask) Then
        'Select all (the plain EDIT has no Ctrl+A).
        Call SendMessageW(m_Edit, EM_SETSEL, 0, -1)
        m_EatChar = True
        Handled = True
      End If
      If Handled Then
        DropChars
      Else
        EditMessage = TBEditDefault(m_Edit, uMsg, wParam, lParam)
        Handled = True
        PassChars
      End If
    Case WM_KEYUP, WM_SYSKEYUP
      'A character can also come with a key's release (Alt + number keys).
      EditMessage = TBEditDefault(m_Edit, uMsg, wParam, lParam)
      Handled = True
      PassChars
    Case WM_CHAR
      If m_EatChar Then
        m_EatChar = False
        Handled = True
      ElseIf m_Locked And (wParam <> 3) Then
        'Locked: nothing is typed, pasted or cut (the EDIT would beep); Ctrl+C (3) still copies.
        Handled = True
      ElseIf (wParam = 13) Or (wParam = 27) Or (wParam = 9) Then
        Handled = True
      End If
    Case WM_LBUTTONDOWN, WM_RBUTTONDOWN
      'A click into the box: VB must know the box has the focus (ActiveControl, LostFocus of the other).
      If TBW_GetFocus() <> m_Edit Then
        On Error Resume Next
        UserControl.Extender.SetFocus
        On Error GoTo 0
      End If
  End Select
End Function

'VB's message loop is ANSI (GetMessageA): a WM_CHAR it takes from the queue is turned into the code page,
'and every other character becomes "?". The key's WM_CHAR is already in the queue when its key message is
'handled (TranslateMessage put it there): take it from there in UTF-16 and hand it to the EDIT directly.
Private Sub PassChars()
  Dim m As MSG_TYPE, n As Long
  Do While PeekMessageW(m, m_Edit, WM_CHAR, WM_CHAR, PM_REMOVE) <> 0
    Call SendMessageW(m_Edit, WM_CHAR, m.wParam, m.lParam)
    n = (n + 1)
    If n >= 64 Then Exit Do
  Loop
End Sub

'The characters of a key the box does not type.
Private Sub DropChars()
  Dim m As MSG_TYPE, n As Long
  Do While PeekMessageW(m, m_Edit, WM_CHAR, WM_CHAR, PM_REMOVE) <> 0
    n = (n + 1)
    If n >= 64 Then Exit Do
  Loop
End Sub

'Called by modTextBoxW for each message to the UserControl window.
Friend Function HostMessage(ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
  Select Case uMsg
    Case WM_CTLCOLOREDIT, WM_CTLCOLORSTATIC
      If (lParam = m_Edit) And (m_Edit <> 0) Then
        If (IsWindowEnabled(m_Edit) <> 0) And (Not m_Locked) Then
          Call SetTextColor(wParam, COLOR_TEXT)
        Else
          Call SetTextColor(wParam, COLOR_TEXT_DISABLED)
        End If
        Call SetBkColor(wParam, COLOR_BACKGROUND)
        HostMessage = m_Brush
        Handled = True
      End If
    Case WM_COMMAND
      If (lParam = m_Edit) And (m_Edit <> 0) Then
        If ((wParam And &H7FFF0000) \ &H10000) = EN_CHANGE Then RaiseEvent Change
      End If
  End Select
End Function

'---- The UserControl

'Tab, Shift+Tab or a click: VB gives the UserControl the focus, and the box hands it to its EDIT. (Tab and
'Shift+Tab in the box never reach the EDIT: VB's message loop moves the focus on, run de-t110-3.)
Private Sub UserControl_GotFocus()
  If m_Edit <> 0 Then Call TBW_SetFocus(m_Edit)
End Sub

Private Sub UserControl_InitProperties()
  m_Text = ""
  m_MaxLength = 0
  MakeEdit
  If Not Ambient.UserMode Then DrawDesign
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  m_Text = PropBag.ReadProperty(PROPNAME_TEXT, "")
  m_MaxLength = PropBag.ReadProperty(PROPNAME_MAXLENGTH, 0)
  UserControl.Enabled = PropBag.ReadProperty(PROPNAME_ENABLED, True)
  m_Locked = PropBag.ReadProperty(PROPNAME_LOCKED, False)
  MakeEdit
  If Not Ambient.UserMode Then DrawDesign
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
  PropBag.WriteProperty PROPNAME_TEXT, m_Text, ""
  PropBag.WriteProperty PROPNAME_MAXLENGTH, m_MaxLength, 0
  PropBag.WriteProperty PROPNAME_ENABLED, UserControl.Enabled, True
  PropBag.WriteProperty PROPNAME_LOCKED, m_Locked, False
End Sub

Private Sub UserControl_Resize()
  On Error Resume Next
  If m_Edit <> 0 Then
    Call MoveWindow(m_Edit, 0, 0, UserControl.ScaleWidth, UserControl.ScaleHeight, 1)
  Else
    DrawDesign
  End If
  On Error GoTo 0
End Sub

'At design time (and in the IDE before the EDIT exists): the border and the text.
Private Sub DrawDesign()
  On Error Resume Next
  UserControl.Cls
  UserControl.Line (0, 0)-((UserControl.ScaleWidth - 1), (UserControl.ScaleHeight - 1)), RGB(100, 100, 100), B
  UserControl.CurrentX = 2
  UserControl.CurrentY = 1
  PrintW UserControl.hDC, (UserControl.CurrentX * Screen.TwipsPerPixelX), (UserControl.CurrentY * Screen.TwipsPerPixelY), m_Text, UserControl.Font, UserControl.ForeColor
  On Error GoTo 0
End Sub

Private Sub UserControl_Terminate()
  On Error Resume Next
  If m_Edit <> 0 Then
    TBUnhook m_Edit, True
    Call DestroyWindow(m_Edit)
    m_Edit = 0
  End If
  TBUnhook UserControl.hWnd, False
  If m_Brush <> 0 Then
    Call DeleteObject(m_Brush)
    m_Brush = 0
  End If
  On Error GoTo 0
End Sub

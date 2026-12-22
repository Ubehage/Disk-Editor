VERSION 5.00
Begin VB.Form frmFind
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Find"
   ClientHeight    =   2460
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4590
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmFind.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2460
   ScaleWidth      =   4590
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin DiskEditor.Frame fraFind
      Height          =   2355
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   4154
      Caption         =   "Find"
      Begin DiskEditor.RadioButton optHex
         Height          =   660
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   1400
         _ExtentX        =   2469
         _ExtentY        =   1164
         Caption         =   "Hex"
         Value           =   -1  'True
      End
      Begin DiskEditor.RadioButton optText
         Height          =   660
         Left            =   1550
         TabIndex        =   2
         Top             =   360
         Width           =   1400
         _ExtentX        =   2469
         _ExtentY        =   1164
         Caption         =   "Text"
      End
      Begin DiskEditor.RadioButton optUtf16
         Height          =   660
         Left            =   2980
         TabIndex        =   3
         Top             =   360
         Width           =   1400
         _ExtentX        =   2469
         _ExtentY        =   1164
         Caption         =   "UTF-16"
      End
      Begin DiskEditor.TextBoxW txtFind
         Height          =   315
         Left            =   120
         TabIndex        =   4
         Top             =   1110
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   556
         MaxLength       =   1024
      End
      Begin DiskEditor.CheckBox chkCase
         Height          =   300
         Left            =   120
         TabIndex        =   5
         Top             =   1520
         Width           =   3300
         _ExtentX        =   5821
         _ExtentY        =   529
         Caption         =   "Match case"
      End
      Begin DiskEditor.Button cmdFindPrev
         Height          =   315
         Left            =   120
         TabIndex        =   6
         Top             =   1910
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         Caption         =   "< Find previous"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin DiskEditor.Button cmdFindNext
         Height          =   315
         Left            =   2280
         TabIndex        =   7
         Top             =   1910
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         Caption         =   "Find next >"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
End
Attribute VB_Name = "frmFind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The Find window (WORKPLAN T1.8): what to find (hex bytes, ANSI text or UTF-16 text, with or without case)
'and which way. The search itself runs in frmMain, which owns the source and the view: this window raises
'Find, and while a search runs the button that started it says "Cancel". It is owned by the main window
'(it stays above it and goes with it). Enter = Find next, Shift+Enter = Find previous, Esc = Cancel while a
'search runs, else it hides the window.

Public Event Find(ByVal Forward As Boolean)
Public Event CancelFind()
Public Event Closed()   'the window hid itself (Esc or its close button): the main window takes the focus back

Private Const FRAME_WIDTH_PX As Long = 300

Private m_Searching As Boolean

Private Sub Form_Load()
  'A click on these does what it does, but the focus stays where it is (in the pattern box, as a rule):
  'only Tab and Shift+Tab move it (owner, 2026-12-21, WORKPLAN T1.11).
  optHex.FocusOnClick = False
  optText.FocusOnClick = False
  optUtf16.FocusOnClick = False
  chkCase.FocusOnClick = False
  cmdFindPrev.FocusOnClick = False
  cmdFindNext.FocusOnClick = False
  MoveObjects
End Sub

'What the window shows (from the saved settings).
Friend Sub SetValues(ByVal Kind As FindKind, ByVal Text As String, ByVal MatchCase As Boolean)
  Select Case Kind
    Case fkAnsi
      optText.Value = True
    Case fkUtf16
      optUtf16.Value = True
    Case Else
      optHex.Value = True
  End Select
  txtFind.Text = Text
  ChangedByCode = True
  chkCase.Value = IIf(MatchCase, vbChecked, vbUnchecked)
  ChangedByCode = False
  SetEnabled
End Sub

Friend Property Get Kind() As FindKind
  If optText.Value Then
    Kind = fkAnsi
  ElseIf optUtf16.Value Then
    Kind = fkUtf16
  Else
    Kind = fkHex
  End If
End Property

Friend Property Get Pattern() As String
  Pattern = txtFind.Text
End Property

Friend Property Get MatchCase() As Boolean
  MatchCase = (chkCase.Value = vbChecked)
End Property

'The pattern box gets the focus, its text selected (a new pattern can be typed at once).
Friend Sub FocusPattern()
  On Error Resume Next
  txtFind.SelStart = 0
  txtFind.SelLength = Len(txtFind.Text)
  txtFind.SetFocus
  On Error GoTo 0
End Sub

'While a search runs, the button that started it is "Cancel" and the rest is off.
Friend Sub SetSearching(ByVal Searching As Boolean, ByVal Forward As Boolean)
  m_Searching = Searching
  If Searching Then
    If Forward Then cmdFindNext.Caption = "Cancel" Else cmdFindPrev.Caption = "Cancel"
  Else
    cmdFindNext.Caption = "Find next >"
    cmdFindPrev.Caption = "< Find previous"
  End If
  cmdFindNext.Enabled = ((Not Searching) Or Forward)
  cmdFindPrev.Enabled = ((Not Searching) Or (Not Forward))
  SetEnabled
End Sub

Private Sub SetEnabled()
  optHex.Enabled = (Not m_Searching)
  optText.Enabled = (Not m_Searching)
  optUtf16.Enabled = (Not m_Searching)
  'Locked, not off: a box that is off cannot keep the focus, and it stays in the box during a search (T1.11).
  txtFind.Locked = m_Searching
  'Case means nothing for hex bytes.
  chkCase.Enabled = ((Not m_Searching) And (Not optHex.Value))
End Sub

'All positions come from here (Design.md, section 4): one frame as wide as the main window's right column;
'the window sizes itself to it.
Private Sub MoveObjects()
  Dim pX As Long, pY As Long, iw As Long, y As Long, fw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  fw = (pX * FRAME_WIDTH_PX)
  fraFind.Move (pX * 3), (pY * 3), fw
  iw = ((fw - (pX * 16)) \ 3)
  optHex.Move (pX * 8), (pY * 24), iw
  optText.Move (optHex.Left + iw), optHex.Top, iw
  optUtf16.Move (optText.Left + iw), optHex.Top, iw
  y = ((optHex.Top + optHex.Height) + (pY * 6))
  txtFind.Move (pX * 8), y, (fw - (pX * 16)), (pY * 21)
  y = ((y + (pY * 21)) + (pY * 6))
  chkCase.Move (pX * 8), y
  y = ((y + chkCase.Height) + (pY * 6))
  cmdFindPrev.Move (pX * 8), y, (((fw - (pX * 16)) - (pX * 5)) \ 2), (pY * 21)
  cmdFindNext.Move ((fw - (pX * 8)) - cmdFindPrev.Width), y, cmdFindPrev.Width, (pY * 21)
  fraFind.Height = ((y + (pY * 21)) + (pY * 9))
  Me.Width = ((Me.Width - Me.ScaleWidth) + (fraFind.Width + (pX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (fraFind.Height + (pY * 6)))
MoveError:
  On Error GoTo 0
End Sub

Private Sub optHex_Click()
  SetEnabled
End Sub

Private Sub optText_Click()
  SetEnabled
End Sub

Private Sub optUtf16_Click()
  SetEnabled
End Sub

Private Sub cmdFindNext_Click()
  If m_Searching Then
    RaiseEvent CancelFind
  Else
    RaiseEvent Find(True)
  End If
End Sub

Private Sub cmdFindPrev_Click()
  If m_Searching Then
    RaiseEvent CancelFind
  Else
    RaiseEvent Find(False)
  End If
End Sub

'Keys typed in the pattern box do not reach KeyPreview (it is not a VB window): the box raises its own
'KeyDown, and both go to HandleKey.
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If txtFind.HasFocus Then Exit Sub
  HandleKey KeyCode, Shift
End Sub

Private Sub txtFind_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
End Sub

Private Sub HandleKey(KeyCode As Integer, ByVal Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn, vbKeyF3
      KeyCode = 0
      If Not m_Searching Then RaiseEvent Find((((Shift And vbShiftMask) = 0) Xor PrevHasFocus()))
    Case vbKeyEscape
      KeyCode = 0
      If m_Searching Then
        RaiseEvent CancelFind
      Else
        Me.Hide
        RaiseEvent Closed
      End If
  End Select
End Sub

'Enter on "< Find previous" searches backward (Shift+Enter there: forward).
Private Function PrevHasFocus() As Boolean
  On Error Resume Next
  PrevHasFocus = (Me.ActiveControl Is cmdFindPrev)
  On Error GoTo 0
End Function

'No beep for Enter and Esc (the pattern box itself never types them).
Private Sub Form_KeyPress(KeyAscii As Integer)
  If (KeyAscii = vbKeyReturn) Or (KeyAscii = vbKeyEscape) Then KeyAscii = 0
End Sub

'Closing the window hides it (it keeps what was typed); a search that runs is cancelled. The main window
'unloads it when it closes.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    If m_Searching Then RaiseEvent CancelFind
    Me.Hide
    RaiseEvent Closed
  End If
End Sub

VERSION 5.00
Begin VB.Form frmSave
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Save"
   ClientHeight    =   2700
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
   Icon            =   "frmSave.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   4590
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin DiskEditor.Frame fraSave
      Height          =   2595
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   4577
      Caption         =   "Save"
      Begin DiskEditor.RadioButton optSel
         Height          =   660
         Left            =   120
         TabIndex        =   1
         Top             =   360
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   1164
         Caption         =   "Selection"
         Value           =   -1  'True
      End
      Begin DiskEditor.RadioButton optSectors
         Height          =   660
         Left            =   2280
         TabIndex        =   2
         Top             =   360
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   1164
         Caption         =   "Sectors"
      End
      Begin DiskEditor.LabelW lblFirst
         Height          =   225
         Left            =   120
         TabIndex        =   3
         Top             =   1110
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   397
         Caption         =   "First sector"
      End
      Begin DiskEditor.LabelW lblLast
         Height          =   225
         Left            =   2280
         TabIndex        =   4
         Top             =   1110
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   397
         Caption         =   "Last sector"
      End
      Begin DiskEditor.TextBoxW txtFirst
         Height          =   315
         Left            =   120
         TabIndex        =   5
         Top             =   1380
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         MaxLength       =   20
      End
      Begin DiskEditor.TextBoxW txtLast
         Height          =   315
         Left            =   2280
         TabIndex        =   6
         Top             =   1380
         Width           =   2100
         _ExtentX        =   3704
         _ExtentY        =   556
         MaxLength       =   20
      End
      Begin DiskEditor.LabelW lblInfo
         Height          =   225
         Left            =   120
         TabIndex        =   7
         Top             =   1800
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   397
      End
      Begin DiskEditor.LabelW lblInfo2
         Height          =   225
         Left            =   120
         TabIndex        =   8
         Top             =   2025
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   397
      End
      Begin DiskEditor.Button cmdSaveAs
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   2130
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   556
         Caption         =   "Save as..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
End
Attribute VB_Name = "frmSave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The Save window (WORKPLAN T1.9): what to save, the selection or a range of whole sectors (first and last,
'in decimal or as 0x hex). The save itself runs in frmMain, which owns the source: this window raises
'SaveAs (frmMain asks for the file), and while a save runs its button says "Cancel". frmMain checks what
'is typed and shows what would be saved, or what is wrong, in the line above the button (Changed asks for
'that). It is owned by the main window, as Find is. Enter = Save as..., Esc = Cancel while a save runs,
'else it hides the window.

Public Event SaveAs()
Public Event CancelSave()
Public Event Changed()
Public Event Closed()   'the window hid itself (Esc or its close button): the main window takes the focus back

Private Const FRAME_WIDTH_PX As Long = 300

Private m_Saving As Boolean

Private Sub Form_Load()
  'As in the Find window: a click on these does what it does, but the focus stays where it is; only Tab
  'and Shift+Tab move it (owner, 2026-12-21, WORKPLAN T1.11).
  optSel.FocusOnClick = False
  optSectors.FocusOnClick = False
  cmdSaveAs.FocusOnClick = False
  MoveObjects
End Sub

'What the window shows: the selection, or the sectors First to Last.
Friend Sub SetValues(ByVal UseSelection As Boolean, ByVal First As Currency, ByVal Last As Currency)
  ChangedByCode = True
  If UseSelection Then optSel.Value = True Else optSectors.Value = True
  ChangedByCode = False
  txtFirst.Text = NumPlain(First)
  txtLast.Text = NumPlain(Last)
  SetEnabled
End Sub

Friend Property Get UseSelection() As Boolean
  UseSelection = optSel.Value
End Property

Friend Property Get FirstText() As String
  FirstText = txtFirst.Text
End Property

Friend Property Get LastText() As String
  LastText = txtLast.Text
End Property

'The two lines above the button: what would be saved, its size and its range ("2,097,152 bytes", "sectors
'100 to 4,195"), or (IsError) why nothing can be, in Line1. Two lines, so a big disk's range is not cut.
Friend Sub SetInfo(ByVal Line1 As String, ByVal Line2 As String, ByVal IsError As Boolean)
  lblInfo.ForeColor = IIf(IsError, COLOR_YELLOW, COLOR_TEXT_DISABLED)
  lblInfo.Caption = lblInfo.FitText(Line1)
  lblInfo2.ForeColor = lblInfo.ForeColor
  lblInfo2.Caption = lblInfo2.FitText(Line2)
End Sub

'The focus: in the first sector's box (its text selected) when sectors are saved, else on the button.
Friend Sub FocusStart()
  On Error Resume Next
  If optSectors.Value Then
    txtFirst.SelStart = 0
    txtFirst.SelLength = Len(txtFirst.Text)
    txtFirst.SetFocus
  Else
    cmdSaveAs.SetFocus
  End If
  On Error GoTo 0
End Sub

'While a save runs, the button is "Cancel" and the rest is locked.
Friend Sub SetSaving(ByVal Saving As Boolean)
  m_Saving = Saving
  If Saving Then cmdSaveAs.Caption = "Cancel" Else cmdSaveAs.Caption = "Save as..."
  SetEnabled
End Sub

Private Sub SetEnabled()
  optSel.Enabled = (Not m_Saving)
  optSectors.Enabled = (Not m_Saving)
  'Locked, not off, as Find's box (T1.11): a box that is off loses the focus.
  txtFirst.Locked = (m_Saving Or optSel.Value)
  txtLast.Locked = (m_Saving Or optSel.Value)
End Sub

'A number as the boxes show it: digits only (ParseNumber in frmMain reads it back).
Private Function NumPlain(ByVal Value As Currency) As String
  NumPlain = Format$(Value, "0")
End Function

'All positions come from here (Design.md, section 4), as in the Find window: one frame as wide as the main
'window's right column; the window sizes itself to it.
Private Sub MoveObjects()
  Dim pX As Long, pY As Long, iw As Long, y As Long, fw As Long, hw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  fw = (pX * FRAME_WIDTH_PX)
  fraSave.Move (pX * 3), (pY * 3), fw
  iw = ((fw - (pX * 16)) \ 2)
  optSel.Move (pX * 8), (pY * 24), iw
  optSectors.Move (optSel.Left + iw), optSel.Top, iw
  hw = (((fw - (pX * 16)) - (pX * 5)) \ 2)
  y = ((optSel.Top + optSel.Height) + (pY * 6))
  lblFirst.Move (pX * 8), y, hw, (pY * 15)
  lblLast.Move ((fw - (pX * 8)) - hw), y, hw, (pY * 15)
  y = ((y + (pY * 15)) + (pY * 3))
  txtFirst.Move (pX * 8), y, hw, (pY * 21)
  txtLast.Move ((fw - (pX * 8)) - hw), y, hw, (pY * 21)
  y = ((y + (pY * 21)) + (pY * 6))
  lblInfo.Move (pX * 8), y, (fw - (pX * 16)), (pY * 15)
  y = (y + (pY * 15))
  lblInfo2.Move (pX * 8), y, (fw - (pX * 16)), (pY * 15)
  y = ((y + (pY * 15)) + (pY * 6))
  cmdSaveAs.Move (pX * 8), y, (fw - (pX * 16)), (pY * 21)
  fraSave.Height = ((y + (pY * 21)) + (pY * 9))
  Me.Width = ((Me.Width - Me.ScaleWidth) + (fraSave.Width + (pX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (fraSave.Height + (pY * 6)))
MoveError:
  On Error GoTo 0
End Sub

Private Sub optSel_Click()
  SetEnabled
  RaiseEvent Changed
End Sub

Private Sub optSectors_Click()
  SetEnabled
  RaiseEvent Changed
End Sub

Private Sub txtFirst_Change()
  RaiseEvent Changed
End Sub

Private Sub txtLast_Change()
  RaiseEvent Changed
End Sub

Private Sub cmdSaveAs_Click()
  If m_Saving Then
    RaiseEvent CancelSave
  Else
    RaiseEvent SaveAs
  End If
End Sub

'Keys typed in a box do not reach KeyPreview (it is not a VB window): the boxes raise their own KeyDown,
'and all go to HandleKey.
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If txtFirst.HasFocus Or txtLast.HasFocus Then Exit Sub
  HandleKey KeyCode, Shift
End Sub

Private Sub txtFirst_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
End Sub

Private Sub txtLast_KeyDown(KeyCode As Integer, Shift As Integer)
  HandleKey KeyCode, Shift
End Sub

Private Sub HandleKey(KeyCode As Integer, ByVal Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      KeyCode = 0
      If Not m_Saving Then RaiseEvent SaveAs
    Case vbKeyEscape
      KeyCode = 0
      If m_Saving Then
        RaiseEvent CancelSave
      Else
        Me.Hide
        RaiseEvent Closed
      End If
  End Select
End Sub

'No beep for Enter and Esc.
Private Sub Form_KeyPress(KeyAscii As Integer)
  If (KeyAscii = vbKeyReturn) Or (KeyAscii = vbKeyEscape) Then KeyAscii = 0
End Sub

'Closing the window hides it; a save that runs is cancelled. The main window unloads it when it closes.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    If m_Saving Then RaiseEvent CancelSave
    Me.Hide
    RaiseEvent Closed
  End If
End Sub

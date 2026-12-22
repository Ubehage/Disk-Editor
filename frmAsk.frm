VERSION 5.00
Begin VB.Form frmAsk
   BackColor       =   &H00202020&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "DiskEditor"
   ClientHeight    =   2700
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   8500
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmAsk.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2700
   ScaleWidth      =   8500
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin DiskEditor.Frame fraAsk
      Height          =   2595
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   8400
      _ExtentX        =   14817
      _ExtentY        =   4577
      Caption         =   "Question"
      Begin VB.TextBox txtInput
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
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
         Height          =   315
         Left            =   120
         TabIndex        =   2
         Top             =   1000
         Visible         =   0   'False
         Width           =   8100
      End
      Begin DiskEditor.LabelW lblLine
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   1
         Top             =   400
         Width           =   8100
         _ExtentX        =   14287
         _ExtentY        =   397
      End
      Begin DiskEditor.CheckBox chkNoAsk
         Height          =   300
         Left            =   120
         TabIndex        =   3
         Top             =   1400
         Visible         =   0   'False
         Width           =   4000
         _ExtentX        =   7056
         _ExtentY        =   529
         Caption         =   "Do not ask again"
      End
      Begin DiskEditor.Button cmdYes
         Height          =   360
         Left            =   120
         TabIndex        =   4
         Top             =   2000
         Width           =   4000
         _ExtentX        =   7056
         _ExtentY        =   635
         Caption         =   "OK"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin DiskEditor.Button cmdNo
         Height          =   360
         Left            =   4300
         TabIndex        =   5
         Top             =   2000
         Width           =   4000
         _ExtentX        =   7056
         _ExtentY        =   635
         Caption         =   "Cancel"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
End
Attribute VB_Name = "frmAsk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'A question in DiskEditor's look (WORKPLAN T3.1, T3.2): a heading, lines of text (each in its own colour,
'long ones wrapped), and two buttons. As needed, a box for a value (Fill) and the check box "Do not ask
'again" (the write confirmation; ticking it first asks whether the last safety switch is to be turned off).
'Modal and owned by the window that asks. Enter = the first button, Esc and the close button = the second.
'Make a new one for each question: Set f = New frmAsk, AddLine..., f.Ask(...), read InputText/NoAsk, Unload f.

Private Const FRAME_WIDTH_PX As Long = 560
Private Const WRAP_CHARS As Long = 76         'Consolas: the characters a line holds

Private m_Lines() As String
Private m_Colors() As Long
Private m_LineCount As Long
Private m_ShowInput As Boolean
Private m_ShowNoAsk As Boolean
Private m_Answer As Boolean

'A line of text (wrapped at spaces when it is too long).
Friend Sub AddLine(ByVal Text As String, Optional ByVal Color As Long = COLOR_TEXT)
  Dim cut As Long
  Do
    If Len(Text) <= WRAP_CHARS Then
      PutLine Text, Color
      Exit Do
    End If
    cut = InStrRev(Left$(Text, (WRAP_CHARS + 1)), " ")
    If cut <= 1 Then cut = (WRAP_CHARS + 1)
    PutLine RTrim$(Left$(Text, (cut - 1))), Color
    Text = LTrim$(Mid$(Text, cut))
  Loop While Len(Text) > 0
End Sub

Private Sub PutLine(ByVal Text As String, ByVal Color As Long)
  ReDim Preserve m_Lines(0 To m_LineCount)
  ReDim Preserve m_Colors(0 To m_LineCount)
  m_Lines(m_LineCount) = Text
  m_Colors(m_LineCount) = Color
  m_LineCount = (m_LineCount + 1)
End Sub

'Shows the question over Owner and waits. True = the first button (YesText) or Enter.
Friend Function Ask(Owner As Form, ByVal Title As String, ByVal Heading As String, ByVal YesText As String, ByVal NoText As String, Optional ByVal ShowInput As Boolean = False, Optional ByVal ShowNoAsk As Boolean = False, Optional ByVal YesStyle As Button_Style = bsNormalDark) As Boolean
  Dim i As Long
  m_ShowInput = ShowInput
  m_ShowNoAsk = ShowNoAsk
  Me.Caption = Title
  fraAsk.Caption = Heading
  cmdYes.Caption = YesText
  cmdYes.ButtonStyle = YesStyle
  cmdNo.Caption = NoText
  For i = 1 To (m_LineCount - 1)
    Load lblLine(i)
    lblLine(i).Visible = True
  Next i
  MoveObjects
  Me.Move (Owner.Left + ((Owner.Width - Me.Width) \ 2)), (Owner.Top + ((Owner.Height - Me.Height) \ 2))
  m_Answer = False
  Me.Show vbModal, Owner
  Ask = m_Answer
End Function

Friend Property Get InputText() As String
  InputText = txtInput.Text
End Property

Friend Property Let InputText(ByVal New_Text As String)
  txtInput.Text = New_Text
End Property

'"Do not ask again" ticked (and its warning agreed to).
Friend Property Get NoAsk() As Boolean
  NoAsk = (chkNoAsk.Value = vbChecked)
End Property

Private Sub MoveObjects()
  Dim pX As Long, pY As Long, fw As Long, y As Long, i As Long, bw As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  fw = (pX * FRAME_WIDTH_PX)
  fraAsk.Move (pX * 3), (pY * 3), fw
  y = (pY * 26)
  For i = 0 To (m_LineCount - 1)
    lblLine(i).Move (pX * 8), y, (fw - (pX * 16)), (pY * 15)
    lblLine(i).ForeColor = m_Colors(i)
    lblLine(i).Caption = lblLine(i).FitText(m_Lines(i))
    y = (y + (pY * 15))
  Next i
  lblLine(0).Visible = (m_LineCount > 0)
  txtInput.Visible = m_ShowInput
  If m_ShowInput Then
    y = (y + (pY * 8))
    txtInput.Move (pX * 8), y, (fw - (pX * 16)), (pY * 21)
    y = (y + (pY * 21))
  End If
  chkNoAsk.Visible = m_ShowNoAsk
  If m_ShowNoAsk Then
    y = (y + (pY * 8))
    chkNoAsk.Move (pX * 8), y, (fw - (pX * 16))
    y = (y + chkNoAsk.Height)
  End If
  y = (y + (pY * 12))
  bw = (((fw - (pX * 16)) - (pX * 5)) \ 2)
  cmdYes.Move (pX * 8), y, bw, (pY * 24)
  cmdNo.Move ((fw - (pX * 8)) - bw), y, bw, (pY * 24)
  fraAsk.Height = ((y + (pY * 24)) + (pY * 9))
  Me.Width = ((Me.Width - Me.ScaleWidth) + (fraAsk.Width + (pX * 6)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (fraAsk.Height + (pY * 6)))
MoveError:
  On Error GoTo 0
End Sub

Private Sub Form_Activate()
  On Error Resume Next
  If m_ShowInput Then
    txtInput.SelStart = 0
    txtInput.SelLength = Len(txtInput.Text)
    txtInput.SetFocus
  Else
    cmdYes.SetFocus
  End If
  On Error GoTo 0
End Sub

Private Sub Answer(ByVal Yes As Boolean)
  m_Answer = Yes
  Me.Hide
End Sub

Private Sub cmdYes_Click()
  Answer True
End Sub

Private Sub cmdNo_Click()
  Answer False
End Sub

'Ticking "Do not ask again" turns off the last safety switch: it is ticked only when the user agrees to that.
Private Sub chkNoAsk_Click()
  Dim f As frmAsk, ok As Boolean
  If chkNoAsk.Value <> vbChecked Then Exit Sub
  Set f = New frmAsk
  f.AddLine "This turns off the last safety switch.", COLOR_YELLOW
  f.AddLine ""
  f.AddLine "Until DiskEditor is closed, Ctrl+S writes the changes at once: no list of what changes, and no question."
  f.AddLine ""
  f.AddLine "What stays: DiskEditor writes to the disk of the running Windows only when that is allowed in the Open menu, and then still asks before every write; it locks a volume before it writes into it (or asks first); writes nothing if a byte it changed has since been changed by something else, and reads every sector back after writing."
  ok = f.Ask(Me, "DiskEditor", "Do not ask again?", "Turn it off", "Keep asking", False, False, bsRed)
  Unload f
  Set f = Nothing
  If Not ok Then
    ChangedByCode = True
    chkNoAsk.Value = vbUnchecked
    ChangedByCode = False
  End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      KeyCode = 0
      Answer True
    Case vbKeyEscape
      KeyCode = 0
      Answer False
  End Select
End Sub

'No beep for Enter and Esc.
Private Sub Form_KeyPress(KeyAscii As Integer)
  If (KeyAscii = vbKeyReturn) Or (KeyAscii = vbKeyEscape) Then KeyAscii = 0
End Sub

'The close button = the second button.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    Answer False
  End If
End Sub

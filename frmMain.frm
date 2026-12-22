VERSION 5.00
Begin VB.Form frmMain
   BackColor       =   &H00202020&
   BorderStyle     =   2  'Sizable
   Caption         =   "DiskEditor"
   ClientHeight    =   11100
   ClientLeft      =   60
   ClientTop       =   360
   ClientWidth     =   14010
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   11100
   ScaleWidth      =   14010
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   3  'Windows Default
   Begin DiskEditor.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   345
      Left            =   0
      TabIndex        =   20
      Top             =   10755
      Width           =   14010
      _ExtentX        =   24712
      _ExtentY        =   609
   End
   Begin DiskEditor.Frame fraView
      Height          =   10500
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   9300
      _ExtentX        =   16404
      _ExtentY        =   18521
      Caption         =   "No source open"
      Begin DiskEditor.HexView hexMain
         Height          =   10000
         Left            =   60
         TabIndex        =   23
         Top             =   390
         Width           =   9180
         _ExtentX        =   16193
         _ExtentY        =   17639
      End
   End
   Begin DiskEditor.Frame fraSource
      Height          =   2000
      Left            =   9500
      TabIndex        =   1
      Top             =   45
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   3528
      Caption         =   "Source"
      Begin DiskEditor.Button cmdOpen
         Height          =   315
         Left            =   3300
         TabIndex        =   2
         Top             =   360
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   556
         Caption         =   "Open..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin DiskEditor.Button cmdAdmin
         Height          =   315
         Left            =   120
         TabIndex        =   3
         Top             =   1500
         Visible         =   0   'False
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   556
         Caption         =   "Restart as administrator"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin DiskEditor.LabelW lblWarn
         Height          =   225
         Left            =   120
         TabIndex        =   9
         Top             =   1200
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   397
         ForeColor       =   &H004BC5E5&
      End
      Begin DiskEditor.LabelW lblSrc
         Height          =   225
         Index           =   4
         Left            =   120
         TabIndex        =   8
         Top             =   1050
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   397
      End
      Begin DiskEditor.LabelW lblSrc
         Height          =   225
         Index           =   3
         Left            =   120
         TabIndex        =   7
         Top             =   900
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   397
      End
      Begin DiskEditor.LabelW lblSrc
         Height          =   225
         Index           =   2
         Left            =   120
         TabIndex        =   6
         Top             =   750
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   397
      End
      Begin DiskEditor.LabelW lblSrc
         Height          =   225
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   397
      End
      Begin DiskEditor.LabelW lblSrc
         Height          =   225
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   400
         Width           =   3100
         _ExtentX        =   5468
         _ExtentY        =   397
         FontBold        =   -1  'True
      End
   End
   Begin DiskEditor.Frame fraStruct
      Height          =   4000
      Left            =   9500
      TabIndex        =   10
      Top             =   2200
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   7056
      Caption         =   "Structure"
      Begin DiskEditor.Button cmdCloseMap
         Height          =   315
         Left            =   3300
         TabIndex        =   25
         Top             =   360
         Visible         =   0   'False
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   556
         Caption         =   "Close"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin DiskEditor.LabelW lblMap
         Height          =   225
         Left            =   120
         TabIndex        =   26
         Top             =   400
         Visible         =   0   'False
         Width           =   3100
         _ExtentX        =   5468
         _ExtentY        =   397
         FontBold        =   -1  'True
      End
      Begin DiskEditor.StructView structMain
         Height          =   3500
         Left            =   60
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   390
         Width           =   4380
         _ExtentX        =   7726
         _ExtentY        =   6174
      End
   End
   Begin DiskEditor.Frame fraGoto
      Height          =   2100
      Left            =   9500
      TabIndex        =   11
      Top             =   6300
      Width           =   4500
      _ExtentX        =   7938
      _ExtentY        =   3704
      Caption         =   "Go to"
      Begin DiskEditor.RadioButton optSector
         Height          =   660
         Left            =   120
         TabIndex        =   12
         Top             =   390
         Width           =   1400
         _ExtentX        =   2469
         _ExtentY        =   1164
         Caption         =   "Sector"
         Value           =   -1  'True
      End
      Begin DiskEditor.RadioButton optOffset
         Height          =   660
         Left            =   1550
         TabIndex        =   13
         Top             =   390
         Width           =   1400
         _ExtentX        =   2469
         _ExtentY        =   1164
         Caption         =   "Offset"
      End
      Begin DiskEditor.RadioButton optCluster
         Height          =   660
         Left            =   2980
         TabIndex        =   14
         Top             =   390
         Width           =   1400
         _ExtentX        =   2469
         _ExtentY        =   1164
         Caption         =   "Cluster"
      End
      Begin VB.TextBox txtGoto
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
         TabIndex        =   15
         Top             =   1150
         Width           =   3300
      End
      Begin DiskEditor.Button cmdGo
         Height          =   315
         Left            =   3500
         TabIndex        =   16
         Top             =   1150
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         Caption         =   "Go"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin DiskEditor.Button cmdPrev
         Height          =   315
         Left            =   120
         TabIndex        =   17
         Top             =   1600
         Width           =   2000
         _ExtentX        =   3528
         _ExtentY        =   556
         Caption         =   "< Previous sector"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin DiskEditor.Button cmdNext
         Height          =   315
         Left            =   2200
         TabIndex        =   18
         Top             =   1600
         Width           =   2000
         _ExtentX        =   3528
         _ExtentY        =   556
         Caption         =   "Next sector >"
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
   End
   Begin DiskEditor.Button cmdFind
      Height          =   540
      Left            =   9500
      TabIndex        =   19
      Top             =   8600
      Width           =   2200
      _ExtentX        =   3881
      _ExtentY        =   953
      Caption         =   "Find..."
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin DiskEditor.Button cmdSave
      Height          =   540
      Left            =   11800
      TabIndex        =   21
      Top             =   8600
      Width           =   2200
      _ExtentX        =   3881
      _ExtentY        =   953
      Caption         =   "Save..."
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin DiskEditor.CheckBox chkOnTop
      Height          =   300
      Left            =   9500
      TabIndex        =   22
      Top             =   9300
      Width           =   3300
      _ExtentX        =   5821
      _ExtentY        =   529
      Caption         =   "Keep this window on top"
   End
   Begin DiskEditor.CheckBox chkWrite
      Height          =   300
      Left            =   9500
      TabIndex        =   27
      Top             =   9000
      Width           =   3300
      _ExtentX        =   5821
      _ExtentY        =   529
      Caption         =   "Write mode"
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'DiskEditor's main window (WORKPLAN, "The window"): the view of the source on the left (grows with the
'window), and at the right a column of fixed width with Source, Structure, Go to, Find/Save and "Keep this
'window on top". Bytes are changed in memory while "Write mode" is ticked, and Ctrl+S writes them
'(WORKPLAN, Phase 3; owner, 2026-12-21).

Private Const RIGHT_WIDTH_PX As Long = 300
Private Const MENU_DISK As Long = 1000      'Open menu: 1000 + index in Disks()
Private Const MENU_VOLUME As Long = 2000    '2000 + index in Volumes()
Private Const MENU_FILE As Long = 3000
Private Const MENU_MAP As Long = 3001       'Cluster map of a file... (WORKPLAN T1.7)
Private Const MENU_WINWRITE As Long = 3002  'Allow writing to the Windows disk (WORKPLAN T3.4)
Private Const MENU_COPY_HEX As Long = 4000  'the view's menu (WORKPLAN T1.9)
Private Const MENU_COPY_TEXT As Long = 4001
Private Const MENU_SAVE_SEL As Long = 4002
Private Const COPY_MAX_BYTES As Long = 1048576  'the most Copy puts on the clipboard; more is for Save
Private Const KEY_APPS As Integer = 93       'the menu key
Private Const MENU_FILL As Long = 4003      'the view's menu in Write mode (WORKPLAN T3.1)
Private Const MENU_DROP As Long = 4004
Private Const FILL_MAX_BYTES As Long = 16777216   'the most Fill changes at once
Private Const CONFIRM_MAX_RUNS As Long = 5        'runs of changed bytes the write confirmation lists
Private Const CONFIRM_MAX_BYTES As Long = 16      'bytes it shows of one run
Private Const BAD_NAME_CHARS As String = "\/:*?""<>|"

Private Type FM_POINT
  X As Long
  Y As Long
End Type

Private Type FM_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Declare Function FM_GetCursorPos Lib "user32" Alias "GetCursorPos" (lpPoint As FM_POINT) As Long
Private Declare Function FM_GetWindowRect Lib "user32" Alias "GetWindowRect" (ByVal hWnd As Long, lpRect As FM_RECT) As Long
Private Declare Function FM_SetForegroundWindow Lib "user32" Alias "SetForegroundWindow" (ByVal hWnd As Long) As Long
Private Declare Function FM_SetWindowPos Lib "user32" Alias "SetWindowPos" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cX As Long, ByVal cY As Long, ByVal wFlags As Long) As Long
Private Declare Sub FM_Sleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)

'Copy tries the clipboard again while another program has it open (owner, 2026-12-22; WORKPLAN T3.3: Windows'
'Clipboard User Service, cbdhsvc, opens it for about 0.1-0.2 s after every copy, VirtualBox's VBoxTray too).
Private Const CLIP_TRIES As Long = 10
Private Const CLIP_WAIT_MS As Long = 50

Private WithEvents OpenMenu As frmMenu
Attribute OpenMenu.VB_VarHelpID = -1

Private Reader As DiskReader
Private SourceName As String      '"Disk 1", "E:", the file's name: for the frame title and the status bar
Private SourceDisk As Long        'the open disk's number, the volume's first disk; -1 = none
Private SourceIndex As Long       'index in Disks() or Volumes() of the open source, -1 = none
Private m_Message As String       'a message for the status bar until the next action
Private m_StructKey As String     'its title and start: the panel is filled again only when it changes
Private m_FieldStart As Currency  'the field band set in the view
Private m_FieldLength As Long
Private m_MapShown As Boolean     'the Structure panel shows a file's cluster map (WORKPLAN T1.7)

'Find (WORKPLAN T1.8)
Private WithEvents FindWin As frmFind
Attribute FindWin.VB_VarHelpID = -1
Private m_FindKind As FindKind    'what was searched last (F3 searches it again)
Private m_FindText As String
Private m_FindCase As Boolean
Private m_Searching As Boolean
Private m_CancelFind As Boolean
Private m_UnloadAfterFind As Boolean  'the window was closed during a search or a save: it closes when that ends
Private m_LastFound As Currency   'the match found last (-1: none); Find next goes on after it
Private m_LastLen As Long
Private WithEvents SaveWin As frmSave   'WORKPLAN T1.9
Private WithEvents CopyMenu As frmMenu
Private m_Saving As Boolean
Private m_CancelSave As Boolean
Private m_NoAsk As Boolean        '"Do not ask again" chosen at a write: Ctrl+S writes at once until DiskEditor closes (T3.2)
Private m_WinWrite As Boolean     '"Allow writing to the Windows disk" (Open menu): until DiskEditor closes, never saved (T3.4)

Friend Sub SetForm()
  Me.Caption = GetApplicationName
  Set Reader = New DiskReader
  SourceIndex = -1
  SourceDisk = -1
  m_LastFound = -1
  LoadUISettings
  SetFeatureState
  ShowSource
  MoveObjects
  Me.Show
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  WindowHook Me.hWnd
End Sub

'The mouse wheel (modWindow) scrolls the Structure list when the mouse is over it, else the view.
Friend Sub WheelScroll(ByVal Notches As Double)
  Dim pt As FM_POINT, r As FM_RECT
  Call FM_GetCursorPos(pt)
  Call FM_GetWindowRect(structMain.hWnd, r)
  If (pt.X >= r.Left) And (pt.X < r.Right) And (pt.Y >= r.Top) And (pt.Y < r.Bottom) Then
    structMain.Wheel Notches
  Else
    hexMain.Wheel Notches
  End If
End Sub

'All positions come from here (Design.md, section 4). The right column keeps its width; the view grows.
'Source sits at the top; Go to, the buttons and "Keep this window on top" at the bottom; Structure takes the
'height between them.
Private Sub MoveObjects()
  Dim pX As Long, pY As Long, w As Long, h As Long, rx As Long, rw As Long, y As Long, iw As Long, i As Long, lh As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  w = Me.ScaleWidth
  h = (Me.ScaleHeight - Status1.Height)
  rw = (pX * RIGHT_WIDTH_PX)
  rx = ((w - (pX * 3)) - rw)
  fraView.Move (pX * 3), (pY * 3), ((rx - (pX * 8)) - (pX * 3)), (h - (pY * 6))
  hexMain.Move (pX * 4), (pY * 26), (fraView.Width - (pX * 8)), (fraView.Height - (pY * 30))
  'Source
  iw = (rw - (pX * 16))
  lh = (pY * 16)
  fraSource.Move rx, (pY * 3), rw
  cmdOpen.Move ((rw - (pX * 8)) - (pX * 70)), (pY * 24), (pX * 70), (pY * 21)
  lblSrc(0).Move (pX * 8), (cmdOpen.Top + ((cmdOpen.Height - lh) \ 2)), ((cmdOpen.Left - (pX * 13)) - pX), lh
  y = ((cmdOpen.Top + cmdOpen.Height) + (pY * 4))
  'The warning (yellow) comes first when it explains the lines under it (no admin rights), else last.
  If (Len(lblWarn.Caption) > 0) And cmdAdmin.Visible And (Not Reader.IsOpen) Then
    lblWarn.Move (pX * 8), y, iw, lh
    y = (y + lh)
  End If
  For i = 1 To 4
    lblSrc(i).Move (pX * 8), y, iw, lh
    'An empty line is hidden: the label has a window (LabelW, T1.11), which would cover what lies under it.
    lblSrc(i).Visible = (Len(lblSrc(i).Caption) > 0)
    If Len(lblSrc(i).Caption) > 0 Then y = (y + lh)
  Next i
  If (Len(lblWarn.Caption) > 0) And Not (cmdAdmin.Visible And (Not Reader.IsOpen)) Then
    lblWarn.Move (pX * 8), y, iw, lh
    y = (y + lh)
  End If
  If cmdAdmin.Visible Then
    cmdAdmin.Move (pX * 8), (y + (pY * 5)), iw, (pY * 21)
    y = ((cmdAdmin.Top + cmdAdmin.Height) + pY)
  End If
  fraSource.Height = (y + (pY * 9))
  'From the bottom up: "Keep this window on top", "Write mode", Find/Save, Go to.
  chkOnTop.Move (rx + (pX * 2)), (h - (pY * 3) - chkOnTop.Height)
  chkWrite.Move (rx + (pX * 2)), ((chkOnTop.Top - (pY * 2)) - chkWrite.Height), chkOnTop.Width
  cmdFind.Move rx, ((chkWrite.Top - (pY * 8)) - (pY * 36)), ((rw - (pX * 8)) \ 2), (pY * 36)
  cmdSave.Move ((rx + rw) - cmdFind.Width), cmdFind.Top, cmdFind.Width, cmdFind.Height
  fraGoto.Move rx, ((cmdFind.Top - (pY * 8)) - (pY * 139)), rw, (pY * 139)
  iw = ((rw - (pX * 16)) \ 3)
  optSector.Move (pX * 8), (pY * 24), iw
  optOffset.Move (optSector.Left + iw), optSector.Top, iw
  optCluster.Move (optOffset.Left + iw), optSector.Top, iw
  y = ((optSector.Top + optSector.Height) + (pY * 6))
  cmdGo.Move ((rw - (pX * 8)) - (pX * 44)), y, (pX * 44), (pY * 21)
  txtGoto.Move (pX * 8), y, ((cmdGo.Left - (pX * 5)) - (pX * 8)), (pY * 21)
  y = ((y + (pY * 21)) + (pY * 8))
  cmdPrev.Move (pX * 8), y, (((rw - (pX * 16)) - (pX * 5)) \ 2), (pY * 21)
  cmdNext.Move ((rw - (pX * 8)) - cmdPrev.Width), y, cmdPrev.Width, (pY * 21)
  fraStruct.Move rx, ((fraSource.Top + fraSource.Height) + (pY * 8)), rw
  fraStruct.Height = ((fraGoto.Top - (pY * 8)) - fraStruct.Top)
  If m_MapShown Then
    'The cluster map (WORKPLAN T1.7): the file's name and "Close" as the Source panel's top row, the list under it.
    cmdCloseMap.Move ((rw - (pX * 8)) - (pX * 70)), (pY * 24), (pX * 70), (pY * 21)
    lblMap.Move (pX * 8), (cmdCloseMap.Top + ((cmdCloseMap.Height - lh) \ 2)), ((cmdCloseMap.Left - (pX * 13)) - pX), lh
    y = ((cmdCloseMap.Top + cmdCloseMap.Height) + (pY * 6))
    structMain.Move (pX * 4), y, (fraStruct.Width - (pX * 8)), ((fraStruct.Height - y) - (pY * 4))
  Else
    structMain.Move (pX * 4), (pY * 26), (fraStruct.Width - (pX * 8)), (fraStruct.Height - (pY * 30))
  End If
MoveError:
  On Error GoTo 0
End Sub

'Go to and Find work when a source is open; Cluster when it holds a FAT or exFAT volume (WORKPLAN T1.5,
'T1.6, T1.8). While a search runs, nothing may close the source: Open... and the restart are off. Save
'comes with its own task (T1.9); until then it is off.
Private Sub SetFeatureState()
  Dim isOpen As Boolean
  isOpen = hexMain.HasSource
  optSector.Enabled = isOpen
  optOffset.Enabled = isOpen
  optCluster.Enabled = (isOpen And (FsVolumeCount() > 0))
  If (optCluster.Enabled = False) And optCluster.Value Then optSector.Value = True
  txtGoto.Enabled = isOpen
  cmdGo.Enabled = isOpen
  cmdPrev.Enabled = isOpen
  cmdNext.Enabled = isOpen
  cmdFind.Enabled = isOpen
  cmdSave.Enabled = isOpen
  cmdOpen.Enabled = (Not (m_Searching Or m_Saving))
  cmdAdmin.Enabled = (Not (m_Searching Or m_Saving))
  chkWrite.Enabled = (isOpen And (Not (m_Searching Or m_Saving)))
End Sub

'The Source panel and the status bar for what is open (or not).
Private Sub ShowSource()
  Dim t(0 To 4) As String, warn As String, i As Long, admin As Boolean
  admin = IsAdmin()
  If Not Reader.IsOpen Then
    t(0) = "No source open"
    If admin Then
      t(1) = "Open... chooses a disk, a volume"
      t(2) = "or a file."
    Else
      warn = "Not running as administrator."
      t(1) = "Only files can be opened. Disks"
      t(2) = "and volumes need administrator rights."
    End If
    fraView.Caption = "No source open"
  Else
    Select Case Reader.Kind
      Case skDisk
        With Disks(SourceIndex)
          t(0) = ("Disk " & CStr(.Number) & ": " & .Model)
          t(1) = (SizeText(.Size) & ", " & NumText(Reader.SectorCount) & " sectors")
          t(2) = (CStr(.SectorSize) & " bytes/sector" & PhysicalText(.PhysicalSectorSize))
          t(3) = (StyleText(.Style) & PartitionText(.Style, .PartitionCount))
          t(4) = VolumesOnDisk(.Number)
          If .HoldsWindows Then
            If m_WinWrite Then warn = "Holds Windows. Writing allowed." Else warn = "Holds the running Windows."
          End If
        End With
      Case skVolume
        With Volumes(SourceIndex)
          t(0) = ("Volume " & VolumeName(SourceIndex))
          t(1) = (SizeText(Reader.Size) & ", " & NumText(Reader.SectorCount) & " sectors")
          t(2) = (CStr(Reader.SectorSize) & " bytes/sector, " & .FileSystem)
          If .DiskNumber >= 0 Then t(3) = ("On disk " & CStr(.DiskNumber) & " at sector " & NumText(Int(.Offset / Reader.SectorSize)))
          If .ExtentCount > 1 Then t(3) = (t(3) & " (+" & CStr(.ExtentCount - 1) & " more)")
          If Len(.Label) > 0 Then t(4) = ("Label: " & .Label)
          If .HoldsWindows Then warn = ("Running Windows: " & .WindowsRole & ".")
          'Shorter while writing is allowed: the panel is 300 px wide (T3.4).
          If m_WinWrite And VolumeOnWindowsDisk(SourceIndex) Then
            If .HoldsWindows Then warn = "Used by Windows. Writing allowed." Else warn = "On the Windows disk. Writing allowed."
          End If
        End With
      Case Else
        t(0) = ("File: " & FileTitle(Reader.Path))
        t(1) = (SizeText(Reader.Size) & ", " & NumText(Reader.Size) & " bytes")
        t(2) = (NumText(Reader.SectorCount) & " units of " & CStr(Reader.SectorSize) & " bytes")
        t(3) = Reader.Path
    End Select
    fraView.Caption = SourceName
  End If
  For i = 0 To 4
    lblSrc(i).Caption = lblSrc(i).FitText(t(i))
  Next i
  lblWarn.Caption = warn
  lblWarn.Visible = (Len(warn) > 0)
  cmdAdmin.Visible = (Not admin)
  UpdateStatus
  MoveObjects
End Sub

'The status bar (WORKPLAN T1.3): a message until the next action, else the source and the cursor's
'sector and offset, inside a volume its sector there and the cluster ("--" until the file system views of
'T1.5 and T1.6 know it). "Read-only" at the right while a source is open.
Private Sub UpdateStatus()
  Dim s As String, r As String
  If Len(m_Message) > 0 Then
    s = m_Message
  ElseIf hexMain.HasSource Then
    s = PositionText()
  ElseIf Reader.IsOpen Then
    s = (SourceName & " open, read-only.")
  Else
    s = "No source open."
  End If
  If Reader.IsOpen Then
    If chkWrite.Value <> vbChecked Then
      r = "Read-only"
    ElseIf Reader.ChangedSectors > 0 Then
      r = ("Write mode " & Chr$(183) & " " & NumText(Reader.ChangedSectors) & " changed")
    Else
      r = "Write mode"
    End If
    'Only in Write mode: "Read-only" with "Windows disk" beside it read as a contradiction (owner, 2026-12-22).
    If (chkWrite.Value = vbChecked) And m_WinWrite And SourceHoldsWindows() Then r = (r & " " & Chr$(183) & " Windows disk")
  End If
  If Status1.Text <> s Then Status1.Text = s
  If Status1.RightText <> r Then Status1.RightText = r
End Sub

Private Function PositionText() As String
  Dim s As String, sec As Currency, vi As Long, vs As Currency
  sec = hexMain.CursorSector
  s = (SourceName & "   Sector " & NumText(sec) & "   Offset 0x" & HexText(hexMain.CursorPos))
  Select Case Reader.Kind
    Case skDisk
      If VolumeOfSector(sec, vi, vs) Then s = (s & "   " & VolumeName(vi) & " sector " & NumText(vs) & "   Cluster " & ClusterText())
    Case skVolume
      s = (s & "   Cluster " & ClusterText())
    Case Else
      If FsVolumeCount() > 0 Then s = (s & "   Cluster " & ClusterText())
  End Select
  If hexMain.SelLength > 1 Then s = (s & "   Selected " & NumText(hexMain.SelLength) & " bytes")
  PositionText = s
End Function

'The cluster under the cursor in a FAT or exFAT volume (WORKPLAN T1.5, T1.6); "--" outside a data area.
Private Function ClusterText() As String
  Dim vi As Long, c As Long
  ClusterText = "--"
  vi = FsVolumeAt(hexMain.CursorPos)
  If vi < 0 Then Exit Function
  c = FsClusterAt(vi, hexMain.CursorPos)
  If c >= 0 Then ClusterText = NumText(c)
End Function

'The volume a sector of the open disk lies in, and its sector there. False outside every volume (and for a
'volume of more than one extent, whose other parts are not known here).
Private Function VolumeOfSector(ByVal Sector As Currency, Index As Long, VolumeSector As Currency) As Boolean
  Dim i As Long, ss As Long, first As Currency, n As Currency
  ss = Reader.SectorSize
  If (ss <= 0) Or (SourceIndex < 0) Or (Reader.Kind <> skDisk) Then Exit Function
  For i = 0 To (VolumeCount - 1)
    With Volumes(i)
      If (.DiskNumber = Disks(SourceIndex).Number) And (.ExtentCount = 1) Then
        first = Int(CDbl(.Offset) / ss)
        n = Int(CDbl(.Size) / ss)
        If (Sector >= first) And (Sector < (first + n)) Then
          Index = i
          VolumeSector = (Sector - first)
          VolumeOfSector = True
          Exit Function
        End If
      End If
    End With
  Next i
End Function

Private Function PhysicalText(ByVal PhysicalSize As Long) As String
  If PhysicalSize > 0 Then PhysicalText = (" (physical " & CStr(PhysicalSize) & ")")
End Function

Private Function StyleText(ByVal Style As Long) As String
  Select Case Style
    Case PARTSTYLE_MBR
      StyleText = "MBR"
    Case PARTSTYLE_GPT
      StyleText = "GPT"
    Case PARTSTYLE_RAW
      StyleText = "Not initialized"
    Case Else
      StyleText = "Partition style unknown"
  End Select
End Function

Private Function PartitionText(ByVal Style As Long, ByVal Count As Long) As String
  If (Style <> PARTSTYLE_MBR) And (Style <> PARTSTYLE_GPT) Then Exit Function
  If Count = 1 Then PartitionText = ", 1 partition" Else PartitionText = (", " & CStr(Count) & " partitions")
End Function

'"Volumes: C: E:, +2 without a letter" for the volumes on a disk.
Private Function VolumesOnDisk(ByVal Number As Long) As String
  Dim i As Long, s As String, n As Long
  For i = 0 To (VolumeCount - 1)
    If InStr(Volumes(i).ExtentDisks, ("," & CStr(Number) & ",")) > 0 Then
      If Len(Volumes(i).Paths) > 0 Then s = (s & " " & VolumeName(i)) Else n = (n + 1)
    End If
  Next i
  If n > 0 Then
    If Len(s) > 0 Then s = (s & ",")
    s = (s & " +" & CStr(n) & " without a letter")
  End If
  If Len(s) > 0 Then VolumesOnDisk = ("Volumes:" & s)
End Function

'"E:" (or the first mount point), or the label, or "(no letter)".
Private Function VolumeName(ByVal Index As Long) As String
  Dim p As String, k As Long
  With Volumes(Index)
    p = .Paths
    k = InStr(p, "  ")
    If k > 0 Then p = Left$(p, (k - 1))
    If (Len(p) = 3) And (Right$(p, 2) = ":\") Then p = Left$(p, 2)
    If Len(p) = 0 Then
      If Len(.Label) > 0 Then p = .Label Else p = "(no letter)"
    End If
  End With
  VolumeName = p
End Function

Private Function FileTitle(ByVal Path As String) As String
  Dim k As Long
  k = InStrRev(Path, "\")
  If k > 0 Then FileTitle = Mid$(Path, (k + 1)) Else FileTitle = Path
End Function

'The Open menu (WORKPLAN, "The window"): disks and volumes (with administrator rights), then "File...".
'vbTab ends a column of a row: frmMenu puts each column in its place, also after a wider character (WORKPLAN T1.12).
Private Sub cmdOpen_Click()
  Dim i As Long, cur As Boolean
  ListDisksAndVolumes
  If OpenMenu Is Nothing Then Set OpenMenu = New frmMenu
  OpenMenu.MenuClear
  If IsAdmin() Then
    OpenMenu.MenuAddHeading "Disks"
    For i = 0 To (DiskCount - 1)
      With Disks(i)
        cur = (Reader.IsOpen And (Reader.Kind = skDisk) And (Reader.Path = .Path))
        OpenMenu.MenuAdd (PadRight("Disk " & CStr(.Number), 8) & vbTab & PadRight(.Model, 26) & vbTab & PadLeft(SizeText(.Size), 11) & vbTab & "  " & PadRight(ShortStyle(.Style), 4)), (MENU_DISK + i), cur, IIf(.HoldsWindows, "Windows", "")
      End With
    Next i
    OpenMenu.MenuAddSeparator
    OpenMenu.MenuAddHeading "Volumes"
    For i = 0 To (VolumeCount - 1)
      With Volumes(i)
        If .DiskNumber >= 0 Then
          cur = (Reader.IsOpen And (Reader.Kind = skVolume) And (Reader.Path = VolumeOpenPath(i)))
          OpenMenu.MenuAdd (PadRight(VolumeName(i), 12) & vbTab & PadRight(.Label, 14) & vbTab & PadRight(.FileSystem, 7) & vbTab & PadLeft(SizeText(.Size), 11) & vbTab & "  Disk " & CStr(.DiskNumber)), (MENU_VOLUME + i), cur, IIf(.HoldsWindows, "Windows", "")
        End If
      End With
    Next i
    OpenMenu.MenuAddSeparator
  End If
  OpenMenu.MenuAdd "File...", MENU_FILE, (Reader.IsOpen And (Reader.Kind = skFile))
  OpenMenu.MenuAdd "Cluster map of a file...", MENU_MAP, m_MapShown
  If IsAdmin() Then
    OpenMenu.MenuAddSeparator
    OpenMenu.MenuAddHeading "Advanced"
    OpenMenu.MenuAdd "Allow writing to the Windows disk", MENU_WINWRITE, m_WinWrite
  End If
  OpenMenu.MenuShow Me
End Sub

Private Function ShortStyle(ByVal Style As Long) As String
  Select Case Style
    Case PARTSTYLE_MBR
      ShortStyle = "MBR"
    Case PARTSTYLE_GPT
      ShortStyle = "GPT"
    Case PARTSTYLE_RAW
      ShortStyle = "RAW"
  End Select
End Function

'A volume is opened as "\\?\Volume{...}", without the last "\".
Private Function VolumeOpenPath(ByVal Index As Long) As String
  Dim p As String
  p = Volumes(Index).GuidPath
  If Right$(p, 1) = "\" Then p = Left$(p, (Len(p) - 1))
  VolumeOpenPath = p
End Function

Private Sub OpenMenu_Chosen(ByVal Id As Long)
  Dim f As String
  If (Id >= MENU_DISK) And (Id < (MENU_DISK + DiskCount)) Then
    OpenSource Disks(Id - MENU_DISK).Path, skDisk, (Id - MENU_DISK), ("Disk " & CStr(Disks(Id - MENU_DISK).Number))
  ElseIf (Id >= MENU_VOLUME) And (Id < (MENU_VOLUME + VolumeCount)) Then
    OpenSource VolumeOpenPath(Id - MENU_VOLUME), skVolume, (Id - MENU_VOLUME), ("Volume " & VolumeName(Id - MENU_VOLUME))
  ElseIf Id = MENU_FILE Then
    f = BrowseOpenFile(Me.hWnd, "Open a file")
    If Len(f) > 0 Then OpenSource f, skFile, -1, FileTitle(f)
  ElseIf Id = MENU_MAP Then
    f = BrowseOpenFile(Me.hWnd, "Cluster map of a file")
    If Len(f) > 0 Then ShowMap f
  ElseIf Id = MENU_WINWRITE Then
    SetWinWrite (Not m_WinWrite)
  End If
End Sub

'"Allow writing to the Windows disk" (owner, 2026-12-21; WORKPLAN T3.4): on only after a red warning the
'user agrees to; off at once. Off ends Write mode when the open source holds Windows (after asking to drop
'the changes; kept on when the user keeps them).
Private Sub SetWinWrite(ByVal IsOn As Boolean)
  Dim f As frmAsk, ok As Boolean
  If IsOn Then
    Set f = New frmAsk
    f.AddLine "This allows writing to the disk that holds the running Windows, until DiskEditor is closed.", COLOR_YELLOW
    f.AddLine ""
    f.AddLine "A wrong byte in the partition table, a boot sector or a file system can stop Windows from starting, and can lose every file on the disk."
    f.AddLine ""
    f.AddLine "A volume Windows is using cannot be locked: DiskEditor then asks whether to write without a lock. Windows may write its own copy back over the change, and it refuses writes inside a mounted file system (except its boot sectors)."
    f.AddLine ""
    f.AddLine "What stays: each write to the Windows disk is shown and confirmed, also after ""Do not ask again"", and every sector is read back after writing."
    ok = f.Ask(Me, "DiskEditor", "Allow writing to the Windows disk?", "Allow", "Cancel", False, False, bsRed)
    Unload f
    Set f = Nothing
    If Not ok Then Exit Sub
    m_WinWrite = True
    m_Message = "Writing to the Windows disk is allowed until DiskEditor is closed."
  Else
    If (chkWrite.Value = vbChecked) And SourceHoldsWindows() Then
      If Not ConfirmDrop("Windows disk writing off") Then Exit Sub
      SetWriteMode False
    End If
    m_WinWrite = False
    m_Message = "Writing to the Windows disk is refused again."
  End If
  ShowSource
  ShowViewCaption
End Sub

'True when the open source is a disk or a volume that WriteRefusal refuses unless m_WinWrite is on.
Private Function SourceHoldsWindows() As Boolean
  If Not Reader.IsOpen Then Exit Function
  If SourceIndex < 0 Then Exit Function
  Select Case Reader.Kind
    Case skDisk
      SourceHoldsWindows = Disks(SourceIndex).HoldsWindows
    Case skVolume
      SourceHoldsWindows = VolumeOnWindowsDisk(SourceIndex)
  End Select
End Function

'True when the volume is one the running Windows needs, or lies (partly) on a disk that holds Windows.
Private Function VolumeOnWindowsDisk(ByVal Index As Long) As Boolean
  Dim parts() As String, k As Long, d As Long
  If Volumes(Index).HoldsWindows Then
    VolumeOnWindowsDisk = True
    Exit Function
  End If
  parts = Split(Volumes(Index).ExtentDisks, ",")
  For k = 0 To UBound(parts)
    If Len(parts(k)) > 0 Then
      d = DiskIndex(CLng(parts(k)))
      If d >= 0 Then
        If Disks(d).HoldsWindows Then
          VolumeOnWindowsDisk = True
          Exit Function
        End If
      End If
    End If
  Next k
End Function

'Opening a source ends a cluster map (ShowMap shows it again when it opened the source for it).
Private Sub OpenSource(ByVal Path As String, ByVal Kind As SourceKind, ByVal Index As Long, ByVal Name As String)
  Dim e As Long
  'Changes not written are lost with the source (after asking); Write mode is off for every new source.
  If Not ConfirmDrop("Open " & Name) Then Exit Sub
  SetWriteMode False
  SetMapShown False
  e = Reader.OpenSource(Path, Kind)
  If e <> 0 Then
    m_Message = ("Could not open " & Name & ": " & ErrorText(e))
    SourceIndex = -1
    SourceName = ""
  Else
    m_Message = ""
    SourceIndex = Index
    SourceName = Name
  End If
  LoadLayout Reader
  m_StructKey = ""
  m_LastFound = -1
  'A number typed for the previous source means nothing in this one.
  txtGoto.Text = ""
  ShowSource
  hexMain.SetSource Reader
  SetFeatureState
  If hexMain.HasSource Then FocusView
End Sub

Private Sub FocusView()
  On Error Resume Next
  hexMain.SetFocus
  On Error GoTo 0
End Sub

'The view's frame names the source and the cursor's sector (WORKPLAN, "The window").
Private Sub ShowViewCaption()
  If hexMain.HasSource Then fraView.Caption = (SourceName & " " & Chr$(183) & " Sector " & NumText(hexMain.CursorSector) & " of " & NumText(Reader.SectorCount))
End Sub

'The frame's caption, and the status bar the position. Moving the cursor ends a message.
Private Sub hexMain_CursorMoved()
  If hexMain.HasSource Then
    ShowViewCaption
    m_Message = ""
  End If
  UpdateStructure
  UpdateStatus
  If Not (SaveWin Is Nothing) Then
    If SaveWin.Visible Then UpdateSaveInfo
  End If
End Sub

'--- The Structure panel (WORKPLAN T1.4) ---

'The structure that holds the cursor's byte, its field under the cursor (the band in the view, the square
'in the panel); or why there is none. While a cluster map is shown (T1.7) the panel keeps it, and its
'current field is the part under the cursor.
Private Sub UpdateStructure()
  Dim info As STRUCT_INFO, key As String, i As Long, cur As Long, p As Currency, vi As Long, vs As Currency
  Dim fs As Currency, fl As Long
  cur = -1
  If m_MapShown Then
    key = "map"
    If key <> m_StructKey Then
      DescribeMap info
      PanelInfo = info
      structMain.ShowInfo
    End If
  ElseIf hexMain.HasSource = False Then
    key = "-"
    PanelInfo.FieldCount = 0
    If key <> m_StructKey Then structMain.Clear
  Else
    p = hexMain.CursorPos
    If DescribeAt(p, info) Then
      'modFat names a volume's sectors "Volume sector N = disk sector M": with its letter when Windows knows it.
      If (Reader.Kind = skDisk) And (Left$(info.Where, 14) = "Volume sector ") Then
        If VolumeOfSector(hexMain.CursorSector, vi, vs) Then info.Where = (VolumeName(vi) & Mid$(info.Where, 7))
      End If
    Else
      Select Case Reader.Kind
        Case skDisk
          If VolumeOfSector(hexMain.CursorSector, vi, vs) Then
            info.Title = "No partition table, FAT or exFAT structure here."
            info.Where = (VolumeName(vi) & " sector " & NumText(vs))
          Else
            info.Title = "No file system structure here. These sectors lie outside every volume."
          End If
        Case Else
          info.Title = "No structure known here."
      End Select
    End If
    key = (info.Title & "|" & info.Where & "|" & CStr(info.Start))
    If key <> m_StructKey Then
      PanelInfo = info
      structMain.ShowInfo
    End If
  End If
  If hexMain.HasSource Then
    p = hexMain.CursorPos
    For i = 0 To (PanelInfo.FieldCount - 1)
      If (p >= PanelInfo.Fields(i).Pos) And (p < (PanelInfo.Fields(i).Pos + PanelInfo.Fields(i).Length)) Then
        cur = i
        fs = PanelInfo.Fields(i).Pos
        fl = PanelInfo.Fields(i).Length
        Exit For
      End If
    Next i
  End If
  m_StructKey = key
  structMain.Current = cur
  If (fs <> m_FieldStart) Or (fl <> m_FieldLength) Then
    m_FieldStart = fs
    m_FieldLength = fl
    hexMain.SetField fs, fl
  End If
End Sub

'A click on a field puts the cursor on its first byte. A row of a cluster map without bytes of its own (Pos
'-1) goes to its part, or nowhere when the part is not in the open source.
Private Sub structMain_FieldClick(ByVal Index As Long)
  Dim p As Currency
  If (Index < 0) Or (Index >= PanelInfo.FieldCount) Then Exit Sub
  p = PanelInfo.Fields(Index).Pos
  If p < 0 Then p = PanelInfo.Fields(Index).JumpPos
  If p < 0 Then Exit Sub
  hexMain.MoveTo p
  FocusView
End Sub

'A double click on a field that points somewhere goes there: a partition's start, a GPT header's other copy
'or entries, a cluster, the next FAT entry of a chain.
Private Sub structMain_FieldDblClick(ByVal Index As Long)
  Dim p As Currency
  If (Index < 0) Or (Index >= PanelInfo.FieldCount) Then Exit Sub
  If PanelInfo.Fields(Index).JumpPos < 0 Then
    structMain_FieldClick Index
    Exit Sub
  End If
  p = PanelInfo.Fields(Index).JumpPos
  hexMain.ShowAt p, p
  FocusView
End Sub

'--- The cluster map of a file (WORKPLAN T1.7) ---

'Shows the map of a file in the Structure panel. Its parts can be reached when the open source holds the
'file's volume (its disk, or the volume itself); otherwise, with administrator rights, the volume's disk is
'opened for it (the volume itself when it spans several extents), and the view goes to the first part.
Private Sub ShowMap(ByVal Path As String)
  Dim vi As Long, di As Long, p As Currency, i As Long
  ListDisksAndVolumes
  Call MapLoad(Path)
  vi = MapVolume
  If (vi >= 0) And (MapSourceStart(vi) < 0) And IsAdmin() Then
    If (Volumes(vi).DiskNumber >= 0) And (Volumes(vi).ExtentCount = 1) Then
      di = DiskIndex(Volumes(vi).DiskNumber)
      If di >= 0 Then OpenSource Disks(di).Path, skDisk, di, ("Disk " & CStr(Disks(di).Number))
    Else
      OpenSource VolumeOpenPath(vi), skVolume, vi, ("Volume " & VolumeName(vi))
    End If
  End If
  If vi >= 0 Then MapResolve MapSourceStart(vi) Else MapResolve -1
  SetMapShown True
  For i = 0 To (MapPartCount - 1)
    p = MapPartPos(i)
    If p >= 0 Then
      hexMain.ShowAt p, p
      FocusView
      Exit For
    End If
  Next i
End Sub

'Where volume Index starts in the open source: 0 when it is the source, its offset when the source is its
'disk (one extent only), -1 when it is not in the source.
Private Function MapSourceStart(ByVal Index As Long) As Currency
  Dim di As Long
  MapSourceStart = -1
  If (Reader.IsOpen = False) Or (hexMain.HasSource = False) Then Exit Function
  Select Case Reader.Kind
    Case skVolume
      If StrComp(Reader.Path, VolumeOpenPath(Index), vbTextCompare) = 0 Then MapSourceStart = 0
    Case skDisk
      With Volumes(Index)
        If (.DiskNumber >= 0) And (.ExtentCount = 1) Then
          di = DiskIndex(.DiskNumber)
          If di >= 0 Then
            If StrComp(Reader.Path, Disks(di).Path, vbTextCompare) = 0 Then MapSourceStart = .Offset
          End If
        End If
      End With
  End Select
End Function

'The map's rows for the panel (modMap.MapDescribe), with this window's names and why sectors are missing.
Private Sub DescribeMap(Info As STRUCT_INFO)
  Dim vn As String, ss As Long, dOff As Currency, dn As Long, note As String, e As Long
  dOff = -1
  dn = -1
  If MapVolume >= 0 Then
    vn = VolumeName(MapVolume)
    With Volumes(MapVolume)
      If (.DiskNumber >= 0) And (.ExtentCount = 1) Then
        dOff = .Offset
        dn = .DiskNumber
      End If
    End With
  End If
  If MapVolumeStart >= 0 Then
    ss = Reader.SectorSize
  ElseIf MapVolume >= 0 Then
    If IsAdmin() Then
      note = "Its volume could not be opened, so its sectors are not known."
    Else
      note = "Its sectors need administrator rights: the volume has to be read."
    End If
  End If
  If MapOpenError <> 0 Then e = MapOpenError Else e = MapError
  MapDescribe Info, vn, ss, dOff, dn, ErrorText(e), note
End Sub

Private Sub SetMapShown(ByVal Shown As Boolean)
  If Shown = m_MapShown Then
    If Shown = False Then Exit Sub
  End If
  m_MapShown = Shown
  If Shown Then fraStruct.Caption = "Cluster map" Else fraStruct.Caption = "Structure"
  lblMap.Visible = Shown
  cmdCloseMap.Visible = Shown
  m_StructKey = ""
  MoveObjects
  'The name is cut to the label's width, which MoveObjects has just set.
  If Shown Then lblMap.Caption = lblMap.FitText(FileTitle(MapPath)) Else lblMap.Caption = ""
  UpdateStructure
End Sub

Private Sub cmdCloseMap_Click()
  SetMapShown False
  FocusView
End Sub

'A boundary line in the view: on a disk, the volume the sector lies in and its sector there; in a volume,
'the sector on the disk.
Private Sub hexMain_GetSectorLabel(ByVal Sector As Currency, Text As String)
  Dim vi As Long, vs As Currency, ss As Long
  ss = Reader.SectorSize
  If (ss <= 0) Or (SourceIndex < 0) Then Exit Sub
  Select Case Reader.Kind
    Case skDisk
      If VolumeOfSector(Sector, vi, vs) Then Text = (Text & " " & Chr$(183) & " " & VolumeName(vi) & " sector " & NumText(vs))
    Case skVolume
      With Volumes(SourceIndex)
        If (.DiskNumber >= 0) And (.ExtentCount = 1) Then Text = (Text & " " & Chr$(183) & " Disk " & CStr(.DiskNumber) & " sector " & NumText(Int(CDbl(.Offset) / ss) + Sector))
      End With
  End Select
End Sub

'--- Find (WORKPLAN T1.8) ---

Private Sub cmdFind_Click()
  ShowFind
End Sub

'The Find window, owned by this one. The first time it lies over the right column, where Go to is (or
'where it was left last time).
Private Sub ShowFind()
  Dim bx As Long, x As Long, y As Long
  If Not hexMain.HasSource Then Exit Sub
  If FindWin Is Nothing Then
    Set FindWin = New frmFind
    Load FindWin
    FindWin.SetValues m_FindKind, m_FindText, m_FindCase
    bx = ((Me.Width - Me.ScaleWidth) \ 2)
    x = ((Me.Left + bx) + fraGoto.Left)
    y = (((Me.Top + (Me.Height - Me.ScaleHeight)) - bx) + fraGoto.Top)
    On Error Resume Next
    x = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDLEFT, x))
    y = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDTOP, y))
    On Error GoTo 0
    FindWin.Move x, y
  End If
  If Not FindWin.Visible Then FindWin.Show vbModeless, Me
  ToolWindowsOnTop
  FindWin.FocusPattern
End Sub

Private Sub FindWin_Find(ByVal Forward As Boolean)
  m_FindKind = FindWin.Kind
  m_FindText = FindWin.Pattern
  m_FindCase = FindWin.MatchCase
  RunFind Forward
End Sub

Private Sub FindWin_CancelFind()
  m_CancelFind = True
End Sub

Private Sub FindWin_Closed()
  TakeFocusBack
End Sub

'A tool window (Find, Save) hid itself: activate this window and put the keys in the view (owner,
'2026-12-21). Without this Windows may activate VB6's own 0x0 "Static" window (after a file dialog) or
'leave the focus on the button that opened the tool window (WORKPLAN T1.9, "Found, not changed").
Private Sub TakeFocusBack()
  Call FM_SetForegroundWindow(Me.hWnd)
  If hexMain.HasSource Then FocusView
End Sub

'Anywhere in this window (KeyPreview): F3 finds the next match (Shift+F3 the previous one), Ctrl+F opens
'Find, Esc stops a search. Other keys go on to the control as before.
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyF3
      KeyCode = 0
      If Len(m_FindText) = 0 Then ShowFind Else RunFind ((Shift And vbShiftMask) = 0)
    Case vbKeyF
      If (Shift And vbCtrlMask) <> 0 Then
        KeyCode = 0
        ShowFind
      End If
    Case vbKeyS
      'Ctrl+S writes the changes, Ctrl+Shift+S opens the Save window (owner, 2026-12-21).
      If (Shift And vbCtrlMask) <> 0 Then
        KeyCode = 0
        If (Shift And vbShiftMask) <> 0 Then ShowSave False Else WriteNow
      End If
    Case vbKeyZ, vbKeyY
      If ((Shift And vbCtrlMask) <> 0) And ViewHasFocus() Then
        UndoRedo (KeyCode = vbKeyZ)
        KeyCode = 0
      End If
    Case vbKeyEscape
      If m_Searching Then
        KeyCode = 0
        m_CancelFind = True
      End If
      If m_Saving Then
        KeyCode = 0
        m_CancelSave = True
      End If
  End Select
End Sub

'Searches from the cursor: forward from the selection's first byte (from the byte after it when the
'selection is the match found last, so that Find next moves on), backward from before it. A match is
'selected and shown from the top; the status bar shows the progress, then the match or why there is none.
'The window stays responsive: the search runs in steps of about 0.1 s with DoEvents between them, and
'Cancel, Esc or closing the window stops it.
Private Sub RunFind(ByVal Forward As Boolean)
  Dim errText As String, r As Long, from As Currency, msg As String, way As String
  If m_Searching Or m_Saving Or (Not hexMain.HasSource) Then Exit Sub
  If Not FindSetPattern(m_FindKind, m_FindText, m_FindCase, errText) Then
    m_Message = errText
    UpdateStatus
    Exit Sub
  End If
  from = hexMain.SelStart
  If Forward And (from = m_LastFound) And (hexMain.SelLength = m_LastLen) Then from = (from + 1)
  If Forward Then way = "forward" Else way = "backward"
  FindStart Reader, from, Forward
  m_Searching = True
  m_CancelFind = False
  SetFeatureState
  If Not (FindWin Is Nothing) Then FindWin.SetSearching True, Forward
  Do
    r = FindStep(100)
    If r = FIND_BUSY Then
      m_Message = ("Searching " & way & " for " & FindPatternText & ": sector " & NumText(FindSector) & " of " & NumText(Reader.SectorCount) & " (" & PercentText(FindProgress()) & " %). Esc stops it.")
      UpdateStatus
      DoEvents
    End If
  Loop While (r = FIND_BUSY) And (Not m_CancelFind)
  m_Searching = False
  If r = FIND_FOUND Then
    hexMain.ShowAt FindResult
    If FindLength > 1 Then hexMain.MoveTo (FindResult + (FindLength - 1)), True
    m_LastFound = FindResult
    m_LastLen = FindLength
    msg = ("Found " & FindPatternText & " at offset 0x" & HexText(FindResult) & ", sector " & NumText(Int(FindResult / Reader.SectorSize)) & ".")
  ElseIf r = FIND_BUSY Then
    msg = ("Search cancelled at sector " & NumText(FindSector) & ".")
  ElseIf Forward Then
    msg = ("Not found from the cursor to the end: " & FindPatternText & ".")
  Else
    msg = ("Not found from the cursor back to the start: " & FindPatternText & ".")
  End If
  If FindBadSectors > 0 Then msg = (msg & " " & NumText(FindBadSectors) & " sectors could not be read: no match is counted in them.")
  m_Message = msg
  UpdateStatus
  SetFeatureState
  If Not (FindWin Is Nothing) Then FindWin.SetSearching False, Forward
  If m_UnloadAfterFind Then Unload Me
End Sub

'The text searched last is kept as the hex of its UTF-16 bytes: the registry calls VB uses are ANSI.
Private Function TextToHex(ByVal Text As String) As String
  Dim i As Long, s As String
  For i = 1 To Len(Text)
    s = (s & Right$(("000" & Hex$(AscW(Mid$(Text, i, 1)) And &HFFFF&)), 4))
  Next i
  TextToHex = s
End Function

Private Function HexToText(ByVal Digits As String) As String
  Dim i As Long, s As String
  On Error GoTo BadText
  For i = 1 To (Len(Digits) - 3) Step 4
    s = (s & ChrW$(CLng("&H" & Mid$(Digits, i, 4))))
  Next i
  HexToText = s
  Exit Function
BadText:
  HexToText = ""
End Function

'--- Changing and writing (WORKPLAN T3.1, T3.2) ---

'Why the open source may not be written, "" when it may (owner, 2026-12-14): never a disk that holds the
'running Windows, nor a volume that lies on such a disk, unless "Allow writing to the Windows disk" is on
'(m_WinWrite, owner 2026-12-21, T3.4). Asked before Write mode goes on and again before any handle with
'write access is opened.
Private Function WriteRefusal() As String
  Dim parts() As String, k As Long, d As Long
  If Not hexMain.HasSource Then
    WriteRefusal = "Open a disk, a volume or a file first."
    Exit Function
  End If
  Select Case Reader.Kind
    Case skDisk
      If SourceIndex < 0 Then
        WriteRefusal = "This disk is not in the list of disks: DiskEditor does not write to it."
      ElseIf m_WinWrite Then
        Exit Function
      ElseIf Disks(SourceIndex).HoldsWindows Then
        WriteRefusal = (SourceName & " holds the running Windows: DiskEditor never writes to it.")
      End If
    Case skVolume
      If SourceIndex < 0 Then
        WriteRefusal = "This volume is not in the list of volumes: DiskEditor does not write to it."
        Exit Function
      End If
      If m_WinWrite Then Exit Function
      If Volumes(SourceIndex).HoldsWindows Then
        WriteRefusal = (SourceName & " is used by the running Windows: DiskEditor never writes to it.")
        Exit Function
      End If
      parts = Split(Volumes(SourceIndex).ExtentDisks, ",")
      For k = 0 To UBound(parts)
        If Len(parts(k)) > 0 Then
          d = DiskIndex(CLng(parts(k)))
          If d >= 0 Then
            If Disks(d).HoldsWindows Then
              WriteRefusal = (SourceName & " lies on disk " & parts(k) & ", which holds the running Windows: DiskEditor never writes to it.")
              Exit Function
            End If
          End If
        End If
      Next k
  End Select
End Function

'The "Write mode" box: on only when the source may be written; off drops the changes (after asking).
Private Sub chkWrite_Click()
  Dim why As String
  If chkWrite.Value = vbChecked Then
    why = WriteRefusal()
    If Len(why) > 0 Then
      SetWriteMode False
      m_Message = why
      UpdateStatus
      Exit Sub
    End If
    m_Message = "Write mode: type in the view to change bytes; Ctrl+S writes them."
  Else
    If Not ConfirmDrop("Write mode off") Then
      SetWriteMode True
      Exit Sub
    End If
    m_Message = ""
  End If
  hexMain.Editable = (chkWrite.Value = vbChecked)
  UpdateStatus
  FocusView
End Sub

'Sets the box (no Click) and the view.
Private Sub SetWriteMode(ByVal IsOn As Boolean)
  ChangedByCode = True
  If IsOn Then chkWrite.Value = vbChecked Else chkWrite.Value = vbUnchecked
  ChangedByCode = False
  hexMain.Editable = IsOn
End Sub

'Before the changes in memory would be lost (another source, Write mode off, closing): asks, and drops them
'when the user agrees. True = there were none, or they were dropped.
Private Function ConfirmDrop(ByVal What As String) As Boolean
  Dim f As frmAsk, ok As Boolean
  If Reader.ChangedSectors = 0 Then
    ConfirmDrop = True
    Exit Function
  End If
  Set f = New frmAsk
  f.AddLine (NumText(Reader.ChangedSectors) & " sectors of " & SourceName & " are changed (" & NumText(Reader.ChangedBytes) & " bytes) and not written.")
  f.AddLine ""
  f.AddLine "Drop the changes? They are lost. To keep them, choose Keep and write them with Ctrl+S.", COLOR_YELLOW
  ok = f.Ask(Me, "DiskEditor", What & ": drop the changes?", "Drop", "Keep", False, False, bsRed)
  Unload f
  Set f = Nothing
  If ok Then
    Reader.DropChanges
    hexMain.Reload
    ChangesShown
  End If
  ConfirmDrop = ok
End Function

'After bytes changed in memory (typed, filled, undone, redone, dropped, written): the panels show them.
Private Sub ChangesShown()
  m_StructKey = ""
  UpdateStructure
  UpdateStatus
  If Not (SaveWin Is Nothing) Then
    If SaveWin.Visible Then UpdateSaveInfo
  End If
End Sub

Private Sub hexMain_Changed(ByVal Pos As Currency, ByVal Length As Long)
  m_Message = ""
  ChangesShown
End Sub

Private Sub hexMain_EditMessage(ByVal Text As String)
  m_Message = Text
  UpdateStatus
End Sub

'Ctrl+Z takes back the last change, Ctrl+Y does it again; the cursor goes to the bytes it changed.
Private Sub UndoRedo(ByVal IsUndo As Boolean)
  Dim p As Currency, n As Long, errText As String, ok As Boolean
  If m_Searching Or m_Saving Or (Not hexMain.HasSource) Then Exit Sub
  If IsUndo Then ok = Reader.UndoStep(p, n, errText) Else ok = Reader.RedoStep(p, n, errText)
  hexMain.Reload
  If ok Then
    hexMain.MoveTo p
    If IsUndo Then m_Message = ("Undone: " & NumText(n) & " bytes at offset 0x" & HexText(p) & ".") Else m_Message = ("Redone: " & NumText(n) & " bytes at offset 0x" & HexText(p) & ".")
  Else
    m_Message = errText
  End If
  ChangesShown
End Sub

'Fills the selection with a byte or a pattern of bytes in hex ("00", "DE AD BE EF"), repeated to its end.
Private Sub FillSelection()
  Dim f As frmAsk, ok As Boolean, txt As String, pat() As Byte, n As Long, b() As Byte, i As Long, errText As String
  Dim st As Currency, ln As Currency
  If (Not hexMain.HasSource) Or (Not hexMain.Editable) Or m_Searching Or m_Saving Then Exit Sub
  st = hexMain.SelStart
  ln = hexMain.SelLength
  If ln > FILL_MAX_BYTES Then
    m_Message = ("The selection is " & NumText(ln) & " bytes: at most " & NumText(FILL_MAX_BYTES) & " are filled at once.")
    UpdateStatus
    Exit Sub
  End If
  txt = "00"
  Do
    Set f = New frmAsk
    f.AddLine ("Fill " & NumText(ln) & " bytes, offset 0x" & HexText(st) & " to 0x" & HexText((st + ln) - 1) & ", with:")
    f.AddLine "a byte or a pattern of bytes in hex (00, FF, DE AD BE EF), repeated to the end.", COLOR_TEXT_DISABLED
    If Len(errText) > 0 Then f.AddLine errText, COLOR_YELLOW
    f.InputText = txt
    ok = f.Ask(Me, "DiskEditor", "Fill selection", "Fill", "Cancel", True)
    txt = f.InputText
    Unload f
    Set f = Nothing
    If Not ok Then Exit Sub
    If ParseHexBytes(txt, pat, errText) Then Exit Do
  Loop
  n = (UBound(pat) + 1)
  ReDim b(0 To CLng(ln - 1))
  For i = 0 To CLng(ln - 1)
    b(i) = pat(i Mod n)
  Next i
  If Reader.ChangeBytes(st, b, errText) Then
    m_Message = ("Filled " & NumText(ln) & " bytes with " & UCase$(Trim$(txt)) & ". Ctrl+Z takes it back.")
  Else
    m_Message = errText
  End If
  hexMain.Reload
  ChangesShown
End Sub

'Hex bytes, with or without spaces: "DEADBEEF", "de ad be ef". False with ErrText when it is not that.
Private Function ParseHexBytes(ByVal Text As String, Bytes() As Byte, ErrText As String) As Boolean
  Dim s As String, i As Long, c As String
  s = UCase$(Replace$(Replace$(Trim$(Text), " ", ""), vbTab, ""))
  If Left$(s, 2) = "0X" Then s = Mid$(s, 3)
  If Len(s) = 0 Then
    ErrText = "Write at least one byte, in hex."
    Exit Function
  End If
  For i = 1 To Len(s)
    c = Mid$(s, i, 1)
    If InStr("0123456789ABCDEF", c) = 0 Then
      ErrText = ("""" & Text & """ is not hex: write bytes as 00 FF or DEADBEEF.")
      Exit Function
    End If
  Next i
  If (Len(s) Mod 2) <> 0 Then
    ErrText = ("""" & Text & """ has an odd number of hex digits: two make a byte.")
    Exit Function
  End If
  ReDim Bytes(0 To ((Len(s) \ 2) - 1))
  For i = 0 To ((Len(s) \ 2) - 1)
    Bytes(i) = CByte("&H" & Mid$(s, ((i * 2) + 1), 2))
  Next i
  ParseHexBytes = True
End Function

'Ctrl+S: writes the changes to the source, after the confirmation (unless "Do not ask again" was chosen in
'this session). Nothing is written to a disk that holds the running Windows, unless "Allow writing to the
'Windows disk" is on, and then always after the confirmation (T3.4).
Private Sub WriteNow()
  Dim why As String
  If m_Searching Or m_Saving Or (Not hexMain.HasSource) Then Exit Sub
  If Reader.ChangedSectors = 0 Then
    m_Message = "Nothing to write: no byte is changed."
    UpdateStatus
    Exit Sub
  End If
  why = WriteRefusal()
  If Len(why) > 0 Then
    m_Message = why
    UpdateStatus
    Exit Sub
  End If
  If (Not m_NoAsk) Or SourceHoldsWindows() Then
    If Not ConfirmWrite() Then
      m_Message = "Not written: the changes are still in memory."
      UpdateStatus
      Exit Sub
    End If
  End If
  DoWrite
End Sub

'The confirmation (owner, 2026-12-14): the source, and each run of changed bytes with its sector, offset,
'old and new bytes. Enter = Write. "Do not ask again" (after its own warning) holds until DiskEditor closes.
Private Function ConfirmWrite() As Boolean
  Dim f As frmAsk, ok As Boolean, i As Long, j As Long, k As Long, ob() As Byte, nb() As Byte, lines As Long
  Dim ss As Long, sec As Currency, more As Long, win As Boolean
  ss = Reader.SectorSize
  Set f = New frmAsk
  f.AddLine ("Write " & NumText(Reader.ChangedSectors) & " changed sectors (" & NumText(Reader.ChangedBytes) & " bytes) to " & SourceText() & ":")
  f.AddLine ""
  For i = 0 To (Reader.ChangedSectors - 1)
    sec = Reader.EditSector(i)
    Reader.GetEdit i, ob, nb
    j = 0
    Do While j < ss
      If ob(j) <> nb(j) Then
        k = j
        Do While k < ss
          If ob(k) = nb(k) Then Exit Do
          k = (k + 1)
        Loop
        If lines < CONFIRM_MAX_RUNS Then
          f.AddLine ("Sector " & NumText(sec) & "  +0x" & Hex$(j) & "  (" & NumText(k - j) & " bytes)")
          f.AddLine ("  old: " & BytesHex(ob, j, (k - j))), COLOR_TEXT_DISABLED
          f.AddLine ("  new: " & BytesHex(nb, j, (k - j))), COLOR_YELLOW
          lines = (lines + 1)
        Else
          more = (more + 1)
        End If
        j = k
      Else
        j = (j + 1)
      End If
    Loop
  Next i
  If more > 0 Then f.AddLine ("... and " & NumText(more) & " more runs of changed bytes."), COLOR_TEXT_DISABLED
  f.AddLine ""
  f.AddLine "A write cannot be undone.", COLOR_YELLOW
  'A write to the Windows disk is always confirmed (T3.4): no "Do not ask again" box for it.
  win = SourceHoldsWindows()
  If win Then f.AddLine "This disk holds the running Windows: a wrong byte can stop Windows from starting.", COLOR_YELLOW
  ok = f.Ask(Me, "DiskEditor", "Write the changes?", "Write", "Cancel", False, (Not win), bsRed)
  If ok And f.NoAsk Then m_NoAsk = True
  Unload f
  Set f = Nothing
  ConfirmWrite = ok
End Function

'Up to CONFIRM_MAX_BYTES bytes in hex, then "..." when there are more.
Private Function BytesHex(b() As Byte, ByVal Start As Long, ByVal Count As Long) As String
  Dim i As Long, s As String
  For i = 0 To (Count - 1)
    If i >= CONFIRM_MAX_BYTES Then
      s = (s & " ...")
      Exit For
    End If
    If i > 0 Then s = (s & " ")
    s = (s & Right$(("0" & Hex$(b(Start + i))), 2))
  Next i
  BytesHex = s
End Function

'The source as the confirmation names it: "Disk 1 (VBOX HARDDISK)", "Volume E:", a file's path.
Private Function SourceText() As String
  Select Case Reader.Kind
    Case skDisk
      If SourceIndex >= 0 Then SourceText = (SourceName & " (" & Disks(SourceIndex).Model & ")") Else SourceText = SourceName
    Case skVolume
      SourceText = SourceName
    Case Else
      SourceText = Reader.Path
  End Select
End Function

'The volumes the changed sectors lie in, which must be locked (or dismounted) before the write: on a disk,
'each volume one of them lies in (a volume of more than one extent always); a volume source itself.
Private Sub VolumesToLock(Indexes() As Long, Count As Long)
  Dim i As Long, k As Long, ss As Long, a As Currency, z As Currency, hit As Boolean, num As Long
  Count = 0
  ReDim Indexes(0 To 0)
  Select Case Reader.Kind
    Case skVolume
      Indexes(0) = SourceIndex
      Count = 1
    Case skDisk
      ss = Reader.SectorSize
      num = Disks(SourceIndex).Number
      For i = 0 To (VolumeCount - 1)
        With Volumes(i)
          hit = False
          If InStr(.ExtentDisks, ("," & CStr(num) & ",")) > 0 Then
            If (.ExtentCount = 1) And (.DiskNumber = num) Then
              For k = 0 To (Reader.ChangedSectors - 1)
                a = (Reader.EditSector(k) * ss)
                z = (a + ss)
                If (z > .Offset) And (a < (.Offset + .Size)) Then
                  hit = True
                  Exit For
                End If
              Next k
            Else
              hit = True
            End If
          End If
        End With
        If hit Then
          ReDim Preserve Indexes(0 To Count)
          Indexes(Count) = i
          Count = (Count + 1)
        End If
      Next i
  End Select
End Sub

'Locks the volumes, writes through a handle with write access, reads back, and reports in the status bar.
'A volume that cannot be locked (files open on it) is dismounted only when the user agrees; otherwise
'nothing is written. The exception (T3.4): with "Allow writing to the Windows disk" on, a volume on the
'Windows disk may be written without a lock when the user agrees (ConfirmNoLock).
Private Sub DoWrite()
  Dim idx() As Long, n As Long, h() As Long, i As Long, e As Long, hW As Long, ownW As Boolean
  Dim msg As String, written As Long, mism As Long, failed As Boolean, undone As String, gone() As Boolean, reopen As String
  Dim noLock() As Boolean, anyNoLock As Boolean, winVol As Boolean, e2 As Long
  hW = -1
  If Len(WriteRefusal()) > 0 Then Exit Sub
  VolumesToLock idx, n
  ReDim h(0 To n)
  ReDim gone(0 To n)
  ReDim noLock(0 To n)
  For i = 0 To n
    h(i) = -1
  Next i
  Screen.MousePointer = vbHourglass
  If Reader.Kind = skVolume Then Reader.PauseHandle
  For i = 0 To (n - 1)
    h(i) = OpenForWrite(VolumeOpenPath(idx(i)), e)
    If h(i) = -1 Then
      msg = ("Nothing was written: " & VolumeLabel(idx(i)) & " cannot be opened for writing: " & ErrorText(e))
      failed = True
      Exit For
    End If
    e = LockVolume(h(i))
    If e <> 0 Then
      Screen.MousePointer = vbDefault
      'With "Allow writing to the Windows disk" on (T3.4), a volume on the Windows disk that cannot be locked may
      'be written without a lock, after its own question. A volume Windows needs is not offered a dismount.
      winVol = (m_WinWrite And VolumeOnWindowsDisk(idx(i)))
      If winVol And Volumes(idx(i)).HoldsWindows Then
        msg = ("Nothing was written: " & VolumeLabel(idx(i)) & " is used by Windows and was not written without a lock.")
      ElseIf Not ConfirmDismount(idx(i), e) Then
        msg = ("Nothing was written: " & VolumeLabel(idx(i)) & " is in use and was not dismounted.")
      Else
        Screen.MousePointer = vbHourglass
        e2 = DismountVolume(h(i))
        Screen.MousePointer = vbDefault
        If e2 = 0 Then
          gone(i) = True
          Call LockVolume(h(i))
        Else
          msg = ("Nothing was written: " & VolumeLabel(idx(i)) & " could not be dismounted: " & ErrorText(e2))
        End If
      End If
      If (Not gone(i)) And winVol Then
        If ConfirmNoLock(idx(i), e) Then
          noLock(i) = True
          anyNoLock = True
          msg = ""
        End If
      End If
      If (Not gone(i)) And (Not noLock(i)) Then
        failed = True
        Exit For
      End If
      Screen.MousePointer = vbHourglass
    End If
  Next i
  If Not failed Then
    If Reader.Kind = skVolume Then
      hW = h(0)
    Else
      hW = OpenForWrite(Reader.Path, e)
      ownW = True
      If hW = -1 Then
        msg = ("Nothing was written: " & SourceName & " cannot be opened for writing: " & ErrorText(e))
        failed = True
      End If
    End If
  End If
  If Not failed Then
    n = Reader.ChangedSectors
    written = Reader.WriteChanges(hW, msg, mism)
    If ownW Then CloseWrite hW
    'A volume is dismounted (still locked) before it is unlocked, unless it was dismounted for the write: a file system that stays mounted keeps its
    'own copy of what was written (a boot sector, a FAT) and writes it back over the change at its next write
    '(proved in the VM, run h31d and tools/de-lockprobe.ps1). Mounting it again reads the disk.
    If (written > 0) Or (mism > 0) Then
      For i = 0 To UBound(h)
        If (h(i) <> -1) And (Not gone(i)) And (Not noLock(i)) Then
          e = DismountVolume(h(i))
          If e <> 0 Then undone = (undone & ", " & VolumeName(idx(i)) & " (" & ErrorText(e) & ")")
        End If
      Next i
    End If
  End If
  For i = 0 To UBound(h)
    CloseWrite h(i)
  Next i
  If Reader.Kind = skVolume Then
    e = Reader.ResumeHandle()
    If e <> 0 Then reopen = (" " & SourceName & " cannot be read again: " & ErrorText(e) & " Open it again.")
  End If
  Screen.MousePointer = vbDefault
  If failed Then
    m_Message = msg
  ElseIf (Len(msg) = 0) And (mism = 0) Then
    m_Message = ("Wrote " & NumText(written) & " sectors to " & SourceName & "; each read back as written.")
  Else
    If written > 0 Then msg = ("Wrote " & NumText(written) & " of " & NumText(n) & " sectors. " & msg)
    If mism > 0 Then msg = (msg & " " & NumText(mism) & " sectors read back different: they are still marked as changed.")
    m_Message = Trim$(msg)
  End If
  If Len(reopen) > 0 Then m_Message = (m_Message & reopen)
  If Len(undone) > 0 Then m_Message = (m_Message & " Not dismounted afterwards: " & Mid$(undone, 3) & "; Windows may write its own copy back over the change.")
  If anyNoLock And (written > 0) Then m_Message = (m_Message & " Written without a lock: Windows may write its own copy back over the change.")
  'What was written may be a partition table or a file system structure: read the layout again.
  LoadLayout Reader
  hexMain.Reload
  ShowSource
  ShowViewCaption
  ChangesShown
End Sub

Private Function VolumeLabel(ByVal Index As Long) As String
  VolumeLabel = ("volume " & VolumeName(Index))
End Function

'A volume that could not be locked: dismount it? Programs with files open on it lose them.
Private Function ConfirmDismount(ByVal Index As Long, ByVal ErrorCode As Long) As Boolean
  Dim f As frmAsk
  Set f = New frmAsk
  f.AddLine ("DiskEditor could not lock " & VolumeLabel(Index) & " for the write: " & ErrorText(ErrorCode))
  f.AddLine "Files on it are open, or Windows is using it."
  f.AddLine ""
  f.AddLine "Dismount it? Programs that have files open on it lose them (unsaved work is lost). Windows mounts it again when it is next used.", COLOR_YELLOW
  ConfirmDismount = f.Ask(Me, "DiskEditor", "Dismount " & VolumeName(Index) & "?", "Dismount", "Do not write", False, False, bsRed)
  Unload f
  Set f = Nothing
End Function

'A volume on the Windows disk that is neither locked nor dismounted, with "Allow writing to the Windows disk"
'on (owner, 2026-12-21: C: included; T3.4). True = write it without a lock.
Private Function ConfirmNoLock(ByVal Index As Long, ByVal ErrorCode As Long) As Boolean
  Dim f As frmAsk
  Set f = New frmAsk
  f.AddLine ("DiskEditor could not lock " & VolumeLabel(Index) & " for the write: " & ErrorText(ErrorCode))
  If Volumes(Index).HoldsWindows Then f.AddLine ("The running Windows uses it (" & Volumes(Index).WindowsRole & ").") Else f.AddLine "Files on it are open, or Windows is using it."
  f.AddLine ""
  f.AddLine "Write without a lock? The file system keeps its own copy of what it uses and may write it back over the change, or work on with a wrong copy: files can be lost and Windows may not start again.", COLOR_YELLOW
  f.AddLine "Windows itself refuses writes inside a mounted file system, except its boot sectors."
  ConfirmNoLock = f.Ask(Me, "DiskEditor", "Write " & VolumeName(Index) & " without a lock?", "Write without a lock", "Do not write", False, False, bsRed)
  Unload f
  Set f = Nothing
End Function

'--- Copy and save (WORKPLAN T1.9) ---

'Ctrl+C copies the selection as the part the cursor is in shows it: hex text from the hex part, text from
'the text part. The menu key or Shift+F10 opens the same menu as the right mouse button.
Private Sub hexMain_KeyDown(KeyCode As Integer, Shift As Integer)
  If (KeyCode = vbKeyC) And (Shift = vbCtrlMask) Then
    KeyCode = 0
    CopySelection (Not hexMain.InText)
  ElseIf (KeyCode = KEY_APPS) Or ((KeyCode = vbKeyF10) And (Shift = vbShiftMask)) Then
    KeyCode = 0
    ShowCopyMenu
  End If
End Sub

Private Sub hexMain_ContextMenu()
  ShowCopyMenu
End Sub

'The view's menu, at the mouse: copy the selection as hex or as text, save it.
Private Sub ShowCopyMenu()
  If Not hexMain.HasSource Then Exit Sub
  If CopyMenu Is Nothing Then Set CopyMenu = New frmMenu
  CopyMenu.MenuClear
  CopyMenu.MenuAdd "Copy as hex", MENU_COPY_HEX
  CopyMenu.MenuAdd "Copy as text", MENU_COPY_TEXT
  CopyMenu.MenuAddSeparator
  CopyMenu.MenuAdd "Save selection...", MENU_SAVE_SEL
  If hexMain.Editable Then
    CopyMenu.MenuAddSeparator
    CopyMenu.MenuAdd "Fill selection...", MENU_FILL
    If Reader.ChangedSectors > 0 Then CopyMenu.MenuAdd "Drop all changes...", MENU_DROP
  End If
  CopyMenu.MenuShow Me
End Sub

Private Sub CopyMenu_Chosen(ByVal Id As Long)
  Select Case Id
    Case MENU_COPY_HEX
      CopySelection True
    Case MENU_COPY_TEXT
      CopySelection False
    Case MENU_SAVE_SEL
      ShowSave True
    Case MENU_FILL
      FillSelection
    Case MENU_DROP
      If ConfirmDrop("Drop all changes") Then
        m_Message = "The changes were dropped."
        UpdateStatus
      End If
  End Select
End Sub

'The selection to the clipboard. As hex: two digits a byte, a space between bytes, 16 bytes a line (lines
'counted from the selection's first byte). As text: the characters the text part shows ("." for a byte it
'shows so), on one line. At most COPY_MAX_BYTES: more is for Save.
Private Sub CopySelection(ByVal AsHex As Boolean)
  Dim st As Currency, n As Long, ss As Long, sec As Currency, off As Long, nSec As Long, got As Long
  Dim buf() As Byte, errs() As Long, b() As Byte, i As Long, k As Long, j As Long, bad As Long, c As Long
  Dim msg As String, s As String, hx() As Byte
  If Not hexMain.HasSource Then Exit Sub
  If hexMain.SelLength > COPY_MAX_BYTES Then
    m_Message = ("The selection is " & NumText(hexMain.SelLength) & " bytes: at most " & NumText(COPY_MAX_BYTES) & " are copied. Save it to a file instead (Save...).")
    UpdateStatus
    Exit Sub
  End If
  st = hexMain.SelStart
  n = CLng(hexMain.SelLength)
  ss = Reader.SectorSize
  If ss <= 0 Then Exit Sub
  sec = Int(st / ss)
  off = CLng(st - (sec * ss))
  nSec = (((off + n) + (ss - 1)) \ ss)
  got = Reader.ReadSectors(sec, nSec, buf, errs)
  If got < nSec Then
    m_Message = "Nothing copied: the selection could not be read."
    UpdateStatus
    Exit Sub
  End If
  For k = 0 To (got - 1)
    If errs(k) <> 0 Then bad = (bad + 1)
  Next k
  hx = StrConv("0123456789ABCDEF", vbFromUnicode)
  If AsHex Then
    'n bytes: 2 digits each, a space between two bytes on a line, CR LF between lines.
    ReDim b(0 To ((((n * 3) - 1) + ((n - 1) \ 16)) - 1))
    j = 0
    For i = 0 To (n - 1)
      If i > 0 Then
        If (i Mod 16) = 0 Then
          b(j) = 13
          b(j + 1) = 10
          j = (j + 2)
        Else
          b(j) = 32
          j = (j + 1)
        End If
      End If
      c = buf(off + i)
      b(j) = hx(c \ 16)
      b(j + 1) = hx(c And 15)
      j = (j + 2)
    Next i
  Else
    ReDim b(0 To (n - 1))
    For i = 0 To (n - 1)
      c = buf(off + i)
      If ((c >= 32) And (c < 127)) Or (c >= 160) Then b(i) = c Else b(i) = 46
    Next i
  End If
  s = StrConv(b, vbUnicode)
  'Up to CLIP_TRIES tries, CLIP_WAIT_MS apart (half a second in all), before "in use".
  For k = 1 To CLIP_TRIES
    On Error Resume Next
    Err.Clear
    Clipboard.Clear
    If Err.Number = 0 Then Clipboard.SetText s
    c = Err.Number
    msg = Err.Description
    On Error GoTo 0
    If c = 0 Then Exit For
    If k < CLIP_TRIES Then FM_Sleep CLIP_WAIT_MS
  Next k
  If c <> 0 Then
    m_Message = ("Nothing copied: the clipboard is in use (" & msg & ").")
    UpdateStatus
    Exit Sub
  End If
  If AsHex Then msg = "hex" Else msg = "text"
  msg = ("Copied " & NumText(n) & " bytes as " & msg & " (offset 0x" & HexText(st) & ").")
  If bad > 0 Then msg = (msg & " " & NumText(bad) & " sectors could not be read: copied as zeros.")
  m_Message = msg
  UpdateStatus
End Sub

Private Sub cmdSave_Click()
  ShowSave False
End Sub

'The Save window, owned by this one, set to the selection (to its sectors when it is one byte and
'ForceSelection is off). The first time it lies over the right column, where Go to is, its bottom above
'"Keep this window on top" so the box stays in sight (or where it was left last time).
Private Sub ShowSave(ByVal ForceSelection As Boolean)
  Dim bx As Long, x As Long, y As Long, ss As Long, st As Currency, en As Currency, ty As Long
  If Not hexMain.HasSource Then Exit Sub
  If SaveWin Is Nothing Then
    Set SaveWin = New frmSave
    Load SaveWin
    bx = ((Me.Width - Me.ScaleWidth) \ 2)
    x = ((Me.Left + bx) + fraGoto.Left)
    ty = ((Me.Top + (Me.Height - Me.ScaleHeight)) - bx)
    y = (ty + fraGoto.Top)
    If (y + SaveWin.Height) > ((ty + chkWrite.Top) - (Screen.TwipsPerPixelY * 4)) Then
      y = (((ty + chkWrite.Top) - (Screen.TwipsPerPixelY * 4)) - SaveWin.Height)
    End If
    On Error Resume Next
    x = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_SAVELEFT, x))
    y = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_SAVETOP, y))
    On Error GoTo 0
    SaveWin.Move x, y
  End If
  If Not m_Saving Then
    ss = Reader.SectorSize
    st = hexMain.SelStart
    en = ((st + hexMain.SelLength) - 1)
    SaveWin.SetValues (ForceSelection Or (hexMain.SelLength > 1)), Int(st / ss), Int(en / ss)
    UpdateSaveInfo
  End If
  If Not SaveWin.Visible Then SaveWin.Show vbModeless, Me
  ToolWindowsOnTop
  SaveWin.FocusStart
End Sub

Private Sub SaveWin_Changed()
  UpdateSaveInfo
End Sub

Private Sub SaveWin_SaveAs()
  RunSave
End Sub

Private Sub SaveWin_CancelSave()
  m_CancelSave = True
End Sub

Private Sub SaveWin_Closed()
  TakeFocusBack
End Sub

'The Save window's lines: what would be saved (its size, then its range), or what is wrong with the
'sectors typed.
Private Sub UpdateSaveInfo()
  Dim st As Currency, n As Currency, what As String, namePart As String, errText As String
  If SaveWin Is Nothing Then Exit Sub
  If m_Saving Then Exit Sub
  If GetSaveRange(st, n, what, namePart, errText) Then
    SaveWin.SetInfo (NumText(n) & " bytes:"), what, False
  Else
    SaveWin.SetInfo errText, "", True
  End If
End Sub

'The bytes the Save window names: Start and Length, What for the messages ("sectors 2 048 to 4 095",
'"offset 0x1F00 to 0x1FFF"), NamePart for the file name ("sectors 2048-4095", "offset 0x1F00-0x1FFF"), or
'ErrText. A file's last sector ends where the file ends.
Private Function GetSaveRange(Start As Currency, Length As Currency, What As String, NamePart As String, ErrText As String) As Boolean
  Dim f As Currency, l As Currency, ss As Long, total As Currency
  If Not hexMain.HasSource Then
    ErrText = "No source open."
    Exit Function
  End If
  ss = Reader.SectorSize
  total = hexMain.Length
  If SaveWin.UseSelection Then
    Start = hexMain.SelStart
    Length = hexMain.SelLength
    What = ("offset 0x" & HexText(Start) & " to 0x" & HexText((Start + Length) - 1))
    NamePart = ("offset 0x" & HexText(Start) & "-0x" & HexText((Start + Length) - 1))
  Else
    If Not ParseNumber(SaveWin.FirstText, f) Then
      ErrText = "First sector: not a number."
      Exit Function
    End If
    If Not ParseNumber(SaveWin.LastText, l) Then
      ErrText = "Last sector: not a number."
      Exit Function
    End If
    If l < f Then
      ErrText = "The last sector is before the first."
      Exit Function
    End If
    If l >= Reader.SectorCount Then
      ErrText = ("The last sector is " & NumText(Reader.SectorCount - 1) & ".")
      Exit Function
    End If
    Start = (f * ss)
    Length = (((l - f) + 1) * ss)
    If (Start + Length) > total Then Length = (total - Start)
    If f = l Then What = ("sector " & NumText(f)) Else What = ("sectors " & NumText(f) & " to " & NumText(l))
    If f = l Then NamePart = ("sector " & Format$(f, "0")) Else NamePart = ("sectors " & Format$(f, "0") & "-" & Format$(l, "0"))
  End If
  GetSaveRange = True
End Function

'Saves what the Save window names to a file chosen in Windows' "Save as" dialog, in steps of about 0.1 s
'as Find runs: the status bar shows the progress, then the result. Cancel, Esc or closing the window stop
'it; a save stopped or failed leaves no file (modSave).
Private Sub RunSave()
  Dim st As Currency, n As Currency, what As String, namePart As String, errText As String
  Dim f As String, e As Long, r As Long, msg As String
  If m_Searching Or m_Saving Then Exit Sub
  If Not GetSaveRange(st, n, what, namePart, errText) Then
    m_Message = ("Not saved: " & errText)
    UpdateStatus
    UpdateSaveInfo
    Exit Sub
  End If
  f = BrowseSaveFile(SaveWin.hWnd, "Save " & what, SaveFileName(namePart))
  If Len(f) = 0 Then Exit Sub
  e = SaveStart(Reader, st, n, f)
  If e <> 0 Then
    If e = SAVE_ERROR_SAME_FILE Then
      m_Message = ("Not saved: " & FileTitle(f) & " is the file shown here.")
    Else
      m_Message = ("Not saved: " & FileTitle(f) & " could not be written: " & ErrorText(e))
    End If
    UpdateStatus
    Exit Sub
  End If
  m_Saving = True
  m_CancelSave = False
  SetFeatureState
  SaveWin.SetSaving True
  Do
    r = SaveStep(100)
    If r = SAVE_BUSY Then
      m_Message = ("Saving " & what & " to " & FileTitle(f) & ": " & NumText(SaveDone) & " of " & NumText(n) & " bytes (" & PercentText(SaveProgress()) & " %). Esc stops it.")
      UpdateStatus
      DoEvents
    End If
  Loop While (r = SAVE_BUSY) And (Not m_CancelSave)
  If r = SAVE_BUSY Then SaveCancel
  m_Saving = False
  If r = SAVE_DONE Then
    msg = ("Saved " & NumText(n) & " bytes (" & what & ") to " & f & ".")
    If SaveBadSectors > 0 Then msg = (msg & " " & NumText(SaveBadSectors) & " sectors could not be read: saved as zeros.")
  ElseIf r = SAVE_BUSY Then
    msg = ("Save cancelled; " & FileTitle(f) & " was deleted.")
  Else
    msg = ("Not saved: writing " & FileTitle(f) & " failed, and it was deleted: " & ErrorText(SaveError))
  End If
  m_Message = msg
  UpdateStatus
  SetFeatureState
  SaveWin.SetSaving False
  UpdateSaveInfo
  If m_UnloadAfterFind Then Unload Me
End Sub

'A share as a percentage with one decimal, the point always "." (the window's own style, as SizeText).
Private Function PercentText(ByVal Share As Double) As String
  Dim t As Long
  t = Int((Share * 1000) + 0.5)
  PercentText = (CStr(t \ 10) & "." & CStr(t Mod 10))
End Function

'The name "Save as" suggests: the source and what is saved ("Disk 1 sectors 2048-4095.bin"), without the
'characters a file name cannot hold.
Private Function SaveFileName(ByVal NamePart As String) As String
  Dim s As String, i As Long
  s = (SourceName & " " & NamePart)
  For i = 1 To Len(BAD_NAME_CHARS)
    s = Replace$(s, Mid$(BAD_NAME_CHARS, i, 1), "")
  Next i
  SaveFileName = (Trim$(s) & ".bin")
End Function

'--- Go to (WORKPLAN T1.3) ---

'A sector or a cluster puts the cursor on its first byte, an offset on that byte; the view shows it from
'the top.
Private Sub cmdGo_Click()
  Dim v As Currency, ss As Long, vi As Long, p As Currency
  If Not hexMain.HasSource Then Exit Sub
  If Not ParseNumber(txtGoto.Text, v) Then
    m_Message = ("Not a number: """ & Trim$(txtGoto.Text) & """. Write it in decimal, or in hex as 0x1F00.")
    UpdateStatus
    Exit Sub
  End If
  ss = Reader.SectorSize
  If optOffset.Value Then
    If v > (hexMain.Length - 1) Then
      m_Message = ("Offset 0x" & HexText(v) & " is past the end; the last byte is 0x" & HexText(hexMain.Length - 1) & ".")
      UpdateStatus
      Exit Sub
    End If
    hexMain.ShowAt v
  ElseIf optCluster.Value Then
    'A cluster of the FAT or exFAT volume the cursor is in (or the source's only one), WORKPLAN T1.5, T1.6.
    vi = FsVolumeAt(hexMain.CursorPos)
    If (vi < 0) And (FsVolumeCount() = 1) Then vi = 0
    If vi < 0 Then
      m_Message = "Put the cursor in a FAT or exFAT volume first: a cluster number belongs to one volume."
      UpdateStatus
      Exit Sub
    End If
    If (v < 2) Or (v > FsLastCluster(vi)) Then
      m_Message = ("Cluster " & NumText(v) & " is not in this volume: its clusters are 2 to " & NumText(FsLastCluster(vi)) & ".")
      UpdateStatus
      Exit Sub
    End If
    p = FsClusterPos(vi, CLng(v))
    hexMain.ShowAt p, p
  Else
    If v > (Reader.SectorCount - 1) Then
      m_Message = ("Sector " & NumText(v) & " is past the end; the last sector is " & NumText(Reader.SectorCount - 1) & ".")
      UpdateStatus
      Exit Sub
    End If
    hexMain.ShowAt (v * ss)
  End If
  FocusView
End Sub

Private Sub txtGoto_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyReturn Then
    KeyAscii = 0
    cmdGo_Click
  End If
End Sub

Private Sub cmdPrev_Click()
  StepSector -1
End Sub

Private Sub cmdNext_Click()
  StepSector 1
End Sub

'The cursor moves to the same byte of the previous or next sector, and the view shows that sector from its
'boundary line.
Private Sub StepSector(ByVal Direction As Long)
  Dim sec As Currency, ss As Long, p As Currency
  If Not hexMain.HasSource Then Exit Sub
  ss = Reader.SectorSize
  sec = (hexMain.CursorSector + Direction)
  If sec < 0 Then
    m_Message = "This is the first sector."
  ElseIf sec > (Reader.SectorCount - 1) Then
    m_Message = "This is the last sector."
  Else
    p = (hexMain.CursorPos + (Direction * ss))
    hexMain.ShowAt p, (sec * ss)
    Exit Sub
  End If
  UpdateStatus
End Sub

'A number typed in Go to: decimal ("2,048", "2 048", "2048") or hex ("0x800", "800h"). False when it is not one.
Private Function ParseNumber(ByVal Text As String, Value As Currency) As Boolean
  Dim i As Long, d As Long, isHex As Boolean, v As Currency, nBase As Long, maxLen As Long
  Text = Replace$(Replace$(Replace$(Trim$(Text), " ", ""), ",", ""), Chr$(160), "")
  If LCase$(Left$(Text, 2)) = "0x" Then
    isHex = True
    Text = Mid$(Text, 3)
  ElseIf LCase$(Right$(Text, 1)) = "h" Then
    isHex = True
    Text = Left$(Text, (Len(Text) - 1))
  End If
  If isHex Then
    nBase = 16
    maxLen = 12
  Else
    nBase = 10
    maxLen = 14
  End If
  If (Len(Text) = 0) Or (Len(Text) > maxLen) Then Exit Function
  For i = 1 To Len(Text)
    d = (InStr("0123456789ABCDEF", UCase$(Mid$(Text, i, 1))) - 1)
    If (d < 0) Or (d >= nBase) Then Exit Function
    v = ((v * nBase) + d)
  Next i
  Value = v
  ParseNumber = True
End Function

Private Sub cmdAdmin_Click()
  Dim e As Long
  If Not ConfirmDrop("Restart as administrator") Then Exit Sub
  e = RestartAsAdmin(Me.hWnd, "")
  If e = 0 Then
    Unload Me
    Exit Sub
  End If
  If e = ERROR_CANCELLED Then
    m_Message = "The restart as administrator was cancelled."
  Else
    m_Message = ("Could not restart as administrator: " & ErrorText(e))
  End If
  UpdateStatus
End Sub

Private Sub chkOnTop_Click()
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  ToolWindowsOnTop
End Sub

'The Save and Find windows are on top whenever this window is: a topmost window covers its own tool windows
'if they are not topmost too (run de-ontop-1: the Save window opened behind it). Owner, 2026-12-21.
'SWP_NOACTIVATE: clicking "Keep this window on top" must not move the focus to a tool window.
Private Sub ToolWindowsOnTop()
  Const SWP_FLAGS As Long = &H13   'SWP_NOSIZE Or SWP_NOMOVE Or SWP_NOACTIVATE
  Dim after As Long
  If chkOnTop.Value = vbChecked Then after = -1 Else after = -2   'HWND_TOPMOST, HWND_NOTOPMOST
  If Not (SaveWin Is Nothing) Then
    If SaveWin.Visible Then Call FM_SetWindowPos(SaveWin.hWnd, after, 0, 0, 0, 0, SWP_FLAGS)
  End If
  If Not (FindWin Is Nothing) Then
    If FindWin.Visible Then Call FM_SetWindowPos(FindWin.hWnd, after, 0, 0, 0, 0, SWP_FLAGS)
  End If
End Sub

Private Sub LoadUISettings()
  Dim pX As Long, pY As Long, w As Long, h As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  'The approved size: a client area of about 934 x 740 px.
  w = ((Me.Width - Me.ScaleWidth) + (pX * 934))
  h = ((Me.Height - Me.ScaleHeight) + (pY * 740))
  ChangedByCode = True
  chkOnTop.Value = IIf(CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, False)), vbChecked, vbUnchecked)
  ChangedByCode = False
  On Error Resume Next
  Me.Move CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left)), CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top)), CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, w)), CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, h))
  If CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MAXIMIZED, False)) Then Me.WindowState = vbMaximized
  m_FindKind = CLng(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDKIND, fkHex))
  If (m_FindKind < fkHex) Or (m_FindKind > fkUtf16) Then m_FindKind = fkHex
  m_FindText = HexToText(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDTEXT, ""))
  m_FindCase = CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDCASE, False))
  On Error GoTo 0
End Sub

Private Sub SaveUISettings()
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, (chkOnTop.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MAXIMIZED, (Me.WindowState = vbMaximized)
  If Me.WindowState = vbNormal Then
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, Me.Width
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, Me.Height
  End If
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDKIND, CLng(m_FindKind)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDTEXT, TextToHex(m_FindText)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDCASE, m_FindCase
  If Not (FindWin Is Nothing) Then
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDLEFT, FindWin.Left
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FINDTOP, FindWin.Top
  End If
  If Not (SaveWin Is Nothing) Then
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_SAVELEFT, SaveWin.Left
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_SAVETOP, SaveWin.Top
  End If
End Sub

Private Sub Form_Resize()
  If Me.WindowState = vbMinimized Then Exit Sub
  MoveObjects
End Sub

'Changes not written: closing asks first (WORKPLAN T3.1).
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If m_Searching Or m_Saving Then Exit Sub
  If Not ConfirmDrop("Close DiskEditor") Then Cancel = 1
End Sub

'Typed characters go to the view while it has the focus (WORKPLAN T3.1): its scroll bar, which often holds
'the focus, has no KeyPress of its own.
Private Sub Form_KeyPress(KeyAscii As Integer)
  If m_Searching Or m_Saving Then Exit Sub
  If Not ViewHasFocus() Then Exit Sub
  If hexMain.TypeChar(KeyAscii) Then KeyAscii = 0
End Sub

Private Function ViewHasFocus() As Boolean
  On Error Resume Next
  ViewHasFocus = (Me.ActiveControl.Name = "hexMain")
  On Error GoTo 0
End Function

Private Sub Form_Unload(Cancel As Integer)
  'A search that runs is stopped first; RunFind closes the window when it has ended (WORKPLAN T1.8).
  If m_Searching Then
    m_CancelFind = True
    m_UnloadAfterFind = True
    Cancel = 1
    Exit Sub
  End If
  'So is a save (RunSave, WORKPLAN T1.9).
  If m_Saving Then
    m_CancelSave = True
    m_UnloadAfterFind = True
    Cancel = 1
    Exit Sub
  End If
  WindowUnhook
  SaveUISettings
  If Not (FindWin Is Nothing) Then
    Unload FindWin
    Set FindWin = Nothing
  End If
  If Not (SaveWin Is Nothing) Then
    Unload SaveWin
    Set SaveWin = Nothing
  End If
  If Not (CopyMenu Is Nothing) Then
    Unload CopyMenu
    Set CopyMenu = Nothing
  End If
  If Not Reader Is Nothing Then Reader.CloseSource
  If Not OpenMenu Is Nothing Then
    Unload OpenMenu
    Set OpenMenu = Nothing
  End If
End Sub

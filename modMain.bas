Attribute VB_Name = "modMain"
Option Explicit

Global Const SETTINGS_APPNAME As String = "UbesDiskEditor"
Global Const SETTINGS_SECTION As String = "Settings"
Global Const SETTINGS_ONTOP As String = "OnTop"
Global Const SETTINGS_LEFT As String = "WindowLeft"
Global Const SETTINGS_TOP As String = "WindowTop"
Global Const SETTINGS_WIDTH As String = "WindowWidth"
Global Const SETTINGS_HEIGHT As String = "WindowHeight"
Global Const SETTINGS_MAXIMIZED As String = "WindowMaximized"
Global Const SETTINGS_FINDKIND As String = "FindKind"
Global Const SETTINGS_FINDTEXT As String = "FindText"     'hex of its UTF-16 bytes
Global Const SETTINGS_FINDCASE As String = "FindMatchCase"
Global Const SETTINGS_FINDLEFT As String = "FindLeft"
Global Const SETTINGS_FINDTOP As String = "FindTop"
Global Const SETTINGS_SAVELEFT As String = "SaveLeft"
Global Const SETTINGS_SAVETOP As String = "SaveTop"

Global Const APP_NAME As String = "Ubehage's DiskEditor (v%vma.%vmi.%vre)"

Global Const FONT_MAIN As String = "Segoe UI"     'headings
Global Const FONT_SECONDARY As String = "Consolas" 'everything else
Global Const FONTSIZE_MAIN As Integer = 11
Global Const FONTSIZE_SECONDARY As Integer = 9

'The PowerTools palette (Design.md, section 1).
Global Const COLOR_BACKGROUND As Long = 2105376             '#202020  window and frame background
Global Const COLOR_CONTROLS As Long = 2763306               '#2A2A2A  buttons, boxes, empty part of bars, menus
Global Const COLOR_BUTTON_HOVER As Long = 3684408           '#383838
Global Const COLOR_BUTTON_PRESSED As Long = 3289650         '#323232
Global Const COLOR_BACKGROUND_DISABLED As Long = 5263440    '#505050

Global Const COLOR_TEXT As Long = 14737632                  '#E0E0E0  all normal text
Global Const COLOR_TEXT_HOVER As Long = 15790320            '#F0F0F0
Global Const COLOR_TEXT_DISABLED As Long = 7895160          '#787878
Global Const COLOR_TEXT_ONGREEN As Long = 15463654          '#E6F4EB
Global Const COLOR_TEXT_ONRED As Long = 15395579            '#FBEAEA
Global Const COLOR_TEXT_DISABLED_ONGREEN As Long = 12571832 '#B8D4BF
Global Const COLOR_TEXT_DISABLED_ONRED As Long = 11053264   '#D0A8A8

Global Const COLOR_GREEN As Long = 5023791                  '#2FA84C
Global Const COLOR_GREEN_HOVER As Long = 6339651            '#43BC60
Global Const COLOR_GREEN_PRESSED As Long = 4033061          '#258A3D
Global Const COLOR_GREEN_DISABLED As Long = 6455130         '#5A7F62
Global Const COLOR_YELLOW As Long = 4965861                 '#E5C54B
Global Const COLOR_YELLOW_HOVER As Long = 6673645           '#EDD465
Global Const COLOR_YELLOW_PRESSED As Long = 3710156         '#CC9C38
Global Const COLOR_YELLOW_DISABLED As Long = 7112080        '#90856C
Global Const COLOR_RED As Long = 4539862                    '#D64545
Global Const COLOR_RED_HOVER As Long = 6513642              '#EA6363
Global Const COLOR_RED_PRESSED As Long = 3223992            '#B83131
Global Const COLOR_RED_DISABLED As Long = 6776730           '#9A6767
Global Const COLOR_OUTLINE As Long = 3815994                '#3A3A3A  frames, button edges
Global Const COLOR_OUTLINE_LIGHT As Long = 7368816          '#707070  bar edges, hover edges, separators

Private Const FORMAT_MESSAGE_FROM_SYSTEM As Long = &H1000
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200
Private Declare Function FormatMessageW Lib "kernel32" (ByVal dwFlags As Long, ByVal lpSource As Long, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As Long, ByVal nSize As Long, ByVal Arguments As Long) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

Global ChangedByCode As Boolean  'A control's value is set by code: the controls raise no Click for it.

Global IsRunningInIDE As Boolean

Sub Main()
  IsRunningInIDE = IsInIDE()
  'The common-controls standard of every PowerTool (VB6.md): keep comctl32.dll loaded until the process ends,
  'so that it cannot unload while the windows still use it when the program closes. Never freed.
  Call LoadLibrary("comctl32.dll")
  Call InitCommonControls
  Load frmMain
  frmMain.SetForm
End Sub

Public Function IsInIDE() As Boolean
  Dim inIDE As Boolean
  inIDE = False
  On Error Resume Next
  Debug.Assert MakeIDECheck(inIDE)
  On Error GoTo 0
  IsInIDE = inIDE
End Function

Private Function MakeIDECheck(bSet As Boolean) As Boolean
  bSet = True
  MakeIDECheck = True
End Function

Public Function PadRight(ByVal Text As String, ByVal Width As Long) As String
  If Len(Text) >= Width Then PadRight = (Left$(Text, (Width - 1)) & " ") Else PadRight = (Text & Space$(Width - Len(Text)))
End Function

Public Function PadLeft(ByVal Text As String, ByVal Width As Long) As String
  If Len(Text) >= Width Then PadLeft = Text Else PadLeft = (Space$(Width - Len(Text)) & Text)
End Function

'Windows' text for an error, with its number: "Access is denied. (5)".
Public Function ErrorText(ByVal ErrorCode As Long) As String
  Dim s As String, n As Long
  s = String$(512, vbNullChar)
  n = FormatMessageW(FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS, 0&, ErrorCode, 0&, StrPtr(s), 512&, 0&)
  If n > 0 Then s = Left$(s, n) Else s = "Unknown error."
  s = Replace$(Replace$(s, vbCr, ""), vbLf, " ")
  ErrorText = (Trim$(s) & " (" & CStr(ErrorCode) & ")")
End Function

Public Function GetApplicationName() As String
  GetApplicationName = Replace$(Replace$(Replace$(APP_NAME, "%vma", CStr(App.Major)), "%vmi", CStr(App.Minor)), "%vre", CStr(App.Revision))
End Function

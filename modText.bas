Attribute VB_Name = "modText"
Option Explicit

'Numbers as the window writes them (moved here from modMain.bas unchanged, so that the test program
'tools/readtest, which has no modMain, can use modStruct.bas).

'A whole number with a comma between each group of three digits ("16,777,216"; owner, 2026-12-21: a space
'made one long number look like several).
Public Function NumText(ByVal Value As Currency) As String
  Dim s As String, r As String, neg As Boolean
  s = Format$(Int(Abs(Value)), "0")
  neg = (Value < 0)
  Do While Len(s) > 3
    r = ("," & Right$(s, 3) & r)
    s = Left$(s, (Len(s) - 3))
  Loop
  NumText = (IIf(neg, "-", "") & s & r)
End Function

'A size in bytes with three significant digits and a binary unit ("8.00 GiB", "931.5 GiB", "512 bytes").
'The decimal point is always "." (the window's own style, not the user's locale).
Public Function SizeText(ByVal Bytes As Currency) As String
  Dim units As Variant, v As Double, u As Long, s As String
  units = Array("bytes", "KiB", "MiB", "GiB", "TiB", "PiB")
  v = CDbl(Bytes)
  If v < 1024 Then
    SizeText = (NumText(Bytes) & " bytes")
    Exit Function
  End If
  Do While (v >= 1024) And (u < 5)
    v = (v / 1024)
    u = (u + 1)
  Loop
  If v < 10 Then
    s = Format$(v, "0.00")
  ElseIf v < 100 Then
    s = Format$(v, "0.0")
  ElseIf v < 1000 Then
    s = Format$(v, "0.0")
  Else
    s = Format$(v, "0")
  End If
  s = Replace$(s, ",", ".")
  SizeText = (s & " " & units(u))
End Function

'A whole number >= 0 in hex digits, without leading zeros ("10001C").
Public Function HexText(ByVal Value As Currency) As String
  Dim hi As Currency, lo As Long
  hi = Int(CDbl(Value) / 16777216#)
  If (hi * 16777216) > Value Then hi = (hi - 1)
  If ((hi + 1) * 16777216) <= Value Then hi = (hi + 1)
  lo = CLng(Value - (hi * 16777216))
  If hi > 0 Then HexText = (Hex$(hi) & Right$(("00000" & Hex$(lo)), 6)) Else HexText = Hex$(lo)
End Function

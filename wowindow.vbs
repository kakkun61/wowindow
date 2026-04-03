Option Explicit

If WScript.Arguments.Count < 1 Then
  WScript.Quit 2
End If

Dim shell, cmd, i
Set shell = CreateObject("WScript.Shell")

cmd = QuoteArg(WScript.Arguments.Item(0))
For i = 1 To WScript.Arguments.Count - 1
  cmd = cmd & " " & QuoteArg(WScript.Arguments.Item(i))
Next

' 0 = hidden window, False = do not wait
WScript.Quit shell.Run(cmd, 0, False)

Function QuoteArg(ByVal s)
  QuoteArg = Chr(34) & Replace(s, Chr(34), Chr(34) & Chr(34)) & Chr(34)
End Function

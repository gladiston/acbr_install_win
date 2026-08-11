' test-all.vbs - executa todos os instaladores em modo /auto
Option Explicit
Dim sh, fso, dir, tests, i, rc, cmd, failed
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
failed = 0
tests = Array( _
  "lpkinstall-builtin.vbs", _
  "lpkinstall-curadoria.vbs", _
  "lpkinstall-zeos.vbs", _
  "lpkinstall-frce.vbs", _
  "lpkinstall-stax.vbs", _
  "lpkinstall-powerpdf.vbs", _
  "lpkinstall-acbr.vbs" _
)
WScript.Echo "=== TESTE AUTOMATICO ACBR_INSTALL_WIN ==="
For i = 0 To UBound(tests)
  WScript.Echo ""
  WScript.Echo "######## " & tests(i) & " ########"
  cmd = "cscript.exe //nologo " & Chr(34) & dir & "\" & tests(i) & Chr(34) & " C:\lazarus /auto"
  rc = sh.Run(cmd, 1, True)
  WScript.Echo "RESULTADO " & tests(i) & " = " & rc
  If rc <> 0 Then failed = failed + 1
Next
WScript.Echo ""
WScript.Echo "=== FIM: falhas=" & failed & " ==="
If failed > 0 Then WScript.Quit 1
WScript.Quit 0
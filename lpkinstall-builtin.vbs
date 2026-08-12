' lpkinstall-builtin.vbs - Instala pacotes nativos e recompila a IDE Lazarus (Windows)

Option Explicit

Sub Include(relativeFile)
  Dim fso, path, stream, content
  Set fso = CreateObject("Scripting.FileSystemObject")
  path = fso.BuildPath(fso.GetParentFolderName(WScript.ScriptFullName), relativeFile)
  If Not fso.FileExists(path) Then
    WScript.Echo "Arquivo nao encontrado: " & path
    WScript.Quit 1
  End If
  Set stream = fso.OpenTextFile(path, 1)
  content = stream.ReadAll
  stream.Close
  ExecuteGlobal content
End Sub

Include "lpkinstall-common.vbs"
RequireCscript
InitCommon

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
EnsureFpc
AskWidgetset True

Dim packages, i, fullLpk, st, ts

packages = Array( _
  "exampleswindow\exampleprojects.lpk", _
  "lazreport\source\lazreport.lpk", _
  "fpreport\design\lazfpreportdesign.lpk", _
  "images\imagesforlazarus.lpk", _
  "dbexport\lazdbexport.lpk", _
  "multithreadprocs\multithreadprocslaz.lpk", _
  "onlinepackagemanager\onlinepackagemanager.lpk", _
  "memds\memdslaz.lpk", _
  "datetimectrls\datetimectrls.lpk", _
  "datetimectrls\design\datetimectrlsdsgn.lpk", _
  "iconfinder\packages\runtime\iconfinder_pkg.lpk", _
  "iconfinder\packages\designtime\iconfinder_dsgn_pkg.lpk", _
  "todolist\todolistlaz.lpk", _
  "datadict\lazdatadict.lpk", _
  "anchordocking\anchordocking.lpk", _
  "anchordocking\design\anchordockingdsgn.lpk", _
  "dockedformeditor\dockedformeditor.lpk" _
)

Log ""
Log "---------- PACOTES QUE SERAO INSTALADOS ---------"
For i = 0 To UBound(packages)
  fullLpk = PathJoin(gLazarusComponents, packages(i))
  If FileExists(fullLpk) Then
    Log "  [OK] " & packages(i)
  Else
    Log "  [AUSENTE] " & packages(i)
  End If
  Log "       " & fullLpk
Next
Log "Total: " & (UBound(packages) + 1) & " pacote(s)"
Log ""

If Not AskYesNo("Prosseguir com a instalacao destes pacotes", True) Then
  Log "Instalacao dos pacotes basicos cancelada."
  ExitScript 0
End If

Log "=============================================="
Log "Iniciando registro de pacotes..."
Log "=============================================="

ts = FileTimestamp(gLazBin)
For i = 0 To UBound(packages)
  fullLpk = PathJoin(gLazarusComponents, packages(i))
  If FileExists(fullLpk) Then
    ' Runtime-only (ex.: iconfinder_pkg) nao aceita --add-package; InstallLpkFile
    ' faz fallback para compile + --add-package-link.
    st = InstallLpkFile(fullLpk)
    If st <> 1 Then Fail "Erro ao instalar: " & fullLpk
  Else
    Log "Aviso: pacote nao encontrado: " & packages(i)
  End If
Next

RebuildIde
Log "SUCESSO: IDE Lazarus recompilada e pacotes instalados."
FinishOk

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

Dim packages, n, resp
n = 0
ReDim packages(20)
packages(n) = "exampleswindow\exampleprojects.lpk" : n = n + 1
packages(n) = "lazreport\source\lazreport.lpk" : n = n + 1
packages(n) = "fpreport\design\lazfpreportdesign.lpk" : n = n + 1
packages(n) = "images\imagesforlazarus.lpk" : n = n + 1
packages(n) = "dbexport\lazdbexport.lpk" : n = n + 1
packages(n) = "multithreadprocs\multithreadprocslaz.lpk" : n = n + 1
packages(n) = "onlinepackagemanager\onlinepackagemanager.lpk" : n = n + 1

Log ""
Log "---------- OPCOES DE DOCKING ---------"
If AskYesNo("Deseja ativar o docking na IDE", False) Then
  packages(n) = "anchordocking\anchordocking.lpk" : n = n + 1
  packages(n) = "anchordocking\design\anchordockingdsgn.lpk" : n = n + 1
End If
If AskYesNo("Deseja ativar o docking de formulario na IDE", False) Then
  packages(n) = "dockedformeditor\dockedformeditor.lpk" : n = n + 1
End If
ReDim Preserve packages(n - 1)

Dim i, fullLpk, rc, ts
Log ""
Log "---------- PACOTES A INSTALAR ---------"
For i = 0 To UBound(packages)
  Log "  - " & PathJoin(gLazarusComponents, packages(i))
Next

Log "=============================================="
Log "Iniciando registro de pacotes..."
Log "=============================================="

ts = FileTimestamp(gLazBin)
For i = 0 To UBound(packages)
  fullLpk = PathJoin(gLazarusComponents, packages(i))
  If FileExists(fullLpk) Then
    Log "Registrando: " & fullLpk
    rc = RunLazBuild("--add-package " & Quote(fullLpk))
    If rc <> 0 Then Fail "Erro ao instalar: " & fullLpk
  Else
    Log "Aviso: pacote nao encontrado: " & packages(i)
  End If
Next

RebuildIde
Log "SUCESSO: IDE Lazarus recompilada e pacotes instalados."

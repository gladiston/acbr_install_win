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

Dim packages, n, i, fullLpk, rc, ts, baseList

baseList = Array( _
  "exampleswindow\exampleprojects.lpk", _
  "lazreport\source\lazreport.lpk", _
  "fpreport\design\lazfpreportdesign.lpk", _
  "images\imagesforlazarus.lpk", _
  "dbexport\lazdbexport.lpk", _
  "multithreadprocs\multithreadprocslaz.lpk", _
  "onlinepackagemanager\onlinepackagemanager.lpk" _
)

Log ""
Log "---------- PACOTES BASICOS (sempre) ---------"
For i = 0 To UBound(baseList)
  Log "  - " & baseList(i)
  Log "      " & PathJoin(gLazarusComponents, baseList(i))
Next

n = 0
ReDim packages(20)
For i = 0 To UBound(baseList)
  packages(n) = baseList(i)
  n = n + 1
Next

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
    Log "Registrando: " & fullLpk
    rc = RunLazBuild("--add-package " & Quote(fullLpk))
    If rc <> 0 Then Fail "Erro ao instalar: " & fullLpk
  Else
    Log "Aviso: pacote nao encontrado: " & packages(i)
  End If
Next

RebuildIde
Log "SUCESSO: IDE Lazarus recompilada e pacotes instalados."
FinishOk

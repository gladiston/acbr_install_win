' lpkinstall-docking.vbs - Ativa docking na IDE Lazarus (Windows)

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
InitLog "lpkinstall-docking.vbs"

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
EnsureFpc
AskWidgetset True

Dim packages(), n, i, fullLpk, rc, ts
n = 0
ReDim packages(10)

Log ""
Log "---------- DOCKING ---------"
If AskYesNo("Deseja ativar o docking na IDE", True) Then
  packages(n) = "anchordocking\anchordocking.lpk" : n = n + 1
  packages(n) = "anchordocking\design\anchordockingdsgn.lpk" : n = n + 1
End If
If AskYesNo("Deseja ativar o docking de formulario na IDE", True) Then
  packages(n) = "dockedformeditor\dockedformeditor.lpk" : n = n + 1
End If

If n = 0 Then
  Log "Nenhuma opcao de docking selecionada."
  ExitScript 0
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

If Not AskYesNo("Prosseguir com a instalacao do docking", True) Then
  Log "Instalacao do docking cancelada."
  ExitScript 0
End If

Log "=============================================="
Log "Iniciando registro de pacotes de docking..."
Log "=============================================="

ts = FileTimestamp(gLazBin)
For i = 0 To UBound(packages)
  fullLpk = PathJoin(gLazarusComponents, packages(i))
  If FileExists(fullLpk) Then
    Log "Registrando: " & fullLpk
    rc = RunLazBuild("--add-package " & Quote(fullLpk))
    If rc <> 0 Then Fail "Erro ao instalar: " & fullLpk
  Else
    Fail "Pacote nao encontrado: " & packages(i)
  End If
Next

RebuildIde
Log "SUCESSO: docking instalado e IDE recompilada."
FinishOk

' lpkinstall-frce.vbs - Compila e instala FortesReport-CE no Lazarus (Windows)
' Fonte: Git https://github.com/fortesinformatica/fortesreport-ce.git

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

Const FORTES_REPO_URL = "https://github.com/fortesinformatica/fortesreport-ce.git"

Dim fortesDir, fortesBranch, frceLpk, rc

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True
EnsureGit

fortesDir = PathJoin(gLazarusComponents, "fortesreport-ce")
fortesBranch = ""

Function SelectFortesBranch()
  Dim resp, custom
  Log ""
  Log "------------ FORTESREPORT-CE ------------"
  Log "Qual branch do FortesReport-CE deseja instalar"
  Log "1) origin/HEAD (padrao)"
  Log "2) outros"
  resp = Ask("> ", "1")
  Select Case LCase(resp)
    Case "", "1", "origin/head"
      SelectFortesBranch = "origin/HEAD"
    Case "2", "outros", "outra"
      If Not FolderExists(PathJoin(fortesDir, ".git")) Then
        Log "Clonando FortesReport-CE para listar branches..."
        rc = RunCmd("git clone " & Quote(FORTES_REPO_URL) & " " & Quote(fortesDir))
        If rc <> 0 Then Fail "Falha no git clone do FortesReport-CE."
      End If
      RunCmd "git -C " & Quote(fortesDir) & " fetch --all --prune"
      RunCmd "git -C " & Quote(fortesDir) & " branch -r"
      custom = Ask("Digite a branch remota (ex.: origin/master): ", "")
      If custom = "" Then Fail "Branch nao informada."
      SelectFortesBranch = custom
    Case Else
      SelectFortesBranch = resp
  End Select
End Function

Sub SwitchFortesBranch()
  Dim localBranch
  Log "Selecionando branch: " & fortesBranch
  If Left(LCase(fortesBranch), 7) = "origin/" Then
    localBranch = Mid(fortesBranch, 8)
    If LCase(localBranch) = "head" Then
      rc = RunCmd("git -C " & Quote(fortesDir) & " switch --detach " & Quote(fortesBranch))
    Else
      rc = RunCmdHidden("git -C " & Quote(fortesDir) & " show-ref --verify --quiet refs/heads/" & localBranch)
      If rc = 0 Then
        RunCmd "git -C " & Quote(fortesDir) & " switch " & Quote(localBranch)
        RunCmdHidden "git -C " & Quote(fortesDir) & " branch --set-upstream-to=" & Quote(fortesBranch) & " " & Quote(localBranch)
        RunCmd "git -C " & Quote(fortesDir) & " pull -f"
      Else
        rc = RunCmd("git -C " & Quote(fortesDir) & " switch --track " & Quote(fortesBranch))
        If rc = 0 Then RunCmd "git -C " & Quote(fortesDir) & " pull -f"
      End If
    End If
  Else
    rc = RunCmd("git -C " & Quote(fortesDir) & " switch " & Quote(fortesBranch))
    If rc = 0 Then RunCmd "git -C " & Quote(fortesDir) & " pull -f"
  End If
  If rc <> 0 Then Fail "Nao foi possivel trocar para a branch: " & fortesBranch
End Sub

Sub EnsureFortesFromGit()
  EnsureGit
  If FolderExists(fortesDir) And Not FolderExists(PathJoin(fortesDir, ".git")) Then
    Fail "Ja existe pasta fortesreport-ce, mas nao e repositorio git: " & fortesDir
  End If
  If Not FolderExists(PathJoin(fortesDir, ".git")) Then
    rc = RunCmd("git clone " & Quote(FORTES_REPO_URL) & " " & Quote(fortesDir))
    If rc <> 0 Then Fail "Falha no git clone do FortesReport-CE."
  Else
    rc = RunCmd("git -C " & Quote(fortesDir) & " pull -f")
    If rc <> 0 Then
      Log "Aviso: git pull falhou; atualizando referencias..."
      RunCmd "git -C " & Quote(fortesDir) & " fetch --all --prune"
    End If
  End If
  RunCmd "git -C " & Quote(fortesDir) & " fetch --all --prune"
  SwitchFortesBranch
End Sub

fortesBranch = SelectFortesBranch()
EnsureFortesFromGit

CleanComponentBuildArtifacts "FortesReport-CE", gLazarusComponents, fortesDir, Array("Binary\libLaz")
EnsureFpc

frceLpk = PathJoin(fortesDir, "Packages\frce.lpk")
If Not FileExists(frceLpk) Then
  Fail "Estrutura do FortesReport-CE invalida. Nao encontrei: " & frceLpk
End If

Log "=============================================="
Log "FortesReport-CE no Lazarus"
Log "Lazarus : " & gLazarusDir
Log "Fonte   : " & FORTES_REPO_URL
Log "Branch  : " & fortesBranch
Log "Pacote  : " & frceLpk
Log "=============================================="

rc = RunLazBuild("--add-package " & Quote(frceLpk))
If rc <> 0 Then Fail "Erro ao instalar FortesReport-CE."
RebuildIde
Log "Concluido. Abra o Lazarus para ver o FortesReport-CE na paleta."
FinishOk

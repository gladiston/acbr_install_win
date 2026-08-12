' lpkinstall-zeos.vbs - Compila (runtime) e instala (design-time) Zeos no Lazarus (Windows)
' Fonte: Git https://github.com/marsupilami79/zeoslib.git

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

Const ZEOS_REPO_URL = "https://github.com/marsupilami79/zeoslib.git"

Dim zeosDir, zeosBranch, zeosLazDir, rc

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
EnsureGit

zeosDir = PathJoin(gLazarusComponents, "zeoslib")
zeosBranch = ""

Function SelectZeosBranch()
  Dim resp, custom
  Log ""
  Log "--------------- ZEOS ---------------"
  Log "Qual branch do Zeos deseja instalar"
  Log "(ENTER vazio cancela)"
  Log "1) origin/8.0-patches"
  Log "2) origin/8.0.0-stable (recomendado no Windows/FPC 3.2.2)"
  Log "3) outra"
  Log "4) origin/HEAD (master; desenvolvimento)"
  resp = Ask("> ", "2")
  Select Case LCase(resp)
    Case ""
      Log "Instalacao do Zeos cancelada."
      ExitScript 0
    Case "1", "origin/8.0-patches"
      SelectZeosBranch = "origin/8.0-patches"
    Case "2", "origin/8.0.0-stable"
      SelectZeosBranch = "origin/8.0.0-stable"
    Case "3", "outra"
      Log "Branches remotas disponiveis (sem clonar):"
      RunCmd "git ls-remote --heads " & Quote(ZEOS_REPO_URL)
      custom = Ask("Digite a branch remota (ex.: origin/8.0-patches): ", "")
      If custom = "" Then Fail "Branch do Zeos nao informada."
      If Left(LCase(custom), 7) <> "origin/" And InStr(custom, "/") = 0 Then
        custom = "origin/" & custom
      End If
      SelectZeosBranch = custom
    Case "4", "origin/head"
      SelectZeosBranch = "origin/HEAD"
    Case Else
      SelectZeosBranch = resp
  End Select
End Function

Sub SwitchZeosBranch()
  Dim localBranch
  Log "Selecionando branch do Zeos: " & zeosBranch
  If Left(LCase(zeosBranch), 7) = "origin/" Then
    localBranch = Mid(zeosBranch, 8)
    If LCase(localBranch) = "head" Then
      rc = RunCmd("git -C " & Quote(zeosDir) & " switch --detach " & Quote(zeosBranch))
    Else
      rc = RunCmdHidden("git -C " & Quote(zeosDir) & " show-ref --verify --quiet refs/heads/" & localBranch)
      If rc = 0 Then
        RunCmd "git -C " & Quote(zeosDir) & " switch " & Quote(localBranch)
        RunCmdHidden "git -C " & Quote(zeosDir) & " branch --set-upstream-to=" & Quote(zeosBranch) & " " & Quote(localBranch)
        RunCmd "git -C " & Quote(zeosDir) & " pull -f"
      Else
        rc = RunCmd("git -C " & Quote(zeosDir) & " switch --track " & Quote(zeosBranch))
        If rc = 0 Then RunCmd "git -C " & Quote(zeosDir) & " pull -f"
      End If
    End If
  Else
    rc = RunCmd("git -C " & Quote(zeosDir) & " switch " & Quote(zeosBranch))
    If rc = 0 Then RunCmd "git -C " & Quote(zeosDir) & " pull -f"
  End If
  If rc <> 0 Then Fail "Nao foi possivel trocar para a branch: " & zeosBranch
End Sub

Sub EnsureZeosFromGit()
  EnsureGit
  If FolderExists(zeosDir) And Not FolderExists(PathJoin(zeosDir, ".git")) Then
    Fail "Ja existe pasta zeoslib, mas nao e repositorio git: " & zeosDir
  End If
  If Not FolderExists(PathJoin(zeosDir, ".git")) Then
    rc = RunCmd("git clone " & Quote(ZEOS_REPO_URL) & " " & Quote(zeosDir))
    If rc <> 0 Then Fail "Falha no git clone do Zeos."
  Else
    rc = RunCmd("git -C " & Quote(zeosDir) & " pull -f")
    If rc <> 0 Then
      Log "Aviso: git pull falhou; atualizando referencias remotas..."
      RunCmd "git -C " & Quote(zeosDir) & " fetch --all --prune"
    End If
  End If
  RunCmd "git -C " & Quote(zeosDir) & " fetch --all --prune"
  SwitchZeosBranch
End Sub

Sub PatchZeosFpcSizeT()
  Dim compatFile, text, oldLine, newBlock, out
  compatFile = PathJoin(zeosDir, "src\core\ZCompatibility.pas")
  If Not FileExists(compatFile) Then Exit Sub
  text = gFSO.OpenTextFile(compatFile, 1).ReadAll
  oldLine = "  {$IFNDEF FPC}{$IF NOT DECLARED(size_t)}size_t = Cardinal;{$IFEND}{$ENDIF} // For older Delphis"
  If InStr(text, oldLine) = 0 Then Exit Sub
  Log "Aplicando correcao de compatibilidade FPC (size_t) em ZCompatibility.pas..."
  newBlock = "  {$IFDEF FPC}" & vbCrLf & _
    "    {$IF not declared(size_t)}" & vbCrLf & _
    "      {$IFDEF WINDOWS}" & vbCrLf & _
    "        size_t = Cardinal;" & vbCrLf & _
    "      {$ELSE}" & vbCrLf & _
    "        {$IFDEF CPU64}" & vbCrLf & _
    "          size_t = QWord;" & vbCrLf & _
    "        {$ELSE}" & vbCrLf & _
    "          size_t = Cardinal;" & vbCrLf & _
    "        {$ENDIF}" & vbCrLf & _
    "      {$ENDIF}" & vbCrLf & _
    "    {$IFEND}" & vbCrLf & _
    "  {$ELSE}" & vbCrLf & _
    "    {$IF NOT DECLARED(size_t) AND DECLARED(TSize_T)}size_t = TSize_T;{$ELSE}size_t = Cardinal;{$IFEND} // For older Delphis" & vbCrLf & _
    "  {$ENDIF}"
  text = Replace(text, oldLine, newBlock, 1, 1)
  Set out = gFSO.OpenTextFile(compatFile, 2, True)
  out.Write text
  out.Close
  Log "  Corrigido: " & compatFile
End Sub

Sub PatchZeosFpcTFormatSettings()
  Dim cborFile, text, oldBlock, newBlock, out
  cborFile = PathJoin(zeosDir, "src\core\ZCbor.pas")
  If Not FileExists(cborFile) Then Exit Sub
  text = gFSO.OpenTextFile(cborFile, 1).ReadAll
  oldBlock = "fmt := TFormatSettings.Create;"
  If InStr(text, oldBlock) = 0 Then Exit Sub
  newBlock = "{$IFDEF FPC}fmt := DefaultFormatSettings;{$ELSE}fmt := TFormatSettings.Create;{$ENDIF}"
  If InStr(text, "DefaultFormatSettings;{$ELSE}fmt := TFormatSettings.Create") > 0 Then Exit Sub
  Log "Aplicando correcao FPC (TFormatSettings) em ZCbor.pas..."
  text = Replace(text, oldBlock, newBlock, 1, 1)
  Set out = gFSO.OpenTextFile(cborFile, 2, True)
  out.Write text
  out.Close
  Log "  Corrigido: " & cborFile
End Sub

zeosBranch = SelectZeosBranch()
AskWidgetset True
EnsureFpc

Log ""
Log "=============================================="
Log "Resumo Zeos (perguntas concluidas)"
Log "Lazarus : " & gLazarusDir
Log "Fonte   : " & ZEOS_REPO_URL
Log "Branch  : " & zeosBranch
Log "Widget  : " & Replace(gWidgetsetArg, "--widgetset=", "")
Log "Destino : " & zeosDir
Log "=============================================="
If Not AskYesNo("Confirmar e iniciar download/instalacao (sem mais perguntas)", True) Then
  Log "Instalacao do Zeos cancelada."
  ExitScript 0
End If

EnsureZeosFromGit

PatchZeosFpcSizeT
PatchZeosFpcTFormatSettings
CleanComponentBuildArtifacts "Zeos", gLazarusComponents, zeosDir, Array("packages\lazarus\lib")

zeosLazDir = PathJoin(zeosDir, "packages\lazarus")
If Not FileExists(PathJoin(zeosLazDir, "zcomponent.lpk")) Then
  Fail "Estrutura do Zeos invalida. Nao encontrei zcomponent.lpk em: " & zeosLazDir
End If

Dim runtimePkgs, designPkgs, i, pkg
runtimePkgs = Array("zcore.lpk", "zplain.lpk", "zparsesql.lpk", "zdbc.lpk", "zcomponent.lpk")
designPkgs = Array("zcomponentdesign.lpk")

Log "=============================================="
Log "Instalando Zeos no Lazarus"
Log "Zeos    : " & zeosLazDir
Log "=============================================="

For i = 0 To UBound(runtimePkgs)
  pkg = PathJoin(zeosLazDir, runtimePkgs(i))
  If Not FileExists(pkg) Then Fail "Pacote nao encontrado: " & pkg
  Log "Compilando runtime: " & pkg
  rc = RunLazBuild(Quote(pkg))
  If rc <> 0 Then Fail "Falha ao compilar: " & pkg
Next

For i = 0 To UBound(designPkgs)
  pkg = PathJoin(zeosLazDir, designPkgs(i))
  If Not FileExists(pkg) Then Fail "Pacote nao encontrado: " & pkg
  Log "Instalando design-time: " & pkg
  rc = RunLazBuild("--add-package " & Quote(pkg))
  If rc <> 0 Then Fail "Falha ao instalar: " & pkg
Next

RebuildIde
Log "Concluido. Abra o Lazarus para ver o Zeos na paleta."
FinishOk

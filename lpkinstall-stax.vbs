' lpkinstall-stax.vbs - Baixa, compila e instala o pacote fpStax no Lazarus (Windows)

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

Const STAX_GIT_URL = "https://github.com/dgaspary/fpStax.git"

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True
EnsureGit

Dim staxDir, staxLpk, rc
staxDir = PathJoin(gLazarusComponents, "stax")
staxLpk = PathJoin(staxDir, "Stax-package\Stax.lpk")

If FolderExists(staxDir) And Not FolderExists(PathJoin(staxDir, ".git")) Then
  Fail "J existe uma pasta stax, mas ela no  um repositrio git vlido:" & vbCrLf & "  " & staxDir
End If

If Not FolderExists(PathJoin(staxDir, ".git")) Then
  rc = RunCmd("git clone " & Quote(STAX_GIT_URL) & " " & Quote(staxDir))
  If rc <> 0 Then Fail "Falha no git clone do Stax."
Else
  rc = RunCmd("git -C " & Quote(staxDir) & " pull -f")
  If rc <> 0 Then Log "Aviso: git pull falhou; continuando com o que h na pasta."
End If

CleanComponentBuildArtifacts "Stax", gLazarusComponents, staxDir, Array("Stax-package\lib")

If Not FileExists(staxLpk) Then
  Fail "Pacote Stax no encontrado: " & staxLpk
End If

Log "=============================================="
Log "Stax no Lazarus"
Log "Lazarus : " & gLazarusDir
Log "Pacote  : " & staxLpk
Log "=============================================="

rc = RunLazBuild("--add-package " & Quote(staxLpk))
If rc <> 0 Then Fail "Erro ao instalar Stax."
RebuildIde
Log "Concluido. Abra novamente o Lazarus para ver o Stax disponivel."

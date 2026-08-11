' lpkinstall-powerpdf.vbs - Baixa e instala PowerPDF no Lazarus (Windows)

Option Explicit

Sub Include(relativeFile)
  Dim fso, path, stream, content
  Set fso = CreateObject("Scripting.FileSystemObject")
  path = fso.BuildPath(fso.GetParentFolderName(WScript.ScriptFullName), relativeFile)
  If Not fso.FileExists(path) Then
    WScript.Echo "Arquivo no encontrado: " & path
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

Const POWERPDF_SVN_URL = "svn://svn.code.sf.net/p/lazarus-ccr/svn/components/powerpdf"

ResolveLazarus GetArgOrEmpty(0)
CheckLazarusClosed
SetupPcp False
AskWidgetset True
EnsureSvn

Dim powerpdfDir, powerpdfLpk, rc
powerpdfDir = PathJoin(gLazarusComponents, "powerpdf")
powerpdfLpk = PathJoin(powerpdfDir, "pack_powerpdf.lpk")

If FolderExists(powerpdfDir) Then
  rc = RunCmdHidden("svn info " & Quote(powerpdfDir) & " >nul 2>nul")
  If rc <> 0 And Not FolderExists(PathJoin(powerpdfDir, ".svn")) Then
    Fail "J existe uma pasta powerpdf, mas ela no  uma working copy SVN vlida:" & vbCrLf & "  " & powerpdfDir
  End If
End If

If Not FolderExists(PathJoin(powerpdfDir, ".svn")) Then
  rc = RunCmd("svn checkout " & Quote(POWERPDF_SVN_URL) & " " & Quote(powerpdfDir))
  If rc <> 0 Then Fail "Falha no svn checkout do PowerPDF."
Else
  RunCmdHidden "svn cleanup " & Quote(powerpdfDir)
  rc = RunCmd("svn update --accept theirs-full " & Quote(powerpdfDir))
  If rc <> 0 Then Log "Aviso: svn update falhou; continuando."
End If

CleanComponentBuildArtifacts "PowerPDF", gLazarusComponents, powerpdfDir, Array("lib")

If Not FileExists(powerpdfLpk) Then
  Fail "Pacote PowerPDF no encontrado: " & powerpdfLpk
End If

Log "=============================================="
Log "PowerPDF no Lazarus"
Log "Lazarus : " & gLazarusDir
Log "Pacote  : " & powerpdfLpk
Log "=============================================="

rc = RunLazBuild("--add-package " & Quote(powerpdfLpk))
If rc <> 0 Then Fail "Erro ao instalar PowerPDF."
RebuildIde
Log "Concludo. Abra novamente o Lazarus para ver o PowerPDF disponvel."

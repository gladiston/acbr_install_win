' lpkinstall-powerpdf.vbs - Baixa e instala PowerPDF no Lazarus (Windows)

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

Const POWERPDF_SVN_URL1 = "https://svn.code.sf.net/p/lazarus-ccr/code/components/powerpdf"
Const POWERPDF_SVN_URL2 = "svn://svn.code.sf.net/p/lazarus-ccr/svn/components/powerpdf"
' SourceForge (mais atual / fallback confiavel)
Const POWERPDF_TGZ_URL = "https://sourceforge.net/projects/lazarus-ccr/files/PowerPDF/powerpdf_0.9.17_20240624_new.tar.gz/download"
Const POWERPDF_TGZ_URL_ALT = "https://master.dl.sourceforge.net/project/lazarus-ccr/PowerPDF/powerpdf_0.9.17_20240624_new.tar.gz"

Dim powerpdfDir, powerpdfLpk, rc, ok

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True

powerpdfDir = PathJoin(gLazarusComponents, "powerpdf")
powerpdfLpk = PathJoin(powerpdfDir, "pack_powerpdf.lpk")

Function EnsurePowerPdfFromSvn(url)
  Dim r
  Log "Tentando SVN: " & url
  EnsureSvn
  r = RunCmd(SvnCmd("checkout " & Quote(url) & " " & Quote(powerpdfDir)))
  EnsurePowerPdfFromSvn = (r = 0 And FileExists(powerpdfLpk))
End Function

Function EnsurePowerPdfFromTarball()
  Dim tmpRoot, archive, extractDir, folder, subf, found, urls, u, i
  tmpRoot = PathJoin(gShell.ExpandEnvironmentStrings("%TEMP%"), "acbr_powerpdf_" & Replace(gFSO.GetTempName, ".tmp", ""))
  If Not FolderExists(tmpRoot) Then gFSO.CreateFolder tmpRoot
  archive = PathJoin(tmpRoot, "powerpdf.tgz")
  extractDir = PathJoin(tmpRoot, "extract")
  If Not FolderExists(extractDir) Then gFSO.CreateFolder extractDir

  urls = Array(POWERPDF_TGZ_URL, POWERPDF_TGZ_URL_ALT)
  For i = 0 To UBound(urls)
    u = urls(i)
    If FileExists(archive) Then
      On Error Resume Next
      gFSO.DeleteFile archive, True
      On Error GoTo 0
    End If
    If DownloadFile(u, archive) Then Exit For
  Next
  If Not FileExists(archive) Then
    EnsurePowerPdfFromTarball = False
    Exit Function
  End If
  If Not ExtractTarGz(archive, extractDir) Then
    EnsurePowerPdfFromTarball = False
    Exit Function
  End If

  found = ""
  Set folder = gFSO.GetFolder(extractDir)
  For Each subf In folder.SubFolders
    If FileExists(PathJoin(subf.Path, "pack_powerpdf.lpk")) Then
      found = subf.Path
      Exit For
    End If
  Next
  If found = "" And FileExists(PathJoin(extractDir, "pack_powerpdf.lpk")) Then found = extractDir
  If found = "" Then
    EnsurePowerPdfFromTarball = False
    Exit Function
  End If

  If FolderExists(powerpdfDir) Then
    On Error Resume Next
    gFSO.DeleteFolder powerpdfDir, True
    On Error GoTo 0
  End If
  gFSO.MoveFolder found, powerpdfDir
  EnsurePowerPdfFromTarball = FileExists(powerpdfLpk)
End Function

If FileExists(powerpdfLpk) Then
  Log "PowerPDF ja presente em: " & powerpdfDir
Else
  If FolderExists(powerpdfDir) Then
    On Error Resume Next
    gFSO.DeleteFolder powerpdfDir, True
    On Error GoTo 0
  End If

  ' Preferir tarball do SourceForge (mais estavel que SVN do CCR)
  ok = False
  Log "Obtendo PowerPDF via SourceForge (tarball)..."
  ok = EnsurePowerPdfFromTarball()

  If Not ok Then
    Log "Tarball falhou; tentando SVN como fallback..."
    If FindSlikSvn() <> "" Then
      EnsureSvn
      ok = EnsurePowerPdfFromSvn(POWERPDF_SVN_URL1)
      If Not ok Then ok = EnsurePowerPdfFromSvn(POWERPDF_SVN_URL2)
    End If
  End If

  If Not ok Or Not FileExists(powerpdfLpk) Then
    Fail "Nao foi possivel obter o PowerPDF (download HTTP e SVN falharam)."
  End If
End If

CleanComponentBuildArtifacts "PowerPDF", gLazarusComponents, powerpdfDir, Array("lib")

Log "=============================================="
Log "PowerPDF no Lazarus"
Log "Lazarus : " & gLazarusDir
Log "Pacote  : " & powerpdfLpk
Log "=============================================="

rc = RunLazBuild("--add-package " & Quote(powerpdfLpk))
If rc <> 0 Then Fail "Erro ao instalar PowerPDF."
RebuildIde
Log "Concluido. Abra novamente o Lazarus para ver o PowerPDF disponivel."
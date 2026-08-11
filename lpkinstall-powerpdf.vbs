' lpkinstall-powerpdf.vbs - Baixa e instala PowerPDF no Lazarus (Windows)
' Fonte unica: OPM https://packages.lazarus-ide.org/PowerPDF.zip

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

Const POWERPDF_OPM_ZIP = "PowerPDF.zip"

Dim powerpdfDir, powerpdfLpk, rc

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True

powerpdfDir = PathJoin(gLazarusComponents, "powerpdf")
powerpdfLpk = PathJoin(powerpdfDir, "pack_powerpdf.lpk")

If Not EnsureOpmZip(POWERPDF_OPM_ZIP, powerpdfDir, "pack_powerpdf.lpk") Then
  Fail "Nao foi possivel obter PowerPDF de " & OPM_BASE_URL & POWERPDF_OPM_ZIP
End If

CleanComponentBuildArtifacts "PowerPDF", gLazarusComponents, powerpdfDir, Array("lib")

If Not FileExists(powerpdfLpk) Then
  Fail "Pacote PowerPDF nao encontrado: " & powerpdfLpk
End If

Log "=============================================="
Log "PowerPDF no Lazarus"
Log "Lazarus : " & gLazarusDir
Log "Fonte   : " & OPM_BASE_URL & POWERPDF_OPM_ZIP
Log "Pacote  : " & powerpdfLpk
Log "=============================================="

rc = RunLazBuild("--add-package " & Quote(powerpdfLpk))
If rc <> 0 Then Fail "Erro ao instalar PowerPDF."
RebuildIde
Log "Concluido. Abra novamente o Lazarus para ver o PowerPDF disponivel."
FinishOk

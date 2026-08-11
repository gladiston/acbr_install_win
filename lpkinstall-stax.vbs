' lpkinstall-stax.vbs - Baixa, compila e instala o pacote fpStax no Lazarus (Windows)
' Fonte: OPM https://packages.lazarus-ide.org/FpStax.zip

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

Const STAX_OPM_ZIP = "FpStax.zip"

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True

Dim staxDir, staxLpk, rc
staxDir = PathJoin(gLazarusComponents, "stax")
staxLpk = PathJoin(staxDir, "Stax-package\Stax.lpk")

If Not EnsureOpmZip(STAX_OPM_ZIP, staxDir, "Stax-package\Stax.lpk") Then
  Fail "Nao foi possivel obter Stax de " & OPM_BASE_URL & STAX_OPM_ZIP
End If

CleanComponentBuildArtifacts "Stax", gLazarusComponents, staxDir, Array("Stax-package\lib")

If Not FileExists(staxLpk) Then
  Fail "Pacote Stax nao encontrado: " & staxLpk
End If

Log "=============================================="
Log "Stax no Lazarus"
Log "Lazarus : " & gLazarusDir
Log "Fonte   : " & OPM_BASE_URL & STAX_OPM_ZIP
Log "Pacote  : " & staxLpk
Log "=============================================="

rc = RunLazBuild("--add-package " & Quote(staxLpk))
If rc <> 0 Then Fail "Erro ao instalar Stax."
RebuildIde
Log "Concluido. Abra novamente o Lazarus para ver o Stax disponivel."
FinishOk

' lpkinstall-synapse.vbs - Baixa e compila o pacote runtime Synapse (Windows)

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

Const SYNAPSE_GIT_URL = "https://github.com/geby/synapse.git"

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True
EnsureGit

Dim synapseDir, synapseLpk, candidates, i, rc
synapseDir = PathJoin(gLazarusComponents, "synapse")

If FolderExists(synapseDir) And Not FolderExists(PathJoin(synapseDir, ".git")) Then
  Fail "J existe uma pasta synapse, mas ela no  um repositrio git vlido:" & vbCrLf & "  " & synapseDir
End If

If Not FolderExists(PathJoin(synapseDir, ".git")) Then
  rc = RunCmd("git clone " & Quote(SYNAPSE_GIT_URL) & " " & Quote(synapseDir))
  If rc <> 0 Then Fail "Falha no git clone do Synapse."
Else
  rc = RunCmd("git -C " & Quote(synapseDir) & " pull -f")
  If rc <> 0 Then Log "Aviso: git pull falhou; continuando."
End If

CleanComponentBuildArtifacts "Synapse", gLazarusComponents, synapseDir, Array("lib", "source\lib")

candidates = Array( _
  PathJoin(synapseDir, "laz_synapse.lpk"), _
  PathJoin(synapseDir, "source\lib\laz_synapse.lpk"), _
  PathJoin(synapseDir, "packages\lazarus\laz_synapse.lpk") _
)
synapseLpk = ""
For i = 0 To UBound(candidates)
  If FileExists(candidates(i)) Then
    synapseLpk = candidates(i)
    Exit For
  End If
Next

If synapseLpk = "" Then
  Fail "laz_synapse.lpk no encontrado em caminhos conhecidos dentro de: " & synapseDir
End If

Log "=============================================="
Log "Synapse no Lazarus (runtime)"
Log "Lazarus : " & gLazarusDir
Log "Pacote  : " & synapseLpk
Log "=============================================="

rc = RunLazBuild(Quote(synapseLpk))
If rc <> 0 Then Fail "Erro ao compilar Synapse."
Log "Concluido. Pacote runtime Synapse compilado com sucesso."

' lpkinstall-ideajustes.vbs
' Aplica o perfil "ide-ajustes-editor" (ajustes pessoais da IDE) no PCP do Lazarus.
' Fonte do perfil: pasta ide-ajustes-editor\files (capturada apos personalizacao).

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
InitLog "lpkinstall-ideajustes.vbs"

Const PROFILE_DIR_NAME = "ide-ajustes-editor"

Function ProfileRoot()
  ProfileRoot = PathJoin(gScriptDir, PROFILE_DIR_NAME)
End Function

Function ProfileFilesDir()
  ProfileFilesDir = PathJoin(ProfileRoot(), "files")
End Function

Function ExpandProfileText(text)
  Dim t, pcp, laz, tmp
  t = text
  pcp = TrimSlash(gPcpDir)
  laz = TrimSlash(gLazarusDir)
  tmp = TrimSlash(gShell.ExpandEnvironmentStrings("%TEMP%"))
  t = Replace(t, "__PCP_DIR__", pcp)
  t = Replace(t, "__LAZARUS_DIR__", laz)
  t = Replace(t, "__TEMP_DIR__", tmp)
  ExpandProfileText = t
End Function

Sub WriteExpandedProfileFile(srcName, destPath)
  Dim src, text, out
  src = PathJoin(ProfileFilesDir(), srcName)
  If Not FileExists(src) Then Fail "Arquivo do perfil ausente: " & src
  text = gFSO.OpenTextFile(src, 1).ReadAll
  text = ExpandProfileText(text)
  Set out = gFSO.OpenTextFile(destPath, 2, True)
  out.Write text
  out.Close
  Log "Aplicado: " & destPath
End Sub

Function LoadMsxml(path)
  Dim doc
  Set doc = CreateObject("MSXML2.DOMDocument.6.0")
  doc.async = False
  doc.preserveWhiteSpace = True
  If Not doc.Load(path) Then
    Fail "Falha ao ler XML: " & path & vbCrLf & doc.parseError.reason
  End If
  Set LoadMsxml = doc
End Function

Function LoadMsxmlFromText(text)
  Dim doc
  Set doc = CreateObject("MSXML2.DOMDocument.6.0")
  doc.async = False
  doc.preserveWhiteSpace = True
  If Not doc.loadXML(text) Then
    Fail "Falha ao interpretar XML do perfil: " & doc.parseError.reason
  End If
  Set LoadMsxmlFromText = doc
End Function

' Substitui (ou cria) um filho de mesmo nome sob parentLive, a partir de parentProf.
Sub MergeNamedChild(parentLive, parentProf, childName)
  Dim oldNode, newNode, imported
  If parentLive Is Nothing Or parentProf Is Nothing Then Exit Sub
  Set newNode = parentProf.selectSingleNode(childName)
  If newNode Is Nothing Then Exit Sub
  Set imported = newNode.cloneNode(True)
  Set oldNode = parentLive.selectSingleNode(childName)
  If Not oldNode Is Nothing Then
    parentLive.replaceChild imported, oldNode
  Else
    parentLive.appendChild imported
  End If
End Sub

Sub MergeEnvironmentOptions()
  Dim livePath, src, text, liveDoc, profDoc, liveRoot, profRoot
  Dim liveEnv, profEnv, liveCfg, profCfg
  livePath = PathJoin(gPcpDir, "environmentoptions.xml")
  src = PathJoin(ProfileFilesDir(), "environmentoptions.xml")
  If Not FileExists(src) Then
    Log "Aviso: environmentoptions.xml ausente no perfil; pulando merge."
    Exit Sub
  End If

  text = ExpandProfileText(gFSO.OpenTextFile(src, 1).ReadAll)
  Set profDoc = LoadMsxmlFromText(text)
  Set profCfg = profDoc.documentElement
  Set profEnv = profCfg.selectSingleNode("EnvironmentOptions")

  If FileExists(livePath) Then
    Set liveDoc = LoadMsxml(livePath)
  Else
    ' Sem arquivo ao vivo: grava o do perfil inteiro.
    WriteExpandedProfileFile "environmentoptions.xml", livePath
    Exit Sub
  End If

  Set liveCfg = liveDoc.documentElement
  Set liveEnv = liveCfg.selectSingleNode("EnvironmentOptions")
  If liveEnv Is Nothing Then
    Fail "environmentoptions.xml ao vivo sem no EnvironmentOptions."
  End If

  ' Ajustes pessoais sob EnvironmentOptions (nao sobrescreve paths da IDE).
  MergeNamedChild liveEnv, profEnv, "FormEditor"
  MergeNamedChild liveEnv, profEnv, "Language"
  MergeNamedChild liveEnv, profEnv, "BackupOtherFiles"
  MergeNamedChild liveEnv, profEnv, "CompilerMessagesFilename"
  MergeNamedChild liveEnv, profEnv, "OptionDialog"

  ' Desktop / docking layout
  MergeNamedChild liveCfg, profCfg, "Desktops"
  MergeNamedChild liveCfg, profCfg, "AnchorDocking"

  liveDoc.Save livePath
  Log "Aplicado (merge): " & livePath
End Sub

' ---------- fluxo ----------
If Not FolderExists(ProfileFilesDir()) Then
  Fail "Perfil nao encontrado:" & vbCrLf & "  " & ProfileFilesDir()
End If

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp True

Log ""
Log "---------- AJUSTES DO CURADOR NA IDE ----------"
Log "Este perfil reaplica preferencias pessoais capturadas da IDE:"
Log "  - Editor (fonte, margem, atalhos, folding, highlight)"
Log "  - Code Tools / Help / IconFinder"
Log "  - FormEditor, idioma, backup, OptionDialog"
Log "  - Desktops / AnchorDocking"
Log ""
Log "Perfil : " & ProfileRoot()
Log "PCP    : " & gPcpDir
Log "Lazarus: " & gLazarusDir
Log ""
Log "AVISO: feche o Lazarus antes. O merge preserva caminhos da IDE;"
Log "Desktops/AnchorDocking serao substituidos pelos do perfil."
Log ""

If Not AskYesNo("Aplicar os ajustes do curador na IDE neste PCP", True) Then
  Log "Cancelado."
  ExitScript 0
End If

If Not FolderExists(gPcpDir) Then
  Log "Criando PCP: " & gPcpDir
  gFSO.CreateFolder gPcpDir
End If

WriteExpandedProfileFile "editoroptions.xml", PathJoin(gPcpDir, "editoroptions.xml")
WriteExpandedProfileFile "codetoolsoptions.xml", PathJoin(gPcpDir, "codetoolsoptions.xml")
WriteExpandedProfileFile "helpoptions.xml", PathJoin(gPcpDir, "helpoptions.xml")
WriteExpandedProfileFile "iconfindercfg.xml", PathJoin(gPcpDir, "iconfindercfg.xml")
MergeEnvironmentOptions

Log ""
Log "SUCESSO: ajustes aplicados."
Log "Abra o Lazarus para conferir fonte, desktops e demais preferencias."
FinishOk

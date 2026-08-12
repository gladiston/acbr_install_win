' lpkinstall-redockask.vbs - Faz o Lazarus perguntar de novo sobre docking no proximo start
' Zera DoneAskUserEnableAnchorDock e DoneAskUserEnableDockedDesigner no PCP.
' Se os pacotes de docking nao estiverem na IDE, executa lpkinstall-docking.vbs antes.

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
InitLog "lpkinstall-redockask.vbs"

Function SetConfigXmlBool(xmlPath, tagName, boolText)
  Dim content, re, newTag, pos, f, parentDir
  parentDir = gFSO.GetParentFolderName(xmlPath)
  If parentDir <> "" And Not FolderExists(parentDir) Then
    gFSO.CreateFolder parentDir
  End If

  If FileExists(xmlPath) Then
    content = gFSO.OpenTextFile(xmlPath, 1).ReadAll
  Else
    content = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & _
              "<CONFIG>" & vbCrLf & _
              "</CONFIG>" & vbCrLf
  End If

  Set re = CreateObject("VBScript.RegExp")
  re.IgnoreCase = True
  re.Global = False
  re.Pattern = "<" & tagName & "\s+Value=""[^""]*""\s*/\s*>"
  newTag = "<" & tagName & " Value=""" & boolText & """/>"
  If re.Test(content) Then
    content = re.Replace(content, newTag)
  Else
    pos = InStr(1, content, "</CONFIG>", 1)
    If pos = 0 Then
      SetConfigXmlBool = False
      Exit Function
    End If
    content = Left(content, pos - 1) & "  " & newTag & vbCrLf & Mid(content, pos)
  End If

  Set f = gFSO.OpenTextFile(xmlPath, 2, True)
  f.Write content
  f.Close
  SetConfigXmlBool = True
End Function

Sub RunDockingInstaller()
  Dim path, cmd, rc
  path = PathJoin(gScriptDir, "lpkinstall-docking.vbs")
  If Not FileExists(path) Then Fail "Script nao encontrado: " & path

  ' Garante o mesmo PCP na instalacao encadeada.
  gShell.Environment("PROCESS")("ACBR_PCP") = gPcpDir
  If gPcpArg <> "" Then
    gShell.Environment("PROCESS")("ACBR_USE_PCP") = "1"
  Else
    gShell.Environment("PROCESS")("ACBR_USE_PCP") = "0"
  End If

  cmd = "cscript.exe //nologo " & Quote(path)
  If gLazarusDir <> "" Then cmd = cmd & " " & Quote(gLazarusDir)
  Log ""
  Log "Executando instalacao de docking..."
  Log "Comando: " & cmd
  rc = gShell.Run(cmd, 1, True)
  If rc <> 0 Then
    Fail "Instalacao de docking falhou (codigo " & rc & ")."
  End If
End Sub

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp True

Log ""
Log "---------- REPERGUNTAR DOCKING ---------"
Log "No primeiro start, o Lazarus pergunta se deseja IDE com docking"
Log "(janela unica) ou multi-janela. Essa escolha fica gravada no PCP:"
Log "  " & gPcpDir
Log ""
Log "Este script zera as flags DoneAskUser* para o Lazarus perguntar"
Log "de novo na proxima abertura (AnchorDocking + DockedFormEditor)."
Log "Requer os pacotes AnchorDockingDsgn e DockedFormEditor na IDE."
Log ""

If DockingAskPackagesInstalled() Then
  Log "Pacotes de docking ja encontrados no PCP."
  If Not AskYesNo("Prosseguir e resetar a pergunta de docking", True) Then
    Log "Cancelado."
    ExitScript 0
  End If
Else
  Log "Pacotes de docking NAO encontrados em staticpackages.inc / packagefiles.xml."
  Log "E necessario instalar o docking antes de repergunta."
  If Not AskYesNo("Instalar docking agora e depois resetar a pergunta", True) Then
    Log "Cancelado."
    ExitScript 0
  End If
  RunDockingInstaller
  If Not DockingAskPackagesInstalled() Then
    Fail "Apos a instalacao, AnchorDockingDsgn e/ou DockedFormEditor ainda nao aparecem no PCP." & vbCrLf & _
         "Na opcao de docking, confirme as duas opcoes (IDE e formulario) e tente novamente."
  End If
  Log "Pacotes de docking confirmados no PCP. Prosseguindo com o reset das flags..."
End If

If Not FolderExists(gPcpDir) Then
  Log "Criando pasta do PCP: " & gPcpDir
  gFSO.CreateFolder gPcpDir
End If

Dim fAnchor, fForm
fAnchor = PathJoin(gPcpDir, "anchordockingoptions.xml")
fForm = PathJoin(gPcpDir, "dockedformeditoroptions.xml")

If Not SetConfigXmlBool(fAnchor, "DoneAskUserEnableAnchorDock", "False") Then
  Fail "Nao foi possivel atualizar: " & fAnchor
End If
Log "OK: " & fAnchor & " -> DoneAskUserEnableAnchorDock=False"

If Not SetConfigXmlBool(fForm, "DoneAskUserEnableDockedDesigner", "False") Then
  Fail "Nao foi possivel atualizar: " & fForm
End If
Log "OK: " & fForm & " -> DoneAskUserEnableDockedDesigner=False"

Log ""
Log "Pronto. Feche o Lazarus (se estiver aberto) e abra de novo."
Log "O dialogo inicial deve perguntar novamente sobre docking."
Log ""

If AskYesNo("Deseja abrir o Lazarus agora", True) Then
  Dim cmd
  cmd = Quote(gLazBin)
  If gPcpArg <> "" Then cmd = cmd & " " & gPcpArg
  Log "Iniciando: " & cmd
  gShell.Run cmd, 1, False
End If

FinishOk

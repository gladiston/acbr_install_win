' download-lazideexportsettings.vbs
' Baixa (e opcionalmente compila) o utilitario lazIdeExportSettings
' Fonte: https://github.com/DomingoGP/lazIdeExportSettings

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
InitLog "download-lazideexportsettings.vbs"

Const REPO_URL = "https://github.com/DomingoGP/lazIdeExportSettings.git"
Const REPO_NAME = "lazIdeExportSettings"
Const LPI_NAME = "lazexportsettings.lpi"
Const EXE_NAME = "lazexportsettings.exe"

Function DocumentsDir()
  Dim d
  d = gShell.SpecialFolders("MyDocuments")
  If d = "" Then d = PathJoin(gShell.ExpandEnvironmentStrings("%USERPROFILE%"), "Documents")
  DocumentsDir = d
End Function

Function DesktopDir()
  Dim d
  d = gShell.SpecialFolders("Desktop")
  If d = "" Then d = PathJoin(gShell.ExpandEnvironmentStrings("%USERPROFILE%"), "Desktop")
  DesktopDir = d
End Function

Sub CreateDesktopShortcut(exePath, workDir)
  Dim sc, linkPath
  linkPath = PathJoin(DesktopDir(), "lazIdeExportSettings.lnk")
  Set sc = gShell.CreateShortcut(linkPath)
  sc.TargetPath = exePath
  sc.WorkingDirectory = workDir
  sc.Description = "Exportar/importar configuracoes do Lazarus IDE"
  sc.IconLocation = exePath & ",0"
  sc.Save
  Log "Atalho criado: " & linkPath
End Sub

Function FindBuiltExe(projectDir)
  Dim candidates, i, p
  candidates = Array( _
    PathJoin(projectDir, EXE_NAME), _
    PathJoin(projectDir, "lazexportsettings.exe"), _
    PathJoin(projectDir, "bin\" & EXE_NAME) _
  )
  For i = 0 To UBound(candidates)
    p = candidates(i)
    If FileExists(p) Then
      FindBuiltExe = p
      Exit Function
    End If
  Next
  FindBuiltExe = ""
End Function

Dim docsDir, destDir, installAfter, rc, lpiPath, exePath, tsBefore

docsDir = DocumentsDir()
destDir = PathJoin(docsDir, REPO_NAME)

Log ""
Log "---------- lazIdeExportSettings ----------"
Log "Utilitario standalone para exportar e importar algumas"
Log "configuracoes do Lazarus IDE (https://www.lazarus-ide.org/)."
Log ""
Log "Exporta / importa, entre outros:"
Log "  - Opcoes do editor (templates, esquemas de cores)"
Log "  - Macros do editor"
Log "  - Editor de formularios"
Log "  - Object Inspector"
Log "  - Code Tools (incl. arquivo de amostra de indentacao)"
Log "  - Debugger"
Log "  - Jedi Code Format"
Log "  - Conversor Delphi"
Log "  - Desktop(s)"
Log ""
Log "NAO exporta/importa pacotes instalados."
Log "Feche o Lazarus antes de exportar/importar."
Log "AVISO: importar pode quebrar a instalacao (config incompativel"
Log "entre versoes). Faca backup da pasta de configuracao (--pcp) antes."
Log ""
Log "Projeto: https://github.com/DomingoGP/lazIdeExportSettings"
Log "O codigo sera baixado em: " & destDir
Log ""

installAfter = AskYesNo("Deseja instalar (compilar) apos o download", False)

Log ""
Log "Resumo:"
Log "  Destino : " & destDir
If installAfter Then
  Log "  Apos download: compilar e criar atalho na Area de Trabalho"
Else
  Log "  Apos download: apenas clonar (sem instalar)"
End If
Log ""

If Not AskYesNo("Prosseguir com o download", True) Then
  Log "Cancelado."
  ExitScript 0
End If

EnsureGit

If FolderExists(destDir) And Not FolderExists(PathJoin(destDir, ".git")) Then
  Fail "Ja existe a pasta, mas nao e um repositorio git:" & vbCrLf & "  " & destDir
End If

If Not FolderExists(PathJoin(destDir, ".git")) Then
  If Not FolderExists(docsDir) Then Fail "Pasta de Documentos nao encontrada: " & docsDir
  Log "Clonando repositorio..."
  rc = RunCmd("git clone " & Quote(REPO_URL) & " " & Quote(destDir))
  If rc <> 0 Then Fail "Falha no git clone de lazIdeExportSettings."
Else
  Log "Repositorio ja existe. Atualizando (git pull)..."
  rc = RunCmd("git -C " & Quote(destDir) & " pull -f")
  If rc <> 0 Then
    Log "Aviso: git pull falhou; tentando fetch..."
    RunCmd "git -C " & Quote(destDir) & " fetch --all --prune"
  End If
End If

lpiPath = PathJoin(destDir, LPI_NAME)
If Not FileExists(lpiPath) Then
  Fail "Clone incompleto: nao encontrei " & lpiPath
End If
Log "Download concluido: " & destDir

If Not installAfter Then
  Log "Instalacao/compilacao nao solicitada."
  Log "Para compilar depois: lazbuild " & Quote(lpiPath)
  FinishOk
End If

Log ""
Log "---------- COMPILACAO ----------"
ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
EnsureFpc
AskWidgetset True

exePath = FindBuiltExe(destDir)
If exePath <> "" Then
  tsBefore = FileTimestamp(exePath)
Else
  tsBefore = 0
End If

Log "Compilando: " & lpiPath
rc = RunLazBuild(Quote(lpiPath))
If rc <> 0 Then Fail "Falha ao compilar lazIdeExportSettings (codigo " & rc & ")."

exePath = FindBuiltExe(destDir)
If exePath = "" Then
  Fail "Compilacao terminou, mas o executavel nao foi encontrado." & vbCrLf & _
       "Esperado: " & PathJoin(destDir, EXE_NAME)
End If
If FileTimestamp(exePath) <= tsBefore And tsBefore > 0 Then
  Log "Aviso: a data/hora do executavel nao mudou; usando o binario existente."
End If
Log "Executavel: " & exePath

CreateDesktopShortcut exePath, destDir
Log "SUCESSO: lazIdeExportSettings baixado, compilado e atalho criado."
FinishOk

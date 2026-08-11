' lpkinstall-common.vbs - Funes compartilhadas pelos instaladores Lazarus (Windows)
' Uso: Include "lpkinstall-common.vbs" no incio de cada script (via ExecuteGlobal)

Option Explicit

Dim gFSO, gShell, gScriptDir
Dim gLazarusDir, gLazBuild, gLazBin, gLazarusComponents
Dim gPcpArg, gPcpDir, gWidgetsetArg
Dim gLogFile

Sub InitCommon()
  Set gFSO = CreateObject("Scripting.FileSystemObject")
  Set gShell = CreateObject("WScript.Shell")
  gScriptDir = gFSO.GetParentFolderName(WScript.ScriptFullName)
  gLazarusDir = ""
  gLazBuild = ""
  gLazBin = ""
  gLazarusComponents = ""
  gPcpArg = ""
  gPcpDir = ""
  gWidgetsetArg = ""
  gLogFile = ""
End Sub

Sub Log(msg)
  WScript.Echo msg
  If gLogFile <> "" Then
    Dim f
    Set f = gFSO.OpenTextFile(gLogFile, 8, True)
    f.WriteLine msg
    f.Close
  End If
End Sub

Sub InitLog(baseName)
  gLogFile = gFSO.BuildPath(gScriptDir, baseName & ".log")
  Dim f
  Set f = gFSO.OpenTextFile(gLogFile, 2, True)
  f.WriteLine "log criado em " & Now
  f.Close
End Sub

Sub Fail(msg)
  Log "Erro: " & msg
  WScript.Quit 1
End Sub

Function TrimSlash(path)
  Dim p
  p = Trim(path)
  Do While Len(p) > 3 And (Right(p, 1) = "\" Or Right(p, 1) = "/")
    p = Left(p, Len(p) - 1)
  Loop
  TrimSlash = p
End Function

Function PathJoin(a, b)
  PathJoin = gFSO.BuildPath(a, b)
End Function

Function FileExists(path)
  FileExists = gFSO.FileExists(path)
End Function

Function FolderExists(path)
  FolderExists = gFSO.FolderExists(path)
End Function

Function Ask(promptText, defaultValue)
  Dim line
  WScript.StdOut.Write promptText
  line = WScript.StdIn.ReadLine
  If Trim(line) = "" Then
    Ask = defaultValue
  Else
    Ask = Trim(line)
  End If
End Function

Function AskYesNo(promptText, defaultYes)
  Dim line, defHint
  If defaultYes Then
    defHint = "S/n"
  Else
    defHint = "s/N"
  End If
  WScript.StdOut.Write promptText & " (" & defHint & "): "
  line = Trim(WScript.StdIn.ReadLine)
  If line = "" Then
    AskYesNo = defaultYes
    Exit Function
  End If
  AskYesNo = (LCase(Left(line, 1)) = "s")
End Function

Function IsLazarusDir(path)
  Dim p
  p = TrimSlash(path)
  If p = "" Then
    IsLazarusDir = False
    Exit Function
  End If
  IsLazarusDir = FileExists(PathJoin(p, "lazbuild.exe")) Or FileExists(PathJoin(p, "lazbuild"))
End Function

Function FindLazBuildInDir(path)
  Dim p
  p = TrimSlash(path)
  If FileExists(PathJoin(p, "lazbuild.exe")) Then
    FindLazBuildInDir = PathJoin(p, "lazbuild.exe")
  ElseIf FileExists(PathJoin(p, "lazbuild")) Then
    FindLazBuildInDir = PathJoin(p, "lazbuild")
  Else
    FindLazBuildInDir = ""
  End If
End Function

Function FindLazarusExeInDir(path)
  Dim p
  p = TrimSlash(path)
  If FileExists(PathJoin(p, "lazarus.exe")) Then
    FindLazarusExeInDir = PathJoin(p, "lazarus.exe")
  ElseIf FileExists(PathJoin(p, "lazarus")) Then
    FindLazarusExeInDir = PathJoin(p, "lazarus")
  Else
    FindLazarusExeInDir = ""
  End If
End Function

Function CandidateLazarusPaths()
  Dim list(), n, home, prog
  home = gShell.ExpandEnvironmentStrings("%USERPROFILE%")
  prog = gShell.ExpandEnvironmentStrings("%ProgramFiles%")
  n = 0
  ReDim list(11)
  list(n) = "C:\lazarus" : n = n + 1
  list(n) = "C:\Lazarus" : n = n + 1
  list(n) = PathJoin(home, "lazarus") : n = n + 1
  list(n) = "C:\fpcupdeluxe\lazarus" : n = n + 1
  list(n) = PathJoin(home, "fpcupdeluxe\lazarus") : n = n + 1
  list(n) = PathJoin(prog, "Lazarus") : n = n + 1
  list(n) = "D:\lazarus" : n = n + 1
  list(n) = "E:\lazarus" : n = n + 1
  ReDim Preserve list(n - 1)
  CandidateLazarusPaths = list
End Function

' Detecta pasta do Lazarus. optionalArg = WScript.Arguments(0) se existir.
Sub ResolveLazarus(optionalArg)
  Dim candidates, i, found

  found = ""

  If Trim(optionalArg) <> "" Then
    If IsLazarusDir(optionalArg) Then
      found = TrimSlash(optionalArg)
    End If
  End If

  If found = "" Then
    candidates = CandidateLazarusPaths()
    For i = 0 To UBound(candidates)
      If IsLazarusDir(candidates(i)) Then
        found = TrimSlash(candidates(i))
        Exit For
      End If
    Next
  End If

  Do While found = "" Or Not IsLazarusDir(found)
    Log "A pasta do Lazarus no foi detectada automaticamente ou  invlida."
    Log "Locais tentados: C:\lazarus, %USERPROFILE%\lazarus, fpcupdeluxe, Program Files, etc."
    found = Ask("Informe onde o Lazarus est instalado (pasta que contm lazbuild.exe): ", "")
    found = TrimSlash(found)
    If found = "" Then Fail "Pasta do Lazarus no informada."
    If Not IsLazarusDir(found) Then
      Log "lazbuild.exe no encontrado em: " & found
      found = ""
    End If
  Loop

  gLazarusDir = found
  gLazBuild = FindLazBuildInDir(gLazarusDir)
  gLazBin = FindLazarusExeInDir(gLazarusDir)
  gLazarusComponents = PathJoin(gLazarusDir, "components")

  If Not FolderExists(gLazarusComponents) Then
    Fail "Diretrio de componentes do Lazarus no encontrado:" & vbCrLf & "  " & gLazarusComponents
  End If

  Log "Lazarus detectado em: " & gLazarusDir
  Log "lazbuild: " & gLazBuild
  Log "Componentes: " & gLazarusComponents
End Sub

Function DefaultPcpCandidates()
  Dim list(), n, home, localApp
  home = gShell.ExpandEnvironmentStrings("%USERPROFILE%")
  localApp = gShell.ExpandEnvironmentStrings("%LOCALAPPDATA%")
  n = 0
  ReDim list(5)
  If FolderExists(PathJoin(home, "fpcupdeluxe\config_lazarus")) Then
    list(n) = PathJoin(home, "fpcupdeluxe\config_lazarus") : n = n + 1
  End If
  If FolderExists("C:\fpcupdeluxe\config_lazarus") Then
    list(n) = "C:\fpcupdeluxe\config_lazarus" : n = n + 1
  End If
  If FolderExists(PathJoin(localApp, "lazarus")) Then
    list(n) = PathJoin(localApp, "lazarus") : n = n + 1
  End If
  If n = 0 Then
    ReDim list(0)
    list(0) = PathJoin(localApp, "lazarus")
  Else
    ReDim Preserve list(n - 1)
  End If
  DefaultPcpCandidates = list
End Function

Sub SetupPcp(optionalAsk)
  Dim candidates, suggested, resp, usePcp
  candidates = DefaultPcpCandidates()
  suggested = candidates(0)

  ' fpcupdeluxe perto do Lazarus
  If InStr(1, LCase(gLazarusDir), "fpcupdeluxe", 1) > 0 Then
    Dim parentCfg
    parentCfg = PathJoin(gFSO.GetParentFolderName(gLazarusDir), "config_lazarus")
    If FolderExists(parentCfg) Then suggested = parentCfg
  End If

  If optionalAsk Then
    Log "-------  DIRETRIO DE CONFIGURAO (--pcp)  -------"
    Log "Sugesto: " & suggested
    usePcp = AskYesNo("Voc usa --pcp para carregar o Lazarus", True)
    If usePcp Then
      resp = Ask("Informe o caminho do PCP (ENTER = sugesto): ", suggested)
      If Trim(resp) = "" Then resp = suggested
      gPcpDir = TrimSlash(resp)
      gPcpArg = "--pcp=" & Quote(gPcpDir)
      Log "Usando --pcp=" & gPcpDir
    Else
      gPcpDir = PathJoin(gShell.ExpandEnvironmentStrings("%LOCALAPPDATA%"), "lazarus")
      gPcpArg = ""
      Log "Usando PCP padro do Windows: " & gPcpDir
    End If
  Else
    ' Sem perguntar: se houver config fpcupdeluxe, usa; seno deixa vazio (padro do Lazarus)
    If FolderExists(suggested) And InStr(1, LCase(suggested), "fpcupdeluxe", 1) > 0 Then
      gPcpDir = suggested
      gPcpArg = "--pcp=" & Quote(gPcpDir)
    Else
      gPcpDir = PathJoin(gShell.ExpandEnvironmentStrings("%LOCALAPPDATA%"), "lazarus")
      gPcpArg = ""
    End If
  End If
End Sub

Function Quote(s)
  Quote = """" & s & """"
End Function

Function DetectWidgetset()
  Dim idemake, content, ws, rePos
  ws = "win32"
  If gPcpDir = "" Then
    DetectWidgetset = ws
    Exit Function
  End If
  idemake = PathJoin(gPcpDir, "idemake.cfg")
  If Not FileExists(idemake) Then
    DetectWidgetset = ws
    Exit Function
  End If
  content = gFSO.OpenTextFile(idemake, 1).ReadAll
  If InStr(1, content, "-dLCLwin32", 1) > 0 Then ws = "win32"
  If InStr(1, content, "-dLCLqt6", 1) > 0 Then ws = "qt6"
  If InStr(1, content, "-dLCLqt5", 1) > 0 Then ws = "qt5"
  If InStr(1, content, "-dLCLgtk2", 1) > 0 Then ws = "gtk2"
  DetectWidgetset = ws
End Function

Sub AskWidgetset(allowEmptyDefault)
  Dim detected, resp
  detected = DetectWidgetset()
  Log "----------  COMPONENTES VISUAIS  ---------"
  Log "Widgetset detectado/sugerido: " & detected
  resp = Ask("Qual widgetset usar (ENTER = " & detected & "; no Windows normalmente win32): ", detected)
  If LCase(resp) = "s" Then
    Log "Resposta ignorada"
    resp = detected
  End If
  If LCase(resp) = "gtk" Then resp = "gtk2"
  If Trim(resp) = "" Then resp = detected
  If Trim(resp) <> "" Then
    gWidgetsetArg = "--widgetset=" & resp
    Log "Widgetset: " & resp
  Else
    gWidgetsetArg = ""
  End If
End Sub

Function IsLazarusRunning()
  Dim wmi, procs, p, name
  On Error Resume Next
  Set wmi = GetObject("winmgmts:\\.\root\cimv2")
  If Err.Number <> 0 Then
    Err.Clear
    IsLazarusRunning = False
    On Error GoTo 0
    Exit Function
  End If
  Set procs = wmi.ExecQuery("SELECT Name FROM Win32_Process")
  For Each p In procs
    name = LCase(p.Name)
    If name = "lazarus.exe" Or name = "startlazarus.exe" Then
      IsLazarusRunning = True
      On Error GoTo 0
      Exit Function
    End If
  Next
  On Error GoTo 0
  IsLazarusRunning = False
End Function

Sub CheckLazarusClosed()
  If IsLazarusRunning() Then
    Fail "A IDE Lazarus parece estar aberta." & vbCrLf & _
         "Feche o Lazarus antes de instalar pacotes ou recompilar a IDE e execute novamente."
  End If
End Sub

Function CommandExists(cmdName)
  Dim rc
  rc = gShell.Run("cmd /c where " & cmdName & " >nul 2>nul", 0, True)
  CommandExists = (rc = 0)
End Function

Sub EnsureGit()
  If Not CommandExists("git.exe") And Not CommandExists("git") Then
    Fail "No encontrei o executvel 'git' no PATH." & vbCrLf & _
         "Instale o Git for Windows e execute novamente."
  End If
End Sub

Sub EnsureSvn()
  If Not CommandExists("svn.exe") And Not CommandExists("svn") Then
    Fail "No encontrei o executvel 'svn' no PATH." & vbCrLf & _
         "Instale o Subversion (TortoiseSVN com CLI, SlikSVN, etc.) e execute novamente."
  End If
End Sub

Sub EnsureFpc()
  Dim home, tryDir, f, folder, subf
  If CommandExists("fpc.exe") Or CommandExists("fpc") Then Exit Sub

  home = gShell.ExpandEnvironmentStrings("%USERPROFILE%")
  tryDir = PathJoin(home, "fpcupdeluxe\fpc\bin")
  If Not FolderExists(tryDir) Then tryDir = "C:\fpcupdeluxe\fpc\bin"
  If FolderExists(tryDir) Then
    ' procura fpc.exe em subpastas (ex.: x86_64-win64)
    Set folder = gFSO.GetFolder(tryDir)
    For Each subf In folder.SubFolders
      f = PathJoin(subf.Path, "fpc.exe")
      If FileExists(f) Then
        gShell.Environment("PROCESS")("PATH") = subf.Path & ";" & gShell.Environment("PROCESS")("PATH")
        Log "Info: fpc adicionado ao PATH da sesso: " & subf.Path
        Exit Sub
      End If
    Next
  End If

  ' Tenta ao lado do Lazarus (instalao clssica)
  f = PathJoin(gFSO.GetParentFolderName(gLazarusDir), "fpc\bin\x86_64-win64\fpc.exe")
  If FileExists(f) Then
    gShell.Environment("PROCESS")("PATH") = gFSO.GetParentFolderName(f) & ";" & gShell.Environment("PROCESS")("PATH")
    Log "Info: fpc adicionado ao PATH da sesso: " & gFSO.GetParentFolderName(f)
    Exit Sub
  End If

  Fail "No encontrei o executvel 'fpc' no PATH."
End Sub

' Executa comando e retorna cdigo de sada. Mostra sada ao vivo via cmd.
Function RunCmd(cmdline)
  Dim rc
  Log "Comando: " & cmdline
  rc = gShell.Run("cmd /c " & cmdline, 1, True)
  RunCmd = rc
End Function

Function RunCmdHidden(cmdline)
  RunCmdHidden = gShell.Run("cmd /c " & cmdline, 0, True)
End Function

Function LazBuildCmd(extraArgs)
  Dim cmd
  cmd = Quote(gLazBuild)
  If gPcpArg <> "" Then cmd = cmd & " " & gPcpArg
  If gWidgetsetArg <> "" Then cmd = cmd & " " & gWidgetsetArg
  If Trim(extraArgs) <> "" Then cmd = cmd & " " & extraArgs
  LazBuildCmd = cmd
End Function

Function RunLazBuild(extraArgs)
  RunLazBuild = RunCmd(LazBuildCmd(extraArgs))
End Function

Function FileTimestamp(path)
  If Not FileExists(path) Then
    FileTimestamp = 0
    Exit Function
  End If
  FileTimestamp = CDbl(gFSO.GetFile(path).DateLastModified)
End Function

Sub AssertIdeRebuilt(tsStart)
  Dim tsEnd
  If gLazBin = "" Or Not FileExists(gLazBin) Then
    Fail "Binrio do Lazarus no encontrado aps a recompilao: " & gLazBin
  End If
  tsEnd = FileTimestamp(gLazBin)
  If tsStart = tsEnd Then
    Fail "A data/hora do arquivo 'lazarus.exe' no mudou. A recompilao pode ter falhado."
  End If
  Log "Recompilao da IDE concluda com sucesso."
End Sub

Sub RebuildIde()
  Dim ts, rc
  ts = FileTimestamp(gLazBin)
  Log "Recompilando a IDE Lazarus..."
  rc = RunLazBuild("--build-ide= --build-mode=""Normal IDE""")
  If rc <> 0 Then Fail "Erro na recompilao da IDE (cdigo " & rc & ")."
  AssertIdeRebuilt ts
End Sub

Function IsAllowedBuildRelPath(rel)
  Dim r, ok
  r = Replace(Trim(rel), "/", "\")
  If r = "" Or r = "." Or r = ".." Then
    IsAllowedBuildRelPath = False
    Exit Function
  End If
  If Left(r, 1) = "\" Or InStr(r, "..") > 0 Then
    IsAllowedBuildRelPath = False
    Exit Function
  End If
  ok = False
  If LCase(r) = "lib" Or LCase(Left(r, 4)) = "lib\" Then ok = True
  If LCase(Left(r, 6)) = "binary" Then ok = True
  If LCase(Left(r, 19)) = "packages\lazarus\lib" Then ok = True
  If LCase(Left(r, 16)) = "stax-package\lib" Then ok = True
  If LCase(Left(r, 10)) = "source\lib" Then ok = True
  IsAllowedBuildRelPath = ok
End Function

Function IsSubPath(parentPath, childPath)
  Dim p, c
  p = LCase(TrimSlash(parentPath)) & "\"
  c = LCase(TrimSlash(childPath))
  If c = Left(p, Len(p) - 1) Then
    IsSubPath = True
  Else
    IsSubPath = (Left(c & "\", Len(p)) = p)
  End If
End Function

Sub SafeRemoveBuildDir(componentName, anchorDir, componentDir, relPath)
  Dim target, absAnchor, absComponent, absTarget
  relPath = Replace(Trim(relPath), "/", "\")
  If Trim(anchorDir) = "" Or Trim(componentDir) = "" Or Trim(relPath) = "" Then
    Log "Aviso: limpeza de build ignorada para " & componentName & " (parmetro em branco)."
    Exit Sub
  End If
  If Not IsAllowedBuildRelPath(relPath) Then
    Log "Erro: limpeza recusada para " & componentName & "  caminho relativo no permitido: " & relPath
    Exit Sub
  End If
  If Not FolderExists(anchorDir) Or Not FolderExists(componentDir) Then Exit Sub

  absAnchor = gFSO.GetAbsolutePathName(anchorDir)
  absComponent = gFSO.GetAbsolutePathName(componentDir)
  target = PathJoin(componentDir, relPath)
  If Not FolderExists(target) And Not FileExists(target) Then Exit Sub
  absTarget = gFSO.GetAbsolutePathName(target)

  If Not IsSubPath(absAnchor, absComponent) Then
    Log "Erro: limpeza recusada  componente fora de components."
    Exit Sub
  End If
  If Not IsSubPath(absComponent, absTarget) Then
    Log "Erro: limpeza recusada  alvo fora do componente."
    Exit Sub
  End If
  If LCase(absTarget) = LCase(absComponent) Or LCase(absTarget) = LCase(absAnchor) Then
    Log "Erro: limpeza recusada  no  permitido apagar a raiz do componente."
    Exit Sub
  End If

  Log "Limpando artefatos de compilao (" & componentName & "): " & absTarget
  On Error Resume Next
  gFSO.DeleteFolder absTarget, True
  If Err.Number <> 0 Then
    Err.Clear
    gFSO.DeleteFile absTarget, True
  End If
  On Error GoTo 0
End Sub

Sub CleanComponentBuildArtifacts(componentName, anchorDir, componentDir, relPaths)
  Dim i
  If IsArray(relPaths) Then
    For i = 0 To UBound(relPaths)
      SafeRemoveBuildDir componentName, anchorDir, componentDir, relPaths(i)
    Next
  Else
    SafeRemoveBuildDir componentName, anchorDir, componentDir, CStr(relPaths)
  End If
End Sub

Function GetArgOrEmpty(index)
  If WScript.Arguments.Count > index Then
    GetArgOrEmpty = WScript.Arguments(index)
  Else
    GetArgOrEmpty = ""
  End If
End Function

Sub RequireCscript()
  Dim exe, sh, args, i, cmd
  exe = LCase(WScript.FullName)
  If InStr(exe, "wscript.exe") > 0 Then
    Set sh = CreateObject("WScript.Shell")
    args = ""
    For i = 0 To WScript.Arguments.Count - 1
      args = args & " " & Quote(WScript.Arguments(i))
    Next
    cmd = "cscript.exe //nologo " & Quote(WScript.ScriptFullName) & args
    sh.Run cmd, 1, False
    WScript.Quit 0
  End If
End Sub

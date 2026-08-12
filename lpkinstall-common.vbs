' lpkinstall-common.vbs - Funcoes compartilhadas pelos instaladores Lazarus (Windows)
' Uso: Include via ExecuteGlobal em cada script

Option Explicit

Dim gFSO, gShell, gScriptDir
Dim gLazarusDir, gLazBuild, gLazBin, gLazarusComponents
Dim gPcpArg, gPcpDir, gWidgetsetArg
Dim gLogFile, gAutoMode, gSvnExe, gGitExe, gSvnInstalledByUs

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
  gAutoMode = False
  gSvnExe = "svn"
  gGitExe = "git"
  gSvnInstalledByUs = False
  DetectAutoMode
End Sub

Sub DetectAutoMode()
  Dim i, a
  gAutoMode = False
  For i = 0 To WScript.Arguments.Count - 1
    a = LCase(Trim(WScript.Arguments(i)))
    If a = "/auto" Or a = "--auto" Or a = "-auto" Then
      gAutoMode = True
      Exit Sub
    End If
  Next
  If LCase(gShell.ExpandEnvironmentStrings("%ACBR_AUTO%")) = "1" Then gAutoMode = True
End Sub

Function GetLazarusArg()
  Dim i, a
  For i = 0 To WScript.Arguments.Count - 1
    a = Trim(WScript.Arguments(i))
    If a <> "" And Left(a, 1) <> "/" And Left(a, 1) <> "-" Then
      GetLazarusArg = a
      Exit Function
    End If
  Next
  GetLazarusArg = ""
End Function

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
  Dim f
  gLogFile = gFSO.BuildPath(gScriptDir, baseName & ".log")
  Set f = gFSO.OpenTextFile(gLogFile, 2, True)
  f.WriteLine "log criado em " & Now
  f.Close
End Sub

Sub ExitScript(code)
  Log ""
  If code = 0 Then
    Log "Fechando em 5 segundos..."
    WScript.Sleep 5000
  Else
    ' Em erro, nao fecha sozinho: o usuario precisa ler a mensagem.
    If gAutoMode Then
      Log "Erro (modo /auto). Fechando em 15 segundos..."
      WScript.Sleep 15000
    Else
      Log "Ocorreu um erro. Pressione ENTER para fechar esta janela..."
      On Error Resume Next
      WScript.StdIn.ReadLine
      On Error GoTo 0
    End If
  End If
  WScript.Quit code
End Sub

Sub FinishOk()
  CleanupTempSvn
  ExitScript 0
End Sub

Sub Fail(msg)
  If Left(LCase(Trim(msg)), 5) = "erro:" Then
    Log msg
  Else
    Log "Erro: " & msg
  End If
  CleanupTempSvn
  ExitScript 1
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
  If gAutoMode Then
    Ask = defaultValue
    Exit Function
  End If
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
  If gAutoMode Then
    Log promptText & " -> auto=" & CStr(defaultYes)
    AskYesNo = defaultYes
    Exit Function
  End If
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

Sub ResolveLazarus(optionalArg)
  Dim candidates, i, found
  found = ""

  If Trim(optionalArg) <> "" Then
    If IsLazarusDir(optionalArg) Then found = TrimSlash(optionalArg)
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
    If gAutoMode Then
      Fail "Lazarus nao encontrado em modo /auto. Passe o caminho: cscript script.vbs C:\lazarus /auto"
    End If
    Log "A pasta do Lazarus nao foi detectada automaticamente ou e invalida."
    Log "Locais tentados: C:\lazarus, %USERPROFILE%\lazarus, fpcupdeluxe, Program Files, etc."
    found = Ask("Informe onde o Lazarus esta instalado (pasta com lazbuild.exe): ", "")
    found = TrimSlash(found)
    If found = "" Then Fail "Pasta do Lazarus nao informada."
    If Not IsLazarusDir(found) Then
      Log "lazbuild.exe nao encontrado em: " & found
      found = ""
    End If
  Loop

  gLazarusDir = found
  gLazBuild = FindLazBuildInDir(gLazarusDir)
  gLazBin = FindLazarusExeInDir(gLazarusDir)
  gLazarusComponents = PathJoin(gLazarusDir, "components")

  If Not FolderExists(gLazarusComponents) Then
    Fail "Diretorio de componentes do Lazarus nao encontrado:" & vbCrLf & "  " & gLazarusComponents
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

' True se AnchorDockingDsgn e DockedFormEditor estao no IDE (staticpackages / packagefiles).
Function DockingAskPackagesInstalled()
  Dim content, f
  content = ""
  If gPcpDir = "" Then
    DockingAskPackagesInstalled = False
    Exit Function
  End If
  f = PathJoin(gPcpDir, "staticpackages.inc")
  If FileExists(f) Then content = content & LCase(gFSO.OpenTextFile(f, 1).ReadAll)
  f = PathJoin(gPcpDir, "packagefiles.xml")
  If FileExists(f) Then content = content & LCase(gFSO.OpenTextFile(f, 1).ReadAll)
  DockingAskPackagesInstalled = (InStr(content, "anchordockingdsgn") > 0) And _
                                 (InStr(content, "dockedformeditor") > 0)
End Function

Sub SetupPcp(optionalAsk)
  Dim candidates, suggested, resp, usePcp, parentCfg, envPcp, envUse
  candidates = DefaultPcpCandidates()
  suggested = candidates(0)

  ' Chamada encadeada (ex.: redockask -> docking) pode fixar o PCP via ambiente.
  envPcp = Trim(gShell.ExpandEnvironmentStrings("%ACBR_PCP%"))
  If envPcp <> "" And envPcp <> "%ACBR_PCP%" Then
    gPcpDir = TrimSlash(envPcp)
    envUse = LCase(Trim(gShell.ExpandEnvironmentStrings("%ACBR_USE_PCP%")))
    If envUse = "1" Or envUse = "s" Or envUse = "y" Or envUse = "true" Then
      gPcpArg = "--pcp=" & Quote(gPcpDir)
      Log "Usando PCP (ACBR_PCP/--pcp): " & gPcpDir
    Else
      gPcpArg = ""
      Log "Usando PCP (ACBR_PCP, sem --pcp): " & gPcpDir
    End If
    Exit Sub
  End If

  If InStr(1, LCase(gLazarusDir), "fpcupdeluxe", 1) > 0 Then
    parentCfg = PathJoin(gFSO.GetParentFolderName(gLazarusDir), "config_lazarus")
    If FolderExists(parentCfg) Then suggested = parentCfg
  End If

  If optionalAsk And Not gAutoMode Then
    Log "-------  DIRETORIO DE CONFIGURACAO (--pcp)  -------"
    Log "Sugestao: " & suggested
    ' fpcupdeluxe usa --pcp; Lazarus "classico" costuma usar %LOCALAPPDATA%\lazarus
    usePcp = AskYesNo("Voce usa --pcp para carregar o Lazarus?", _
      (InStr(1, LCase(gLazarusDir), "fpcupdeluxe", 1) > 0))
    If usePcp Then
      resp = Ask("Informe o caminho do PCP (ENTER = sugestao): ", suggested)
      If Trim(resp) = "" Then resp = suggested
      gPcpDir = TrimSlash(resp)
      gPcpArg = "--pcp=" & Quote(gPcpDir)
      Log "Usando --pcp=" & gPcpDir
    Else
      gPcpDir = PathJoin(gShell.ExpandEnvironmentStrings("%LOCALAPPDATA%"), "lazarus")
      gPcpArg = ""
      Log "Usando PCP padrao do Windows: " & gPcpDir
    End If
  Else
    If InStr(1, LCase(gLazarusDir), "fpcupdeluxe", 1) > 0 And FolderExists(suggested) Then
      gPcpDir = suggested
      gPcpArg = "--pcp=" & Quote(gPcpDir)
    Else
      gPcpDir = PathJoin(gShell.ExpandEnvironmentStrings("%LOCALAPPDATA%"), "lazarus")
      gPcpArg = ""
    End If
    If gAutoMode Then Log "PCP (auto): " & gPcpDir
  End If
End Sub

Function Quote(s)
  Quote = """" & s & """"
End Function

Function DetectWidgetset()
  Dim idemake, content, ws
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

Function IsValidWidgetset(name)
  Dim n
  n = LCase(Trim(name))
  IsValidWidgetset = (n = "win32" Or n = "win64" Or n = "gtk" Or n = "gtk2" Or n = "gtk3" Or n = "qt" Or n = "qt5" Or n = "qt6" Or n = "nogui")
End Function

Sub AskWidgetset(allowEmptyDefault)
  Dim detected, resp
  detected = DetectWidgetset()
  If gAutoMode Then
    gWidgetsetArg = "--widgetset=" & detected
    Log "Widgetset (auto): " & detected
    Exit Sub
  End If
  Log "----------  COMPONENTES VISUAIS  ---------"
  Log "Widgetset detectado/sugerido: " & detected
  resp = Ask("Qual widgetset usar? ENTER=" & detected & " (win32/qt5/qt6): ", detected)
  resp = LCase(Trim(resp))
  If resp = "s" Or resp = "n" Or resp = "sim" Or resp = "nao" Then
    Log "Resposta ignorada (use o nome do widgetset ou ENTER)"
    resp = detected
  End If
  If resp = "gtk" Then resp = "gtk2"
  If resp = "qt" Then resp = "qt5"
  If resp = "" Then resp = detected
  If Not IsValidWidgetset(resp) Then
    Log "Widgetset invalido '" & resp & "', usando: " & detected
    resp = detected
  End If
  gWidgetsetArg = "--widgetset=" & resp
  Log "Widgetset: " & resp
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
  rc = gShell.Run("cmd.exe /c " & Quote("where " & cmdName & " >nul 2>nul"), 0, True)
  CommandExists = (rc = 0)
End Function

Sub EnsureGit()
  If CommandExists("git.exe") Or CommandExists("git") Then
    gGitExe = "git"
    Exit Sub
  End If
  Fail "Nao encontrei o executavel 'git' no PATH." & vbCrLf & _
       "Instale o Git for Windows e execute novamente."
End Sub

Function FindSlikSvn()
  Dim candidates, i
  ' Prefere o SlikSVN tipico (ex.: C:\svn\bin\svn.exe = 1.14.5-SlikSvn)
  candidates = Array( _
    "C:\svn\bin\svn.exe", _
    "C:\Program Files\SlikSvn\bin\svn.exe", _
    "C:\Program Files (x86)\SlikSvn\bin\svn.exe", _
    PathJoin(gShell.ExpandEnvironmentStrings("%ProgramFiles%"), "SlikSvn\bin\svn.exe"), _
    PathJoin(gShell.ExpandEnvironmentStrings("%ProgramFiles(x86)%"), "SlikSvn\bin\svn.exe") _
  )
  For i = 0 To UBound(candidates)
    If FileExists(candidates(i)) Then
      FindSlikSvn = candidates(i)
      Exit Function
    End If
  Next
  If CommandExists("svn.exe") Or CommandExists("svn") Then
    FindSlikSvn = "svn"
    Exit Function
  End If
  FindSlikSvn = ""
End Function

Sub LogSvnVersion()
  Dim rc, verFile, line, ts
  If gSvnExe = "" Then Exit Sub
  ts = Replace(Replace(Replace(CStr(Timer), ".", ""), ",", ""), " ", "")
  verFile = PathJoin(gShell.ExpandEnvironmentStrings("%TEMP%"), "acbr_svn_ver_" & ts & ".txt")
  rc = RunCmdHidden(Quote(gSvnExe) & " --version --quiet > " & Quote(verFile) & " 2>&1")
  If FileExists(verFile) Then
    On Error Resume Next
    line = Trim(gFSO.OpenTextFile(verFile, 1).ReadLine)
    gFSO.DeleteFile verFile, True
    On Error GoTo 0
    If line <> "" Then Log "SVN versao: " & line
  End If
End Sub

Sub EnsureSvn()
  Dim found, rc
  found = FindSlikSvn()
  If found <> "" Then
    gSvnExe = found
    If InStr(1, LCase(gSvnExe), "\svn\bin\", 1) > 0 Or InStr(1, LCase(gSvnExe), "sliksvn", 1) > 0 Then
      Log "SVN (SlikSvn): " & gSvnExe
    Else
      Log "SVN: " & gSvnExe
    End If
    LogSvnVersion
    Exit Sub
  End If

  Log "SVN nao encontrado. Instalando Slik Subversion via winget (temporario)..."
  If CommandExists("winget.exe") Or CommandExists("winget") Then
    rc = RunCmd("winget install --id Slik.Subversion -e --accept-package-agreements --accept-source-agreements")
    If rc <> 0 Then
      rc = RunCmd("winget install ""Slik Subversion"" --accept-package-agreements --accept-source-agreements")
    End If
    found = FindSlikSvn()
    If found = "" Then
      ' PATH da sessao pode nao ter atualizado; tenta caminhos tipicos de novo
      gShell.Environment("PROCESS")("PATH") = "C:\svn\bin;C:\Program Files\SlikSvn\bin;" & gShell.Environment("PROCESS")("PATH")
      found = FindSlikSvn()
    End If
    If found <> "" Then
      gSvnExe = found
      gSvnInstalledByUs = True
      Log "SVN instalado via winget (sera desinstalado ao final): " & gSvnExe
      LogSvnVersion
      Exit Sub
    End If
  Else
    Log "winget nao disponivel para instalar o SlikSVN automaticamente."
  End If

  Fail "Nao encontrei o executavel 'svn' (SlikSVN 1.14.x recomendado)." & vbCrLf & _
       "Instale com: winget install --id Slik.Subversion -e" & vbCrLf & _
       "ou: winget install ""Slik Subversion"""
End Sub

Sub CleanupTempSvn()
  Dim rc
  If Not gSvnInstalledByUs Then Exit Sub
  gSvnInstalledByUs = False
  Log "Desinstalando Slik Subversion instalado temporariamente via winget..."
  If CommandExists("winget.exe") Or CommandExists("winget") Then
    rc = RunCmd("winget uninstall --id Slik.Subversion -e --disable-interactivity")
    If rc <> 0 Then
      rc = RunCmd("winget uninstall ""Slik Subversion"" --disable-interactivity")
    End If
    If rc = 0 Then
      Log "Slik Subversion desinstalado."
    Else
      Log "Aviso: falha ao desinstalar Slik Subversion (winget rc=" & rc & "). Remova manualmente se desejar."
    End If
  End If
End Sub

Function SvnCmd(extraArgs)
  ' Usa o svn do sistema (SlikSVN). Flags padrao para CI/script sem prompt.
  SvnCmd = Quote(gSvnExe) & " --non-interactive --trust-server-cert-failures=unknown-ca,cn-mismatch,expired,not-yet-valid,other " & extraArgs
End Function

Sub EnsureFpc()
  Dim home, tryDir, f, folder, subf, fpcRoot, dir1, dir2, sub2, cand
  If CommandExists("fpc.exe") Or CommandExists("fpc") Then Exit Sub

  home = gShell.ExpandEnvironmentStrings("%USERPROFILE%")
  tryDir = PathJoin(home, "fpcupdeluxe\fpc\bin")
  If Not FolderExists(tryDir) Then tryDir = "C:\fpcupdeluxe\fpc\bin"
  If FolderExists(tryDir) Then
    Set folder = gFSO.GetFolder(tryDir)
    For Each subf In folder.SubFolders
      f = PathJoin(subf.Path, "fpc.exe")
      If FileExists(f) Then
        gShell.Environment("PROCESS")("PATH") = subf.Path & ";" & gShell.Environment("PROCESS")("PATH")
        Log "Info: fpc adicionado ao PATH da sessao: " & subf.Path
        Exit Sub
      End If
    Next
  End If

  f = PathJoin(gFSO.GetParentFolderName(gLazarusDir), "fpc\bin\x86_64-win64\fpc.exe")
  If FileExists(f) Then
    gShell.Environment("PROCESS")("PATH") = gFSO.GetParentFolderName(f) & ";" & gShell.Environment("PROCESS")("PATH")
    Log "Info: fpc adicionado ao PATH da sessao: " & gFSO.GetParentFolderName(f)
    Exit Sub
  End If

  If FolderExists(PathJoin(gLazarusDir, "fpc")) Then
    fpcRoot = PathJoin(gLazarusDir, "fpc")
    Set folder = gFSO.GetFolder(fpcRoot)
    For Each dir1 In folder.SubFolders
      If FolderExists(PathJoin(dir1.Path, "bin")) Then
        Set dir2 = gFSO.GetFolder(PathJoin(dir1.Path, "bin"))
        For Each sub2 In dir2.SubFolders
          cand = PathJoin(sub2.Path, "fpc.exe")
          If FileExists(cand) Then
            gShell.Environment("PROCESS")("PATH") = sub2.Path & ";" & gShell.Environment("PROCESS")("PATH")
            Log "Info: fpc (Lazarus) no PATH da sessao: " & sub2.Path
            Exit Sub
          End If
        Next
      End If
    Next
  End If

  Fail "Nao encontrei o executavel 'fpc' no PATH."
End Sub

Function RunCmd(cmdline)
  Dim rc
  Log "Comando: " & cmdline
  ' Evita cmd.exe /c ""..."" (quebra com --build-ide= e caminhos com aspas).
  ' WScript.Shell.Run aceita a linha completa com o executavel entre aspas.
  rc = gShell.Run(cmdline, 1, True)
  RunCmd = rc
End Function

Function RunCmdHidden(cmdline)
  Dim rc
  If InStr(cmdline, ">") > 0 Or InStr(cmdline, "|") > 0 Or InStr(cmdline, "&") > 0 Then
    ' Redirecionamentos exigem cmd; /s evita a regra antiga de aspas do cmd.
    rc = gShell.Run("cmd.exe /s /c " & Quote(cmdline), 0, True)
  Else
    rc = gShell.Run(cmdline, 0, True)
  End If
  RunCmdHidden = rc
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

Sub RestoreLazarusExeIfMissing()
  Dim oldExe
  If gLazBin = "" Then Exit Sub
  If FileExists(gLazBin) Then Exit Sub
  oldExe = PathJoin(gLazarusDir, "lazarus.old.exe")
  If FileExists(oldExe) Then
    Log "Aviso: lazarus.exe ausente apos rebuild; restaurando de lazarus.old.exe"
    On Error Resume Next
    gFSO.CopyFile oldExe, gLazBin, True
    On Error GoTo 0
  End If
End Sub

Sub AssertIdeRebuilt(tsStart)
  Dim tsEnd
  RestoreLazarusExeIfMissing
  If gLazBin = "" Or Not FileExists(gLazBin) Then
    Fail "Binario do Lazarus nao encontrado apos a recompilacao: " & gLazBin
  End If
  tsEnd = FileTimestamp(gLazBin)
  If tsStart > 0 And tsStart = tsEnd Then
    Fail "A data/hora do arquivo 'lazarus.exe' nao mudou. A recompilacao pode ter falhado."
  End If
  Log "Recompilacao da IDE concluida com sucesso."
End Sub

Sub RebuildIde()
  Dim ts, rc
  EnsureFpc
  ts = FileTimestamp(gLazBin)
  Log "Recompilando a IDE Lazarus..."
  rc = RunLazBuild("--build-ide=")
  RestoreLazarusExeIfMissing
  If rc <> 0 Then
    Fail "Erro na recompilacao da IDE (codigo " & rc & ")." & vbCrLf & _
         "Tente manualmente: " & LazBuildCmd("--build-ide=")
  End If
  AssertIdeRebuilt ts
End Sub

Function PathHasAllowedPrefix(rel, prefix)
  Dim r, pfx
  r = LCase(rel)
  pfx = LCase(prefix)
  If r = pfx Then
    PathHasAllowedPrefix = True
  ElseIf Left(r, Len(pfx) + 1) = pfx & "\" Then
    PathHasAllowedPrefix = True
  Else
    PathHasAllowedPrefix = False
  End If
End Function

Function IsAllowedBuildRelPath(rel)
  Dim r
  r = Replace(Trim(rel), "/", "\")
  If r = "" Or r = "." Or r = ".." Then
    IsAllowedBuildRelPath = False
    Exit Function
  End If
  If Left(r, 1) = "\" Or InStr(r, "..") > 0 Then
    IsAllowedBuildRelPath = False
    Exit Function
  End If
  IsAllowedBuildRelPath = PathHasAllowedPrefix(r, "lib") Or PathHasAllowedPrefix(r, "Binary") Or PathHasAllowedPrefix(r, "packages\lazarus\lib") Or PathHasAllowedPrefix(r, "Stax-package\lib") Or PathHasAllowedPrefix(r, "source\lib")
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
    Log "Aviso: limpeza de build ignorada para " & componentName & " (parametro em branco)."
    Exit Sub
  End If
  If Not IsAllowedBuildRelPath(relPath) Then
    Log "Erro: limpeza recusada para " & componentName & " - caminho relativo nao permitido: " & relPath
    Exit Sub
  End If
  If Not FolderExists(anchorDir) Or Not FolderExists(componentDir) Then Exit Sub

  absAnchor = gFSO.GetAbsolutePathName(anchorDir)
  absComponent = gFSO.GetAbsolutePathName(componentDir)
  target = PathJoin(componentDir, relPath)
  If Not FolderExists(target) And Not FileExists(target) Then Exit Sub
  absTarget = gFSO.GetAbsolutePathName(target)

  If Not IsSubPath(absAnchor, absComponent) Then
    Log "Erro: limpeza recusada - componente fora de components."
    Exit Sub
  End If
  If Not IsSubPath(absComponent, absTarget) Then
    Log "Erro: limpeza recusada - alvo fora do componente."
    Exit Sub
  End If
  If LCase(absTarget) = LCase(absComponent) Or LCase(absTarget) = LCase(absAnchor) Then
    Log "Erro: limpeza recusada - nao e permitido apagar a raiz do componente."
    Exit Sub
  End If

  Log "Limpando artefatos de compilacao (" & componentName & "): " & absTarget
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


Function DownloadFile(url, destPath)
  Dim rc
  Log "Baixando: " & url
  Log "Destino : " & destPath
  If CommandExists("curl.exe") Or CommandExists("curl") Then
    rc = RunCmd("curl.exe -L --fail --retry 3 --connect-timeout 30 -o " & Quote(destPath) & " " & Quote(url))
    If rc = 0 And FileExists(destPath) Then
      DownloadFile = True
      Exit Function
    End If
  End If
  rc = RunCmd("bitsadmin /transfer acbrdl /download /priority normal " & Quote(url) & " " & Quote(destPath))
  DownloadFile = (rc = 0 And FileExists(destPath))
End Function

Function ExtractTarGz(archivePath, destDir)
  Dim rc
  If Not FolderExists(destDir) Then gFSO.CreateFolder destDir
  If CommandExists("tar.exe") Or CommandExists("tar") Then
    rc = RunCmd("tar.exe -xzf " & Quote(archivePath) & " -C " & Quote(destDir))
    ExtractTarGz = (rc = 0)
    Exit Function
  End If
  ExtractTarGz = False
End Function

Function ExtractZip(archivePath, destDir)
  Dim rc, ps
  If Not FolderExists(destDir) Then gFSO.CreateFolder destDir
  If CommandExists("tar.exe") Or CommandExists("tar") Then
    rc = RunCmd("tar.exe -xf " & Quote(archivePath) & " -C " & Quote(destDir))
    If rc = 0 Then
      ExtractZip = True
      Exit Function
    End If
  End If
  ps = "powershell.exe -NoProfile -Command ""Expand-Archive -LiteralPath '" & Replace(archivePath, "'", "''") & "' -DestinationPath '" & Replace(destDir, "'", "''") & "' -Force"""
  rc = RunCmd(ps)
  ExtractZip = (rc = 0)
End Function

Const OPM_BASE_URL = "https://packages.lazarus-ide.org/"

Function OpmMarkerPath(destDir)
  OpmMarkerPath = PathJoin(destDir, ".acbr_opm_source")
End Function

Function OpmPackageReady(destDir, zipFileName, relativeLpk)
  Dim marker, lpk
  OpmPackageReady = False
  marker = OpmMarkerPath(destDir)
  lpk = PathJoin(destDir, Replace(relativeLpk, "/", "\"))
  If Not FileExists(marker) Or Not FileExists(lpk) Then Exit Function
  If InStr(1, gFSO.OpenTextFile(marker, 1).ReadAll, zipFileName, 1) = 0 Then Exit Function
  OpmPackageReady = True
End Function

Function FindFileRecursive(rootDir, fileName)
  Dim folder, f, subf, hit
  FindFileRecursive = ""
  If Not FolderExists(rootDir) Then Exit Function
  Set folder = gFSO.GetFolder(rootDir)
  For Each f In folder.Files
    If LCase(f.Name) = LCase(fileName) Then
      FindFileRecursive = f.Path
      Exit Function
    End If
  Next
  For Each subf In folder.SubFolders
    hit = FindFileRecursive(subf.Path, fileName)
    If hit <> "" Then
      FindFileRecursive = hit
      Exit Function
    End If
  Next
End Function

Sub CollectLpkFilesInto(rootDir, ByRef arr, ByRef count)
  Dim folder, f, subf
  If Not FolderExists(rootDir) Then Exit Sub
  Set folder = gFSO.GetFolder(rootDir)
  For Each f In folder.Files
    If LCase(gFSO.GetExtensionName(f.Name)) = "lpk" Then
      If count > UBound(arr) Then ReDim Preserve arr(count + 32)
      arr(count) = f.Path
      count = count + 1
    End If
  Next
  For Each subf In folder.SubFolders
    ' Ignora pastas tipicas de build/artefato
    If LCase(subf.Name) <> "lib" And LCase(subf.Name) <> "units" And Left(LCase(subf.Name), 1) <> "." Then
      CollectLpkFilesInto subf.Path, arr, count
    End If
  Next
End Sub

' Retorna array (possivelmente vazio) com caminhos absolutos de todos os .lpk sob rootDir.
Function CollectLpkFiles(rootDir)
  Dim arr(), n
  n = 0
  ReDim arr(31)
  CollectLpkFilesInto rootDir, arr, n
  If n = 0 Then
    CollectLpkFiles = Array()
  Else
    ReDim Preserve arr(n - 1)
    CollectLpkFiles = arr
  End If
End Function

Function IsDesignLpk(lpkPath)
  Dim n, p
  n = LCase(gFSO.GetFileName(lpkPath))
  p = LCase(lpkPath)
  If InStr(n, "design") > 0 Then IsDesignLpk = True: Exit Function
  If InStr(n, "dsgn") > 0 Then IsDesignLpk = True: Exit Function
  If InStr(n, "_des.") > 0 Then IsDesignLpk = True: Exit Function
  If InStr(p, "\ide\") > 0 Or InStr(p, "/ide/") > 0 Then IsDesignLpk = True: Exit Function
  IsDesignLpk = False
End Function

' Ordena: runtime primeiro, design por ultimo (estavel dentro de cada grupo).
Function SortLpksRuntimeFirst(lpkArr)
  Dim i, runtime(), design(), rn, dn, out(), o
  If Not IsArray(lpkArr) Then
    SortLpksRuntimeFirst = Array()
    Exit Function
  End If
  If UBound(lpkArr) < 0 Then
    SortLpksRuntimeFirst = Array()
    Exit Function
  End If
  rn = 0
  dn = 0
  ReDim runtime(UBound(lpkArr))
  ReDim design(UBound(lpkArr))
  For i = 0 To UBound(lpkArr)
    If IsDesignLpk(lpkArr(i)) Then
      design(dn) = lpkArr(i)
      dn = dn + 1
    Else
      runtime(rn) = lpkArr(i)
      rn = rn + 1
    End If
  Next
  o = 0
  ReDim out(UBound(lpkArr))
  For i = 0 To rn - 1
    out(o) = runtime(i)
    o = o + 1
  Next
  For i = 0 To dn - 1
    out(o) = design(i)
    o = o + 1
  Next
  SortLpksRuntimeFirst = out
End Function

' Combina ordem preferencial (relativa a destDir) com todos os .lpk descobertos na pasta.
Function ResolveLpksToInstall(destDir, preferredRelCsv)
  Dim discovered, preferred, i, rel, absPath, seen, out(), n, name
  discovered = CollectLpkFiles(destDir)
  n = 0
  ReDim out(63)
  Set seen = CreateObject("Scripting.Dictionary")
  seen.CompareMode = 1

  If Trim(preferredRelCsv) <> "" Then
    preferred = Split(preferredRelCsv, ";")
    For i = 0 To UBound(preferred)
      rel = Replace(Trim(preferred(i)), "/", "\")
      If rel <> "" Then
        absPath = PathJoin(destDir, rel)
        If Not FileExists(absPath) Then
          ' Fallback: achar pelo nome do arquivo em qualquer subpasta
          name = rel
          If InStr(name, "\") > 0 Then name = Mid(name, InStrRev(name, "\") + 1)
          absPath = FindFileRecursive(destDir, name)
        End If
        If absPath <> "" And FileExists(absPath) Then
          If Not seen.Exists(LCase(absPath)) Then
            seen.Add LCase(absPath), True
            If n > UBound(out) Then ReDim Preserve out(n + 32)
            out(n) = absPath
            n = n + 1
          End If
        End If
      End If
    Next
  End If

  If IsArray(discovered) Then
    If UBound(discovered) >= 0 Then
      discovered = SortLpksRuntimeFirst(discovered)
      For i = 0 To UBound(discovered)
        If Not seen.Exists(LCase(discovered(i))) Then
          seen.Add LCase(discovered(i)), True
          If n > UBound(out) Then ReDim Preserve out(n + 32)
          out(n) = discovered(i)
          n = n + 1
        End If
      Next
    End If
  End If

  If n = 0 Then
    ResolveLpksToInstall = Array()
  Else
    ReDim Preserve out(n - 1)
    ResolveLpksToInstall = out
  End If
End Function

' Instala um .lpk: design via --add-package; runtime-only via compile + --add-package-link.
' Retorna: 1=ok, 0=falha, 2=aviso (compilou/registrou parcialmente)
Function InstallLpkFile(lpkPath)
  Dim rc
  InstallLpkFile = 0
  If Not FileExists(lpkPath) Then
    Log "Aviso: lpk ausente: " & lpkPath
    Exit Function
  End If

  Log "Instalando: " & lpkPath
  rc = RunLazBuild("--add-package " & Quote(lpkPath))
  If rc = 0 Then
    InstallLpkFile = 1
    Exit Function
  End If

  Log "Aviso: --add-package falhou (rc=" & rc & "); compilando..."
  rc = RunLazBuild(Quote(lpkPath))
  If rc <> 0 Then
    Log "ERRO: falha ao compilar: " & lpkPath
    Exit Function
  End If

  ' Apos compilar, tenta de novo como pacote de design/IDE
  rc = RunLazBuild("--add-package " & Quote(lpkPath))
  If rc = 0 Then
    InstallLpkFile = 1
    Exit Function
  End If

  ' Runtime-only tipicamente nao aceita --add-package
  Log "Tentando --add-package-link (pacote runtime)..."
  rc = RunLazBuild("--add-package-link " & Quote(lpkPath))
  If rc = 0 Then
    InstallLpkFile = 1
  Else
    Log "Aviso: compilou, mas nao registrou: " & lpkPath
    InstallLpkFile = 2
  End If
End Function

Function PackageRootFromFoundLpk(foundLpkAbs, relativeLpk)
  Dim rel, parts, i, p
  rel = Replace(relativeLpk, "/", "\")
  parts = Split(rel, "\")
  p = foundLpkAbs
  For i = 0 To UBound(parts)
    p = gFSO.GetParentFolderName(p)
  Next
  PackageRootFromFoundLpk = p
End Function

' Baixa zip do OPM (packages.lazarus-ide.org) e instala em destDir.
' relativeLpk: caminho do .lpk relativo a raiz do pacote (ex.: "Packages\frce.lpk").
Function EnsureOpmZip(zipFileName, destDir, relativeLpk)
  Dim url, tmpRoot, archive, extractDir, foundLpk, pkgRoot, marker, out, leaf
  EnsureOpmZip = False
  relativeLpk = Replace(relativeLpk, "/", "\")
  If OpmPackageReady(destDir, zipFileName, relativeLpk) Then
    Log "OPM ja presente (" & zipFileName & "): " & destDir
    EnsureOpmZip = True
    Exit Function
  End If

  url = OPM_BASE_URL & zipFileName
  tmpRoot = PathJoin(gShell.ExpandEnvironmentStrings("%TEMP%"), "acbr_opm_" & Replace(gFSO.GetTempName, ".tmp", ""))
  If Not FolderExists(tmpRoot) Then gFSO.CreateFolder tmpRoot
  archive = PathJoin(tmpRoot, zipFileName)
  extractDir = PathJoin(tmpRoot, "extract")
  If Not FolderExists(extractDir) Then gFSO.CreateFolder extractDir

  If Not DownloadFile(url, archive) Then
    Log "Aviso: download OPM falhou: " & url
    Exit Function
  End If
  If Not ExtractZip(archive, extractDir) Then
    Log "Aviso: extracao OPM falhou: " & archive
    Exit Function
  End If

  leaf = relativeLpk
  If InStr(leaf, "\") > 0 Then leaf = Mid(leaf, InStrRev(leaf, "\") + 1)
  foundLpk = FindFileRecursive(extractDir, leaf)
  If foundLpk = "" Then
    Log "Aviso: " & leaf & " nao encontrado em " & zipFileName
    Exit Function
  End If
  pkgRoot = PackageRootFromFoundLpk(foundLpk, relativeLpk)
  If pkgRoot = "" Or Not FolderExists(pkgRoot) Then
    Log "Aviso: raiz do pacote OPM invalida para " & zipFileName
    Exit Function
  End If

  If FolderExists(destDir) Then
    Log "Substituindo pasta existente por OPM " & zipFileName & "..."
    On Error Resume Next
    gFSO.DeleteFolder destDir, True
    On Error GoTo 0
  End If
  gFSO.MoveFolder pkgRoot, destDir

  marker = OpmMarkerPath(destDir)
  Set out = gFSO.OpenTextFile(marker, 2, True)
  out.WriteLine url
  out.WriteLine "instalado em " & Now
  out.Close

  If FileExists(PathJoin(destDir, relativeLpk)) Then
    Log "OPM instalado: " & url & " -> " & destDir
    EnsureOpmZip = True
  Else
    Log "Aviso: apos extrair OPM, nao achei " & PathJoin(destDir, relativeLpk)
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
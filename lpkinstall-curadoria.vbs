' lpkinstall-curadoria.vbs - Instala pacotes da curadoria do editor via OPM
' Fonte: https://packages.lazarus-ide.org/
'
' Apos extrair cada zip, descobre TODOS os .lpk na pasta (runtime e design)
' e instala. O 5o campo (opcional) so define ordem preferencial de dependencia.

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
InitLog "lpkinstall-curadoria.vbs"

' Cada item: Nome|ZipOPM|PastaDestino|LpkMarcador[|OrdemPreferencial(;)]
' LpkMarcador = .lpk relativo usado por EnsureOpmZip para achar a raiz do pacote.
' OrdemPreferencial = opcional; demais .lpk descobertos na pasta tambem sao instalados.
Dim curadoria(), nCur
nCur = 0
ReDim curadoria(20)

Sub AddCuradoria(spec)
  curadoria(nCur) = spec
  nCur = nCur + 1
End Sub

AddCuradoria "ATFileNotif|ATFileNotif-Lazarus.zip|ATFileNotif|src\atfilenotif_pkg.lpk"
AddCuradoria "CmdLine|CmdLine.zip|CmdLine|cmdbox.lpk"
AddCuradoria "CryptINI|cryptini.zip|CryptINI|cryptini.lpk"
AddCuradoria "CryptoLib|CryptoLib.zip|CryptoLib|src\Packages\FPC\CryptoLib4PascalPackage.lpk"
AddCuradoria "DCPcrypt|DCPcrypt.zip|DCPcrypt|dcpcrypt.lpk|dcpcrypt.lpk;dcpcrypt_laz.lpk"
AddCuradoria "FPSpreadsheet|FPSpreadsheet.zip|FPSpreadsheet|laz_fpspreadsheet.lpk|laz_fpspreadsheet.lpk;laz_fpspreadsheet_crypto.lpk;laz_fpspreadsheet_dataset.lpk;laz_fpspreadsheet_visual.lpk;laz_fpspreadsheetexport_visual.lpk;laz_fpspreadsheet_visual_dsgn.lpk"
AddCuradoria "HashLib|HashLib.zip|HashLib|src\Packages\FPC\HashLib4PascalPackage.lpk"
AddCuradoria "HtmlViewer|HtmlViewer.zip|HtmlViewer|package\FrameViewer09.lpk"
AddCuradoria "LazRichView|LazRichView.zip|LazRichView|lazrichview.lpk"
AddCuradoria "MultithreadProcs|MultithreadProcs.zip|MultithreadProcs|multithreadprocslaz.lpk"
AddCuradoria "RichMemo|RichMemo.zip|RichMemo|richmemopackage.lpk|richmemopackage.lpk;ide\richmemo_design.lpk"
AddCuradoria "TDINoteBook|TDINoteBook.zip|TDINoteBook|tdi.lpk"
AddCuradoria "UTF8Tools|UTF8Tools.zip|UTF8Tools|utf8tools.lpk"
AddCuradoria "XMailer|XMailer.zip|XMailer|pkg\xmailerpkg.lpk"
ReDim Preserve curadoria(nCur - 1)

' Pacotes nativos do Lazarus (ja vem com a IDE; so registrar/instalar).
' Formato: Nome|caminho relativo a components\
Dim nativos(), nNat
nNat = 0
ReDim nativos(10)

Sub AddNativo(spec)
  nativos(nNat) = spec
  nNat = nNat + 1
End Sub

AddNativo "memdslaz|memds\memdslaz.lpk"
' Runtime antes do design
AddNativo "datetimectrls|datetimectrls\datetimectrls.lpk"
AddNativo "datetimectrlsdsgn|datetimectrls\design\datetimectrlsdsgn.lpk"
ReDim Preserve nativos(nNat - 1)

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True
EnsureFpc

Dim i, parts, nome, zipName, destName, markerLpk, preferredList
Dim destDir, lpkPath, lpks, j, st, okCount, failCount, skipCount, ts
Dim relLpk

Log ""
Log "=============================================="
Log "Curadoria do editor (OPM + nativos Lazarus)"
Log "Fonte OPM: " & OPM_BASE_URL
Log "Apos extrair, todos os .lpk (runtime e design) serao instalados."
Log "=============================================="
Log "Pacotes OPM:"
For i = 0 To UBound(curadoria)
  parts = Split(curadoria(i), "|")
  Log "  - " & parts(0) & "  (" & parts(1) & ")"
Next
Log "Pacotes nativos do Lazarus:"
For i = 0 To UBound(nativos)
  parts = Split(nativos(i), "|")
  Log "  - " & parts(0) & "  (" & parts(1) & ")"
Next
Log "Total OPM: " & (UBound(curadoria) + 1) & " | Nativos: " & (UBound(nativos) + 1)
Log ""

If Not AskYesNo("Prosseguir com a instalacao da curadoria do editor", True) Then
  Log "Instalacao da curadoria cancelada."
  ExitScript 0
End If

ts = FileTimestamp(gLazBin)
okCount = 0
failCount = 0
skipCount = 0

For i = 0 To UBound(curadoria)
  parts = Split(curadoria(i), "|")
  nome = parts(0)
  zipName = parts(1)
  destName = parts(2)
  markerLpk = parts(3)
  preferredList = ""
  If UBound(parts) >= 4 Then preferredList = parts(4)
  destDir = PathJoin(gLazarusComponents, destName)

  Log ""
  Log "---------- " & nome & " ----------"
  Log "Zip: " & OPM_BASE_URL & zipName
  Log "Destino: " & destDir

  If Not EnsureOpmZip(zipName, destDir, markerLpk) Then
    Log "ERRO: falha ao obter " & nome & " via OPM."
    failCount = failCount + 1
  Else
    lpks = ResolveLpksToInstall(destDir, preferredList)
    If Not IsArray(lpks) Then
      Log "ERRO: nenhum .lpk encontrado em " & destDir
      failCount = failCount + 1
    ElseIf UBound(lpks) < 0 Then
      Log "ERRO: nenhum .lpk encontrado em " & destDir
      failCount = failCount + 1
    Else
      Log "LPKs a instalar (" & (UBound(lpks) + 1) & "):"
      For j = 0 To UBound(lpks)
        If IsDesignLpk(lpks(j)) Then
          Log "  [design ] " & lpks(j)
        Else
          Log "  [runtime] " & lpks(j)
        End If
      Next
      For j = 0 To UBound(lpks)
        st = InstallLpkFile(lpks(j))
        If st = 1 Then
          okCount = okCount + 1
        ElseIf st = 2 Then
          skipCount = skipCount + 1
        Else
          failCount = failCount + 1
        End If
      Next
    End If
  End If
Next

Log ""
Log "=============================================="
Log "Pacotes nativos do Lazarus"
Log "=============================================="
For i = 0 To UBound(nativos)
  parts = Split(nativos(i), "|")
  nome = parts(0)
  relLpk = Replace(parts(1), "/", "\")
  lpkPath = PathJoin(gLazarusComponents, relLpk)
  Log ""
  Log "---------- " & nome & " (nativo) ----------"
  If Not FileExists(lpkPath) Then
    Log "ERRO: pacote nativo nao encontrado: " & lpkPath
    failCount = failCount + 1
  Else
    st = InstallLpkFile(lpkPath)
    If st = 1 Then
      okCount = okCount + 1
    ElseIf st = 2 Then
      skipCount = skipCount + 1
    Else
      failCount = failCount + 1
    End If
  End If
Next

Log ""
Log "=============================================="
Log "Resumo curadoria: ok=" & okCount & " avisos=" & skipCount & " falhas=" & failCount
Log "=============================================="

If okCount = 0 And failCount > 0 Then
  Fail "Nenhum pacote da curadoria foi instalado com sucesso."
End If

Log "Recompilando a IDE Lazarus..."
RebuildIde
Log "Concluido. Abra o Lazarus e confira os pacotes da curadoria."
FinishOk

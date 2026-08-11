' lpkinstall-curadoria.vbs - Instala pacotes da curadoria do editor via OPM
' Fonte: https://packages.lazarus-ide.org/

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

' Cada item: Nome|ZipOPM|PastaDestino|LpkMarcador|LpksParaInstalar(; separados)
' LpkMarcador = caminho relativo usado por EnsureOpmZip para achar a raiz do pacote.
' LpksParaInstalar = ordem de --add-package apos extrair.
Dim curadoria(), nCur
nCur = 0
ReDim curadoria(20)

Sub AddCuradoria(spec)
  curadoria(nCur) = spec
  nCur = nCur + 1
End Sub

AddCuradoria "ATFileNotif|ATFileNotif-Lazarus.zip|ATFileNotif|src\atfilenotif_pkg.lpk|src\atfilenotif_pkg.lpk"
AddCuradoria "CmdLine|CmdLine.zip|CmdLine|cmdbox.lpk|cmdbox.lpk"
AddCuradoria "CryptINI|cryptini.zip|CryptINI|cryptini.lpk|cryptini.lpk"
AddCuradoria "CryptoLib|CryptoLib.zip|CryptoLib|src\Packages\FPC\CryptoLib4PascalPackage.lpk|src\Packages\FPC\CryptoLib4PascalPackage.lpk"
AddCuradoria "DCPcrypt|DCPcrypt.zip|DCPcrypt|dcpcrypt_laz.lpk|dcpcrypt.lpk;dcpcrypt_laz.lpk"
AddCuradoria "FPSpreadsheet|FPSpreadsheet.zip|FPSpreadsheet|laz_fpspreadsheet.lpk|laz_fpspreadsheet.lpk;laz_fpspreadsheet_crypto.lpk;laz_fpspreadsheet_dataset.lpk;laz_fpspreadsheet_visual.lpk;laz_fpspreadsheetexport_visual.lpk;laz_fpspreadsheet_visual_dsgn.lpk"
AddCuradoria "HashLib|HashLib.zip|HashLib|src\Packages\FPC\HashLib4PascalPackage.lpk|src\Packages\FPC\HashLib4PascalPackage.lpk"
AddCuradoria "HtmlViewer|HtmlViewer.zip|HtmlViewer|package\FrameViewer09.lpk|package\FrameViewer09.lpk"
AddCuradoria "LazRichView|LazRichView.zip|LazRichView|lazrichview.lpk|lazrichview.lpk"
AddCuradoria "MultithreadProcs|MultithreadProcs.zip|MultithreadProcs|multithreadprocslaz.lpk|multithreadprocslaz.lpk"
AddCuradoria "RichMemo|RichMemo.zip|RichMemo|richmemopackage.lpk|richmemopackage.lpk;ide\richmemo_design.lpk"
AddCuradoria "TDINoteBook|TDINoteBook.zip|TDINoteBook|tdi.lpk|tdi.lpk"
AddCuradoria "UTF8Tools|UTF8Tools.zip|UTF8Tools|utf8tools.lpk|utf8tools.lpk"
AddCuradoria "XMailer|XMailer.zip|XMailer|pkg\xmailerpkg.lpk|pkg\xmailerpkg.lpk"
ReDim Preserve curadoria(nCur - 1)

ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp False
AskWidgetset True
EnsureFpc

Dim i, parts, nome, zipName, destName, markerLpk, installList
Dim destDir, lpkPath, lpks, j, rc, okCount, failCount, skipCount, ts

Log ""
Log "=============================================="
Log "Curadoria do editor (OPM)"
Log "Fonte: " & OPM_BASE_URL
Log "=============================================="
Log "Pacotes que serao baixados/instalados:"
For i = 0 To UBound(curadoria)
  parts = Split(curadoria(i), "|")
  Log "  - " & parts(0) & "  (" & parts(1) & ")"
Next
Log "Total: " & (UBound(curadoria) + 1)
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
  installList = parts(4)
  destDir = PathJoin(gLazarusComponents, destName)

  Log ""
  Log "---------- " & nome & " ----------"
  Log "Zip: " & OPM_BASE_URL & zipName
  Log "Destino: " & destDir

  If Not EnsureOpmZip(zipName, destDir, markerLpk) Then
    Log "ERRO: falha ao obter " & nome & " via OPM."
    failCount = failCount + 1
  Else
    lpks = Split(installList, ";")
    For j = 0 To UBound(lpks)
      lpkPath = PathJoin(destDir, Replace(Trim(lpks(j)), "/", "\"))
      If Not FileExists(lpkPath) Then
        Log "Aviso: lpk ausente: " & lpkPath
        failCount = failCount + 1
      Else
        Log "Instalando: " & lpkPath
        rc = RunLazBuild("--add-package " & Quote(lpkPath))
        If rc <> 0 Then
          Log "Aviso: --add-package falhou (rc=" & rc & "); compilando e usando --add-package-link (runtime)..."
          rc = RunLazBuild(Quote(lpkPath))
          If rc <> 0 Then
            Log "ERRO: falha ao compilar/instalar: " & lpkPath
            failCount = failCount + 1
          Else
            rc = RunLazBuild("--add-package-link " & Quote(lpkPath))
            If rc <> 0 Then
              Log "Aviso: compilou, mas registro (--add-package / --add-package-link) falhou: " & lpkPath
              skipCount = skipCount + 1
            Else
              okCount = okCount + 1
            End If
          End If
        Else
          okCount = okCount + 1
        End If
      End If
    Next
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

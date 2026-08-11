' lpkinstall-acbr.vbs - Instalao de pacotes ACBr no Lazarus (Windows)
' Portado de lpkinstall-acbr.sh
' Autor original: Gladiston Santana
' Licena: MIT

Option Explicit

Sub Include(relativeFile)
  Dim fso, path, stream, content
  Set fso = CreateObject("Scripting.FileSystemObject")
  path = fso.BuildPath(fso.GetParentFolderName(WScript.ScriptFullName), relativeFile)
  If Not fso.FileExists(path) Then
    WScript.Echo "Arquivo no encontrado: " & path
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
InitLog "lpkinstall-acbr.vbs"

Const ACBR_SVN_URL = "https://svn.code.sf.net/p/acbr/code/trunk2"

Dim vacbrPath
Dim frce_sn, lazreport_sn, fpdf_sn, escpos_sn
Dim runtimePackages, lpkFiles, lpkComercio, lpkFinanceiro, lpkFiscal, lpkUltimos
Dim packagesDeps
Dim arquivoStaticpackages, arquivoPackagefiles
Dim rc, i, fullPath, tsStart

Log "----------------------------------------------"
Log " Instalador do ACBr para Windows"
Log " Portado dos scripts Linux (acbr_install_linux)"
Log "----------------------------------------------"

' --- Listas de pacotes (mesmas do script Linux) ---

runtimePackages = Array( _
  "trunk2/Pacotes/Lazarus/synapse/laz_synapse.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrComum/ACBrComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrLibXML2/ACBrLibXML2.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrOpenSSL/ACBrOpenSSL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDiversos/ACBrDiversos.lpk", _
  "trunk2/Pacotes/Lazarus/PCNComum/PCNComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrTXTComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTCP/ACBrTCP.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrIntegrador/ACBr_Integrador.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrDFeComum.lpk" _
)

lpkFiles = Array( _
  "trunk2/Pacotes/Lazarus/synapse/laz_synapse.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrComum/ACBrComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrLibXML2/ACBrLibXML2.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrOpenSSL/ACBrOpenSSL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDiversos/ACBrDiversos.lpk", _
  "trunk2/Pacotes/Lazarus/PCNComum/PCNComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrSerial/ACBrSerial.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrTXTComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTCP/ACBrTCP.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTCP/ACBr_MTER.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTEFD/ACBr_TEFD.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrIntegrador/ACBr_Integrador.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrPIXCD/ACBr_PIXCD.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrDFeComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrDFeReportRL.lpk" _
)

lpkComercio = Array( _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrADRCST/ACBr_ADRCST.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrConvenio115/ACBr_Convenio115.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrDeSTDA/ACBR_DeSTDA.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrEDI/acbr_edi.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrLCDPR/ACBr_LCDPR.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrLFD/ACBr_LFD.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrOFX/acbr_ofx.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrPonto/ACBr_Ponto.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrSEF2/ACBr_SEF2.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrSintegra/ACBr_Sintegra.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrSPED/ACBr_SPED.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrPAF/ACBr_PAF.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrSATWS/ACBr_SATWS.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrSAT/ACBr_SAT.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrSAT/ACBrECFVirtualSAT/acbr_sat_ecfvirtual.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrSAT/Extrato/EscPos/ACBr_SAT_Extrato_ESCPOS.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrSAT/Extrato/FPDF/ACBr_SAT_Extrato_FPDF.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrSAT/Extrato/Fortes/ACBr_SAT_Extrato_Fortes.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrOpenDelivery/ACBr_OpenDelivery.lpk" _
)

lpkFinanceiro = Array( _
  "trunk2/Pacotes/Lazarus/ACBrTXT/ACBrOFX/acbr_ofx.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrBoleto/ACBr_Boleto.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDebitoAutomatico/ACBr_DebitoAutomatico.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrBoleto/FC/FPDF/ACBr_BoletoFC_FPDF.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrBoleto/FC/Fortes/ACBr_BoletoFC_Fortes.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrBoleto/FC/Laz/ACBr_BoletoFC_LazReport.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrPagFor/ACBr_PagFor.lpk" _
)

lpkFiscal = Array( _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrBPe/ACBr_BPe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrCTe/ACBr_CTe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrDFeComum.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrMDFe/ACBr_MDFe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFSe/ACBr_NFSe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFe/ACBr_NFe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrANe/ACBr_ANe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrBPe/DABPE/EscPos/ACBr_BPeDabpeESCPOS.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrBlocoX/ACBr_BlocoX.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrCIOT/ACBr_CIOT.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrCTe/DACTE/Fortes/ACBr_CTe_DACTeRL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrDCe/ACBr_DCe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrDCe/DACE/Fortes/ACBr_DCe_DACERL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrGNRE/ACBr_GNRE.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrGNRE/GNRE/Fortes/ACBr_GNREGuiaRL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrGNRE/GNRE/Laz/ACBr_GNREGuiaLazReport.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrGTIN/ACBr_GTIN.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrMDFe/DAMDFE/Fortes/ACBr_MDFe_DAMDFeRL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNF3e/ACBr_NF3e.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNF3e/DANF3e/EscPos/ACBr_NF3e_DANF3eESCPOS.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNF3e/DANF3e/Fortes/ACBr_NF3e_DANF3ERL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFCom/ACBr_NFCom.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFCom/DANFCom/Fortes/ACBr_NFCom_DANFComRL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFSe/DANFSE/Fortes/ACBr_NFSe_DanfseRL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFSeX/ACBr_NFSeX.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFSeX/DANFSE/FPDF/ACBr_NFSeXDanfseFPDF.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFSeX/DANFSE/Fortes/ACBr_NFSeXDanfseRL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFe/DANFE/NFCe/EscPos/ACBr_NFe_DanfeESCPOS.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFe/DANFE/NFe/FPDF/ACBr_NFe_DanfeFPDF.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFe/DANFE/NFe/Fortes/ACBr_NFe_DanfeRL.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFe/DANFE/NFe/Laz/ACBr_NFe_Danfe_LazReport.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrONE/ACBr_ONE.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrPAFNFCe/ACBr_PAFNFCe.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrReinf/ACBr_Reinf.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBreSocial/ACBre_Social.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrBaaS/ACBrBaaS.lpk", _
  "trunk2/Pacotes/Lazarus/ACBrDFe/ACBrNFe/ACBrECFVirtualNFCe/acbr_nfce_ecfvirtual.lpk" _
)

packagesDeps = Array( _
  "Stax,Stax.lpk", _
  "laz_synapse.lpk,synapse", _
  "pack_powerpdf.lpk, pack_powerpdf" _
)

lpkUltimos = Array()

Function IsRuntimePackage(packagePath)
  Dim p
  For Each p In runtimePackages
    If LCase(packagePath) = LCase(p) Then
      IsRuntimePackage = True
      Exit Function
    End If
  Next
  IsRuntimePackage = False
End Function

Function IsReportPackage(packagePath)
  Dim p
  p = LCase(Replace(packagePath, "\", "/"))
  If InStr(p, "/escpos/") > 0 Then IsReportPackage = True: Exit Function
  If InStr(p, "/fpdf/") > 0 Then IsReportPackage = True: Exit Function
  If InStr(p, "/laz/") > 0 Then IsReportPackage = True: Exit Function
  If InStr(p, "/fortes/") > 0 Then IsReportPackage = True: Exit Function
  If InStr(p, "/fast/") > 0 Then IsReportPackage = True: Exit Function
  If InStr(1, p, "acbrdfereportrl", 1) > 0 Then IsReportPackage = True: Exit Function
  IsReportPackage = False
End Function

Function AcbrPackagePath(packageRel)
  Dim p
  p = packageRel
  If Left(LCase(p), 7) = "trunk2/" Or Left(LCase(p), 7) = "trunk2\" Then
    p = Mid(p, 8)
  End If
  p = Replace(p, "/", "\")
  AcbrPackagePath = PathJoin(vacbrPath, p)
End Function

Function ArrayAppend(arr, items)
  Dim result(), n, i, startN
  On Error Resume Next
  n = UBound(arr) + 1
  If Err.Number <> 0 Then n = 0: Err.Clear
  On Error GoTo 0
  If n < 0 Then n = 0
  startN = n
  ReDim result(startN + UBound(items))
  For i = 0 To startN - 1
    result(i) = arr(i)
  Next
  For i = 0 To UBound(items)
    result(startN + i) = items(i)
  Next
  ArrayAppend = result
End Function

Function CheckAcbrStructure(path)
  CheckAcbrStructure = FileExists(PathJoin(path, "Pacotes\Lazarus\ACBrComum\ACBrComum.lpk"))
End Function

Sub MigrateOldAcbrLayout()
  Dim oldTrunk, tempPath, backupPath
  oldTrunk = PathJoin(vacbrPath, "trunk2")
  If Not FolderExists(PathJoin(oldTrunk, ".svn")) Then Exit Sub
  If FolderExists(PathJoin(vacbrPath, ".svn")) Then Exit Sub

  Log "Detectei estrutura antiga do ACBr em: " & oldTrunk
  tempPath = vacbrPath & ".tmp-trunk2"
  backupPath = vacbrPath & ".layout-antigo-" & Replace(Replace(Replace(Now, "/", ""), ":", ""), " ", "")

  gFSO.MoveFolder oldTrunk, tempPath
  On Error Resume Next
  gFSO.DeleteFolder vacbrPath, False
  If Err.Number <> 0 Then
    Err.Clear
    gFSO.MoveFolder vacbrPath, backupPath
    Log "Contedo anterior preservado em: " & backupPath
  End If
  On Error GoTo 0
  gFSO.MoveFolder tempPath, vacbrPath
End Sub

Sub EnsureAcbrRepo()
  Dim tentativa, maxTentativas, okSvn
  MigrateOldAcbrLayout

  If FolderExists(vacbrPath) Or FileExists(vacbrPath) Then
    okSvn = (RunCmdHidden("svn info " & Quote(vacbrPath) & " >nul 2>nul") = 0)
    If Not okSvn And Not FolderExists(PathJoin(vacbrPath, ".svn")) Then
      Fail "J existe pasta ACBr, mas no  working copy SVN vlida:" & vbCrLf & "  " & vacbrPath
    End If
  End If

  maxTentativas = 3
  For tentativa = 1 To maxTentativas
    If Not FolderExists(PathJoin(vacbrPath, ".svn")) Then
      Log "ACBr no encontrado. Baixando via SVN em: " & vacbrPath
      RunCmd "svn checkout " & Quote(ACBR_SVN_URL) & " " & Quote(vacbrPath)
    Else
      Log "Atualizando ACBr via SVN em: " & vacbrPath
      RunCmdHidden "svn cleanup " & Quote(vacbrPath)
      RunCmd "svn update --accept theirs-full " & Quote(vacbrPath)
    End If
    If CheckAcbrStructure(vacbrPath) Then Exit Sub
    Log "Estrutura do ACBr incompleta aps tentativa " & tentativa & "/" & maxTentativas
    If FolderExists(PathJoin(vacbrPath, ".svn")) Then RunCmdHidden "svn cleanup " & Quote(vacbrPath)
  Next

  If Not CheckAcbrStructure(vacbrPath) Then
    Fail "Estrutura do ACBr invlida. Esperado: " & PathJoin(vacbrPath, "Pacotes\Lazarus\ACBrComum\ACBrComum.lpk")
  End If
End Sub

Function ConfigureLazarusPackageFiles()
  If gPcpDir = "" Then gPcpDir = PathJoin(gShell.ExpandEnvironmentStrings("%LOCALAPPDATA%"), "lazarus")
  arquivoStaticpackages = PathJoin(gPcpDir, "staticpackages.inc")
  arquivoPackagefiles = PathJoin(gPcpDir, "packagefiles.xml")
  If Not FileExists(arquivoStaticpackages) Then
    Log "Arquivo " & arquivoStaticpackages & " no encontrado."
    Log "O Lazarus parece no ter sido iniciado ou configurado ainda."
    ConfigureLazarusPackageFiles = False
    Exit Function
  End If
  ConfigureLazarusPackageFiles = True
End Function

Function CheckInstalled(listaCsv)
  Dim parts, p, contentStatic, contentPkg
  contentStatic = ""
  contentPkg = ""
  If FileExists(arquivoStaticpackages) Then contentStatic = LCase(gFSO.OpenTextFile(arquivoStaticpackages, 1).ReadAll)
  If FileExists(arquivoPackagefiles) Then contentPkg = LCase(gFSO.OpenTextFile(arquivoPackagefiles, 1).ReadAll)
  parts = Split(listaCsv, ",")
  For Each p In parts
    p = LCase(Trim(p))
    If p <> "" Then
      If InStr(contentStatic, p) > 0 Or InStr(contentPkg, p) > 0 Then
        CheckInstalled = True
        Exit Function
      End If
    End If
  Next
  CheckInstalled = False
End Function

Sub PrecheckAcbrDependencies()
  Dim pacote, missingCount
  missingCount = 0
  Log "Verificando dependncias antes de baixar/atualizar o ACBr..."
  If Not ConfigureLazarusPackageFiles() Then
    If Not AskYesNo("Deseja continuar mesmo assim e baixar/atualizar o ACBr", False) Then
      Fail "Instalao cancelada antes do download/update do ACBr."
    End If
    Exit Sub
  End If
  For Each pacote In packagesDeps
    If Not CheckInstalled(pacote) Then
      missingCount = missingCount + 1
      Log "Aviso: pacote no encontrado previamente no Lazarus: " & pacote
    End If
  Next
  If missingCount > 0 Then
    Log "Conferncia em:"
    Log "  " & arquivoStaticpackages
    Log "  " & arquivoPackagefiles
    If Not AskYesNo("Deseja continuar mesmo assim e baixar/atualizar o ACBr", False) Then
      Fail "Instalao cancelada antes do download/update do ACBr."
    End If
  Else
    Log "Dependncias base encontradas antes do download/update do ACBr."
  End If
End Sub

Function WantReportInstall(fullPkg)
  Dim p
  p = LCase(Replace(fullPkg, "\", "/"))
  If InStr(p, "/fortes/") > 0 And Not frce_sn Then WantReportInstall = False: Exit Function
  If InStr(p, "/laz/") > 0 And Not lazreport_sn Then WantReportInstall = False: Exit Function
  If InStr(p, "/fpdf/") > 0 And Not fpdf_sn Then WantReportInstall = False: Exit Function
  If InStr(p, "/escpos/") > 0 And Not escpos_sn Then WantReportInstall = False: Exit Function
  WantReportInstall = True
End Function

' ===================== fluxo principal =====================

EnsureSvn
ResolveLazarus GetArgOrEmpty(0)
CheckLazarusClosed
SetupPcp True

vacbrPath = PathJoin(gLazarusComponents, "acbr")
PrecheckAcbrDependencies
EnsureAcbrRepo
CleanComponentBuildArtifacts "ACBr", gLazarusComponents, vacbrPath, Array("Lib")
Log "ACBr detectado em: " & vacbrPath

tsStart = FileTimestamp(gLazBin)

Log ""
Log "---------------  COMERCIO  ---------------"
If AskYesNo("Incluir componentes de comrcio", True) Then
  Log "Adicionado: Comercio"
  lpkFiles = ArrayAppend(lpkFiles, lpkComercio)
End If

Log "--------------  FINANCEIRO  --------------"
If AskYesNo("Incluir componentes financeiros", True) Then
  Log "Adicionado: Financeiro"
  lpkFiles = ArrayAppend(lpkFiles, lpkFinanceiro)
End If

Log "----------------  FISCAL  ----------------"
If AskYesNo("Incluir componentes fiscais", True) Then
  Log "Adicionado: Fiscal"
  lpkFiles = ArrayAppend(lpkFiles, lpkFiscal)
End If

Log "------------  FORTES REPORT  -------------"
frce_sn = AskYesNo("Incluir formulrios/impressos FortesReport CE", True)
If frce_sn Then
  Log "Suporte Fortes-CE requerido"
  packagesDeps = ArrayAppend(packagesDeps, Array("frce"))
End If

Log "---------------  LAZREPORT  --------------"
lazreport_sn = AskYesNo("Incluir formulrios/impressos LazReport", True)
If lazreport_sn Then
  Log "Suporte LazReport requerido"
  packagesDeps = ArrayAppend(packagesDeps, Array("lazfpreportdesign"))
End If

Log "-----------------  FPDF  -----------------"
fpdf_sn = AskYesNo("Incluir formulrios/impressos FPDF", True)

Log "-----------  MATRICIAL ESC-POS  ----------"
escpos_sn = AskYesNo("Incluir suporte EscPos (matricial)", True)

AskWidgetset True

' No Windows, windres j vem com o FPC  no precisa mingw-w64
Log "Nota Windows: windres costuma j estar disponvel com o FPC; etapa mingw-w64 do Linux foi omitida."

Log "Iniciando instalao..."
Log "Verificando se todos os pacotes .lpk existem..."

Dim ultimos(), uCount
uCount = 0
ReDim ultimos(UBound(lpkFiles))

For i = 0 To UBound(lpkFiles)
  fullPath = AcbrPackagePath(lpkFiles(i))
  If FileExists(fullPath) Then
    If IsReportPackage(fullPath) Then
      ultimos(uCount) = fullPath
      uCount = uCount + 1
    End If
  Else
    Fail "Pacote no encontrado: " & fullPath
  End If
Next
If uCount > 0 Then
  ReDim Preserve ultimos(uCount - 1)
Else
  ReDim ultimos(-1)
End If
Log "Todos os pacotes .lpk foram encontrados com sucesso."

Log "Compilando pacotes de runtime..."
For i = 0 To UBound(runtimePackages)
  fullPath = AcbrPackagePath(runtimePackages(i))
  Log "  Compilando: " & fullPath
  rc = RunLazBuild(Quote(fullPath))
  If rc <> 0 Then Fail "Falha ao compilar runtime: " & fullPath
Next
Log "Pacotes de runtime compilados com sucesso."

Log "Compilando pacotes (exceto relatrios)..."
For i = 0 To UBound(lpkFiles)
  fullPath = AcbrPackagePath(lpkFiles(i))
  If Not IsReportPackage(fullPath) Then
    Log "  Compilando: " & fullPath
    rc = RunLazBuild(Quote(fullPath))
    If rc <> 0 Then Fail "Erro ao compilar: " & fullPath
  End If
Next
Log "Pacotes compilados com sucesso."

Log "Instalando pacotes (exceto runtime/relatrios)..."
For i = 0 To UBound(lpkFiles)
  fullPath = AcbrPackagePath(lpkFiles(i))
  If IsRuntimePackage(lpkFiles(i)) Then
    Log "  Ignorando runtime: " & fullPath
  ElseIf IsReportPackage(fullPath) Then
    Log "  Ignorando relatrio (fase posterior): " & fullPath
  Else
    Log "  Instalando: " & fullPath
    rc = RunLazBuild("--add-package " & Quote(fullPath))
    If rc <> 0 Then Fail "Erro ao instalar: " & fullPath
  End If
Next
Log "Pacotes instalados com sucesso."

Log "Instalando pacotes finais (relatrios)..."
If uCount > 0 Then
  For i = 0 To UBound(ultimos)
    fullPath = ultimos(i)
    If WantReportInstall(fullPath) Then
      Log "  Instalando: " & fullPath
      rc = RunLazBuild("--add-package " & Quote(fullPath))
      If rc <> 0 Then Fail "Erro ao instalar: " & fullPath
    Else
      Log "  Ignorando: " & fullPath
    End If
  Next
End If

Log "Recompilando o Lazarus IDE..."
rc = RunLazBuild("--build-ide= --build-mode=""Normal IDE""")
If rc <> 0 Then Fail "Erro na recompilao da IDE."
AssertIdeRebuilt tsStart

Log "=============================================="
Log "Concludo. Abra o Lazarus e confira os pacotes ACBr na paleta."
Log "=============================================="

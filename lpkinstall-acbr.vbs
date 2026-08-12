' lpkinstall-acbr.vbs - Instalacao de pacotes ACBr no Lazarus (Windows)
' Portado de lpkinstall-acbr.sh
' Autor original: Gladiston Santana
' Licena: MIT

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
InitLog "lpkinstall-acbr.vbs"

Const ACBR_SVN_URL = "https://svn.code.sf.net/p/acbr/code/trunk2"
Const ACBR_SVN_URL_ALT = "svn://svn.code.sf.net/p/acbr/code/trunk2"
' Mirror Git se o SVN falhar
Const ACBR_GIT_URL = "https://github.com/MirrorProjetoACBr/ACBr.git"

Dim vacbrPath
Dim frce_sn, lazreport_sn, fpdf_sn, escpos_sn
Dim runtimePackages, lpkFiles, lpkComercio, lpkFinanceiro, lpkFiscal, lpkUltimos
Dim packagesDeps
Dim arquivoStaticpackages, arquivoPackagefiles
Dim rc, i, fullPath, tsStart
Dim acbrUpdateWanted
Dim wantComercio, wantFinanceiro, wantFiscal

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

' Retorna "svn", "git" ou "" conforme metadados do repositorio local.
Function DetectAcbrRepoKind()
  Dim okSvn
  DetectAcbrRepoKind = ""
  If Not FolderExists(vacbrPath) Then Exit Function
  If FolderExists(PathJoin(vacbrPath, ".svn")) Then
    DetectAcbrRepoKind = "svn"
    Exit Function
  End If
  If FindSlikSvn() <> "" Then
    EnsureSvn
    okSvn = (RunCmdHidden(SvnCmd("info " & Quote(vacbrPath) & " >nul 2>nul")) = 0)
    If okSvn Then
      DetectAcbrRepoKind = "svn"
      Exit Function
    End If
  End If
  If FolderExists(PathJoin(vacbrPath, ".git")) Then DetectAcbrRepoKind = "git"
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
  Dim tentativa, maxTentativas, okSvn, okGit
  MigrateOldAcbrLayout

  If FolderExists(vacbrPath) Or FileExists(vacbrPath) Then
    okSvn = FolderExists(PathJoin(vacbrPath, ".svn"))
    If Not okSvn And FindSlikSvn() <> "" Then
      EnsureSvn
      okSvn = (RunCmdHidden(SvnCmd("info " & Quote(vacbrPath) & " >nul 2>nul")) = 0)
    End If
    okGit = FolderExists(PathJoin(vacbrPath, ".git"))
    If CheckAcbrStructure(vacbrPath) And (okSvn Or okGit) Then
      Log "ACBr ja encontrado em: " & vacbrPath
      If acbrUpdateWanted Then
        If okSvn Then
          Log "Atualizando ACBr via SVN em: " & vacbrPath
          EnsureSvn
          RunCmdHidden SvnCmd("cleanup " & Quote(vacbrPath))
          RunCmd SvnCmd("update --accept theirs-full " & Quote(vacbrPath))
        Else
          Log "Atualizando ACBr via Git em: " & vacbrPath
          RunCmd "git -C " & Quote(vacbrPath) & " pull --ff-only"
        End If
      Else
        Log "Mantendo ACBr local sem atualizar."
      End If
      If CheckAcbrStructure(vacbrPath) Then Exit Sub
    End If
    If Not okSvn And Not okGit And Not CheckAcbrStructure(vacbrPath) Then
      Fail "Ja existe pasta ACBr, mas nao e SVN/Git valido:" & vbCrLf & "  " & vacbrPath
    End If
    If CheckAcbrStructure(vacbrPath) Then
      Log "ACBr local valido em: " & vacbrPath & " (sem metadados SVN/Git para atualizar)"
      Exit Sub
    End If
  End If

  ' Preferir SVN oficial; mirror Git se o SVN falhar
  maxTentativas = 2
  For tentativa = 1 To maxTentativas
    If Not FolderExists(PathJoin(vacbrPath, ".svn")) And Not FolderExists(PathJoin(vacbrPath, ".git")) Then
      Log "ACBr nao encontrado. Checkout SVN (" & tentativa & "/" & maxTentativas & ")..."
      If FolderExists(vacbrPath) Then
        On Error Resume Next
        gFSO.DeleteFolder vacbrPath, True
        On Error GoTo 0
      End If
      EnsureSvn
      rc = RunCmd(SvnCmd("checkout " & Quote(ACBR_SVN_URL) & " " & Quote(vacbrPath)))
      If rc <> 0 Then
        Log "Checkout HTTPS falhou; tentando svn://"
        rc = RunCmd(SvnCmd("checkout " & Quote(ACBR_SVN_URL_ALT) & " " & Quote(vacbrPath)))
      End If
      If CheckAcbrStructure(vacbrPath) Then
        Log "ACBr obtido via SVN: " & ACBR_SVN_URL
        Exit Sub
      End If

      Log "SVN incompleto/falhou. Tentando mirror Git MirrorProjetoACBr..."
      If FolderExists(vacbrPath) Then
        On Error Resume Next
        gFSO.DeleteFolder vacbrPath, True
        On Error GoTo 0
      End If
      EnsureGit
      rc = RunCmd("git clone --depth 1 --single-branch " & Quote(ACBR_GIT_URL) & " " & Quote(vacbrPath))
      If FolderExists(PathJoin(vacbrPath, ".git")) Then
        RunCmdHidden "git -C " & Quote(vacbrPath) & " config core.longpaths true"
      End If
      If CheckAcbrStructure(vacbrPath) Then
        Log "ACBr obtido via Git: " & ACBR_GIT_URL
        Exit Sub
      End If
    ElseIf FolderExists(PathJoin(vacbrPath, ".svn")) Then
      Log "ACBr incompleto com .svn; atualizando via SVN em: " & vacbrPath
      EnsureSvn
      RunCmdHidden SvnCmd("cleanup " & Quote(vacbrPath))
      RunCmd SvnCmd("update --accept theirs-full " & Quote(vacbrPath))
    Else
      Log "ACBr incompleto com .git; atualizando via Git em: " & vacbrPath
      RunCmd "git -C " & Quote(vacbrPath) & " pull --ff-only"
    End If
    If CheckAcbrStructure(vacbrPath) Then Exit Sub
    Log "Estrutura do ACBr incompleta apos tentativa " & tentativa & "/" & maxTentativas
  Next

  If Not CheckAcbrStructure(vacbrPath) Then
    Fail "Estrutura do ACBr invalida. Esperado: " & PathJoin(vacbrPath, "Pacotes\Lazarus\ACBrComum\ACBrComum.lpk")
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
  Log "Verificando dependencias antes de baixar/atualizar o ACBr..."
  If Not ConfigureLazarusPackageFiles() Then
    If Not AskYesNo("Deseja continuar mesmo assim e baixar/atualizar o ACBr?", gAutoMode) Then
      Fail "Instalacao cancelada antes do download/update do ACBr."
    End If
    Exit Sub
  End If
  For Each pacote In packagesDeps
    If Not CheckInstalled(pacote) Then
      missingCount = missingCount + 1
      Log "Aviso: pacote nao encontrado previamente no Lazarus: " & pacote
    End If
  Next
  If missingCount > 0 Then
    Log "Conferncia em:"
    Log "  " & arquivoStaticpackages
    Log "  " & arquivoPackagefiles
    If Not AskYesNo("Deseja continuar mesmo assim e baixar/atualizar o ACBr?", gAutoMode) Then
      Fail "Instalacao cancelada antes do download/update do ACBr."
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

If FindSlikSvn() = "" And Not CommandExists("git.exe") And Not CommandExists("git") _
   And Not CommandExists("winget.exe") And Not CommandExists("winget") Then
  Fail "Precisa de SlikSVN, Git (mirror MirrorProjetoACBr) ou winget para instalar o Slik Subversion."
End If
ResolveLazarus GetLazarusArg()
CheckLazarusClosed
SetupPcp True

vacbrPath = PathJoin(gLazarusComponents, "acbr")
acbrUpdateWanted = False

Log ""
Log "=============================================="
Log "Perguntas iniciais (depois disso nao havera novas perguntas)"
Log "=============================================="

Log "---------------  COMERCIO  ---------------"
wantComercio = AskYesNo("Incluir componentes de comercio", True)

Log "--------------  FINANCEIRO  --------------"
wantFinanceiro = AskYesNo("Incluir componentes financeiros", True)

Log "----------------  FISCAL  ----------------"
wantFiscal = AskYesNo("Incluir componentes fiscais", True)

Log "------------  FORTES REPORT  -------------"
frce_sn = AskYesNo("Incluir formularios/impressos FortesReport CE", True)

Log "---------------  LAZREPORT  --------------"
lazreport_sn = AskYesNo("Incluir formularios/impressos LazReport", True)

Log "-----------------  FPDF  -----------------"
fpdf_sn = AskYesNo("Incluir formularios/impressos FPDF", True)

Log "-----------  MATRICIAL ESC-POS  ----------"
escpos_sn = AskYesNo("Incluir suporte EscPos (matricial)?", False)

AskWidgetset True

' Atualizacao do ACBr (se a pasta ja existir)
Dim repoKind
repoKind = ""
If FolderExists(vacbrPath) And CheckAcbrStructure(vacbrPath) Then
  repoKind = DetectAcbrRepoKind()
  Log "------------  ACBR LOCAL  ------------"
  Log "ACBr ja encontrado em: " & vacbrPath
  If repoKind = "svn" Then
    Log "Repositorio: SVN"
    acbrUpdateWanted = AskYesNo("Deseja atualizar o ACBr via SVN antes de instalar?", True)
  ElseIf repoKind = "git" Then
    Log "Repositorio: Git"
    acbrUpdateWanted = AskYesNo("Deseja atualizar o ACBr via Git antes de instalar?", True)
  Else
    Log "Pasta local sem .svn/.git; nao havera atualizacao remota."
    acbrUpdateWanted = False
  End If
Else
  Log "------------  ACBR  ------------"
  Log "ACBr ainda nao esta em: " & vacbrPath
  Log "Apos confirmar, sera feito checkout (SVN; fallback Git)."
  acbrUpdateWanted = True
End If

PrecheckAcbrDependencies

Log ""
Log "=============================================="
Log "Resumo das opcoes"
Log "=============================================="
Log "Comercio     : " & CStr(wantComercio)
Log "Financeiro   : " & CStr(wantFinanceiro)
Log "Fiscal       : " & CStr(wantFiscal)
Log "Fortes CE    : " & CStr(frce_sn)
Log "LazReport    : " & CStr(lazreport_sn)
Log "FPDF         : " & CStr(fpdf_sn)
Log "EscPos       : " & CStr(escpos_sn)
Log "Widgetset    : " & Replace(gWidgetsetArg, "--widgetset=", "")
If FolderExists(vacbrPath) And CheckAcbrStructure(vacbrPath) Then
  If acbrUpdateWanted Then
    Log "ACBr local   : atualizar (" & repoKind & ")"
  Else
    Log "ACBr local   : manter sem atualizar"
  End If
Else
  Log "ACBr local   : baixar (SVN/Git)"
End If
Log "=============================================="

If Not AskYesNo("Confirmar e iniciar download/instalacao (sem mais perguntas)?", True) Then
  Fail "Instalacao cancelada pelo usuario."
End If

' Aplica escolhas (sem novas perguntas)
If wantComercio Then
  Log "Adicionado: Comercio"
  lpkFiles = ArrayAppend(lpkFiles, lpkComercio)
End If
If wantFinanceiro Then
  Log "Adicionado: Financeiro"
  lpkFiles = ArrayAppend(lpkFiles, lpkFinanceiro)
End If
If wantFiscal Then
  Log "Adicionado: Fiscal"
  lpkFiles = ArrayAppend(lpkFiles, lpkFiscal)
End If
If frce_sn Then
  Log "Suporte Fortes-CE requerido"
  packagesDeps = ArrayAppend(packagesDeps, Array("frce"))
End If
If lazreport_sn Then
  Log "Suporte LazReport requerido"
  packagesDeps = ArrayAppend(packagesDeps, Array("lazfpreportdesign"))
End If

Log "Nota Windows: windres costuma j estar disponivel com o FPC; etapa mingw-w64 do Linux foi omitida."
Log "Iniciando download/atualizacao e instalacao..."

EnsureAcbrRepo
CleanComponentBuildArtifacts "ACBr", gLazarusComponents, vacbrPath, Array("Lib")
Log "ACBr detectado em: " & vacbrPath

tsStart = FileTimestamp(gLazBin)

Log "Verificando pacotes .lpk..."

Dim ultimos(), uCount, kept(), keptCount, missingCount
uCount = 0
keptCount = 0
missingCount = 0
ReDim ultimos(UBound(lpkFiles))
ReDim kept(UBound(lpkFiles))

For i = 0 To UBound(lpkFiles)
  fullPath = AcbrPackagePath(lpkFiles(i))
  If FileExists(fullPath) Then
    kept(keptCount) = lpkFiles(i)
    keptCount = keptCount + 1
    If IsReportPackage(fullPath) Then
      ultimos(uCount) = fullPath
      uCount = uCount + 1
    End If
  Else
    missingCount = missingCount + 1
    Log "Aviso: pacote ausente (ignorado): " & fullPath
  End If
Next
If keptCount = 0 Then Fail "Nenhum pacote .lpk do ACBr foi encontrado."
ReDim Preserve kept(keptCount - 1)
lpkFiles = kept
If uCount > 0 Then
  ReDim Preserve ultimos(uCount - 1)
Else
  ReDim ultimos(-1)
End If
Log "Pacotes prontos: " & keptCount & " (ausentes ignorados: " & missingCount & ")"

' Filtra runtime ausentes
Dim rtKept(), rtCount
rtCount = 0
ReDim rtKept(UBound(runtimePackages))
For i = 0 To UBound(runtimePackages)
  fullPath = AcbrPackagePath(runtimePackages(i))
  If FileExists(fullPath) Then
    rtKept(rtCount) = runtimePackages(i)
    rtCount = rtCount + 1
  Else
    Log "Aviso: runtime ausente (ignorado): " & fullPath
  End If
Next
If rtCount = 0 Then Fail "Nenhum pacote runtime do ACBr foi encontrado."
ReDim Preserve rtKept(rtCount - 1)
runtimePackages = rtKept
Log "Compilando pacotes de runtime..."
For i = 0 To UBound(runtimePackages)
  fullPath = AcbrPackagePath(runtimePackages(i))
  Log "  Compilando: " & fullPath
  rc = RunLazBuild(Quote(fullPath))
  If rc <> 0 Then Fail "Falha ao compilar runtime: " & fullPath
  ' Runtime-only nao aceita --add-package; registra via link.
  ' Synapse vem do proprio ACBr (synalist).
  rc = RunLazBuild("--add-package-link " & Quote(fullPath))
  If rc <> 0 Then Log "Aviso: --add-package-link falhou para " & fullPath
Next
Log "Pacotes de runtime compilados com sucesso."

Log "Compilando pacotes (exceto relatorios)..."
For i = 0 To UBound(lpkFiles)
  fullPath = AcbrPackagePath(lpkFiles(i))
  If Not IsReportPackage(fullPath) Then
    Log "  Compilando: " & fullPath
    rc = RunLazBuild(Quote(fullPath))
    If rc <> 0 Then Fail "Erro ao compilar: " & fullPath
  End If
Next
Log "Pacotes compilados com sucesso."

Log "Instalando pacotes (exceto runtime/relatorios)..."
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

Log "Instalando pacotes finais (relatorios)..."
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
rc = RunLazBuild("--build-ide=")
If rc <> 0 Then Fail "Erro na recompilao da IDE."
AssertIdeRebuilt tsStart

Log "=============================================="
Log "Concluido. Abra o Lazarus e confira os pacotes ACBr na paleta."
Log "=============================================="
FinishOk

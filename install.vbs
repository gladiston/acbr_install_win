' install.vbs - Menu de instalacao de pacotes Lazarus para ACBr (Windows)
' Uso: cscript //nologo install.vbs
'      ou duplo clique em install.bat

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

Sub RunInstaller(scriptName)
  Dim path, rc
  path = PathJoin(gScriptDir, scriptName)
  If Not FileExists(path) Then
    Log "Erro: script nao encontrado: " & path
    Exit Sub
  End If
  Log ""
  Log "Executando: " & scriptName
  Log "=============================================="
  rc = gShell.Run("cscript.exe //nologo " & Quote(path), 1, True)
  If rc <> 0 Then
    Log "Aviso: " & scriptName & " terminou com codigo " & rc
    Log "A janela do instalador permanece aberta em caso de erro para voce ler a mensagem."
  End If
End Sub

Sub InstallAll()
  RunInstaller "lpkinstall-builtin.vbs"
  RunInstaller "lpkinstall-curadoria.vbs"
  RunInstaller "lpkinstall-zeos.vbs"
  RunInstaller "lpkinstall-frce.vbs"
  RunInstaller "lpkinstall-stax.vbs"
  RunInstaller "lpkinstall-powerpdf.vbs"
  RunInstaller "lpkinstall-acbr.vbs"
End Sub

Dim opcao
Do
  Log ""
  Log "=============================================="
  Log "Menu de instalacao de pacotes do Lazarus (Windows)"
  Log "=============================================="
  Log "1. Instalar os pacotes basicos"
  Log "2. Instalar o Zeos (banco de dados)"
  Log "3. Instalar o Fortes Community Edition (relatorios)"
  Log "4. Instalar o Stax"
  Log "5. Instalar o PowerPDF"
  Log "6. Instalar o ACBr (inclui Synapse embutido; depende das demais opcoes acima)"
  Log "7. Instalar pacotes selecionados pelo curador"
  Log "8. Instalar tudo"
  Log ""
  Log "9. Instalar Docking"
  Log "A. Reperguntar docking no proximo start do Lazarus"
  Log "B. Download do lazIdeExportSettings"
  Log "C. Ajustes do curador na IDE"
  Log "X. Sair"
  Log "=============================================="
  opcao = Ask("Escolha uma opcao: ", "")

  Select Case LCase(opcao)
    Case "1": RunInstaller "lpkinstall-builtin.vbs"
    Case "2": RunInstaller "lpkinstall-zeos.vbs"
    Case "3": RunInstaller "lpkinstall-frce.vbs"
    Case "4": RunInstaller "lpkinstall-stax.vbs"
    Case "5": RunInstaller "lpkinstall-powerpdf.vbs"
    Case "6": RunInstaller "lpkinstall-acbr.vbs"
    Case "7": RunInstaller "lpkinstall-curadoria.vbs"
    Case "8": InstallAll
    Case "9": RunInstaller "lpkinstall-docking.vbs"
    Case "a": RunInstaller "lpkinstall-redockask.vbs"
    Case "b": RunInstaller "download-lazideexportsettings.vbs"
    Case "c": RunInstaller "lpkinstall-ideajustes.vbs"
    Case "x"
      Log "Saindo."
      ExitScript 0
    Case Else
      Log "Opcao invalida."
  End Select
Loop

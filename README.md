# Instaladores de Pacotes Lazarus para ACBr no Windows

Este repositório reúne scripts para preparar uma instalação do Lazarus no Windows com pacotes usados em projetos ACBr. A ideia é automatizar o trabalho repetitivo de baixar bibliotecas, compilar pacotes `.lpk`, registrar pacotes de design-time e recompilar a IDE Lazarus ao final de cada etapa.

Esse projeto foi portado para Windows a partir do repositório:
[https://github.com/gladiston/acbr_install_linux.git](https://github.com/gladiston/acbr_install_linux.git)

O script principal é o `install.vbs` (ou `install.bat`), que abre um menu para instalar os pacotes básicos do Lazarus e bibliotecas auxiliares como Zeos, FortesReport-CE, fpStax, PowerPDF, Synapse e ACBr.

## Objetivo

Estes scripts foram criados para facilitar a montagem de um ambiente Lazarus/FPC voltado a desenvolvimento com ACBr no Windows, especialmente ambientes instalados com `fpcupdeluxe` ou o Lazarus em `C:\lazarus`.

Eles ajudam a:

- localizar a instalação do Lazarus e o executável `lazbuild.exe`;
- baixar ou atualizar bibliotecas externas via Git ou SVN;
- compilar pacotes de runtime;
- instalar pacotes de design-time na IDE;
- recompilar o Lazarus para atualizar a paleta de componentes;
- evitar a execução com a IDE Lazarus aberta, reduzindo risco de conflito durante a recompilação.

## Pacotes atendidos

| Script | Função |
|--------|--------|
| `lpkinstall-builtin.vbs` | Pacotes nativos (LazReport, FPReport, OPM, docking opcional) |
| `lpkinstall-zeos.vbs` | ZeosLib (git) |
| `lpkinstall-frce.vbs` | FortesReport-CE (git) |
| `lpkinstall-stax.vbs` | fpStax (git) |
| `lpkinstall-powerpdf.vbs` | PowerPDF (svn / Lazarus CCR) |
| `lpkinstall-synapse.vbs` | Synapse runtime (git) |
| `lpkinstall-acbr.vbs` | ACBr (svn) + grupos comércio/financeiro/fiscal/relatórios |

Funções compartilhadas ficam em `lpkinstall-common.vbs`.

## Requisitos

- Windows com `cscript` (incluido no sistema).
- Lazarus/FPC ja instalados (`lazbuild.exe` na pasta do Lazarus).
- IDE Lazarus **fechada** antes de executar.
- [Git for Windows](https://git-scm.com/download/win) no PATH (Zeos, Fortes, Stax, Synapse, ACBr).
- [Slik Subversion](https://sliksvn.com/download/) 1.14.x no PATH (opcional; so usado como fallback). Se ausente, o script tenta `winget install --id Slik.Subversion`.

## Fontes de download

| Pacote | Fonte principal | Fallback |
|--------|-----------------|----------|
| ACBr | Git `https://github.com/MirrorProjetoACBr/ACBr.git` | SVN SourceForge (SlikSVN) |
| PowerPDF | Tarball SourceForge (`powerpdf_0.9.17_...tar.gz`) | SVN Lazarus CCR |
| Demais | GitHub (git clone/pull) | — |

## Detecção do Lazarus

A primeira etapa de cada instalador é achar o Lazarus. Ordem típica:

1. Caminho passado na linha de comando (se houver)
2. `C:\lazarus`
3. `%USERPROFILE%\lazarus`
4. `C:\fpcupdeluxe\lazarus` e `%USERPROFILE%\fpcupdeluxe\lazarus`
5. `%ProgramFiles%\Lazarus`
6. Se nada servir, **pede que você informe** a pasta que contém `lazbuild.exe`

Para forçar o caminho:

```bat
cscript //nologo lpkinstall-acbr.vbs C:\lazarus
cscript //nologo lpkinstall-zeos.vbs D:\dev\lazarus
```

O diretório de configuração (`--pcp`) é perguntado no instalador do ACBr. Em instalações fpcupdeluxe costuma ser a pasta `config_lazarus` ao lado do Lazarus. No Lazarus “clássico” do Windows o padrão é `%LOCALAPPDATA%\lazarus`.

No Windows o widgetset sugerido é `win32` (não gtk/qt do Linux).

## Como usar

Clone o repositório:

```bat
git clone https://github.com/gladiston/acbr_install_win.git
cd acbr_install_win
install.bat
```

Ou:

```bat
cscript //nologo install.vbs
```

Menu:

1. Pacotes básicos
2. Zeos
3. Fortes CE
4. Stax
5. PowerPDF
6. Synapse
7. ACBr
8. Instalar tudo (nessa ordem)
X. Sair

A instalação completa segue a ordem de dependências antes do ACBr.

## Diferenças em relação ao Linux

- Scripts em **VBScript** (manutenção próxima ao fluxo bash original).
- Sem `apt`/`sudo`/`mingw-w64`: no Windows o `windres` já costuma vir com o FPC.
- Processos da IDE verificados via WMI (`lazarus.exe` / `startlazarus.exe`).
- Repositórios ainda vão para `<lazarus>\components\...` (ACBr em `components\acbr`).
- Mensagens dos `.vbs` usam português **sem acentos** (ASCII), para evitar problemas de encoding do `cscript`.
- Arquivos `.vbs` devem permanecer em ANSI/Windows-1252 (ou ASCII).

## Observações

- Não execute com a IDE aberta.
- Confira Git e SVN no PATH antes do menu “Instalar tudo”.
- Ao final, abra o Lazarus e verifique a paleta de componentes.

## Licença

MIT — veja `LICENSE`.

## Autor

Gladiston Santana <gladiston.santana[at]gmail[dot]com>

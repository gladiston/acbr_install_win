# Instaladores de Pacotes Lazarus para ACBr no Windows

Este repositório reúne scripts para preparar uma instalação do Lazarus no Linux com pacotes usados em projetos ACBr. A ideia é automatizar o trabalho repetitivo de baixar bibliotecas, compilar pacotes, registrar pacotes de design-time e recompilar a IDE Lazarus ao final de cada etapa. Esse projeto foi portado para Windows a partir do repositório:  
[https://github.com/gladiston/acbr_install_linux.git](https://github.com/gladiston/acbr_install_linux.git)

O script principal é o `install.vbs`(ou install.bat), que abre um menu para instalar os pacotes básicos do Lazarus e bibliotecas auxiliares como Zeos, FortesReport-CE, fpStax, PowerPDF, Synapse e ACBr.

## Objetivo

Estes scripts foram criados para facilitar a montagem de um ambiente Lazarus/FPC voltado a desenvolvimento com ACBr no Windows, especialmente ambientes instalados com `fpcupdeluxe`.

Eles ajudam a:

- localizar a instalação do Lazarus e o executável `lazbuild`;
- baixar ou atualizar bibliotecas externas via Git ou SVN;
- compilar pacotes de runtime;
- instalar pacotes de design-time na IDE;
- recompilar o Lazarus para atualizar a paleta de componentes;
- escolher o widgetset da recompilação quando aplicável (`gtk`, `qt5` ou `qt6`);
- evitar a execução com a IDE Lazarus aberta, reduzindo risco de conflito durante a recompilação.

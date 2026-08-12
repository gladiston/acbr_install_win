@echo off
title Instaladores Lazarus / ACBr (Windows)
cd /d "%~dp0"
cscript.exe //nologo "%~dp0install.vbs" %*
if errorlevel 1 (
  echo.
  echo Erro na instalacao. Pressione qualquer tecla para fechar...
  pause >nul
)

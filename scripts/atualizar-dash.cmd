@echo off
setlocal EnableExtensions
chcp 65001 >nul
title NPE Frota KM - atualizacao automatica
rem ===================================================================
rem  Painel npe-frotakm (Frota KM) - envia a planilha para o GitHub
rem  O GitHub atualiza o dados.json sozinho e o dashboard mostra em ~2 min.
rem
rem  Uso:  atualizar-dash.cmd          fica aberto e envia a cada 15 min
rem        atualizar-dash.cmd /uma     envia uma vez e fecha (Agendador)
rem ===================================================================

rem ---- AJUSTE AQUI ---------------------------------------------------
rem  Caminho completo da planilha que voce preenche toda semana:
set "PLANILHA=C:\Users\%USERNAME%\Documents\Planilha_Acompanhamento_KM_Semanal_Frota.xlsx"
rem  Pasta onde fica a copia do repositorio (criada na primeira vez):
set "PASTA=C:\NPE\frotakm"
rem  Intervalo em minutos:
set "MINUTOS=15"
rem --------------------------------------------------------------------

set "REPO=https://github.com/NPEanalytics/frotakm.github.io.git"
set "DESTINO=planilha\Planilha_KM.xlsx"
set "LOG=%PASTA%\atualizar-dash.log"
set /a ESPERA=%MINUTOS%*60

where git >nul 2>&1 || (echo [ERRO] Git nao encontrado. Instale em https://git-scm.com/download/win & pause & exit /b 1)

if not exist "%PASTA%\.git" (
  echo Baixando o repositorio pela primeira vez em %PASTA% ...
  git clone -q "%REPO%" "%PASTA%" || (echo [ERRO] Nao consegui baixar o repositorio. & pause & exit /b 1)
)
cd /d "%PASTA%" || exit /b 1
git config user.name >nul 2>&1 || git config user.name "Frota KM (PC %COMPUTERNAME%)"
git config user.email >nul 2>&1 || git config user.email "frotakm@%COMPUTERNAME%.local"

:ciclo
call :enviar
if /i "%~1"=="/uma" exit /b 0
echo Proxima verificacao em %MINUTOS% min. Feche esta janela para parar.
timeout /t %ESPERA% /nobreak >nul
goto ciclo

:enviar
set "AGORA=%date% %time:~0,5%"
if not exist "%PLANILHA%" (
  echo [%AGORA%] [ERRO] Planilha nao encontrada: %PLANILHA%
  >>"%LOG%" echo [%AGORA%] ERRO planilha nao encontrada
  exit /b 0
)
git checkout -q main 2>nul
git pull -q --rebase origin main >nul 2>&1
if not exist planilha mkdir planilha
copy /y "%PLANILHA%" "%DESTINO%" >nul || (
  echo [%AGORA%] [ERRO] Nao consegui copiar a planilha. Ela esta aberta e travada? Tento de novo no proximo ciclo.
  >>"%LOG%" echo [%AGORA%] ERRO ao copiar
  exit /b 0
)
git add "%DESTINO%"
git diff --cached --quiet && (
  echo [%AGORA%] Sem mudancas na planilha.
  exit /b 0
)
git commit -q -m "[Frota KM] Planilha atualizada pelo PC %COMPUTERNAME% em %AGORA%"
git push -q origin main && (
  echo [%AGORA%] Planilha enviada. O dashboard atualiza em cerca de 2 minutos.
  >>"%LOG%" echo [%AGORA%] enviada
) || (
  echo [%AGORA%] [ERRO] Falha ao enviar. Verifique a internet ou o login do GitHub.
  >>"%LOG%" echo [%AGORA%] ERRO no envio
)
exit /b 0

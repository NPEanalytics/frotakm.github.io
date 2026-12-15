<# : Bloco do CMD (o PowerShell ignora estas linhas)
@echo off
title NPE Frota KM - envio automatico da planilha
set "FROTAKM_MODO=%~1"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=[IO.File]::ReadAllText('%~f0',[Text.Encoding]::UTF8); iex $s"
if /i not "%~1"=="/uma" pause
exit /b
#>
# =====================================================================
#  Painel npe-frotakm (Frota KM) - envia SO a planilha para o GitHub.
#  Nao precisa de Git. O GitHub atualiza o dados.json sozinho e o
#  dashboard mostra a mudanca em cerca de 2 minutos.
#
#  Uso:  atualizar-dash.cmd         fica aberto e envia a cada 15 min
#        atualizar-dash.cmd /uma    envia uma vez e fecha (Agendador)
# =====================================================================

# ---- AJUSTE AQUI ----------------------------------------------------
# Caminho completo da planilha que voce preenche toda semana:
$PLANILHA = "$env:USERPROFILE\Documents\Planilha_Acompanhamento_KM_Semanal_Frota.xlsx"
# Intervalo em minutos:
$MINUTOS  = 15
# ---------------------------------------------------------------------

$REPO    = 'NPEanalytics/frotakm.github.io'
$BRANCH  = 'main'
$DESTINO = 'planilha/Planilha_KM.xlsx'
$API     = if ($env:FROTAKM_API) { $env:FROTAKM_API } else { 'https://api.github.com' }
$PASTA   = if ($env:FROTAKM_PASTA) { $env:FROTAKM_PASTA } else { Join-Path $env:LOCALAPPDATA 'NPE-FrotaKM' }
$TOKARQ  = Join-Path $PASTA 'token.txt'
$LOG     = Join-Path $PASTA 'envios.log'
$UMA     = ($env:FROTAKM_MODO -eq '/uma')

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
New-Item -ItemType Directory -Force -Path $PASTA | Out-Null

function Diz($msg) {
  $linha = '[' + (Get-Date -Format 'dd/MM/yyyy HH:mm') + '] ' + $msg
  Write-Host $linha
  Add-Content -Path $LOG -Value $linha -Encoding UTF8
}

# Token do GitHub: pedido so na primeira vez e guardado so para este usuario do Windows
function LerToken {
  if (Test-Path $TOKARQ) {
    try { return [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR((Get-Content $TOKARQ | ConvertTo-SecureString))) }
    catch { if ($env:FROTAKM_TOKEN) { return $env:FROTAKM_TOKEN } }
  }
  if ($env:FROTAKM_TOKEN) { return $env:FROTAKM_TOKEN }
  if ($UMA) { throw 'Token nao configurado. Rode o arquivo uma vez com dois cliques para cadastrar.' }
  Write-Host ''
  Write-Host 'Primeira vez: cole o token do GitHub (Contents: Read and write no repositorio' $REPO').'
  Write-Host 'Ele fica guardado criptografado so para o seu usuario do Windows.'
  $seg = Read-Host 'Token' -AsSecureString
  $seg | ConvertFrom-SecureString | Set-Content $TOKARQ
  return [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($seg))
}

# Le a planilha mesmo aberta no Excel
function LerBytes($caminho) {
  $fs = [IO.File]::Open($caminho, 'Open', 'Read', 'ReadWrite')
  try { $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms); return ,$ms.ToArray() } finally { $fs.Close() }
}

# Identificador do arquivo no padrao do Git: compara com o GitHub sem baixar a planilha
function ShaGit($bytes) {
  $cab = [Text.Encoding]::ASCII.GetBytes('blob ' + $bytes.Length + [char]0)
  $sha = [Security.Cryptography.SHA1]::Create()
  $sha.TransformBlock($cab, 0, $cab.Length, $null, 0) | Out-Null
  $sha.TransformFinalBlock($bytes, 0, $bytes.Length) | Out-Null
  return -join ($sha.Hash | ForEach-Object { $_.ToString('x2') })
}

function Enviar($token) {
  if (-not (Test-Path $PLANILHA)) { Diz "ERRO planilha nao encontrada: $PLANILHA"; return }
  try { $bytes = LerBytes $PLANILHA } catch { Diz 'ERRO nao consegui ler a planilha (tento de novo no proximo ciclo)'; return }
  $h = @{ Authorization = "Bearer $token"; Accept = 'application/vnd.github+json'; 'X-GitHub-Api-Version' = '2022-11-28'; 'User-Agent' = 'npe-frotakm' }
  $url = "$API/repos/$REPO/contents/$DESTINO"
  $atual = $null
  try { $atual = (Invoke-RestMethod -Uri ($url + '?ref=' + $BRANCH) -Headers $h -Method Get).sha }
  catch { $c = 0; try { $c = [int]$_.Exception.Response.StatusCode } catch {}
    if ($c -eq 401 -or $c -eq 403) { Diz 'ERRO token recusado pelo GitHub. Apague o token.txt e rode de novo.'; return }
    if ($c -ne 404) { Diz ('ERRO sem conexao com o GitHub: ' + $_.Exception.Message); return } }
  if ($atual -and $atual -eq (ShaGit $bytes)) { Diz 'Sem mudancas na planilha.'; return }
  $corpo = @{ message = "[Frota KM] Planilha enviada pelo PC $env:COMPUTERNAME"; branch = $BRANCH; content = [Convert]::ToBase64String($bytes) }
  if ($atual) { $corpo.sha = $atual }
  try {
    $r = Invoke-RestMethod -Uri $url -Headers $h -Method Put -ContentType 'application/json' -Body ([Text.Encoding]::UTF8.GetBytes(($corpo | ConvertTo-Json -Compress)))
    Diz ('Planilha enviada (' + $r.commit.sha.Substring(0,7) + '). O dashboard atualiza em cerca de 2 minutos.')
  } catch { Diz ('ERRO ao enviar: ' + $_.Exception.Message) }
}

try { $TOKEN = LerToken } catch { Diz ('ERRO ' + $_.Exception.Message); return }
while ($true) {
  Enviar $TOKEN
  if ($UMA) { break }
  Write-Host "Proxima verificacao em $MINUTOS min. Feche esta janela para parar."
  Start-Sleep -Seconds ($MINUTOS * 60)
}

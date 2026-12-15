<# : bloco do CMD - o PowerShell ignora estas linhas
@echo off
title NPE Frota KM - atualizacao automatica do dashboard
set "FROTAKM_MODO=%~1"
set "FROTAKM_ARQ=%~f0"
powershell -STA -NoProfile -ExecutionPolicy Bypass -Command "$s=[IO.File]::ReadAllText('%~f0',[Text.Encoding]::UTF8); iex $s"
if /i not "%~1"=="/uma" pause
exit /b
#>
# =====================================================================
#  Painel npe-frotakm (Frota KM) - envia a planilha para o GitHub e o
#  dashboard se atualiza sozinho. Nao precisa instalar nada.
#
#  Dois cliques: na primeira vez abre a janela para escolher o arquivo
#  Excel (ou o ATALHO do OneDrive), pede o token do GitHub e liga o envio
#  a cada 15 minutos. Com atalho, o Excel do PC abre a planilha da nuvem
#  escondido e salva uma copia para enviar (precisa do Excel logado na NPE).
#  Configura uma vez so. Dois cliques de novo = refazer a configuracao.
#  O Agendador do Windows chama este arquivo com /uma (envio silencioso).
# =====================================================================

$MINUTOS = 15
$TAREFA  = 'NPE Frota KM - atualizar dashboard'
$REPO    = 'NPEanalytics/frotakm.github.io'
$BRANCH  = 'main'
$DESTINO = 'planilha/Planilha_KM.xlsx'
$API     = if ($env:FROTAKM_API) { $env:FROTAKM_API } else { 'https://api.github.com' }
$PASTA   = if ($env:FROTAKM_PASTA) { $env:FROTAKM_PASTA } else { Join-Path $env:LOCALAPPDATA 'NPE-FrotaKM' }
$CFGARQ     = Join-Path $PASTA 'config.json'
$TOKARQ  = Join-Path $PASTA 'token.txt'
$LOG     = Join-Path $PASTA 'envios.log'
$ULTIMO  = Join-Path $PASTA 'ultimo-envio.json'
$UMA     = ($env:FROTAKM_MODO -eq '/uma')

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
New-Item -ItemType Directory -Force -Path $PASTA | Out-Null

function Diz($msg) {
  $linha = '[' + (Get-Date -Format 'dd/MM/yyyy HH:mm') + '] ' + $msg
  Write-Host $linha
  Add-Content -Path $LOG -Value $linha -Encoding UTF8
}

# ---------- configuracao: arquivo escolhido ----------
function LerCfg { if (Test-Path $CFGARQ) { return (Get-Content $CFGARQ -Raw -Encoding UTF8 | ConvertFrom-Json) } return $null }
function SalvarCfg($planilha, $link) { (@{ planilha = $planilha; link = $link } | ConvertTo-Json) | Set-Content $CFGARQ -Encoding UTF8 }
function Origem($c) { if ($c.link) { return ('atalho do OneDrive -> ' + $c.link) } return $c.planilha }

function EscolherPlanilha {
  if ($env:FROTAKM_PLANILHA) { return $env:FROTAKM_PLANILHA }   # usado so em teste
  Add-Type -AssemblyName System.Windows.Forms
  $dlg = New-Object System.Windows.Forms.OpenFileDialog
  $dlg.Title = 'Escolha a planilha de acompanhamento de KM da frota'
  $dlg.Filter = 'Planilha ou atalho do OneDrive (*.xlsx;*.xlsm;*.url)|*.xlsx;*.xlsm;*.url|Todos os arquivos (*.*)|*.*'
  $atual = LerCfg
  if ($atual -and $atual.planilha -and (Test-Path (Split-Path $atual.planilha -Parent))) { $dlg.InitialDirectory = Split-Path $atual.planilha -Parent }
  else { $dlg.InitialDirectory = [Environment]::GetFolderPath('MyDocuments') }
  $dono = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true }   # janela aparece na frente
  $ok = $dlg.ShowDialog($dono)
  $dono.Dispose()
  if ($ok -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
  return $dlg.FileName
}

# ---------- token do GitHub (criptografado so para este usuario do Windows) ----------
function TextoDe($seg) { [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($seg)) }
function LerToken {
  if ($env:FROTAKM_TOKEN) { return $env:FROTAKM_TOKEN }   # usado so em teste
  if (Test-Path $TOKARQ) { try { return TextoDe (Get-Content $TOKARQ | ConvertTo-SecureString) } catch {} }
  return $null
}
function PedirToken {
  Write-Host ''
  Write-Host 'Cole o token do GitHub (Contents: Read and write no repositorio' $REPO') e tecle Enter.'
  Write-Host 'Ele fica guardado criptografado, so para o seu usuario do Windows.'
  $seg = Read-Host 'Token' -AsSecureString
  if ($seg.Length -eq 0) { return $null }
  $seg | ConvertFrom-SecureString | Set-Content $TOKARQ
  return TextoDe $seg
}

# ---------- agendamento no Windows ----------
function TemAgendamento { return [bool](Get-ScheduledTask -TaskName $TAREFA -ErrorAction SilentlyContinue) }
function Agendar {
  try {
    # roda o envio totalmente escondido: o Agendador chama o wscript com um lancador .vbs,
    # que abre o PowerShell com a janela oculta (nada pisca na tela), a cada 15 min e depois de reiniciar o PC
    $cmd = "`$env:FROTAKM_MODO='/uma'; iex ([IO.File]::ReadAllText('" + $env:FROTAKM_ARQ + "',[Text.Encoding]::UTF8))"
    $ps  = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command "' + $cmd + '"'
    $vbs = Join-Path $PASTA 'executar-oculto.vbs'
    $txt = "' Painel npe-frotakm: roda o envio da planilha sem abrir janela (criado pelo atualizar-dash.cmd)`r`n" +
           'CreateObject("WScript.Shell").Run "' + $ps.Replace('"', '""') + '", 0, False' + "`r`n"
    [IO.File]::WriteAllText($vbs, $txt, [Text.Encoding]::Unicode)   # UTF-16: aceita acentos no caminho
    $acao = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('//B //Nologo "' + $vbs + '"')
    $quando = @(
      (New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes $MINUTOS) -RepetitionDuration (New-TimeSpan -Days 3650)),
      (New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME")
    )
    $cfgT = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 10)
    Register-ScheduledTask -TaskName $TAREFA -Action $acao -Trigger $quando -Settings $cfgT -Description 'Painel npe-frotakm: envia a planilha de KM da frota para o GitHub' -Force | Out-Null
    Diz "Envio automatico LIGADO: a cada $MINUTOS minutos, escondido (sem abrir janela), sempre que este usuario estiver conectado no PC."
  } catch { Diz ('ERRO nao consegui criar o agendamento no Windows: ' + $_.Exception.Message) }
}

# ---------- envio ----------
function LerBytes($caminho) {   # le mesmo com a planilha aberta no Excel
  $fs = [IO.File]::Open($caminho, 'Open', 'Read', 'ReadWrite')
  try { $ms = New-Object IO.MemoryStream; $fs.CopyTo($ms); return ,$ms.ToArray() } finally { $fs.Close() }
}
function LinkDoAtalho($bytes) {   # atalho da internet: [InternetShortcut] URL=https://...
  $t = [Text.Encoding]::UTF8.GetString($bytes)
  $m = [regex]::Match($t, '(?im)^\s*URL\s*=\s*(https?://\S+)')
  if ($m.Success) { return $m.Groups[1].Value.Trim() } return $null
}
function LimparLink($link) { $l = $link.Trim(); if ($l -match '/:[a-z]:/') { return $l } return ($l -replace '\?.*$', '') }   # tira ?web=1
function BaixarPelaWeb($link) {    # funciona quando o link e do tipo "qualquer pessoa com o link"
  $u = if ($link.Contains('?')) { $link + '&download=1' } else { $link + '?download=1' }
  try { $r = Invoke-WebRequest -Uri $u -UseBasicParsing -MaximumRedirection 5 -TimeoutSec 60; return ,$r.Content } catch { return $null }
}
function BaixarPeloExcel($link) {  # o Excel do PC (logado na conta NPE) abre a planilha da nuvem escondido
  $tmp = Join-Path $env:TEMP ('npe-frotakm-' + [guid]::NewGuid().ToString('N') + '.xlsx')
  $xl = $null; $wb = $null
  try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
    try { $xl.AskToUpdateLinks = $false } catch {}
    try { $xl.AutomationSecurity = 3 } catch {}      # nao roda macros
    $wb = $xl.Workbooks.Open($link, 0, $true)          # somente leitura
    $wb.SaveCopyAs($tmp)
    $wb.Close($false)
    return ,[IO.File]::ReadAllBytes($tmp)
  } finally {
    if ($wb) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch {} }
    if ($xl) { try { $xl.Quit() } catch {}; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch {} }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item $tmp -Force -ErrorAction SilentlyContinue
  }
}
function ObterBytes($c) {          # devolve a planilha (bytes) ou lanca erro com a explicacao
  if ($c.link) {
    $b = BaixarPelaWeb $c.link
    if ($b -and (EhExcel $b)) { return ,$b }
    if ($env:FROTAKM_SEM_EXCEL) { throw 'nao consegui baixar pelo link' }   # usado so em teste
    try { $b = BaixarPeloExcel $c.link } catch { throw ('nao consegui abrir o link pelo Excel deste PC (o Excel precisa estar instalado e logado na conta NPE que tem acesso a planilha): ' + $_.Exception.Message) }
    if (-not (EhExcel $b)) { throw 'o Excel abriu o link, mas a copia salva nao e uma planilha .xlsx' }
    return ,$b
  }
  if (-not (Test-Path $c.planilha)) { throw ('planilha nao encontrada: ' + $c.planilha) }
  $b = LerBytes $c.planilha
  if (-not (EhExcel $b)) { throw ('o arquivo nao e uma planilha do Excel: ' + $c.planilha) }
  return ,$b
}
function Impressao($bytes) {       # conteudo das abas, sem os dados de "salvo em" (que mudam a cada copia)
  Add-Type -AssemblyName System.IO.Compression
  $zip = New-Object IO.Compression.ZipArchive((New-Object IO.MemoryStream(,$bytes)), [IO.Compression.ZipArchiveMode]::Read)
  $sha = [Security.Cryptography.SHA1]::Create()
  try {
    foreach ($e in ($zip.Entries | Where-Object { $_.FullName -notlike 'docProps/*' } | Sort-Object FullName)) {
      $ms = New-Object IO.MemoryStream; $st = $e.Open(); $st.CopyTo($ms); $st.Close()
      $n = [Text.Encoding]::UTF8.GetBytes($e.FullName); $sha.TransformBlock($n, 0, $n.Length, $null, 0) | Out-Null
      $d = $ms.ToArray(); $sha.TransformBlock($d, 0, $d.Length, $null, 0) | Out-Null
    }
    $sha.TransformFinalBlock([byte[]]@(), 0, 0) | Out-Null
    return -join ($sha.Hash | ForEach-Object { $_.ToString('x2') })
  } finally { $zip.Dispose() }
}
function EhExcel($bytes) { return ($bytes.Length -gt 100 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B) }   # .xlsx e um zip: comeca com PK
function ShaGit($bytes) {      # identificador do arquivo no padrao do Git: compara sem baixar
  $cab = [Text.Encoding]::ASCII.GetBytes('blob ' + $bytes.Length + [char]0)
  $sha = [Security.Cryptography.SHA1]::Create()
  $sha.TransformBlock($cab, 0, $cab.Length, $null, 0) | Out-Null
  $sha.TransformFinalBlock($bytes, 0, $bytes.Length) | Out-Null
  return -join ($sha.Hash | ForEach-Object { $_.ToString('x2') })
}
function Enviar($c, $token) {
  try { $bytes = ObterBytes $c } catch { Diz ('ERRO ' + $_.Exception.Message + ' (tento de novo no proximo ciclo)'); return }
  $h = @{ Authorization = "Bearer $token"; Accept = 'application/vnd.github+json'; 'X-GitHub-Api-Version' = '2022-11-28'; 'User-Agent' = 'npe-frotakm' }
  $url = "$API/repos/$REPO/contents/$DESTINO"
  $atual = $null
  try { $atual = (Invoke-RestMethod -Uri ($url + '?ref=' + $BRANCH) -Headers $h -Method Get).sha }
  catch { $code = 0; try { $code = [int]$_.Exception.Response.StatusCode } catch {}
    if ($code -eq 401 -or $code -eq 403) { Diz 'ERRO token recusado pelo GitHub. De dois cliques no atualizar-dash.cmd e refaca a configuracao trocando o token.'; return }
    if ($code -ne 404) { Diz ('ERRO sem conexao com o GitHub: ' + $_.Exception.Message); return } }
  if ($atual -and $atual -eq (ShaGit $bytes)) { Diz 'Sem mudancas na planilha.'; return }
  $imp = $null; try { $imp = Impressao $bytes } catch {}
  $ult = $null; if (Test-Path $ULTIMO) { try { $ult = Get-Content $ULTIMO -Raw | ConvertFrom-Json } catch {} }
  if ($imp -and $ult -and $ult.impressao -eq $imp -and $ult.sha -eq $atual) { Diz 'Sem mudancas na planilha.'; return }   # so a data de "salvo em" mudou
  $corpo = @{ message = "[Frota KM] Planilha enviada pelo PC $env:COMPUTERNAME"; branch = $BRANCH; content = [Convert]::ToBase64String($bytes) }
  if ($atual) { $corpo.sha = $atual }
  try {
    $r = Invoke-RestMethod -Uri $url -Headers $h -Method Put -ContentType 'application/json' -Body ([Text.Encoding]::UTF8.GetBytes(($corpo | ConvertTo-Json -Compress)))
    (@{ impressao = $imp; sha = $r.content.sha } | ConvertTo-Json) | Set-Content $ULTIMO -Encoding UTF8
    Diz ('Planilha enviada (' + $r.commit.sha.Substring(0,7) + '). O dashboard atualiza em cerca de 2 minutos.')
  } catch { Diz ('ERRO ao enviar: ' + $_.Exception.Message) }
}

# ---------- execucao ----------
$cfg = LerCfg
$token = LerToken

if ($UMA) {   # chamado pelo Agendador: so envia, sem perguntar nada
  if (-not $cfg -or -not $token) { Diz 'ERRO falta configurar: de dois cliques no atualizar-dash.cmd.'; return }
  Enviar $cfg $token
  return
}

if ($cfg -and $token) {   # ja configurado: so refaz se a pessoa pedir
  Write-Host '=== NPE Frota KM - envio automatico da planilha ==='
  Write-Host ('Ja configurado neste PC. Planilha: ' + (Origem $cfg))
  if (TemAgendamento) { Write-Host "Envio automatico: LIGADO (a cada $MINUTOS min)" } else { Write-Host 'Envio automatico: DESLIGADO' }
  Write-Host ''
  $r = Read-Host 'Refazer a configuracao? (S = sim, Enter = sair)'
  if ($r -notmatch '^[sS]') { return }
  $cfg = $null
  $t = Read-Host 'Trocar tambem o token do GitHub? (S = sim, Enter = manter)'
  if ($t -match '^[sS]') { $token = $null }
}

# configuracao (primeira vez ou refeita)
Write-Host '=== Configuracao do envio automatico (Frota KM) ==='
Write-Host '1) Escolha a planilha OU o atalho do OneDrive na janela que vai abrir...'
$p = EscolherPlanilha
$link = $null
if (-not $p) {
  Write-Host 'Nenhum arquivo escolhido. Se preferir, cole o link da planilha no OneDrive/SharePoint.'
  $l = Read-Host 'Link (Enter = cancelar)'
  if (-not $l) { Write-Host 'A configuracao anterior foi mantida.'; return }
  $link = LimparLink $l; $p = $null
} else {
  try { $b = LerBytes $p } catch { Write-Host ('Nao consegui ler o arquivo: ' + $_.Exception.Message); return }
  if (-not (EhExcel $b)) {
    $l = LinkDoAtalho $b
    if (-not $l) { Write-Host 'Esse arquivo nao e uma planilha do Excel nem um atalho do OneDrive. Nada foi alterado.'; return }
    $link = LimparLink $l
    Write-Host ''
    Write-Host 'E um ATALHO do OneDrive. A cada envio o Excel deste PC vai abrir a planilha da nuvem'
    Write-Host 'escondido e salvar uma copia para enviar. Testando agora (pode levar ate 1 minuto)...'
  }
}
if ($link) {
  try { $null = ObterBytes @{ link = $link } ; Write-Host 'Teste OK: consegui abrir a planilha pelo link.' }
  catch { Write-Host ''; Write-Host ('NAO DEU CERTO: ' + $_.Exception.Message); Write-Host 'Abra o Excel, confira se esta logado na conta NPE e se consegue abrir essa planilha. Nada foi alterado.'; return }
}
SalvarCfg $p $link; $cfg = LerCfg
Diz ('Planilha configurada: ' + (Origem $cfg))
if (-not $token) { Write-Host '2) Token do GitHub'; $token = PedirToken; if (-not $token) { Write-Host 'Sem token. Rode de novo para terminar a configuracao.'; return } }
Enviar $cfg $token
Agendar
Write-Host ''
Write-Host 'Pronto! Pode fechar esta janela. O envio continua sozinho a cada' $MINUTOS 'minutos,'
Write-Host 'mesmo depois de reiniciar o PC. Para mudar algo, de dois cliques neste arquivo de novo.'

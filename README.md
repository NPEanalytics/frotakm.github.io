# NPE · Frota KM (`npe-frotakm`)

Dashboard de acompanhamento semanal de quilometragem da frota.

- Site: https://npeanalytics.github.io/frotakm.github.io/ (o endereço muda se o repositório for renomeado)
- Identificação do painel: `npe-frotakm`. Aparece no rodapé com a versão, no `dados.json` e nas mensagens de commit do botão "Atualizar dados".
- Os sites `npeanalytics.github.io/*` dividem o armazenamento do navegador. Por isso o tema e o token do modo editor ficam guardados com o prefixo `npe-frotakm-`, sem misturar com os outros painéis.

## Versões

| Versão | O que mudou |
|---|---|
| 1.13.0 | `atualizar-dash.cmd` só lê a planilha salva no PC (sem OneDrive/link); recusa atalhos |
| 1.14.0 | Nova aba **Horas Extras** (ranking, por dia, lançamentos, alerta de 55h, exportar Excel) aguardando os dados; site vira **PWA** (instalável, abre sem internet) |
| 1.15.0 | Lê o **novo modelo da planilha**: colunas DATA INICIAL e DATA FINAL em cada linha (uma planilha pode ter várias semanas); o modelo antigo continua funcionando |
| 1.16.0 | Planilha com **aba DADOS** (cadastro: motorista, placa, KM franquia): veículo cadastrado sem lançamento aparece como "Sem leitura"; placa preenchida pelo PROCV; colunas **Franquia/mês** e **Uso no mês** e indicador "Acima da franquia no mês"; semana pelas colunas "Semana (início)" e "SEMANA (FINAL)" |
| 1.17.0 | Cartão **Controle de franquia de KM**: amarelo a partir de 80% da franquia do mês (quase passando), vermelho acima de 100% (passou); franquia vazia na aba DADOS = sem limite, sempre OK |
| 1.18.0 | Responsividade: tela cheia só em telas ≥ 1200×800 e com altura mínima nos gráficos (se não couber, a página rola); no celular as barras por veículo ficam deitadas |
| 1.19.0 | Horas Extras: alerta (amarelo) a partir de 55h e máximo de 60h (vermelho, acima do limite), com barra de uso do limite no ranking |
| 1.20.0 | Horas Extras lê o **relatório de marcações (PONR060)**, enviado manualmente pelo site ("Abrir planilha" ou "Selecionar pasta", no modo editor); o GitHub junta cada relatório novo ao histórico em `horas-extras.json` |
| 1.21.0 | Privacidade nas Horas Extras: o site lê o relatório no PC e publica **só** o `horas-extras.json`, com **nomes abreviados** (primeiro nome + iniciais); a planilha original não vai mais para o GitHub |
| 1.22.0 | **Só atualiza o site quando as informações mudam**: o `.cmd` compara os valores das células (ignora salvar de novo, formatação e `=HOJE()`), e os botões "Atualizar agora" e de horas extras não publicam se os dados forem iguais. Botões, textos e imagens não são mais selecionáveis/arrastáveis (só o texto digitado nos campos) |
| 1.23.0 | Aba DADOS com um motorista por linha: motoristas da **mesma placa ficam juntos** no painel (uma linha por veículo, "NOME / NOME", KM inicial menor e final maior). Coluna **MATRÍCULA** na aba DADOS: a página de Horas Extras mostra **só os motoristas** da frota, com a placa de cada um |
| 1.24.0 | Motoristas da mesma placa com KM que não se encaixam (salto > 100 km): a placa fica "Verificar KM", com aviso na observação, em vez de juntar os KM |
| 1.25.0 | Ícone do app mais centralizado (velocímetro subiu para o centro óptico) |
| 1.12.0 | Novo ícone (velocímetro no azul NPE #324587) na aba, no celular e no cabeçalho; ícones antigos substituídos |
| 1.11.0 | Painel nunca volta para dados mais antigos (cache do site); recarrega sozinho quando sai versão nova, mantendo os filtros; botão azul envia a planilha (mesmo caminho do PC) |
| 1.9.1 | Sai a opção "Trocar o Excel do botão Atualizar agora"; o "Atualizar dados" passa a definir o arquivo do botão azul |
| 1.9.0 | Painel confere o GitHub a cada 30 s e redesenha assim que os dados mudam (sem o cache de até 10 min do site); botão Atualizar agora só no modo editor |
| 1.8.0 | `atualizar-dash.cmd` aceita o **atalho do OneDrive**: o Excel do PC abre a planilha da nuvem e envia a cópia; só envia quando o conteúdo das abas muda |
| 1.7.0 | Botão **Atualizar agora** na barra das abas; envio agendado roda escondido (sem abrir janela) |
| 1.6.0 | `atualizar-dash.cmd`: escolhe o Excel numa janela e liga o envio a cada 15 min sozinho (configuração única) |
| 1.5.0 | `atualizar-dash.cmd` sem Git: envia só a planilha pela API do GitHub com um token |
| 1.4.0 | Atualização automática: `scripts/atualizar-dash.cmd` envia a planilha a cada 15 min e o GitHub Actions gera o `dados.json` |
| 1.3.0 | Identificação própria do painel (`npe-frotakm`) e versão no rodapé |
| 1.2.0 | Filtros de Ano, Mês e Semana; cores NPE |
| 1.1.0 | Repositório descoberto pelo endereço do site (aceita renomear) |
| 1.0.0 | Primeira versão: página Visão Geral |

## Atualização automática (a cada 15 min)

Configuração feita uma vez só, em cada PC:

1. Baixe `scripts/atualizar-dash.cmd` e salve numa pasta fixa (ex.: `C:\NPE\`). Não precisa instalar nada.
2. Dê dois cliques nele. Abre uma janela para **escolher a planilha salva no PC** (o arquivo .xlsx de verdade; atalhos são recusados). Depois ele pede o token do GitHub (**Contents: Read and write** neste repositório).
3. Pronto: ele envia a planilha na hora e cria uma tarefa no Agendador do Windows (`NPE Frota KM - atualizar dashboard`) que envia a cada 15 min, só quando a planilha mudou. A tarefa chama `wscript` com o lançador `executar-oculto.vbs`, então nada abre nem pisca na tela.
4. Dois cliques de novo servem só para **refazer a configuração** (outro arquivo ou outro token).

Arquivos guardados no PC, em `%LOCALAPPDATA%\NPE-FrotaKM\`: `config.json` (caminho da planilha), `executar-oculto.vbs` (lançador escondido), `ultimo-envio.json` (impressão do conteúdo do último envio, para não reenviar cópias iguais), `token.txt` (criptografado, só o usuário do Windows lê) e `envios.log` (histórico).

No GitHub, o Actions (`.github/workflows/atualizar-dados.yml`) roda `scripts/atualizar_dados.py`, junta a semana ao histórico e publica o `dados.json`.

Se o `.cmd` mudar de pasta, dê dois cliques nele de novo e refaça a configuração, para a tarefa apontar para o lugar novo.

## Atualização na tela

O painel aberto confere a cada **30 segundos**, direto na API do GitHub, se o `dados.json` mudou. Ele usa o ETag da última leitura, e a resposta "não mudou" (304) não gasta o limite de consultas. Quando muda, redesenha na hora, sem esperar o cache de até 10 min do GitHub Pages. Se a API não responder, usa o arquivo do site.

## Botão "Atualizar agora" (só no modo editor)

Aparece na barra das abas só no modo editor. Lê o Excel deste PC e envia a planilha para `planilha/Planilha_KM.xlsx` (o mesmo caminho do envio automático); o GitHub gera o `dados.json` e todos veem em cerca de 1 minuto. Se o arquivo do navegador for diferente do original no OneDrive, o próximo envio do PC volta para o original. No Chrome e no Edge o navegador lembra o arquivo depois da primeira escolha. Para trocar, use o menu ▲ → "Atualizar dados (publicar planilha)": o arquivo escolhido ali passa a ser o do botão azul. Nos outros navegadores ele pede o arquivo a cada clique.

## Aba Horas Extras

Fonte: **relatório de marcações do ponto (PONR060)**, sempre uma planilha nova no mesmo modelo, enviada **manualmente**
pelo site (o `.cmd` do PC cuida só da planilha de KM):

1. Entre no **modo editor** (menu ▲).
2. Na aba **Horas Extras**, clique em **Abrir planilha** (escolhe o arquivo) ou **Selecionar pasta** (pega o relatório mais novo da pasta).
3. O navegador lê a planilha **no seu PC** e publica só o `horas-extras.json`, juntando ao histórico.

**Privacidade:** o site e este repositório são públicos. Por isso a planilha original **não** vai para o GitHub e o nome
sai abreviado (primeiro nome + iniciais, ex.: "CRISTIANO S. S."); ficam matrícula, centro de custo, datas e horas.
Sem login os botões só mostram uma prévia local, sem publicar.

Leitura: aba *Parametros* (Data Inicial/Final = período) e aba *Marcações* (Matricula, Nome, C.Custo, Data dd/mm, evento, Horas HHH:MM).
Evento com "100%" = HE 100%, os demais = HE 70%; evento terminado em "NA" fica fora das contas.
Cada relatório novo substitui o mesmo período e centro de custo no histórico; períodos anteriores ficam.
Alerta: 55h ou mais no período filtrado (amarelo); máximo 60h (acima: vermelho).

## Instalar como aplicativo (PWA)

No Chrome/Edge do computador: ícone de instalar na barra de endereço (ou menu ⋮ → *Instalar Frota KM*).
No Android: menu ⋮ → *Adicionar à tela inicial*. No iPhone (Safari): Compartilhar → *Adicionar à Tela de Início*.
O app abre em janela própria, atualiza sozinho e mostra os últimos dados mesmo sem internet.

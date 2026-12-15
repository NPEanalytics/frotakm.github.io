# NPE · Frota KM (`npe-frotakm`)

Dashboard de acompanhamento semanal de quilometragem da frota.

- Site: https://npeanalytics.github.io/frotakm.github.io/ (o endereço muda se o repositório for renomeado)
- Identificação do painel: `npe-frotakm`. Aparece no rodapé com a versão, no `dados.json` e nas mensagens de commit do botão "Atualizar dados".
- Os sites `npeanalytics.github.io/*` dividem o armazenamento do navegador. Por isso o tema e o token do modo editor ficam guardados com o prefixo `npe-frotakm-`, sem misturar com os outros painéis.

## Versões

| Versão | O que mudou |
|---|---|
| 1.4.0 | Atualização automática: `scripts/atualizar-dash.cmd` envia a planilha a cada 15 min e o GitHub Actions gera o `dados.json` |
| 1.3.0 | Identificação própria do painel (`npe-frotakm`) e versão no rodapé |
| 1.2.0 | Filtros de Ano, Mês e Semana; cores NPE |
| 1.1.0 | Repositório descoberto pelo endereço do site (aceita renomear) |
| 1.0.0 | Primeira versão: página Visão Geral |

## Atualização automática (a cada 15 min)

1. No PC, instale o Git: https://git-scm.com/download/win
2. Baixe `scripts/atualizar-dash.cmd`, ajuste no topo o caminho da `PLANILHA` e salve.
3. Dê dois cliques nele. Na primeira vez o Git pede o login do GitHub (conta NPEanalytics).
4. A cada 15 min ele copia a planilha para `planilha/Planilha_KM.xlsx` e envia, só se ela mudou.
5. O GitHub Actions (`.github/workflows/atualizar-dados.yml`) roda `scripts/atualizar_dados.py`, junta a semana ao histórico e publica o `dados.json`.

Para rodar sem janela aberta, use o Agendador de Tarefas do Windows:

```
schtasks /create /tn "NPE Frota KM" /sc minute /mo 15 /tr "\"C:\NPE\atualizar-dash.cmd\" /uma" /f
```

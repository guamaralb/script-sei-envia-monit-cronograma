# Script SEI - GEACS: monitoramento de cronograma

Automação no SEI-MG (unidade `IPSEMG/GEACS`) que envia a cada regional as
remessas da Rede Credenciada pendentes de conclusão. Cada regional tem um
processo fixo, reutilizado em todas as execuções.

## Antes da primeira execução

1. `poetry install`
2. Copie `.env.example` para `.env` e preencha as credenciais do SEI.
3. Confira as planilhas de `dados/inputs`:
   - `DadosRegionais.xlsx`: MUNICIPIO, UNIDADE SEI (só para encaminhar) e EMAIL,
     um único endereço `@ipsemg.mg.gov.br`. Se só houver o atalho (`.lnk`), é
     usada a da pasta acima do repositório;
   - `Processos e Unidades - Monitoramento 2026_06_30 1.xlsx`: MUNICIPIO e
     NUM_PROCESSO.
4. Rode uma vez com `ENVIO_LIBERADO = False` (`constantes.py`): só gera as
   planilhas e o controle, sem abrir o SEI.
5. Revise as planilhas e o texto de `email_regional.py` e mude para `True`.

## Fluxo

`poetry run task geacs_inicio -d 2026/12/21`

1. Lê `dados/inputs/MonitoramentoDeCronograma-2026_12_21-vN` (`.csv` ou `.xlsx`).
   Deixe só um dos dois formatos por versão. Datas em texto podem estar em
   `dd/mm/aaaa` ou `aaaa-mm-dd`. Usa a maior versão da data; para outra, `-v 1`.
2. Gera `dados/planilhas_geradas/Remessas-<MUNICIPIO>-2026_12_21.xlsx`.
3. No processo da regional (reaberto, se estiver concluído na GEACS): anexa a
   planilha, anexa as orientações em PDF (só se ainda não estiverem lá) e envia o
   e-mail. Com `ENCAMINHAR_PROCESSO = True`, também envia o processo à UNIDADE
   SEI e o mantém aberto na GEACS.

Rodar de novo a mesma data é seguro: cada passo concluído fica no controle e não é
repetido, e a regional já enviada é ignorada, mesmo com uma versão nova da
planilha.

## Remessas enviadas

| Situação | Critério |
|---|---|
| Em revisão | `EMREVISAO`, uma linha por remessa |
| Liberado para pagamento | `LIBPAGTO`, uma linha por remessa |
| Pagamento processado zerado | `PAGPROC` com soma de `valor_pagar` igual a zero, uma linha por pagamento (ou por remessa, sem o número do pagamento) |

As linhas repetidas da remessa são somadas. O prazo de cadastramento vai nas
colunas e no resumo, sem filtrar. `COMPETENCIA_INICIAL` e `COMPETENCIA_FINAL`
(`constantes.py`) limitam as competências; sem elas, vão todas.

## Planilha de controle

`dados/controle/controle_processos.xlsx`:

- `processos`: uma linha por processo, com a situação atual, os números do último
  monitoramento e a quantidade de envios;
- `monitoramentos`: uma linha por regional e data, com quantidades, valores, a
  comparação com a data anterior (resolvidas, novas e que permanecem), os
  documentos incluídos no SEI e os que a regional incluiu desde o último e-mail;
- `historico`: uma linha por passagem.

Feche-a antes de rodar. Linha vermelha: erro na última passagem. Linha cinza: sem
pendências. Colunas acrescentadas à mão nas duas primeiras abas são mantidas. A
comparação usa as planilhas de `dados/planilhas_geradas`: não as apague.

## Desenvolvimento

`poetry run task lint`, `poetry run task format` e `poetry run task test`. Os testes
usam um SEI simulado. `dados/` e os logs ficam fora do git.

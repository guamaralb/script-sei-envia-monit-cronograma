"""Constantes do script."""

from pathlib import Path

DIR_BASE = Path(__file__).resolve().parent.parent
DIR_DADOS = DIR_BASE / 'dados'
DIR_INPUTS = DIR_DADOS / 'inputs'
DIR_PLANILHAS_GERADAS = DIR_DADOS / 'planilhas_geradas'
DIR_CONTROLE = DIR_DADOS / 'controle'
DIR_BACKUP_CONTROLE = DIR_CONTROLE / 'backup'
DIR_LOG = DIR_BASE / 'logs'

ARQ_CONTROLE = DIR_CONTROLE / 'controle_processos.xlsx'
# Os processos já existentes no SEI, reutilizados em todas as execuções
ARQ_PROCESSOS = DIR_INPUTS / 'Processos e Unidades - Monitoramento 2026_06_30 1.xlsx'
ARQ_ORIENTACOES = DIR_INPUTS / 'Orientações por situação da remessa - 2026 (Em revisão, Liberado e Pag. Processado Zerado).pdf'
NOME_DADOS_REGIONAIS = 'DadosRegionais.xlsx'


def arq_dados_regionais() -> Path:
    """Em dados/inputs ou, se lá só houver o atalho (.lnk), na pasta acima do
    repositório, onde fica a planilha compartilhada com os outros scripts."""
    local = DIR_INPUTS / NOME_DADOS_REGIONAIS
    return local if local.is_file() else DIR_BASE.parent / NOME_DADOS_REGIONAIS


# --- Envio ----------------------------------------------------------------------
# False: só gera as planilhas e o controle, para conferência, sem abrir o SEI
ENVIO_LIBERADO = False
# True: depois do e-mail, envia o processo à UNIDADE SEI da DadosRegionais e o
# mantém aberto na GEACS
ENCAMINHAR_PROCESSO = False

# --- Planilha de origem: dados/inputs/MonitoramentoDeCronograma-aaaa_mm_dd-vN ----
PREFIXO_ORIGEM = 'MonitoramentoDeCronograma'
# Competências enviadas, no formato aaaa-mm (None: sem limite)
COMPETENCIA_INICIAL: str | None = None
COMPETENCIA_FINAL: str | None = None

# --- SEI --------------------------------------------------------------------------
URL_SEI = 'https://www.sei.mg.gov.br'
UNIDADE_GEACS = 'IPSEMG/GEACS'
NIVEL_ACESSO = 'Público'
FORMATO_DOC = 'Nato-digital'
TIPO_DOC_PLANILHA = 'Planilha'
TIPO_DOC_ORIENTACOES = 'PDF'
NOME_ORIENTACOES = 'Orientações por situação da remessa - 2026'
# Nome da planilha gerada e do documento na árvore: Remessas-<MUNICIPIO>-aaaa_mm_dd
PREFIXO_NOME = 'Remessas'
# Limite do SEI para o nome do documento externo
TAMANHO_MAXIMO_SEI = 50

# Como aparece na lista de remetentes do SEI
EMAIL_REMETENTE = 'IPSEMG/GEACS <faturamento.pagamento@ipsemg.mg.gov.br>'
DOMINIO_EMAIL = '@ipsemg.mg.gov.br'

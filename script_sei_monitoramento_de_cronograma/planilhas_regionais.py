"""Planilha de cada regional, em dados/planilhas_geradas: um resumo e uma aba
por situação com pendências."""

import re
from collections import Counter
from datetime import date
from pathlib import Path

import constantes
from erros import ErroConfiguracao
from monitoramento import Pendencia, SituacaoRemessa
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

ABA_RESUMO = 'RESUMO'
ABAS = {
    SituacaoRemessa.EM_REVISAO: 'EM REVISAO',
    SituacaoRemessa.LIBERADO: 'LIBERADO PAGAMENTO',
    SituacaoRemessa.PAG_PROCESSADO: 'PAGAMENTO PROCESSADO ZERADO',
}
_COLUNAS = (
    'regional',
    'municipio',
    'prestador_matricula',
    'prestador_nome',
    'ramo',
    'referencia',
    'remessa',
    'pagamento',
    'tipo',
    'situacao_cadastramento',
    'data_cadastramento',
    'data_limite_cadastramento',
    'dias_cadastramento',
    'faixa',
    'valor_pagar',
    'observacoes',
)
_FORMATOS = {'referencia': 'mm/yyyy', 'data_cadastramento': 'dd/mm/yyyy', 'data_limite_cadastramento': 'dd/mm/yyyy', 'valor_pagar': '#,##0.00'}
_LARGURA_MAXIMA = 60


def montar_nome(municipio: str, data: date) -> str:
    """Nome da planilha gerada e do documento na árvore."""
    return re.sub(r'[\\/:*?"<>|]', '-', f'{constantes.PREFIXO_NOME}-{municipio}-{data:%Y_%m_%d}')


def _ajustar_larguras(ws) -> None:
    for coluna in ws.iter_cols():
        coluna[0].font = Font(bold=True)
        largura = max(len(str(celula.value or '')) for celula in coluna)
        ws.column_dimensions[get_column_letter(coluna[0].column)].width = min(largura + 3, _LARGURA_MAXIMA)


def _aba_resumo(ws, pendencias: list[Pendencia]) -> None:
    quantidades = Counter(p.situacao for p in pendencias)
    valores = Counter()
    for p in pendencias:
        valores[p.situacao] += p.valor_centavos
    ws.append(['STATUS', 'QUANTIDADE', 'VALOR A PAGAR'])
    for situacao, aba in ABAS.items():
        ws.append([aba, quantidades[situacao], valores[situacao] / 100])
        ws.cell(ws.max_row, 3).number_format = _FORMATOS['valor_pagar']
    ws.append([])
    ws.append(['PRAZO DE CADASTRAMENTO', 'QUANTIDADE'])
    for celula in ws[ws.max_row]:
        celula.font = Font(bold=True)
    for faixa, quantidade in sorted(Counter(p.faixa for p in pendencias).items()):
        ws.append([faixa, quantidade])


def _valor(pendencia: Pendencia, coluna: str):
    if coluna == 'valor_pagar':
        return pendencia.valor_centavos / 100
    # Um pagamento pode ter várias remessas: a linha é do pagamento
    if coluna == 'observacoes' or (coluna == 'remessa' and pendencia.por_pagamento):
        return None
    return getattr(pendencia, coluna)


def gravar_planilha(destino: Path, pendencias: list[Pendencia]) -> None:
    """O arquivo que já existe é substituído."""
    wb = Workbook()
    wb.active.title = ABA_RESUMO
    _aba_resumo(wb.active, pendencias)
    _ajustar_larguras(wb.active)
    for situacao, aba in ABAS.items():
        da_situacao = [p for p in pendencias if p.situacao == situacao]
        if not da_situacao:
            continue
        ws = wb.create_sheet(aba)
        ws.append(_COLUNAS)
        for pendencia in da_situacao:
            ws.append([_valor(pendencia, coluna) for coluna in _COLUNAS])
        for coluna, formato in _FORMATOS.items():
            for (celula,) in ws.iter_rows(min_row=2, min_col=_COLUNAS.index(coluna) + 1, max_col=_COLUNAS.index(coluna) + 1):
                celula.number_format = formato
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        _ajustar_larguras(ws)
    destino.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(destino)
    except PermissionError as e:
        raise ErroConfiguracao(f'Planilha aberta; feche-a e rode de novo: {destino}') from e


def ler_numeros(arquivo: Path) -> set[str]:
    """As remessas (e os pagamentos zerados) de uma planilha gerada, para a
    comparação entre monitoramentos."""
    numeros = set()
    wb = load_workbook(arquivo, read_only=True)
    try:
        for ws in wb.worksheets:
            if ws.title == ABA_RESUMO:
                continue
            linhas = ws.iter_rows(values_only=True)
            cabecalho = next(linhas)
            pos_remessa, pos_pagamento = cabecalho.index('remessa'), cabecalho.index('pagamento')
            numeros |= {f'R{linha[pos_remessa]}' if linha[pos_remessa] else f'P{linha[pos_pagamento]}' for linha in linhas}
    finally:
        wb.close()
    return numeros

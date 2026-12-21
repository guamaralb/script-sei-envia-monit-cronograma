"""Planilha de controle (dados/controle/controle_processos.xlsx).

- aba "processos": uma linha por processo (regional), com a situação atual,
  montada a partir da aba monitoramentos;
- aba "monitoramentos": uma linha por regional e data (-d), com os números da
  planilha e cada passo concluído no SEI. É dela que a execução retoma;
- aba "historico": uma linha por passagem do fluxo em cada regional.

Colunas acrescentadas à mão nas abas "processos" e "monitoramentos" são
mantidas. A planilha é gravada a cada avanço, em uma cópia temporária que então a
substitui. Antes da primeira gravação da execução, a anterior vai para
dados/controle/backup. Se ela não puder ser gravada (ex.: aberta no Excel), a
execução para.
"""

import logging
import os
import shutil
from dataclasses import dataclass, field, fields
from datetime import date, datetime
from enum import StrEnum
from pathlib import Path

from constantes import ARQ_CONTROLE, DIR_BACKUP_CONTROLE
from erros import ErroConfiguracao
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from regionais import Regional

logger = logging.getLogger(__name__)

ABA_PROCESSOS = 'processos'
ABA_MONITORAMENTOS = 'monitoramentos'
ABA_HISTORICO = 'historico'

_BACKUPS_MANTIDOS = 30
_LARGURA_MAXIMA = 60
_FORMATO_DATA_HORA = 'dd/mm/yyyy hh:mm:ss'
_FORMATO_DATA = '%d/%m/%Y'
_VERMELHO = PatternFill(fill_type='solid', start_color='FFF4CCCC', end_color='FFF4CCCC')
_CINZA = PatternFill(fill_type='solid', start_color='FFD9D9D9', end_color='FFD9D9D9')


class Situacao(StrEnum):
    PENDENTE = 'PENDENTE'  # o envio ainda não terminou
    ENVIADO = 'ENVIADO'
    SEM_PENDENCIAS = 'SEM PENDÊNCIAS'  # nenhuma remessa: nada é enviado


class ProxAcao(StrEnum):
    RODAR_INICIO = 'Rodar geacs_inicio com a mesma data'
    AGUARDAR = 'Aguardar o retorno da regional ou o próximo monitoramento'
    NENHUMA = 'Nenhuma até o próximo monitoramento'


@dataclass
class Registro:
    """Uma regional em uma data de monitoramento."""

    chave: str
    municipio: str
    # dd/mm/aaaa, a data informada em -d
    data_monitoramento: str
    num_processo: str | None = None
    situacao: str = Situacao.PENDENTE
    prox_acao: str | None = ProxAcao.RODAR_INICIO
    # Erro da última passagem (linha em vermelho); ultimo_erro fica como
    # registro mesmo depois de resolvido
    com_erro: str | None = None
    ultimo_erro: str | None = None
    data_ultimo_erro: datetime | None = None
    qtd_passagens: int = 0
    exec_geacs_inicio: datetime | None = None
    # Planilha
    planilha_origem: str | None = None
    versao_origem: int | None = None
    nome_planilha: str | None = None
    competencia_inicial: str | None = None
    competencia_final: str | None = None
    qtd_pendencias: int = 0
    qtd_em_revisao: int = 0
    qtd_liberado: int = 0
    qtd_pag_zerado: int = 0
    qtd_fora_do_prazo: int = 0
    qtd_prestadores: int = 0
    valor_em_revisao: float = 0
    valor_liberado: float = 0
    # Comparação com a planilha da data anterior
    data_anterior: str | None = None
    qtd_anterior: int | None = None
    qtd_resolvidas: int | None = None
    qtd_novas: int | None = None
    qtd_permanecem: int | None = None
    # SEI
    unidade_sei: str | None = None
    email: str | None = None
    processo_reaberto: str | None = None
    num_planilha_sei: str | None = None
    data_inclusao_planilha: datetime | None = None
    num_orientacoes_sei: str | None = None
    num_email_sei: str | None = None
    data_envio_email: datetime | None = None
    data_encaminhamento: datetime | None = None
    data_conclusao: datetime | None = None
    # Documentos de outras unidades depois do e-mail do monitoramento anterior
    qtd_docs_retorno_anterior: int | None = None
    ultimo_doc_retorno_anterior: str | None = None
    # Colunas acrescentadas à mão
    extras: dict = field(default_factory=dict)

    @property
    def data(self) -> date:
        return datetime.strptime(self.data_monitoramento, _FORMATO_DATA).date()

    @property
    def nome_arquivo(self) -> str:
        return f'{self.nome_planilha}.xlsx'

    def registrar_erro(self, erro: Exception) -> None:
        # str(erro) do Selenium traz o stacktrace: só a primeira linha
        mensagem = (str(erro).strip().splitlines() or [''])[0]
        self.com_erro = 'SIM'
        self.ultimo_erro = f'{type(erro).__name__}: {mensagem}'
        self.data_ultimo_erro = agora()


COLUNAS = tuple(campo.name for campo in fields(Registro) if campo.name != 'extras')
_COLUNAS_TEXTO = frozenset({'num_processo', 'num_planilha_sei', 'num_orientacoes_sei', 'num_email_sei'})
_COLUNAS_HISTORICO = (
    'data_hora',
    'chave',
    'num_processo',
    'situacao',
    'planilha_origem',
    'qtd_pendencias',
    'num_planilha_sei',
    'num_email_sei',
    'prox_acao',
    'erro',
)
# Da última data da regional, na aba processos
_COLUNAS_DO_ULTIMO = (
    'situacao',
    'prox_acao',
    'com_erro',
    'ultimo_erro',
    'data_monitoramento',
    'qtd_pendencias',
    'qtd_em_revisao',
    'qtd_liberado',
    'qtd_pag_zerado',
    'qtd_fora_do_prazo',
    'qtd_anterior',
    'qtd_resolvidas',
    'qtd_novas',
    'qtd_permanecem',
    'qtd_docs_retorno_anterior',
    'ultimo_doc_retorno_anterior',
    'exec_geacs_inicio',
)
COLUNAS_PROCESSOS = ('municipio', 'num_processo', 'unidade_sei', 'email', *_COLUNAS_DO_ULTIMO, 'qtd_monitoramentos', 'qtd_envios', 'primeiro_envio', 'ultimo_envio')


def agora() -> datetime:
    return datetime.now().replace(microsecond=0)


def montar_chave(data: date, municipio: str) -> str:
    return f'{data:%Y_%m_%d}-{municipio}'


def _ler_linhas(ws) -> list[dict]:
    linhas = ws.iter_rows(values_only=True)
    cabecalho = next(linhas, ())
    return [{str(c): v for c, v in zip(cabecalho, linha, strict=False) if c is not None} for linha in linhas if any(v is not None for v in linha)]


def _registro(linha: dict) -> Registro:
    conhecidas = {}
    for coluna in COLUNAS:
        valor = linha.get(coluna)
        if isinstance(valor, str):
            valor = valor.strip()
        # Célula vazia: fica o valor padrão do campo
        if valor in {None, ''}:
            continue
        if coluna in _COLUNAS_TEXTO:
            valor = str(int(valor)) if isinstance(valor, float) else str(valor)
        conhecidas[coluna] = valor
    registro = Registro(**conhecidas, extras={c: v for c, v in linha.items() if c not in COLUNAS})
    _ = registro.data  # valida o formato
    return registro


class Controle:
    def __init__(self, regionais: list[Regional], arquivo: Path = ARQ_CONTROLE, dir_backup: Path = DIR_BACKUP_CONTROLE):
        self.regionais = regionais
        self.arquivo = arquivo
        self.dir_backup = dir_backup
        self._backup_feito = False
        self.registros: dict[str, Registro] = {}
        self._historico: list[dict] = []
        # Colunas acrescentadas à mão na aba processos, por município
        self._extras_processos: dict[str, dict] = {}
        if not arquivo.exists():
            return
        self._conferir_gravacao()
        wb = load_workbook(arquivo)
        try:
            for linha in _ler_linhas(wb[ABA_MONITORAMENTOS]):
                registro = _registro(linha)
                if registro.chave in self.registros:
                    raise ErroConfiguracao(f'{arquivo.name} com a chave {registro.chave} repetida')
                self.registros[registro.chave] = registro
            self._historico = _ler_linhas(wb[ABA_HISTORICO])
            self._extras_processos = {linha['municipio']: {c: v for c, v in linha.items() if c not in COLUNAS_PROCESSOS} for linha in _ler_linhas(wb[ABA_PROCESSOS])}
        except (KeyError, TypeError, ValueError) as e:
            raise ErroConfiguracao(f'{arquivo.name} fora do formato esperado: {e}') from e

    def _conferir_gravacao(self) -> None:
        try:
            with self.arquivo.open('r+b'):
                pass
        except PermissionError as e:
            raise ErroConfiguracao(f'A planilha de controle está aberta; feche-a e rode de novo: {self.arquivo}') from e

    def da_regional(self, municipio: str) -> list[Registro]:
        """Em ordem de data."""
        return sorted((r for r in self.registros.values() if r.municipio == municipio), key=lambda r: r.data)

    def registrar_passagem(self, registro: Registro) -> None:
        """Fim da passagem do fluxo pela regional: data de execução e
        histórico."""
        registro.exec_geacs_inicio = agora()
        registro.qtd_passagens += 1
        self._historico.append({
            'data_hora': registro.exec_geacs_inicio,
            **{coluna: getattr(registro, coluna) for coluna in _COLUNAS_HISTORICO[1:-1]},
            'erro': registro.ultimo_erro if registro.com_erro else None,
        })
        self.salvar()

    def salvar(self) -> None:
        self._fazer_backup()
        self.arquivo.parent.mkdir(parents=True, exist_ok=True)
        temporario = self.arquivo.with_name(f'~gravando_{os.getpid()}_{self.arquivo.name}')
        self._montar().save(temporario)
        try:
            os.replace(temporario, self.arquivo)
        except PermissionError as e:
            # A cópia tem os passos já feitos no SEI: não é apagada
            a_parte = self.arquivo.with_name(f'{self.arquivo.stem}_{datetime.now():%Y-%m-%d_%H-%M-%S}_NAO_INCORPORADO.xlsx')
            os.replace(temporario, a_parte)
            raise ErroConfiguracao(
                f'A planilha de controle não pôde ser gravada (aberta no Excel?). A versão atualizada está em {a_parte}: substitua a planilha de controle por ela antes de rodar de novo'
            ) from e

    def _fazer_backup(self) -> None:
        if self._backup_feito or not self.arquivo.exists():
            return
        self.dir_backup.mkdir(parents=True, exist_ok=True)
        shutil.copy2(self.arquivo, self.dir_backup / f'{self.arquivo.stem}_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx')
        for antigo in sorted(self.dir_backup.glob(f'{self.arquivo.stem}_*.xlsx'))[:-_BACKUPS_MANTIDOS]:
            antigo.unlink()
        self._backup_feito = True

    def _linha_processo(self, regional: Regional) -> dict:
        registros = self.da_regional(regional.municipio)
        envios = [r.data_conclusao for r in registros if r.situacao == Situacao.ENVIADO]
        linha = {
            'municipio': regional.municipio,
            'num_processo': regional.num_processo,
            'unidade_sei': regional.unidade_sei,
            'email': regional.email,
            'qtd_monitoramentos': len(registros),
            'qtd_envios': len(envios),
            'primeiro_envio': envios[0] if envios else None,
            'ultimo_envio': envios[-1] if envios else None,
        }
        if registros:
            linha |= {coluna: getattr(registros[-1], coluna) for coluna in _COLUNAS_DO_ULTIMO}
        return linha | self._extras_processos.get(regional.municipio, {})

    def _montar(self) -> Workbook:
        wb = Workbook()
        wb.remove(wb.active)
        _gravar_aba(wb, ABA_PROCESSOS, COLUNAS_PROCESSOS, [self._linha_processo(regional) for regional in self.regionais])
        _gravar_aba(wb, ABA_MONITORAMENTOS, COLUNAS, [{coluna: getattr(r, coluna) for coluna in COLUNAS} | r.extras for r in self.registros.values()])
        _gravar_aba(wb, ABA_HISTORICO, _COLUNAS_HISTORICO, self._historico)
        return wb


def _gravar_aba(wb: Workbook, nome: str, colunas: tuple[str, ...], linhas: list[dict]) -> None:
    """As colunas do script e, depois, as acrescentadas à mão."""
    todas = list(dict.fromkeys([*colunas, *(coluna for linha in linhas for coluna in linha)]))
    ws = wb.create_sheet(nome)
    ws.append(todas)
    for linha in linhas:
        ws.append([linha.get(coluna) for coluna in todas])
        cor = _VERMELHO if linha.get('com_erro') else _CINZA if linha.get('situacao') == Situacao.SEM_PENDENCIAS else None
        for celula in ws[ws.max_row]:
            if isinstance(celula.value, datetime):
                celula.number_format = _FORMATO_DATA_HORA
            if cor:
                celula.fill = cor
    ws.freeze_panes = 'C2'
    ws.auto_filter.ref = ws.dimensions
    for coluna in ws.iter_cols():
        coluna[0].font = Font(bold=True)
        coluna[0].alignment = Alignment(vertical='top')
        largura = max(len(str(celula.value or '')) for celula in coluna)
        ws.column_dimensions[get_column_letter(coluna[0].column)].width = min(largura + 3, _LARGURA_MAXIMA)

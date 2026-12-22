"""Leitura da MonitoramentoDeCronograma-aaaa_mm_dd-vN (.csv ou .xlsx).

Só interessam as remessas pendentes de conclusão:

- EMREVISAO e LIBPAGTO: uma pendência por remessa;
- PAGPROC: uma por pagamento, e só se a soma de valor_pagar for zero.

A origem tem várias linhas por remessa: valor_pagar é somado."""

import csv
import logging
import re
from collections.abc import Iterator
from dataclasses import dataclass
from datetime import date, datetime
from enum import StrEnum
from pathlib import Path

import constantes
from erros import ErroConfiguracao
from openpyxl import load_workbook

logger = logging.getLogger(__name__)

COLUNAS_ORIGEM = (
    'regional',
    'municipio',
    'prestador_matricula',
    'prestador_nome',
    'ramo',
    'referencia',
    'pagamento',
    'remessa',
    'situacao',
    'tipo',
    'situacao_cadastramento',
    'data_cadastramento',
    'data_limite_cadastramento',
    'quantidade_dias_cadastramento',
    'valor_pagar',
    'faixa',
)
_PADRAO_VERSAO = re.compile(r'-v(\d+)\.(?:csv|xlsx)$', re.IGNORECASE)
# 1.234,56 ou 1234,56. Recusa 1234.56, que sem o ponto viraria 123456
_PADRAO_VALOR = re.compile(r'-?(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?')


class SituacaoRemessa(StrEnum):
    """Valores da coluna situacao tratados."""

    EM_REVISAO = 'EMREVISAO'
    LIBERADO = 'LIBPAGTO'
    PAG_PROCESSADO = 'PAGPROC'


@dataclass
class Pendencia:
    situacao: SituacaoRemessa
    regional: str
    municipio: str
    prestador_matricula: int
    prestador_nome: str
    ramo: str
    referencia: date
    pagamento: int | None
    remessa: int
    tipo: str
    situacao_cadastramento: str
    data_cadastramento: date
    data_limite_cadastramento: date
    dias_cadastramento: int
    faixa: str
    valor_centavos: int

    @property
    def por_pagamento(self) -> bool:
        return self.situacao == SituacaoRemessa.PAG_PROCESSADO and self.pagamento is not None

    @property
    def identificacao(self) -> tuple:
        """O que torna a pendência única: as linhas iguais nisto são somadas."""
        numero = self.pagamento if self.por_pagamento else self.remessa
        return (self.situacao, self.regional, self.municipio, self.prestador_matricula, self.ramo, self.referencia, self.tipo, numero)


@dataclass(frozen=True)
class Origem:
    arquivo: Path
    versao: int
    pendencias: list[Pendencia]

    def por_regional(self) -> dict[str, list[Pendencia]]:
        grupos: dict[str, list[Pendencia]] = {}
        for pendencia in self.pendencias:
            grupos.setdefault(pendencia.regional, []).append(pendencia)
        return grupos


def arquivo_origem(data: date, versao: int | None = None) -> tuple[Path, int]:
    """A planilha da data e a versão dela. Sem a versão informada, a maior."""
    prefixo = f'{constantes.PREFIXO_ORIGEM}-{data:%Y_%m_%d}'
    achados = [(int(achado[1]), arquivo) for arquivo in constantes.DIR_INPUTS.glob(f'{prefixo}-*') if (achado := _PADRAO_VERSAO.search(arquivo.name))]
    if versao is not None:
        achados = [(numero, arquivo) for numero, arquivo in achados if numero == versao]
    if not achados:
        sufixo = 'vN' if versao is None else f'v{versao}'
        raise ErroConfiguracao(f'Planilha de origem não encontrada em {constantes.DIR_INPUTS}: {prefixo}-{sufixo} (.csv ou .xlsx)')
    maior = max(numero for numero, _ in achados)
    da_versao = [arquivo for numero, arquivo in achados if numero == maior]
    if len(da_versao) > 1:
        raise ErroConfiguracao(f'Mais de um arquivo da mesma versão; deixe só um: {", ".join(sorted(arquivo.name for arquivo in da_versao))}')
    return da_versao[0], maior


# --- Conversão: o CSV tem tudo em texto, com ponto de milhar; o xlsx, tipado ------


def _texto(valor) -> str:
    return ' '.join(str(valor if valor is not None else '').split())


def _inteiro(valor) -> int:
    return int(valor.replace('.', '')) if isinstance(valor, str) else int(valor)


def _centavos(valor) -> int:
    if isinstance(valor, str):
        valor = valor.strip()
        if not _PADRAO_VALOR.fullmatch(valor):
            raise ValueError(f'valor_pagar fora do formato 1.234,56: {valor!r}')
        valor = float(valor.replace('.', '').replace(',', '.'))
    return round(valor * 100)


def _data(valor) -> date:
    """Data do Excel ou texto: dd/mm/aaaa ou aaaa-mm-dd, com ou sem hora."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = valor.strip()[:10]
    return datetime.strptime(texto, '%d/%m/%Y').date() if '/' in texto else date.fromisoformat(texto)


def _pendencia(linha: dict) -> Pendencia:
    pagamento = linha['pagamento']
    return Pendencia(
        situacao=SituacaoRemessa(_texto(linha['situacao'])),
        regional=_texto(linha['regional']),
        municipio=_texto(linha['municipio']),
        prestador_matricula=_inteiro(linha['prestador_matricula']),
        prestador_nome=_texto(linha['prestador_nome']),
        ramo=_texto(linha['ramo']),
        referencia=_data(linha['referencia']),
        pagamento=None if pagamento in {None, ''} else _inteiro(pagamento),
        remessa=_inteiro(linha['remessa']),
        tipo=_texto(linha['tipo']),
        situacao_cadastramento=_texto(linha['situacao_cadastramento']),
        data_cadastramento=_data(linha['data_cadastramento']),
        data_limite_cadastramento=_data(linha['data_limite_cadastramento']),
        dias_cadastramento=_inteiro(linha['quantidade_dias_cadastramento']),
        faixa=_texto(linha['faixa']),
        valor_centavos=_centavos(linha['valor_pagar']),
    )


def _linhas_csv(arquivo: Path) -> Iterator[tuple | list]:
    with arquivo.open(encoding='utf-8-sig', newline='') as f:
        # O separador depende de quem exportou: é o mais frequente no cabeçalho
        cabecalho = f.readline()
        f.seek(0)
        yield from csv.reader(f, delimiter=max(';,\t', key=cabecalho.count))


def _linhas_xlsx(arquivo: Path) -> Iterator[tuple | list]:
    wb = load_workbook(arquivo, read_only=True, data_only=True)
    try:
        yield from wb.worksheets[0].iter_rows(values_only=True)
    finally:
        wb.close()


def _na_competencia(referencia: date) -> bool:
    competencia = f'{referencia:%Y-%m}'
    return (constantes.COMPETENCIA_INICIAL or '') <= competencia <= (constantes.COMPETENCIA_FINAL or '9999-12')


def _agrupar(pendencias: Iterator[Pendencia]) -> list[Pendencia]:
    """Soma o valor das linhas da mesma pendência; os dados de prazo são os da
    linha com mais dias de atraso."""
    grupos: dict[tuple, Pendencia] = {}
    for pendencia in pendencias:
        anterior = grupos.get(pendencia.identificacao)
        if anterior is not None:
            total = anterior.valor_centavos + pendencia.valor_centavos
            if anterior.dias_cadastramento >= pendencia.dias_cadastramento:
                pendencia = anterior  # noqa: PLW2901
            pendencia.valor_centavos = total
        grupos[pendencia.identificacao] = pendencia
    return [p for p in grupos.values() if p.situacao != SituacaoRemessa.PAG_PROCESSADO or p.valor_centavos == 0]


def ler_origem(arquivo: Path, versao: int) -> Origem:
    linhas = _linhas_csv(arquivo) if arquivo.suffix.lower() == '.csv' else _linhas_xlsx(arquivo)
    cabecalho = [_texto(valor) for valor in next(linhas, ())]
    if faltando := [coluna for coluna in COLUNAS_ORIGEM if coluna not in cabecalho]:
        raise ErroConfiguracao(f'{arquivo.name} sem a(s) coluna(s): {", ".join(faltando)}')
    pos_situacao = cabecalho.index('situacao')
    tratadas = set(SituacaoRemessa)
    total = 0

    def pendentes() -> Iterator[Pendencia]:
        nonlocal total
        for numero, linha in enumerate(linhas, start=2):
            total += 1
            if len(linha) <= pos_situacao or linha[pos_situacao] not in tratadas:
                continue
            try:
                pendencia = _pendencia(dict(zip(cabecalho, linha, strict=True)))
            except (ValueError, TypeError) as e:
                raise ErroConfiguracao(f'{arquivo.name}, linha {numero}, com valor inválido: {e}') from e
            if _na_competencia(pendencia.referencia):
                yield pendencia

    pendencias = sorted(_agrupar(pendentes()), key=lambda p: (p.referencia, p.municipio, p.prestador_nome, p.remessa))
    if not total:
        raise ErroConfiguracao(f'{arquivo.name} sem linhas')
    logger.info(f'{arquivo.name}: {total} linha(s), {len(pendencias)} pendência(s)')
    return Origem(arquivo, versao, pendencias)

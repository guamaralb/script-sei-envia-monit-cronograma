"""As regionais: cadastro (DadosRegionais.xlsx) e processo de cada uma no SEI
(Processos e Unidades - Monitoramento). O município liga as duas planilhas e a
coluna regional da origem."""

import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path

import constantes
from erros import ErroConfiguracao, ErroFluxo
from openpyxl import load_workbook

_PADRAO_PROCESSO = re.compile(r'\d{4}\.\d{2}\.\d{7}/\d{4}-\d{2}')


@dataclass(frozen=True)
class Regional:
    municipio: str
    num_processo: str
    unidade_sei: str
    email: str


def normalizar(texto: str) -> str:
    """Sem acentos, espaços repetidos e diferença de maiúsculas."""
    sem_acentos = unicodedata.normalize('NFKD', texto).encode('ascii', 'ignore').decode()
    return ' '.join(sem_acentos.split()).casefold()


def _ler(arquivo: Path, colunas: tuple[str, ...]) -> dict[str, tuple[str, ...]]:
    """As linhas com MUNICIPIO, a primeira das colunas, pelo nome normalizado."""
    if not arquivo.is_file():
        raise ErroConfiguracao(f'Planilha não encontrada: {arquivo}')
    linhas = load_workbook(arquivo, data_only=True).worksheets[0].iter_rows(values_only=True)
    cabecalho = [str(valor or '').strip() for valor in next(linhas, ())]
    if faltando := [coluna for coluna in colunas if coluna not in cabecalho]:
        raise ErroConfiguracao(f'{arquivo.name} sem a(s) coluna(s): {", ".join(faltando)}')
    posicoes = [cabecalho.index(coluna) for coluna in colunas]
    lidas: dict[str, tuple[str, ...]] = {}
    for linha in linhas:
        valores = tuple(' '.join(str(linha[posicao] or '').split()) for posicao in posicoes)
        if not valores[0]:
            continue
        if normalizar(valores[0]) in lidas:
            raise ErroConfiguracao(f'{arquivo.name} com MUNICIPIO repetido: {valores[0]}')
        lidas[normalizar(valores[0])] = valores
    return lidas


def ler_regionais(arq_dados: Path | None = None, arq_processos: Path | None = None) -> dict[str, Regional]:
    """Pelo município normalizado. Dado que falta vem vazio: só impede o envio
    daquela regional."""
    dados = _ler(arq_dados or constantes.arq_dados_regionais(), ('MUNICIPIO', 'UNIDADE SEI', 'EMAIL'))
    arq_processos = arq_processos or constantes.ARQ_PROCESSOS
    processos = _ler(arq_processos, ('MUNICIPIO', 'NUM_PROCESSO'))
    if sem_dados := [valores[0] for chave, valores in processos.items() if chave not in dados]:
        raise ErroConfiguracao(f'Município(s) com processo, mas fora da {constantes.NOME_DADOS_REGIONAIS}: {", ".join(sem_dados)}')
    numeros = [numero for _, numero in processos.values() if numero]
    if repetidos := sorted({numero for numero in numeros if numeros.count(numero) > 1}):
        raise ErroConfiguracao(f'{arq_processos.name} com NUM_PROCESSO repetido: {", ".join(repetidos)}')
    return {chave: Regional(municipio, processos.get(chave, ('', ''))[1], unidade, email) for chave, (municipio, unidade, email) in dados.items()}


def conferir_regional(regional: Regional) -> None:
    """Tudo o que é preciso para chegar ao fim do fluxo no SEI."""
    if not _PADRAO_PROCESSO.fullmatch(regional.num_processo):
        raise ErroFluxo(f'NUM_PROCESSO ausente ou inválido em {constantes.ARQ_PROCESSOS.name}: "{regional.num_processo}"')
    # A sei_automacao só confirma o último endereço digitado: um só por regional
    if not regional.email.endswith(constantes.DOMINIO_EMAIL) or not re.fullmatch(r'[\w.+-]+@[\w.-]+', regional.email):
        raise ErroFluxo(f'EMAIL deve ser um único endereço {constantes.DOMINIO_EMAIL} na {constantes.NOME_DADOS_REGIONAIS}: "{regional.email}"')
    if constantes.ENCAMINHAR_PROCESSO and not regional.unidade_sei:
        raise ErroFluxo(f'UNIDADE SEI vazia na {constantes.NOME_DADOS_REGIONAIS}')

"""Ações no processo aberto (por cima da sei_automacao)."""

import logging

from constantes import UNIDADE_GEACS
from erros import ErroFluxo
from regionais import normalizar
from sei_automacao import acessar_processo, pode_incluir_documento, reabrir_processo
from sei_automacao.exceptions import ProcessoNaoReabrivel
from selenium import webdriver

logger = logging.getLogger(__name__)


def abrir_para_edicao(driver: webdriver.Remote, num_processo: str) -> bool:
    """Abre o processo e, se ele estiver concluído na unidade, reabre. True se
    foi preciso reabrir."""
    acessar_processo(driver, num_processo)
    if pode_incluir_documento(driver):
        return False
    logger.warning('Processo sem "Incluir Documento": reabrindo')
    try:
        reabrir_processo(driver)
    except ProcessoNaoReabrivel as e:
        raise ErroFluxo(f'Processo fechado na unidade, e não foi possível reabrir: {e}') from e
    acessar_processo(driver, num_processo)
    if not pode_incluir_documento(driver):
        raise ErroFluxo('Processo sem "Incluir Documento" mesmo depois de reabrir')
    return True


def ativos(docs: list[dict]) -> list[dict]:
    return [doc for doc in docs if not doc['cancelado']]


def procurar_doc(docs: list[dict], nome_arvore: str) -> str | None:
    """Número do último documento, não cancelado, com o nome."""
    achados = [doc['numero_sei'] for doc in ativos(docs) if doc['nome_arvore'].startswith(nome_arvore)]
    return achados[-1] if achados else None


def docs_depois(docs: list[dict], numero_sei: str) -> list[dict]:
    """Os não cancelados depois do documento (nenhum, se ele não está na
    árvore)."""
    numeros = [doc['numero_sei'] for doc in docs]
    return ativos(docs[numeros.index(numero_sei) + 1 :]) if numero_sei in numeros else []


def da_geacs(doc: dict) -> bool:
    return normalizar(doc['unidade']) == normalizar(UNIDADE_GEACS)

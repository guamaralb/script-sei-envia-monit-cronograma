"""Abertura do navegador, login e troca de unidade no SEI.

Credenciais no .env: SEI_LOGIN, SEI_SENHA e SEI_ORGAO.
"""

import logging
import os

from constantes import UNIDADE_GEACS, URL_SEI
from dotenv import load_dotenv
from erros import ErroConfiguracao
from sei_automacao import efetuar_login, iniciar_sei, trocar_unidade
from selenium import webdriver
from selenium.common.exceptions import InvalidSessionIdException, NoSuchWindowException
from selenium.webdriver.common.by import By
from urllib3.exceptions import MaxRetryError

logger = logging.getLogger(__name__)

# MaxRetryError: o chromedriver não responde mais (ex.: encerrado pelo Ctrl+C
# junto com o navegador)
SESSAO_ENCERRADA = (InvalidSessionIdException, NoSuchWindowException, MaxRetryError)

_CREDENCIAIS = ('SEI_LOGIN', 'SEI_SENHA', 'SEI_ORGAO')


def restaurar_navegador(driver: webdriver.Remote) -> None:
    """Depois de um erro inesperado, a tela pode ficar presa (ex.: janela
    sobre a árvore) e derrubar os processos seguintes: recarrega a página."""
    try:
        driver.switch_to.default_content()
        driver.refresh()
    except Exception:
        logger.warning('Não foi possível recarregar a página depois do erro', exc_info=True)


def conferir_unidade(driver: webdriver.Remote) -> None:
    """A troca de unidade procura a linha que contém o nome, e UNIDADE_GEACS é o
    começo de outra (IPSEMG/GEACS - Utilização)."""
    atual = ' '.join((driver.find_element(By.ID, 'lnkInfraUnidade').get_attribute('textContent') or '').split())
    if atual.startswith(f'{UNIDADE_GEACS} ') or atual.startswith(f'{UNIDADE_GEACS}-'):
        raise ErroConfiguracao(f'O SEI está na unidade {atual}, e não na {UNIDADE_GEACS}')
    if atual != UNIDADE_GEACS:
        logger.warning(f'Não foi possível confirmar a unidade do SEI (lida: "{atual}")')


def abrir_sei() -> webdriver.Remote:
    """Navegador logado, na unidade UNIDADE_GEACS."""
    load_dotenv()
    if faltando := [nome for nome in _CREDENCIAIS if not os.getenv(nome)]:
        raise ErroConfiguracao(f'Credenciais do SEI ausentes no .env: {", ".join(faltando)}')
    logger.info('Iniciando navegador e login no SEI')
    # iniciar_sei já abre a página do SEI (e fecha o navegador se falhar)
    driver = iniciar_sei(URL_SEI, driver_type='chrome')
    try:
        driver.maximize_window()
        efetuar_login(driver, *(os.getenv(nome) for nome in _CREDENCIAIS))
        logger.info(f'Login efetuado; trocando para a unidade {UNIDADE_GEACS}')
        trocar_unidade(driver, UNIDADE_GEACS)
        conferir_unidade(driver)
    except Exception:
        driver.quit()
        raise
    return driver

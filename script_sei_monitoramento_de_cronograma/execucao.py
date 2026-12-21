"""Laço do fluxo: log, navegador, erros por processo e controle."""

import logging
from collections.abc import Callable
from datetime import datetime

from constantes import DIR_LOG
from controle import Controle, Registro
from erros import ErroConfiguracao, ErroFluxo
from log_config import configurar_logging, contexto_processo, formatar_duracao
from sei_automacao.exceptions import UnidadeSemAcessoException
from selenium import webdriver
from sessao_sei import SESSAO_ENCERRADA, abrir_sei, restaurar_navegador

logger = logging.getLogger(__name__)

# Problemas nos dados ou no processo: sem traceback no log
ERROS_ESPERADOS = (ErroFluxo, UnidadeSemAcessoException)

Acao = Callable[[webdriver.Remote, Controle, Registro], None]


def _passar(driver: webdriver.Remote, controle: Controle, registro: Registro, acao: Acao) -> None:
    """Uma passagem. Só os erros que impedem os próximos processos sobem."""
    registro.com_erro = None
    try:
        acao(driver, controle, registro)
    except ERROS_ESPERADOS as e:
        registro.registrar_erro(e)
        logger.warning(registro.ultimo_erro)
    except (ErroConfiguracao, *SESSAO_ENCERRADA) as e:
        registro.registrar_erro(e)
        controle.registrar_passagem(registro)
        raise
    except Exception as e:
        registro.registrar_erro(e)
        logger.exception('Erro inesperado no processo')
        restaurar_navegador(driver)
    controle.registrar_passagem(registro)


def processar(controle: Controle, registros: list[Registro], acao: Acao) -> None:
    """Abre o SEI (só se houver processos) e passa a ação em cada um."""
    if not registros:
        logger.info('Nenhum processo a tratar no SEI')
        return
    tratados: list[Registro] = []
    driver = abrir_sei()
    try:
        for i, registro in enumerate(registros, start=1):
            with contexto_processo(registro.chave):
                logger.info(f'INÍCIO [{i}/{len(registros)}] {registro.num_processo}')
                tratados.append(registro)
                _passar(driver, controle, registro, acao)
                logger.info(f'FIM | {registro.situacao} | Próxima ação: {registro.prox_acao}')
    finally:
        com_erro = [registro for registro in tratados if registro.com_erro]
        logger.info(f'RESUMO: {len(tratados)} de {len(registros)} processo(s) tratado(s), {len(com_erro)} com erro')
        for registro in com_erro:
            logger.info(f'ERRO | {registro.chave} | {registro.num_processo or "-"} | {registro.ultimo_erro}')
        driver.quit()


def executar(script: str, fluxo: Callable[[], None]) -> int:
    """Código de saída: 1 se a execução parou por erro."""
    DIR_LOG.mkdir(parents=True, exist_ok=True)
    inicio = datetime.now()
    arq_log = DIR_LOG / f'{inicio:%Y-%m-%d_%H-%M-%S}_execucao_{script}.log'
    configurar_logging(arq_log)
    logger.info(f'========== INÍCIO DA EXECUÇÃO ({script}) | Log: {arq_log} ==========')
    try:
        fluxo()
    except ErroConfiguracao as e:
        logger.error(f'Execução interrompida: {e}')
        return 1
    except Exception:
        logger.exception('Execução interrompida por erro inesperado')
        return 1
    finally:
        logger.info(f'========== FIM DA EXECUÇÃO ({formatar_duracao(datetime.now() - inicio)}) ==========')
    return 0

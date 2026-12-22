"""Fluxo único (poetry run task geacs_inicio -d 2026/12/21).

Lê a MonitoramentoDeCronograma da data, gera uma planilha por regional com as
remessas pendentes e, no processo já existente de cada uma no SEI: anexa a
planilha, anexa as orientações (se ainda não estiverem lá), envia o e-mail e, se
configurado, encaminha o processo.

Retomada: cada passo concluído é gravado na planilha de controle, e uma nova
execução da mesma data continua do primeiro que falta.
"""

import argparse
import logging
import sys
import time
from datetime import date, datetime
from functools import partial
from pathlib import Path

import constantes
from constantes import FORMATO_DOC, NIVEL_ACESSO, NOME_ORIENTACOES, TAMANHO_MAXIMO_SEI, TIPO_DOC_ORIENTACOES, TIPO_DOC_PLANILHA
from controle import Controle, ProxAcao, Registro, Situacao, agora, montar_chave
from email_regional import montar_email
from erros import ErroConfiguracao, ErroFluxo
from execucao import ERROS_ESPERADOS, executar, processar
from log_config import contexto_processo
from monitoramento import Origem, Pendencia, SituacaoRemessa, arquivo_origem, ler_origem
from planilhas_regionais import gravar_planilha, ler_numeros, montar_nome
from processo_sei import abrir_para_edicao, da_geacs, docs_depois, procurar_doc
from regionais import Regional, conferir_regional, ler_regionais, normalizar
from sei_automacao import acessar_processo, encaminhar_processo, enviar_email, incluir_doc_externo, listar_documentos_arvore
from selenium import webdriver

SCRIPT = 'geacs_inicio'
# Conferência do e-mail na árvore, depois do envio
_TENTATIVAS_EMAIL = 5
_INTERVALO_EMAIL = 2  # segundos

logger = logging.getLogger(__name__)


def ler_data(texto: str) -> date:
    """'2026/12/21' (ou '2026_12_21', como no nome da planilha)."""
    try:
        return datetime.strptime(texto.strip().replace('_', '/'), '%Y/%m/%d').date()
    except ValueError as e:
        raise argparse.ArgumentTypeError(f'"{texto}" não é uma data no formato aaaa/mm/dd (ex.: 2026/12/21)') from e


# --- Planilhas e controle ---------------------------------------------------------


def _preencher_numeros(registro: Registro, origem: Origem, pendencias: list[Pendencia]) -> None:
    por_situacao = {situacao: [p for p in pendencias if p.situacao == situacao] for situacao in SituacaoRemessa}
    registro.planilha_origem, registro.versao_origem = origem.arquivo.name, origem.versao
    registro.nome_planilha = montar_nome(registro.municipio, registro.data)
    referencias = [p.referencia for p in pendencias]
    registro.competencia_inicial = f'{min(referencias):%m/%Y}' if referencias else None
    registro.competencia_final = f'{max(referencias):%m/%Y}' if referencias else None
    registro.qtd_pendencias = len(pendencias)
    registro.qtd_em_revisao = len(por_situacao[SituacaoRemessa.EM_REVISAO])
    registro.qtd_liberado = len(por_situacao[SituacaoRemessa.LIBERADO])
    registro.qtd_pag_zerado = len(por_situacao[SituacaoRemessa.PAG_PROCESSADO])
    registro.qtd_fora_do_prazo = sum(p.dias_cadastramento > 0 for p in pendencias)
    registro.qtd_prestadores = len({p.prestador_matricula for p in pendencias})
    registro.valor_em_revisao = sum(p.valor_centavos for p in por_situacao[SituacaoRemessa.EM_REVISAO]) / 100
    registro.valor_liberado = sum(p.valor_centavos for p in por_situacao[SituacaoRemessa.LIBERADO]) / 100


def _arq_planilha(registro: Registro) -> Path:
    return constantes.DIR_PLANILHAS_GERADAS / registro.nome_arquivo


def _anterior(controle: Controle, registro: Registro) -> Registro | None:
    anteriores = [r for r in controle.da_regional(registro.municipio) if r.data < registro.data]
    return anteriores[-1] if anteriores else None


def _comparar_com_anterior(controle: Controle, registro: Registro) -> None:
    anterior = _anterior(controle, registro)
    if anterior is None or not _arq_planilha(anterior).is_file():
        return
    antes, depois = ler_numeros(_arq_planilha(anterior)), ler_numeros(_arq_planilha(registro))
    registro.data_anterior, registro.qtd_anterior = anterior.data_monitoramento, anterior.qtd_pendencias
    registro.qtd_resolvidas, registro.qtd_novas, registro.qtd_permanecem = len(antes - depois), len(depois - antes), len(antes & depois)


def registrar_planilhas(controle: Controle, origem: Origem, data: date, regionais: dict[str, Regional]) -> list[Registro]:
    """Uma linha no controle e uma planilha por regional; devolve as que faltam
    enviar. A planilha já anexada ao processo não é gerada de novo."""
    grupos = {normalizar(nome): pendencias for nome, pendencias in origem.por_regional().items()}
    pendentes = []
    for chave_regional, regional in regionais.items():
        chave = montar_chave(data, regional.municipio)
        registro = controle.registros.setdefault(chave, Registro(chave=chave, municipio=regional.municipio, data_monitoramento=f'{data:%d/%m/%Y}'))
        if registro.situacao == Situacao.ENVIADO:
            continue
        registro.num_processo, registro.unidade_sei, registro.email = regional.num_processo, regional.unidade_sei, regional.email
        if not registro.num_planilha_sei:
            pendencias = grupos.get(chave_regional, [])
            _preencher_numeros(registro, origem, pendencias)
            gravar_planilha(_arq_planilha(registro), pendencias)
            _comparar_com_anterior(controle, registro)
        if registro.qtd_pendencias:
            registro.situacao, registro.prox_acao = Situacao.PENDENTE, ProxAcao.RODAR_INICIO
            pendentes.append(registro)
        else:
            registro.situacao, registro.prox_acao, registro.com_erro = Situacao.SEM_PENDENCIAS, ProxAcao.NENHUMA, None
    controle.salvar()
    return pendentes


def selecionar_prontos(controle: Controle, registros: list[Registro], regionais: dict[str, Regional]) -> list[Registro]:
    """Os que podem ir ao SEI; os outros ficam com o erro no controle."""
    prontos = []
    for registro in registros:
        try:
            conferir_regional(regionais[normalizar(registro.municipio)])
            if len(registro.nome_planilha) > TAMANHO_MAXIMO_SEI:
                raise ErroFluxo(f'Nome com mais de {TAMANHO_MAXIMO_SEI} caracteres (limite do SEI): {registro.nome_planilha}')
            prontos.append(registro)
        except ERROS_ESPERADOS as e:
            registro.registrar_erro(e)
            with contexto_processo(registro.chave):
                logger.warning(f'Não vai ao SEI | {registro.ultimo_erro}')
            controle.registrar_passagem(registro)
    return prontos


# --- SEI ------------------------------------------------------------------------------


def _registrar_retorno(controle: Controle, registro: Registro, docs: list[dict]) -> None:
    """O que a regional incluiu no processo desde o monitoramento anterior."""
    anterior = _anterior(controle, registro)
    if anterior is None or not anterior.num_email_sei:
        return
    retorno = [doc for doc in docs_depois(docs, anterior.num_email_sei) if not da_geacs(doc)]
    registro.qtd_docs_retorno_anterior = len(retorno)
    if retorno:
        registro.ultimo_doc_retorno_anterior = f'{retorno[-1]["nome_arvore"]} {retorno[-1]["numero_sei"]} ({retorno[-1]["unidade"]})'


def _anexar(driver: webdriver.Remote, registro: Registro, docs: list[dict], tipo_doc: str, nome: str, arquivo: Path) -> str:
    """Número do documento. Já pode estar na árvore: as orientações, de outro
    monitoramento; a planilha, de uma execução que caiu depois de anexar."""
    nome_arvore = f'{tipo_doc} {nome}'
    if numero := procurar_doc(docs, nome_arvore):
        logger.info(f'Já está no processo: {nome_arvore} ({numero})')
        return numero
    acessar_processo(driver, registro.num_processo)
    # O SEI avisa se já houver, em outro processo, documento com o mesmo nome
    incluir_doc_externo(
        driver,
        tipo_doc=tipo_doc,
        num=nome,
        formato=FORMATO_DOC,
        data=f'{agora():%d/%m/%Y}',
        path_anexo=arquivo,
        nivel_acesso=NIVEL_ACESSO,
        fecha_alerta_doc_ja_existe=tipo_doc == TIPO_DOC_ORIENTACOES,
    )
    numero = procurar_doc(listar_documentos_arvore(driver), nome_arvore)
    if not numero:
        raise ErroFluxo(f'{nome_arvore}: anexado, mas não encontrado na árvore. Confira no SEI antes de rodar de novo')
    logger.info(f'Anexado: {nome_arvore} ({numero})')
    return numero


def _email_da_planilha(driver: webdriver.Remote, registro: Registro) -> str | None:
    """O e-mail da GEACS depois da planilha deste monitoramento."""
    docs = docs_depois(listar_documentos_arvore(driver), registro.num_planilha_sei)
    return next((doc['numero_sei'] for doc in docs if doc['nome_arvore'].startswith('E-mail') and da_geacs(doc)), None)


def _esperar_email(driver: webdriver.Remote, registro: Registro) -> str | None:
    """O e-mail recém-enviado. Reabre o processo a cada tentativa: a enviar_email
    se satisfaz com qualquer "E-mail" da árvore, e o de um monitoramento anterior
    a faz voltar antes de a árvore recarregar."""
    for tentativa in range(_TENTATIVAS_EMAIL):
        if tentativa:
            time.sleep(_INTERVALO_EMAIL)
        acessar_processo(driver, registro.num_processo)
        if numero := _email_da_planilha(driver, registro):
            return numero
    return None


def _enviar_email(driver: webdriver.Remote, registro: Registro) -> None:
    # Pode já estar na árvore, se a execução anterior caiu depois do envio
    numero = _email_da_planilha(driver, registro)
    if numero:
        logger.warning(f'O processo já tem e-mail depois da planilha ({numero}); não será enviado outro')
    else:
        acessar_processo(driver, registro.num_processo)
        assunto, corpo = montar_email(registro)
        enviar_email(driver, constantes.EMAIL_REMETENTE, [registro.email], assunto, corpo, NIVEL_ACESSO)
        numero = _esperar_email(driver, registro)
        if not numero:
            raise ErroFluxo('E-mail enviado, mas não encontrado na árvore. Confira no SEI antes de rodar de novo')
    registro.num_email_sei, registro.data_envio_email = numero, agora()
    logger.info(f'E-mail: {numero}')


def processar_envio(driver: webdriver.Remote, controle: Controle, registro: Registro) -> None:
    if abrir_para_edicao(driver, registro.num_processo):
        registro.processo_reaberto = 'SIM'
    docs = listar_documentos_arvore(driver)
    if not registro.num_planilha_sei:
        _registrar_retorno(controle, registro, docs)
        registro.num_planilha_sei = _anexar(driver, registro, docs, TIPO_DOC_PLANILHA, registro.nome_planilha, _arq_planilha(registro))
        registro.data_inclusao_planilha = agora()
        controle.salvar()
    if not registro.num_orientacoes_sei:
        registro.num_orientacoes_sei = _anexar(driver, registro, docs, TIPO_DOC_ORIENTACOES, NOME_ORIENTACOES, constantes.ARQ_ORIENTACOES)
        controle.salvar()
    if not registro.num_email_sei:
        _enviar_email(driver, registro)
        controle.salvar()
    if constantes.ENCAMINHAR_PROCESSO and not registro.data_encaminhamento:
        acessar_processo(driver, registro.num_processo)
        encaminhar_processo(driver, registro.unidade_sei, manter_aberto=True)
        registro.data_encaminhamento = agora()
        controle.salvar()
        logger.info(f'Processo encaminhado: {registro.unidade_sei}')
    registro.situacao, registro.prox_acao, registro.data_conclusao = Situacao.ENVIADO, ProxAcao.AGUARDAR, agora()


def fluxo(data: date, versao: int | None = None) -> None:
    regionais = ler_regionais()
    controle = Controle(list(regionais.values()))
    if not constantes.ARQ_ORIENTACOES.is_file():
        raise ErroConfiguracao(f'Orientações não encontradas: {constantes.ARQ_ORIENTACOES}')
    origem = ler_origem(*arquivo_origem(data, versao))
    try:
        pendentes = registrar_planilhas(controle, origem, data, regionais)
        logger.info(f'{len(regionais)} regional(is); {len(pendentes)} a enviar')
        if not constantes.ENVIO_LIBERADO:
            logger.warning(f'Envio não liberado (ENVIO_LIBERADO, em constantes.py): confira as planilhas em {constantes.DIR_PLANILHAS_GERADAS} e o controle')
            return
        processar(controle, selecionar_prontos(controle, pendentes, regionais), processar_envio)
    finally:
        # No fim, para não se perder no log
        for nome, pendencias in origem.por_regional().items():
            if normalizar(nome) not in regionais:
                logger.error(f'NÃO TRATADA: regional "{nome}" ({len(pendencias)} pendência(s)), fora da {constantes.NOME_DADOS_REGIONAIS}')


def main() -> int:
    parser = argparse.ArgumentParser(description='Envia às regionais, pelo SEI, as remessas pendentes do Monitoramento de Cronograma')
    parser.add_argument('-d', '--data', type=ler_data, required=True, metavar='aaaa/mm/dd', help='data da planilha MonitoramentoDeCronograma (ex.: 2026/12/21)')
    parser.add_argument('-v', '--versao', type=int, metavar='n', help='versão da planilha (ex.: 1 para -v1); sem ela, a maior da data')
    args = parser.parse_args()
    return executar(SCRIPT, partial(fluxo, args.data, args.versao))


if __name__ == '__main__':
    sys.exit(main())

import argparse
from datetime import date, datetime

import constantes
import pytest
from erros import ErroConfiguracao, ErroFluxo
from main_geacs_inicio import ler_data
from monitoramento import COLUNAS_ORIGEM, SituacaoRemessa, arquivo_origem, ler_origem
from openpyxl import load_workbook
from planilhas_regionais import gravar_planilha, ler_numeros, montar_nome
from regionais import Regional, conferir_regional, ler_regionais

from tests.conftest import DATA, gravar_xlsx, linha

NUMERO = '2010.01.0061319/2026-53'


def test_ler_data():
    assert ler_data('2026/12/21') == ler_data('2026_12_21') == date(2026, 12, 21)
    for invalida in ('21/12/2026', '2026/02/31', '2026-12-21'):
        with pytest.raises(argparse.ArgumentTypeError):
            ler_data(invalida)


def test_versao(gravar_origem):
    antiga, nova = gravar_origem([], versao=2), gravar_origem([], versao=10)
    assert arquivo_origem(DATA) == (nova, 10)
    assert arquivo_origem(DATA, 2) == (antiga, 2)
    with pytest.raises(ErroConfiguracao, match='v3'):
        arquivo_origem(DATA, 3)
    nova.with_suffix('.xlsx').write_bytes(b'')
    with pytest.raises(ErroConfiguracao, match='mesma versão'):
        arquivo_origem(DATA)


def test_agrupamento(gravar_origem):
    arquivo = gravar_origem([
        linha(valor='1.000,50'),
        linha(valor='62,4', quantidade_dias_cadastramento='5', faixa='1) FORA'),
        linha(remessa='3', situacao='PAGEFET'),
        # Mesmo pagamento: a soma não é zero
        linha(remessa='4', situacao='PAGPROC', pagamento='10', valor='0'),
        linha(remessa='5', situacao='PAGPROC', pagamento='10', valor='80'),
        # Zerados: um pagamento com duas remessas e uma remessa sem pagamento
        linha(remessa='6', situacao='PAGPROC', pagamento='11', valor='0'),
        linha(remessa='7', situacao='PAGPROC', pagamento='11', valor='0'),
        linha(remessa='8', situacao='PAGPROC', valor='0'),
    ])
    pendencias = ler_origem(arquivo, 1).pendencias
    revisao = [p for p in pendencias if p.situacao == SituacaoRemessa.EM_REVISAO]
    assert [(p.valor_centavos, p.faixa, p.remessa) for p in revisao] == [(106290, '1) FORA', 2000000001)]
    assert [(p.pagamento, p.remessa) for p in pendencias if p.situacao == SituacaoRemessa.PAG_PROCESSADO] == [(11, 6), (None, 8)]

    destino = arquivo.parent / 'gerada.xlsx'
    gravar_planilha(destino, pendencias)
    assert load_workbook(destino).sheetnames == ['RESUMO', 'EM REVISAO', 'PAGAMENTO PROCESSADO ZERADO']
    assert ler_numeros(destino) == {'R2000000001', 'P11', 'R8'}


def test_xlsx_igual_ao_csv(gravar_origem):
    do_csv = gravar_origem([linha()])
    tipada = linha() | {
        'prestador_matricula': 48398,
        'remessa': 2000000001,
        'pagamento': None,
        'referencia': datetime(2026, 11, 1),
        'data_cadastramento': datetime(2026, 12, 9),
        'data_limite_cadastramento': datetime(2026, 12, 10),
        'quantidade_dias_cadastramento': -1,
        'valor_pagar': 1000.5,
    }
    do_xlsx = do_csv.with_suffix('.xlsx')
    gravar_xlsx(do_xlsx, [COLUNAS_ORIGEM, tuple(tipada.values())])
    assert ler_origem(do_xlsx, 1).pendencias == ler_origem(do_csv, 1).pendencias


def test_datas_em_texto_dd_mm_aaaa(gravar_origem):
    iso = ler_origem(gravar_origem([linha()]), 1).pendencias
    datas = {'referencia': '01/11/2026', 'data_cadastramento': '09/12/2026', 'data_limite_cadastramento': '10/12/2026'}
    do_csv = gravar_origem([linha(**datas)])
    do_xlsx = do_csv.with_suffix('.xlsx')
    gravar_xlsx(do_xlsx, [COLUNAS_ORIGEM, tuple((linha() | datas).values())])
    assert ler_origem(do_csv, 1).pendencias == ler_origem(do_xlsx, 1).pendencias == iso


@pytest.mark.parametrize('separador', [',', '\t'])
def test_separador_do_csv(gravar_origem, separador):
    arquivo = gravar_origem([linha(valor='1000')])
    esperado = ler_origem(arquivo, 1).pendencias
    arquivo.write_text(arquivo.read_text(encoding='utf-8').replace(';', separador), encoding='utf-8')
    assert ler_origem(arquivo, 1).pendencias == esperado


def test_competencias(gravar_origem, monkeypatch):
    arquivo = gravar_origem([linha(remessa=str(ano), referencia=f'{ano}-12-01') for ano in (2021, 2022, 2025, 2026)])
    monkeypatch.setattr(constantes, 'COMPETENCIA_INICIAL', '2022-01')
    monkeypatch.setattr(constantes, 'COMPETENCIA_FINAL', '2025-12')
    assert [p.remessa for p in ler_origem(arquivo, 1).pendencias] == [2022, 2025]


def test_origem_invalida(gravar_origem, pasta):
    with pytest.raises(ErroConfiguracao, match='linha 3'):
        ler_origem(gravar_origem([linha(), linha(valor='#N/A')]), 1)
    with pytest.raises(ErroConfiguracao, match='30417.39'):
        ler_origem(gravar_origem([linha(valor='30417.39')]), 1)
    sem_valor = pasta / 'x.csv'
    sem_valor.write_text(';'.join(c for c in COLUNAS_ORIGEM if c != 'valor_pagar'), encoding='utf-8')
    with pytest.raises(ErroConfiguracao, match='valor_pagar'):
        ler_origem(sem_valor, 1)


@pytest.mark.parametrize(
    ('numero', 'email', 'erro'),
    [('', 'a@ipsemg.mg.gov.br', 'NUM_PROCESSO'), (NUMERO, 'almenara@ipsemg.mg', 'EMAIL'), (NUMERO, 'a@ipsemg.mg.gov.br; b@ipsemg.mg.gov.br', 'EMAIL')],
)
def test_regional_incompleta(numero, email, erro):
    with pytest.raises(ErroFluxo, match=erro):
        conferir_regional(Regional('X', numero, '', email))


@pytest.mark.skipif(not (constantes.ARQ_PROCESSOS.is_file() and constantes.arq_dados_regionais().is_file()), reason='planilhas reais fora do git')
def test_planilhas_reais_das_regionais():
    regionais = ler_regionais()
    assert len(regionais) == 38
    assert all(r.num_processo and len(montar_nome(r.municipio, DATA)) <= constantes.TAMANHO_MAXIMO_SEI for r in regionais.values())

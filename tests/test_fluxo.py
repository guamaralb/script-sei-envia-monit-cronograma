from datetime import date

import constantes
import main_geacs_inicio
import pytest
from controle import Situacao
from erros import ErroConfiguracao
from openpyxl import load_workbook

from tests.conftest import DATA, PROC_ITAUNA, PROC_UBA, PROC_UBERABA, linha

DOCS = ['Planilha Remessas-UBA-2026_12_21', 'PDF Orientações por situação da remessa - 2026', 'E-mail']
PROXIMA = date(2027, 1, 20)


def aba(ambiente, nome):
    linhas = list(load_workbook(ambiente / 'controle' / 'controle.xlsx')[nome].values)
    return [dict(zip(linhas[0], valores, strict=True)) for valores in linhas[1:]]


def test_envio(ambiente, sei, rodar):
    registros = rodar()
    uba = registros['UBA']
    assert (uba.situacao, uba.num_processo, uba.qtd_em_revisao, uba.valor_em_revisao, uba.com_erro) == (Situacao.ENVIADO, PROC_UBA, 1, 1000.5, None)
    assert sei.nomes(PROC_UBA) == DOCS
    assert registros['ITAUNA'].situacao == Situacao.SEM_PENDENCIAS
    assert sei.nomes(PROC_ITAUNA) == []
    processo, para, assunto, corpo = sei.emails[0]
    assert (processo, para) == (PROC_UBA, ['uba@ipsemg.mg.gov.br'])
    assert '11/2026 a 11/2026' in assunto
    assert f'processo SEI {PROC_UBA} a planilha "Remessas-UBA-2026_12_21"' in corpo
    assert '{' not in assunto + corpo
    assert not sei.envios

    processos = {linha['municipio']: linha for linha in aba(ambiente, 'processos')}
    assert set(processos) == {'UBA', 'UBERABA', 'ITAUNA'}
    assert (processos['UBA']['qtd_envios'], processos['ITAUNA']['qtd_envios']) == (1, 0)
    assert len(aba(ambiente, 'historico')) == 2


def test_email_demora_a_aparecer_na_arvore(ambiente, sei, rodar, monkeypatch):
    monkeypatch.setattr(main_geacs_inicio, '_INTERVALO_EMAIL', 0)
    sei.atraso_email = 2
    registros = rodar()
    assert all(registros[m].situacao == Situacao.ENVIADO for m in ('UBA', 'UBERABA'))
    assert len(sei.emails) == 2


def test_email_nao_encontrado_nao_e_reenviado(ambiente, sei, rodar, monkeypatch):
    monkeypatch.setattr(main_geacs_inicio, '_INTERVALO_EMAIL', 0)
    sei.atraso_email = 99
    assert 'não encontrado na árvore' in rodar()['UBA'].ultimo_erro
    sei.atraso_email = sei._ocultos = 0
    registros = rodar()
    assert all(registros[m].situacao == Situacao.ENVIADO for m in ('UBA', 'UBERABA'))
    assert len(sei.emails) == 2


def test_rodar_de_novo_nao_repete(ambiente, sei, rodar, gravar_origem):
    rodar()
    # Nem com uma versão nova da mesma data
    gravar_origem([linha(remessa='2.000.000.009')], versao=2)
    rodar()
    assert (len(sei.emails), sei.logins) == (2, 1)


@pytest.mark.parametrize('funcao', ['acessar_processo', 'listar_documentos_arvore', 'incluir_doc_externo', 'enviar_email'])
@pytest.mark.parametrize('momento', ['falhar_em', 'falhar_depois_de'])
def test_retomada(ambiente, sei, rodar, momento, funcao):
    setattr(sei, momento, funcao)
    registros = rodar()
    assert all(registros[m].com_erro and registros[m].situacao == Situacao.PENDENTE for m in ('UBA', 'UBERABA'))
    setattr(sei, momento, None)
    registros = rodar()
    assert all(registros[m].situacao == Situacao.ENVIADO and not registros[m].com_erro for m in ('UBA', 'UBERABA'))
    assert sei.nomes(PROC_UBA) == DOCS
    assert len(sei.emails) == 2


def test_proximo_monitoramento_reusa_o_processo(ambiente, sei, rodar, gravar_origem):
    gravar_origem([linha(), linha(remessa='2.000.000.003')])
    rodar()
    sei.novo_doc(PROC_UBA, 'Ofício 1', 'IPSEMG/UR-Ubá', cancelado=True)
    sei.novo_doc(PROC_UBA, 'Despacho 7', 'IPSEMG/UR-Ubá')
    gravar_origem([linha(), linha(remessa='2.000.000.004'), linha(remessa='2.000.000.005')], PROXIMA)
    uba = rodar(PROXIMA)['UBA']
    assert (uba.data_anterior, uba.qtd_anterior, uba.qtd_resolvidas, uba.qtd_novas, uba.qtd_permanecem) == ('21/12/2026', 2, 1, 2, 1)
    assert uba.qtd_docs_retorno_anterior == 1
    assert uba.ultimo_doc_retorno_anterior.startswith('Despacho 7')
    # As orientações não são anexadas de novo
    assert sei.nomes(PROC_UBA) == [*DOCS, 'Ofício 1', 'Despacho 7', 'Planilha Remessas-UBA-2027_01_20', 'E-mail']
    processo = aba(ambiente, 'processos')[0]
    assert (processo['qtd_monitoramentos'], processo['qtd_envios'], processo['data_monitoramento']) == (2, 2, '20/01/2027')


def test_processo_fechado_e_reaberto(ambiente, sei, rodar):
    sei.fechados.add(PROC_UBA)
    registros = rodar()
    assert (registros['UBA'].processo_reaberto, registros['UBERABA'].processo_reaberto) == ('SIM', None)
    assert registros['UBA'].situacao == Situacao.ENVIADO


def test_encaminhar(ambiente, sei, rodar, monkeypatch):
    monkeypatch.setattr(constantes, 'ENCAMINHAR_PROCESSO', True)
    registros = rodar()
    assert sei.envios == [(PROC_UBA, 'IPSEMG/UR-Ubá')]
    # Sem a UNIDADE SEI, nada é feito no processo
    assert 'UNIDADE SEI vazia' in registros['UBERABA'].ultimo_erro
    assert sei.nomes(PROC_UBERABA) == []


def test_envio_nao_liberado_so_gera_as_planilhas(ambiente, sei, rodar, monkeypatch):
    monkeypatch.setattr(constantes, 'ENVIO_LIBERADO', False)
    assert rodar()['UBA'].situacao == Situacao.PENDENTE
    assert (ambiente / 'geradas' / 'Remessas-UBA-2026_12_21.xlsx').is_file()
    assert sei.logins == 0


def test_regional_desconhecida_nao_impede_as_outras(ambiente, sei, rodar, gravar_origem, caplog):
    gravar_origem([linha(), linha('FORAMG')])
    assert rodar()['UBA'].situacao == Situacao.ENVIADO
    assert 'NÃO TRATADA: regional "FORAMG"' in caplog.text


def test_colunas_acrescentadas_a_mao_sao_mantidas(ambiente, sei, rodar):
    rodar()
    arquivo = ambiente / 'controle' / 'controle.xlsx'
    wb = load_workbook(arquivo)
    for nome in ('processos', 'monitoramentos'):
        ws = wb[nome]
        ws.cell(1, ws.max_column + 1, 'minha_nota')
        ws.cell(2, ws.max_column, 'ligar')
    wb.save(arquivo)
    rodar()
    assert [aba(ambiente, nome)[0]['minha_nota'] for nome in ('processos', 'monitoramentos')] == ['ligar', 'ligar']


def test_origem_ausente(pasta, sei, rodar):
    with pytest.raises(ErroConfiguracao, match='não encontrada'):
        rodar(DATA)

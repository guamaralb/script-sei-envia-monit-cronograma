import csv
from datetime import date

import constantes
import controle
import main_geacs_inicio
import pytest
from monitoramento import COLUNAS_ORIGEM
from openpyxl import Workbook

from tests.sei_falso import SEIFalso

DATA = date(2026, 12, 21)
PROC_UBA, PROC_UBERABA, PROC_ITAUNA = '2010.01.0000001/2026-01', '2010.01.0000002/2026-02', '2010.01.0000003/2026-03'


def linha(regional='UBA', remessa='2.000.000.001', situacao='EMREVISAO', valor='1.000,50', **outros):
    padrao = dict(
        zip(
            COLUNAS_ORIGEM,
            (regional, 'CIDADE', '48.398', 'HOSPITAL X', 'HOSP', '2026-11-01', '', remessa, situacao, 'XML', 'NO PRAZO', '2026-12-09', '2026-12-10', '-1', valor, '0) NO PRAZO'),
            strict=True,
        )
    )
    return padrao | outros


def gravar_xlsx(arquivo, linhas):
    wb = Workbook()
    for valores in linhas:
        wb.active.append(valores)
    wb.save(arquivo)


@pytest.fixture
def pasta(tmp_path, monkeypatch):
    """Pastas e planilhas das regionais temporárias; envio liberado."""
    monkeypatch.setattr(constantes, 'DIR_INPUTS', tmp_path)
    monkeypatch.setattr(constantes, 'DIR_PLANILHAS_GERADAS', tmp_path / 'geradas')
    monkeypatch.setattr(constantes, 'ARQ_PROCESSOS', tmp_path / 'processos.xlsx')
    monkeypatch.setattr(constantes, 'ARQ_ORIENTACOES', tmp_path / 'orientacoes.pdf')
    monkeypatch.setattr(constantes, 'ENVIO_LIBERADO', True)
    monkeypatch.setattr(constantes, 'ENCAMINHAR_PROCESSO', False)
    monkeypatch.setattr(constantes, 'COMPETENCIA_INICIAL', None)
    monkeypatch.setattr(constantes, 'COMPETENCIA_FINAL', None)
    monkeypatch.setattr(controle.Controle.__init__, '__defaults__', (tmp_path / 'controle' / 'controle.xlsx', tmp_path / 'backup'))
    (tmp_path / 'orientacoes.pdf').write_bytes(b'%PDF')
    gravar_xlsx(
        tmp_path / 'DadosRegionais.xlsx',
        [
            ('MUNICIPIO', 'UNIDADE SEI', 'EMAIL'),
            ('UBA', 'IPSEMG/UR-Ubá', 'uba@ipsemg.mg.gov.br'),
            ('UBERABA', None, 'uberaba@ipsemg.mg.gov.br '),
            ('ITAUNA', None, 'itauna@ipsemg.mg.gov.br'),
        ],
    )
    gravar_xlsx(tmp_path / 'processos.xlsx', [('MUNICIPIO', 'NUM_PROCESSO'), ('UBÁ', PROC_UBA), ('UBERABA', PROC_UBERABA), ('ITAÚNA', PROC_ITAUNA)])
    return tmp_path


@pytest.fixture
def gravar_origem(pasta):
    def _gravar(linhas, data=DATA, versao=1):
        arquivo = pasta / f'MonitoramentoDeCronograma-{data:%Y_%m_%d}-v{versao}.csv'
        with arquivo.open('w', encoding='utf-8', newline='') as f:
            escritor = csv.DictWriter(f, COLUNAS_ORIGEM, delimiter=';')
            escritor.writeheader()
            escritor.writerows(linhas)
        return arquivo

    return _gravar


@pytest.fixture
def ambiente(pasta, gravar_origem):
    """UBA e UBERABA com pendências; ITAUNA sem."""
    gravar_origem([linha(), linha('UBERABA', '2.000.000.002')])
    return pasta


@pytest.fixture
def sei(monkeypatch):
    falso = SEIFalso([PROC_UBA, PROC_UBERABA, PROC_ITAUNA])
    falso.instalar(monkeypatch)
    return falso


@pytest.fixture
def rodar():
    def _rodar(data=DATA, versao=None):
        main_geacs_inicio.fluxo(data, versao)
        # Relido do arquivo
        return {r.municipio: r for r in controle.Controle([]).registros.values() if r.data == data}

    return _rodar

class ErroFluxo(Exception):
    """Problema esperado em um processo (dado faltando, documento fora do
    padrão): vai para a planilha de controle, sem traceback, e a execução
    segue para o próximo."""


class ErroConfiguracao(Exception):
    """Problema que afetaria todos os processos (marcador não cadastrado,
    planilha de origem ausente ou fora do formato): para a execução."""

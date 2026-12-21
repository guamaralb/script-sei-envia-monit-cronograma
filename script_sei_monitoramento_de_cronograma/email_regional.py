"""E-mail enviado à regional pelo SEI, no processo dela."""

from constantes import NOME_ORIENTACOES

_ASSUNTO = 'Monitoramento de remessas pendentes da Rede Credenciada - {municipio} - Competências {inicio} a {fim}'
_CORPO = """À Unidade Regional de {municipio},

A Gerência de Auditoria e Contas da Saúde (GEACS) está realizando o monitoramento das remessas de faturamento da Rede Credenciada que permanecem pendentes de conclusão, com o objetivo de promover, em conjunto com as Unidades Regionais, a regularização dos processos e a adequada efetivação das etapas de auditoria, processamento e pagamento.

Nesse sentido, incluímos no processo SEI {num_processo} a planilha "{nome_planilha}", com a relação consolidada das remessas das competências de {inicio} a {fim} que, em {data}, permaneciam com status "Em Revisão" ({qtd_em_revisao}), "Liberado para Pagamento" ({qtd_liberado}) e "Pagamento Processado" com valor a pagar igual a zero ({qtd_pag_zerado}), para conferência, adoção das providências cabíveis e retorno quanto ao andamento das tratativas.

Para auxiliar a análise das remessas relacionadas, consta também no processo o documento "{orientacoes}", contendo orientações específicas para tratamento de cada situação identificada na planilha.

Ressaltamos que, conforme disposto nos normativos e fluxos institucionais vigentes, compete às Unidades Regionais o acompanhamento do faturamento dos prestadores credenciados sob seu polo de atuação, incluindo o monitoramento das etapas do processo e a adoção das medidas necessárias para sua conclusão tempestiva.

Considerando o período das competências em análise e a necessidade de mitigação de riscos relacionados à prescrição de despesas, solicitamos especial atenção à conferência e regularização das remessas encaminhadas, priorizando-se, sempre que possível, a análise em ordem cronológica das competências mais antigas.

A GEACS acompanhará periodicamente a evolução das remessas relacionadas e poderá solicitar informações complementares sobre as providências adotadas e eventuais dificuldades identificadas durante a regularização dos processos.

As dúvidas técnicas relacionadas às remessas em revisão poderão ser direcionadas aos respectivos departamentos de auditoria responsáveis pelo atendimento da regional.

Contamos mais uma vez com o apoio e colaboração dessa Unidade Regional para a conclusão das pendências identificadas.

Permanecemos à disposição para esclarecimentos, que poderão ser encaminhados por e-mail para faturamento.pagamento@ipsemg.mg.gov.br.

Atenciosamente,
Gerência de Auditoria e Contas da Saúde - GEACS"""


def montar_email(registro) -> tuple[str, str]:
    """Assunto e corpo."""
    campos = {
        'municipio': registro.municipio,
        'num_processo': registro.num_processo,
        'nome_planilha': registro.nome_planilha,
        'inicio': registro.competencia_inicial,
        'fim': registro.competencia_final,
        'data': registro.data_monitoramento,
        'qtd_em_revisao': registro.qtd_em_revisao,
        'qtd_liberado': registro.qtd_liberado,
        'qtd_pag_zerado': registro.qtd_pag_zerado,
        'orientacoes': NOME_ORIENTACOES,
    }
    return _ASSUNTO.format(**campos), _CORPO.format(**campos)

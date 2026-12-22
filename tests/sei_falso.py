"""SEI simulado em memória: substitui as funções da sei_automacao nos módulos
do script."""

import execucao
import main_geacs_inicio
import processo_sei
from constantes import UNIDADE_GEACS

_MODULOS = (main_geacs_inicio, processo_sei)


class DriverFalso:
    def quit(self):
        pass


class SEIFalso:
    def __init__(self, processos):
        self.docs: dict[str, list[dict]] = {numero: [] for numero in processos}
        self.fechados: set[str] = set()
        self.emails: list[tuple] = []
        self.envios: list[tuple[str, str]] = []
        self.falhar_em: str | None = None  # nome da função que levanta erro
        self.falhar_depois_de: str | None = None  # a ação é feita, e então falha
        self.logins = 0
        self.atraso_email = 0  # reaberturas até o e-mail aparecer na árvore
        self._ocultos = 0
        self._atual: str | None = None
        self._numero = 1000

    def instalar(self, monkeypatch):
        for modulo in _MODULOS:
            for nome in dir(type(self)):
                if not nome.startswith('_') and hasattr(modulo, nome):
                    monkeypatch.setattr(modulo, nome, self._com_falha(nome))
        monkeypatch.setattr(execucao, 'abrir_sei', self._abrir)
        monkeypatch.setattr(execucao, 'restaurar_navegador', lambda driver: None)

    def _abrir(self):
        self.logins += 1
        return DriverFalso()

    def _com_falha(self, nome):
        def chamar(driver, *args, **kwargs):
            if self.falhar_em == nome:
                raise RuntimeError(f'falha em {nome}')
            resultado = getattr(self, nome)(*args, **kwargs)
            if self.falhar_depois_de == nome:
                raise RuntimeError(f'falha depois de {nome}')
            return resultado

        return chamar

    def novo_doc(self, processo, nome, unidade=UNIDADE_GEACS, *, cancelado=False):
        self._numero += 1
        self.docs[processo].append({'numero_sei': str(self._numero), 'nome_arvore': nome, 'unidade': unidade, 'cancelado': cancelado})
        return str(self._numero)

    def nomes(self, processo):
        return [doc['nome_arvore'] for doc in self.docs[processo]]

    # --- funções da sei_automacao -------------------------------------------

    def acessar_processo(self, num_processo):
        assert num_processo in self.docs
        self._atual = num_processo
        self._ocultos = max(self._ocultos - 1, 0)

    def pode_incluir_documento(self):
        return self._atual not in self.fechados

    def reabrir_processo(self):
        self.fechados.discard(self._atual)

    def listar_documentos_arvore(self):
        docs = self.docs[self._atual]
        return [dict(doc) for doc in (docs[:-1] if self._ocultos else docs)]

    def incluir_doc_externo(self, *, tipo_doc, num, formato, data, path_anexo, nivel_acesso, fecha_alerta_doc_ja_existe):
        assert path_anexo.is_file()
        assert self._atual not in self.fechados
        self.novo_doc(self._atual, f'{tipo_doc} {num}')

    def enviar_email(self, email_de, emails_para, assunto, corpo_email, nivel_acesso):
        self.emails.append((self._atual, emails_para, assunto, corpo_email))
        self.novo_doc(self._atual, 'E-mail')
        # A árvore na tela continua a de antes do envio até reabrir o processo
        self._ocultos = 1 + self.atraso_email

    def encaminhar_processo(self, unidade, manter_aberto):
        assert manter_aberto
        self.envios.append((self._atual, unidade))

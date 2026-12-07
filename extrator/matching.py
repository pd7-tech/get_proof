"""Localiza as páginas de cada funcionário nos PDFs.

As regras de `find_account_pages` são as da versão original. A única diferença
é de desempenho: `IndicePaginas` calcula uma vez por página o que antes era
recalculado para cada funcionário, e descarta páginas que não podem conter a
conta procurada.
"""
import re
from functools import lru_cache

from .textos import extract_bank_fields, normalize_account

# Tamanho máximo das sequências de dígitos indexadas por página.
_TAMANHO_INDICE = 4


@lru_cache(maxsize=4096)
def _padrao_numero(number):
    """Número exato com separadores opcionais entre os dígitos (regra original)."""
    pattern = r'(?<!\d)' + r'[\s\-\.]*'.join(number) + r'(?:[\s\-\.]*\d)?(?!\d)'
    return re.compile(pattern)


def find_exact_number(number, text):
    """
    Busca número exato no texto, garantindo que não é parte de outro número.
    O número deve ser exatamente igual ao que está na planilha.
    """
    if not number or not text:
        return False
    return _padrao_numero(number).search(text) is not None


class IndicePaginas:
    """Dados por página usados na busca, calculados uma única vez por PDF."""

    def __init__(self, pages):
        self.paginas = []  # (num, credited_section, conta_pdf, agencia_pdf, digitos)
        self.por_sequencia = {}
        for num, data in pages.items():
            credited_section = data.get('credited_section', '')
            # Páginas sem a seção "Dados da Conta Creditada" nunca são consideradas.
            if not credited_section or len(credited_section) < 20:
                continue
            conta_pdf, agencia_pdf = extract_bank_fields(credited_section)
            digitos = data.get('credited_numbers')
            if digitos is None:
                digitos = normalize_account(credited_section)
            posicao = len(self.paginas)
            self.paginas.append((num, credited_section, conta_pdf, agencia_pdf, digitos))
            vistos = set()
            for tamanho in range(1, _TAMANHO_INDICE + 1):
                for inicio in range(len(digitos) - tamanho + 1):
                    sequencia = digitos[inicio:inicio + tamanho]
                    if sequencia not in vistos:
                        vistos.add(sequencia)
                        self.por_sequencia.setdefault(sequencia, []).append(posicao)

    def candidatas(self, val_conta):
        """
        Páginas que podem conter `val_conta` por qualquer uma das regras de
        `buscar_com_valores`.

        Toda regra que aceita a conta exige que `nucleo` (a conta sem dígito
        verificador e sem zeros à esquerda) apareça nos dígitos da seção
        creditada:
          - número exato ou sem zeros à esquerda: contém a conta sem o último
            dígito, que termina em `nucleo`;
          - sem dígito verificador: é a própria conta sem o último dígito;
          - comparação com a conta lida do PDF: os dígitos dela são `nucleo`
            após remover zeros à esquerda.
        Por isso o filtro nunca descarta uma página que a regra original aceitaria.
        """
        nucleo = val_conta[:-1].lstrip('0')
        if not nucleo:
            return self.paginas
        posicoes = self.por_sequencia.get(nucleo[:_TAMANHO_INDICE], ())
        if len(nucleo) <= _TAMANHO_INDICE:
            return [self.paginas[p] for p in posicoes]
        return [self.paginas[p] for p in posicoes if nucleo in self.paginas[p][4]]


def find_account_pages(conta, agencia, pages, indice=None):
    """
    Busca páginas onde TANTO a conta QUANTO a agência aparecem juntos NA SEÇÃO 'DADOS DA CONTA CREDITADA'.
    Se não encontrar, tenta com os valores invertidos (conta<->agência) caso estejam trocados na planilha.
    Quando o PDF não informa a agência, tenta localizar apenas a conta.
    Retorna tupla: (lista_de_páginas, invertido) onde invertido=True se usou valores trocados.

    `indice` (IndicePaginas de `pages`) é opcional e só acelera a busca.
    """
    found = []
    conta_norm = normalize_account(conta)
    agencia_norm = normalize_account(agencia)

    if not conta_norm or len(conta_norm) < 3:
        return found, False

    if not agencia_norm or len(agencia_norm) < 3:
        return found, False

    if indice is None:
        indice = IndicePaginas(pages)

    def buscar_com_valores(val_conta, val_agencia, exigir_ambos=False):
        """Busca páginas com os valores de conta e agência fornecidos.
        exigir_ambos=True: conta E agência devem estar presentes (evita falsos positivos).
        exigir_ambos=False: apenas conta é obrigatória (agência opcional).
        """
        resultados = []

        for num, credited_section, conta_pdf, agencia_pdf, _ in indice.candidatas(val_conta):
            if agencia_pdf and agencia_pdf.lstrip('0') != val_agencia.lstrip('0'):
                continue

            texto_conta = conta_pdf or credited_section
            tem_conta = False
            tem_agencia = bool(agencia_pdf)

            # Verifica se tem a conta NA SEÇÃO CREDITADA (busca exata)
            if val_conta and find_exact_number(val_conta, texto_conta):
                tem_conta = True

            # Busca com zeros à esquerda removidos progressivamente
            # Ex: "00059567" (planilha) → "059567" (PDF) → mesmo número, padding diferente
            if not tem_conta and val_conta.startswith('0'):
                v = val_conta
                while not tem_conta and v.startswith('0') and len(v) > 4:
                    v = v[1:]
                    if find_exact_number(v, texto_conta):
                        tem_conta = True

            # Busca alternativa: sem dígito verificador (último recurso)
            if not tem_conta and len(val_conta) > 4:
                conta_sem_dv = val_conta[:-1]
                if conta_pdf:
                    tem_conta = normalize_account(conta_pdf).lstrip('0') == conta_sem_dv.lstrip('0')
                elif find_exact_number(conta_sem_dv, texto_conta):
                    tem_conta = True

            # Verifica se tem a agência NA SEÇÃO CREDITADA (busca exata)
            if not agencia_pdf and val_agencia and find_exact_number(val_agencia, credited_section):
                tem_agencia = True

            if exigir_ambos:
                match = tem_conta and tem_agencia
            else:
                match = tem_conta  # agência opcional na busca principal

            if match and num not in resultados:
                resultados.append(num)

        return resultados

    # Tentativa 1: conta + agência (match estrito — evita falsos positivos entre
    # funcionários que compartilham o mesmo número de agência)
    found = buscar_com_valores(conta_norm, agencia_norm, exigir_ambos=True)
    if found:
        return found, False

    # Tentativa 2: só conta (agência ausente na seção creditada do PDF)
    found = buscar_com_valores(conta_norm, agencia_norm, exigir_ambos=False)
    if found:
        return found, False

    # Tentativa 3: valores INVERTIDOS com ambos obrigatórios (conta<->agência trocados
    # na planilha — ex: Formato A vs Formato B na mesma base de dados)
    if conta_norm != agencia_norm:
        found_invertido = buscar_com_valores(agencia_norm, conta_norm, exigir_ambos=True)
        if found_invertido:
            return found_invertido, True

    return found, False

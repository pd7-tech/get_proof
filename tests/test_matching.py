"""A busca otimizada deve dar exatamente o mesmo resultado da versão original."""
import random

import pytest

from extrator import matching, textos
from extrator.pdfs import montar_pagina
from tests import referencia_original as ref

FORMATOS_CONTA = [
    "Agência:{ag} Conta corrente:{conta} - {dv}",
    "Agência: {ag} Conta: {conta}-{dv}",
    "Ag. {ag} C/C {conta}{dv}",
    "Agencia {ag}\nConta corrente: {conta} {dv}",
    "Conta corrente:{conta} - {dv}",  # sem agência
    "Agência:{ag}\nConta: {conta_pontos}-{dv}",
    "Agência:{ag} Conta corrente:{conta}",  # sem dígito
    "CPF: {cpf}\nAgência:{ag} Conta corrente:{conta} - {dv}",
]


def _digitos(rng, minimo, maximo):
    return ''.join(rng.choice('0123456789') for _ in range(rng.randint(minimo, maximo)))


def _pagina(rng):
    ag = _digitos(rng, 3, 5)
    conta = _digitos(rng, 3, 9)
    dv = rng.choice('0123456789')
    conta_pontos = f"{conta[:-3]}.{conta[-3:]}" if len(conta) > 4 else conta
    formato = rng.choice(FORMATOS_CONTA)
    dados = formato.format(ag=ag, conta=conta, dv=dv, conta_pontos=conta_pontos,
                           cpf=f"{_digitos(rng, 3, 3)}.{_digitos(rng, 3, 3)}.{_digitos(rng, 3, 3)}-{_digitos(rng, 2, 2)}")
    texto = (
        "Banco Itaú - Comprovante de Transferência\n"
        "Dados da conta debitada:\nNome da empresa:PD7 TECHNOLOGY LTDA\n"
        "Agência:8112 Conta corrente:08811 - 0\n"
        f"Dados da conta creditada:\nNome:FUNCIONARIO {rng.randint(1, 999)}\n{dados}\n"
        f"Valor:R$ {rng.randint(100, 9999)},{rng.randint(10, 99)}\n"
        f"Autenticação:\n{''.join(rng.choice('0123456789ABCDEF') for _ in range(40))}\n"
    )
    return texto, (ag, conta, dv)


def _cadastros(rng, dados_paginas):
    """Contas da planilha: corretas, com variações de formato, trocadas e aleatórias."""
    cadastros = []
    for ag, conta, dv in dados_paginas:
        cadastros += [
            (conta + dv, ag),
            (f"{conta}-{dv}", ag),
            ('00' + conta + dv, ag),
            (conta.lstrip('0') + dv, ag.lstrip('0') or ag),
            (conta, ag),                        # sem dígito verificador
            (ag, conta + dv),                   # conta e agência trocadas
            (conta + dv, _digitos(rng, 4, 4)),  # agência errada
            (conta[:-1] + dv, ag),              # conta parecida
        ]
    cadastros += [(_digitos(rng, 1, 10), _digitos(rng, 1, 6)) for _ in range(200)]
    cadastros += [('', '1234'), ('12', '1234'), ('12345', ''), ('0000', '0000'), ('00000', '0407')]
    return cadastros


@pytest.mark.parametrize('semente', range(8))
def test_busca_igual_a_original(semente):
    rng = random.Random(semente)
    paginas_geradas = [_pagina(rng) for _ in range(60)]
    pages = {i: montar_pagina(texto) for i, (texto, _) in enumerate(paginas_geradas)}
    # Página sem a seção creditada.
    pages[len(pages)] = montar_pagina("Relatório de pagamentos\nTotal: 12345")
    indice = matching.IndicePaginas(pages)

    for i, (texto, _) in enumerate(paginas_geradas):
        assert pages[i]['credited_section'] == ref.extract_credited_account_section(texto)

    for conta, agencia in _cadastros(rng, [dados for _, dados in paginas_geradas]):
        esperado = ref.find_account_pages(conta, agencia, pages)
        assert matching.find_account_pages(conta, agencia, pages, indice) == esperado, (conta, agencia)
        assert matching.find_account_pages(conta, agencia, pages) == esperado, (conta, agencia)


@pytest.mark.parametrize('semente', range(4))
def test_nome_parecido_igual_a_original(semente):
    rng = random.Random(semente)
    nomes = ['MARIA DA SILVA', 'MARIA DA SILVA SANTOS', 'JOAO PEDRO', 'JOÃO PEDRO ALVES',
             'ANA', '', None, 'PEDRO OLIVEIRA', 'MARIA SILVA']
    nomes += [' '.join(rng.choice(['ANA', 'JOSE', 'SILVA', 'SOUZA', 'LIMA', 'MARIA', 'DE', 'COSTA'])
                       for _ in range(rng.randint(1, 5))) for _ in range(300)]
    contas = [{'nome': n, 'id': i} for i, n in enumerate(nomes)]
    normalizados = [textos.normalize_name(c['nome']) for c in contas]
    buscas = nomes[:50] + ['MARIA SILVA SANTOS', 'JOSE', 'XYZ', '']
    for nome in buscas:
        esperado = ref.find_best_planilha_match(nome, contas)
        assert textos.find_best_planilha_match(nome, contas) is esperado
        assert textos.find_best_planilha_match(nome, contas, nomes_normalizados=normalizados) is esperado


def test_campos_do_comprovante():
    texto, _ = _pagina(random.Random(1))
    pagina = montar_pagina(texto)
    assert pagina['auth_code'] == ref.extract_auth_code(texto)
    assert pagina['numbers'] == ref.normalize_account(texto)


def test_aviso_de_pasta_de_saida_com_arquivos_desconhecidos(tmp_path):
    from extrator.historico import Historico
    from extrator.processamento import Parametros, escopo, saida_tem_arquivos_desconhecidos
    from extrator.textos import normalize_path

    pdfs, saida = tmp_path / 'pdfs', tmp_path / 'saida'
    pdfs.mkdir()
    historico = Historico(tmp_path / 'historico.json')
    params = Parametros(str(pdfs), 'planilha.xlsx', str(saida))

    assert not saida_tem_arquivos_desconhecidos(params, historico)  # pasta ainda não existe
    saida.mkdir()
    assert not saida_tem_arquivos_desconhecidos(params, historico)  # pasta vazia
    (saida / 'antigo.pdf').write_bytes(b'%PDF')
    assert saida_tem_arquivos_desconhecidos(params, historico)      # arquivos de outra execução
    historico.salvar({escopo(normalize_path(str(pdfs)), normalize_path(str(saida))): {'files': {}}})
    assert not saida_tem_arquivos_desconhecidos(params, historico)  # execução registrada

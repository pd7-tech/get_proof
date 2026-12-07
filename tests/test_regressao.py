"""Compara uma execução completa com o resultado salvo da versão original.

Usa dados reais, que não ficam no repositório. Para rodar:

    EXTRATOR_AMOSTRA=tests/amostra pytest tests/test_regressao.py

A pasta deve conter `pdfs/`, `planilha.xlsx` e `esperado.txt` (saída de
`python -m tests.instantaneo <pasta de saída da versão original>`).
"""
import os
from pathlib import Path

import pytest

from extrator.historico import Historico
from extrator.pdfs import CacheTextos
from extrator.processamento import Eventos, Parametros, processar
from tests.instantaneo import instantaneo

AMOSTRA = os.environ.get('EXTRATOR_AMOSTRA')

pytestmark = pytest.mark.skipif(not AMOSTRA, reason='defina EXTRATOR_AMOSTRA para usar dados reais')


class Silencioso(Eventos):
    def log(self, msg):
        pass


@pytest.mark.parametrize('com_cache', [False, True])
def test_saida_igual_a_versao_original(tmp_path, com_cache):
    amostra = Path(AMOSTRA)
    cache = CacheTextos(tmp_path / 'cache') if com_cache else None
    if cache:  # primeira passada só para preencher o cache
        processar(Parametros(str(amostra / 'pdfs'), str(amostra / 'planilha.xlsx'), str(tmp_path / 'aquecer')),
                  Historico(tmp_path / 'h0.json'), Silencioso(), cache=cache)
    saida = tmp_path / 'saida'
    resultado = processar(
        Parametros(str(amostra / 'pdfs'), str(amostra / 'planilha.xlsx'), str(saida), forcar=True),
        Historico(tmp_path / 'historico.json'), Silencioso(), cache=cache,
    )
    assert resultado.status == 'ok'
    assert instantaneo(saida) == (amostra / 'esperado.txt').read_text(encoding='utf-8')


def test_segunda_execucao_nao_refaz(tmp_path):
    amostra = Path(AMOSTRA)
    params = Parametros(str(amostra / 'pdfs'), str(amostra / 'planilha.xlsx'), str(tmp_path / 'saida'))
    historico = Historico(tmp_path / 'historico.json')
    primeiro = processar(params, historico, Silencioso())
    segundo = processar(params, historico, Silencioso())
    assert segundo.status == 'sem_mudancas'
    assert segundo.total_extraidos == primeiro.total_extraidos
    assert len(segundo.sem_comprovante) == len(primeiro.sem_comprovante)


def test_planilha_ja_lida_so_e_reaproveitada_se_identica(tmp_path):
    import shutil
    from extrator.planilha import carregar_planilha
    amostra = Path(AMOSTRA)
    planilha = tmp_path / 'planilha.xlsx'
    shutil.copy(amostra / 'planilha.xlsx', planilha)
    lida = carregar_planilha(planilha, lambda m: None)
    params = Parametros(str(amostra / 'pdfs'), str(planilha), str(tmp_path / 'saida'), forcar=True)
    resultado = processar(params, Historico(tmp_path / 'h.json'), Silencioso(), planilha_lida=lida)
    assert instantaneo(tmp_path / 'saida') == (amostra / 'esperado.txt').read_text(encoding='utf-8')
    # Uma planilha "lida" que não corresponde ao arquivo é ignorada.
    lida.revisao = 'outra'
    lida.df = lida.df.iloc[:0]
    segundo = processar(params, Historico(tmp_path / 'h2.json'), Silencioso(), planilha_lida=lida)
    assert segundo.total_extraidos == resultado.total_extraidos

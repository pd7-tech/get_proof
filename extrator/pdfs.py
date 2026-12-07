"""Leitura do texto dos PDFs e gravação dos comprovantes separados."""
import gzip
import hashlib
import json
import multiprocessing
import os
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

import pdfplumber
from pypdf import PdfReader, PdfWriter

from .textos import (
    extract_auth_code,
    extract_credited_account_section,
    normalize_account,
    normalize_search_text,
)

# Abaixo disso, abrir processos custa mais do que ler as páginas direto.
_MIN_PAGINAS_PARALELO = 24
_PAGINAS_POR_TAREFA = 16
_DIAS_CACHE = 60


class Cancelado(Exception):
    """O usuário cancelou o processamento."""


def montar_pagina(text):
    """Campos de uma página usados na busca (mesmos da versão original)."""
    credited_section = extract_credited_account_section(text)
    return {
        'text': text,
        'numbers': normalize_account(text),
        'norm_text': normalize_search_text(text),
        'credited_section': credited_section,
        'credited_numbers': normalize_account(credited_section),
        'credited_norm_text': normalize_search_text(credited_section),
        'auth_code': extract_auth_code(text),
    }


def montar_paginas(textos):
    return {i: montar_pagina(text) for i, text in enumerate(textos)}


def _ler_intervalo(pdf_path, inicio, fim):
    """Texto das páginas [inicio, fim) — roda em processo separado."""
    with pdfplumber.open(pdf_path) as pdf:
        return [pdf.pages[i].extract_text() or "" for i in range(inicio, fim)]


def _contar_paginas(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        return len(pdf.pages)


class CacheTextos:
    """Guarda o texto extraído de cada PDF, identificado pelo conteúdo do arquivo.

    Reprocessar depois de alterar só a planilha não precisa ler os PDFs de novo.
    """

    def __init__(self, pasta):
        self.pasta = Path(pasta) if pasta else None
        if self.pasta:
            self.pasta.mkdir(parents=True, exist_ok=True)

    @staticmethod
    def chave(pdf_path):
        digest = hashlib.sha256()
        with open(pdf_path, 'rb') as f:
            for bloco in iter(lambda: f.read(1 << 20), b''):
                digest.update(bloco)
        digest.update(f"pdfplumber={pdfplumber.__version__}".encode())
        return digest.hexdigest()

    def _arquivo(self, chave):
        return self.pasta / f"{chave}.json.gz"

    def ler(self, chave):
        if not self.pasta:
            return None
        arquivo = self._arquivo(chave)
        try:
            with gzip.open(arquivo, 'rt', encoding='utf-8') as f:
                textos = json.load(f)
            os.utime(arquivo)
            return textos if isinstance(textos, list) else None
        except (OSError, ValueError):
            return None

    def gravar(self, chave, textos):
        if not self.pasta:
            return
        arquivo = self._arquivo(chave)
        temp = arquivo.with_suffix('.tmp')
        try:
            with gzip.open(temp, 'wt', encoding='utf-8') as f:
                json.dump(textos, f, ensure_ascii=False)
            temp.replace(arquivo)
        except OSError:
            temp.unlink(missing_ok=True)

    def limpar_antigos(self, dias=_DIAS_CACHE):
        if not self.pasta:
            return
        limite = time.time() - dias * 86400
        for arquivo in self.pasta.glob('*.json.gz'):
            try:
                if arquivo.stat().st_mtime < limite:
                    arquivo.unlink()
            except OSError:
                pass

    def limpar(self):
        if not self.pasta:
            return 0
        total = 0
        for arquivo in self.pasta.glob('*.json.gz'):
            try:
                arquivo.unlink()
                total += 1
            except OSError:
                pass
        return total


def extrair_textos(caminhos, cache=None, progresso=None, cancelado=None, max_processos=None):
    """
    Lê o texto de todas as páginas dos PDFs, usando vários processos.

    Retorna {caminho: [texto da página 0, texto da página 1, ...]}.
    `progresso(paginas_lidas, total_paginas)` é chamado durante a leitura.
    """
    cache = cache or CacheTextos(None)
    textos = {}
    pendentes = {}
    for caminho in caminhos:
        chave = cache.chave(caminho)
        guardado = cache.ler(chave)
        if guardado is not None:
            textos[caminho] = guardado
        else:
            pendentes[caminho] = chave

    total_cache = sum(len(t) for t in textos.values())
    contagem = {caminho: _contar_paginas(caminho) for caminho in pendentes}
    total = total_cache + sum(contagem.values())
    lidas = total_cache
    if progresso:
        progresso(lidas, total)

    def verificar_cancelamento():
        if cancelado is not None and cancelado.is_set():
            raise Cancelado()

    paginas_pendentes = sum(contagem.values())
    processos = max_processos or min(os.cpu_count() or 1, 8)
    if paginas_pendentes < _MIN_PAGINAS_PARALELO or processos < 2:
        for caminho in pendentes:
            lista = []
            with pdfplumber.open(caminho) as pdf:
                for page in pdf.pages:
                    verificar_cancelamento()
                    lista.append(page.extract_text() or "")
                    lidas += 1
                    if progresso:
                        progresso(lidas, total)
            textos[caminho] = lista
    else:
        partes = {caminho: {} for caminho in pendentes}
        with ProcessPoolExecutor(max_workers=processos, mp_context=multiprocessing.get_context('spawn')) as pool:
            tarefas = {}
            for caminho, n in contagem.items():
                for inicio in range(0, n, _PAGINAS_POR_TAREFA):
                    fim = min(inicio + _PAGINAS_POR_TAREFA, n)
                    tarefas[pool.submit(_ler_intervalo, caminho, inicio, fim)] = (caminho, inicio)
            try:
                for tarefa in as_completed(tarefas):
                    verificar_cancelamento()
                    caminho, inicio = tarefas[tarefa]
                    resultado = tarefa.result()
                    partes[caminho][inicio] = resultado
                    lidas += len(resultado)
                    if progresso:
                        progresso(lidas, total)
            except BaseException:
                for tarefa in tarefas:
                    tarefa.cancel()
                raise
        for caminho, blocos in partes.items():
            textos[caminho] = [t for inicio in sorted(blocos) for t in blocos[inicio]]

    for caminho, chave in pendentes.items():
        cache.gravar(chave, textos[caminho])
    return textos


def extract_pdf_pages(pdf_path):
    """Extrai texto de cada página do PDF (sem paralelismo nem cache)."""
    with pdfplumber.open(pdf_path) as pdf:
        return montar_paginas([page.extract_text() or "" for page in pdf.pages])


class DivisorPdf:
    """Grava páginas de um PDF de origem em novos arquivos, abrindo a origem uma vez."""

    def __init__(self, pdf_path):
        self.reader = PdfReader(pdf_path)

    def gravar(self, page_numbers, output_path):
        writer = PdfWriter()
        pages_added = 0
        for num in page_numbers:
            if 0 <= num < len(self.reader.pages):
                writer.add_page(self.reader.pages[num])
                pages_added += 1
        if pages_added:
            with open(output_path, 'wb') as out:
                writer.write(out)
        return pages_added


def create_pdf(pdf_path, page_numbers, output_path):
    """Cria PDF com páginas específicas sem sobrescrever arquivo existente."""
    if not page_numbers:
        return 0
    try:
        target = output_path
        if os.path.exists(target):
            base, ext = os.path.splitext(target)
            stamp = str(int(time.time() * 1000))
            candidate = f"{base}_{stamp}{ext}"
            i = 1
            while os.path.exists(candidate):
                candidate = f"{base}_{stamp}_{i}{ext}"
                i += 1
            target = candidate
        return DivisorPdf(pdf_path).gravar(page_numbers, target)
    except Exception as e:
        print(f"Erro criar PDF: {e}")
        return 0

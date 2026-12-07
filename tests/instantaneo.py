"""Resumo de uma pasta de saída para comparar execuções: arquivos, texto de cada página e relatório."""
import hashlib
import os
import re
import sys

from pypdf import PdfReader


def instantaneo(pasta):
    linhas = []
    for raiz, _, arquivos in os.walk(pasta):
        for nome in arquivos:
            caminho = os.path.join(raiz, nome)
            relativo = os.path.relpath(caminho, pasta)
            if nome.endswith('.pdf'):
                paginas = [hashlib.md5((p.extract_text() or '').encode()).hexdigest()[:10]
                           for p in PdfReader(caminho).pages]
                linhas.append(f'{relativo} {paginas}')
            elif nome.endswith('.txt'):
                relativo = re.sub(r'\d{8}_\d{6}', 'TS', relativo)
                with open(caminho, encoding='utf-8') as f:
                    texto = re.sub(r'Data/Hora: .*', '', f.read())
                linhas.append(f'{relativo} {hashlib.md5(texto.encode()).hexdigest()}')
    return '\n'.join(sorted(linhas)) + '\n'


if __name__ == '__main__':
    sys.stdout.write(instantaneo(sys.argv[1]))

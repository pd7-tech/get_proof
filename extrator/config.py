"""Caminhos de dados do aplicativo."""
import os
import shutil
import sys
from pathlib import Path

VERSAO = "1.1.0"
NOME_APP = "Extrator de Comprovantes PDF"


def resource_path(relative_path):
    """Caminho de um arquivo empacotado (funciona no .exe do PyInstaller e em desenvolvimento)."""
    base_path = getattr(sys, '_MEIPASS', None) or Path(__file__).resolve().parent.parent
    return os.path.join(base_path, relative_path)


def pasta_dados():
    """Pasta de dados do usuário: %APPDATA%\\PD7Lab\\ExtratorPDF no Windows."""
    if os.name == 'nt':
        base = Path(os.environ.get('APPDATA') or Path.home() / 'AppData' / 'Roaming')
        pasta = base / 'PD7Lab' / 'ExtratorPDF'
    else:
        base = Path(os.environ.get('XDG_DATA_HOME') or Path.home() / '.local' / 'share')
        pasta = base / 'pd7lab-extrator-pdf'
    pasta.mkdir(parents=True, exist_ok=True)
    return pasta


def arquivo_historico():
    """Histórico em pasta fixa. Copia o arquivo antigo (salvo ao lado do programa) na primeira vez."""
    destino = pasta_dados() / 'pdfs_processados.json'
    if not destino.exists():
        locais_antigos = [Path.cwd()]
        if getattr(sys, 'frozen', False):
            locais_antigos.append(Path(sys.executable).resolve().parent)
        for local in locais_antigos:
            antigo = local / 'pdfs_processados.json'
            if antigo.is_file():
                try:
                    shutil.copy2(antigo, destino)
                except OSError:
                    pass
                break
    return destino


def pasta_cache():
    return pasta_dados() / 'cache_textos'

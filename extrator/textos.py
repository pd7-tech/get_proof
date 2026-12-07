"""Leitura de campos do texto dos comprovantes e normalizações.

As regras de comparação deste módulo vêm da versão original do extrator e não
devem mudar sem um teste de regressão (tests/test_regressao.py).
"""
import difflib
import os
import platform
import re
import unicodedata
from pathlib import Path


def normalize_account(conta):
    """Normaliza conta removendo caracteres. Ex: '52938-2' -> '529382'"""
    if conta is None:
        return ""
    return re.sub(r'[^0-9]', '', str(conta))


def normalize_name(nome):
    """Normaliza nome para comparação: remove acentos, maiúsculas, colapsa espaços."""
    if not nome:
        return ""
    nf = unicodedata.normalize('NFKD', str(nome))
    ascii_s = nf.encode('ascii', 'ignore').decode('ascii')
    cleaned = re.sub(r'[^A-Za-z0-9\s]', ' ', ascii_s)
    return re.sub(r'\s+', ' ', cleaned).strip().upper()


def find_best_planilha_match(nome_pdf, todas_contas, threshold=0.75, nomes_normalizados=None):
    """
    Procura na lista de contas da planilha o registro cujo nome mais se
    aproxima do nome extraído do PDF (para fins de comparação no relatório).
    Retorna o dicionário do registro (conta/agencia/nome/ccusto) ou None.

    `nomes_normalizados` (normalize_name de cada item, na mesma ordem) é
    opcional e evita normalizar a planilha inteira a cada chamada.
    """
    nome_norm = normalize_name(nome_pdf)
    if not nome_norm:
        return None
    if nomes_normalizados is None:
        nomes_normalizados = [normalize_name(item.get('nome')) for item in todas_contas]

    melhor_item = None
    melhor_score = 0.0
    for item, item_nome_norm in zip(todas_contas, nomes_normalizados):
        if not item_nome_norm:
            continue
        matcher = difflib.SequenceMatcher(None, nome_norm, item_nome_norm)
        # real_quick_ratio() >= quick_ratio() >= ratio(): se o limite superior
        # não supera o melhor resultado, ratio() também não superaria.
        if matcher.real_quick_ratio() <= melhor_score or matcher.quick_ratio() <= melhor_score:
            continue
        score = matcher.ratio()
        if score > melhor_score:
            melhor_score = score
            melhor_item = item

    if melhor_item and melhor_score >= threshold:
        return melhor_item
    return None


def extract_credited_account_section(text):
    if not text:
        return ""
    
    # Padrões possíveis de cabeçalho da seção (variações)
    section_patterns = [
        r'dados\s+da\s+conta\s+creditada',
        r'conta\s+creditada',
        r'favorecido',
        r'benefici[aá]rio',
    ]
    
    # Padrões que indicam o fim da seção (início da próxima seção)
    end_patterns = [
        r'dados\s+do\s+pagador',
        r'dados\s+da\s+transfer[eê]ncia',
        r'dados\s+do\s+comprovante',
        r'autenticac[aã]o',
        r'valor',
        r'data\s+da\s+operac[aã]o',
    ]
    
    # Normalizar texto para busca (manter pontuação para melhor detecção)
    text_upper = text.upper()
    
    # Procurar início da seção
    start_pos = -1
    matched_pattern = None
    
    for pattern in section_patterns:
        match = re.search(pattern, text_upper, re.IGNORECASE)
        if match:
            start_pos = match.start()
            matched_pattern = pattern
            break
    
    # Se não encontrou a seção, retornar texto vazio
    if start_pos == -1:
        return ""
    
    # Procurar fim da seção (próxima seção ou fim razoável)
    end_pos = len(text)
    
    # Buscar a partir do início da seção encontrada
    text_after_start = text_upper[start_pos:]
    
    for pattern in end_patterns:
        # Buscar após o cabeçalho (pular pelo menos 20 caracteres para não pegar o próprio cabeçalho)
        match = re.search(pattern, text_after_start[50:], re.IGNORECASE)
        if match:
            # Ajustar posição relativa ao texto original
            candidate_end = start_pos + 50 + match.start()
            if candidate_end < end_pos:
                end_pos = candidate_end
            break
    
    # Se não encontrou fim explícito, limitar a um tamanho razoável (ex: 500 caracteres)
    if end_pos == len(text):
        end_pos = min(start_pos + 500, len(text))
    
    # Extrair seção
    section_text = text[start_pos:end_pos]
    
    return section_text


def extract_auth_code(text):
    """
    Extrai o código de autenticação do comprovante.
    Exemplos Itaú: sequência hexadecimal de 32-40 chars após 'Autenticação:'.
    Retorna a string do código em maiúsculas, ou None se não encontrar.
    """
    if not text:
        return None
    # Padrão: após 'Autenticação' (com ou sem acento, com ou sem ':'), captura sequência hex longa
    match = re.search(
        r'Autentica[çc][aã]o\s*:?\s*([A-Fa-f0-9]{20,})',
        text,
        re.IGNORECASE
    )
    if match:
        return match.group(1).upper()
    # Fallback: qualquer sequência hex isolada com 32+ chars (CTRL codes, etc.)
    match = re.search(r'(?<![A-Fa-f0-9])([A-Fa-f0-9]{32,})(?![A-Fa-f0-9])', text)
    if match:
        return match.group(1).upper()
    return None



def extract_name_from_page(page_data):
    """
    Extrai o nome do beneficiário/creditado diretamente do texto da página do PDF.
    Busca o campo 'Nome:' dentro da seção 'Dados da Conta Creditada'.
    Retorna o nome encontrado (str) ou None se não encontrar.
    """
    text = page_data.get('credited_section', '') or page_data.get('text', '')
    if not text:
        return None

    # Padrões para capturar o nome após 'Nome:' (e variantes)
    patterns = [
        r'Nome\s*:\s*([A-ZÀ-Ú][A-ZÀ-Úa-zà-ú\s\.\-]{2,80}?)(?:\n|Agência|Ag[\.\:]|Conta|CPF|CNPJ|$)',
        r'Nome\s*:\s*(.+?)(?:\n|Agência|Ag[\.\:]|Conta|CPF|CNPJ)',
        r'Nome\s*:\s*(.+)',
    ]

    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            nome = match.group(1).strip()
            # Filtrar resultados muito curtos ou que sejam apenas dígitos
            if nome and len(nome) >= 3 and not nome.isdigit():
                # Remover traços, pontos e espaços duplicados finais
                nome = re.sub(r'\s+', ' ', nome).strip()
                return nome

    return None


def extract_bank_fields(text):
    """Lê os campos identificados na seção da conta creditada."""
    conta = re.search(
        r'\b(?:conta(?:\s+corrente)?|c/c)(?:[ \t]*:\s*|\s+)(\d+(?:\.\d+)*(?:[ \t]*-[ \t]*\d+|[ \t]+\d(?!\d))?)\b',
        text, re.IGNORECASE,
    )
    agencia = re.search(
        r'\b(?:ag[eê]ncia|ag\.?)(?:[ \t]*:\s*|\s+)(\d+)\b', text, re.IGNORECASE
    )
    return conta.group(1) if conta else None, agencia.group(1) if agencia else None



def normalize_search_text(s):
    """Remove acentos, converte para maiúsculas e mantém apenas letras, dígitos e espaços."""
    if not s:
        return ""
    nf = unicodedata.normalize('NFKD', str(s))
    ascii_s = nf.encode('ascii', 'ignore').decode('ascii')
    cleaned = re.sub(r'[^A-Za-z0-9\s]', ' ', ascii_s)
    return re.sub(r'\s+', ' ', cleaned).strip().upper()


def normalize_path(path):
    """Normaliza path garantindo encoding correto para Windows/OneDrive/Google Drive"""
    if not path:
        return path
    
    try:
        # Converter para string se necessário
        if isinstance(path, bytes):
            path = path.decode('utf-8', errors='replace')
        
        path = str(path).strip()
        
        # Normalizar barras para o sistema operacional
        if platform.system() == 'Windows':
            path = path.replace('/', '\\')
        
        # Resolver Path para garantir formato correto
        path_obj = Path(path)
        # Usar resolve() para expandir caminhos relativos e normalizar
        try:
            resolved = path_obj.resolve()
            return str(resolved)
        except (OSError, RuntimeError):
            # Se resolve() falhar, retornar path normalizado básico
            return os.path.normpath(path)
    except Exception:
        # Fallback: retornar path original
        return path


def clean_filename(name):
    """Remove caracteres inválidos"""
    if not name or str(name).lower() == 'nan':
        return "sem_nome"
    name = str(name)
    for c in '<>:"/\\|?*\n\r\t':
        name = name.replace(c, '_')
    name = ' '.join(name.split())[:100].strip()
    return name if name not in ('', '.', '..') else 'sem_nome'


def find_column(df, names):
    """Encontra coluna pelo nome - busca exata primeiro, depois parcial"""
    # Primeira passada: busca exata
    for col in df.columns:
        for name in names:
            if str(col).lower().strip() == name.lower().strip():
                return col
    
    # Segunda passada: busca parcial
    for col in df.columns:
        for name in names:
            if name.lower() in str(col).lower():
                return col
    return None


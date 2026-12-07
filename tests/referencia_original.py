"""Cópia congelada das regras de busca da versão 1.0.0 (commit 73ba4ef).

Serve de referência nos testes: o código novo deve dar o mesmo resultado.
Não altere este arquivo.
"""
import difflib
import re
import unicodedata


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


def find_best_planilha_match(nome_pdf, todas_contas, threshold=0.75):
    """
    Procura na lista de contas da planilha o registro cujo nome mais se
    aproxima do nome extraído do PDF (para fins de comparação no relatório).
    Retorna o dicionário do registro (conta/agencia/nome/ccusto) ou None.
    """
    nome_norm = normalize_name(nome_pdf)
    if not nome_norm:
        return None

    melhor_item = None
    melhor_score = 0.0
    for item in todas_contas:
        item_nome_norm = normalize_name(item.get('nome'))
        if not item_nome_norm:
            continue
        score = difflib.SequenceMatcher(None, nome_norm, item_nome_norm).ratio()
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


def find_account_pages(conta, agencia, pages):
    """
    Busca páginas onde TANTO a conta QUANTO a agência aparecem juntos NA SEÇÃO 'DADOS DA CONTA CREDITADA'.
    Se não encontrar, tenta com os valores invertidos (conta<->agência) caso estejam trocados na planilha.
    Quando o PDF não informa a agência, tenta localizar apenas a conta.
    Retorna tupla: (lista_de_páginas, invertido) onde invertido=True se usou valores trocados.
    """
    found = []
    conta_norm = normalize_account(conta)
    agencia_norm = normalize_account(agencia)
    
    if not conta_norm or len(conta_norm) < 3:
        return found, False
    
    if not agencia_norm or len(agencia_norm) < 3:
        return found, False
    
    # Função auxiliar para buscar número exato com delimitadores
    def find_exact_number(number, text):
        """
        Busca número exato no texto, garantindo que não é parte de outro número.
        O número deve ser exatamente igual ao que está na planilha.
        """
        if not number or not text:
            return False
        
        # Criar padrão que permite separadores entre dígitos mas exige delimitadores nas bordas
        digits = list(number)
        # Padrão: início ou não-dígito, depois os dígitos (com possíveis separadores), depois fim ou não-dígito  
        # (?:[\s\-\.]*\d)? permite um dígito verificador opcional no final
        pattern = r'(?<!\d)' + r'[\s\-\.]*'.join(digits) + r'(?:[\s\-\.]*\d)?(?!\d)'
        try:
            if re.search(pattern, text):
                return True
        except re.error:
            pass
        return False
    
    def buscar_com_valores(val_conta, val_agencia, exigir_ambos=False):
        """Busca páginas com os valores de conta e agência fornecidos.
        exigir_ambos=True: conta E agência devem estar presentes (evita falsos positivos).
        exigir_ambos=False: apenas conta é obrigatória (agência opcional).
        """
        resultados = []

        for num, data in pages.items():
            # Usar dados da seção "Dados da Conta Creditada" (se existir)
            credited_section = data.get('credited_section', '')

            # Se não encontrou a seção, pular esta página
            if not credited_section or len(credited_section) < 20:
                continue

            conta_pdf, agencia_pdf = extract_bank_fields(credited_section)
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


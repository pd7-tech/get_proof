"""Processamento dos comprovantes, sem interface gráfica.

A ordem das etapas e as regras são as da versão original (`App.process`):
os funcionários são buscados na ordem da planilha, PDF por PDF, e um
comprovante já extraído (mesma página ou mesmo código de autenticação)
não é extraído de novo.
"""
import hashlib
import json
import os
import tempfile
import time
from contextlib import ExitStack
from dataclasses import dataclass, field
from pathlib import Path

from .matching import IndicePaginas, find_account_pages
from .pdfs import Cancelado, DivisorPdf, extrair_textos, montar_paginas
from .planilha import carregar_planilha
from .textos import (
    clean_filename,
    extract_bank_fields,
    extract_name_from_page,
    find_best_planilha_match,
    normalize_account,
    normalize_name,
    normalize_path,
)

# Peso de cada etapa na barra de progresso.
_PESO_LEITURA = 0.75


@dataclass
class Parametros:
    pasta_pdfs: str
    planilha: str
    pasta_saida: str
    forcar: bool = False
    debug: bool = False


@dataclass
class Resultado:
    status: str  # 'ok', 'sem_mudancas', 'sem_pdfs'
    total_pdfs: int = 0
    total_paginas: int = 0
    extraidos: list = field(default_factory=list)
    sem_comprovante: list = field(default_factory=list)
    sem_cadastro: list = field(default_factory=list)
    relatorio: str = None
    pasta_saida: str = None
    tempo: float = 0.0

    @property
    def total_extraidos(self):
        return sum(item['paginas'] for item in self.extraidos)

    @property
    def outras(self):
        return self.total_paginas - self.total_extraidos - len(self.sem_cadastro)

    def resumo(self):
        return {
            'total_pdfs': self.total_pdfs,
            'total_paginas': self.total_paginas,
            'extraidos': self.extraidos,
            'sem_comprovante': self.sem_comprovante,
            'sem_cadastro': self.sem_cadastro,
            'relatorio': self.relatorio,
        }

    @classmethod
    def de_resumo(cls, status, resumo, pasta_saida):
        return cls(
            status=status,
            total_pdfs=resumo.get('total_pdfs', 0),
            total_paginas=resumo.get('total_paginas', 0),
            extraidos=resumo.get('extraidos', []),
            sem_comprovante=resumo.get('sem_comprovante', []),
            sem_cadastro=resumo.get('sem_cadastro', []),
            relatorio=resumo.get('relatorio'),
            pasta_saida=pasta_saida,
        )


class Eventos:
    """Recebe as mensagens do processamento. A interface substitui estes métodos."""

    def log(self, msg):
        print(msg)

    def progresso(self, fracao, texto):
        pass


def listar_pdfs(pasta):
    with os.scandir(pasta) as entries:
        return sorted(
            e.name for e in entries
            if e.name.lower().endswith('.pdf') and not e.is_dir()
        )


def fingerprint(pdf_path):
    """Identificador do PDF (nome + tamanho + data de modificação)."""
    try:
        stat = os.stat(pdf_path)
        return f"{os.path.basename(pdf_path)}_{stat.st_size}_{stat.st_mtime_ns}"
    except OSError:
        return None


def escopo(pdf_folder, out_dir):
    """Chave do histórico: pasta de PDFs + pasta de saída."""
    return json.dumps([os.path.normcase(pdf_folder), os.path.normcase(out_dir)])


def saida_tem_arquivos_desconhecidos(params, historico):
    """True se a pasta de saída já tem arquivos e o histórico não conhece execuções nela.

    Acontece, por exemplo, ao usar uma pasta de uma versão anterior cujo
    histórico não foi encontrado: os comprovantes novos sairiam com sufixo _1.
    """
    out_dir = normalize_path(params.pasta_saida)
    if not os.path.isdir(out_dir):
        return False
    chave = escopo(normalize_path(params.pasta_pdfs), out_dir)
    if historico.carregar().get(chave):
        return False
    with os.scandir(out_dir) as entries:
        return any(not e.name.startswith('.extrator-') for e in entries)


def esta_desligado(situacao):
    s = (situacao or '').lower()
    return 'demit' in s or 'deslig' in s


def _escrever_relatorio(report, pdf_files, total_ok, nao_encontrados):
    with report.open('w', encoding='utf-8') as f:
        f.write("="*80 + "\n")
        f.write("RELATÓRIO DE COMPROVANTES SEM FUNCIONÁRIO NA PLANILHA\n")
        f.write("="*80 + "\n")
        f.write(f"Data/Hora: {time.strftime('%d/%m/%Y %H:%M:%S')}\n")
        f.write(f"PDFs processados: {len(pdf_files)}\n")
        f.write(f"Comprovantes extraídos com sucesso: {total_ok}\n")
        f.write(f"Comprovantes SEM funcionário na planilha: {len(nao_encontrados)}\n")
        f.write("="*80 + "\n\n")
        f.write("ESTES SÃO COMPROVANTES QUE EXISTEM NOS PDFs MAS NÃO TÊM\n")
        f.write("FUNCIONÁRIO CORRESPONDENTE CADASTRADO NA PLANILHA:\n")
        f.write("-"*80 + "\n\n")

        for idx, item in enumerate(nao_encontrados, 1):
            f.write(f"{idx}. PDF: {item['pdf']}\n")
            f.write(f"   Página: {item['pagina']}\n")
            f.write(f"   Nome (encontrado no comprovante): {item.get('nome', 'N/A')}\n")
            f.write(f"   Conta encontrada no comprovante: {item['conta']}\n")
            f.write(f"   Agência encontrada no comprovante: {item.get('agencia', 'N/A')}\n")
            if item.get('planilha_nome'):
                f.write(f"   --\n")
                f.write(f"   Nome mais parecido cadastrado na planilha: {item['planilha_nome']}\n")
                f.write(f"   Conta cadastrada na planilha: {item['planilha_conta']}\n")
                f.write(f"   Agência cadastrada na planilha: {item['planilha_agencia']}\n")
                f.write(f"   Centro de custo na planilha: {item['planilha_ccusto']}\n")
                f.write(f"   Status: Nome parecido encontrado, mas Conta/Agência do comprovante NÃO batem com a planilha\n")
            else:
                f.write(f"   Status: Conta ou Agência NÃO cadastrada na planilha (nenhum nome parecido encontrado)\n")
            f.write("-"*80 + "\n\n")

        f.write("\n" + "="*80 + "\n")
        f.write("O QUE FAZER:\n")
        f.write("="*80 + "\n")
        f.write("1. Se aparecer um nome parecido cadastrado na planilha, compare a\n")
        f.write("   Conta/Agência do comprovante com a Conta/Agência da planilha:\n")
        f.write("   provavelmente há um erro de digitação em uma das duas.\n")
        f.write("2. Se nenhum nome parecido foi encontrado, verifique se o funcionário\n")
        f.write("   deveria estar cadastrado e adicione-o na planilha se necessário\n")
        f.write("3. Ou ignore se forem contas inválidas/irrelevantes\n")
        f.write("4. Reprocesse após atualizar a planilha\n")
        f.write("="*80 + "\n")


def processar(params, historico, eventos=None, cancelado=None, cache=None, planilha_lida=None):
    """Executa a extração completa. Lança `Cancelado` se o usuário cancelar.

    `planilha_lida` (opcional) é uma `Planilha` já carregada pela interface:
    é reaproveitada só se o arquivo continuar idêntico (mesmo SHA-256).
    """
    eventos = eventos or Eventos()
    log = eventos.log
    inicio = time.time()

    def verificar_cancelamento():
        if cancelado is not None and cancelado.is_set():
            raise Cancelado()

    with ExitStack() as resources:
        resources.enter_context(historico.bloquear())
        historico.dados = historico.carregar()
        pdf_folder = normalize_path(params.pasta_pdfs)
        out_dir = normalize_path(params.pasta_saida)
        excel_path = Path(normalize_path(params.planilha))
        if (planilha_lida is not None
                and hashlib.sha256(excel_path.read_bytes()).hexdigest() == planilha_lida.revisao):
            planilha = planilha_lida
        else:
            planilha = carregar_planilha(excel_path, log)
        if planilha is None:
            raise ValueError("Não foi possível carregar os dados da planilha selecionada. Consulte o log.")
        registrations = planilha.df

        if not os.path.isdir(pdf_folder):
            log(f"❌ Pasta de PDFs não encontrada: {pdf_folder}")
            raise ValueError("Pasta de PDFs não encontrada")

        Path(out_dir).mkdir(parents=True, exist_ok=True)

        log("\n" + "="*50)
        log("🚀 Iniciando processamento...")
        log("="*50)

        pdf_files = listar_pdfs(pdf_folder)
        if not pdf_files:
            log("\n⚠️ Nenhum PDF encontrado na pasta!")
            log("   💡 Dica: Se os arquivos estão no OneDrive, tente:")
            log("      1. Verificar se os PDFs foram baixados localmente")
            log("      2. Clicar com botão direito nos PDFs > 'Sempre manter neste dispositivo'")
            log("      3. Ou mover os PDFs para uma pasta local fora do OneDrive")
            return Resultado('sem_pdfs', pasta_saida=out_dir, tempo=time.time() - inicio)

        log(f"\n📊 Total de PDFs encontrados: {len(pdf_files)}")

        scope = escopo(pdf_folder, out_dir)
        previous = historico.dados.get(scope, {})
        fingerprints = {
            name: fingerprint(os.path.join(pdf_folder, name))
            for name in pdf_files
        }
        inputs = {'planilha': planilha.revisao, 'pdfs': fingerprints}
        owned_files = [
            relative for name in pdf_files
            for relative in previous.get('files', {}).get(name, [])
        ]
        if previous.get('report'):
            owned_files.append(previous['report'])

        if (
            not params.forcar
            and all(fingerprints.values())
            and previous.get('inputs') == inputs
            and all((Path(out_dir) / relative).is_file() for relative in owned_files)
        ):
            log("\n✓ Todos os PDFs já foram processados!")
            resultado = Resultado.de_resumo('sem_mudancas', previous.get('resumo') or {}, out_dir)
            resultado.total_pdfs = len(pdf_files)
            resultado.tempo = time.time() - inicio
            return resultado

        if not previous and any(Path(out_dir).iterdir()):
            log("⚠️ A pasta de saída já tem arquivos. Use uma pasta vazia para separar resultados de versões anteriores.")
        workspace = Path(resources.enter_context(
            tempfile.TemporaryDirectory(prefix='.extrator-', dir=out_dir)
        ))
        results_dir = workspace / 'results'
        results_dir.mkdir()
        staged_files = {name: [] for name in pdf_files}

        # Leitura do texto (a etapa mais demorada): paralela e com cache.
        caminhos = [os.path.join(pdf_folder, name) for name in pdf_files]
        eventos.progresso(0, f"Lendo {len(pdf_files)} PDFs...")

        def progresso_leitura(lidas, total):
            fracao = (lidas / total) if total else 1
            eventos.progresso(fracao * _PESO_LEITURA, f"Lendo páginas {lidas}/{total}")

        textos = extrair_textos(caminhos, cache, progresso_leitura, cancelado)

        total_ok = 0
        total_paginas_pdfs = 0
        autenticacoes_ja_extraidas = set()
        paginas_pendentes = []
        todas_contas = [
            {'conta': conta, 'agencia': agencia, 'nome': nome, 'ccusto': ccusto, 'situacao': situacao}
            for conta, agencia, nome, ccusto, situacao in registrations[
                [planilha.conta_col, planilha.agencia_col, planilha.nome_col, planilha.ccusto_col, '_situacao']
            ].itertuples(index=False, name=None)
            if nome and ccusto and normalize_account(conta) and normalize_account(agencia)
        ]
        encontrados = set()
        extraidos = []

        for idx, pdf_name in enumerate(pdf_files, 1):
            verificar_cancelamento()
            pdf_path = caminhos[idx - 1]
            log(f"\n📄 Processando PDF {idx}/{len(pdf_files)}: {pdf_name}")
            eventos.progresso(
                _PESO_LEITURA + (1 - _PESO_LEITURA) * (idx - 1) / len(pdf_files),
                f"Separando PDF {idx}/{len(pdf_files)}",
            )
            pages = montar_paginas(textos[pdf_path])
            indice = IndicePaginas(pages)
            divisor = None
            total_paginas_pdfs += len(pages)
            paginas_extraidas = set()
            ok = 0

            for posicao, cadastro in enumerate(todas_contas):
                paginas, invertidos = find_account_pages(
                    cadastro['conta'], cadastro['agencia'], pages, indice
                )
                if paginas:
                    encontrados.add(posicao)
                paginas_novas = []
                for pag in paginas:
                    auth = pages[pag].get('auth_code')
                    if pag in paginas_extraidas or (auth and auth in autenticacoes_ja_extraidas):
                        continue
                    paginas_novas.append(pag)
                    if auth:
                        autenticacoes_ja_extraidas.add(auth)

                if not paginas_novas:
                    continue

                ccusto = clean_filename(cadastro['ccusto'])
                ccusto_folder = results_dir / ccusto
                ccusto_folder.mkdir(exist_ok=True)
                nome = next(
                    (name for pag in paginas_novas if (name := extract_name_from_page(pages[pag]))),
                    cadastro['nome'],
                )
                nome = clean_filename(nome)
                if params.debug:
                    log(
                        f"  📝 {nome} (planilha: {cadastro['nome']})"
                        f"{' | Conta e agência invertidas' if invertidos else ''}"
                    )
                out = ccusto_folder / f"{ccusto}_{nome}.pdf"
                suffix = 1
                while out.exists():
                    out = ccusto_folder / f"{ccusto}_{nome}_{suffix}.pdf"
                    suffix += 1

                if divisor is None:
                    divisor = DivisorPdf(pdf_path)
                pages_written = divisor.gravar(paginas_novas, str(out))
                if pages_written != len(paginas_novas):
                    raise OSError(f"Falha ao gravar as páginas de {pdf_name} para {nome}.")
                staged_files[pdf_name].append(out)
                paginas_extraidas.update(paginas_novas)
                ok += pages_written
                extraidos.append({
                    'nome': cadastro['nome'],
                    'conta': cadastro['conta'],
                    'agencia': cadastro['agencia'],
                    'ccusto': cadastro['ccusto'],
                    'pdf': pdf_name,
                    'paginas_pdf': [p + 1 for p in paginas_novas],
                    'paginas': pages_written,
                    'invertido': invertidos,
                    'arquivo': out.relative_to(results_dir).as_posix(),
                })

            for page_num, page_data in pages.items():
                if page_num not in paginas_extraidas and page_data.get('credited_section'):
                    paginas_pendentes.append((pdf_name, page_num, page_data))

            total_ok += ok
            log(f"✓ Comprovantes extraídos deste PDF: {ok}")

        verificar_cancelamento()
        eventos.progresso(1, "Montando relatório...")
        nomes_normalizados = [normalize_name(c['nome']) for c in todas_contas]
        nao_encontrados = []
        for pdf_name, page_num, page_data in paginas_pendentes:
            auth = page_data.get('auth_code')
            if auth and auth in autenticacoes_ja_extraidas:
                continue
            conta, agencia = extract_bank_fields(page_data['credited_section'])
            if not conta or not agencia:
                continue
            nome = extract_name_from_page(page_data) or 'N/A'
            cadastro = (
                find_best_planilha_match(nome, todas_contas, nomes_normalizados=nomes_normalizados)
                if nome != 'N/A' else None
            )
            nao_encontrados.append({
                'pdf': pdf_name,
                'pagina': page_num + 1,
                'nome': nome,
                'conta': conta,
                'agencia': agencia,
                'planilha_nome': cadastro['nome'] if cadastro else None,
                'planilha_conta': cadastro['conta'] if cadastro else None,
                'planilha_agencia': cadastro['agencia'] if cadastro else None,
                'planilha_ccusto': cadastro['ccusto'] if cadastro else None,
            })

        sem_comprovante = [
            {
                'nome': cadastro['nome'],
                'conta': cadastro['conta'],
                'agencia': cadastro['agencia'],
                'ccusto': cadastro['ccusto'],
                'situacao': cadastro['situacao'],
                'desligado': esta_desligado(cadastro['situacao']),
            }
            for posicao, cadastro in enumerate(todas_contas)
            if posicao not in encontrados
        ]

        report = None
        if nao_encontrados:
            report = results_dir / f"comprovantes_sem_funcionario_{time.strftime('%Y%m%d_%H%M%S')}.txt"
            _escrever_relatorio(report, pdf_files, total_ok, nao_encontrados)

        if any(
            fp != fingerprint(os.path.join(pdf_folder, name))
            for name, fp in fingerprints.items()
        ):
            raise OSError("Um PDF foi alterado durante o processamento. Execute novamente.")
        if hashlib.sha256(excel_path.read_bytes()).hexdigest() != planilha.revisao:
            raise OSError("A planilha foi alterada durante o processamento. Execute novamente.")
        verificar_cancelamento()

        resultado = Resultado(
            status='ok',
            total_pdfs=len(pdf_files),
            total_paginas=total_paginas_pdfs,
            extraidos=extraidos,
            sem_comprovante=sem_comprovante,
            sem_cadastro=nao_encontrados,
            pasta_saida=out_dir,
        )
        eventos.progresso(1, "Salvando comprovantes...")
        resultado.relatorio = historico.publicar(
            out_dir, workspace, staged_files, report, previous, scope, inputs, resultado.resumo()
        )
        if resultado.relatorio:
            log(f"📄 Relatório salvo: {resultado.relatorio}")
        resultado.tempo = time.time() - inicio

        log("\n" + "="*50)
        log("📊 RESUMO DO PROCESSAMENTO")
        log("="*50)
        log(f"📂 PDFs processados: {len(pdf_files)}")
        log(f"📄 Total de páginas/comprovantes: {total_paginas_pdfs}")
        log("")
        log(f"✓ Comprovantes extraídos (com match): {total_ok} páginas")
        log(f"✗ Comprovantes SEM cadastro: {len(nao_encontrados)} páginas")
        log(f"❓ Outras páginas: {total_paginas_pdfs - total_ok - len(nao_encontrados)}")
        log("")
        if nao_encontrados:
            log("📝 Relatório de páginas sem funcionário salvo em TXT")
        log(f"⏱️ Tempo total: {formatar_tempo(resultado.tempo)}")
        log("="*50)
        return resultado


def formatar_tempo(segundos):
    minutos, segundos = divmod(int(round(segundos)), 60)
    horas, minutos = divmod(minutos, 60)
    if horas:
        return f"{horas}h{minutos:02d}min"
    if minutos:
        return f"{minutos}min{segundos:02d}s"
    return f"{segundos}s"

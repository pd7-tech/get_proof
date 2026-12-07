"""Janela principal do extrator."""
import json
import os
import platform
import queue
import subprocess
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

from .. import config
from ..historico import Historico
from ..pdfs import CacheTextos, Cancelado
from ..planilha import carregar_planilha
from ..processamento import (Eventos, Parametros, formatar_tempo, listar_pdfs, processar,
                             saida_tem_arquivos_desconhecidos)
from ..textos import normalize_account, normalize_path
from .busca import BuscaMixin
from .drive import DriveMixin

try:
    from PIL import Image
except ImportError:  # o programa funciona sem o logo
    Image = None

ACCENT = "#00A8CC"
ACCENT_HOVER = "#0088AA"
OK = ("#2E7D32", "#66BB6A")
AVISO = ("#B26A00", "#FFB74D")
ERRO = ("#C62828", "#EF5350")
CINZA = ("gray40", "gray65")
FONTE = "Segoe UI"


def abrir_no_sistema(caminho):
    if platform.system() == 'Windows':
        os.startfile(caminho)
    elif platform.system() == 'Darwin':
        subprocess.Popen(['open', caminho])
    else:
        subprocess.Popen(['xdg-open', caminho])


class EventosUI(Eventos):
    """Leva as mensagens da thread de processamento para a janela."""

    def __init__(self, app):
        self.app = app

    def log(self, msg):
        self.app.write_log(msg)

    def progresso(self, fracao, texto):
        self.app.ui(self.app.atualizar_progresso, fracao, texto)


class Tabela(ctk.CTkFrame):
    """Treeview com barra de rolagem e filtro de texto."""

    def __init__(self, master, colunas, ao_duplo_clique=None, vazio="Os resultados aparecem aqui depois de processar."):
        super().__init__(master, fg_color="transparent")
        self.colunas = colunas
        self.linhas = []
        self.filtro = ""
        self.texto_vazio = vazio
        self.tree = ttk.Treeview(self, columns=[c for c, _, _ in colunas], show='headings',
                                 style='Extrator.Treeview', height=4)
        for chave, titulo, largura in colunas:
            self.tree.heading(chave, text=titulo, command=lambda c=chave: self.ordenar(c))
            self.tree.column(chave, width=largura, minwidth=60, stretch=True)
        barra = ctk.CTkScrollbar(self, command=self.tree.yview)
        self.tree.configure(yscrollcommand=barra.set)
        barra.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self._por_id = {}
        self._ordem = None
        self.aviso = ctk.CTkLabel(self, text=vazio, font=(FONTE, 12), text_color=CINZA,
                                  fg_color=("white", "#1f1f1f"))
        self.aviso.place(relx=0.5, rely=0.55, anchor=tk.CENTER)
        if ao_duplo_clique:
            self.tree.bind('<Double-1>', lambda e: self._duplo_clique(ao_duplo_clique))

    def _duplo_clique(self, callback):
        selecao = self.tree.selection()
        if selecao:
            callback(self._por_id[selecao[0]])

    def definir(self, linhas):
        self.linhas = linhas
        self.atualizar()

    def filtrar(self, texto):
        self.filtro = texto.strip().lower()
        self.atualizar()

    def ordenar(self, coluna):
        reverso = self._ordem == coluna
        self._ordem = None if reverso else coluna
        self.linhas = sorted(self.linhas, key=lambda l: str(l.get(coluna, '')).lower(), reverse=reverso)
        self.atualizar()

    def atualizar(self):
        self.tree.delete(*self.tree.get_children())
        self._por_id = {}
        for linha in self.linhas:
            valores = [linha.get(c, '') if linha.get(c) is not None else '' for c, _, _ in self.colunas]
            if self.filtro and not any(self.filtro in str(v).lower() for v in valores):
                continue
            self._por_id[self.tree.insert('', tk.END, values=valores)] = linha
        if self._por_id:
            self.aviso.place_forget()
        else:
            texto = "Nenhum item corresponde ao filtro." if self.linhas else self.texto_vazio
            self.aviso.configure(text=texto)
            self.aviso.place(relx=0.5, rely=0.55, anchor=tk.CENTER)

    @property
    def visiveis(self):
        return len(self._por_id)


class App(BuscaMixin, DriveMixin):
    ACCENT = ACCENT
    ACCENT_HOVER = ACCENT_HOVER

    def __init__(self, root):
        self.root = root
        self.root.title(f"PD7Lab - {config.NOME_APP} v{config.VERSAO}")
        self.root.geometry("1080x800")
        self.root.minsize(920, 680)
        try:
            icon_path = config.resource_path("pd7-escudo.ico")
            if os.name == 'nt' and os.path.exists(icon_path):
                self.root.iconbitmap(icon_path)
        except Exception:
            pass

        self._fila = queue.Queue()
        self._preferencias_arquivo = config.pasta_dados() / 'preferencias.json'
        prefs = self._ler_preferencias()

        self.pdf_folder_var = tk.StringVar(value=prefs.get('pasta_pdfs', ''))
        self.excel_var = tk.StringVar(value=prefs.get('planilha', ''))
        self.out_var = tk.StringVar(value=prefs.get('pasta_saida', ''))
        self.force_reprocess_var = tk.BooleanVar(value=False)
        self.debug_mode_var = tk.BooleanVar(value=False)
        self.ocultar_desligados_var = tk.BooleanVar(value=True)
        self.last_dir = prefs.get('ultima_pasta') or os.path.expanduser("~")
        self.current_theme = prefs.get('tema', 'light')
        ctk.set_appearance_mode(self.current_theme)

        self.historico = Historico(config.arquivo_historico())
        self.cache = CacheTextos(config.pasta_cache())
        threading.Thread(target=self.cache.limpar_antigos, daemon=True).start()

        self.planilha = None
        self.processing = False
        self._cancelar = threading.Event()
        self._inicio = None
        self.resultado = None
        self.last_output_folder = None
        self.last_process_stats = None
        self._log_visivel = False
        self._janela_opcoes = None
        self._carregando_planilha = 0

        self.setup_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.ao_fechar)
        self.root.after(50, self._bombear)
        self.root.after(100, self._validar_tudo)

    # ------------------------------------------------------------------ fila de UI

    def ui(self, fn, *args, **kwargs):
        """Agenda `fn` na thread da interface. Pode ser chamado de qualquer thread."""
        self._fila.put((fn, args, kwargs))

    def write_log(self, msg):
        self._fila.put((None, (msg,), {}))

    def _bombear(self):
        logs = []
        inicio = time.monotonic()
        try:
            while time.monotonic() - inicio < 0.04:
                fn, args, kwargs = self._fila.get_nowait()
                if fn is None:
                    logs.append(args[0])
                    continue
                if logs:
                    self._inserir_log(logs)
                    logs = []
                try:
                    fn(*args, **kwargs)
                except Exception as e:  # um erro de tela não pode parar a fila
                    print(f"Erro na interface: {e}")
        except queue.Empty:
            pass
        if logs:
            self._inserir_log(logs)
        self.root.after(50, self._bombear)

    def _inserir_log(self, mensagens):
        self.log.configure(state='normal')
        self.log.insert("end", "\n".join(mensagens) + "\n")
        self.log.see("end")
        self.log.configure(state='disabled')

    # ------------------------------------------------------------------ preferências

    def _ler_preferencias(self):
        try:
            with open(self._preferencias_arquivo, encoding='utf-8') as f:
                dados = json.load(f)
                return dados if isinstance(dados, dict) else {}
        except (OSError, ValueError):
            return {}

    def _salvar_preferencias(self):
        dados = {
            'pasta_pdfs': self.pdf_folder_var.get(),
            'planilha': self.excel_var.get(),
            'pasta_saida': self.out_var.get(),
            'ultima_pasta': self.last_dir,
            'tema': self.current_theme,
        }
        try:
            with open(self._preferencias_arquivo, 'w', encoding='utf-8') as f:
                json.dump(dados, f, ensure_ascii=False, indent=2)
        except OSError:
            pass

    # ------------------------------------------------------------------ montagem da tela

    def setup_ui(self):
        main = ctk.CTkFrame(self.root, fg_color="transparent")
        main.pack(fill=tk.BOTH, expand=True, padx=18, pady=14)

        self._montar_cabecalho(main)
        self._montar_entradas(main)
        self._montar_acao(main)
        # O log é montado antes dos resultados (embaixo da tela) para que, ao
        # abrir, a tabela encolha em vez do log.
        self._montar_log(main)
        self._montar_resultados(main)
        self._aplicar_estilo_tabela()

    def _montar_cabecalho(self, main):
        header = ctk.CTkFrame(main, fg_color="transparent")
        header.pack(fill=tk.X, pady=(0, 10))

        self.logo_label = ctk.CTkLabel(header, text="")
        self.logo_label.pack(side=tk.LEFT, padx=(0, 14))
        self._carregar_logo()

        textos = ctk.CTkFrame(header, fg_color="transparent")
        textos.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ctk.CTkLabel(textos, text=config.NOME_APP, font=(FONTE, 20, "bold")).pack(anchor=tk.W)
        ctk.CTkLabel(textos, text="Separa os comprovantes bancários por funcionário a partir da planilha do RH",
                     font=(FONTE, 12), text_color=CINZA).pack(anchor=tk.W)

        self.theme_btn = ctk.CTkButton(header, text="", width=40, height=36, command=self.toggle_theme,
                                       fg_color="transparent", border_width=1, border_color=("gray75", "gray35"),
                                       text_color=("gray20", "gray85"), hover_color=("gray88", "gray25"),
                                       font=(FONTE, 16))
        self.theme_btn.pack(side=tk.RIGHT)
        ctk.CTkButton(header, text="⚙  Opções", width=110, height=36, command=self.abrir_opcoes,
                      fg_color="transparent", border_width=1, border_color=("gray75", "gray35"),
                      text_color=("gray20", "gray85"), hover_color=("gray88", "gray25"),
                      font=(FONTE, 13)).pack(side=tk.RIGHT, padx=(0, 8))
        self._atualizar_botao_tema()

    def _carregar_logo(self):
        """Logos claro e escuro têm proporções diferentes: um CTkImage para cada tema."""
        self.logos = {}
        if Image is None:
            return
        altura = 52
        for tema, arquivo in (('light', 'pd7lab-dark.jpeg'), ('dark', 'pd7.png')):
            try:
                caminho = config.resource_path(arquivo)
                if os.path.exists(caminho):
                    img = Image.open(caminho)
                    tamanho = (int(altura * img.width / img.height), altura)
                    self.logos[tema] = ctk.CTkImage(light_image=img, dark_image=img, size=tamanho)
            except Exception as e:
                print(f"Logo loading warning: {e}")
        self._atualizar_logo()

    def _atualizar_logo(self):
        logo = self.logos.get(self.current_theme) or next(iter(self.logos.values()), None)
        if logo is not None:
            self.logo_label.configure(image=logo)

    def _montar_entradas(self, main):
        card = ctk.CTkFrame(main, corner_radius=12)
        card.pack(fill=tk.X, pady=(0, 10))
        grid = ctk.CTkFrame(card, fg_color="transparent")
        grid.pack(fill=tk.X, padx=16, pady=12)
        grid.columnconfigure(2, weight=1)

        self.status_labels = {}
        self.detalhe_planilha = None
        linhas = [
            ('pdfs', "1", "PDFs dos comprovantes", self.pdf_folder_var, self.get_pdf_folder, self.validar_pdfs),
            ('planilha', "2", "Planilha de funcionários", self.excel_var, self.get_excel, self.validar_planilha),
            ('saida', "3", "Pasta de saída", self.out_var, self.get_out, self.validar_saida),
        ]
        linha_grid = 0
        for chave, numero, titulo, var, escolher, validar in linhas:
            ctk.CTkLabel(grid, text=numero, width=26, height=26, corner_radius=13, fg_color=ACCENT,
                         text_color="white", font=(FONTE, 12, "bold")).grid(row=linha_grid, column=0, padx=(0, 10), pady=6)
            ctk.CTkLabel(grid, text=titulo, font=(FONTE, 13, "bold"), width=190, anchor=tk.W).grid(
                row=linha_grid, column=1, sticky=tk.W, pady=6)
            entrada = ctk.CTkEntry(grid, textvariable=var, font=(FONTE, 12), height=32)
            entrada.grid(row=linha_grid, column=2, sticky='ew', padx=(0, 8), pady=6)
            entrada.bind('<Return>', lambda e, v=validar: v())
            entrada.bind('<FocusOut>', lambda e, v=validar: v())
            ctk.CTkButton(grid, text="Escolher…", width=100, height=32, command=escolher,
                          fg_color=ACCENT, hover_color=ACCENT_HOVER, font=(FONTE, 12)).grid(
                row=linha_grid, column=3, pady=6)
            status = ctk.CTkLabel(grid, text="", width=200, anchor=tk.W, font=(FONTE, 12))
            status.grid(row=linha_grid, column=4, sticky=tk.W, padx=(12, 0), pady=6)
            self.status_labels[chave] = status
            linha_grid += 1
            if chave == 'planilha':
                self.detalhe_planilha = ctk.CTkLabel(grid, text="", font=(FONTE, 11), text_color=CINZA, anchor=tk.W)
                self.detalhe_planilha.grid(row=linha_grid, column=2, columnspan=3, sticky=tk.W, pady=(0, 4))
                self.detalhe_planilha.grid_remove()
                linha_grid += 1

    def _montar_acao(self, main):
        linha = ctk.CTkFrame(main, fg_color="transparent")
        linha.pack(fill=tk.X, pady=(0, 10))
        self.btn = ctk.CTkButton(linha, text="▶  Processar", command=self.start, width=180, height=44,
                                 fg_color=ACCENT, hover_color=ACCENT_HOVER, font=(FONTE, 15, "bold"),
                                 corner_radius=10)
        self.btn.pack(side=tk.LEFT)

        progresso = ctk.CTkFrame(linha, fg_color="transparent")
        progresso.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(16, 0))
        self.prog = ctk.CTkProgressBar(progresso, mode='determinate', height=12, progress_color=ACCENT)
        self.prog.pack(fill=tk.X, pady=(6, 4))
        self.prog.set(0)
        self.status_label = ctk.CTkLabel(progresso, text="Escolha os arquivos e clique em Processar.",
                                         font=(FONTE, 12), text_color=CINZA, anchor=tk.W)
        self.status_label.pack(fill=tk.X)

        self.cancel_btn = ctk.CTkButton(linha, text="Cancelar", width=100, height=36, command=self.cancelar,
                                        fg_color="transparent", border_width=1, border_color=ERRO,
                                        text_color=ERRO, hover_color=("#FDECEA", "#3A2222"))

    def _montar_resultados(self, main):
        card = ctk.CTkFrame(main, corner_radius=12)
        card.pack(fill=tk.BOTH, expand=True)
        self.card_resultados = card

        topo = ctk.CTkFrame(card, fg_color="transparent")
        topo.pack(fill=tk.X, padx=16, pady=(12, 6))
        self.contadores = {}
        for chave, titulo, cor in [
            ('extraidos', "Extraídos", OK),
            ('sem_comprovante', "Funcionários sem comprovante", AVISO),
            ('sem_cadastro', "Comprovantes sem cadastro", ERRO),
        ]:
            bloco = ctk.CTkFrame(topo, corner_radius=10, fg_color=("gray96", "gray13"))
            bloco.pack(side=tk.LEFT, padx=(0, 10))
            numero = ctk.CTkLabel(bloco, text="—", font=(FONTE, 22, "bold"), text_color=cor)
            numero.pack(anchor=tk.W, padx=14, pady=(8, 0))
            ctk.CTkLabel(bloco, text=titulo, font=(FONTE, 11), text_color=CINZA).pack(anchor=tk.W, padx=14, pady=(0, 8))
            self.contadores[chave] = numero
        self.resumo_label = ctk.CTkLabel(topo, text="", font=(FONTE, 11), text_color=CINZA, justify=tk.RIGHT)
        self.resumo_label.pack(side=tk.RIGHT, anchor=tk.E)

        filtro_linha = ctk.CTkFrame(card, fg_color="transparent")
        filtro_linha.pack(fill=tk.X, padx=16, pady=(4, 0))
        self.filtro_entry = ctk.CTkEntry(filtro_linha, width=300, height=30,
                                         placeholder_text="🔎  Filtrar por nome, conta, centro de custo…")
        self.filtro_entry.pack(side=tk.LEFT)
        self.filtro_entry.bind('<KeyRelease>', lambda e: self._aplicar_filtro())
        self.check_desligados = ctk.CTkCheckBox(
            filtro_linha, text="Ocultar demitidos", variable=self.ocultar_desligados_var,
            command=self._preencher_sem_comprovante, font=(FONTE, 12))
        self.check_desligados.pack(side=tk.LEFT, padx=(14, 0))

        # Rodapé empacotado antes das abas: com pouco espaço, a tabela encolhe primeiro.
        rodape = ctk.CTkFrame(card, fg_color="transparent")
        rodape.pack(side=tk.BOTTOM, fill=tk.X, padx=16, pady=(0, 12))
        self.dica_label = ctk.CTkLabel(rodape, text="", font=(FONTE, 11), text_color=CINZA)
        self.dica_label.pack(side=tk.LEFT)
        estilo = dict(height=32, fg_color="transparent", border_width=1, border_color=("gray70", "gray35"),
                      text_color=("gray15", "gray90"), hover_color=("gray88", "gray25"), font=(FONTE, 12))
        self.botoes_resultado = [
            ctk.CTkButton(rodape, text="📤 Enviar para Drive", width=150, command=self.open_drive_upload_dialog, **estilo),
            ctk.CTkButton(rodape, text="📊 Exportar Excel", width=140, command=self.exportar_excel, **estilo),
            ctk.CTkButton(rodape, text="📂 Abrir pasta", width=120, command=self.abrir_pasta_saida, **estilo),
        ]
        for botao in self.botoes_resultado:
            botao.pack(side=tk.RIGHT, padx=(8, 0))
        ctk.CTkButton(rodape, text="🔍 Busca assistida", width=150, command=self.search_missing,
                      **estilo).pack(side=tk.RIGHT, padx=(8, 0))
        self.abas = ctk.CTkTabview(card, corner_radius=10, segmented_button_selected_color=ACCENT,
                                   segmented_button_selected_hover_color=ACCENT_HOVER,
                                   command=self._ao_trocar_aba)
        self.abas.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))
        self.nomes_abas = {
            'extraidos': "Extraídos",
            'sem_comprovante': "Sem comprovante",
            'sem_cadastro': "Sem cadastro",
        }
        for nome in self.nomes_abas.values():
            self.abas.add(nome)

        self.tabelas = {
            'extraidos': Tabela(self.abas.tab(self.nomes_abas['extraidos']), [
                ('nome', "Funcionário", 220), ('conta', "Conta", 90), ('agencia', "Agência", 70),
                ('ccusto', "Centro de custo", 200), ('arquivo_nome', "Arquivo gerado", 260),
                ('origem', "PDF / página", 170),
            ], ao_duplo_clique=self._abrir_extraido),
            'sem_comprovante': Tabela(self.abas.tab(self.nomes_abas['sem_comprovante']), [
                ('nome', "Funcionário", 240), ('conta', "Conta", 100), ('agencia', "Agência", 80),
                ('ccusto', "Centro de custo", 240), ('situacao', "Situação", 140),
            ], ao_duplo_clique=self._buscar_funcionario),
            'sem_cadastro': Tabela(self.abas.tab(self.nomes_abas['sem_cadastro']), [
                ('nome', "Nome no comprovante", 220), ('conta', "Conta", 90), ('agencia', "Agência", 70),
                ('origem', "PDF / página", 170), ('planilha_nome', "Nome parecido na planilha", 220),
                ('planilha_conta', "Conta na planilha", 110),
            ]),
        }
        self.dicas_abas = {
            'extraidos': "Duplo clique abre o comprovante.",
            'sem_comprovante': "Duplo clique abre a busca assistida para o funcionário.",
            'sem_cadastro': "Comprovantes nos PDFs cuja conta não está na planilha.",
        }
        for tabela in self.tabelas.values():
            tabela.pack(fill=tk.BOTH, expand=True)

        self._ao_trocar_aba()
        self._habilitar_resultados(False)

    def _montar_log(self, main):
        self.log_toggle = ctk.CTkButton(main, text="▸ Detalhes do processamento", anchor=tk.W, width=220,
                                        fg_color="transparent", text_color=CINZA, hover_color=("gray90", "gray20"),
                                        font=(FONTE, 12), command=self.alternar_log)
        self.log_toggle.pack(side=tk.BOTTOM, anchor=tk.W, pady=(6, 0))
        self.log = ctk.CTkTextbox(main, font=("Consolas", 11), state='disabled', wrap='word',
                                  height=160, border_width=1)

    def _aplicar_estilo_tabela(self):
        escuro = ctk.get_appearance_mode() == 'Dark'
        fundo = "#1f1f1f" if escuro else "#ffffff"
        texto = "#e6e6e6" if escuro else "#1a1a1a"
        cabecalho = "#2b2b2b" if escuro else "#eef1f4"
        estilo = ttk.Style()
        estilo.theme_use('clam')
        estilo.configure('Extrator.Treeview', background=fundo, fieldbackground=fundo, foreground=texto,
                         rowheight=26, borderwidth=0, font=(FONTE, 10))
        estilo.configure('Extrator.Treeview.Heading', background=cabecalho, foreground=texto,
                         relief='flat', font=(FONTE, 10, 'bold'), padding=(6, 4))
        estilo.map('Extrator.Treeview', background=[('selected', ACCENT)], foreground=[('selected', 'white')])
        estilo.map('Extrator.Treeview.Heading', background=[('active', cabecalho)])

    # ------------------------------------------------------------------ tema e opções

    def _atualizar_botao_tema(self):
        self.theme_btn.configure(text="☀" if self.current_theme == 'dark' else "☾")

    def toggle_theme(self):
        self.current_theme = 'dark' if self.current_theme == 'light' else 'light'
        ctk.set_appearance_mode(self.current_theme)
        self._atualizar_botao_tema()
        self._atualizar_logo()
        self._aplicar_estilo_tabela()
        self._salvar_preferencias()

    def abrir_opcoes(self):
        if self._janela_opcoes is not None and self._janela_opcoes.winfo_exists():
            self._janela_opcoes.focus()
            return
        janela = ctk.CTkToplevel(self.root)
        self._janela_opcoes = janela
        janela.title("Opções")
        janela.geometry("460x400")
        janela.resizable(False, False)
        janela.transient(self.root)
        corpo = ctk.CTkFrame(janela, fg_color="transparent")
        corpo.pack(fill=tk.BOTH, expand=True, padx=20, pady=18)

        ctk.CTkLabel(corpo, text="Processamento", font=(FONTE, 14, "bold")).pack(anchor=tk.W)
        ctk.CTkCheckBox(corpo, text="Refazer tudo na próxima execução (ignorar histórico)",
                        variable=self.force_reprocess_var).pack(anchor=tk.W, pady=(8, 4))
        ctk.CTkCheckBox(corpo, text="Modo debug (log detalhado de cada funcionário)",
                        variable=self.debug_mode_var).pack(anchor=tk.W, pady=4)

        ctk.CTkLabel(corpo, text="Manutenção", font=(FONTE, 14, "bold")).pack(anchor=tk.W, pady=(16, 0))
        estilo = dict(height=32, fg_color="transparent", border_width=1, border_color=("gray70", "gray35"),
                      text_color=("gray15", "gray90"), hover_color=("gray88", "gray25"), anchor=tk.W)
        ctk.CTkButton(corpo, text="🗑  Limpar histórico de processamento", command=self.clear_processed_history,
                      **estilo).pack(fill=tk.X, pady=(8, 4))
        ctk.CTkButton(corpo, text="🧹  Limpar cache de leitura dos PDFs", command=self.limpar_cache,
                      **estilo).pack(fill=tk.X, pady=4)
        ctk.CTkButton(corpo, text="📁  Abrir pasta de dados do programa",
                      command=lambda: abrir_no_sistema(str(config.pasta_dados())), **estilo).pack(fill=tk.X, pady=4)
        ctk.CTkLabel(corpo, text=(
            "O cache guarda o texto já lido de cada PDF. Reprocessar depois de alterar só a "
            "planilha fica bem mais rápido. Ele é apagado sozinho após 60 dias sem uso."),
            font=(FONTE, 11), text_color=CINZA, wraplength=410, justify=tk.LEFT).pack(anchor=tk.W, pady=(10, 0))
        ctk.CTkButton(corpo, text="Fechar", width=100, command=janela.destroy,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER).pack(side=tk.BOTTOM, anchor=tk.E)

    def limpar_cache(self):
        total = self.cache.limpar()
        self.write_log(f"🧹 Cache de leitura limpo ({total} PDFs).")
        messagebox.showinfo("Cache", f"Cache limpo ({total} PDFs).", parent=self._janela_opcoes)

    def clear_processed_history(self):
        if self.processing:
            messagebox.showwarning("Aviso", "Aguarde o processamento terminar.")
            return
        try:
            if messagebox.askyesno("Confirmar", "Tem certeza que deseja limpar o histórico de PDFs processados?\n\n"
                                   "Os comprovantes já gerados continuam registrados e serão substituídos "
                                   "na próxima execução.", parent=self._janela_opcoes):
                self.historico.limpar()
                self.write_log("✓ Histórico de PDFs processados limpo.")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao limpar histórico: {e}")

    # ------------------------------------------------------------------ escolha e validação

    def _status(self, chave, texto, cor=CINZA):
        self.status_labels[chave].configure(text=texto, text_color=cor)

    def _detalhe_planilha(self, texto):
        self.detalhe_planilha.configure(text=texto)
        if texto:
            self.detalhe_planilha.grid()
        else:
            self.detalhe_planilha.grid_remove()

    def _validar_tudo(self):
        self.validar_pdfs()
        self.validar_planilha()
        self.validar_saida()

    def get_pdf_folder(self):
        pasta = filedialog.askdirectory(initialdir=self.last_dir, title="Pasta com os PDFs dos comprovantes")
        if pasta:
            pasta = normalize_path(pasta)
            self.pdf_folder_var.set(pasta)
            self.last_dir = pasta
            if not self.out_var.get():
                self.out_var.set(os.path.join(pasta, 'comprovantes_extraidos'))
            self.validar_pdfs()
            self.validar_saida()

    def get_excel(self):
        if self.processing:
            return
        arquivo = filedialog.askopenfilename(
            initialdir=self.last_dir, title="Planilha de funcionários",
            filetypes=[("Planilhas Excel", "*.xlsx *.xls *.xlsm"), ("Todos os arquivos", "*.*")])
        if arquivo:
            arquivo = normalize_path(arquivo)
            self.excel_var.set(arquivo)
            self.last_dir = os.path.dirname(arquivo)
            self.validar_planilha(forcar=True)

    def get_out(self):
        pasta = filedialog.askdirectory(initialdir=self.last_dir, title="Pasta onde salvar os comprovantes")
        if pasta:
            pasta = normalize_path(pasta)
            self.out_var.set(pasta)
            self.last_dir = pasta
            self.validar_saida()

    def validar_pdfs(self):
        caminho = self.pdf_folder_var.get().strip()
        if not caminho:
            self._status('pdfs', "")
            return False
        caminho = normalize_path(caminho)
        if not os.path.isdir(caminho):
            self._status('pdfs', "✗ Pasta não encontrada", ERRO)
            return False
        try:
            total = len(listar_pdfs(caminho))
        except OSError as e:
            self._status('pdfs', "✗ Sem acesso à pasta", ERRO)
            self.write_log(f"⚠️ Erro ao listar PDFs: {e}")
            return False
        if total == 0:
            self._status('pdfs', "⚠ Nenhum PDF na pasta", AVISO)
            return False
        self._status('pdfs', f"✓ {total} PDF{'s' if total > 1 else ''}", OK)
        return True

    def validar_planilha(self, forcar=False):
        caminho = self.excel_var.get().strip()
        if not caminho:
            self._status('planilha', "")
            self._detalhe_planilha("")
            self.planilha = None
            return
        caminho = normalize_path(caminho)
        if not os.path.isfile(caminho):
            self._status('planilha', "✗ Arquivo não encontrado", ERRO)
            self.planilha = None
            return
        if not forcar and getattr(self, '_planilha_carregada', None) == caminho and self.planilha is not None:
            return
        self._carregando_planilha += 1
        pedido = self._carregando_planilha
        self._status('planilha', "Lendo…", CINZA)
        self._detalhe_planilha("")

        def ler():
            self.write_log(f"✓ Excel: {os.path.basename(caminho)}")
            planilha = carregar_planilha(caminho, self.write_log)
            self.ui(self._planilha_lida, pedido, caminho, planilha)

        threading.Thread(target=ler, daemon=True).start()

    def _planilha_lida(self, pedido, caminho, planilha):
        if pedido != self._carregando_planilha:
            return  # outra planilha foi escolhida enquanto esta era lida
        self.planilha = planilha
        self._planilha_carregada = caminho
        if planilha is None:
            self._status('planilha', "✗ Colunas não reconhecidas", ERRO)
            self._detalhe_planilha("Precisa ter Nome, Conta, Agência e Centro de custo. Veja em Detalhes do processamento.")
            return
        df = planilha.df
        com_banco = sum(
            1 for conta, agencia in df[['_conta', '_agencia']].itertuples(index=False, name=None)
            if normalize_account(conta) and normalize_account(agencia)
        )
        self._status('planilha', f"✓ {len(df):,} funcionários".replace(',', '.'), OK)
        centros = df['_ccusto'].nunique()
        detalhe = f"{com_banco:,} com dados bancários · {centros} centros de custo".replace(',', '.')
        demitidos = sum(1 for s in df['_situacao'] if 'demit' in s.lower() or 'deslig' in s.lower())
        if demitidos:
            detalhe += f" · {demitidos:,} demitidos".replace(',', '.')
        self._detalhe_planilha(detalhe)

    def validar_saida(self):
        caminho = self.out_var.get().strip()
        if not caminho:
            self._status('saida', "")
            return
        caminho = normalize_path(caminho)
        if not os.path.exists(caminho):
            self._status('saida', "Será criada", CINZA)
        elif not os.path.isdir(caminho):
            self._status('saida', "✗ Não é uma pasta", ERRO)
        else:
            self._status('saida', "✓ Pasta existente", OK)

    # ------------------------------------------------------------------ processamento

    def start(self):
        if self.processing:
            return
        if not self.pdf_folder_var.get().strip() or not self.excel_var.get().strip():
            messagebox.showerror("Faltam arquivos", "Escolha a pasta dos PDFs e a planilha de funcionários.")
            return
        if not self.out_var.get().strip():
            self.out_var.set(os.path.join(normalize_path(self.pdf_folder_var.get()), 'comprovantes_extraidos'))
        if not self.validar_pdfs():
            messagebox.showerror("PDFs", "A pasta escolhida não tem PDFs. Se estiver no OneDrive, "
                                 "marque os arquivos como 'Sempre manter neste dispositivo'.")
            return
        self._salvar_preferencias()
        params = Parametros(
            pasta_pdfs=self.pdf_folder_var.get().strip(),
            planilha=self.excel_var.get().strip(),
            pasta_saida=self.out_var.get().strip(),
            forcar=self.force_reprocess_var.get(),
            debug=self.debug_mode_var.get(),
        )
        try:
            desconhecidos = saida_tem_arquivos_desconhecidos(params, self.historico)
        except OSError:
            desconhecidos = False
        if desconhecidos and not messagebox.askyesno(
                "Pasta de saída já usada",
                "A pasta de saída já tem arquivos que este programa não registrou "
                "(por exemplo, de uma versão anterior ou de outro computador).\n\n"
                "Se continuar, os comprovantes novos com o mesmo nome serão salvos com "
                "o sufixo _1, _2…\n\nRecomendado: escolher uma pasta vazia.\n\n"
                "Continuar mesmo assim nesta pasta?"):
            return
        self.processing = True
        self._cancelar.clear()
        self._inicio = time.time()
        self.btn.configure(state='disabled', text="Processando…")
        self.cancel_btn.configure(state='normal', text="Cancelar")
        self.cancel_btn.pack(side=tk.RIGHT, padx=(12, 0))
        self.prog.set(0)
        self.atualizar_progresso(0, "Lendo a planilha…")
        threading.Thread(target=self._executar, args=(params,), daemon=True).start()

    def _executar(self, params):
        try:
            resultado = processar(params, self.historico, EventosUI(self), self._cancelar, self.cache,
                                  planilha_lida=self._planilha_para(params.planilha))
            self.ui(self._concluido, resultado)
        except Cancelado:
            self.write_log("\n⏹ Processamento cancelado. Nenhum arquivo da pasta de saída foi alterado.")
            self.ui(self._finalizar, "Cancelado. Nenhum arquivo foi alterado.")
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.write_log(f"\n❌ ERRO: {e}")
            self.ui(self._falhou, str(e))

    def _planilha_para(self, caminho):
        """Planilha já lida na validação, se for o mesmo arquivo."""
        if self.planilha is not None and getattr(self, '_planilha_carregada', None) == normalize_path(caminho):
            return self.planilha
        return None

    def atualizar_progresso(self, fracao, texto):
        if not self.processing:
            return
        self.prog.set(max(0.0, min(1.0, fracao)))
        decorrido = time.time() - self._inicio
        if 0.05 < fracao < 1 and decorrido > 3:
            restante = decorrido * (1 - fracao) / fracao
            texto = f"{texto} · faltam ~{formatar_tempo(restante)}"
        self.status_label.configure(text=texto, text_color=("gray20", "gray80"))

    def cancelar(self):
        if self.processing:
            self._cancelar.set()
            self.cancel_btn.configure(state='disabled', text="Cancelando…")
            self.status_label.configure(text="Cancelando…")

    def _finalizar(self, texto, cor=CINZA):
        self.processing = False
        self.btn.configure(state='normal', text="▶  Processar")
        self.cancel_btn.pack_forget()
        self.status_label.configure(text=texto, text_color=cor)

    def _falhou(self, mensagem):
        self.prog.set(0)
        self._finalizar(f"Erro: {mensagem}", ERRO)
        self._mostrar_log(True)
        messagebox.showerror("Erro", mensagem)

    def _concluido(self, resultado):
        self.prog.set(1 if resultado.status != 'sem_pdfs' else 0)
        if resultado.status == 'sem_pdfs':
            self._finalizar("Nenhum PDF encontrado na pasta.", AVISO)
            self._mostrar_log(True)
            return
        self.resultado = resultado
        self.last_output_folder = resultado.pasta_saida
        self.last_process_stats = {'success': resultado.total_extraidos > 0, 'out_dir': resultado.pasta_saida}
        if resultado.status == 'sem_mudancas':
            texto = "Nada mudou desde a última execução. Para refazer, use ⚙ Opções."
            if not resultado.extraidos and not resultado.sem_cadastro:
                texto += " (Resumo indisponível para execuções da versão anterior.)"
            self._finalizar(texto, CINZA)
        else:
            self._finalizar(
                f"Concluído em {formatar_tempo(resultado.tempo)}: {resultado.total_paginas} páginas "
                f"em {resultado.total_pdfs} PDF{'s' if resultado.total_pdfs > 1 else ''}.", OK)
        self._mostrar_resultado(resultado)

    def _mostrar_resultado(self, resultado):
        for item in resultado.extraidos:
            paginas = ', '.join(str(p) for p in item.get('paginas_pdf', []))
            item['origem'] = f"{item['pdf']} · p. {paginas}"
            item['arquivo_nome'] = os.path.basename(item['arquivo'])
        for item in resultado.sem_cadastro:
            item['origem'] = f"{item['pdf']} · p. {item['pagina']}"
        self.tabelas['extraidos'].definir(resultado.extraidos)
        self.tabelas['sem_cadastro'].definir(resultado.sem_cadastro)
        self._preencher_sem_comprovante()

        self.contadores['extraidos'].configure(text=f"{resultado.total_extraidos}")
        self.contadores['sem_cadastro'].configure(text=f"{len(resultado.sem_cadastro)}")
        partes = [f"{resultado.total_paginas} páginas lidas"]
        if resultado.outras > 0:
            partes.append(f"{resultado.outras} sem dados de conta")
        if resultado.relatorio:
            partes.append(f"relatório: {os.path.basename(resultado.relatorio)}")
        self.resumo_label.configure(text="\n".join(partes))
        self._habilitar_resultados(True)
        if resultado.sem_cadastro and not resultado.extraidos:
            self.abas.set(self.nomes_abas['sem_cadastro'])
        else:
            self.abas.set(self.nomes_abas['extraidos'])
        self._ao_trocar_aba()

    def _preencher_sem_comprovante(self):
        if not self.resultado:
            return
        linhas = self.resultado.sem_comprovante
        if self.ocultar_desligados_var.get():
            linhas = [l for l in linhas if not l.get('desligado')]
        self.tabelas['sem_comprovante'].definir(linhas)
        self.contadores['sem_comprovante'].configure(text=f"{len(linhas)}")
        self._aplicar_filtro()

    def _aplicar_filtro(self):
        texto = self.filtro_entry.get()
        for tabela in self.tabelas.values():
            tabela.filtrar(texto)

    def _aba_atual(self):
        atual = self.abas.get()
        return next((chave for chave, nome in self.nomes_abas.items() if nome == atual), 'extraidos')

    def _ao_trocar_aba(self):
        chave = self._aba_atual()
        self.dica_label.configure(text=self.dicas_abas[chave])
        if chave == 'sem_comprovante':
            self.check_desligados.pack(side=tk.LEFT, padx=(14, 0))
        else:
            self.check_desligados.pack_forget()

    def _habilitar_resultados(self, ativo):
        for botao in self.botoes_resultado:
            botao.configure(state='normal' if ativo else 'disabled')

    def _abrir_extraido(self, item):
        if self.resultado and item.get('arquivo'):
            caminho = os.path.join(self.resultado.pasta_saida, item['arquivo'])
            if os.path.exists(caminho):
                abrir_no_sistema(caminho)

    def _buscar_funcionario(self, item):
        if not self.pdf_folder_var.get():
            return
        self.open_search_window([{'conta': item['conta'], 'nome': item['nome'], 'ccusto': item['ccusto']}])

    def abrir_pasta_saida(self):
        if self.resultado and os.path.isdir(self.resultado.pasta_saida):
            abrir_no_sistema(self.resultado.pasta_saida)

    def exportar_excel(self):
        if not self.resultado:
            return
        import pandas as pd
        destino = filedialog.asksaveasfilename(
            title="Salvar relatório", defaultextension=".xlsx",
            initialdir=self.resultado.pasta_saida,
            initialfile=f"relatorio_comprovantes_{time.strftime('%Y%m%d_%H%M')}.xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")])
        if not destino:
            return
        abas = {
            'Extraídos': (self.resultado.extraidos, [
                ('nome', 'Funcionário'), ('conta', 'Conta'), ('agencia', 'Agência'), ('ccusto', 'Centro de custo'),
                ('arquivo', 'Arquivo gerado'), ('pdf', 'PDF de origem'), ('paginas_pdf', 'Páginas')]),
            'Sem comprovante': (self.resultado.sem_comprovante, [
                ('nome', 'Funcionário'), ('conta', 'Conta'), ('agencia', 'Agência'),
                ('ccusto', 'Centro de custo'), ('situacao', 'Situação')]),
            'Sem cadastro': (self.resultado.sem_cadastro, [
                ('nome', 'Nome no comprovante'), ('conta', 'Conta'), ('agencia', 'Agência'), ('pdf', 'PDF'),
                ('pagina', 'Página'), ('planilha_nome', 'Nome parecido na planilha'),
                ('planilha_conta', 'Conta na planilha'), ('planilha_agencia', 'Agência na planilha'),
                ('planilha_ccusto', 'Centro de custo na planilha')]),
        }
        try:
            with pd.ExcelWriter(destino, engine='openpyxl') as writer:
                for aba, (linhas, colunas) in abas.items():
                    df = pd.DataFrame([
                        {titulo: (', '.join(map(str, l.get(c))) if isinstance(l.get(c), list) else l.get(c))
                         for c, titulo in colunas}
                        for l in linhas
                    ], columns=[t for _, t in colunas])
                    df.to_excel(writer, sheet_name=aba, index=False)
                    planilha = writer.sheets[aba]
                    planilha.freeze_panes = 'A2'
                    planilha.auto_filter.ref = planilha.dimensions
                    for i, titulo in enumerate(df.columns, 1):
                        largura = max([len(str(titulo))] + [len(str(v)) for v in df[titulo].head(500)])
                        planilha.column_dimensions[planilha.cell(1, i).column_letter].width = min(largura + 2, 60)
            self.write_log(f"📊 Relatório Excel salvo: {destino}")
            if messagebox.askyesno("Relatório salvo", "Relatório salvo. Deseja abrir agora?"):
                abrir_no_sistema(destino)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar o relatório: {e}")

    # ------------------------------------------------------------------ log

    def alternar_log(self):
        self._mostrar_log(not self._log_visivel)

    def _mostrar_log(self, visivel):
        self._log_visivel = visivel
        if visivel:
            self.log.pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 0), before=self.log_toggle)
            self.log_toggle.configure(text="▾ Detalhes do processamento")
        else:
            self.log.pack_forget()
            self.log_toggle.configure(text="▸ Detalhes do processamento")

    # ------------------------------------------------------------------ encerramento

    def ao_fechar(self):
        if self.processing:
            if not messagebox.askyesno("Processando", "O processamento ainda está em andamento.\n\n"
                                       "Cancelar e fechar? Nenhum arquivo da pasta de saída será alterado."):
                return
            self.cancelar()
            self._fechar_quando_parar()
            return
        self._salvar_preferencias()
        self.root.destroy()

    def _fechar_quando_parar(self):
        if self.processing:
            self.root.after(200, self._fechar_quando_parar)
        else:
            self._salvar_preferencias()
            self.root.destroy()


def main():
    ctk.set_default_color_theme("blue")
    root = ctk.CTk()
    App(root)
    root.mainloop()

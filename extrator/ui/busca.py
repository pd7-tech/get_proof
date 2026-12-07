"""Busca assistida de comprovantes não encontrados."""
import os
import re
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk
import pandas as pd

from ..pdfs import create_pdf, extrair_textos, montar_paginas
from ..processamento import listar_pdfs
from ..textos import clean_filename, normalize_account, normalize_path, normalize_search_text


class BuscaMixin:
    """Métodos da busca assistida usados pela janela principal."""

    def search_missing(self):
        """Busca assistida para comprovantes não encontrados"""
        if not self.pdf_folder_var.get():
            messagebox.showwarning("Aviso", "Selecione a pasta de PDFs primeiro!")
            return

        # Perguntar origem dos dados
        choice_win = tk.Toplevel(self.root)
        choice_win.title("Origem dos Dados")
        choice_win.geometry("450x250")
        choice_win.resizable(False, False)

        # Centralizar janela
        choice_win.transient(self.root)
        choice_win.grab_set()

        frame = ttk.Frame(choice_win, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="De onde deseja carregar os itens para buscar?",
                 font=('Segoe UI', 11, 'bold')).pack(pady=(0, 20))

        result = {'source': None}

        def use_txt():
            result['source'] = 'txt'
            choice_win.destroy()

        def use_excel():
            result['source'] = 'excel'
            choice_win.destroy()

        def cancel():
            result['source'] = None
            choice_win.destroy()

        # Botão 1: Arquivo TXT
        btn_frame1 = ttk.Frame(frame)
        btn_frame1.pack(fill=tk.X, pady=5)
        ttk.Button(btn_frame1, text="📄 Arquivo TXT de Não Encontrados",
                  command=use_txt, width=40).pack()
        ttk.Label(btn_frame1, text="Selecionar arquivo TXT gerado anteriormente",
                 font=('Segoe UI', 8), foreground='gray').pack()

        # Separador
        ttk.Separator(frame, orient='horizontal').pack(fill=tk.X, pady=15)

        # Botão 2: Excel
        btn_frame2 = ttk.Frame(frame)
        btn_frame2.pack(fill=tk.X, pady=5)
        ttk.Button(btn_frame2, text="📊 Planilha Excel Completa",
                  command=use_excel, width=40).pack()
        ttk.Label(btn_frame2, text="Buscar todos os registros do Excel",
                 font=('Segoe UI', 8), foreground='gray').pack()

        # Botão cancelar
        ttk.Button(frame, text="Cancelar", command=cancel, width=15).pack(pady=(20, 0))

        # Aguardar escolha
        self.root.wait_window(choice_win)

        missing_items = []

        if result['source'] == 'txt':
            # Selecionar arquivo TXT
            txt_file = filedialog.askopenfilename(
                title="Selecionar arquivo de não encontrados",
                initialdir=self.last_dir,
                filetypes=[("Arquivos de Texto", "*.txt"), ("Todos os arquivos", "*.*")]
            )

            if not txt_file:
                return

            txt_file = normalize_path(txt_file)
            missing_items = self.parse_missing_txt(txt_file)

            if not missing_items:
                messagebox.showinfo("Info", "Nenhum item encontrado no arquivo TXT.")
                return

            self.write_log(f"\n{'='*50}")
            self.write_log(f"🔍 BUSCA ASSISTIDA - Arquivo TXT")
            self.write_log(f"{'='*50}")
            self.write_log(f"📄 Arquivo: {os.path.basename(txt_file)}")
            self.write_log(f"📊 Total de itens: {len(missing_items)}")

        elif result['source'] == 'excel':
            # Usar a planilha carregada
            if self.planilha is None:
                messagebox.showwarning("Aviso", "Carregue uma planilha Excel primeiro!")
                return

            missing_items = []
            df = self.planilha.df
            for conta, nome, ccusto in df[['_conta', '_nome', '_ccusto']].itertuples(index=False, name=None):
                if pd.isna(conta) or str(conta).strip() == '':
                    continue
                missing_items.append({
                    'conta': str(conta).strip(),
                    'nome': str(nome).strip() if not pd.isna(nome) else 'N/A',
                    'ccusto': str(ccusto).strip() if not pd.isna(ccusto) else 'N/A',
                })

            if not missing_items:
                messagebox.showinfo("Info", "Nenhum registro válido encontrado no Excel.")
                return

            self.write_log(f"\n{'='*50}")
            self.write_log(f"🔍 BUSCA ASSISTIDA - Excel Completo")
            self.write_log(f"{'='*50}")
            self.write_log(f"📊 Total de registros: {len(missing_items)}")

        else:
            # Cancelado
            return

        # Abrir janela de busca assistida
        self.open_search_window(missing_items)

    def parse_missing_txt(self, txt_path):
        """Lê arquivo TXT e extrai informações dos não encontrados"""
        items = []
        try:
            with open(txt_path, 'r', encoding='utf-8') as f:
                lines = f.readlines()

            current = None
            for raw in lines:
                line = raw.strip()
                if not line:
                    continue

                # New block starts with pattern like: '1. PDF: filename.pdf'
                m = re.match(r'^\s*\d+\.\s*PDF:\s*(.+)$', line, re.IGNORECASE)
                if m:
                    if current:
                        # Ensure keys exist
                        current.setdefault('conta', 'N/A')
                        current.setdefault('nome', 'N/A')
                        current.setdefault('ccusto', 'N/A')
                        items.append(current)
                    current = {'pdf': m.group(1).strip(), 'conta': 'N/A', 'nome': 'N/A', 'ccusto': 'N/A'}
                    continue

                # If the file was produced by the older format (Conta:, Nome:, Centro de Custo:)
                if line.startswith('Conta:'):
                    if not current:
                        current = {'conta': 'N/A', 'nome': 'N/A', 'ccusto': 'N/A'}
                    current['conta'] = line.split('Conta:', 1)[1].strip()
                    continue
                if line.startswith('Nome:'):
                    if not current:
                        current = {'conta': 'N/A', 'nome': 'N/A', 'ccusto': 'N/A'}
                    current['nome'] = line.split('Nome:', 1)[1].strip()
                    continue
                if line.startswith('Centro de Custo:'):
                    if not current:
                        current = {'conta': 'N/A', 'nome': 'N/A', 'ccusto': 'N/A'}
                    current['ccusto'] = line.split('Centro de Custo:', 1)[1].strip()
                    continue

                # Parse the report format produced by this tool: 'Conta encontrada:' and 'Agência encontrada:'
                if line.lower().startswith('conta encontrada:'):
                    if not current:
                        current = {'conta': 'N/A', 'nome': 'N/A', 'ccusto': 'N/A'}
                    current['conta'] = line.split(':', 1)[1].strip()
                    continue
                if line.lower().startswith('agência encontrada:') or line.lower().startswith('agencia encontrada:'):
                    # We don't use agência here for the assisted search input, but keep it in case
                    if not current:
                        current = {'conta': 'N/A', 'nome': 'N/A', 'ccusto': 'N/A'}
                    # store as agencia (not used for search input)
                    current.setdefault('agencia', line.split(':', 1)[1].strip())
                    continue

                # Also accept lines like 'Página:' (ignored for search but could be stored)
                if line.startswith('Página:') or line.startswith('Pagina:'):
                    if current:
                        try:
                            current['pagina'] = int(line.split(':', 1)[1].strip())
                        except Exception:
                            current['pagina'] = line.split(':', 1)[1].strip()
                    continue

            # Append the last item
            if current:
                current.setdefault('conta', 'N/A')
                current.setdefault('nome', 'N/A')
                current.setdefault('ccusto', 'N/A')
                items.append(current)

        except Exception as e:
            self.write_log(f"❌ Erro ao ler arquivo: {e}")

        # Normalize to expected keys for open_search_window: conta, nome, ccusto
        normalized = []
        for it in items:
            normalized.append({
                'conta': it.get('conta', 'N/A'),
                'nome': it.get('nome', 'N/A'),
                'ccusto': it.get('ccusto', 'N/A')
            })

        return normalized

    def open_search_window(self, missing_items):
        """Abre janela interativa para buscar e confirmar comprovantes"""
        ACCENT = self.ACCENT
        search_win = ctk.CTkToplevel(self.root)
        search_win.title("Busca Assistida - Comprovantes Não Encontrados")
        search_win.geometry("1050x720")
        search_win.transient(self.root)

        main_frame = ctk.CTkFrame(search_win, fg_color="transparent")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        ctk.CTkLabel(main_frame, text="Busca Assistida de Comprovantes",
                     font=("Segoe UI", 14, "bold"), text_color=ACCENT).pack(pady=(0, 6))

        info_text = (f"Total de comprovantes não encontrados: {len(missing_items)}\n"
                     "Selecione um item e clique em 'Buscar' para procurar nos PDFs com critérios flexíveis.")
        ctk.CTkLabel(main_frame, text=info_text, font=("Segoe UI", 9)).pack(pady=(0, 10))

        content_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        content_frame.pack(fill=tk.BOTH, expand=True)

        # Lista (esquerda)
        list_frame = ctk.CTkFrame(content_frame, corner_radius=8)
        list_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))
        ctk.CTkLabel(list_frame, text="📋 Não Encontrados",
                     font=("Segoe UI", 10, "bold"), text_color=ACCENT).pack(anchor=tk.W, padx=10, pady=(8, 4))

        tree_container = ctk.CTkFrame(list_frame, fg_color="transparent")
        tree_container.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        columns = ('conta', 'nome', 'ccusto')
        tree = ttk.Treeview(tree_container, columns=columns, show='headings', height=18)
        tree.heading('conta', text='Conta')
        tree.heading('nome', text='Nome')
        tree.heading('ccusto', text='Centro de Custo')
        tree.column('conta', width=100)
        tree.column('nome', width=250)
        tree.column('ccusto', width=150)
        scrollbar = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        for item in missing_items:
            tree.insert('', tk.END, values=(item.get('conta', ''), item.get('nome', ''), item.get('ccusto', '')))

        # Resultados (direita)
        results_frame = ctk.CTkFrame(content_frame, corner_radius=8)
        results_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        ctk.CTkLabel(results_frame, text="🔍 Resultados da Busca",
                     font=("Segoe UI", 10, "bold"), text_color=ACCENT).pack(anchor=tk.W, padx=10, pady=(8, 4))

        results_text = ctk.CTkTextbox(results_frame, font=("Courier New", 9), state='disabled')
        results_text.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))

        # Botões
        button_frame = ctk.CTkFrame(main_frame, fg_color="transparent")
        button_frame.pack(fill=tk.X, pady=(10, 0))

        status_var = tk.StringVar(value="Selecione um item e clique em Buscar")
        status_lbl = ctk.CTkLabel(button_frame, text="Selecione um item e clique em Buscar",
                                   font=("Segoe UI", 9), text_color="gray")
        status_lbl.pack(side=tk.LEFT, padx=(0, 10))
        status_var.trace_add('write', lambda *_: status_lbl.configure(text=status_var.get()))

        # Variável para armazenar resultados da busca atual
        current_results = {'matches': [], 'selected_item': None}

        def search_selected():
            """Busca o item selecionado nos PDFs (roda em thread para não travar a UI)"""
            selection = tree.selection()
            if not selection:
                messagebox.showwarning("Aviso", "Selecione um item para buscar!")
                return

            item_id = selection[0]
            values = tree.item(item_id)['values']
            conta = values[0]
            nome = values[1]
            ccusto = values[2]

            current_results['selected_item'] = {'conta': conta, 'nome': nome, 'ccusto': ccusto}

            # Preparar UI antes de rodar a busca
            status_var.set(f"Buscando: {nome}...")
            results_text.configure(state='normal')
            results_text.delete("0.0", "end")
            results_text.insert("end", f"Buscando por:\n")
            results_text.insert("end", f"  Conta: {conta}\n")
            results_text.insert("end", f"  Nome: {nome}\n")
            results_text.insert("end", f"  C.Custo: {ccusto}\n")
            results_text.insert("end", f"\n{'='*50}\n\n")
            results_text.configure(state='disabled')

            def worker():
                try:
                    matches = self.flexible_search(conta, nome, ccusto)
                except Exception as e:
                    matches = []
                    err = e
                else:
                    err = None

                def finish_ui():
                    current_results['matches'] = matches
                    results_text.configure(state='normal')
                    results_text.delete("0.0", "end")
                    if err:
                        results_text.insert("end", f"❌ Erro durante a busca: {err}\n")
                        status_var.set("Erro na busca")
                    elif matches:
                        results_text.insert("end", f"✓ Encontrados {len(matches)} possíveis matches:\n\n")
                        for i, match in enumerate(matches, 1):
                            results_text.insert("end", f"{i}. PDF: {match['pdf']}\n")
                            results_text.insert("end", f"   Página: {match['page'] + 1}\n")
                            results_text.insert("end", f"   Critério: {match.get('criteria','?')}\n")
                            results_text.insert("end", f"   Trecho:\n")
                            results_text.insert("end", f"   {match.get('snippet','')}\n")
                            results_text.insert("end", f"\n{'-'*50}\n\n")
                        status_var.set(f"Encontrados {len(matches)} possíveis matches - Revise e confirme")
                    else:
                        results_text.insert("end", "❌ Nenhum match encontrado mesmo com busca flexível.\n\n")
                        results_text.insert("end", "Dicas:\n")
                        results_text.insert("end", "• Verifique se o nome está correto\n")
                        results_text.insert("end", "• Verifique se a conta está correta\n")
                        results_text.insert("end", "• Verifique se o comprovante está no PDF\n")
                        status_var.set("Nenhum match encontrado")
                    results_text.configure(state='disabled')

                # Agendar atualização da UI
                self.ui(finish_ui)

            # Rodar busca em thread separada para não travar a interface
            threading.Thread(target=worker, daemon=True).start()

        def extract_selected():
            """Extrai os matches selecionados"""
            if not current_results['matches']:
                messagebox.showwarning("Aviso", "Faça uma busca primeiro!")
                return

            # Abrir diálogo de confirmação com lista de matches
            confirm_msg = f"Confirmar extração de {len(current_results['matches'])} comprovante(s)?\n\n"
            for match in current_results['matches']:
                confirm_msg += f"• {match['pdf']} - Pág {match['page'] + 1}\n"

            if not messagebox.askyesno("Confirmar Extração", confirm_msg):
                return

            # Extrair
            item = current_results['selected_item']
            out_dir = normalize_path(self.out_var.get() or "comprovantes_extraidos")
            pdf_folder = normalize_path(self.pdf_folder_var.get())

            success_count = 0
            for match in current_results['matches']:
                pdf_path = os.path.join(pdf_folder, match['pdf'])
                nome_str = clean_filename(item['nome'])
                ccusto_str = clean_filename(item['ccusto'])

                # Criar subpasta para o centro de custo
                ccusto_folder = os.path.join(out_dir, ccusto_str)
                Path(ccusto_folder).mkdir(parents=True, exist_ok=True)

                # Salvar na pasta do ccusto (mantém prefixo de ccusto, com sufixo _manual)
                out_path = os.path.join(ccusto_folder, f"{ccusto_str}_{nome_str}_manual.pdf")
                i = 1
                while os.path.exists(out_path):
                    out_path = os.path.join(ccusto_folder, f"{ccusto_str}_{nome_str}_manual_{i}.pdf")
                    i += 1

                pages_written = create_pdf(pdf_path, [match['page']], out_path)
                if pages_written and pages_written > 0:
                    # Somar pelo número de páginas extraídas (normalmente 1 neste fluxo manual)
                    success_count += pages_written
                    self.write_log(f"✓ Extraído manualmente: {ccusto_str}/{ccusto_str}_{nome_str}_manual (pág {match['page'] + 1})")

            messagebox.showinfo("Sucesso", f"{success_count} comprovante(s) extraído(s) com sucesso!")
            status_var.set(f"Extraídos {success_count} comprovantes")

            # Remover item da lista
            if success_count > 0:
                tree.delete(tree.selection())

        ctk.CTkButton(button_frame, text="🔍 Buscar", command=search_selected, width=120,
                      fg_color=ACCENT, hover_color=self.ACCENT_HOVER).pack(side=tk.RIGHT, padx=(5, 0))
        ctk.CTkButton(button_frame, text="✓ Extrair Selecionados", command=extract_selected, width=180,
                      fg_color="#43A047", hover_color="#2E7D32").pack(side=tk.RIGHT, padx=(5, 0))
        ctk.CTkButton(button_frame, text="❌ Fechar", command=search_win.destroy, width=100,
                      fg_color="gray40", hover_color="gray30").pack(side=tk.RIGHT)

    def flexible_search(self, conta, nome, ccusto):
        """Busca flexível nos PDFs com múltiplos critérios relaxados"""
        matches = []
        pdf_folder = normalize_path(self.pdf_folder_var.get())

        try:
            pdf_files = listar_pdfs(pdf_folder)
        except OSError:
            return matches
        caminhos = [os.path.join(pdf_folder, name) for name in pdf_files]
        try:
            textos = extrair_textos(caminhos, self.cache)
        except Exception as e:
            self.write_log(f"⚠️ Erro ao ler PDFs: {e}")
            return matches

        conta_norm = normalize_account(conta)
        nome_norm = normalize_search_text(nome)
        nome_parts = [p for p in nome_norm.split() if len(p) >= 3]

        # Buscar em cada PDF
        for pdf_name in pdf_files:
            pdf_path = os.path.join(pdf_folder, pdf_name)

            try:
                pages = montar_paginas(textos[pdf_path])

                for page_num, page_data in pages.items():
                    text = page_data['text']
                    text_norm = page_data['norm_text']
                    text_numbers = page_data['numbers']

                    criteria_met = []

                    # Critério 1: Conta encontrada
                    if conta_norm and conta_norm in text_numbers:
                        criteria_met.append("Conta exata")

                    # Critério 2: Nome completo encontrado
                    if nome_norm and nome_norm in text_norm:
                        criteria_met.append("Nome completo")

                    # Critério 3: Múltiplas partes do nome (flexível)
                    if nome_parts:
                        found_parts = sum(1 for part in nome_parts if part in text_norm)
                        if found_parts >= max(2, len(nome_parts) // 2):
                            criteria_met.append(f"{found_parts}/{len(nome_parts)} partes do nome")

                    # Critério 4: Primeiro e último nome
                    if len(nome_parts) >= 2:
                        if nome_parts[0] in text_norm and nome_parts[-1] in text_norm:
                            criteria_met.append("Primeiro + último nome")

                    # Se encontrou pelo menos 1 critério, adicionar como candidato
                    if criteria_met:
                        # Extrair snippet (contexto)
                        snippet = self.extract_snippet(text, nome, conta)

                        matches.append({
                            'pdf': pdf_name,
                            'page': page_num,
                            'criteria': ", ".join(criteria_met),
                            'snippet': snippet,
                            'score': len(criteria_met)
                        })

            except Exception as e:
                self.write_log(f"⚠️ Erro ao processar {pdf_name}: {e}")
                continue

        # Ordenar por score (mais critérios primeiro)
        matches.sort(key=lambda x: x['score'], reverse=True)

        return matches

    def extract_snippet(self, text, nome, conta, context_chars=150):
        """Extrai trecho do texto ao redor do nome/conta encontrado"""
        text = text or ""

        # Tentar encontrar posição do nome
        nome_clean = str(nome).strip()
        pos = text.upper().find(nome_clean.upper())

        if pos == -1:
            # Tentar conta
            conta_clean = str(conta).strip()
            pos = text.find(conta_clean)

        if pos == -1:
            # Retornar início do texto
            snippet = text[:context_chars * 2]
        else:
            # Extrair contexto ao redor
            start = max(0, pos - context_chars)
            end = min(len(text), pos + len(nome_clean) + context_chars)
            snippet = text[start:end]

        # Limpar e formatar
        snippet = ' '.join(snippet.split())
        if len(snippet) > 300:
            snippet = snippet[:300] + "..."

        return snippet

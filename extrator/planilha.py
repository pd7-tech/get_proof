"""Leitura da planilha de funcionários."""
import hashlib
import io
from pathlib import Path

import pandas as pd

from .textos import find_column


class Planilha:
    """Registros da planilha. Colunas: _nome, _agencia, _conta, _ccusto, _situacao."""

    conta_col = '_conta'
    agencia_col = '_agencia'
    nome_col = '_nome'
    ccusto_col = '_ccusto'

    def __init__(self, df, revisao):
        self.df = df
        self.revisao = revisao


def carregar_planilha(path, write_log=print):
    """Lê todas as abas e retorna `Planilha`, ou None se não houver registros válidos."""
    try:
        contents = Path(path).read_bytes()
        all_rows = []
        sheets_loaded = 0

        def _has_data(val):
            """Retorna True se o valor tem conteúdo real (não vazio/nan/traço)."""
            if val is None:
                return False
            s = str(val).strip()
            return s not in ('', '-', 'nan', 'NaN', 'None', 'NaT', 'nat')

        with pd.ExcelFile(io.BytesIO(contents)) as xl:
            sheets = {sheet: pd.read_excel(xl, sheet_name=sheet, dtype=str) for sheet in xl.sheet_names}
        for sheet, df_sheet in sheets.items():
            if df_sheet.empty:
                continue

            nome_col = find_column(df_sheet, ['nome social', 'nome', 'funcionario'])
            if not nome_col:
                continue

            agencia_col  = find_column(df_sheet, ['agencia', 'agência', 'ag', 'agency'])
            conta_col    = find_column(df_sheet, ['conta', 'account', 'conta corrente'])
            ccusto_col   = find_column(df_sheet, [
                'descrição ccusto', 'descricao ccusto', 'descrição de ccusto',
                'descricao de ccusto', 'desc ccusto', 'ccusto', 'centro de custo', 'setor',
                'contrato', 'descrição contrato', 'descricao contrato',
                'desc contrato', 'projeto', 'cliente',
            ])

            # Detectar coluna duplicada Conta.1 (segunda coluna Conta no export do RH)
            # pandas renomeia automaticamente duplicatas: Conta → Conta, Conta → Conta.1
            conta1_col = 'Conta.1' if 'Conta.1' in df_sheet.columns else None
            # Opcional: usada apenas para filtrar o relatório de funcionários sem comprovante.
            situacao_col = find_column(df_sheet, ['situação', 'situacao'])
            if not conta_col or not (agencia_col or conta1_col):
                write_log(f"  ⚠️ Aba '{sheet}' ignorada por falta de colunas bancárias.")
                continue

            # Forward-fill na coluna ccusto para tratar células mescladas no Excel.
            if ccusto_col and ccusto_col in df_sheet.columns:
                df_sheet[ccusto_col] = df_sheet[ccusto_col].ffill()

            sheet_ccusto = sheet.strip()
            rows_in_sheet = 0

            # Itera só as colunas usadas (a planilha do RH tem mais de 100 colunas).
            usadas = list(dict.fromkeys(
                c for c in (nome_col, agencia_col, conta_col, conta1_col, ccusto_col, situacao_col) if c
            ))
            for _, row in df_sheet[usadas].iterrows():
                nome_val = row.get(nome_col)
                if pd.isna(nome_val) or str(nome_val).strip() == '':
                    continue

                # ── Lógica de banco (dois formatos coexistem na planilha) ──────────
                # Formato A: coluna Agencia preenchida  → Agencia=agência, Conta=conta
                # Formato B: coluna Agencia vazia       → Conta=agência,  Conta.1=conta
                agencia_raw = str(row.get(agencia_col, '')) if agencia_col else ''
                conta_raw   = str(row.get(conta_col, ''))   if conta_col   else ''
                conta1_raw  = str(row.get(conta1_col, ''))  if conta1_col  else ''

                if _has_data(agencia_raw):
                    agencia_val = agencia_raw.strip()
                    conta_val   = conta_raw.strip()
                elif _has_data(conta1_raw):
                    # Conta.1 presente → Conta guarda agência, Conta.1 guarda a conta
                    agencia_val = conta_raw.strip()
                    conta_val   = conta1_raw.strip()
                else:
                    agencia_val = ''
                    conta_val   = conta_raw.strip()

                # ── Centro de custo ───────────────────────────────────────────────
                if ccusto_col and _has_data(row.get(ccusto_col)):
                    ccusto_val = str(row[ccusto_col]).strip()
                else:
                    ccusto_val = sheet_ccusto  # nome da aba como fallback
                situacao_val = row.get(situacao_col) if situacao_col else None
                all_rows.append({
                    '_nome':    str(nome_val).strip(),
                    '_agencia': agencia_val,
                    '_conta':   conta_val,
                    '_ccusto':  ccusto_val or sheet_ccusto,
                    '_situacao': str(situacao_val).strip() if _has_data(situacao_val) else '',
                })
                rows_in_sheet += 1

            if rows_in_sheet > 0:
                write_log(f"  ✓ Aba '{sheet}': {rows_in_sheet} registros")
                sheets_loaded += 1

        if not all_rows:
            write_log("⚠️ Nenhum registro válido encontrado na planilha!")
            return None

        df = pd.DataFrame(all_rows)

        # Estatísticas de centros de custo detectados
        ccusto_counts = df['_ccusto'].value_counts()
        sem_banco = (df['_conta'].str.strip() == '').sum()

        write_log(f"\nAbas carregadas: {sheets_loaded} | Total de registros: {len(df)}")
        write_log(f"  📊 Centros de custo (CCusto): {len(ccusto_counts)} únicos")
        for ccusto_name, count in ccusto_counts.items():
            write_log(f"     • {ccusto_name}: {count} funcionários")
        if sem_banco:
            write_log(f"  ⚠️ {sem_banco} registros sem dados bancários (serão ignorados)")
        write_log(f"✓ Colunas mapeadas: Nome, Agência+Conta (duplo formato), Descrição Ccusto")
        return Planilha(df, hashlib.sha256(contents).hexdigest())
    except Exception as e:
        write_log(f"Erro ao carregar planilha: {e}")
        import traceback
        write_log(traceback.format_exc())
        return None

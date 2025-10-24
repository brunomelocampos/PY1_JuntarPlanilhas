# juntar_planilhas_GUI.py
# -*- coding: utf-8 -*-
"""
GUI simples (Tkinter) para juntar planilhas Excel:
- Seleciona a pasta de ENTRADA com arquivos .xls/.xlsx
- Define os caminhos de SAÍDA para o XLSX consolidado e o TXT de colunas ignoradas
- Usa todas as abas de todos os arquivos e mantém só a interseção de colunas
- Botão para criar um atalho (.BAT) no Desktop para abrir a GUI nas próximas vezes

Dependências (Windows):
    python -m pip install --upgrade pip
    python -m pip install pandas openpyxl "xlrd==1.2.0"
"""

import os, sys, glob, datetime, traceback
from typing import List, Dict, Set, Tuple
import pandas as pd

import tkinter as tk
from tkinter import filedialog, messagebox

# ----------------- Lógica de junção -----------------

def normalize_col(name: str) -> str:
    if name is None:
        return ""
    return " ".join(str(name).strip().replace("\n", " ").split()).lower()

def read_all_sheets(path: str):
    out = []
    with pd.ExcelFile(path) as xls:
        for sheet in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet, header=0)
            df = df.loc[:, ~df.columns.duplicated()]
            out.append((path, sheet, df))
    return out

def compute_common_columns(dfs: List[pd.DataFrame]):
    norm_maps: List[Dict[str, str]] = []
    for df in dfs:
        mapping = {}
        for c in df.columns:
            n = normalize_col(c)
            if n and n not in mapping:
                mapping[n] = c
        norm_maps.append(mapping)

    if not norm_maps:
        return [], []

    common_norm: Set[str] = set(norm_maps[0].keys())
    for m in norm_maps[1:]:
        common_norm &= set(m.keys())

    if not common_norm:
        return [], norm_maps

    first_map = norm_maps[0]
    ordered_common_norm = [n for n in first_map.keys() if n in common_norm]
    ordered_common_first_original = [first_map[n] for n in ordered_common_norm]
    return ordered_common_first_original, norm_maps

def juntar_planilhas(input_dir: str, out_xlsx: str=None, out_txt: str=None, log=lambda *a, **k: None):
    if not input_dir or not os.path.isdir(input_dir):
        raise ValueError("Caminho de entrada inválido.")

    xlsx_files = glob.glob(os.path.join(input_dir, "*.xlsx"))
    xls_files  = glob.glob(os.path.join(input_dir, "*.xls"))
    all_files = sorted(list(set(xlsx_files + xls_files)))

    log(f"Arquivos encontrados: {len(all_files)}")
    if not all_files:
        raise RuntimeError("Nenhum arquivo .xls ou .xlsx encontrado na pasta.")

    dataframes: List[pd.DataFrame] = []
    origins: List[Tuple[str, str]] = []
    errors = []
    empty_sheets: List[Tuple[str, str]] = []

    for f in all_files:
        try:
            sheets = read_all_sheets(f)
            for file_path, sheet_name, df in sheets:
                if df is None or len(df.columns) == 0:
                    empty_sheets.append((file_path, sheet_name))
                    continue
                df = df.loc[:, ~df.columns.duplicated()]
                dataframes.append(df)
                origins.append((file_path, sheet_name))
        except Exception as e:
            errors.append(f"{os.path.basename(f)} - Erro ao ler: {e}")

    if not dataframes:
        raise RuntimeError("Não foi possível ler nenhuma aba com colunas válidas.")

    common_cols_first_order, _ = compute_common_columns(dataframes)
    if not common_cols_first_order:
        raise RuntimeError("Não há colunas em comum entre todas as abas de todos os arquivos.")

    aligned_dfs: List[pd.DataFrame] = []
    for df in dataframes:
        norm_to_orig_this_df = {normalize_col(orig): orig for orig in df.columns}
        cols_for_this_df = []
        for col_in_first in common_cols_first_order:
            n = normalize_col(col_in_first)
            if n in norm_to_orig_this_df:
                cols_for_this_df.append(norm_to_orig_this_df[n])
        aligned_dfs.append(df.reindex(columns=cols_for_this_df))

    combined_df = pd.concat(aligned_dfs, ignore_index=True)
    log(f"Linhas consolidadas: {len(combined_df)} | Colunas: {len(common_cols_first_order)}")

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    if not out_xlsx:
        out_xlsx = os.path.join(input_dir, f"consolidado_intersecao_todas_abas_{timestamp}.xlsx")
    if not out_txt:
        out_txt  = os.path.join(input_dir, f"colunas_ignoradas_todas_abas_{timestamp}.txt")

    # Garante extensões corretas (.xlsx / .txt) mesmo se o usuário esquecer
    if os.path.splitext(out_xlsx)[1].lower() != ".xlsx":
        out_xlsx += ".xlsx"
    if os.path.splitext(out_txt)[1].lower() != ".txt":
        out_txt += ".txt"

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        combined_df.to_excel(writer, sheet_name="Consolidado", index=False)

    # Relatório
    lines: List[str] = []
    lines.append("Relatório de colunas ignoradas por arquivo e por aba")
    lines.append("(Colunas ignoradas = colunas que NÃO estão presentes em TODAS as abas de TODOS os arquivos)")
    lines.append("")
    lines.append(f"Total de arquivos encontrados: {len(all_files)}")
    lines.append(f"Total de abas lidas com colunas válidas: {len(dataframes)}")
    lines.append(f"Total de linhas consolidadas: {len(combined_df)}")
    lines.append("")
    if errors:
        lines.append("Arquivos com erro de leitura:")
        for v in errors:
            lines.append(f" - {v}")
        lines.append("")
    if empty_sheets:
        lines.append("Abas ignoradas por não conter colunas:")
        for fp, sn in empty_sheets:
            lines.append(f" - {os.path.basename(fp)} :: {sn}")
        lines.append("")
    lines.append("Colunas usadas (interseção global):")
    lines.append(", ".join(map(str, common_cols_first_order)))
    lines.append("")
    for (file_path, sheet_name), df in zip(origins, dataframes):
        norm_set_df = {normalize_col(c) for c in df.columns}
        norm_common = {normalize_col(c) for c in common_cols_first_order}
        ignored_norm = norm_set_df - norm_common
        ignored_originals = [c for c in df.columns if normalize_col(c) in ignored_norm]
        lines.append(f"[{os.path.basename(file_path)} :: {sheet_name}]")
        if ignored_originals:
            lines.append("  Colunas ignoradas:")
            for c in ignored_originals:
                lines.append(f"    - {c}")
        else:
            lines.append("  Nenhuma coluna ignorada (todas presentes na interseção).")
        lines.append("")

    with open(out_txt, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    log("Concluído!")
    log(f"XLSX: {out_xlsx}")
    log(f"TXT : {out_txt}")
    return out_xlsx, out_txt

# ----------------- Utilidades -----------------

def get_desktop_dir() -> str:
    # Tenta OneDrive\Desktop primeiro, depois USERPROFILE\Desktop
    candidates = []
    onedrive = os.environ.get("OneDrive")
    userprofile = os.environ.get("USERPROFILE", os.path.expanduser("~"))
    if onedrive:
        candidates.append(os.path.join(onedrive, "Desktop"))
    if userprofile:
        candidates.append(os.path.join(userprofile, "Desktop"))
    for p in candidates:
        if p and os.path.isdir(p):
            return p
    return os.path.join(userprofile, "Desktop")

def criar_atalho_no_desktop():
    desktop = get_desktop_dir()
    script_path = os.path.abspath(__file__)
    py = sys.executable  # usa o mesmo Python que abriu a GUI
    bat_path = os.path.join(desktop, "Juntar_Planilhas.bat")
    conteudo = (
        '@echo off\r\n'
        f'"{py}" "{script_path}"\r\n'
        'exit /b\r\n'
    )
    try:
        with open(bat_path, "w", encoding="utf-8") as f:
            f.write(conteudo)
        return bat_path
    except Exception as e:
        raise RuntimeError(f"Falha ao criar atalho: {e}")

# ----------------- GUI -----------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Juntar Planilhas (todas as abas)")
        self.resizable(False, False)

        self.var_input = tk.StringVar()
        self.var_out_xlsx = tk.StringVar()
        self.var_out_txt  = tk.StringVar()

        tk.Label(self, text="Pasta de entrada (.xls / .xlsx):").grid(row=0, column=0, sticky="w", padx=8, pady=(8,2))
        frm1 = tk.Frame(self); frm1.grid(row=1, column=0, sticky="ew", padx=8)
        tk.Entry(frm1, textvariable=self.var_input, width=60).pack(side="left", fill="x", expand=True)
        tk.Button(frm1, text="Selecionar...", command=self.pick_input_dir).pack(side="left", padx=(6,0))

        tk.Label(self, text="Arquivo XLSX de saída:").grid(row=2, column=0, sticky="w", padx=8, pady=(8,2))
        frm2 = tk.Frame(self); frm2.grid(row=3, column=0, sticky="ew", padx=8)
        tk.Entry(frm2, textvariable=self.var_out_xlsx, width=60).pack(side="left", fill="x", expand=True)
        tk.Button(frm2, text="Salvar como...", command=self.pick_out_xlsx).pack(side="left", padx=(6,0))

        tk.Label(self, text="Arquivo TXT de relatório:").grid(row=4, column=0, sticky="w", padx=8, pady=(8,2))
        frm3 = tk.Frame(self); frm3.grid(row=5, column=0, sticky="ew", padx=8)
        tk.Entry(frm3, textvariable=self.var_out_txt, width=60).pack(side="left", fill="x", expand=True)
        tk.Button(frm3, text="Salvar como...", command=self.pick_out_txt).pack(side="left", padx=(6,0))

        frm_btn = tk.Frame(self); frm_btn.grid(row=6, column=0, sticky="ew", padx=8, pady=(8,6))
        tk.Button(frm_btn, text="Executar", command=self.run).pack(side="left")
        tk.Button(frm_btn, text="Criar atalho no Desktop", command=self.make_shortcut).pack(side="left", padx=(6,0))
        tk.Button(frm_btn, text="Sair", command=self.destroy).pack(side="left", padx=(6,0))

        tk.Label(self, text="Log:").grid(row=7, column=0, sticky="w", padx=8)
        self.txt = tk.Text(self, width=80, height=14); self.txt.grid(row=8, column=0, padx=8, pady=(0,8))

    def log(self, msg: str):
        self.txt.insert("end", str(msg)+"\n"); self.txt.see("end"); self.update_idletasks()

    def pick_input_dir(self):
        p = filedialog.askdirectory(title="Selecione a pasta de entrada")
        if p: self.var_input.set(p)

    def _ensure_ext(self, path: str, ext: str) -> str:
        # Garante que tenha a extensão desejada (ex.: ".txt" / ".xlsx")
        root, e = os.path.splitext(path)
        return path if e.lower() == ext else (root + ext)

    def pick_out_xlsx(self):
        p = filedialog.asksaveasfilename(
            title="Salvar consolidado como",
            defaultextension=".xlsx",
            filetypes=[("Excel (*.xlsx)", "*.xlsx")]
        )
        if p:
            p = self._ensure_ext(p, ".xlsx")
            self.var_out_xlsx.set(p)

    def pick_out_txt(self):
        p = filedialog.asksaveasfilename(
            title="Salvar relatório como",
            defaultextension=".txt",
            filetypes=[("Texto (*.txt)", "*.txt")]
        )
        if p:
            p = self._ensure_ext(p, ".txt")
            self.var_out_txt.set(p)

    def make_shortcut(self):
        try:
            bat_path = criar_atalho_no_desktop()
            messagebox.showinfo("Atalho criado", f"Atalho criado no Desktop:\n{bat_path}")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

    def run(self):
        try:
            input_dir = self.var_input.get().strip()
            out_xlsx = self.var_out_xlsx.get().strip() or None
            out_txt  = self.var_out_txt.get().strip() or None
            self.log("Iniciando...")
            self.log(f"Pasta de entrada: {input_dir}")
            if out_xlsx: self.log(f"Saída XLSX: {out_xlsx}")
            if out_txt:  self.log(f"Saída TXT : {out_txt}")
            xlsx_path, txt_path = juntar_planilhas(input_dir, out_xlsx, out_txt, log=self.log)
            messagebox.showinfo("Concluído", f"Consolidado salvo em:\n{xlsx_path}\n\nRelatório salvo em:\n{txt_path}")
        except Exception as e:
            self.log("ERRO: " + str(e))
            self.log(traceback.format_exc())
            messagebox.showerror("Erro", str(e))

if __name__ == "__main__":
    App().mainloop()

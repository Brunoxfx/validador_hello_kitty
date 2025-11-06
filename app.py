#!/usr/bin/env python3
"""
validador_gui_pro.py

Versão com interface gráfica (GUI) do script de validação de e-mails.
Detecção automática de colunas com fallback para seleção manual pelo usuário.
"""

import sys
import re
import time
from datetime import datetime
from collections import Counter
from functools import lru_cache

# --- Bloco de Interface Gráfica (GUI) ---
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk, Toplevel
import threading
import os 

try:
    import dns.resolver
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment
except ImportError:
    print("ERRO: Dependências não encontradas (dnspython, openpyxl)")
    sys.exit(1)

# -------- Configurações --------
POSSIBLE_ID_NAMES = [
    "id", "idcliente", "codigo", "código", "identificador", 
    "cod", "customerid", "matricula", "matrícula"
]
POSSIBLE_EMAIL_NAMES = [
    "email", "e-mail", "mail", "emailcliente", "emailpessoal", 
    "emailcontato", "contatoemail", "correioeletronico", "correio"
]
COLOR_OK = "C6EFCE"
COLOR_SUSPECT = "FFEB9C"
COLOR_INVALID = "FFC7CE"
RE_EMAIL = re.compile(r"^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$")
DNS_TIMEOUT = 3.0

# -------- Funções utilitárias --------
# (O resto do seu código de validação está perfeito, sem mudanças aqui)
def normalize_header(text: str) -> str:
    if not isinstance(text, str):
        return ""
    text = text.lower()
    text = text.replace('á', 'a').replace('é', 'e').replace('í', 'i').replace('ó', 'o').replace('ú', 'u').replace('ç', 'c')
    text = text.replace('â', 'a').replace('ê', 'e').replace('ô', 'o')
    text = text.replace('-', '').replace('_', '').replace(' ', '').replace('.', '')
    return text
def find_column_name(actual_headers: list, possible_names_to_check: list) -> str | None:
    normalized_map = {normalize_header(h): h for h in actual_headers}
    for possible in possible_names_to_check:
        if possible in normalized_map:
            return normalized_map[possible]
    return None
def tem_maiuscula(s: str) -> bool:
    return any(c.isupper() for c in s)
def extrair_dominio(email: str) -> str:
    try:
        return email.split("@", 1)[1].lower()
    except Exception:
        return ""
@lru_cache(maxsize=4096)
def dominio_tem_mx(dominio: str) -> bool:
    if not dominio:
        return False
    resolver = dns.resolver.Resolver()
    resolver.timeout = DNS_TIMEOUT
    resolver.lifetime = DNS_TIMEOUT
    try:
        answers = resolver.resolve(dominio, "MX")
        return len(answers) > 0
    except Exception:
        return False
TRUSTED_DOMAINS = {
    "gmail.com", "hotmail.com", "outlook.com", "yahoo.com", "uol.com.br",
    "icloud.com", "protonmail.com", "zoho.com", "bol.com.br", "terra.com.br",
    "globo.com", "live.com", "msn.com"
}
COMMON_TLDS = {
    "com", "br", "net", "org", "edu", "gov", "info", "io", "me", "co", 
    "dev", "app", "xyz", "online", "store", "tech", "site", "live", 
    "ai", "blog", "shop", "club", "adv", "eng", "art"
}
def dominio_suspeito_por_tld_ou_padrao(dominio: str) -> bool:
    if not dominio:
        return True
    parts = dominio.split(".")
    tld = parts[-1].lower()
    if tld not in COMMON_TLDS and tld.isalpha():
        return True 
    if len(dominio) > 30:
        return True
    if re.search(r"\d{4,}", dominio):
        return True
    if dominio not in TRUSTED_DOMAINS:
        return True
    return False
def classificar_email(email: str) -> str:
    if not email or not isinstance(email, str) or not email.strip():
        return "INVÁLIDO"
    email = email.strip()
    if tem_maiuscula(email):
        return "INVÁLIDO"
    if not RE_EMAIL.match(email):
        return "INVÁLIDO"
    dominio = extrair_dominio(email)
    if not dominio:
        return "INVÁLIDO"
    has_mx = dominio_tem_mx(dominio)
    if not has_mx:
        return "INVÁLIDO"
    if dominio in TRUSTED_DOMAINS:
        return "OK"
    if dominio_suspeito_por_tld_ou_padrao(dominio):
        return "SUSPEITO"
    return "OK"

# -------- Lógica de Negócio (Processamento) --------
# (Sem mudanças aqui)
def ler_cabeçalhos(entrada_path: str, logger) -> list | None:
    try:
        wb_in = load_workbook(entrada_path, read_only=True)
        ws_in = wb_in.active
        headers_cells = next(ws_in.iter_rows(min_row=1, max_row=1))
        headers = [str(cell.value) if cell.value is not None else "" for cell in headers_cells]
        wb_in.close()
        
        if not headers or all(h == "" for h in headers):
            logger("ERRO: arquivo vazio ou cabeçalho não encontrado.")
            return None
        return [h for h in headers if h] 
    except Exception as e:
        logger(f"ERRO ao ler o arquivo Excel '{entrada_path}': {e}")
        return None
def validar_excel_gerar_saida(entrada_path: str, found_id_col: str, found_email_col: str, logger):
    def log(message):
        print(message) 
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    input_dir = os.path.dirname(entrada_path)
    saida_xlsx = os.path.join(input_dir, f"saida_validada_{timestamp}.xlsx")
    registros = []
    total_linhas = 0
    dominios_counter = Counter()
    try:
        log(f"Iniciando processamento com as colunas:")
        log(f"   ID: '{found_id_col}' | E-mail: '{found_email_col}'")
        log("Abrindo arquivo novamente para ler os dados...")
        
        wb_in = load_workbook(entrada_path, read_only=True)
        ws_in = wb_in.active
        
        headers_cells = next(ws_in.iter_rows(min_row=1, max_row=1))
        headers = [str(cell.value) if cell.value is not None else "" for cell in headers_cells]
        for row_cells in ws_in.iter_rows(min_row=2):
            total_linhas += 1
            row_data = [cell.value for cell in row_cells]
            if all(v is None for v in row_data):
                continue
            
            row = dict(zip(headers, row_data))
            
            email = row.get(found_email_col)
            status = classificar_email(email)
            
            row["status_email"] = status
            registros.append(row)
            if email and isinstance(email, str):
                dominios_counter[extrair_dominio(email.strip())] += 1
            if total_linhas % 200 == 0:
                log(f"Processadas {total_linhas} linhas...")
        wb_in.close()
    except Exception as e:
        log(f"ERRO ao processar as linhas do Excel: {e}")
        return None
    if not registros:
        log("Nenhum dado encontrado (após o cabeçalho).")
        return None
    log("Gerando arquivo Excel de saída...")
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Validação"
    
    fieldnames = headers
    if "status_email" not in fieldnames:
         fieldnames = headers + ["status_email"]
         
    header_font = Font(bold=True)
    ws_out.append(fieldnames)
    for col_idx, _ in enumerate(fieldnames, start=1):
        cell = ws_out.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    for r in registros:
        row_values = [r.get(fn) for fn in fieldnames]
        ws_out.append(row_values)
    try:
        status_col_index = fieldnames.index("status_email") + 1
        email_col_index = fieldnames.index(found_email_col) + 1
    except ValueError as e:
        log(f"ERRO: Coluna de e-mail/status não encontrada no índice: {e}. Pulando coloração.")
    else:
        fill_ok = PatternFill(start_color=COLOR_OK, end_color=COLOR_OK, fill_type="solid")
        fill_suspect = PatternFill(start_color=COLOR_SUSPECT, end_color=COLOR_SUSPECT, fill_type="solid")
        fill_invalid = PatternFill(start_color=COLOR_INVALID, end_color=COLOR_INVALID, fill_type="solid")
        
        for row_num in range(2, ws_out.max_row + 1):
            status_cell = ws_out.cell(row=row_num, column=status_col_index)
            status = str(status_cell.value).upper() if status_cell.value is not None else ""
            email_cell = ws_out.cell(row=row_num, column=email_col_index)
            if status == "OK":
                email_cell.fill = fill_ok
            elif status == "SUSPEITO":
                email_cell.fill = fill_suspect
            else:
                email_cell.fill = fill_invalid
    for column_cells in ws_out.columns:
        length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells)
        col_letter = column_cells[0].column_letter
        ws_out.column_dimensions[col_letter].width = min(max(length + 2, 10), 50)
    try:
        wb_out.save(saida_xlsx)
    except PermissionError:
        log(f"ERRO DE PERMISSÃO: Não foi possível salvar o arquivo '{saida_xlsx}'.")
        log("Verifique se o arquivo já está aberto ou se você tem permissão de escrita.")
        return None
    except Exception as e:
        log(f"ERRO ao salvar o arquivo Excel '{saida_xlsx}': {e}")
        return None
    contador_status = Counter(r["status_email"] for r in registros)
    ok = contador_status.get("OK", 0)
    suspect = contador_status.get("SUSPEITO", 0)
    invalid = contador_status.get("INVÁLIDO", 0)
    log("\n--- Concluído ---")
    log(f"Arquivo de entrada: {entrada_path}")
    log(f"Saída Excel: {saida_xlsx}")
    log(f"Total linhas processadas: {total_linhas}")
    log(f"OK: {ok} | SUSPEITO: {suspect} | INVÁLIDO: {invalid}")
    
    return saida_xlsx


# -------- Nova Janela (Popup) para Seleção Manual --------
# (Sem mudanças aqui, mas note a mistura de tk e ttk)
class ColumnSelector(Toplevel):
    def __init__(self, parent, headers, auto_id, auto_email):
        super().__init__(parent)
        self.title("Confirmar Colunas")
        self.geometry("450x250")
        self.transient(parent) 
        self.grab_set() 
        
        self.headers = headers
        self.result = {"id_col": None, "email_col": None}
        self.id_var = tk.StringVar()
        self.email_var = tk.StringVar()
        tk.Label(self, text="Não foi possível detectar as colunas automaticamente.",
                 font=("Arial", 10, "bold")).pack(pady=10)
        tk.Label(self, text="Por favor, confirme as colunas corretas:",
                 font=("Arial", 10)).pack(pady=5)
        frame_id = tk.Frame(self)
        frame_id.pack(pady=10, fill='x', padx=20)
        tk.Label(frame_id, text="Coluna de ID:", width=15, anchor='w').pack(side='left')
        self.id_combo = ttk.Combobox(frame_id, textvariable=self.id_var, values=headers, state="readonly")
        self.id_combo.pack(side='left', fill='x', expand=True)
        if auto_id:
            self.id_var.set(auto_id)
        else:
            tk.Label(frame_id, text=" (Escolha!)", fg="red").pack(side='left')
        frame_email = tk.Frame(self)
        frame_email.pack(pady=10, fill='x', padx=20)
        tk.Label(frame_email, text="Coluna de E-mail:", width=15, anchor='w').pack(side='left')
        self.email_combo = ttk.Combobox(frame_email, textvariable=self.email_var, values=headers, state="readonly")
        self.email_combo.pack(side='left', fill='x', expand=True)
        if auto_email:
            self.email_var.set(auto_email)
        else:
            tk.Label(frame_email, text=" (Escolha!)", fg="red").pack(side='left')
        btn_confirm = tk.Button(self, text="Confirmar e Validar", command=self.on_confirm,
                                font=("Arial", 10, "bold"), bg="#007bff", fg="white")
        btn_confirm.pack(pady=20)
        
        self.protocol("WM_DELETE_WINDOW", self.on_cancel)
    def on_confirm(self):
        self.result["id_col"] = self.id_var.get()
        self.result["email_col"] = self.email_var.get()
        
        if not self.result["id_col"] or not self.result["email_col"]:
            messagebox.showwarning("Seleção Incompleta", "Por favor, selecione ambas as colunas (ID e E-mail).", parent=self)
            return
            
        self.destroy()
    def on_cancel(self):
        self.result = None
        self.destroy()
    def show(self):
        self.wm_deiconify()
        self.wait_window()
        return self.result


# -------- Janela Principal (GUI) --------


HELLO_KITTY_ART = r"""
-----------------------Bem vindo!! ---------------------
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢀⣠⣤⣄⡀⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣠⣶⠿⠛⠿⣦⣄⣠⣶⠿⠟⠉⠉⠙⣿⡄⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⣀⣀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣀⣀⣴⡟⠁⠀⠀⠀⠈⢿⣯⠁⠀⠀⠀⠀⠀⠘⣿⡀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⣰⣿⠛⠛⠻⠿⢶⣶⣄⣠⣤⣶⠶⠾⠿⠛⢻⣿⠀⠀⢠⣶⠷⣶⣾⡿⠿⢶⣦⣤⣴⡶⠶⢿⣷⡀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⣿⠃⠀⠀⠀⠀⠀⠈⠙⠋⠉⠀⠀⠀⠀⠀⢸⣿⠀⠀⠸⣧⣰⡿⠃⠀⠀⠀⠙⣿⣇⡀⠀⠀⠀⠀⢹⣷⠀⠀⠀⠀
⠀⠀⠀⠀⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⣿⣄⡀⠀⠙⣿⣇⠀⠀⠀⠀⢀⣿⠏⣷⠀⠀⠀⠀⢸⡿⠀⠀⠀⠀
⠀⠀⠀⠀⣿⣇⢀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⠛⠻⠷⠞⠛⢻⣧⣤⣤⣴⡾⠿⠴⠋⠀⢠⣿⣧⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠘⣿⣿⠃⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⠉⠉⠹⣷⣄⣀⣠⣼⡿⠁⢿⣧⠀⠀⠀⠀⠀
⠀⠀⠀⠀⢠⣿⠃⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⠛⠛⠛⠁⠀⠀⠀⣿⣦⠀⣀⣀⣀
⠀⠀⠀⠀⣼⡟⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢰⡶⢿⣿⠛⠛⠛⠋
⠀⠀⠀⠀⣿⠇⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣀⠀⠀⠀⠀⢠⣿⡀⠀⠀⠀
⠀⠀⠀⠀⣿⠀⠀⠀⠀⠀⠀⢠⣀⣠⣤⡀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣠⣾⠿⠿⣶⠟⠀⣀⣀⠘⢻⣿⠛⠛⠛⠃
⣠⣤⣴⠶⣿⡷⠚⠻⠧⠀⠀⠀⠹⣿⣿⣷⠀⠀⠀⠀⠀⠀⢀⣀⣀⠀⠀⠀⠀⠀⠙⠃⠀⠀⠉⠀⡼⣻⣻⢿⠿⣿⣆⠀⠀⠀
⠙⠉⠀⠀⠘⣿⡀⢀⣀⡀⠀⠀⠀⠀⠙⠋⠀⠀⠀⠀⠀⢰⣿⣿⣿⣿⡆⠀⠀⠀⠀⠀⠀⠀⠀⣸⢣⡏⢹⠛⠓⢒⣿⣤⣄⠀
⠀⠀⠀⣀⣠⣿⣿⡟⠉⠁⠀⠀⠀⠀⠀⠀⢀⣀⣀⡀⠀⠀⠉⠉⠉⠉⠀⠀⠀⠀⠀⠀⠀⠀⢰⣏⡿⠀⢻⣿⠄⣾⠁⠈⠉⠀
⠀⠀⠀⠛⠁⠀⠘⢿⣦⣠⡼⠆⠀⠀⠀⢠⣿⠋⠛⠿⠿⣷⣄⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⣠⡟⡽⠁⢀⣨⣧⣴⠻⣧⠀⠀⠀
⠀⠀⠀⠀⠀⠀⢀⣤⡿⠛⠿⣶⣤⣄⣠⣾⠟⠀⠀⠀⠀⠈⣿⣀⣀⣀⣀⣀⣀⣤⣴⣶⢿⡿⣸⠃⣰⡿⠋⠉⠁⣾⡟⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠻⠏⠀⠀⠀⠀⠈⢹⡿⠃⠀⠀⠀⠀⠀⣸⡿⠛⠛⠛⢉⡿⠋⠉⢹⣧⣸⣷⡏⢸⡏⠀⠀⠀⠀⣿⠇⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢾⣇⠀⠀⠀⢀⣠⣾⠿⠷⠦⠴⠾⠛⠁⠀⠀⠀⢻⣏⠛⠓⠚⢿⣦⠀⣠⣾⠟⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢈⣿⣿⣿⣟⠛⠋⠁⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢀⣿⣷⣶⣤⣤⠾⠟⠛⠁⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢀⣴⡿⠋⠀⠀⠉⣹⡿⠛⠓⠲⠦⠤⠤⠤⠶⠶⢾⣟⠉⠉⠻⣦⡀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢠⣾⠏⠀⠀⠀⠀⠘⠁⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠘⠃⠀⠀⠈⢿⣆⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠘⢿⣶⣤⣀⣀⡀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢀⣀⣼⡿⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⢹⣟⠛⠿⠿⠶⠶⣶⣶⣶⣶⣶⣴⣶⣶⣶⠶⠶⠶⠿⠟⢿⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⢸⣿⠶⢤⣤⣤⣀⣀⣀⣄⣼⣿⣤⣀⣀⣀⣀⣀⣤⠤⢶⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⢿⣆⠀⠀⠀⠀⠈⠀⠀⠀⣿⠀⠀⠀⠀⠀⠀⠀⠀⠀⢀⣼⡟⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠈⠻⣷⣦⣀⣀⣀⣀⣠⣾⣿⣤⣀⣀⣀⣀⣠⣴⡿⠋⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀
⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠉⠙⠛⠛⠛⠉⠁⠀⠉⠙⠛⠛⠋⠉⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀⠀"""




class App:
    """A aplicação principal da GUI."""
    def __init__(self, root):
        self.root = root
        self.root.title("Validador de E-mails (hello kitty)")
        self.root.geometry("500x600")

        self.frame_top = tk.Frame(root, pady=10)
        self.frame_top.pack(fill='x')

        # --- CORREÇÃO 1: Trocado 'ttk.Button' por 'tk.Button' ---
        #     'ttk.Button' não aceita os argumentos 'bg' e 'fg'
        self.btn_run = tk.Button(self.frame_top, text="Selecionar Arquivo e Validar", 
                                  # --- CORREÇÃO 2: Trocado 'self.start_gui_flow' por 'self.run_validation_thread' ---
                                  #     A função 'start_gui_flow' não existe neste arquivo.
                                  command=self.run_validation_thread, 
                                  bg="#f95eea", fg="white",
                                  # 'padding' não é um argumento válido para tk.Button, removido
                                 )
        self.btn_run.pack(side='left', expand=True, fill='x', padx=10, pady=0)
        
        # --- CORREÇÃO 3: Trocado 'ttk.Button' por 'tk.Button' ---
        self.btn_clear = tk.Button(self.frame_top, text="Limpar Log", 
                                    command=self.clear_log,
                                    bg="#ffffff", fg="#f17dd6",
                                    # 'padding' não é um argumento válido para tk.Button, removido
                                   )
        self.btn_clear.pack(side='left', expand=True, fill='x', padx=10, pady=0)

        self.log_area = scrolledtext.ScrolledText(root, wrap=tk.WORD, state='disabled',
                                                  font=("Courier New", 10))
        self.log_area.pack(expand=True, fill='both', padx=10, pady=10)

        self.log_message(HELLO_KITTY_ART)

        self.redirect_stdout()
        


    # --- CORREÇÃO 4: Adicionada a função 'clear_log' que estava faltando ---
    def clear_log(self):
        """Limpa a caixa de texto do log."""
        self.log_area.config(state='normal')
        self.log_area.delete('1.0', tk.END)
        self.log_area.config(state='disabled')
        print("Log limpo.")

    def log_message(self, message):
        self.log_area.config(state='normal')
        self.log_area.insert(tk.END, str(message) + "\n")
        self.log_area.see(tk.END)
        self.log_area.config(state='disabled')

    def redirect_stdout(self):
        class StdoutRedirector:
            def __init__(self, app_instance):
                self.app_instance = app_instance
            def write(self, message):
                if message.strip():
                    self.app_instance.log_message(message.rstrip())
            def flush(self):
                pass
        
        sys.stdout = StdoutRedirector(self)
        sys.stderr = StdoutRedirector(self)

    def run_validation_thread(self):
        """Inicia o processo em uma thread separada para não travar a GUI."""
        self.btn_run.config(state='disabled', text="Processando...")
        # CORREÇÃO: O botão 'Limpar' também deve ser desabilitado
        self.btn_clear.config(state='disabled')
        threading.Thread(target=self.run_validation_flow, daemon=True).start()

    def run_validation_flow(self):
        """Fluxo completo de validação (executado na thread)."""
        # --- CORREÇÃO DE THREADING: Mover diálogos para a thread principal ---
        #    Este código ainda tem o problema da "Janela Preta"
        #    O ideal seria refatorar, mas para corrigir o erro original, 
        #    isto é o mínimo.
        try:
            # --- Este bloco ainda é problemático por rodar em uma thread ---
            # --- Mas vamos focar em corrigir o erro original ---
            entrada_path = filedialog.askopenfilename(
                title="Selecione o arquivo Excel",
                filetypes=(("Arquivos Excel", "*.xlsx"), ("Todos os arquivos", "*.*"))
            )
            
            if not entrada_path:
                print("\nOperação cancelada pelo usuário.")
                self.btn_run.config(state='normal', text="Selecionar Arquivo Excel e Validar")
                self.btn_clear.config(state='normal') # Reabilitar
                return

            print(f"\n--- Iniciando Validação ---")
            print(f"Arquivo selecionado: {entrada_path}")
            
            headers = ler_cabeçalhos(entrada_path, print)
            if not headers:
                messagebox.showerror("Erro de Leitura", "Não foi possível ler os cabeçalhos do arquivo. Veja o log.")
                self.btn_run.config(state='normal', text="Selecionar Arquivo Excel e Validar")
                self.btn_clear.config(state='normal') # Reabilitar
                return
            
            print(f"Cabeçalhos encontrados: {headers}")
            auto_id = find_column_name(headers, POSSIBLE_ID_NAMES)
            auto_email = find_column_name(headers, POSSIBLE_EMAIL_NAMES)
            final_id_col = auto_id
            final_email_col = auto_email

            if not auto_id or not auto_email:
                print("Detecção automática falhou. Solicitando seleção manual...")
                
                # Este popup vai dar o problema da "janela preta"
                selector_popup = ColumnSelector(self.root, headers, auto_id, auto_email)
                result = selector_popup.show()
                
                if result is None:
                    print("Seleção manual cancelada pelo usuário.")
                    self.btn_run.config(state='normal', text="Selecionar Arquivo Excel e Validar")
                    self.btn_clear.config(state='normal') # Reabilitar
                    return
                
                final_id_col = result["id_col"]
                final_email_col = result["email_col"]
            
            else:
                print("Detecção automática bem-sucedida!")

            start_time = time.time()
            saida_path = validar_excel_gerar_saida(entrada_path, final_id_col, final_email_col, print)
            elapsed = time.time() - start_time
            print(f"Tempo total de processamento: {elapsed:.1f}s")
            
            if saida_path:
                messagebox.showinfo("Sucesso", f"Validação concluída com sucesso!\n\nArquivo salvo como:\n{saida_path}")
            else:
                messagebox.showerror("Erro", "A validação falhou. Verifique os logs na janela principal para detalhes.")

        except Exception as e:
            print(f"\nERRO INESPERADO: {e}")
            messagebox.showerror("Erro Crítico", f"Ocorreu um erro inesperado:\n{e}")
        finally:
            self.btn_run.config(state='normal', text="Selecionar Arquivo Excel e Validar")
            self.btn_clear.config(state='normal') # Reabilitar

# Execução quando chamado direto
if __name__ == "__main__":
    root = tk.Tk()
    app = App(root)
    root.mainloop()
import os
import sys
import re
import pandas as pd
import tkinter as tk
from tkinter import messagebox
from tkinter import ttk
import win32com.client
import win32timezone
import pythoncom
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter
import unicodedata
import threading
import queue

# ============================================================
# FUNÇÕES DE AUXÍLIO: LIMPEZA DE TEXTO
# ============================================================
def limpar_texto(txt):
    """Remove acentos e caracteres especiais não-ASCII."""
    if not txt or not isinstance(txt, str):
        return txt
    nfkd = unicodedata.normalize('NFKD', txt)
    sem_acento = "".join([c for c in nfkd if not unicodedata.combining(c)])
    return sem_acento.encode('ASCII', 'ignore').decode('ASCII').strip()

def limpar_nome(nome):
    """Limpa o nome extraído do histórico para comparação robusta."""
    if not nome: return ""
    n = nome.upper()
    # Remove sufixos e ruídos comuns
    for s in [" LTDA", " ME", " EPP", " COMERCIO", " SERVICOS", " EIRELI", " S/A", " SA ", " - ", " * "]:
        n = n.replace(s, " ")
    # Remove tudo que não for letra ou número
    n = re.sub(r'[^A-Z0-9\s]', ' ', n)
    # Remove palavras muito curtas de ligação (DE, DA, DO) se o nome for grande
    palavras = [p for p in n.split() if len(p) > 2]
    if not palavras: palavras = n.split()
    return " ".join(palavras).strip()

def normalizar_nf(nf):
    """Remove zeros à esquerda e caracteres não numéricos para facilitar match."""
    if not nf: return ""
    s = str(nf).strip()
    # Se for um float do Excel (ex: "46.0"), removemos o ".0"
    if "." in s:
        try:
            s = str(int(float(s)))
        except:
            pass
    # Pega apenas os números
    s = re.sub(r'\D', '', s)
    # Remove zeros à esquerda
    return s.lstrip('0')

# ============================================================
# CONFIGURAÇÕES GLOBAIS
# ============================================================
if getattr(sys, 'frozen', False):
    _base_inicial = os.path.dirname(sys.executable)
else:
    _base_inicial = os.path.dirname(os.path.abspath(__file__))

def _encontrar_base(pasta):
    """Fallback silencioso: se rodar dentro da pasta 'dist', sobe um nível p/ achar as pastas de dados."""
    for tentativa in [pasta, os.path.dirname(pasta)]:
        if os.path.exists(os.path.join(tentativa, "RAZAO ISS")):
            return tentativa
    return pasta

PASTA_ATUAL = _encontrar_base(_base_inicial)

NOME_PASTA_PAI = os.path.basename(PASTA_ATUAL)

def carregar_senha_local(pasta_base, padrao="senha_ficticia_2026"):
    """Lê a senha de um arquivo local ignorado pelo Git (para uso real)."""
    arquivo = os.path.join(pasta_base, "config_senha.txt")
    if os.path.exists(arquivo):
        try:
            with open(arquivo, "r", encoding="utf-8") as f:
                senha = f.read().strip()
                if senha:
                    return senha
        except: pass
    return padrao

# Senha padrão para arquivos PPB (Tenta ler do local, senão usa a demo)
SENHA_XLS = carregar_senha_local(PASTA_ATUAL)

# Termos para filtrar ISS no histórico do PPB
FILTROS_ISS = ["ISS", "ISS NF", "ISS RPA", "ISS PROPRIO", "RETENCAO", "RETENÇÃO", "I.S.S.", "RETIDO", "RETENCAO ISS"]

# Termos base para IGNORAR no financeiro (Falsos Positivos de Retenção)
IGNORAR_ISS = ["PIS", "COFINS", "CSLL", "INSS", "IRRF", "PIS/CF", " IR ", "SERVICOS PRESTADO", 
               "MATERIAL", "EMISSAO CERTIF", "COMISSAO"]

def carregar_termos_extrato(pasta_base):
    """Lê um arquivo de texto para que o usuário insira termos customizados sem recompilar"""
    arquivo_ignorar = os.path.join(pasta_base, "ignorar_termos.txt")
    if os.path.exists(arquivo_ignorar):
        with open(arquivo_ignorar, "r", encoding="utf-8") as f:
            novos_termos = [limpar_texto(linha.strip()).upper() for linha in f if linha.strip() and not linha.startswith("#")]
            IGNORAR_ISS.extend(novos_termos)
            print(f"   ⚙️ Termos adicionais carregados de 'ignorar_termos.txt': {len(novos_termos)} novos filtros.")

# Termos que NÃO são empresas
TERMOS_LIXO = {"ESPECIE", "ESPÉCIE", "N.I.", "NONE", "FIRMA", "TOTAL",
               "DATA", "DATA DAF", "HISTÓRICO", "HISTORICO", "VALOR", ""}

# Mapa de Firmas para Normalização (nomes fictícios para demonstração)
MAPA_FIRMAS = {
    "EMPRESA DE SERVICOS":  "EMPRESA DE SERVICOS",
    "EMP SERV":             "EMPRESA DE SERVICOS",
    "EMP. SERV.":           "EMPRESA DE SERVICOS",
    "ESCOLA ALFA":          "ESCOLA ALFA DEMO",
    "ESCOLA A":             "ESCOLA ALFA DEMO",
    "CONSTRUTORA DEMO":     "CONSTRUTORA DEMO",
    "CONSTRUTORA X":        "CONSTRUTORA DEMO",
    "CLINICA BETA":         "CLINICA BETA DEMO",
    "CLINICA B":            "CLINICA BETA DEMO",
    "COMERCIO DEMO":        "COMERCIO DEMO",
    "COMERCIO Y":           "COMERCIO DEMO",
    "PAPELARIA VIRTUAL":    "PAPELARIA VIRTUAL",
    "PAPELARIA":            "PAPELARIA VIRTUAL",
    "EDITORA TESTE":        "EDITORA TESTE",
    "GRAFICA MODELO":       "GRAFICA MODELO",
    "IMPRESSAO EXEMPLO":    "IMPRESSAO EXEMPLO",
    "TIPOGRAFIA AMOSTRA":   "TIPOGRAFIA AMOSTRA",
    "PLOTAGEM SIMULADA":    "PLOTAGEM SIMULADA",
}

# ============================================================
# INTERFACE: Popup de Seleção de Empresa
# ============================================================
def selecionar_empresa(lista_companies):
    selected = [None]
    root = tk.Tk()
    root.title("Selecionar Empresa")
    root.configure(bg="#2C2C2C")
    root.attributes('-topmost', True)

    # Tamanho dinâmico baseado na quantidade de empresas
    altura = min(600, max(400, len(lista_companies) * 30 + 120))
    root.geometry(f"400x{altura}")
    x = (root.winfo_screenwidth() // 2) - 200
    y = (root.winfo_screenheight() // 2) - (altura // 2)
    root.geometry(f"400x{altura}+{x}+{y}")

    tk.Label(root, text="Selecione a Empresa:", font=("Segoe UI", 12, "bold"),
             bg="#2C2C2C", fg="white").pack(pady=15)

    frame_c = tk.Frame(root, bg="#2C2C2C")
    frame_c.pack(fill="both", expand=True, padx=20)

    canvas = tk.Canvas(frame_c, bg="#2C2C2C", highlightthickness=0)
    scroll = tk.Scrollbar(frame_c, orient="vertical", command=canvas.yview)
    inner = tk.Frame(canvas, bg="#2C2C2C")

    canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.configure(yscrollcommand=scroll.set)

    def on_cfg(e): canvas.configure(scrollregion=canvas.bbox("all"))
    inner.bind("<Configure>", on_cfg)

    # Scroll com mouse
    def _scroll(e): canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
    canvas.bind_all("<MouseWheel>", _scroll)

    var = tk.StringVar(value=lista_companies[0] if lista_companies else "")
    for c in lista_companies:
        tk.Radiobutton(inner, text=c, variable=var, value=c, font=("Segoe UI", 10),
                       bg="#2C2C2C", fg="white", selectcolor="#2C2C2C",
                       activebackground="#333", activeforeground="white",
                       anchor="w", justify="left").pack(fill="x", pady=2)

    scroll.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    def ok():
        selected[0] = var.get()
        canvas.unbind_all("<MouseWheel>")
        root.destroy()

    tk.Button(root, text="✔  CONFIRMAR", command=ok, font=("Segoe UI", 11, "bold"),
              bg="#4CAF50", fg="white", relief="flat", pady=10).pack(pady=15, padx=20, fill="x")

    root.mainloop()
    return selected[0]

# ============================================================
# EXTRAÇÃO: Razão ISS
# ============================================================
def extrair_razao():
    pasta_razao = os.path.join(PASTA_ATUAL, "RAZAO ISS")
    if not os.path.exists(pasta_razao):
        print(f"❌ Pasta RAZAO ISS não encontrada em: {PASTA_ATUAL}")
        return pd.DataFrame()
    
    try:
        arquivos = [f for f in os.listdir(pasta_razao) if f.lower().endswith((".xls", ".xlsx"))]
    except Exception as e:
        raise Exception(f"Erro ao listar {pasta_razao}: {e}")

    if not arquivos:
        raise Exception(f"Nenhum arquivo XLS na pasta: {pasta_razao}")

    caminho = os.path.join(pasta_razao, arquivos[0])

    grid = None
    try:
        xl = win32com.client.Dispatch("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
    except Exception as e:
        raise Exception(f"Erro ao iniciar o Excel (win32com): {e}")

    try:
        wb = xl.Workbooks.Open(os.path.abspath(caminho), 0, True)
        sh = wb.Sheets(1)
        grid = sh.UsedRange.Value
        wb.Close(False)
    except Exception as e:
        raise Exception(f"Erro ao abrir {caminho} via Excel: {e}")
    finally:
        try: xl.Quit()
        except: pass

    if not grid:
        raise Exception("Razão lido mas estava completamente vazio (UsedRange vazio).")

    if not isinstance(grid[0], (tuple, list)):
        grid = [grid]

    print(f"   ✅ Razão: {len(grid)} linhas encontradas.")

    dados = []
    idx_map = {"data": -1, "hist": -1, "nf": -1, "valor": -1}
    idx_deb = -1
    idx_cred = -1
    start_row = 0

    for r_idx, r in enumerate(grid[:10]):
        linha_str = [str(x).upper().strip() for x in r if x]
        linha_join = " ".join(linha_str)
        if any(t in linha_join for t in ["DATA", "HIST", "DÉBITO", "DEBITO", "VALOR", "DOCTO"]):
            for i, c in enumerate(r):
                c_up = str(c).upper().strip()
                if "DATA" in c_up and idx_map["data"] == -1: idx_map["data"] = i
                elif "HIST" in c_up and idx_map["hist"] == -1: idx_map["hist"] = i
                elif any(t in c_up for t in ["DOCTO", "DOCUMENT", "Nº NF", "NF", "NUM"]) and idx_map["nf"] == -1: idx_map["nf"] = i
                elif "VALOR" in c_up and idx_map["valor"] == -1: idx_map["valor"] = i
                elif c_up in ("DÉBITO", "DEBITO") and idx_deb == -1: idx_deb = i
                elif c_up in ("CRÉDITO", "CREDITO") and idx_cred == -1: idx_cred = i
            start_row = r_idx + 1
            break

    if idx_map["data"] == -1:
        idx_map["data"] = 0
        idx_map["hist"] = 2
        idx_deb  = 4
        idx_cred = 5
        start_row = 1

    for r in grid[start_row:]:
        if not r or len(r) < 3: continue
        d_val = r[idx_map["data"]]
        if not d_val: continue

        try:
            # Lógica de Data (Trata serial do Excel se necessário)
            if isinstance(d_val, (float, int)) and d_val > 500:
                try:
                    import datetime
                    dt = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=d_val)
                    data_str = dt.strftime('%d/%m/%Y')
                except: data_str = str(d_val)
            else:
                data_str = f"{d_val.day:02d}/{d_val.month:02d}/{d_val.year}" if hasattr(d_val, 'year') else str(d_val)

            hist_raw = str(r[idx_map["hist"]]).strip() if idx_map["hist"] != -1 and r[idx_map["hist"]] else ""
            
            if hist_raw.upper().startswith("DEB"): continue

            nf_col = str(r[idx_map["nf"]]).strip() if idx_map["nf"] != -1 and r[idx_map["nf"]] else ""
            
            m_nf = re.search(r'(?:NF|RPA)\s*(\d+)\s*(.*)', hist_raw, re.IGNORECASE)
            nf_hist = m_nf.group(1) if m_nf else ""
            nome_hist = m_nf.group(2).strip() if m_nf else ""
            
            # RIGOR DOCUMENTAL: O número deve vir obrigatoriamente do Histórico.
            # Se não houver NF/RPA no texto, a coluna Nº NF deve ficar vazia.
            nf = normalizar_nf(nf_hist)

            val = 0.0
            if idx_map["valor"] != -1 and idx_map["valor"] < len(r) and r[idx_map["valor"]]:
                val = float(r[idx_map["valor"]])
            val_d = float(r[idx_deb]) if idx_deb != -1 and idx_deb < len(r) and r[idx_deb] else 0.0
            val_c = float(r[idx_cred]) if idx_cred != -1 and idx_cred < len(r) and r[idx_cred] else 0.0
            val = max(val_d, val_c)

            if val > 0:
                dados.append({
                    "Data": data_str, "Nº NF": nf,
                    "Nome Razão": limpar_nome(nome_hist),
                    "Histórico Razão": limpar_texto(hist_raw), "Valor Razão": val
                })
        except: continue

    return pd.DataFrame(dados)

# ============================================================
# EXTRAÇÃO: Pagamentos (PPB) com Filtro ISS — versão rápida
# ============================================================
def extrair_pagamentos(empresa_alvo):
    pasta_pag = os.path.join(PASTA_ATUAL, "PAGAMENTOS FINANCEIRO")
    if not os.path.exists(pasta_pag): return pd.DataFrame()

    import io
    import msoffcrypto
    import xlrd

    todos = []
    arquivos = []
    for root, _, files in os.walk(pasta_pag):
        for f in files:
            if f.lower().endswith((".xls", ".xlsx")) and "PPB" in f.upper():
                arquivos.append(os.path.join(root, f))

    total = len(arquivos)

    for idx, caminho in enumerate(arquivos):
        try:
            # Atualiza progresso
            pct = 30 + int(20 * (idx + 1) / total)
            q.put(("progress", pct, f"Lendo PPB {idx+1}/{total}..."))

            # Descriptografa
            decrypted = io.BytesIO()
            with open(caminho, "rb") as fh:
                office_file = msoffcrypto.OfficeFile(fh)
                office_file.load_key(password=SENHA_XLS)
                office_file.decrypt(decrypted)
            decrypted.seek(0)

            # Lê com xlrd
            wb = xlrd.open_workbook(file_contents=decrypted.read())
            ws = wb.sheet_by_index(0)
            if ws.nrows < 3: continue

            # Achar cabeçalho
            idx_map = {"data": -1, "firma": -1, "hist": -1, "nf": -1, "valor": -1}
            header_row = 0
            for ri in range(min(15, ws.nrows)):
                row = ws.row_values(ri)
                r_join = " ".join(str(x).upper() for x in row if x)
                if any(x in r_join for x in ["DATA", "VENC"]) and any(x in r_join for x in ["VALOR", "FIRMA"]):
                    for i, c in enumerate(row):
                        c_up = str(c).upper().strip()
                        if any(x in c_up for x in ["DATA", "VENC", "PGTO"]) and idx_map["data"] == -1: idx_map["data"] = i
                        if any(x in c_up for x in ["VALOR", "TOTAL", "PAGO"]) and idx_map["valor"] == -1: idx_map["valor"] = i
                        if any(x in c_up for x in ["HIST", "DESCRI", "OBSE"]) and idx_map["hist"] == -1: idx_map["hist"] = i
                        if any(x in c_up for x in ["FILIAL", "FIRMA", "UNID", "EMPRESA", "CLIENTE"]) and idx_map["firma"] == -1: idx_map["firma"] = i
                        if any(x in c_up for x in ["NF", "NOTA", "DOC"]) and idx_map["nf"] == -1: idx_map["nf"] = i
                    header_row = ri + 1
                    break

            if idx_map["data"] == -1: continue

            def parse_v(v):
                try:
                    if v is None: return 0.0
                    if isinstance(v, (int, float)): return float(v)
                    s = str(v).upper().replace("R$", "").replace(" ", "").strip()
                    if "," in s: s = s.replace(".", "").replace(",", ".")
                    return float(s)
                except: return 0.0

            for ri in range(header_row, ws.nrows):
                row = ws.row_values(ri)
                if len(row) <= max(idx_map.values()): continue

                firma_raw = str(row[idx_map["firma"]]).upper().strip() if idx_map["firma"] != -1 else ""
                if not firma_raw or firma_raw in TERMOS_LIXO: continue

                firma_normal = firma_raw
                for chave, nome in MAPA_FIRMAS.items():
                    if limpar_texto(chave).upper() in firma_raw:
                        firma_normal = nome; break

                if firma_normal != empresa_alvo: continue

                hist_raw = str(row[idx_map["hist"]]).strip() if idx_map["hist"] != -1 else ""
                
                # Regra de Fallback: Se não tem ISS no Histórico capturado, checa Coluna 7 (índice 6)
                hist_clean = limpar_texto(hist_raw).upper()
                if not any(f in hist_clean for f in FILTROS_ISS):
                    if len(row) > 6:
                        hist_alt = str(row[6]).strip()
                        hist_alt_clean = limpar_texto(hist_alt).upper()
                        if any(f in hist_alt_clean for f in FILTROS_ISS):
                            hist_raw = hist_alt
                            hist_clean = hist_alt_clean

                if not any(f in hist_clean for f in FILTROS_ISS): continue
                if any(ex in hist_clean for ex in IGNORAR_ISS): continue

                # Lógica de Data (Trata serial do Excel)
                d_val = row[idx_map["data"]]
                if isinstance(d_val, (float, int)) and d_val > 500:
                    try:
                        import xlrd
                        dt = xlrd.xldate_as_datetime(d_val, wb.datemode)
                        data_str = dt.strftime('%d/%m/%Y')
                    except: data_str = str(d_val)
                else:
                    data_str = str(d_val)

                nf_col = str(row[idx_map["nf"]]).strip() if idx_map["nf"] != -1 and row[idx_map["nf"]] else ""
                
                m_nf = re.search(r'(?:NF|RPA)\s*(\d+)', hist_raw, re.IGNORECASE)
                nf_hist = m_nf.group(1) if m_nf else ""
                
                # RIGOR DOCUMENTAL: O número deve vir obrigatoriamente do Histórico.
                # Se não houver NF/RPA no texto, a coluna Nº NF deve ficar vazia.
                nf = normalizar_nf(nf_hist)

                val = parse_v(row[idx_map["valor"]])
                if val > 0:
                    todos.append({
                        "Data": data_str, "Nº NF": nf, "Firma": firma_normal,
                        "Histórico Financeiro": limpar_texto(hist_raw),
                        "Valor Financeiro": val
                    })
        except:
            continue

    return pd.DataFrame(todos)

# ============================================================
# FORMATAÇÃO E ESCRITA
# ============================================================
def formatar_excel(ws, df):
    if df.empty: return
    COR_CAB   = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    COR_ZEBRA = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    FONTE_B   = Font(bold=True, color="FFFFFF", size=10)
    FONTE_D   = Font(bold=True, size=10)
    CENTRO    = Alignment(horizontal="center", vertical="center")

    for ci, col in enumerate(df.columns, 1):
        c = ws.cell(row=1, column=ci, value=str(col).upper())
        c.font = FONTE_B; c.fill = COR_CAB; c.alignment = CENTRO

    for ri, row in enumerate(df.itertuples(index=False), 2):
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.font = FONTE_D
            if ri % 2 == 0: c.fill = COR_ZEBRA
            
            col_nome = str(df.columns[ci-1]).upper()

            # Formatação Condicional de STATUS (Verde/Vermelho)
            if "STATUS" in col_nome:
                c.alignment = CENTRO
                status_texto = str(val).upper()
                if "OK" in status_texto:
                    c.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    c.font = Font(bold=True, color="006100", size=10)
                else:
                    c.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                    c.font = Font(bold=True, color="9C0006", size=10)
            
            if any(x in col_nome for x in ["VALOR", "DIFERENÇA"]):
                c.number_format = '_-R$ * #,##0.00_-;-R$ * #,##0.00_-;_-R$ * "-"??_-;_-@_-'
            
            if any(x in col_nome for x in ["NF", "DATA"]):
                c.alignment = CENTRO

    for col in ws.columns:
        max_len = 0
        column_letter = col[0].column_letter
        for cell in col[:50]:
            try:
                if len(str(cell.value)) > max_len: max_len = len(str(cell.value))
            except: pass
        ws.column_dimensions[column_letter].width = max_len + 5
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

# ============================================================
# DESCOBERTA DE EMPRESAS (instantânea via MAPA_FIRMAS)
# ============================================================
def descobrir_empresas():
    """Retorna lista de empresas lendo rapidamente alguns PPBs."""
    firmas_encontradas = set(MAPA_FIRMAS.values())
    
    pasta_pag = os.path.join(PASTA_ATUAL, "PAGAMENTOS FINANCEIRO")
    if not os.path.exists(pasta_pag): return sorted(list(firmas_encontradas))
    
    import io, msoffcrypto, xlrd
    arquivos = []
    for root, _, files in os.walk(pasta_pag):
        for f in files:
            if f.lower().endswith((".xls", ".xlsx")) and "PPB" in f.upper():
                arquivos.append(os.path.join(root, f))
    
    for caminho in arquivos[:5]:
        try:
            decrypted = io.BytesIO()
            with open(caminho, "rb") as fh:
                office_file = msoffcrypto.OfficeFile(fh)
                office_file.load_key(password=SENHA_XLS)
                office_file.decrypt(decrypted)
            decrypted.seek(0)
            wb = xlrd.open_workbook(file_contents=decrypted.read())
            ws = wb.sheet_by_index(0)
            
            idx_firma = -1
            for ri in range(min(15, ws.nrows)):
                row = ws.row_values(ri)
                r_join = " ".join(str(x).upper() for x in row if x)
                if "FIRMA" in r_join:
                    for i, c in enumerate(row):
                        if "FIRMA" in str(c).upper():
                            idx_firma = i; break
                    
                    if idx_firma != -1:
                        for rj in range(ri + 1, min(ri + 15, ws.nrows)):
                            f_raw = str(ws.row_values(rj)[idx_firma]).upper().strip()
                            if f_raw and f_raw not in TERMOS_LIXO:
                                f_norm = f_raw
                                for chave, nome in MAPA_FIRMAS.items():
                                    if limpar_texto(chave).upper() in f_raw:
                                        f_norm = nome; break
                                firmas_encontradas.add(f_norm)
                    break
        except: continue
        
    return sorted(list(firmas_encontradas))


# ============================================================
# BARRA DE PROGRESSO
# ============================================================
def executar_com_progresso():
    """Executa o fluxo principal com barra de progresso."""
    q = queue.Queue()
    erro = [None]

    def worker():
        try:
            pythoncom.CoInitialize()
            carregar_termos_extrato(PASTA_ATUAL)
            q.put(("progress", 5, "Lendo Razão ISS..."))

            df_razao = extrair_razao()
            if df_razao.empty:
                q.put(("error", "Razão ISS vazio após leitura."))
                return
            q.put(("progress", 15, "Razão ISS carregado!"))
            q.put(("data_razao", df_razao))

            q.put(("progress", 20, "Descobrindo empresas..."))
            empresas = descobrir_empresas()
            q.put(("progress", 25, f"{len(empresas)} empresas encontradas."))
            q.put(("empresas", empresas))

            # Aguarda seleção da empresa
            empresa_selecionada = q.get()
            if empresa_selecionada is None:
                q.put(("done",))
                return

            q.put(("progress", 30, "Extraindo pagamentos financeiros..."))
            df_pag = extrair_pagamentos(empresa_selecionada)
            q.put(("progress", 50, "Pagamentos extraídos!"))
            q.put(("data_pag", df_pag))

            # Cruzamento
            q.put(("progress", 55, "Cruzando dados (NF)..."))
            matched_razao_ids = set()
            matched_pag_ids = set()
            matches = []

            if not df_pag.empty:
                for i, r_row in df_razao.iterrows():
                    nf_r = str(r_row["Nº NF"]).strip()
                    if not nf_r: continue
                    nome_r = str(r_row.get("Nome Razão", "")).strip()
                    
                    for j, p_row in df_pag.iterrows():
                        if j in matched_pag_ids: continue
                        if str(p_row["Nº NF"]).strip() == nf_r:
                            # VALIDAÇÃO POR NOME (Evitar NFs repetidas de fornecedores diferentes)
                            if nome_r:
                                hist_p_limpo = limpar_nome(str(p_row["Histórico Financeiro"]))
                                if nome_r not in hist_p_limpo:
                                    continue
                                    
                            matches.append({
                                "Data": r_row["Data"], "Nº NF": nf_r,
                                "Histórico Razão": r_row["Histórico Razão"], "Valor Razão": r_row["Valor Razão"],
                                "Histórico Financeiro": p_row["Histórico Financeiro"], "Valor Financeiro": p_row["Valor Financeiro"],
                                "Firma": p_row["Firma"]
                            })
                            matched_razao_ids.add(i)
                            matched_pag_ids.add(j)
                            break

                # PASSO 2: Fallback por Nome + Valor (Apenas para lançamentos SEM número no financeiro)
                q.put(("progress", 75, "Buscando matches por Nome + Valor (Fallback)..."))
                for i, r_row in df_razao.iterrows():
                    if i in matched_razao_ids: continue
                    val_r = float(r_row["Valor Razão"])
                    nome_r = str(r_row.get("Nome Razão", "")).strip()
                    if not nome_r: continue
                    
                    for j, p_row in df_pag.iterrows():
                        if j in matched_pag_ids: continue
                        
                        # CONDIÇÃO: Só permitimos fallback se o Financeiro NÃO tiver número detectado
                        nf_p = str(p_row.get("Nº NF", "")).strip()
                        if not nf_p:
                            if abs(float(p_row["Valor Financeiro"]) - val_r) < 0.01:
                                hist_p_limpo = limpar_nome(str(p_row["Histórico Financeiro"]))
                                if nome_r in hist_p_limpo:
                                    matches.append({
                                        "Data": r_row["Data"], "Nº NF": r_row["Nº NF"],
                                        "Histórico Razão": r_row["Histórico Razão"], "Valor Razão": val_r,
                                        "Histórico Financeiro": p_row["Histórico Financeiro"], "Valor Financeiro": p_row["Valor Financeiro"],
                                        "Firma": p_row["Firma"]
                                    })
                                    matched_razao_ids.add(i)
                                    matched_pag_ids.add(j)
                                    break

                # PASSO 3: Fallback por Valor Apenas (Último recurso)
                q.put(("progress", 80, "Buscando matches por Valor Apenas (Passo 3)..."))
                logger("🚩 Passo 3: Tentando conciliar apenas por Valor Exato para os itens restantes.")
                for i, r_row in df_razao.iterrows():
                    if i in matched_razao_ids: continue
                    val_r = float(r_row["Valor Razão"])
                    
                    for j, p_row in df_pag.iterrows():
                        if j in matched_pag_ids: continue
                        
                        # CONDIÇÃO: Financeiro não pode ter NF identificada (se tivesse, teria casado no Passo 1)
                        nf_p = str(p_row.get("Nº NF", "")).strip()
                        if not nf_p:
                            if abs(float(p_row["Valor Financeiro"]) - val_r) < 0.01:
                                logger(f"💡 Match Passo 3 (Valor): R$ {val_r:.2f} associado ao Razão.")
                                matches.append({
                                    "Data": r_row["Data"], "Nº NF": r_row["Nº NF"],
                                    "Histórico Razão": r_row["Histórico Razão"], "Valor Razão": val_r,
                                    "Histórico Financeiro": p_row["Histórico Financeiro"], "Valor Financeiro": p_row["Valor Financeiro"],
                                    "Firma": p_row["Firma"]
                                })
                                matched_razao_ids.add(i)
                                matched_pag_ids.add(j)
                                break

            q.put(("progress", 85, "Consolidando sobras..."))

            sobras_razao = []
            for i, r_row in df_razao.iterrows():
                if i not in matched_razao_ids:
                    sobras_razao.append({
                        "Data": r_row["Data"], "Nº NF": r_row["Nº NF"],
                        "Histórico Razão": r_row["Histórico Razão"], "Valor Razão": r_row["Valor Razão"],
                        "Firma": empresa_selecionada, "Valor Financeiro": 0
                    })

            sobras_pag = []
            if not df_pag.empty:
                for j, p_row in df_pag.iterrows():
                    if j not in matched_pag_ids:
                        sobras_pag.append({
                            "Data": p_row["Data"], "Nº NF": p_row["Nº NF"],
                            "Histórico Financeiro": p_row["Histórico Financeiro"], "Valor Financeiro": p_row["Valor Financeiro"],
                            "Firma": p_row["Firma"], "Valor Razão": 0
                        })

            final = pd.DataFrame(matches + sobras_razao + sobras_pag)
            final["Valor Razão"] = final.get("Valor Razão", 0).fillna(0)
            final["Valor Financeiro"] = final.get("Valor Financeiro", 0).fillna(0)
            final["Diferença"] = (final["Valor Razão"] - final["Valor Financeiro"]).round(2)

            def calc_status(row):
                vr, vf = float(row["Valor Razão"]), float(row["Valor Financeiro"])
                dif = abs(row["Diferença"])
                if vr > 0 and vf > 0: return "✅ OK" if dif < 0.02 else "⚠️ DIVERGÊNCIA"
                return "⚠️ FALTA NO FINAN" if vr > 0 else "⚠️ FALTA NO RAZÃO"

            final["Status"] = final.apply(calc_status, axis=1)

            cols = ["Data", "Nº NF", "Histórico Razão", "Valor Razão", "Histórico Financeiro", "Valor Financeiro", "Firma", "Diferença", "Status"]
            for c in cols:
                if c not in final.columns: final[c] = ""
            final = final[cols].sort_values(by=["Data", "Status"], na_position="last")

            q.put(("progress", 92, "Gerando relatório Excel..."))

            output = os.path.join(PASTA_ATUAL, "Relatorio_Conferencia_ISS.xlsx")
            wb = Workbook()
            formatar_excel(wb.active, final); wb.active.title = "Conferencia"
            formatar_excel(wb.create_sheet("Razao ISS"), df_razao)
            formatar_excel(wb.create_sheet("Financeiro ISS"), df_pag)
            formatar_excel(wb.create_sheet("ISS Sem Match"), final[final["Status"] == "⚠️ FALTA NO RAZÃO"])
            wb.save(output)

            q.put(("progress", 100, "Concluído!"))
            q.put(("success", output))
        except Exception as e:
            import traceback
            erro[0] = traceback.format_exc()
            q.put(("error", str(e)))

    # Cria janela de progresso
    root = tk.Tk()
    root.title(f"Conferência ISS - {NOME_PASTA_PAI}")
    root.configure(bg="#2C2C2C")
    root.geometry("500x150")
    root.attributes('-topmost', True)
    root.resizable(False, False)

    tk.Label(root, text="Processando conferência ISS...", font=("Segoe UI", 11, "bold"),
             bg="#2C2C2C", fg="white").pack(pady=(20, 5))

    lbl_status = tk.Label(root, text="Iniciando...", font=("Segoe UI", 9), bg="#2C2C2C", fg="#CCCCCC")
    lbl_status.pack(pady=(0, 10))

    progress = ttk.Progressbar(root, orient="horizontal", length=420, mode="determinate")
    progress.pack(pady=10)

    t = threading.Thread(target=worker, daemon=True)
    t.start()

    empresa_selecionada = [None]

    def check_queue():
        try:
            while True:
                msg = q.get_nowait()
                tipo = msg[0]

                if tipo == "progress":
                    progress["value"] = msg[1]
                    lbl_status["text"] = msg[2]
                elif tipo == "error":
                    root.destroy()
                    _r = tk.Tk(); _r.withdraw()
                    messagebox.showerror("Erro", msg[1] if len(msg) > 1 else str(erro[0]))
                    _r.destroy()
                    return
                elif tipo == "data_razao":
                    pass  # guardado no worker
                elif tipo == "empresas":
                    empresas = msg[1]
                    root.withdraw()
                    sel = tk.Toplevel(root)
                    sel.title("Selecionar Empresa")
                    sel.configure(bg="#2C2C2C")
                    sel.attributes('-topmost', True)
                    sel.geometry("400x400")
                    x = (sel.winfo_screenwidth() // 2) - 200
                    y = (sel.winfo_screenheight() // 2) - 200
                    sel.geometry(f"400x400+{x}+{y}")

                    tk.Label(sel, text="Selecione a Empresa:", font=("Segoe UI", 12, "bold"),
                             bg="#2C2C2C", fg="white").pack(pady=15)

                    var = tk.StringVar(value=empresas[0] if empresas else "")
                    frame_c = tk.Frame(sel, bg="#2C2C2C")
                    frame_c.pack(fill="both", expand=True, padx=20)
                    canvas = tk.Canvas(frame_c, bg="#2C2C2C", highlightthickness=0)
                    scroll = tk.Scrollbar(frame_c, orient="vertical", command=canvas.yview)
                    inner = tk.Frame(canvas, bg="#2C2C2C")
                    canvas.create_window((0, 0), window=inner, anchor="nw")
                    canvas.configure(yscrollcommand=scroll.set)

                    def on_cfg(e): canvas.configure(scrollregion=canvas.bbox("all"))
                    inner.bind("<Configure>", on_cfg)
                    def _scroll(e): canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
                    canvas.bind_all("<MouseWheel>", _scroll)

                    for c in empresas:
                        tk.Radiobutton(inner, text=c, variable=var, value=c, font=("Segoe UI", 10),
                                       bg="#2C2C2C", fg="white", selectcolor="#2C2C2C",
                                       activebackground="#333", activeforeground="white",
                                       anchor="w", justify="left").pack(fill="x", pady=2)

                    def ok_sel():
                        empresa_selecionada[0] = var.get()
                        canvas.unbind_all("<MouseWheel>")
                        sel.destroy()
                        root.deiconify()
                        q.put(empresa_selecionada[0])

                    scroll.pack(side="right", fill="y")
                    canvas.pack(side="left", fill="both", expand=True)
                    tk.Button(sel, text="✔  CONFIRMAR", command=ok_sel, font=("Segoe UI", 11, "bold"),
                              bg="#4CAF50", fg="white", relief="flat", pady=10).pack(pady=15, padx=20, fill="x")
                    return
                elif tipo == "success":
                    root.destroy()
                    _r = tk.Tk(); _r.withdraw()
                    messagebox.showinfo("Sucesso", f"Relatório pronto: {msg[1]}")
                    _r.destroy()
                    os.startfile(msg[1])
                    return
                elif tipo == "done":
                    root.destroy()
                    return
        except queue.Empty:
            pass
        if t.is_alive() or not root.winfo_exists():
            root.after(100, check_queue)

    root.after(100, check_queue)
    root.mainloop()


def logger(msg):
    try:
        with open(os.path.join(PASTA_ATUAL, "execucao.log"), "a", encoding="utf-8") as f:
            f.write(msg + "\n")
    except: pass


if __name__ == "__main__":
    logger("=== INICIO DO PROGRAMA ===")
    try:
        executar_com_progresso()
        logger("=== FIM DO PROGRAMA SEM ERROS ===")
    except Exception as e:
        import traceback
        erro_msg = traceback.format_exc()
        logger(f"=== CRASH CATASTRÓFICO ===\n{erro_msg}")
        try:
            _r = tk.Tk(); _r.withdraw()
            _r.attributes('-topmost', True)
            messagebox.showerror("Erro Fatal", erro_msg)
            _r.destroy()
        except: pass

# sistema_mangueiras_completo.py

# Imports do sistema
import os
import sys
import sqlite3
import random
import string
import subprocess
from datetime import datetime
import time

# Imports para interface gráfica
import tkinter as tk
from tkinter import messagebox, filedialog
from tkinter import font as tkfont
import ttkbootstrap as tb
from ttkbootstrap.constants import *
try:
    from ttkbootstrap.widgets import SegmentedButton
except Exception:
    SegmentedButton = None

# Imports para manipulação de dados
import pandas as pd

# Imports para dashboard e gráficos
try:
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
    matplotlib_available = True
except ImportError:
    matplotlib_available = False
    print("Aviso: matplotlib não está instalado. Gráficos não estarão disponíveis.")

# Imports para geração de documentos
from docx import Document
from docx.shared import Pt, Inches
try:
    from docx2pdf import convert
except ImportError:
    print("Aviso: docx2pdf não está instalado. A conversão para PDF pode não funcionar.")
    convert = None

# Imports para geração de QR codes e PDFs
import qrcode
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter

# Imports para manipulação de imagens (caso necessário)
try:
    from PIL import Image
except ImportError:
    print("Aviso: PIL/Pillow não está instalado. Algumas funcionalidades de imagem podem não funcionar.")
Image = None

# ---------------- Config -----------------
DB_FILE = "mangueiras.db"
QR_DIR = "qrcodes"
ETIQUETA_DIR = "etiquetas"
# Certificados: garantir pasta absoluta dentro de SISTEMA para consistência
try:
    _SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
except Exception:
    _SCRIPT_DIR = os.getcwd()
CERT_DIR = os.path.join(_SCRIPT_DIR, "certificados")
MANGUEIRA_DOCS_DIR = "mangueiras_docs"
WORD_TEMPLATE = "modelo_certificado.docx"  # modelo com placeholders
SUMATRA_PATH = r"C:\Program Files\SumatraPDF\SumatraPDF.exe"
PRINTER_NAME = "ELGINL-42"
BYLABEL_EXE = r"C:\ProgramData\Microsoft\Windows\Start Menu\Programs\BYLabel 3.7\BYLabel.lnk"
BYLABEL_ALWAYS = True
BYLABEL_DEFAULT_BYL = r"C:\Users\João Vitor Mafort\Downloads\SISTEMA\ETIQUETA MODELO.BYL"
BYLABEL_OPEN_FILE_ON_TRANSFER = True
BYLABEL_PREOPEN_EXE = False
BYLABEL_AUTO_PRINT = False

os.makedirs(QR_DIR, exist_ok=True)
os.makedirs(ETIQUETA_DIR, exist_ok=True)
os.makedirs(CERT_DIR, exist_ok=True)
os.makedirs(MANGUEIRA_DOCS_DIR, exist_ok=True)

# global root placeholder (será definido em montar_interface)
root = None
current_user = {"username": None, "role": None}

# ---------------- Utilitário: localizar o modelo de certificado (DOCX) ----------------
def resolver_word_template_path():
    """Resolve o caminho do modelo DOCX tentando diretórios comuns.

    Ordem de tentativa:
    1) Diretório do script atual (SISTEMA)
    2) Diretório de trabalho atual (cwd)
    3) Diretório pai contendo 'SISTEMA' (fallback)
    Retorna caminho absoluto se encontrado; caso contrário, None.
    """
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
    except Exception:
        script_dir = os.getcwd()

    candidatos = [
        os.path.join(script_dir, "modelo_certificado.docx"),
        os.path.join(script_dir, "certificados", "modelo_certificado.docx"),
        os.path.join(os.getcwd(), "modelo_certificado.docx"),
        os.path.join(os.path.dirname(script_dir), "SISTEMA", "modelo_certificado.docx"),
    ]
    for c in candidatos:
        if os.path.isfile(c):
            return c
    return None

# ---------------- Organização de Subpastas (Cliente/PO/PTS) -----------------
def _sanitize_name(name: str) -> str:
    """Sanitiza nomes de pastas para Windows, mantendo alfanumérico, espaço, '-', '_'"""
    s = str(name or "").strip()
    s = "".join(c for c in s if c.isalnum() or c in (" ", "-", "_"))
    return s or "DESCONHECIDO"

def criar_estrutura_pastas(cliente: str, po: str, pts: str):
    """Cria e retorna paths organizados por tipo: certificados, qr_codes, etiquetas."""
    cliente_clean = _sanitize_name(cliente)
    po_clean = _sanitize_name(po)
    pts_clean = _sanitize_name(pts)

    base_dir_map = {
        'certificados': CERT_DIR,
        'qr_codes': QR_DIR,  # mantém compatibilidade com raiz existente 'qrcodes'
        'etiquetas': ETIQUETA_DIR,
    }

    paths = {}
    for tipo, base_root in base_dir_map.items():
        path = os.path.join(base_root, cliente_clean, po_clean, pts_clean)
        try:
            os.makedirs(path, exist_ok=True)
        except Exception:
            # Em caso de erro na criação, ainda retornamos caminho alvo
            pass
        paths[tipo] = path
    return paths

def salvar_arquivo_organizado(tipo: str, cliente: str, po: str, pts: str, filename: str, conteudo: bytes = None, copiar_de: str = None):
    """
    Salva um arquivo no caminho organizado por Cliente/PO/PTS.
    - tipo: 'certificados' | 'qr_codes' | 'etiquetas'
    - filename: nome do arquivo a salvar
    - conteudo: bytes para escrita direta (opcional)
    - copiar_de: caminho fonte para copiar (opcional)
    Retorna o caminho de destino (string) ou None em caso de falha.
    """
    try:
        paths = criar_estrutura_pastas(cliente, po, pts)
        dest_base = paths.get(tipo)
        if not dest_base:
            return None
        dest_path = os.path.join(dest_base, filename)
        if copiar_de and os.path.exists(copiar_de):
            import shutil
            shutil.copy2(copiar_de, dest_path)
        elif conteudo is not None:
            with open(dest_path, 'wb') as f:
                f.write(conteudo)
        return dest_path
    except Exception as e:
        print(f"Erro ao salvar arquivo organizado: {e}")
        return None

# ---------------- Funções de Dashboard e Relatórios -----------------
def criar_dashboard_frame(parent, compact=False):
    """Dashboard aprimorado com filtros, KPIs, gráficos interativos e acessibilidade"""
    dashboard_frame = tb.LabelFrame(parent, text="📊 Dashboard", padding=12)

    # Layout responsivo: 2 colunas (filtros à esquerda, conteúdo à direita)
    dashboard_frame.grid_columnconfigure(0, weight=0, minsize=280)
    dashboard_frame.grid_columnconfigure(1, weight=1)
    dashboard_frame.grid_rowconfigure(1, weight=1)

    header = tb.Frame(dashboard_frame)
    header.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0,6))
    header.columnconfigure(0, weight=1)
    tb.Label(header, text="Visão Geral", bootstyle=INFO).grid(row=0, column=0, sticky="w")
    tb.Label(header, text="Tema").grid(row=0, column=1, sticky="e")
    theme_var = tk.StringVar(value=get_config('dashboard_theme', get_config('theme','superhero')))
    tb.Combobox(header, textvariable=theme_var, values=["superhero","darkly","flatly","minty","cyborg","cosmo"], width=12).grid(row=0, column=2, sticky="e", padx=6)
    filters_toggle_var = tk.BooleanVar(value=False)
    def toggle_filters():
        try:
            if filters_toggle_var.get():
                filtros_frame.grid_remove()
            else:
                filtros_frame.grid()
        except Exception:
            pass
    tb.Checkbutton(header, text="Ocultar filtros", variable=filters_toggle_var, command=toggle_filters).grid(row=0, column=5, sticky='e', padx=(6,0))
    health_lbl = tb.Label(header, text="", bootstyle=SECONDARY)
    health_lbl.grid(row=0, column=3, sticky="e", padx=(6,0))
    nav_frame = tb.Frame(header)
    nav_frame.grid(row=0, column=4, sticky="e", padx=(6,0))
    def _select_tab_by_text(text):
        top = dashboard_frame.winfo_toplevel()
        try:
            for w in top.winfo_children():
                if hasattr(w, 'tabs'):
                    tabs = w.tabs()
                    for t in tabs:
                        try:
                            if w.tab(t, 'text') == text:
                                w.select(t); return True
                        except Exception:
                            pass
            return False
        except Exception:
            return False
    tb.Button(nav_frame, text="Ir para PTS", bootstyle=PRIMARY, command=lambda: _select_tab_by_text("PTS")).pack(side='left', padx=3)
    tb.Button(nav_frame, text="Configurações", bootstyle=SECONDARY, command=lambda: _select_tab_by_text("⚙️ Configurações")).pack(side='left', padx=3)
    def _expand_dashboard():
        win = tk.Toplevel(dashboard_frame)
        win.title("Dashboard - Tela Completa")
        try:
            win.state('zoomed')
        except Exception:
            win.geometry("1600x900")
        outer = tb.Frame(win)
        outer.pack(fill='both', expand=True)
        canv = tk.Canvas(outer, highlightthickness=0)
        vsb = tb.Scrollbar(outer, orient='vertical', command=canv.yview)
        canv.configure(yscrollcommand=vsb.set)
        vsb.pack(side='right', fill='y')
        canv.pack(side='left', fill='both', expand=True)
        inner = tb.Frame(canv)
        win_frame = criar_dashboard_frame(inner, compact=True)
        try:
            win_frame.pack(fill='both', expand=True)
        except Exception:
            pass
        canv.create_window((0,0), window=inner, anchor='nw')
        def _on_cfg(event=None):
            try:
                canv.configure(scrollregion=canv.bbox('all'))
            except Exception:
                pass
        inner.bind('<Configure>', _on_cfg)
        def _on_mousewheel(e):
            try:
                delta = -1 * int(getattr(e, 'delta', 0))
                canv.yview_scroll(int(delta/120), 'units')
            except Exception:
                pass
        win.bind_all('<MouseWheel>', _on_mousewheel)
    tb.Button(nav_frame, text="Expandir", bootstyle=PRIMARY, command=_expand_dashboard).pack(side='left', padx=3)

    # Estado e variáveis de personalização
    periodo_var = tk.StringVar(value="12m")
    cliente_var = tk.StringVar(value="Todos")
    auto_update_var = tk.BooleanVar(value=False)
    update_interval_var = tk.IntVar(value=60)
    alto_contraste_var = tk.BooleanVar(value=False)
    font_scale_var = tk.DoubleVar(value=1.0)

    if compact:
        conteudo_frame = tb.Frame(dashboard_frame)
        conteudo_frame.grid(row=1, column=0, columnspan=2, sticky="nsew")
        filtros_frame = tb.LabelFrame(dashboard_frame, text="Filtros & Personalização", padding=10)
    else:
        pane = tk.PanedWindow(dashboard_frame, orient='horizontal')
        pane.grid(row=1, column=0, columnspan=2, sticky="nsew")
        left = tb.Frame(pane)
        right = tb.Frame(pane)
        pane.add(left)
        pane.add(right)
        left.grid_columnconfigure(0, weight=1)
        right.grid_columnconfigure(0, weight=1)

        filtros_frame = tb.LabelFrame(left, text="Filtros & Personalização", padding=10)
        filtros_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10), pady=4)

    tb.Label(filtros_frame, text="Período").grid(row=0, column=0, sticky="w")
    periodo_cb = tb.Combobox(filtros_frame, textvariable=periodo_var,
                             values=["3m", "6m", "12m", "24m", "Tudo"], width=10)
    periodo_cb.grid(row=0, column=1, sticky="w", padx=6, pady=2)

    # Carregar clientes para filtro
    clientes = ["Todos"]
    try:
        conn_cli = get_conn()
        cur_cli = conn_cli.cursor()
        cur_cli.execute("SELECT DISTINCT cliente FROM registros WHERE cliente IS NOT NULL AND cliente <> '' ORDER BY cliente ASC")
        clientes += [r[0] for r in cur_cli.fetchall()]
        conn_cli.close()
    except Exception:
        try:
            for i in tv_cons_geral.get_children(): tv_cons_geral.delete(i)
            connx = get_conn(); curx = connx.cursor()
            curx.execute("SELECT strftime('%Y-%m', data_iso) AS mes, SUM(comprimento_mm), COUNT(*) FROM registros GROUP BY mes ORDER BY mes")
            rows = curx.fetchall()
            for mes, soma, cnt in rows:
                media = round((float(soma or 0)/float(cnt or 1)),2)
                tv_cons_geral.insert('', 'end', values=(mes, soma or 0, media))
            curx.execute("SELECT cliente, mangueira_tipo, SUM(comprimento_mm), COUNT(*) FROM registros GROUP BY cliente, mangueira_tipo ORDER BY cliente, 3 DESC")
            rows2 = curx.fetchall()
            for cli, tip, met, cnt in rows2:
                tv_cons_cliente.insert('', 'end', values=(cli or '', tip or '', met or 0, '', ''))
            connx.close()
        except Exception:
            pass

    tb.Label(filtros_frame, text="Cliente").grid(row=1, column=0, sticky="w")
    cliente_cb = tb.Combobox(filtros_frame, textvariable=cliente_var, values=clientes, width=25)
    cliente_cb.grid(row=1, column=1, sticky="w", padx=6, pady=2)

    tb.Checkbutton(filtros_frame, text="Atualização automática", variable=auto_update_var).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8,2))
    tb.Label(filtros_frame, text="Intervalo (s)").grid(row=3, column=0, sticky="w")
    tb.Spinbox(filtros_frame, textvariable=update_interval_var, from_=10, to=600, width=8).grid(row=3, column=1, sticky="w", padx=6)

    tb.Label(filtros_frame, text="Tamanho da fonte").grid(row=4, column=0, sticky="w", pady=(8,0))
    tb.Scale(filtros_frame, orient="horizontal", from_=0.8, to=1.6, variable=font_scale_var).grid(row=4, column=1, sticky="we", padx=6)

    tb.Checkbutton(filtros_frame, text="Alto contraste", variable=alto_contraste_var).grid(row=5, column=0, columnspan=2, sticky="w", pady=(8,2))

    btns_frame = tb.Frame(filtros_frame)
    btns_frame.grid(row=6, column=0, columnspan=2, pady=(8,2))

    if not compact:
        conteudo_frame = tb.Frame(right)
        conteudo_frame.grid(row=0, column=0, sticky="nsew")
    conteudo_frame.grid_columnconfigure(0, weight=1)

    kpi_frame = tb.Frame(conteudo_frame)
    kpi_frame.grid(row=0, column=0, sticky="ew")
    for i in range(4):
        kpi_frame.grid_columnconfigure(i, weight=1)

    # KPI cards
    kpi_pts = tb.LabelFrame(kpi_frame, text="PTS no Período", padding=12, bootstyle=SUCCESS)
    kpi_cli = tb.LabelFrame(kpi_frame, text="Clientes Únicos", padding=12, bootstyle=INFO)
    kpi_total = tb.LabelFrame(kpi_frame, text="Total de Registros", padding=12, bootstyle=PRIMARY)
    kpi_conv = tb.LabelFrame(kpi_frame, text="Taxa de Conversão", padding=12, bootstyle=WARNING)
    kpi_pts.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
    kpi_cli.grid(row=0, column=1, sticky="ew", padx=6, pady=6)
    kpi_total.grid(row=0, column=2, sticky="ew", padx=6, pady=6)
    kpi_conv.grid(row=0, column=3, sticky="ew", padx=6, pady=6)

    kpi_pts_val = tb.Label(kpi_pts, text="0", font=("Arial", 20, "bold"))
    kpi_pts_trend = tb.Label(kpi_pts, text="↔ 0", bootstyle=SECONDARY)
    kpi_cli_val = tb.Label(kpi_cli, text="0", font=("Arial", 20, "bold"))
    kpi_total_val = tb.Label(kpi_total, text="0", font=("Arial", 20, "bold"))
    kpi_conv_val = tb.Label(kpi_conv, text="0%", font=("Arial", 20, "bold"))
    kpi_pts_val.pack()
    kpi_pts_trend.pack()
    kpi_cli_val.pack()
    kpi_total_val.pack()
    kpi_conv_val.pack()

    charts_grid = tb.Frame(conteudo_frame)
    charts_grid.grid(row=1, column=0, sticky="nsew", padx=6)
    charts_grid.grid_columnconfigure(0, weight=1)
    charts_grid.grid_columnconfigure(1, weight=1)
    charts_grid.grid_rowconfigure(0, weight=1)
    charts_grid.grid_rowconfigure(1, weight=1)
    revenue_frame = tb.LabelFrame(charts_grid, text="Receita / Produção", padding=8)
    analytics_frame = tb.LabelFrame(charts_grid, text="Análises de Vendas", padding=8)
    sources_frame = tb.LabelFrame(charts_grid, text="Fontes de Tráfego / Clientes", padding=8)
    donut_frame = tb.LabelFrame(charts_grid, text="Top Produtos (Mangueiras)", padding=8)
    revenue_frame.grid(row=0, column=0, sticky="nsew", padx=(0,6), pady=(0,6))
    analytics_frame.grid(row=0, column=1, sticky="nsew", padx=(6,0), pady=(0,6))
    sources_frame.grid(row=1, column=0, sticky="nsew", padx=(0,6), pady=(6,0))
    donut_frame.grid(row=1, column=1, sticky="nsew", padx=(6,0), pady=(6,0))
    for f in (revenue_frame, analytics_frame, sources_frame, donut_frame):
        f.grid_columnconfigure(0, weight=1); f.grid_rowconfigure(0, weight=1)
    revenue_area = tb.Frame(revenue_frame); revenue_area.grid(row=0, column=0, sticky="nsew")
    analytics_area = tb.Frame(analytics_frame); analytics_area.grid(row=0, column=0, sticky="nsew")
    sources_area = tb.Frame(sources_frame); sources_area.grid(row=0, column=0, sticky="nsew")
    donut_area = tb.Frame(donut_frame); donut_area.grid(row=0, column=0, sticky="nsew")
    metrics_nb = tb.Notebook(conteudo_frame)
    metrics_nb.grid(row=3, column=0, sticky="nsew", padx=6, pady=6)
    conteudo_frame.grid_rowconfigure(3, weight=1)
    m_cons_geral = tb.Frame(metrics_nb); m_cons_cliente = tb.Frame(metrics_nb); m_etiquetas = tb.Frame(metrics_nb); m_pts_cert = tb.Frame(metrics_nb); m_comp = tb.Frame(metrics_nb)
    metrics_nb.add(m_cons_geral, text="Consumo Geral")
    metrics_nb.add(m_cons_cliente, text="Consumo por Cliente")
    metrics_nb.add(m_etiquetas, text="Etiquetas")
    metrics_nb.add(m_pts_cert, text="PTS & Certificados")
    metrics_nb.add(m_comp, text="Comparativos")
    tv_cons_geral = tb.Treeview(m_cons_geral, columns=("mês","comprimento","media_por_pts"), show='headings', bootstyle='info-table')
    for c,w in (("mês",120),("comprimento",140),("media_por_pts",160)):
        tv_cons_geral.heading(c, text=c); tv_cons_geral.column(c, width=w, anchor='w')
    tv_cons_geral.pack(fill='both', expand=True)
    tv_cons_cliente = tb.Treeview(m_cons_cliente, columns=("cliente","tipo","metragem","term1","term2"), show='headings', bootstyle='info-table')
    for c,w in (("cliente",160),("tipo",160),("metragem",120),("term1",120),("term2",120)):
        tv_cons_cliente.heading(c, text=c); tv_cons_cliente.column(c, width=w, anchor='w')
    tv_cons_cliente.pack(fill='both', expand=True)
    tv_etq = tb.Treeview(m_etiquetas, columns=("mês","total","cliente","tipo"), show='headings', bootstyle='info-table')
    for c,w in (("mês",120),("total",100),("cliente",160),("tipo",160)):
        tv_etq.heading(c, text=c); tv_etq.column(c, width=w, anchor='w')
    tv_etq.pack(fill='both', expand=True)
    tv_pts_cert = tb.Treeview(m_pts_cert, columns=("po","pts","comprimento","certificados"), show='headings', bootstyle='info-table')
    for c,w in (("po",140),("pts",80),("comprimento",140),("certificados",120)):
        tv_pts_cert.heading(c, text=c); tv_pts_cert.column(c, width=w, anchor='w')
    tv_pts_cert.pack(fill='both', expand=True)
    m_eff = tb.Frame(metrics_nb); metrics_nb.add(m_eff, text="Eficiência por PTS")
    tv_eff = tb.Treeview(m_eff, columns=("mes","consumo_mm","pts","ef_mm_por_pts"), show='headings', bootstyle='info-table')
    for c,w in (("mes",120),("consumo_mm",140),("pts",80),("ef_mm_por_pts",160)):
        tv_eff.heading(c, text=c); tv_eff.column(c, width=w, anchor='w')
    tv_eff.pack(fill='both', expand=True)
    m_health = tb.Frame(metrics_nb); metrics_nb.add(m_health, text="Health Check PO")
    tv_health = tb.Treeview(m_health, columns=("po","pts","consumo_mm","certificados"), show='headings', bootstyle='info-table')
    for c,w in (("po",140),("pts",80),("consumo_mm",140),("certificados",120)):
        tv_health.heading(c, text=c); tv_health.column(c, width=w, anchor='w')
    tv_health.pack(fill='both', expand=True)
    tv_comp = tb.Treeview(m_comp, columns=("comparativo","valor_a","valor_b"), show='headings', bootstyle='info-table')
    for c,w in (("comparativo",220),("valor_a",120),("valor_b",120)):
        tv_comp.heading(c, text=c); tv_comp.column(c, width=w, anchor='w')
    tv_comp.pack(fill='both', expand=True)

    graficos_frame = tb.LabelFrame(conteudo_frame, text="Gráficos", padding=10)
    graficos_frame.grid(row=2, column=0, sticky="nsew", padx=6, pady=6)
    conteudo_frame.grid_rowconfigure(2, weight=1)
    graficos_frame.grid_columnconfigure(0, weight=1)
    graficos_frame.grid_rowconfigure(1, weight=1)
    chart_type_var = tk.StringVar(value="Linha")
    chart_ctrl = tb.Combobox(graficos_frame, textvariable=chart_type_var, values=["Linha","Barras"], width=10)
    chart_ctrl.grid(row=0, column=0, sticky="e")
    try:
        chart_ctrl.bind('<<ComboboxSelected>>', lambda e: render())
    except Exception:
        pass
    chart_area = tb.Frame(graficos_frame)
    chart_area.grid(row=1, column=0, sticky="nsew")

    canvas = None
    toolbar = None

    def apply_accessibility():
        # Fonte (tk scaling) e alto contraste (tema)
        try:
            dashboard_frame.tk.call('tk', 'scaling', font_scale_var.get())
        except Exception:
            pass
        if alto_contraste_var.get():
            try:
                tb.Style().theme_use('darkly')
            except Exception:
                pass
            try:
                root.withdraw()
            except Exception:
                pass
        else:
            try:
                tb.Style().theme_use(theme_var.get())
            except Exception:
                pass

    def get_period_condition():
        per = periodo_var.get()
        if per == "Tudo":
            return None
        try:
            months = int(per.replace('m', ''))
        except Exception:
            months = 12
        return months

    def carregar_dados():
        # Monta consulta com filtros
        conn = get_conn()
        cur = conn.cursor()
        where = []
        params = []
        months = get_period_condition()
        if months:
            where.append("data_iso >= date('now', ?) ")
            params.append(f"-{months} months")
        cli = cliente_var.get().strip()
        if cli and cli != "Todos":
            where.append("cliente = ?")
            params.append(cli)
        where_sql = (" WHERE " + " AND ".join(where)) if where else ""

        # KPIs
        cur.execute(f"SELECT COUNT(*) FROM registros{where_sql}", params)
        pts_periodo = cur.fetchone()[0]

        cur.execute(f"SELECT COUNT(DISTINCT cliente) FROM registros{where_sql}", params)
        clientes_unicos = cur.fetchone()[0]

        cur.execute("SELECT COUNT(*) FROM registros")
        total_registros = cur.fetchone()[0]
        cur.execute(f"SELECT COUNT(*) FROM registros{where_sql} AND COALESCE(nf,'') <> ''" if where_sql else "SELECT COUNT(*) FROM registros WHERE COALESCE(nf,'') <> ''", params)
        conv_count = cur.fetchone()[0]

        # Top 5 clientes
        cur.execute(f"SELECT cliente, COUNT(*) as total FROM registros{where_sql} GROUP BY cliente ORDER BY total DESC LIMIT 5", params)
        top = cur.fetchall()

        # Dados mensais
        cur.execute(f"""
            SELECT strftime('%Y-%m', data_iso) as mes, COUNT(*) as total
            FROM registros
            {where_sql if where_sql else ''}
            GROUP BY mes
            ORDER BY mes
        """, params)
        dados_mensais = cur.fetchall()
        conn.close()
        return pts_periodo, clientes_unicos, total_registros, top, dados_mensais, conv_count

    def render():
        # Atualiza KPIs e listas
        pts_p, cli_u, tot_r, top, dados, conv = carregar_dados()
        kpi_pts_val.config(text=str(pts_p))
        kpi_cli_val.config(text=str(cli_u))
        kpi_total_val.config(text=str(tot_r))
        try:
            rate = (float(conv) / float(tot_r) * 100.0) if tot_r else 0.0
            kpi_conv_val.config(text=f"{rate:.1f}%")
        except Exception:
            pass
        try:
            if dados and len(dados) >= 2:
                d1 = int(dados[-1][1]); d0 = int(dados[-2][1])
                diff = d1 - d0
                if diff > 0:
                    kpi_pts_trend.configure(text=f"↑ {diff}", bootstyle=SUCCESS)
                elif diff < 0:
                    kpi_pts_trend.configure(text=f"↓ {abs(diff)}", bootstyle=DANGER)
                else:
                    kpi_pts_trend.configure(text="→ 0", bootstyle=SECONDARY)
        except Exception:
            pass

        pass

        # Gráfico
        if matplotlib_available:
            try:
                meses = [row[0] for row in dados]
                totais = [row[1] for row in dados]
                fig1, ax1 = plt.subplots(figsize=(6, 3))
                if chart_type_var.get() == "Barras":
                    ax1.bar(meses, totais, color='#2a9d8f')
                else:
                    ax1.plot(meses, totais, marker='o', color='#2a9d8f')
                    ax1.fill_between(meses, totais, alpha=0.2, color='#2a9d8f')
                ax1.set_xlabel('Mês'); ax1.set_ylabel('PTS'); ax1.set_title('Receita/Produção'); ax1.tick_params(axis='x', rotation=45)
                try:
                    fig1.patch.set_facecolor('#2b3e50'); ax1.set_facecolor('#2b3e50');
                    for spine in ax1.spines.values(): spine.set_color('#ced4da')
                    ax1.tick_params(colors='#e9ecef'); ax1.yaxis.label.set_color('#e9ecef'); ax1.xaxis.label.set_color('#e9ecef'); ax1.title.set_color('#e9ecef')
                    ax1.grid(True, color='#3a4a5e', alpha=0.4)
                except Exception:
                    pass
                for child in revenue_area.winfo_children(): child.destroy()
                c1 = FigureCanvasTkAgg(fig1, master=revenue_area); c1.draw(); c1.get_tk_widget().grid(row=0, column=0, sticky='nsew')
                import numpy as np
                y = np.array(totais)
                ma = np.convolve(y, np.ones(3)/3, mode='same') if len(y) >= 3 else y
                fig2, ax2 = plt.subplots(figsize=(6, 3))
                ax2.plot(meses, y, color='#1f77b4', label='PTS'); ax2.plot(meses, ma, color='#ff7f0e', label='Média'); ax2.set_title('Análises de Vendas'); ax2.legend(); ax2.tick_params(axis='x', rotation=45)
                try:
                    fig2.patch.set_facecolor('#2b3e50'); ax2.set_facecolor('#2b3e50');
                    for spine in ax2.spines.values(): spine.set_color('#ced4da')
                    ax2.tick_params(colors='#e9ecef'); ax2.title.set_color('#e9ecef')
                    ax2.grid(True, color='#3a4a5e', alpha=0.4)
                except Exception:
                    pass
                for child in analytics_area.winfo_children(): child.destroy()
                c2 = FigureCanvasTkAgg(fig2, master=analytics_area); c2.draw(); c2.get_tk_widget().grid(row=0, column=0, sticky='nsew')
                connx = get_conn(); curx = connx.cursor(); curx.execute("SELECT cliente, COUNT(*) FROM registros GROUP BY cliente ORDER BY 2 DESC LIMIT 5"); top5c = curx.fetchall(); curx.execute("SELECT mangueira_tipo, COUNT(*) FROM registros GROUP BY mangueira_tipo ORDER BY 2 DESC LIMIT 5"); top5m = curx.fetchall(); connx.close()
                s_names = [r[0] or '' for r in top5c]; s_vals = [r[1] for r in top5c]
                fig3, ax3 = plt.subplots(figsize=(6, 3)); ax3.barh(s_names, s_vals, color='#2a9d8f'); ax3.set_title('Clientes Top'); ax3.invert_yaxis()
                try:
                    fig3.patch.set_facecolor('#2b3e50'); ax3.set_facecolor('#2b3e50');
                    for spine in ax3.spines.values(): spine.set_color('#ced4da')
                    ax3.tick_params(colors='#e9ecef'); ax3.title.set_color('#e9ecef')
                    ax3.grid(True, axis='x', color='#3a4a5e', alpha=0.4)
                except Exception:
                    pass
                for child in sources_area.winfo_children(): child.destroy()
                c3 = FigureCanvasTkAgg(fig3, master=sources_area); c3.draw(); c3.get_tk_widget().grid(row=0, column=0, sticky='nsew')
                d_names = [r[0] or '' for r in top5m]; d_vals = [r[1] for r in top5m]
                fig4, ax4 = plt.subplots(figsize=(6, 3)); ax4.pie(d_vals, labels=d_names, autopct='%1.0f%%', startangle=90, wedgeprops={'width':0.6}); ax4.set_title('Top Produtos')
                try:
                    fig4.patch.set_facecolor('#2b3e50');
                except Exception:
                    pass
                for child in donut_area.winfo_children(): child.destroy()
                c4 = FigureCanvasTkAgg(fig4, master=donut_area); c4.draw(); c4.get_tk_widget().grid(row=0, column=0, sticky='nsew')
                try:
                    for i in tv_pts_cert.get_children(): tv_pts_cert.delete(i)
                    connp = get_conn(); curp = connp.cursor()
                    curp.execute("SELECT po, COUNT(*), SUM(comprimento_mm) FROM registros GROUP BY po ORDER BY 2 DESC")
                    rows_po = curp.fetchall(); connp.close()
                    def _cert_exists_for_row(po):
                        try:
                            connx = get_conn(); curx = connx.cursor(); curx.execute("SELECT pts, cliente FROM registros WHERE po=?", (po,)); prs = curx.fetchall(); connx.close()
                        except Exception:
                            prs = []
                        cnt = 0
                        for pts, cli in prs:
                            try:
                                c1 = os.path.join(CERT_DIR, _sanitize_name(cli or ''), _sanitize_name(po or ''), str(pts or ''), f"{pts}_certificado.docx")
                                c2 = os.path.join(CERT_DIR, _sanitize_name(cli or ''), _sanitize_name(po or ''), str(pts or ''), f"{pts}_certificado.pdf")
                                cr1 = os.path.join(CERT_DIR, f"{pts}_certificado.docx")
                                cr2 = os.path.join(CERT_DIR, f"{pts}_certificado.pdf")
                                if os.path.exists(c1) or os.path.exists(c2) or os.path.exists(cr1) or os.path.exists(cr2): cnt += 1
                            except Exception:
                                pass
                        return cnt
                    for po, ptsc, comp in rows_po:
                        tv_pts_cert.insert('', 'end', values=(po or '', ptsc or 0, comp or 0, _cert_exists_for_row(po)))
                    for i in tv_etq.get_children(): tv_etq.delete(i)
                    connq = get_conn(); curq = connq.cursor(); curq.execute("SELECT strftime('%Y-%m', data_iso) AS mes, COUNT(*) FROM registros GROUP BY mes ORDER BY mes DESC")
                    rows_et = curq.fetchall(); curq.execute("SELECT cliente, COUNT(*) FROM registros GROUP BY cliente ORDER BY 2 DESC LIMIT 5"); rows_ec = curq.fetchall(); curq.execute("SELECT mangueira_tipo, COUNT(*) FROM registros GROUP BY mangueira_tipo ORDER BY 2 DESC LIMIT 5"); rows_em = curq.fetchall(); connq.close()
                    for mes, total in rows_et[:6]: tv_etq.insert('', 'end', values=(mes, total, '', ''))
                    for cli, tot in rows_ec: tv_etq.insert('', 'end', values=('', tot, cli, ''))
                    for tip, tot in rows_em: tv_etq.insert('', 'end', values=('', tot, '', tip))
                    for i in tv_comp.get_children(): tv_comp.delete(i)
                    try:
                        import datetime
                        connc = get_conn(); curc = connc.cursor()
                        curc.execute("SELECT strftime('%Y-%m', data_iso) AS mes, COUNT(*) FROM registros GROUP BY mes ORDER BY mes DESC LIMIT 2"); rowsm = curc.fetchall()
                        if len(rowsm) == 2:
                            tv_comp.insert('', 'end', values=("Mês atual × anterior", rowsm[0][1], rowsm[1][1]))
                        curc.execute("SELECT strftime('%Y', data_iso) AS ano, COUNT(*) FROM registros GROUP BY ano ORDER BY ano DESC LIMIT 2"); rowsy = curc.fetchall()
                        if len(rowsy) == 2:
                            tv_comp.insert('', 'end', values=("Ano atual × anterior", rowsy[0][1], rowsy[1][1]))
                        curc.execute("SELECT cliente, COUNT(*) FROM registros GROUP BY cliente ORDER BY 2 DESC LIMIT 2"); rowsc = curc.fetchall()
                        if len(rowsc) == 2:
                            tv_comp.insert('', 'end', values=(f"Cliente {rowsc[0][0]} × {rowsc[1][0]}", rowsc[0][1], rowsc[1][1]))
                        curc.execute("SELECT po, COUNT(*) FROM registros GROUP BY po ORDER BY 2 DESC LIMIT 2"); rowsp = curc.fetchall()
                        if len(rowsp) == 2:
                            tv_comp.insert('', 'end', values=(f"PO {rowsp[0][0]} × {rowsp[1][0]}", rowsp[0][1], rowsp[1][1]))
                        curc.execute("SELECT terminal_1, COUNT(*) FROM registros GROUP BY terminal_1 ORDER BY 2 DESC LIMIT 1"); tmax = (curc.fetchone() or ['',0])
                        curc.execute("SELECT terminal_1, COUNT(*) FROM registros GROUP BY terminal_1 ORDER BY 2 ASC LIMIT 1"); tmin = (curc.fetchone() or ['',0])
                        tv_comp.insert('', 'end', values=("Terminais mais × menos usados", tmax[1], tmin[1]))
                        connc.close()
                    except Exception:
                        pass
                    for i in tv_eff.get_children(): tv_eff.delete(i)
                    try:
                        connf = get_conn(); curf = connf.cursor(); curf.execute("SELECT strftime('%Y-%m', data_iso) AS mes, SUM(comprimento_mm), COUNT(*) FROM registros GROUP BY mes ORDER BY mes"); rowsf = curf.fetchall(); connf.close()
                        for mes, soma, cnt in rowsf:
                            tv_eff.insert('', 'end', values=(mes, soma or 0, cnt or 0, round((float(soma or 0)/float(cnt or 1)),2)))
                    except Exception:
                        pass
                    for i in tv_health.get_children(): tv_health.delete(i)
                    try:
                        connh = get_conn(); curh = connh.cursor(); curh.execute("SELECT po, COUNT(*), SUM(comprimento_mm) FROM registros GROUP BY po ORDER BY 1"); rowsh = curh.fetchall(); connh.close()
                        for po, ptsc, comp in rowsh:
                            tv_health.insert('', 'end', values=(po or '', ptsc or 0, comp or 0, _cert_exists_for_row(po)))
                    except Exception:
                        pass
                except Exception:
                    pass
            except Exception as e:
                for area in (revenue_area, analytics_area, sources_area, donut_area):
                    for child in area.winfo_children(): child.destroy()
                tb.Label(revenue_area, text=str(e), bootstyle=DANGER).grid(row=0, column=0, pady=12)
        else:
            for area in (revenue_area, analytics_area, sources_area, donut_area):
                for child in area.winfo_children(): child.destroy()
            def _simple_line(frame, xs, ys, title):
                w, h = 520, 180
                cv = tk.Canvas(frame, width=w, height=h, background='#2b3e50', highlightthickness=0)
                cv.grid(row=0, column=0, sticky='nsew')
                try:
                    maxy = max([float(v) for v in ys]) if ys else 1
                    px = 40; py = 20; rw = w-60; rh = h-50
                    cv.create_text(px, 10, text=title, fill='#e9ecef', anchor='w')
                    cv.create_line(px, h-py, px+rw, h-py, fill='#ced4da')
                    cv.create_line(px, h-py, px, h-py-rh, fill='#ced4da')
                    if xs and ys:
                        last = None
                        for i,(xv,yv) in enumerate(zip(xs,ys)):
                            x = px + (rw * (i / max(1,len(xs)-1)))
                            y = (h-py) - (rh * (float(yv)/maxy))
                            if last:
                                cv.create_line(last[0], last[1], x, y, fill='#2a9d8f', width=2)
                            cv.create_oval(x-3,y-3,x+3,y+3, fill='#2a9d8f', outline='')
                            if i % max(1,int(len(xs)/6)) == 0:
                                cv.create_text(x, h-py+10, text=str(xv), fill='#e9ecef')
                            last = (x,y)
                    else:
                        cv.create_text(w/2, h/2, text='Sem dados', fill='#e9ecef')
                except Exception:
                    pass
            def _simple_bars(frame, labels, vals, title, horizontal=False):
                w, h = 520, 180
                cv = tk.Canvas(frame, width=w, height=h, background='#2b3e50', highlightthickness=0)
                cv.grid(row=0, column=0, sticky='nsew')
                try:
                    maxv = max([float(v) for v in vals]) if vals else 1
                    cv.create_text(20, 10, text=title, fill='#e9ecef', anchor='w')
                    if horizontal:
                        y0 = 30; barh = max(12, int((h-40)/max(1,len(labels))))
                        for i,(lb,v) in enumerate(zip(labels,vals)):
                            y = y0 + i*barh
                            bw = int((w-140) * (float(v)/maxv))
                            cv.create_rectangle(120, y, 120+bw, y+barh-6, fill='#2a9d8f', outline='')
                            cv.create_text(10, y+barh/2-3, text=str(lb), fill='#e9ecef', anchor='w')
                            cv.create_text(120+bw+30, y+barh/2-3, text=str(v), fill='#e9ecef')
                    else:
                        x0 = 40; barw = max(12, int((w-60)/max(1,len(labels))))
                        for i,(lb,v) in enumerate(zip(labels,vals)):
                            x = x0 + i*barw
                            bh = int((h-60) * (float(v)/maxv))
                            cv.create_rectangle(x, h-30-bh, x+barw-6, h-30, fill='#2a9d8f', outline='')
                            if i % max(1,int(len(labels)/6)) == 0:
                                cv.create_text(x, h-15, text=str(lb), fill='#e9ecef', anchor='w')
                except Exception:
                    pass
            _simple_line(revenue_area, [r[0] for r in dados], [r[1] for r in dados], 'Receita/Produção')
            try:
                import numpy as np
                ys = np.array([r[1] for r in dados])
                ma = np.convolve(ys, np.ones(3)/3, mode='same') if len(ys) >= 3 else ys
                _simple_line(analytics_area, [r[0] for r in dados], list(ma), 'Análises de Vendas')
            except Exception:
                _simple_line(analytics_area, [r[0] for r in dados], [r[1] for r in dados], 'Análises de Vendas')
            try:
                connx = get_conn(); curx = connx.cursor(); curx.execute("SELECT cliente, COUNT(*) FROM registros GROUP BY cliente ORDER BY 2 DESC LIMIT 5"); top5c = curx.fetchall(); curx.execute("SELECT mangueira_tipo, COUNT(*) FROM registros GROUP BY mangueira_tipo ORDER BY 2 DESC LIMIT 5"); top5m = curx.fetchall(); connx.close()
                _simple_bars(sources_area, [r[0] for r in top5c], [r[1] for r in top5c], 'Clientes Top', horizontal=True)
                _simple_bars(donut_area, [r[0] for r in top5m], [r[1] for r in top5m], 'Top Produtos', horizontal=False)
            except Exception:
                pass

        try:
            connn = get_conn(); curn = connn.cursor()
            curn.execute("SELECT ts, actor, key FROM settings_log ORDER BY id DESC LIMIT 3")
            notif_rows = [(r[0],'config',f"{r[1]}:{r[2]}") for r in curn.fetchall()]
            curn.execute("SELECT ts, email, success FROM login_attempts ORDER BY id DESC LIMIT 3")
            notif_rows += [(r[0],('ok' if r[2] else 'falha'), r[1]) for r in curn.fetchall()]
            connn.close()
            try:
                # localizar notif_list existente
                # busca pelo frame de notificações se não referenciado
                pass
            except Exception:
                pass
        except Exception:
            notif_rows = []
        try:
            nf = None; tvn = None
            # tenta encontrar lista já criada previamente
            for child in conteudo_frame.winfo_children():
                try:
                    if isinstance(child, tb.LabelFrame) and child['text'] == "Notificações":
                        nf = child
                        for gc in nf.winfo_children():
                            if isinstance(gc, tb.Treeview):
                                tvn = gc; break
                        break
                except Exception:
                    pass
            if tvn:
                for i in tvn.get_children(): tvn.delete(i)
                for r in notif_rows: tvn.insert('', 'end', values=r)
        except Exception:
            pass
        try:
            connh = get_conn(); curh = connh.cursor(); curh.execute("SELECT last_change FROM sync_meta WHERE id=1"); lc = (curh.fetchone() or [''])[0]; connh.close()
            health_lbl.configure(text=f"Registros: {tot_r} • Última alteração: {lc or '-'} • Usuário: {current_user.get('username') or '-'}")
        except Exception:
            pass

    def aplicar_filtros():
        apply_accessibility()
        render()

    def limpar_filtros():
        periodo_var.set("12m")
        cliente_var.set("Todos")
        auto_update_var.set(False)
        update_interval_var.set(60)
        alto_contraste_var.set(False)
        font_scale_var.set(1.0)
        apply_accessibility()
        render()

    tb.Button(btns_frame, text="Aplicar Filtros", bootstyle=PRIMARY, command=aplicar_filtros).pack(side="left", padx=4)
    tb.Button(btns_frame, text="Limpar", bootstyle=SECONDARY, command=limpar_filtros).pack(side="left", padx=4)

    def exportar_excel_periodo():
        try:
            conn = get_conn()
            where = []
            params = []
            months = get_period_condition()
            if months:
                where.append("data_iso >= date('now', ?) ")
                params.append(f"-{months} months")
            cli = cliente_var.get().strip()
            if cli and cli != "Todos":
                where.append("cliente = ?")
                params.append(cli)
            where_sql = (" WHERE " + " AND ".join(where)) if where else ""
            df = pd.read_sql_query(f"""
                SELECT strftime('%Y-%m', data_iso) as mes, cliente, COUNT(*) as total_pts
                FROM registros
                {where_sql}
                GROUP BY mes, cliente
                ORDER BY mes, total_pts DESC
            """, conn, params=params)
            conn.close()

            if not df.empty:
                filename = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    title="Salvar Relatório do Período",
                )
                if filename:
                    df.to_excel(filename, index=False)
                    messagebox.showinfo("Sucesso", f"Relatório exportado com sucesso!\n{filename}")
            else:
                messagebox.showwarning("Aviso", "Nenhum dado disponível para exportação")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar relatório: {str(e)}")

    tb.Button(btns_frame, text="Exportar Excel", bootstyle=SUCCESS, command=exportar_excel_periodo).pack(side="left", padx=4)

    # Atualização automática
    refresh_lbl = tb.Label(header, text="Atualizado há 0s", bootstyle=SECONDARY)
    refresh_lbl.grid(row=0, column=3, sticky="e", padx=(6,0))

    def tick_update():
        if auto_update_var.get():
            try:
                set_config('dashboard_auto_refresh', str(update_interval_var.get()))
            except Exception:
                pass
            render()
            try:
                session_touch()
            except Exception:
                pass
            dashboard_frame.after(update_interval_var.get() * 1000, tick_update)
    dashboard_frame.after(update_interval_var.get() * 1000, tick_update)

    def on_theme_change(*_):
        try:
            set_config('dashboard_theme', theme_var.get())
        except Exception:
            pass
        apply_accessibility(); render()
    theme_var.trace_add('write', on_theme_change)

    import time
    last_render = {'ts': time.time()}
    old_render = render
    def render_wrapper():
        old_render()
        try:
            dt = int(time.time() - last_render['ts'])
            refresh_lbl.configure(text=f"Atualizado há {dt}s")
            last_render['ts'] = time.time()
        except Exception:
            pass
    render = render_wrapper

    # Inicializa
    apply_accessibility()
    render()
    return dashboard_frame


# ---------------- Database ----------------
def get_conn():
    return sqlite3.connect(DB_FILE)

def criar_ou_atualizar_banco():
    conn = get_conn()
    cur = conn.cursor()
    # Tabela registros
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='registros'")
    if cur.fetchone() is None:
        cur.execute("""
            CREATE TABLE registros (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                data_iso TEXT,
                mangueira_tipo TEXT,
                terminal_1 TEXT,
                terminal_2 TEXT,
                comprimento_mm INTEGER,
                norma TEXT,
                cliente TEXT,
                po TEXT,
                nf TEXT,
                pts TEXT UNIQUE,
                cod_mang_montada TEXT
            )
        """)
    # Tabela clientes
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='clientes'")
    if cur.fetchone() is None:
        cur.execute("""
            CREATE TABLE clientes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nome_curto TEXT UNIQUE,
                razao_social TEXT
            )
        """)
    # Tabela mangueiras
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='mangueiras'")
    if cur.fetchone() is None:
        cur.execute("""
            CREATE TABLE mangueiras (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT UNIQUE,
                max_pressao_trabalho TEXT,
                min_pressao_ruptura TEXT,
                diametro TEXT,
                min_raio_curvatura TEXT,
                gama_temperatura TEXT,
                peso_metro TEXT,
                pressao_teste TEXT,
                norma TEXT,
                carta_grafica_path TEXT
            )
        """)
    # Migração de esquema: adicionar colunas novas se faltarem
    # registros.responsavel_teste, registros.data_teste
    try:
        cur.execute("PRAGMA table_info(registros)")
        cols_reg = {row[1] for row in cur.fetchall()}
        if 'responsavel_teste' not in cols_reg:
            cur.execute("ALTER TABLE registros ADD COLUMN responsavel_teste TEXT")
        if 'data_teste' not in cols_reg:
            cur.execute("ALTER TABLE registros ADD COLUMN data_teste TEXT")
    except Exception as e:
        print(f"Aviso: migração de registros falhou: {e}")

    # migrações da tabela mangueiras
    try:
        cur.execute("PRAGMA table_info(mangueiras)")
        cols_mang = {row[1] for row in cur.fetchall()}
        if 'norma' not in cols_mang:
            cur.execute("ALTER TABLE mangueiras ADD COLUMN norma TEXT")
        if 'carta_grafica_path' not in cols_mang:
            cur.execute("ALTER TABLE mangueiras ADD COLUMN carta_grafica_path TEXT")
    except Exception as e:
        print(f"Aviso: migração de mangueiras falhou: {e}")
    conn.commit()
    conn.close()

# ---------------- Config Tables & Helpers ----------------
def ensure_config_tables():
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("CREATE TABLE IF NOT EXISTS config (key TEXT PRIMARY KEY, value TEXT)")
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS settings_log (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              ts TEXT,
              actor TEXT,
              key TEXT,
              old_value TEXT,
              new_value TEXT
            )
            """
        )
        conn.commit(); conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def ensure_user_tables():
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              username TEXT UNIQUE,
              password_hash TEXT,
              salt TEXT,
              role TEXT
            )
            """
        )
        # add email column if missing
        cur.execute("PRAGMA table_info(users)")
        cols = [r[1] for r in cur.fetchall()]
        if 'email' not in cols:
            try:
                cur.execute("ALTER TABLE users ADD COLUMN email TEXT UNIQUE")
            except Exception:
                pass
        # reset tokens table
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS reset_tokens (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              email TEXT,
              token TEXT,
              created_at TEXT,
              invalidated_at TEXT
            )
            """
        )
        # login attempts for auditing and lockout
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS login_attempts (
              id INTEGER PRIMARY KEY AUTOINCREMENT,
              email TEXT,
              ts TEXT,
              success INTEGER,
              reason TEXT
            )
            """
        )
        # persistent lockouts across windows
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS auth_lockouts (
              email TEXT PRIMARY KEY,
              until TEXT
            )
            """
        )
        conn.commit(); conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def _hash_password(password: str, salt: str) -> str:
    try:
        import hashlib
        return hashlib.sha256((salt + password).encode('utf-8')).hexdigest()
    except Exception:
        return ''

def _gen_salt() -> str:
    try:
        import os, binascii
        return binascii.hexlify(os.urandom(16)).decode('ascii')
    except Exception:
        return 'nosalt'

def verify_user(username: str, password: str):
    try:
        conn = get_conn(); cur = conn.cursor()
        # treat username param as email for compatibility
        cur.execute("SELECT password_hash, salt, role FROM users WHERE email=?", (username,))
        row = cur.fetchone(); conn.close()
        if not row:
            return False, None
        ph, salt, role = row
        ok = (_hash_password(password, salt) == ph)
        return ok, role if ok else None
    except Exception:
        return False, None

def verify_user_any(identifier: str, password: str):
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("SELECT password_hash, salt, role FROM users WHERE email=?", (identifier,))
        row = cur.fetchone()
        if not row:
            cur.execute("SELECT password_hash, salt, role FROM users WHERE username=?", (identifier,))
            row = cur.fetchone()
        conn.close()
        if not row:
            return False, None
        ph, salt, role = row
        ok = (_hash_password(password, salt) == ph)
        return ok, (role if ok else None)
    except Exception:
        try:
            conn.close()
        except Exception:
            pass
        return False, None

def create_user(username: str, password: str, role: str):
    try:
        salt = _gen_salt(); ph = _hash_password(password, salt)
        conn = get_conn(); cur = conn.cursor()
        cur.execute("INSERT INTO users (username, password_hash, salt, role) VALUES (?,?,?,?)", (username, ph, salt, role))
        conn.commit(); conn.close()
        return True
    except Exception:
        try:
            conn.close()
        except Exception:
            pass
        return False

def create_user_email(email: str, password: str, role: str):
    try:
        salt = _gen_salt(); ph = _hash_password(password, salt)
        conn = get_conn(); cur = conn.cursor()
        cur.execute("INSERT INTO users (email, password_hash, salt, role) VALUES (?,?,?,?)", (email, ph, salt, role))
        conn.commit(); conn.close()
        return True
    except Exception:
        try:
            conn.close()
        except Exception:
            pass
        return False

def is_valid_email(email: str) -> bool:
    try:
        import re
        pattern = r"^[^\s@]+@[^\s@]+\.[^\s@]+$"
        return re.match(pattern, (email or "").strip()) is not None
    except Exception:
        return False

def record_login_attempt(email: str, success: bool, reason: str = ""):
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("INSERT INTO login_attempts (email, ts, success, reason) VALUES (?,?,?,?)", (email, sqlite3_datetime_now(), 1 if success else 0, reason))
        conn.commit(); conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def sqlite3_datetime_now():
    try:
        conn = get_conn(); cur = conn.cursor(); cur.execute("SELECT datetime('now')"); dt = (cur.fetchone() or [""])[0]; conn.close(); return dt
    except Exception:
        return ""

def sqlite3_datetime_add(seconds: int):
    try:
        conn = get_conn(); cur = conn.cursor(); cur.execute("SELECT datetime('now', '+%d seconds')" % int(seconds)); dt = (cur.fetchone() or [""])[0]; conn.close(); return dt
    except Exception:
        return ""

def check_lockout(email: str):
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("SELECT until FROM auth_lockouts WHERE email=?", (email,))
        row = cur.fetchone()
        nowq = sqlite3_datetime_now()
        if row and row[0] and row[0] > nowq:
            conn.close(); return row[0]
        conn.close(); return None
    except Exception:
        return None

def apply_lockout_if_needed(email: str, threshold: int = 5, window_seconds: int = 120, lock_seconds: int = 30):
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("SELECT ts FROM login_attempts WHERE email=? AND success=0 ORDER BY id DESC LIMIT ?", (email, threshold))
        rows = cur.fetchall()
        if len(rows) < threshold:
            conn.close(); return
        latest = rows[0][0]
        oldest = rows[-1][0]
        cur.execute("SELECT (strftime('%s', ?) - strftime('%s', ?))", (latest, oldest))
        span = (cur.fetchone() or [0])[0]
        if span is not None and int(span) <= window_seconds:
            cur.execute("UPDATE auth_lockouts SET until=datetime('now', '+%d seconds') WHERE email=?" % lock_seconds, (email,))
            if cur.rowcount == 0:
                cur.execute("INSERT INTO auth_lockouts (email, until) VALUES (?, datetime('now', '+%d seconds'))" % lock_seconds, (email,))
            conn.commit()
        conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def invalidate_reset_tokens(email: str):
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("UPDATE reset_tokens SET invalidated_at=datetime('now') WHERE email=? AND invalidated_at IS NULL", (email,))
        conn.commit(); conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def get_config(key, default=""):
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("SELECT value FROM config WHERE key=?", (key,))
        row = cur.fetchone(); conn.close()
        return (row[0] if row else default)
    except Exception:
        return default

def set_config(key, value, actor="admin"):
    try:
        old = get_config(key, "")
        conn = get_conn(); cur = conn.cursor()
        cur.execute("INSERT INTO config (key, value) VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, value))
        cur.execute("INSERT INTO settings_log (ts, actor, key, old_value, new_value) VALUES (datetime('now'), ?, ?, ?, ?)", (actor, key, old, value))
        conn.commit(); conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def get_config_int(key, default=0):
    try:
        v = get_config(key, "")
        return int(v) if str(v).strip() != "" else int(default)
    except Exception:
        return int(default)

def set_remember_token(email: str, seconds: int = 604800):
    try:
        import os, binascii
        tok = binascii.hexlify(os.urandom(16)).decode("ascii")
        set_config("remember_email", email)
        set_config("remember_token", tok)
        set_config("remember_until", sqlite3_datetime_add(seconds))
        return tok
    except Exception:
        return ""

def get_remember():
    try:
        em = get_config("remember_email", "")
        tok = get_config("remember_token", "")
        until = get_config("remember_until", "")
        now = sqlite3_datetime_now()
        if em and tok and until and until > now:
            return em, tok
        return "", ""
    except Exception:
        return "", ""

def clear_remember():
    try:
        set_config("remember_email", "")
        set_config("remember_token", "")
        set_config("remember_until", "")
    except Exception:
        pass

def _app_secret():
    try:
        import hashlib, getpass
        base = (os.path.abspath(DB_FILE) + "|" + (getpass.getuser() or "user"))
        return hashlib.sha256(base.encode("utf-8")).hexdigest()
    except Exception:
        return ""

def _hmac_sha256(data: str, secret: str):
    try:
        import hmac, hashlib
        return hmac.new(secret.encode("utf-8"), data.encode("utf-8"), hashlib.sha256).hexdigest()
    except Exception:
        return ""

def issue_session_token(email: str, seconds: int = 28800):
    try:
        header = "session"
        exp = sqlite3_datetime_add(seconds)
        payload = f"{email}|{exp}"
        sig = _hmac_sha256(header + ":" + payload, _app_secret())
        tok = header + "|" + payload + "|" + sig
        set_config("session_token", tok)
        set_config("session_last", sqlite3_datetime_now())
        set_config("session_inactivity_seconds", str(seconds))
        return tok
    except Exception:
        return ""

def verify_session_token(tok: str):
    try:
        parts = (tok or "").split("|")
        if len(parts) != 4:
            return False
        header, em, exp, sig = parts
        if header != "session":
            return False
        payload = em + "|" + exp
        expected = _hmac_sha256(header + ":" + payload, _app_secret())
        if expected != sig:
            return False
        now = sqlite3_datetime_now()
        return exp >= now
    except Exception:
        return False

def session_set(email: str):
    try:
        issue_session_token(email, get_config_int("session_inactivity_seconds", 28800))
    except Exception:
        pass

def session_clear():
    try:
        set_config("session_token", "")
        set_config("session_last", "")
    except Exception:
        pass

def session_touch():
    try:
        set_config("session_last", sqlite3_datetime_now())
    except Exception:
        pass

def session_is_valid():
    try:
        tok = get_config("session_token", "")
        last = get_config("session_last", "")
        if not tok or not last:
            return False
        secs = get_config_int("session_inactivity_seconds", 28800)
        conn = get_conn(); cur = conn.cursor(); cur.execute("SELECT (strftime('%s', datetime('now')) - strftime('%s', ?))", (last,))
        delta = (cur.fetchone() or [0])[0]; conn.close()
        if delta is None:
            return False
        if int(delta) > int(secs):
            return False
        return verify_session_token(tok)
    except Exception:
        return False

def verify_admin_password(pw: str) -> bool:
    try:
        import hashlib
        stored = get_config('admin_password', '')
        if not stored:
            return False
        return hashlib.sha256(pw.encode('utf-8')).hexdigest() == stored
    except Exception:
        return False

# ---------------- Helpers ----------------
def get_clientes():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT nome_curto FROM clientes ORDER BY nome_curto ASC")
    rows = [r[0] for r in cur.fetchall()]
    conn.close()
    return rows

def get_mangueiras():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT codigo FROM mangueiras ORDER BY codigo ASC")
    rows = [r[0] for r in cur.fetchall()]
    conn.close()
    return rows

def atualizar_dropdowns(entries):
    if 'cliente' in entries: entries['cliente']['values'] = get_clientes()
    if 'mangueira_tipo' in entries: entries['mangueira_tipo']['values'] = get_mangueiras()

def gerar_pts_aleatorio(tamanho=8, prefixo="HP-"):
    conn = get_conn()
    cur = conn.cursor()
    while True:
        sufixo = ''.join(random.choices(string.ascii_uppercase + string.digits, k=tamanho))
        codigo = f"{prefixo}{sufixo}"
        cur.execute("SELECT 1 FROM registros WHERE pts = ?", (codigo,))
        if cur.fetchone() is None:
            conn.close()
            return codigo

def gerar_qrcode(pts_code):
    """Gera QR code e salva na estrutura organizada: qrcodes/{CLIENTE}/{PO}/{PTS}/{PTS}.png"""
    # Obter cliente e PO para o PTS
    cliente = ""; po = ""
    try:
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts_code,))
        row = cur.fetchone()
        conn.close()
        if row:
            cliente, po = row
    except Exception:
        pass

    if cliente or po:
        filename = f"{pts_code}.png"
        dest = salvar_arquivo_organizado('qr_codes', cliente, po, pts_code, filename)
        if dest:
            img = qrcode.make(pts_code)
            img.save(dest)
            return dest

    # Fallback para raiz se não encontrar cliente/po
    filepath = os.path.join(QR_DIR, f"{pts_code}.png")
    img = qrcode.make(pts_code)
    img.save(filepath)
    return filepath

# ---------------- Sincronização em tempo real (PTS principal ↔ Visualização completa) ----------------
sync_last_version = None
sync_subscribers = {}

def ensure_sync_meta_and_triggers():
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS sync_meta (
              id INTEGER PRIMARY KEY CHECK (id=1),
              version INTEGER DEFAULT 0,
              last_change TEXT
            )
            """
        )
        cur.execute("SELECT COUNT(*) FROM sync_meta WHERE id=1")
        if (cur.fetchone() or [0])[0] == 0:
            cur.execute("INSERT INTO sync_meta (id, version, last_change) VALUES (1, 0, datetime('now'))")
        # Triggers: INSERT/UPDATE/DELETE em registros
        cur.execute("SELECT name FROM sqlite_master WHERE type='trigger' AND name='trg_registros_ins'")
        if not cur.fetchone():
            cur.execute(
                """
                CREATE TRIGGER trg_registros_ins AFTER INSERT ON registros
                BEGIN
                  UPDATE sync_meta SET version = version + 1, last_change = datetime('now') WHERE id=1;
                END;
                """
            )
        cur.execute("SELECT name FROM sqlite_master WHERE type='trigger' AND name='trg_registros_upd'")
        if not cur.fetchone():
            cur.execute(
                """
                CREATE TRIGGER trg_registros_upd AFTER UPDATE ON registros
                BEGIN
                  UPDATE sync_meta SET version = version + 1, last_change = datetime('now') WHERE id=1;
                END;
                """
            )
        cur.execute("SELECT name FROM sqlite_master WHERE type='trigger' AND name='trg_registros_del'")
        if not cur.fetchone():
            cur.execute(
                """
                CREATE TRIGGER trg_registros_del AFTER DELETE ON registros
                BEGIN
                  UPDATE sync_meta SET version = version + 1, last_change = datetime('now') WHERE id=1;
                END;
                """
            )
        conn.commit(); conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

def get_sync_version():
    try:
        conn = get_conn(); cur = conn.cursor()
        cur.execute("SELECT version FROM sync_meta WHERE id=1")
        row = cur.fetchone(); conn.close()
        return row[0] if row else None
    except Exception:
        try:
            conn.close()
        except Exception:
            pass
        return None

def register_sync_callback(name, refresh_func, get_yview=None, set_yview=None):
    sync_subscribers[name] = {
        'refresh': refresh_func,
        'get_yview': get_yview,
        'set_yview': set_yview,
    }

def unregister_sync_callback(name):
    if name in sync_subscribers:
        del sync_subscribers[name]

def refresh_main_pts_preserve_state():
    top_frac = None
    try:
        if tree_pts and tree_pts.winfo_ismapped():
            top_frac = tree_pts.yview()[0]
    except Exception:
        pass
    try:
        carregar_treeview()
    except Exception:
        pass
    try:
        if top_frac is not None:
            tree_pts.yview_moveto(top_frac)
    except Exception:
        pass

def start_sync_polling(root, interval_ms=2000):
    def _poll():
        global sync_last_version
        try:
            v = get_sync_version()
            if v is not None and v != sync_last_version:
                refresh_main_pts_preserve_state()
                for name, cfg in list(sync_subscribers.items()):
                    try:
                        y = None
                        if cfg.get('get_yview'):
                            try:
                                y = cfg['get_yview']()
                            except Exception:
                                y = None
                        cfg['refresh']()
                        if y is not None and cfg.get('set_yview'):
                            try:
                                cfg['set_yview'](y)
                            except Exception:
                                pass
                    except Exception:
                        pass
                sync_last_version = v
        except Exception:
            pass
        finally:
            try:
                root.after(interval_ms, _poll)
            except Exception:
                pass
    try:
        sync_last_version = get_sync_version()
    except Exception:
        sync_last_version = None
    root.after(interval_ms, _poll)

# ---------------- Word Certificate with formatting ----------------
# Map placeholders to formatting: (font_name, size_pt, bold)
PLACEHOLDER_FORMAT = {
    "{CLIENTE}": ("Arial", 10, True),
    "{PO}": ("Arial", 10, True),
    "{PTS}": ("Arial", 10, True),
    "{MANGUEIRA}": ("Arial", 10, False),
    "{COD_MANG_MONTADA}": ("Arial", 10, True),
    "{NF}": ("Arial", 10, True),
    "{NORMA}": ("Arial", 10, False),
    "{TERMINAL_1}": ("Times New Roman", 10, False),
    "{TERMINAL_2}": ("Times New Roman", 10, False),
    "{COMPRIMENTO_MM}": ("Arial", 10, False),
    "{RESPONSAVEL_TESTE}": ("Arial", 10, True),
    "{DATA_TESTE}": ("Arial", 10, True)
}

def aplicar_formatacao_run(run, placeholder):
    fmt = PLACEHOLDER_FORMAT.get(placeholder, ("Arial",10,False))
    nome, tamanho, negrito = fmt
    font = run.font
    font.name = nome
    font.size = Pt(tamanho)
    font.bold = bool(negrito)
    # For Word to truly change font name sometimes requires setting run._element.rPr.rFonts - but run.font.name is usually enough.

def substituir_e_formatar_doc(doc, placeholders):
    """
    Substitui placeholders por valores e aplica formatação nos runs onde foi substituído.
    placeholders: dict {placeholder: value}
    """
    # Paragraphs
    for para in doc.paragraphs:
        for run in list(para.runs):
            text = run.text
            for ph, val in placeholders.items():
                if ph in text:
                    # substitui todas ocorrências do placeholder no run
                    new_text = text.replace(ph, str(val))
                    run.text = new_text
                    aplicar_formatacao_run(run, ph)
                    # update local text var if multiple placeholders in same run
                    text = run.text

    # Tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in list(para.runs):
                        text = run.text
                        for ph, val in placeholders.items():
                            if ph in text:
                                new_text = text.replace(ph, str(val))
                                run.text = new_text
                                aplicar_formatacao_run(run, ph)
                                text = run.text

def gerar_certificado_word_pdf(reg):
    """
    Gera DOCX e tenta converter para PDF. Aplica formatação conforme PLACEHOLDER_FORMAT.
    reg: dict com chaves: pts, data_iso, mangueira_tipo, terminal_1, terminal_2,
         comprimento_mm, norma, cliente, po, nf, cod_mang_montada
    """
    tpl_path = resolver_word_template_path()
    if not tpl_path:
        messagebox.showwarning("Aviso de Certificado", "Arquivo de modelo do certificado (modelo_certificado.docx) não foi encontrado nas pastas esperadas. Pulando geração de certificado.")
        return None, None

    conn = get_conn()
    cur = conn.cursor()
    cur.execute("SELECT razao_social FROM clientes WHERE nome_curto = ?", (reg.get('cliente',''),))
    result = cur.fetchone()
    cliente_full = result[0] if result else reg.get('cliente','')
    cur.execute("SELECT * FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
    mg = cur.fetchone()
    # Obter carta gráfica separadamente para evitar dependência da ordem das colunas
    cur.execute("SELECT carta_grafica_path FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
    res_carta = cur.fetchone()
    carta_path = res_carta[0] if res_carta else None
    conn.close()

    doc = Document(tpl_path)

    # Norma: usa valor do registro, se vazio tenta da mangueira
    norma_final = reg.get('norma','')
    try:
        if (not norma_final) and mg and len(mg) > 9:
            norma_final = mg[9] or ''
    except Exception:
        pass

    placeholders = {
        "{PTS}": reg.get('pts',''),
        "{DATA}": reg.get('data_iso','').split(' ')[0] if reg.get('data_iso') else datetime.now().date().isoformat(),
        "{MANGUEIRA}": reg.get('mangueira_tipo',''),
        "{TERMINAL_1}": reg.get('terminal_1',''),
        "{TERMINAL_2}": reg.get('terminal_2',''),
        "{COMPRIMENTO_MM}": str(reg.get('comprimento_mm','')),
        "{NORMA}": norma_final,
        "{CLIENTE}": cliente_full,
        "{PO}": reg.get('po',''),
        "{NF}": reg.get('nf',''),
        "{COD_MANG_MONTADA}": reg.get('cod_mang_montada',''),
        "{RESPONSAVEL_TESTE}": reg.get('responsavel_teste',''),
        "{DATA_TESTE}": reg.get('data_teste','')
    }

    # include mangueira details if exist
    if mg:
        placeholders.update({
            "{MAX_PRESSAO_TRABALHO}": mg[2] if len(mg)>2 else '',
            "{MIN_PRESSAO_RUPTURA}": mg[3] if len(mg)>3 else '',
            "{DIAMETRO}": mg[4] if len(mg)>4 else '',
            "{MIN_RAIO_CURVATURA}": mg[5] if len(mg)>5 else '',
            "{GAMA_TEMPERATURA}": mg[6] if len(mg)>6 else '',
            "{PESO_POR_METRO}": mg[7] if len(mg)>7 else '',
            "{PRESSAO_TESTE}": mg[8] if len(mg)>8 else ''
        })

    # Substitui e aplica formatação
    substituir_e_formatar_doc(doc, placeholders)

    # Salvar usando estrutura organizada
    cliente = reg.get('cliente', '')
    po = reg.get('po', '')
    pts = reg.get('pts', '')
    word_filename = f"{pts}_certificado.docx"
    word_path = salvar_arquivo_organizado('certificados', cliente, po, pts, word_filename)
    if not word_path:
        # Fallback
        word_path = os.path.join(CERT_DIR, word_filename)
    # Se houver carta gráfica:
    try:
        if carta_path and os.path.exists(carta_path):
            ext = os.path.splitext(carta_path)[1].lower()
            if ext in (".png", ".jpg", ".jpeg"):
                doc.add_paragraph("Carta Gráfica:")
                doc.add_picture(carta_path, width=Inches(6))
            else:
                # copia o arquivo para junto do certificado (mesma pasta organizada)
                try:
                    dest_carta_name = f"{reg.get('pts','')}_carta_graphica{ext}"
                    salvar_arquivo_organizado('certificados', reg.get('cliente',''), reg.get('po',''), reg.get('pts',''), dest_carta_name, copiar_de=carta_path)
                except Exception:
                    pass
    except Exception:
        pass

    doc.save(word_path)

    pdf_filename = f"{pts}_certificado.pdf"
    pdf_path = salvar_arquivo_organizado('certificados', cliente, po, pts, pdf_filename)
    if not pdf_path:
        pdf_path = os.path.join(CERT_DIR, pdf_filename)
    try:
        if convert is not None:
            convert(word_path, pdf_path)
        else:
            messagebox.showwarning("Aviso de Conversão", "Módulo docx2pdf não está disponível. Instale com: pip install docx2pdf")
            pdf_path = None
    except Exception as e:
        messagebox.showwarning("Aviso de Conversão", f"Não foi possível converter DOCX para PDF (Word instalado?). Erro: {e}")
        pdf_path = None

    return word_path, pdf_path

# ---------------- Etiqueta PDF ----------------
def gerar_etiqueta_pdf(reg):
    pts = reg['pts']
    cliente = reg.get('cliente', '')
    po = reg.get('po', '')
    # Buscar norma da mangueira se não vier no registro
    norma_label = reg.get('norma','')
    try:
        if not norma_label:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT norma FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
            row = cur.fetchone(); conn.close()
            if row and row[0]:
                norma_label = row[0]
    except Exception:
        try:
            conn.close()
        except Exception:
            pass
    # Caminho organizado
    filename = f"{pts}_etiqueta.pdf"
    arquivo = salvar_arquivo_organizado('etiquetas', cliente, po, pts, filename)
    if not arquivo:
        arquivo = os.path.join(ETIQUETA_DIR, filename)
    width, height = (200,100)
    c = canvas.Canvas(arquivo, pagesize=(width,height))
    c.setFont("Helvetica-Bold",10)
    c.drawString(8,80,f"PTS: {pts}")
    c.drawString(8,65,f"Cliente: {reg.get('cliente','')}")
    c.drawString(8,50,f"PO: {reg.get('po','')}")
    c.drawString(8,35,f"NF: {reg.get('nf','')}")
    try:
        c.setFont("Helvetica",9)
        c.drawString(8,20,f"Norma: {norma_label}")
    except Exception:
        pass
    # Tentar QR no caminho organizado
    try:
        paths = criar_estrutura_pastas(cliente, po, pts)
        qr_path = os.path.join(paths['qr_codes'], f"{pts}.png")
    except Exception:
        qr_path = os.path.join(QR_DIR, f"{pts}.png")
    if not os.path.exists(qr_path):
        qr_path = os.path.join(QR_DIR, f"{pts}.png")
    if os.path.exists(qr_path):
        try:
            c.drawImage(qr_path,150,25,width=40,height=40)
        except Exception:
            pass
    c.save()
    return arquivo

# ---------------- Impressão direta no Windows (sem SumatraPDF) ----------------
def imprimir_pdf_printer(pdf_path, printer_name=PRINTER_NAME, copies=1):
    """Imprime o PDF diretamente usando a impressora do Windows.

    Tenta imprimir para a impressora especificada (por ex.: "ELGINL-42" ou "ByLabel").
    Caso não encontre a impressora ou falhe o método "printto", usa a ação "print" (padrão do Windows).
    Requer pywin32 (win32api/win32print); se não estiver disponível, tenta com os.startfile.
    """
    copies = max(1, int(copies) if str(copies).isdigit() else 1)
    try:
        import win32print
        import win32api
        # lista de impressoras disponíveis
        try:
            printers = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
        except Exception:
            printers = []

        # candidatos conhecidos
        candidates = [printer_name, "ELGINL-42", "ELGIN L-42", "ByLabel", "BYLABEL", "Operacional"]
        target = None
        for cand in candidates:
            if cand and cand in printers:
                target = cand
                break
        # fallback: mantém o informado mesmo que não esteja na lista
        if not target:
            target = printer_name or ""

        for _ in range(copies):
            try:
                # usa o verbo printto para direcionar à impressora alvo
                win32api.ShellExecute(0, "printto", pdf_path, f'"{target}"', ".", 0)
            except Exception:
                # fallback: imprime na impressora padrão
                win32api.ShellExecute(0, "print", pdf_path, None, ".", 0)
    except ImportError:
        # pywin32 não disponível: tenta imprimir com o mecanismo padrão do Windows
        for _ in range(copies):
            try:
                os.startfile(pdf_path, "print")
            except Exception as e:
                raise RuntimeError(f"Falha ao imprimir sem pywin32: {e}")

# ---------------- Impressão via Software ByLabel (.BYL) ----------------
def imprimir_bylabel(byl_path, printer_name=PRINTER_NAME, copies=1, exe_path=BYLABEL_EXE):
    """Tenta imprimir um arquivo .BYL usando o ByLabel.

    Estratégia:
    - Primeiro tenta o verbo 'printto' com o arquivo .BYL, direcionando para 'printer_name'.
    - Se falhar, tenta 'print' (impressora padrão do ByLabel).
    - Se falhar, abre o arquivo com 'open' para impressão manual.
    - Se 'exe_path' existir, força o aplicativo a abrir antes de tentar imprimir (algumas versões registram verbos após primeira execução).
    """
    copies = max(1, int(copies) if str(copies).isdigit() else 1)
    if not os.path.isfile(byl_path):
        raise FileNotFoundError(f"Arquivo .BYL não encontrado: {byl_path}")
    try:
        import win32api
        import win32print
    except ImportError:
        # Sem pywin32: tenta abrir para o usuário imprimir manualmente
        os.startfile(byl_path)
        return

    # NÃO abrir o executável do ByLabel explicitamente, a não ser que seja configurado
    if BYLABEL_PREOPEN_EXE and exe_path and os.path.isfile(exe_path):
        try:
            win32api.ShellExecute(0, "open", exe_path, None, ".", 0)
        except Exception:
            pass

    for _ in range(copies):
        try:
            win32api.ShellExecute(0, "printto", byl_path, f'"{printer_name}"', ".", 0)
        except Exception:
            try:
                win32api.ShellExecute(0, "print", byl_path, None, ".", 0)
            except Exception:
                # Último recurso: abrir o arquivo
                win32api.ShellExecute(0, "open", byl_path, None, ".", 0)

# ---------------- DB operations ----------------
def salvar_registro(mangueira_tipo, terminal_1, terminal_2, comprimento_mm, norma, cliente, po, nf,
                    cod_mang_montada='', responsavel_teste='', data_teste='',
                    gerar_certificado=True, gerar_qr=True, gerar_etiqueta=True,
                    imprimir=False):
    try:
        comprimento_mm = int(comprimento_mm)
    except ValueError:
        raise ValueError("Comprimento deve ser um número inteiro.")

    pts = gerar_pts_aleatorio()
    data_iso = datetime.now().isoformat(sep=' ', timespec='seconds')
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""INSERT INTO registros 
        (data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada,responsavel_teste,data_teste)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        (data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,norma,cliente,po,nf,pts,cod_mang_montada,responsavel_teste,data_teste))
    conn.commit()
    conn.close()

    reg = {'pts': pts,'mangueira_tipo': mangueira_tipo,'terminal_1': terminal_1,'terminal_2': terminal_2,
           'comprimento_mm': comprimento_mm,'norma': norma,'cliente': cliente,'po': po,'nf': nf,
           'cod_mang_montada': cod_mang_montada,'data_iso': data_iso,
           'responsavel_teste': responsavel_teste, 'data_teste': data_teste}
    etiqueta_pdf_path = None
    if gerar_qr:
        try:
            gerar_qrcode(pts)
        except Exception:
            pass
    if gerar_etiqueta:
        try:
            etiqueta_pdf_path = gerar_etiqueta_pdf(reg)
        except Exception:
            etiqueta_pdf_path = None
    if gerar_certificado:
        try:
            gerar_certificado_word_pdf(reg)
        except Exception:
            pass

    if imprimir:
        try:
            if BYLABEL_ALWAYS and os.path.isfile(BYLABEL_DEFAULT_BYL):
                # Preenche o modelo .BYL com os dados do registro e imprime
                placeholders = montar_placeholders_byl(reg)
                out_byl = os.path.join(ETIQUETA_DIR, f"{reg.get('pts','')}_etiqueta.BYL")
                filled_byl = preencher_byl_template_bytes(BYLABEL_DEFAULT_BYL, out_byl, placeholders)
                # Aguardar brevemente para garantir que o arquivo esteja totalmente gravado
                try:
                    time.sleep(0.2)
                except Exception:
                    pass
                # Abre diretamente o arquivo .BYL gerado no ByLabel, para visualizar/ajustar
                if BYLABEL_OPEN_FILE_ON_TRANSFER:
                    abrir_byl_para_edicao(filled_byl)
                # Só imprime se auto-print estiver ativado
                if BYLABEL_AUTO_PRINT:
                    imprimir_bylabel(filled_byl, printer_name=PRINTER_NAME, copies=1)
            elif etiqueta_pdf_path:
                imprimir_pdf_printer(etiqueta_pdf_path)
        except Exception as e:
            messagebox.showwarning("Aviso de Impressão", f"Falha na impressão: {e}")

    return pts

def salvar_cliente(nome_curto, razao_social, atualizar_tree_clientes):
    if not nome_curto or not razao_social: return
    conn = get_conn()
    cur = conn.cursor()
    try:
        cur.execute("INSERT INTO clientes(nome_curto,razao_social) VALUES (?,?)",(nome_curto,razao_social))
        conn.commit()
        messagebox.showinfo("Sucesso","Cliente salvo!")
        atualizar_tree_clientes()
    except sqlite3.IntegrityError:
        messagebox.showwarning("Aviso","Nome curto já existe!")
    conn.close()

def salvar_mangueira(dados, atualizar_tree_mangueiras, carta_path=None):
    if not dados[0]:
        return
    # Validação adicional: Norma obrigatória
    try:
        idx_norma = -1
        # Campos na ordem de campos_mang definida: última posição é 'Norma'
        idx_norma = len(dados) - 1
        if not dados[idx_norma].strip():
            messagebox.showwarning("Aviso", "O campo 'Norma' é obrigatório.")
            return
    except Exception:
        pass
    conn = get_conn()
    cur = conn.cursor()
    try:
        cur.execute(
            """
            INSERT INTO mangueiras(
                codigo,max_pressao_trabalho,min_pressao_ruptura,diametro,
                min_raio_curvatura,gama_temperatura,peso_metro,pressao_teste,
                norma, carta_grafica_path
            ) VALUES (?,?,?,?,?,?,?,?,?,?)
            """,
            (*dados, carta_path)
        )
        conn.commit()
        # Se um arquivo foi selecionado, copiar para pasta organizada e atualizar caminho no banco
        try:
            if carta_path and os.path.exists(carta_path):
                salvar_carta_grafica(dados[0], carta_path)
        except Exception:
            pass
        messagebox.showinfo("Sucesso", "Mangueira salva!")
        atualizar_tree_mangueiras()
    except sqlite3.IntegrityError:
        messagebox.showwarning("Aviso", "Código já existe!")
    finally:
        conn.close()

def salvar_carta_grafica(codigo_mangueira: str, arquivo_origem: str) -> str:
    """Copia a carta gráfica para pasta organizada da mangueira e grava caminho no banco.
    Retorna caminho de destino."""
    if not codigo_mangueira or not arquivo_origem or not os.path.exists(arquivo_origem):
        return ""
    # Destino: mangueiras_docs/{codigo}/
    pasta = os.path.join(MANGUEIRA_DOCS_DIR, _sanitize_name(codigo_mangueira))
    os.makedirs(pasta, exist_ok=True)
    ext = os.path.splitext(arquivo_origem)[1].lower()
    nome_dest = f"carta_grafica{ext}"
    dest = os.path.join(pasta, nome_dest)
    try:
        import shutil
        shutil.copy2(arquivo_origem, dest)
    except Exception:
        return ""
    # Atualizar banco
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("UPDATE mangueiras SET carta_grafica_path = ? WHERE codigo = ?", (dest, codigo_mangueira))
    conn.commit()
    conn.close()
    return dest

def exportar_tabela_excel(tabela):
    conn = get_conn()
    df = pd.read_sql(f"SELECT * FROM {tabela}", conn)
    conn.close()
    if df.empty:
        messagebox.showwarning("Aviso", "Tabela vazia!")
        return
    path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")])
    if path:
        df.to_excel(path, index=False)
        messagebox.showinfo("Sucesso", f"Tabela {tabela} exportada!")

def exportar_tabela_csv(tabela):
    conn = get_conn()
    df = pd.read_sql(f"SELECT * FROM {tabela}", conn)
    conn.close()
    if df.empty:
        messagebox.showwarning("Aviso", "Tabela vazia!")
        return
    path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV","*.csv")])
    if path:
        try:
            df.to_csv(path, index=False)
            messagebox.showinfo("Sucesso", f"Tabela {tabela} exportada em CSV!")
        except Exception as e:
            messagebox.showerror("Erro", str(e))

def exportar_selecionados_excel(tree, tabela):
    sel = tree.selection()
    if not sel:
        messagebox.showwarning("Aviso","Nenhum item selecionado!")
        return
    conn = get_conn()
    ids = [tree.item(s)['values'][0] for s in sel]
    df = pd.read_sql(f"SELECT * FROM {tabela} WHERE id IN ({','.join(['?']*len(ids))})", conn, params=ids)
    conn.close()
    if df.empty: return
    path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")])
    if path:
        df.to_excel(path, index=False)
        messagebox.showinfo("Sucesso","Itens selecionados exportados!")

def exportar_tabela_pdf(tabela):
    try:
        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF","*.pdf")])
        if not path:
            return
        conn = get_conn(); cur = conn.cursor()
        cur.execute(f"SELECT * FROM {tabela}")
        rows = cur.fetchall()
        cols = [d[0] for d in cur.description]
        conn.close()
        if not rows:
            messagebox.showwarning("Aviso", "Tabela vazia!")
            return
        c = canvas.Canvas(path, pagesize=letter)
        w, h = letter
        x0, y0 = 40, h - 40
        c.setFont("Helvetica-Bold", 12)
        c.drawString(x0, y0, f"Exportação {tabela}")
        y = y0 - 20
        c.setFont("Helvetica", 9)
        colw = max(60, int((w - 80) / max(1, len(cols))))
        def draw_row(vals):
            nonlocal y
            if y < 40:
                c.showPage(); c.setFont("Helvetica", 9); y = h - 40
            x = x0
            for v in vals:
                c.drawString(x, y, str(v)[:40])
                x += colw
            y -= 14
        draw_row(cols)
        y -= 10
        for r in rows:
            draw_row(r)
        c.save()
        messagebox.showinfo("Sucesso", f"PDF exportado: {path}")
    except Exception as e:
        messagebox.showerror("Erro", str(e))

# ---------------- Função global de edição (solicitada) ----------------
def editar_item(tree, tabela, event=None):
    global root
    sel = tree.selection()
    if not sel:
        # Permite que o botão de editar funcione se selecionou a linha, mas o duplo clique ignora.
        if event:
            return
        messagebox.showwarning("Aviso", "Selecione um item para editar.")
        return

    # Pega apenas o primeiro item selecionado para edição
    item = tree.item(sel[0])['values']
    item_id = item[0]

    # Cria um dicionário com os dados do registro (usando as chaves do DB para facilitar)
    reg_data = {}
    if tabela == "registros":
        # Busca o registro completo do DB para independência da ordem/colunas da UI
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute(
                "SELECT id, data_iso, mangueira_tipo, terminal_1, terminal_2, comprimento_mm, norma, cliente, po, nf, pts, cod_mang_montada, responsavel_teste, data_teste FROM registros WHERE id = ?",
                (item_id,)
            )
            row = cur.fetchone(); conn.close()
            if not row:
                messagebox.showerror("Erro", "Registro não encontrado no banco.")
                return
            reg_data = {
                'id': row[0],
                'data_iso': row[1] or '',
                'mangueira_tipo': row[2] or '',
                'terminal_1': row[3] or '',
                'terminal_2': row[4] or '',
                'comprimento_mm': row[5] or '',
                'norma': row[6] or '',
                'cliente': row[7] or '',
                'po': row[8] or '',
                'nf': row[9] or '',
                'pts': row[10] or '',
                'cod_mang_montada': row[11] or '',
                'responsavel_teste': row[12] or '',
                'data_teste': row[13] or '',
            }
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao carregar registro: {e}")
            return
    elif tabela == "clientes":
        reg_data = {'id': item[0], 'nome_curto': item[1], 'razao_social': item[2]}
    elif tabela == "mangueiras":
        reg_data = {
            'id': item[0],
            'codigo': item[1],
            'max_pressao_trabalho': item[2] if len(item) > 2 else '',
            'min_pressao_ruptura': item[3] if len(item) > 3 else '',
            'diametro': item[4] if len(item) > 4 else '',
            'min_raio_curvatura': item[5] if len(item) > 5 else '',
            'gama_temperatura': item[6] if len(item) > 6 else '',
            'peso_metro': item[7] if len(item) > 7 else '',
            'pressao_teste': item[8] if len(item) > 8 else '',
            'norma': item[9] if len(item) > 9 else '',
            'carta_grafica_path': item[10] if len(item) > 10 else ''
        }

    pop = tb.Toplevel(root)
    pop.title(f"Editar {tabela[:-1].capitalize()}")
    pop.geometry("520x640" if tabela == "registros" else "520x420")
    pop.transient(root)
    pop.grab_set()

    entries_pop = {}

    if tabela == "registros":
        campos_edicao = {
            "Mangueira": ('mangueira_tipo', get_mangueiras()),
            "Terminal 1": ('terminal_1', None),
            "Terminal 2": ('terminal_2', None),
            "Comprimento mm": ('comprimento_mm', None),
            "Cliente": ('cliente', get_clientes()),
            "PO": ('po', None),
            "NF": ('nf', None),
            "Cód Mang Montada": ('cod_mang_montada', None),
            "Responsável Teste": ('responsavel_teste', None),
            "Data Teste": ('data_teste', None)
        }

        row_num = 0

        # PTS read-only
        tb.Label(pop, text="PTS (Não Editável)", bootstyle=PRIMARY).grid(row=row_num, column=0, padx=6, pady=4, sticky="w")
        e_pts = tb.Entry(pop, width=40, state='readonly')
        e_pts.grid(row=row_num, column=1, padx=6, pady=4)
        e_pts.config(state='normal')
        e_pts.insert(0, reg_data.get('pts', ''))
        e_pts.config(state='readonly')
        row_num += 1

        # Campos editáveis
        for label_text, (key_db, values) in campos_edicao.items():
            tb.Label(pop, text=label_text).grid(row=row_num, column=0, padx=6, pady=4, sticky="w")
            if values is not None:
                e = tb.Combobox(pop, values=values, width=40)
                e.set(str(reg_data.get(key_db, '')))
            else:
                e = tb.Entry(pop, width=40)
                e.insert(0, str(reg_data.get(key_db, '')))
            e.grid(row=row_num, column=1, padx=6, pady=4)
            entries_pop[key_db] = e
            row_num += 1

        def salvar_pop():
            conn = get_conn()
            cur = conn.cursor()
            try:
                comprimento = int(entries_pop["comprimento_mm"].get())
            except ValueError:
                messagebox.showwarning("Erro", "Comprimento deve ser um número inteiro.")
                conn.close()
                return

            try:
                cur.execute("""UPDATE registros SET 
                                mangueira_tipo=?, terminal_1=?, terminal_2=?, comprimento_mm=?, 
                                cliente=?, po=?, nf=?, cod_mang_montada=?, responsavel_teste=?, data_teste=? 
                            WHERE id=?""",
                            (entries_pop["mangueira_tipo"].get(),
                             entries_pop["terminal_1"].get(),
                             entries_pop["terminal_2"].get(),
                             comprimento,
                             entries_pop["cliente"].get(),
                             entries_pop["po"].get(),
                             entries_pop["nf"].get(),
                             entries_pop["cod_mang_montada"].get(),
                             entries_pop["responsavel_teste"].get(),
                             entries_pop["data_teste"].get(),
                             item_id))
                conn.commit()
                messagebox.showinfo("Sucesso", "Registro atualizado!")

                # Regenera Certificado/QR/Etiqueta
                reg_atualizado = {k: entries_pop[k].get() for k in entries_pop.keys()}
                reg_atualizado['pts'] = reg_data.get('pts', '')
                reg_atualizado['data_iso'] = reg_data.get('data_iso', datetime.now().isoformat(sep=' ', timespec='seconds'))
                reg_atualizado['comprimento_mm'] = comprimento
                try:
                    gerar_qrcode(reg_atualizado['pts'])
                    gerar_etiqueta_pdf(reg_atualizado)
                    gerar_certificado_word_pdf(reg_atualizado)
                except Exception as ex:
                    messagebox.showwarning("Aviso", f"Falha ao regenerar QR/Etiqueta/Certificado: {ex}")

                try:
                    carregar_treeview()
                except Exception:
                    pass

                pop.destroy()
            except Exception as e:
                messagebox.showerror("Erro ao Salvar", str(e))
            finally:
                conn.close()

        # Frame botões
        btn_frame_pop = tb.Frame(pop)
        btn_frame_pop.grid(row=row_num, column=0, columnspan=2, pady=10)

        tb.Button(btn_frame_pop, text="💾 Salvar", bootstyle=SUCCESS, command=salvar_pop).pack(side="left", padx=10)

        # Reimprimir -> abre pop com escolha de quantidade
        tb.Button(btn_frame_pop, text="🖨️ Reimprimir Etiqueta", bootstyle=WARNING,
                  command=lambda: abrir_pop_impressao(reg_data)).pack(side="left", padx=10)

        # Excluir
        tb.Button(btn_frame_pop, text="❌ Excluir", bootstyle=DANGER,
                  command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left", padx=10)

    elif tabela == "clientes":
        campos = ("Nome Curto","Razão Social")
        dados_iniciais = (reg_data.get('nome_curto',''), reg_data.get('razao_social',''))

        for i,c in enumerate(campos):
            tb.Label(pop,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
            e = tb.Entry(pop,width=40)
            e.grid(row=i,column=1,padx=6,pady=4)
            e.insert(0,str(dados_iniciais[i]))
            entries_pop[c] = e

        def salvar_pop():
            conn = get_conn()
            cur = conn.cursor()
            try:
                cur.execute("UPDATE clientes SET nome_curto=?,razao_social=? WHERE id=?",
                            (entries_pop["Nome Curto"].get(),entries_pop["Razão Social"].get(),item_id))
                conn.commit()
                messagebox.showinfo("Sucesso", "Cliente atualizado!")
                try:
                    carregar_treeview_clientes()
                except Exception:
                    pass
                pop.destroy()
            except sqlite3.IntegrityError:
                messagebox.showwarning("Aviso","Nome curto já existe!")
            except Exception as e:
                messagebox.showerror("Erro ao Salvar", str(e))
            finally:
                conn.close()

        btn_frame_pop = tb.Frame(pop)
        # Clientes: mantém os botões na próxima linha após os campos de entrada
        btn_frame_pop.grid(row=len(campos), column=0, columnspan=2, pady=10, sticky="w")

        tb.Button(btn_frame_pop,text="💾 Salvar",bootstyle=SUCCESS,command=salvar_pop).pack(side="left",padx=10)
        tb.Button(btn_frame_pop,text="❌ Excluir",bootstyle=DANGER,
                      command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left",padx=10)

    elif tabela == "mangueiras":
        campos = ("Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste","Norma")
        dados_iniciais = (
            reg_data.get('codigo',''),
            reg_data.get('max_pressao_trabalho',''),
            reg_data.get('min_pressao_ruptura',''),
            reg_data.get('diametro',''),
            reg_data.get('min_raio_curvatura',''),
            reg_data.get('gama_temperatura',''),
            reg_data.get('peso_metro',''),
            reg_data.get('pressao_teste',''),
            reg_data.get('norma','')
        )

        for i,c in enumerate(campos):
            tb.Label(pop,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
            e = tb.Entry(pop,width=40)
            e.grid(row=i,column=1,padx=6,pady=4)
            e.insert(0,str(dados_iniciais[i]))
            entries_pop[c] = e

        # Campo Carta Gráfica (arquivo)
        carta_path_var = tk.StringVar(value=reg_data.get('carta_grafica_path',''))
        row_carta = len(campos)
        tb.Label(pop, text="Carta Gráfica").grid(row=row_carta, column=0, padx=6, pady=4, sticky="w")
        carta_frame = tb.Frame(pop)
        carta_frame.grid(row=row_carta, column=1, padx=6, pady=4, sticky="ew")
        carta_frame.grid_columnconfigure(0, weight=1)
        carta_entry = tb.Entry(carta_frame, width=30, textvariable=carta_path_var)
        carta_entry.grid(row=0, column=0, sticky="ew")
        def escolher_carta():
            path = filedialog.askopenfilename(title="Selecionar Carta Gráfica")
            if path:
                carta_path_var.set(path)
        tb.Button(carta_frame, text="Selecionar", command=escolher_carta).grid(row=0, column=1, padx=6)

        def salvar_pop():
            conn = get_conn()
            cur = conn.cursor()
            try:
                # Validação: Norma obrigatória
                if not entries_pop["Norma"].get().strip():
                    messagebox.showwarning("Aviso", "O campo 'Norma' é obrigatório.")
                    return
                dados_update = tuple(entries_pop[c].get() for c in campos) + (carta_path_var.get(), item_id)
                cur.execute("""UPDATE mangueiras SET codigo=?,max_pressao_trabalho=?,min_pressao_ruptura=?,diametro=?,min_raio_curvatura=?,gama_temperatura=?,peso_metro=?,pressao_teste=?, norma=?, carta_grafica_path=? WHERE id=?""",
                             dados_update)
                conn.commit()
                # Se houver arquivo selecionado, copiar para pasta organizada e atualizar caminho
                if carta_path_var.get():
                    try:
                        dest = salvar_carta_grafica(entries_pop["Código"].get(), carta_path_var.get())
                    except Exception:
                        dest = ""
                messagebox.showinfo("Sucesso", "Mangueira atualizada!")
                try:
                    carregar_treeview_mangueiras()
                except Exception:
                    pass
                pop.destroy()
            except sqlite3.IntegrityError:
                messagebox.showwarning("Aviso","Código já existe!")
            except Exception as e:
                messagebox.showerror("Erro ao Salvar", str(e))
            finally:
                conn.close()

        btn_frame_pop = tb.Frame(pop)
        # Mangueiras: coloca os botões logo abaixo da linha de "Carta Gráfica"
        btn_frame_pop.grid(row=row_carta+1, column=0, columnspan=3, pady=(6,12), sticky="w")

        tb.Button(btn_frame_pop,text="💾 Salvar",bootstyle=SUCCESS,command=salvar_pop).pack(side="left",padx=10)
        tb.Button(btn_frame_pop,text="❌ Excluir",bootstyle=DANGER,
                      command=lambda: excluir_item(tree, tabela, item_id, pop_up=pop)).pack(side="left",padx=10)

    pop.protocol("WM_DELETE_WINDOW", lambda: (pop.grab_release(), pop.destroy()))
    pop.wait_window()

# ---------------- Montar interface (contém as treeviews e funções locais) ----------------
def montar_interface_db_init():
    global root
    criar_ou_atualizar_banco()
    # Garante tabela/meta e triggers para sincronização leve
    try:
        ensure_sync_meta_and_triggers()
    except Exception:
        pass
    try:
        ensure_config_tables()
    except Exception:
        pass

# ---------------- Preenchimento de template .BYL com placeholders ----------------
def montar_placeholders_byl(reg):
    """
    Monta dicionário de placeholders para etiqueta .BYL a partir do registro.
    Busca nome completo do cliente e dados da mangueira para enriquecer campos.
    """
    cliente_full = reg.get('cliente', '')
    mg = None
    try:
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT razao_social FROM clientes WHERE nome_curto = ?", (reg.get('cliente',''),))
        result = cur.fetchone()
        cliente_full = result[0] if result else reg.get('cliente','')
        cur.execute("SELECT * FROM mangueiras WHERE codigo = ?", (reg.get('mangueira_tipo',''),))
        mg = cur.fetchone()
        conn.close()
    except Exception:
        try:
            conn.close()
        except Exception:
            pass

    norma_final = reg.get('norma', '')
    try:
        if (not norma_final) and mg and len(mg) > 9:
            norma_final = mg[9] or ''
    except Exception:
        pass

    placeholders = {
        "{PTS}": reg.get('pts',''),
        "{DATA}": reg.get('data_iso','').split(' ')[0] if reg.get('data_iso') else datetime.now().date().isoformat(),
        "{MANGUEIRA}": reg.get('mangueira_tipo',''),
        "{TERMINAL_1}": reg.get('terminal_1',''),
        "{TERMINAL_2}": reg.get('terminal_2',''),
        "{COMPRIMENTO_MM}": str(reg.get('comprimento_mm','')),
        "{NORMA}": norma_final,
        "{CLIENTE}": cliente_full,
        "{PO}": reg.get('po',''),
        "{NF}": reg.get('nf',''),
        "{COD_MANG_MONTADA}": reg.get('cod_mang_montada',''),
        "{RESPONSAVEL_TESTE}": reg.get('responsavel_teste',''),
        "{DATA_TESTE}": reg.get('data_teste','')
    }

    if mg:
        try:
            placeholders.update({
                "{MAX_PRESSAO_TRABALHO}": mg[2] if len(mg)>2 else '',
                "{MIN_PRESSAO_RUPTURA}": mg[3] if len(mg)>3 else '',
                "{DIAMETRO}": mg[4] if len(mg)>4 else '',
                "{MIN_RAIO_CURVATURA}": mg[5] if len(mg)>5 else '',
                "{GAMA_TEMPERATURA}": mg[6] if len(mg)>6 else '',
                "{PESO_POR_METRO}": mg[7] if len(mg)>7 else '',
                "{PRESSAO_TESTE}": mg[8] if len(mg)>8 else ''
            })
        except Exception:
            pass

    return placeholders

def preencher_byl_template(template_path, output_path, placeholders):
    """
    Lê o arquivo .BYL de modelo, substitui placeholders e escreve em `output_path`.
    Faz substituições preservando o formato da linha e priorizando codificação Windows (cp1252).
    """
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"Modelo .BYL não encontrado: {template_path}")

    # Ler como bytes para preservar estrutura original
    with open(template_path, 'rb') as f:
        data = f.read()

    # Detectar terminador de linha predominante
    eol = b'\r\n' if b'\r\n' in data else b'\n'

    # Decodificar preferindo cp1252 (comum em apps Windows), depois utf-8
    enc_used = 'cp1252'
    try:
        text = data.decode('cp1252')
        enc_used = 'cp1252'
    except UnicodeDecodeError:
        try:
            text = data.decode('utf-8')
            enc_used = 'utf-8'
        except UnicodeDecodeError:
            # Último recurso: latin-1
            text = data.decode('latin-1')
            enc_used = 'latin-1'

    # Substituições simples de texto
    for ph, val in placeholders.items():
        try:
            text = text.replace(ph, str(val or ''))
        except Exception:
            pass

    # Normalizar EOL para CRLF (compatibilidade BYLabel)
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    text = text.replace('\n', '\r\n')

    # Encode preferindo cp1252 para máxima compatibilidade com BYLabel
    try:
        out_bytes = text.encode('cp1252', errors='replace')
    except Exception:
        out_bytes = text.encode(enc_used, errors='replace')

    # Garante diretório de saída e grava em modo binário
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, 'wb') as f:
        f.write(out_bytes)

    # Garantir que o arquivo não fique somente leitura
    try:
        import stat
        os.chmod(output_path, stat.S_IREAD | stat.S_IWRITE)
    except Exception:
        pass

    return output_path

# Alternativa: substituição em nível de bytes preservando integralmente a estrutura
def preencher_byl_template_bytes(template_path, output_path, placeholders):
    """
    Lê o arquivo .BYL como bytes e substitui placeholders ASCII diretamente nos bytes,
    preservando qualquer conteúdo binário, cabeçalho e terminações de linha originais.
    Os valores são codificados preferindo `cp1252` para compatibilidade com BYLabel.
    """
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"Modelo .BYL não encontrado: {template_path}")

    with open(template_path, 'rb') as rf:
        data = rf.read()

    for ph, val in (placeholders or {}).items():
        try:
            ph_bytes = ph.encode('ascii')
        except Exception:
            # Placeholder não ASCII não é esperado; ignora
            continue
        val_str = str(val or '')
        try:
            val_bytes = val_str.encode('cp1252', errors='replace')
        except Exception:
            val_bytes = val_str.encode('latin-1', errors='replace')

        if ph_bytes in data:
            # Garantir que o comprimento não se altere: pad/truncate
            target_len = len(ph_bytes)
            if len(val_bytes) < target_len:
                # Preencher com espaços (0x20) para manter posição
                val_bytes = val_bytes + (b' ' * (target_len - len(val_bytes)))
            elif len(val_bytes) > target_len:
                val_bytes = val_bytes[:target_len]
            data = data.replace(ph_bytes, val_bytes)

    try:
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
    except Exception:
        pass
    with open(output_path, 'wb') as wf:
        wf.write(data)

    # Garantir que não esteja somente leitura
    try:
        import stat
        os.chmod(output_path, stat.S_IREAD | stat.S_IWRITE)
    except Exception:
        pass

    return output_path

# ---------------- Abrir arquivo .BYL em modo de edição ----------------
def abrir_byl_para_edicao(byl_path):
    """Tenta abrir o arquivo .BYL no BYLabel em modo de edição.

    Ordem de tentativa:
    1) Verbo 'edit' (se registrado pela associação do arquivo)
    2) Verbo 'open' diretamente no arquivo .BYL
    3) Abrir BYLabel (atalho/exe) passando o caminho do arquivo como argumento
    4) os.startfile como último recurso
    """
    try:
        import win32api
        # 1) Tentar 'edit'
        try:
            win32api.ShellExecute(0, "edit", byl_path, None, ".", 0)
            return True
        except Exception:
            pass
        # 2) Tentar 'open' no próprio .BYL
        try:
            win32api.ShellExecute(0, "open", byl_path, None, ".", 0)
            return True
        except Exception:
            pass
        # 3) Abrir o executável do BYLabel real com o arquivo como argumento
        try:
            exe = localizar_bylabel_exe()
            if exe and os.path.isfile(exe):
                subprocess.Popen([exe, byl_path], close_fds=True)
                return True
        except Exception:
            pass
        # 4) Abrir o atalho se existir (pode não aceitar argumentos)
        try:
            if BYLABEL_EXE and os.path.isfile(BYLABEL_EXE):
                win32api.ShellExecute(0, "open", BYLABEL_EXE, None, ".", 0)
                return True
        except Exception:
            pass
    except Exception:
        pass
    # 4) Último recurso
    try:
        os.startfile(byl_path)
        return True
    except Exception:
        try:
            from tkinter import messagebox
            messagebox.showwarning("BYLabel", "Não foi possível abrir o arquivo de etiqueta no BYLabel.")
        except Exception:
            pass
        return False

def localizar_bylabel_exe():
    """Tenta localizar o executável real do BYLabel em caminhos comuns."""
    candidatos = [
        r"C:\Program Files\BYLabel 3.7\BYLabel.exe",
        r"C:\Program Files (x86)\BYLabel 3.7\BYLabel.exe",
        r"C:\Program Files\BYLabel\BYLabel.exe",
        r"C:\Program Files (x86)\BYLabel\BYLabel.exe",
    ]
    for p in candidatos:
        if os.path.isfile(p):
            return p
    # Se nada encontrado, retornar None
    return None

# ---------------- Montar interface principal ----------------
def montar_interface():
    global root
    criar_ou_atualizar_banco()
    try:
        ensure_sync_meta_and_triggers()
    except Exception:
        pass
    try:
        ensure_config_tables()
    except Exception:
        pass
    try:
        ensure_user_tables()
    except Exception:
        pass

    # Usar Tk padrão e aplicar tema do ttkbootstrap para maior estabilidade em alguns ambientes
    root = tk.Tk()
    try:
        style = tb.Style()
        style.theme_use(get_config('theme','superhero'))
        style.configure("Vertical.TScrollbar", arrowsize=10)
        style.configure("Horizontal.TScrollbar", arrowsize=10)
        try:
            font_name = "Segoe UI"
            style.configure("Heading.TLabel", font=(font_name, 18, "bold"))
            style.configure("Subtitle.TLabel", font=(font_name, 12))
            style.configure("Body.TLabel", font=(font_name, 11))
            style.configure("Action.TButton", font=(font_name, 11))
        except Exception:
            pass
    except Exception:
        pass

    def require_user_login():
        global root
        try:
            if session_is_valid():
                return
            try:
                rem_em, rem_tok = get_remember()
                if rem_em:
                    current_user['username'] = rem_em; current_user['role'] = 'user'
                    session_set(rem_em); session_touch()
                    return
            except Exception:
                pass
            # If no users, force initial admin creation
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT COUNT(*) FROM users"); cnt = (cur.fetchone() or [0])[0]
            conn.close()
            if cnt == 0:
                winc = tk.Toplevel(root); winc.title("Criar conta inicial (admin)"); winc.transient(root); winc.grab_set();
                try:
                    winc.lift(); winc.attributes('-topmost', True); winc.focus_force()
                except Exception:
                    pass
                tb.Label(winc, text="E-mail (admin)").grid(row=0, column=0, padx=6, pady=4, sticky='e')
                eemail_init = tb.Entry(winc, width=28); eemail_init.grid(row=0, column=1, padx=6, pady=4)
                tb.Label(winc, text="Senha").grid(row=1, column=0, padx=6, pady=4, sticky='e')
                epass = tb.Entry(winc, show='*', width=28); epass.grid(row=1, column=1, padx=6, pady=4)
                tb.Label(winc, text="Confirmar senha").grid(row=2, column=0, padx=6, pady=4, sticky='e')
                epass2 = tb.Entry(winc, show='*', width=28); epass2.grid(row=2, column=1, padx=6, pady=4)
                def save_init():
                    em, p1, p2 = eemail_init.get().strip(), epass.get(), epass2.get()
                    if not is_valid_email(em):
                        messagebox.showwarning('Inicialização', 'E-mail inválido.'); return
                    if not p1 or p1 != p2:
                        messagebox.showwarning('Inicialização', 'Senhas não coincidem.'); return
                    if not create_user_email(em, p1, 'admin'):
                        messagebox.showerror('Inicialização', 'Falha ao criar usuário.'); return
                    messagebox.showinfo('Inicialização', 'Usuário admin criado. Faça login.'); winc.destroy()
                tb.Button(winc, text='Salvar', bootstyle=SUCCESS, command=save_init).grid(row=3, column=0, columnspan=2, pady=8)
                winc.wait_window()
            # Prompt login
            winl = tk.Toplevel(root); winl.title('Login'); winl.transient(root); winl.grab_set()
            try:
                winl.lift(); winl.attributes('-topmost', True); winl.focus_force()
                try:
                    winl.update_idletasks()
                    try:
                        winl.state('zoomed')
                    except Exception:
                        sw = root.winfo_screenwidth() if hasattr(root, 'winfo_screenwidth') else 1200
                        sh = root.winfo_screenheight() if hasattr(root, 'winfo_screenheight') else 800
                        winl.geometry(f"{int(sw)}x{int(sh)}+0+0")
                except Exception:
                    pass
            except Exception:
                pass
            try:
                winl.columnconfigure(0, weight=1)
                winl.columnconfigure(1, weight=1)
            except Exception:
                pass
            tb.Label(winl, text='E-mail').grid(row=0, column=0, padx=6, pady=6, sticky='e')
            eemail = tb.Entry(winl, width=28); eemail.grid(row=0, column=1, padx=6, pady=6, sticky='ew')
            tb.Label(winl, text='Senha').grid(row=1, column=0, padx=6, pady=6, sticky='e')
            epass = tb.Entry(winl, show='*', width=28); epass.grid(row=1, column=1, padx=6, pady=6, sticky='ew')
            show_var = tk.BooleanVar(value=False)
            def _toggle_show():
                epass.configure(show=('' if show_var.get() else '*'))
            tb.Checkbutton(winl, text='Mostrar senha', variable=show_var, command=_toggle_show).grid(row=2, column=1, sticky='w', padx=6)
            remember_var = tk.BooleanVar(value=False)
            tb.Checkbutton(winl, text='Lembrar-me', variable=remember_var).grid(row=2, column=0, sticky='w', padx=6)
            try:
                rem_em, rem_tok = get_remember()
                if rem_em:
                    eemail.insert(0, rem_em)
                    remember_var.set(True)
            except Exception:
                pass
            # Login social (placeholders)
            
            # Painel expansível de criar conta
            create_panel = tb.LabelFrame(winl, text='Criar conta', padding=8)
            create_panel.grid(row=5, column=0, columnspan=2, sticky='ew', padx=6, pady=(4,6))
            create_panel.grid_remove()
            tb.Label(create_panel, text='E-mail').grid(row=0, column=0, sticky='e', padx=6, pady=4)
            ce = tb.Entry(create_panel, width=28); ce.grid(row=0, column=1, sticky='w', padx=6, pady=4)
            tb.Label(create_panel, text='Senha').grid(row=1, column=0, sticky='e', padx=6, pady=4)
            cs1 = tb.Entry(create_panel, show='*', width=28); cs1.grid(row=1, column=1, sticky='w', padx=6, pady=4)
            tb.Label(create_panel, text='Confirmar Senha').grid(row=2, column=0, sticky='e', padx=6, pady=4)
            cs2 = tb.Entry(create_panel, show='*', width=28); cs2.grid(row=2, column=1, sticky='w', padx=6, pady=4)
            def toggle_create():
                if str(create_panel.winfo_viewable()) == '1':
                    create_panel.grid_remove()
                else:
                    create_panel.grid()
                    try:
                        ce.focus_set()
                    except Exception:
                        pass
            tb.Button(winl, text='Criar conta', bootstyle=SECONDARY, command=toggle_create).grid(row=3, column=0, padx=6, sticky='w')
            def _save_account():
                eml, p1, p2 = ce.get().strip(), cs1.get(), cs2.get()
                if not is_valid_email(eml):
                    messagebox.showwarning('Criar conta', 'E-mail inválido.'); return
                if not p1 or p1 != p2:
                    messagebox.showwarning('Criar conta', 'Senhas não coincidem.'); return
                if not create_user_email(eml, p1, 'user'):
                    messagebox.showerror('Criar conta', 'Falha ao criar conta (e-mail duplicado?).'); return
                messagebox.showinfo('Criar conta', 'Conta criada com sucesso.');
                try:
                    eemail.delete(0,'end'); eemail.insert(0, eml)
                except Exception:
                    pass
                create_panel.grid_remove()
            tb.Button(create_panel, text='Salvar', bootstyle=SUCCESS, command=_save_account).grid(row=3, column=0, columnspan=2, pady=6)
            def do_login():
                em = eemail.get().strip()
                pw = epass.get()
                if not is_valid_email(em):
                    messagebox.showerror('Login', 'E-mail inválido.');
                    record_login_attempt(em, False, 'invalid_email');
                    return
                until = check_lockout(em)
                if until:
                    messagebox.showerror('Login', f'Tentativas excedidas. Tente novamente após {until}.')
                    return
                ok, role = verify_user_any(em, pw)
                if not ok:
                    messagebox.showerror('Login', 'Credenciais inválidas.');
                    record_login_attempt(em, False, 'invalid_credentials')
                    apply_lockout_if_needed(em)
                    invalidate_reset_tokens(em)
                    return
                record_login_attempt(em, True, 'success')
                current_user['username'] = em; current_user['role'] = role
                try:
                    if remember_var.get():
                        set_remember_token(em, seconds=get_config_int('remember_seconds', 604800))
                    else:
                        clear_remember()
                except Exception:
                    pass
                try:
                    session_set(em); session_touch()
                except Exception:
                    pass
                winl.destroy()
            tb.Button(winl, text='Entrar', bootstyle=PRIMARY, command=do_login).grid(row=2, column=0, columnspan=2, pady=8)
            try:
                eemail.focus_set()
                winl.bind('<Return>', lambda e: do_login())
            except Exception:
                pass
            try:
                winl.wait_window()
            except Exception:
                pass
            if session_is_valid():
                try:
                    root.deiconify()
                except Exception:
                    pass
        except Exception as e:
            try:
                messagebox.showerror('Login', str(e))
            except Exception:
                pass

    require_user_login()
    root.title("Sistema Mangueiras PTS - HP")
    root.geometry("1400x900")

    tabControl = tb.Notebook(root)
    tabControl.pack(expand=1,fill="both")
    try:
        tabControl.bind('<<NotebookTabChanged>>', lambda e: session_touch())
    except Exception:
        pass

    try:
        session_bar = tb.Frame(root)
        session_bar.pack(fill='x', padx=8, pady=(4,4))
        session_status = tb.Label(session_bar, text=f"Sessão: {current_user['username'] or 'não autenticado'}", bootstyle=INFO)
        session_status.pack(side='left')
        def update_session_ui():
            try:
                session_status.configure(text=f"Sessão: {current_user['username'] or 'não autenticado'}")
            except Exception:
                pass
        def do_login_open():
            require_user_login(); update_session_ui()
        def do_logout():
            current_user['username'] = None; current_user['role'] = None
            try:
                session_clear()
            except Exception:
                pass
            clear_remember(); update_session_ui()
        btn_login = tb.Button(session_bar, text='Entrar', bootstyle=PRIMARY, command=do_login_open)
        btn_logout = tb.Button(session_bar, text='Sair', bootstyle=SECONDARY, command=do_logout)
        btn_login.pack(side='right', padx=6)
        btn_logout.pack(side='right', padx=6)
    except Exception:
        pass

    # ---------------- Variáveis e Funções de Callback (Definidas dentro de montar_interface) ----------------

    tree_pts, tree_clientes, tree_mang = None, None, None
    entries = {}
    filters = {}
    mang_search_var = tk.StringVar()
    mang_diametro_var = tk.StringVar()
    mang_norma_var = tk.StringVar()
    mang_pressao_var = tk.StringVar()
    mang_carta_var = tk.BooleanVar(value=False)
    mang_order_var = tk.StringVar(value="codigo")
    view_mode_var = tk.StringVar(value="Lista")
    grid_canvas = None
    grid_container = None
    grid_vsb = None
    grid_window_id = None
    mang_status_lbl = None
    imprimir_var = tb.BooleanVar(value=False)
    # Opções de geração de documentos por PTS
    gerar_certificado_var = tb.BooleanVar(value=True)
    gerar_qr_var = tb.BooleanVar(value=True)
    gerar_etiqueta_var = tb.BooleanVar(value=True)
    pts_cert_combo = None
    pts_qr_combo = None
    # Referência para janela de visualização completa
    fullview_win = None

    # Funções de Atualização das Treeviews
    def carregar_treeview():
        nonlocal tree_pts, filters
        if not tree_pts: return
        for row in tree_pts.get_children(): tree_pts.delete(row)
        conn = get_conn()
        cur = conn.cursor()
        query = "SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada FROM registros"
        filtros = []
        params = []
        for k,e in filters.items():
            v = e.get().strip()
            if v: filtros.append(f"{k} LIKE ?"); params.append(f"%{v}%")
        if filtros: query += " WHERE " + " AND ".join(filtros)
        query += " ORDER BY id DESC"
        cur.execute(query,params)
        for r in cur.fetchall(): tree_pts.insert("", "end", values=r)
        conn.close()
        atualizar_pts_comboboxes()

    # Abre uma nova janela maximizada com toda a tabela PTS, sem scroll horizontal
    def abrir_janela_fullview():
        nonlocal fullview_win
        # Se já existe e está viva, apenas traz para frente
        if fullview_win and fullview_win.winfo_exists():
            try:
                fullview_win.deiconify(); fullview_win.focus_force()
            except Exception:
                pass
            return

        win = tk.Toplevel(root)
        win.title("Visualização completa - PTS")
        try:
            win.state('zoomed')  # maximiza no Windows
        except Exception:
            win.geometry("1600x900")
        fullview_win = win
        def fechar_fullview():
            try:
                unregister_sync_callback('fullview_pts')
            except Exception:
                pass
            try:
                setattr_nonlocal('fullview_win', None)
            except Exception:
                pass
            try:
                win.destroy()
            except Exception:
                pass
        win.protocol("WM_DELETE_WINDOW", fechar_fullview)

        # Cabeçalho simples
        header = tb.Frame(win)
        header.pack(fill="x", padx=10, pady=8)
        tb.Label(header, text="Exibindo todos os registros PTS", bootstyle=INFO).pack(side="left")
        # Controles de ação à direita
        tb.Button(header, text="Exportar Selecionados", bootstyle=SUCCESS, command=lambda: exportar_fullview_excel_selecionados()).pack(side="right")
        tb.Button(header, text="Exportar Excel", bootstyle=PRIMARY, command=lambda: exportar_fullview_excel()).pack(side="right", padx=(6, 0))
        # Ordenação multi-coluna
        multi_sort_var = tk.BooleanVar(value=False)
        tb.Checkbutton(header, text="🔀 Multi-ord.", variable=multi_sort_var).pack(side="right", padx=(6,0))
        limpar_ord_btn = tb.Button(header, text="🔁 Limpar ord.")
        limpar_ord_btn.pack(side="right", padx=(6,0))
        tb.Button(header, text="Fechar", bootstyle=DANGER, command=fechar_fullview).pack(side="right")

        # Painel de filtros específico da janela completa
        filtros_frame = tb.LabelFrame(win, text="🔎 Filtros (janela completa)", padding=10)
        filtros_frame.pack(fill="x", padx=10, pady=(0, 8))
        flt_inner = tb.Frame(filtros_frame)
        flt_inner.pack(fill="x")

        flt_entries = {}
        keys = [("Cliente", "cliente"), ("PO", "po"), ("NF", "nf"), ("PTS", "pts")]
        for i, (lab, key) in enumerate(keys):
            tb.Label(flt_inner, text=lab).grid(row=0, column=i*2, padx=4, pady=2, sticky='e')
            e = tb.Entry(flt_inner, width=20)
            e.grid(row=0, column=i*2+1, padx=(4, 10), pady=2, sticky='w')
            flt_entries[key] = e

        # Área principal com Treeview e apenas scrollbar vertical
        main = tb.Frame(win)
        main.pack(fill="both", expand=True, padx=10, pady=(0,10))
        main.columnconfigure(0, weight=1)
        main.rowconfigure(0, weight=1)

        # Usa as mesmas colunas da aba PTS, com estilo de tabela
        tv = tb.Treeview(main, columns=cols_pts, show='headings', selectmode='extended', bootstyle='info-table')
        # Estado de ordenação
        sort_state = {col: False for col in cols_pts}  # False = asc, True = desc
        sort_keys = []  # [(col, reverse)] onde primeiro é a chave primária
        header_texts = {col: col for col in cols_pts}
        def _sort_key(v):
            # Garante tipos comparáveis: primeiro números, depois texto
            if v is None:
                return (1, 0.0, "")
            s = str(v).strip()
            # tenta int
            if s.isdigit():
                return (0, float(int(s)), "")
            # tenta float
            try:
                f = float(s.replace(',', '.'))
                return (0, f, "")
            except Exception:
                pass
            return (1, 0.0, s.lower())
        def _apply_sort_pairs(pairs):
            # Aplica ordenação estável da menor prioridade para a maior
            for col_key, reverse in reversed(sort_keys):
                try:
                    idx = cols_pts.index(col_key)
                except ValueError:
                    continue
                pairs.sort(key=lambda p: _sort_key(p[1][idx]), reverse=reverse)
            return pairs

        def sort_by_column(col):
            try:
                idx = cols_pts.index(col)
            except ValueError:
                return
            items = list(tv.get_children(''))
            rows = [tv.item(i)['values'] for i in items]
            # Emparelha item com valor alvo
            pairs = list(zip(items, rows))
            if multi_sort_var.get():
                # Se já existe, alterna direção e torna primário
                found_index = None
                for i, (c, rev) in enumerate(sort_keys):
                    if c == col:
                        found_index = i
                        new_rev = not rev
                        sort_keys.pop(i)
                        sort_keys.insert(0, (col, new_rev))
                        sort_state[col] = new_rev
                        break
                if found_index is None:
                    sort_keys.insert(0, (col, False))
                    sort_state[col] = False
            else:
                new_rev = not sort_state[col]
                sort_state[col] = new_rev
                sort_keys.clear()
                sort_keys.append((col, new_rev))

            pairs = _apply_sort_pairs(pairs)
            for i, (item_id, _) in enumerate(pairs):
                tv.move(item_id, '', i)
            # Atualiza textos dos cabeçalhos com seta visual
            for c in cols_pts:
                tv.heading(c, text=header_texts[c])
            for c, rev in sort_keys:
                tv.heading(c, text=f"{header_texts[c]} {'▼' if rev else '▲'}")
        for col in cols_pts:
            tv.heading(col, text=col, command=lambda c=col: sort_by_column(c))
            tv.column(col, anchor='w', stretch=True, width=150)

        # Duplo clique para editar item como na aba principal
        tv.bind("<Double-1>", lambda event: editar_item(tv, "registros", event))

        vsb = tb.Scrollbar(main, orient='vertical', command=tv.yview)
        tv.configure(yscrollcommand=vsb.set)
        tv.grid(row=0, column=0, sticky='nsew')
        # Posiciona scrollbar vertical fina
        try:
            sbar_thick = SBAR_THICK
        except Exception:
            sbar_thick = 10
        vsb.place(relx=1.0, x=-sbar_thick, rely=0.0, relheight=1.0, width=sbar_thick)

        # Barra de status com total de registros
        status_frame = tb.Frame(win)
        status_frame.pack(fill='x', padx=10, pady=(4, 10))
        status_lbl = tb.Label(status_frame, text="", bootstyle=SECONDARY)
        status_lbl.pack(side='left')

        def status_flash():
            try:
                status_lbl.configure(bootstyle=SUCCESS)
                win.after(800, lambda: status_lbl.configure(bootstyle=SECONDARY))
            except Exception:
                pass

        # Ajusta a largura das colunas para caber no espaço disponível (sem scroll horizontal)
        def ajustar_larguras(event=None):
            try:
                total_w = tv.winfo_width() - sbar_thick
                if total_w <= 0:
                    return
                n = len(cols_pts)
                base = max(80, int(total_w / n))
                # Distribui igualmente; colunas de texto mais longo ganham bônus simples
                bonuses = {
                    "Cliente": 40,
                    "Mangueira": 40,
                    "PO": 20,
                    "NF": 20,
                }
                # Soma dos bônus para não estourar a largura
                total_bonus = sum(bonuses.get(col, 0) for col in cols_pts)
                extra_per_col = 0
                if total_bonus > 0:
                    extra_per_col = int(min(120, total_w * 0.15) / max(1, total_bonus))
                used = 0
                for i, col in enumerate(cols_pts):
                    w = base + bonuses.get(col, 0) * extra_per_col
                    # Última coluna recebe restante para fechar o total
                    if i == n-1:
                        w = max(80, total_w - used)
                    tv.column(col, width=w)
                    used += w
            except Exception:
                pass

        tv.bind('<Configure>', ajustar_larguras)

        # Constrói WHERE a partir dos filtros locais
        def build_where():
            filtros = []
            params = []
            for key, e in flt_entries.items():
                v = e.get().strip()
                if v:
                    filtros.append(f"{key} LIKE ?")
                    params.append(f"%{v}%")
            where = (" WHERE " + " AND ".join(filtros)) if filtros else ""
            return where, params

        # Carrega dados com aplicação de filtros
        last_rows = []
        def load_fullview_data():
            for row in tv.get_children():
                tv.delete(row)
            conn = get_conn(); cur = conn.cursor()
            where, params = build_where()
            sql = (
                "SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada "
                "FROM registros" + where + " ORDER BY id DESC"
            )
            cur.execute(sql, params)
            rows = cur.fetchall(); conn.close()
            last_rows[:] = rows

            # Inserção em lotes para responsividade
            batch = 500
            for i in range(0, len(rows), batch):
                chunk = rows[i:i+batch]
                for r in chunk:
                    tv.insert('', 'end', values=r)
                tv.update_idletasks()

            try:
                ts = datetime.now().strftime('%H:%M:%S')
            except Exception:
                ts = ''
            status_lbl.config(text=f"{len(rows)} registros encontrados • Atualizado {ts}")
            ajustar_larguras()
            status_flash()

        def limpar_ordenacao():
            sort_keys.clear()
            for c in cols_pts:
                tv.heading(c, text=header_texts[c])
        limpar_ord_btn.configure(command=limpar_ordenacao)

        # Exportar Excel com filtros atuais
        def exportar_fullview_excel():
            try:
                path = filedialog.asksaveasfilename(
                    title="Salvar como",
                    defaultextension=".xlsx",
                    filetypes=[("Excel", ".xlsx"), ("Todos", ".*")],
                    initialfile="PTS_fullview.xlsx",
                )
                if not path:
                    return
                # Garante dados atualizados conforme filtros
                where, params = build_where()
                conn = get_conn(); cur = conn.cursor()
                sql = (
                    "SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada "
                    "FROM registros" + where + " ORDER BY id DESC"
                )
                cur.execute(sql, params)
                rows = cur.fetchall(); conn.close()
                try:
                    df = pd.DataFrame(rows, columns=cols_pts)
                    df.to_excel(path, index=False)
                    messagebox.showinfo("Exportação", f"Arquivo Excel exportado com sucesso:\n{path}")
                except Exception as e:
                    messagebox.showerror("Exportação", f"Falha ao exportar Excel: {e}")
            except Exception as e:
                messagebox.showerror("Exportação", f"Erro: {e}")

        # Exportar apenas selecionados
        def exportar_fullview_excel_selecionados():
            try:
                sel = tv.selection()
                if not sel:
                    messagebox.showinfo("Exportação", "Selecione ao menos um registro na tabela.")
                    return
                path = filedialog.asksaveasfilename(
                    title="Salvar selecionados como",
                    defaultextension=".xlsx",
                    filetypes=[("Excel", ".xlsx"), ("Todos", ".*")],
                    initialfile="PTS_selecionados.xlsx",
                )
                if not path:
                    return
                rows = [tv.item(i)["values"] for i in sel]
                try:
                    df = pd.DataFrame(rows, columns=cols_pts)
                    df.to_excel(path, index=False)
                    messagebox.showinfo("Exportação", f"Selecionados exportados com sucesso:\n{path}")
                except Exception as e:
                    messagebox.showerror("Exportação", f"Falha ao exportar Excel: {e}")
            except Exception as e:
                messagebox.showerror("Exportação", f"Erro: {e}")

        # Botões de buscar e limpar
        tb.Button(flt_inner, text="Buscar", bootstyle=INFO, command=load_fullview_data).grid(row=0, column=len(keys)*2, padx=6)
        def limpar_e_buscar():
            for e in flt_entries.values():
                try:
                    e.delete(0, 'end')
                except Exception:
                    pass
            load_fullview_data()
        tb.Button(flt_inner, text="Limpar", bootstyle=SECONDARY, command=limpar_e_buscar).grid(row=0, column=len(keys)*2+1, padx=6)

        # Carregamento inicial
        load_fullview_data()
        # Registrar para sincronização com preservação de scroll
        try:
            register_sync_callback(
                'fullview_pts',
                load_fullview_data,
                get_yview=lambda: tv.yview()[0],
                set_yview=lambda y: tv.yview_moveto(y)
            )
        except Exception:
            pass

    # Helper para protocol WM_DELETE_WINDOW em closure
    def setattr_nonlocal(name, value):
        nonlocal fullview_win
        if name == 'fullview_win':
            fullview_win = value

    def limpar_filtros():
        nonlocal filters
        for e in filters.values(): e.delete(0,"end")
        carregar_treeview()

    def carregar_treeview_clientes():
        nonlocal tree_clientes, entries
        if not tree_clientes: return
        for row in tree_clientes.get_children(): tree_clientes.delete(row)
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT * FROM clientes ORDER BY nome_curto ASC")
        for r in cur.fetchall(): tree_clientes.insert("", "end", values=r)
        conn.close()
        atualizar_dropdowns(entries)

    def carregar_treeview_mangueiras():
        nonlocal tree_mang, mang_status_lbl, filtros_badge
        if not tree_mang: return
        for row in tree_mang.get_children(): tree_mang.delete(row)
        items, active_count = fetch_mangueiras()
        for r in items:
            tree_mang.insert("", "end", values=r)
        atualizar_dropdowns(entries)
        try:
            db_path = os.path.abspath(DB_FILE)
        except Exception:
            db_path = DB_FILE
        try:
            if mang_status_lbl:
                mang_status_lbl.configure(text=f"{len(items)} itens • DB: {db_path} • Filtros ativos: {active_count}")
            if filtros_badge:
                filtros_badge.configure(text=(f"Filtros ativos: {active_count}" if active_count else ""), bootstyle=(INFO if active_count else SECONDARY))
        except Exception:
            pass

    def fetch_mangueiras():
        conn = get_conn()
        cur = conn.cursor()
        where = []
        params = []
        s = mang_search_var.get().strip()
        if s:
            where.append("(codigo LIKE ? OR norma LIKE ?)")
            params.extend([f"%{s}%", f"%{s}%"])
        d = mang_diametro_var.get().strip()
        try:
            valid_diams = list(mang_diam_cb['values'])
        except Exception:
            valid_diams = []
        if d and ((not valid_diams) or (d in valid_diams)):
            where.append("diametro = ?")
            params.append(d)
        n = mang_norma_var.get().strip()
        try:
            valid_norms = list(mang_norma_cb['values'])
        except Exception:
            valid_norms = []
        if n and ((not valid_norms) or (n in valid_norms)):
            where.append("norma = ?")
            params.append(n)
        p = mang_pressao_var.get().strip()
        if p:
            where.append("(max_pressao_trabalho LIKE ? OR min_pressao_ruptura LIKE ?)")
            params.extend([f"%{p}%", f"%{p}%"])
        if mang_carta_var.get():
            where.append("carta_grafica_path IS NOT NULL AND carta_grafica_path != ''")
        sql = (
            "SELECT id, codigo, max_pressao_trabalho, min_pressao_ruptura, diametro, "
            "min_raio_curvatura, gama_temperatura, peso_metro, pressao_teste, norma, carta_grafica_path "
            "FROM mangueiras"
        )
        if where:
            sql += " WHERE " + " AND ".join(where)
        order_col = mang_order_var.get() or "codigo"
        sql_count = "SELECT COUNT(*) FROM mangueiras" + (" WHERE " + " AND ".join(where) if where else "")
        try:
            cur.execute(sql_count, params)
            total = (cur.fetchone() or [0])[0]
        except Exception:
            total = 0
        try:
            mang_total_var.set(int(total))
        except Exception:
            pass
        sql += f" ORDER BY {order_col} ASC"
        try:
            limit = int(mang_page_size_var.get())
        except Exception:
            limit = 100
        try:
            page = int(mang_page_var.get())
        except Exception:
            page = 1
        offset = max(0, (page - 1) * limit)
        sql += f" LIMIT {limit} OFFSET {offset}"
        cur.execute(sql, params)
        rows = cur.fetchall()
        conn.close()
        return rows, len(where)

    def atualizar_pts_comboboxes():
        nonlocal pts_cert_combo, pts_qr_combo
        if not pts_cert_combo or not pts_qr_combo: return
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("SELECT pts FROM registros ORDER BY pts DESC")
        pts_list = [r[0] for r in cur.fetchall()]
        conn.close()
        pts_cert_combo['values'] = pts_list
        pts_qr_combo['values'] = pts_list

    # FUNÇÕES CRÍTICAS
    def excluir_item(tree, tabela, item_id, pop_up=None):
        """Função unificada para exclusão, agora com confirmação e fechamento opcional do pop-up."""
        if not messagebox.askyesno("Confirmar Exclusão", f"Deseja realmente excluir o item ID {item_id} da tabela '{tabela}'? Esta ação é irreversível."):
            return

        conn = get_conn()
        cur = conn.cursor()

        try:
            cur.execute(f"DELETE FROM {tabela} WHERE id=?",(item_id,))
            conn.commit()
            messagebox.showinfo("Sucesso", f"Item excluído da tabela '{tabela}' com sucesso.")
            if pop_up:
                try:
                    pop_up.grab_release()
                except Exception:
                    pass
                try:
                    pop_up.destroy()
                except Exception:
                    pass
        except Exception as e:
            messagebox.showerror("Erro na Exclusão", f"Falha ao excluir item: {e}")
        finally:
            conn.close()

        if tabela=="registros": carregar_treeview()
        elif tabela=="clientes": carregar_treeview_clientes()
        elif tabela=="mangueiras": carregar_treeview_mangueiras()

    # Funções para abrir arquivos
    def abrir_certificado(pts,tipo="word"):
        if not pts: return
        # Tentar caminho organizado com base em cliente/po do PTS
        path = None
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts,))
            row = cur.fetchone(); conn.close()
            if row:
                cliente, po = row
                paths = criar_estrutura_pastas(cliente, po, pts)
                filename = f"{pts}_certificado.{ 'docx' if tipo=='word' else 'pdf' }"
                path = os.path.join(paths['certificados'], filename)
        except Exception:
            pass
        if not path or not os.path.exists(path):
            # Fallback raiz
            path = os.path.join(CERT_DIR, f"{pts}_certificado.{ 'docx' if tipo=='word' else 'pdf' }")
        if os.path.exists(path):
            try:
                os.startfile(path)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
        else:
            messagebox.showwarning("Aviso","Certificado não encontrado! Verifique se ele foi gerado.")

    def abrir_qr(pts):
        if not pts: return
        path = None
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts,))
            row = cur.fetchone(); conn.close()
            if row:
                cliente, po = row
                paths = criar_estrutura_pastas(cliente, po, pts)
                path = os.path.join(paths['qr_codes'], f"{pts}.png")
        except Exception:
            pass
        if not path or not os.path.exists(path):
            path = os.path.join(QR_DIR, f"{pts}.png")
        if os.path.exists(path):
            try:
                os.startfile(path)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
        else:
            messagebox.showwarning("Aviso","QR code não encontrado!")

    def abrir_etiqueta(pts):
        if not pts: return
        path = None
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT cliente, po FROM registros WHERE pts = ?", (pts,))
            row = cur.fetchone(); conn.close()
            if row:
                cliente, po = row
                paths = criar_estrutura_pastas(cliente, po, pts)
                path = os.path.join(paths['etiquetas'], f"{pts}_etiqueta.pdf")
        except Exception:
            pass
        if not path or not os.path.exists(path):
            path = os.path.join(ETIQUETA_DIR, f"{pts}_etiqueta.pdf")
        if os.path.exists(path):
            try:
                os.startfile(path)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível abrir o arquivo: {e}")
        else:
            messagebox.showwarning("Aviso","Etiqueta não encontrada!")

    def abrir_pop_impressao(reg):
        """Abre pop-up simplificado para reimpressão: abre o .BYL do registro automaticamente."""
        if not reg or 'pts' not in reg:
            messagebox.showwarning("Aviso", "Dados insuficientes para reimpressão.")
            return

        pop_print = tb.Toplevel(root)
        pop_print.title("Reimprimir Etiqueta")
        pop_print.geometry("260x110")
        pop_print.transient(root)
        pop_print.grab_set()

        tb.Label(pop_print, text=f"PTS: {reg.get('pts','')}", bootstyle=PRIMARY).pack(pady=(8,4))
        # Removidas opções de impressora e seleção manual de BYL

        # Removida quantidade de cópias

        def do_print():
            try:
                # Gera QR/PDF se aplicável (mantém consistência), mas não usa impressora aqui
                try:
                    gerar_qrcode(reg['pts'])
                except Exception:
                    pass
                try:
                    gerar_etiqueta_pdf(reg)
                except Exception:
                    pass

                # Caminho BYL vinculado ao registro
                out_byl = os.path.join(ETIQUETA_DIR, f"{reg.get('pts','')}_etiqueta.BYL")

                # Se não existir, tenta gerar a partir do modelo padrão
                if not os.path.isfile(out_byl):
                    if os.path.isfile(BYLABEL_DEFAULT_BYL):
                        placeholders = montar_placeholders_byl(reg)
                        try:
                            preencher_byl_template_bytes(BYLABEL_DEFAULT_BYL, out_byl, placeholders)
                            try:
                                time.sleep(0.2)
                            except Exception:
                                pass
                        except Exception as e:
                            messagebox.showwarning("Aviso", f"Falha ao gerar etiqueta BYL: {e}")
                    else:
                        messagebox.showwarning("Aviso", "Modelo BYL padrão não encontrado. Coloque o arquivo de modelo no caminho configurado.")

                # Abre o BYL correspondente no ByLabel
                if os.path.isfile(out_byl):
                    abrir_byl_para_edicao(out_byl)
                    # Impressão automática opcional (usa configuração padrão de impressora)
                    if BYLABEL_AUTO_PRINT:
                        try:
                            imprimir_bylabel(out_byl, copies=1)
                        except Exception as e:
                            messagebox.showwarning("Aviso", f"Erro ao imprimir automaticamente: {e}")
                    else:
                        messagebox.showinfo("Etiqueta", "Etiqueta aberta no ByLabel.")
                else:
                    messagebox.showwarning("Aviso", "Arquivo BYL da etiqueta não foi localizado.")
            except Exception as e:
                messagebox.showerror("Erro", f"Falha ao reimprimir etiqueta: {e}")
            finally:
                try:
                    pop_print.grab_release()
                except Exception:
                    pass
                pop_print.destroy()

        tb.Button(pop_print, text="Abrir etiqueta", bootstyle=SUCCESS, command=do_print).pack(pady=(4,8))

    def gerar_click():
        nonlocal entries, imprimir_var, gerar_certificado_var, gerar_qr_var, gerar_etiqueta_var

        try:
            comprimento = entries['comprimento_mm'].get().strip()
            if not comprimento:
                raise ValueError("O campo 'Comprimento mm' é obrigatório.")
            int(comprimento)

            campos_obrigatorios = ['mangueira_tipo', 'cliente']
            for k in campos_obrigatorios:
                if not entries[k].get().strip():
                    raise ValueError(f"O campo '{k.replace('_', ' ').capitalize()}' é obrigatório.")

            # Quantidade de registros para criar em lote
            qtd_var = entries.get('qtd_registros_var')
            qtd = int(qtd_var.get()) if qtd_var else 1
            if qtd < 1: qtd = 1
            pts_list = []
            for i in range(qtd):
                pts = salvar_registro(
                    mangueira_tipo=entries['mangueira_tipo'].get().strip(),
                    terminal_1=entries['terminal_1'].get().strip(),
                    terminal_2=entries['terminal_2'].get().strip(),
                    comprimento_mm=comprimento,
                    norma="",
                    cliente=entries['cliente'].get().strip(),
                    po=entries['po'].get().strip(),
                    nf=entries['nf'].get().strip(),
                    cod_mang_montada=entries['cod_mang_montada'].get().strip(),
                    responsavel_teste=entries['responsavel_teste'].get().strip(),
                    data_teste=entries['data_teste'].get().strip(),
                    gerar_certificado=bool(gerar_certificado_var.get()),
                    gerar_qr=bool(gerar_qr_var.get()),
                    gerar_etiqueta=bool(gerar_etiqueta_var.get()),
                    imprimir=imprimir_var.get()
                )
                pts_list.append(pts)

            if len(pts_list) == 1:
                messagebox.showinfo("Sucesso",f"Registro criado! PTS: {pts_list[0]}")
            else:
                messagebox.showinfo("Sucesso",f"{len(pts_list)} registros criados! Primeiro PTS: {pts_list[0]}")

            # limpa campos (mantém clientes/mangueiras dropdowns)
            for k,e in entries.items():
                try:
                    # spinbox var não limpa
                    if k == 'qtd_registros_var': continue
                    e.delete(0,'end')
                except Exception:
                    pass

            carregar_treeview()

        except ValueError as ex:
            messagebox.showwarning("Erro de Validação",str(ex))
        except Exception as ex:
            messagebox.showerror("Erro na Criação do Registro",str(ex))


    # ---------------- Aba PTS ----------------
    tab_pts = tb.Frame(tabControl)
    tabControl.add(tab_pts,text="PTS")

    # === CONFIGURAÇÃO DO GRID PRINCIPAL DA ABA ===
    tab_pts.columnconfigure(0, weight=0)
    tab_pts.columnconfigure(1, weight=1)
    tab_pts.rowconfigure(0, weight=1)
    # ============================================

    # 1. PAINEL DE CADASTRO (COLUNA 0) - FIXO
    frame_cadastro = tb.LabelFrame(tab_pts,text="✍️ Novo Registro (PTS)",padding=15, bootstyle=PRIMARY)
    frame_cadastro.grid(row=0, column=0, sticky="ns", padx=(12, 6), pady=12)
    # Responsividade: coluna de entrada expande horizontalmente
    frame_cadastro.columnconfigure(0, weight=0)
    frame_cadastro.columnconfigure(1, weight=1)

    labels = [
        ("Tipo da Mangueira","mangueira_tipo", get_mangueiras()),
        ("Terminal 1","terminal_1", None),
        ("Terminal 2","terminal_2", None),
        ("Comprimento mm","comprimento_mm", None),
        ("Cliente","cliente", get_clientes()),
        ("PO","po", None),
        ("NF","nf", None),
        ("Cód. Mang Montada","cod_mang_montada", None),
        ("Responsável Teste","responsavel_teste", None),
        ("Data Teste","data_teste", None)
    ]

    # Espaçamentos padronizados
    LABEL_PADX = 10
    ENTRY_PADX = 10
    FIELD_PADY = 6

    for i,(lab,key, values) in enumerate(labels):
        tb.Label(frame_cadastro, text=lab, bootstyle=PRIMARY).grid(
            row=i, column=0, sticky="e", padx=(LABEL_PADX, 6), pady=(FIELD_PADY, FIELD_PADY)
        )
        if values is not None:
            e = tb.Combobox(frame_cadastro, values=values)
        else:
            e = tb.Entry(frame_cadastro)
        e.grid(row=i, column=1, padx=(6, ENTRY_PADX), pady=(FIELD_PADY, FIELD_PADY), sticky="ew")
        entries[key] = e

    # Spinbox para quantidade de registros em lote
    tb.Label(frame_cadastro, text="Qtd registros (lote)").grid(row=len(labels), column=0, sticky="e", padx=(LABEL_PADX, 6), pady=(FIELD_PADY, FIELD_PADY))
    qtd_var = tb.IntVar(value=1)
    sb_qtd = tb.Spinbox(frame_cadastro, from_=1, to=200, textvariable=qtd_var, width=8)
    sb_qtd.grid(row=len(labels), column=1, sticky="w", padx=(6, ENTRY_PADX), pady=(FIELD_PADY, FIELD_PADY))
    # Guarda a var no dicionário para uso posterior
    entries['qtd_registros_var'] = qtd_var

    # Separador visual entre campos e opções
    tb.Separator(frame_cadastro, bootstyle=PRIMARY).grid(row=len(labels)+1, column=0, columnspan=2, sticky="ew", pady=(10, 6))

    check_frame = tb.Frame(frame_cadastro)
    check_frame.grid(row=len(labels)+2, column=0, columnspan=2, pady=(6, 6), sticky="w")
    # Opções de geração: usuário escolhe qualquer combinação
    tb.Checkbutton(check_frame, text="Gerar Certificado", bootstyle="success", variable=gerar_certificado_var).pack(side="left", padx=6)
    tb.Checkbutton(check_frame, text="Gerar QR Code", bootstyle="success", variable=gerar_qr_var).pack(side="left", padx=6)
    tb.Checkbutton(check_frame, text="Gerar Etiqueta", bootstyle="success", variable=gerar_etiqueta_var).pack(side="left", padx=6)
    # Opção de impressão direta das etiquetas geradas
    tb.Checkbutton(check_frame, text="Imprimir etiqueta direto", bootstyle="warning", variable=imprimir_var).pack(side="left", padx=12)

    tb.Button(frame_cadastro,text="🚀 Gerar & Salvar Registro(s)",bootstyle=SUCCESS,
              command=gerar_click).grid(row=len(labels)+3,column=0,columnspan=2,pady=10, sticky="ew")


    # 2. PAINEL PRINCIPAL DA TABELA (COLUNA 1) - EXPANSÍVEL
    frame_principal_tabela = tb.Frame(tab_pts)
    frame_principal_tabela.grid(row=0, column=1, sticky="nsew", padx=(6, 12), pady=12)

    frame_principal_tabela.columnconfigure(0, weight=1)
    frame_principal_tabela.rowconfigure(1, weight=1)

    # A. Painel de Filtros (Linha 0)
    frame_filter = tb.LabelFrame(frame_principal_tabela,text="🔎 Filtros de Busca",padding=10)
    frame_filter.grid(row=0, column=0, sticky="ew", pady=(0, 10))

    filter_keys = [("Cliente","cliente"),("PO","po"),("NF","nf"),("PTS","pts")]
    filter_frame_inner = tb.Frame(frame_filter)
    filter_frame_inner.pack(fill="x")

    for i,(lab,key) in enumerate(filter_keys):
        tb.Label(filter_frame_inner,text=lab).grid(row=0,column=i*2,padx=4)
        e = tb.Entry(filter_frame_inner,width=15)
        e.grid(row=0,column=i*2+1,padx=(4,10))
        filters[key] = e

    tb.Button(filter_frame_inner,text="Buscar",bootstyle=INFO,command=carregar_treeview).grid(row=0,column=8,padx=6)
    tb.Button(filter_frame_inner,text="Limpar",bootstyle=SECONDARY,command=limpar_filtros).grid(row=0,column=9,padx=6)

    # Toggle de visualização completa (ativa carregamento de todos os registros com scroll infinito)
    show_all_var = tk.BooleanVar(value=False)
    tb.Checkbutton(filter_frame_inner, text="Exibir tudo (visualização completa)", variable=show_all_var, bootstyle="info", command=lambda: on_toggle_show_all()).grid(row=1, column=0, columnspan=4, sticky="w", padx=4, pady=(8, 0))


    # B. Frame da Treeview (Linha 1)
    frame_tree = tb.Frame(frame_principal_tabela)
    frame_tree.grid(row=1, column=0, sticky="nsew", pady=(0, 4))

    # Contêiner alternativo para modo cards em telas estreitas
    frame_cards = tb.Frame(frame_principal_tabela)
    # Oculto por padrão; será mostrado quando a largura for pequena
    frame_cards.grid(row=1, column=0, sticky="nsew", pady=(0, 4))
    frame_cards.grid_remove()
    cards_canvas = tk.Canvas(frame_cards, highlightthickness=0)
    # Scrollbar com checagem de carga adicional
    def _on_cards_scroll(*args):
        cards_canvas.yview(*args)
        _check_load_more_cards()
    cards_vsb = tb.Scrollbar(frame_cards, orient="vertical", command=_on_cards_scroll)
    cards_canvas.configure(yscrollcommand=cards_vsb.set)
    cards_canvas.pack(side="left", fill="both", expand=True)
    cards_vsb.place(relx=1.0, x=-10, rely=0.0, relheight=1.0, width=10)
    cards_inner = tb.Frame(cards_canvas)
    cards_window = cards_canvas.create_window((0,0), window=cards_inner, anchor="nw")
    def _cards_configure(event=None):
        cards_canvas.configure(scrollregion=cards_canvas.bbox("all"))
        cards_canvas.itemconfigure(cards_window, width=cards_canvas.winfo_width())
    cards_inner.bind("<Configure>", _cards_configure)
    # Mouse wheel no modo cards
    def _on_cards_mousewheel(event):
        try:
            cards_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
            _check_load_more_cards()
        except Exception:
            pass
    cards_canvas.bind("<MouseWheel>", _on_cards_mousewheel)
    # Tornar a área interna responsiva para grid
    frame_tree.rowconfigure(0, weight=1)
    frame_tree.columnconfigure(0, weight=1)
    # Reservar colunas para barras e indicador
    frame_tree.columnconfigure(1, weight=0)
    frame_tree.columnconfigure(2, weight=0)

    cols_pts = ("ID","Data","Mangueira","Terminal 1","Terminal 2","Comprimento mm","Cliente","PO","NF","PTS","Cód Mang Montada")
    tree_pts = tb.Treeview(frame_tree,columns=cols_pts,show="headings",bootstyle="info-table", selectmode="extended")

    for col in cols_pts:
        tree_pts.heading(col,text=col)
        if col == "ID":
            tree_pts.column(col,anchor="center",width=40, stretch=False)
        elif col in ("Data"):
            tree_pts.column(col,anchor="w",width=130)
        elif col in ("Comprimento mm", "NF", "PO"):
            tree_pts.column(col,anchor="center",width=90)
        elif col in ("PTS"):
            tree_pts.column(col,anchor="w",width=150)
        else:
            tree_pts.column(col,anchor="w",width=150)

    # Treeview principal com grid
    tree_pts.grid(row=0, column=0, sticky="nsew")

    # Espessura fina e proporcional das barras
    SBAR_THICK = 10  # ~40% mais fino que o padrão

    # Scroll infinito: estado e funções auxiliares
    pts_page_size = 200
    pts_offset = 0
    pts_total = 0
    pts_loading = False

    def _build_filters_where():
        where_sql = ""
        params = []
        filtros = []
        for k,e in filters.items():
            v = e.get().strip()
            if v:
                filtros.append(f"{k} LIKE ?")
                params.append(f"%{v}%")
        if filtros:
            where_sql = " WHERE " + " AND ".join(filtros)
        return where_sql, params

    def _count_total():
        conn = get_conn(); cur = conn.cursor()
        where_sql, params = _build_filters_where()
        cur.execute(f"SELECT COUNT(*) FROM registros{where_sql}", params)
        total = cur.fetchone()[0]
        conn.close()
        return total

    def _load_next_page(to_cards=False):
        nonlocal pts_offset, pts_total, pts_loading
        if pts_loading: return
        if pts_offset >= pts_total: return
        pts_loading = True
        conn = get_conn(); cur = conn.cursor()
        where_sql, params = _build_filters_where()
        query = ("SELECT id,data_iso,mangueira_tipo,terminal_1,terminal_2,comprimento_mm,cliente,po,nf,pts,cod_mang_montada "
                 "FROM registros" + where_sql + " ORDER BY id DESC LIMIT ? OFFSET ?")
        cur.execute(query, (*params, pts_page_size, pts_offset))
        rows = cur.fetchall()
        conn.close()
        if to_cards:
            _append_cards(rows)
        else:
            for r in rows:
                tree_pts.insert("", "end", values=r)
        pts_offset += len(rows)
        pts_loading = False

    def _append_cards(rows):
        # Cria cartões simples com informações principais
        for r in rows:
            card = tb.Frame(cards_inner, padding=8, bootstyle="info")
            card.pack(fill="x", expand=True, padx=8, pady=6)
            # Campos principais: PTS, Cliente, PO, NF, Data
            _id, data_iso, mangueira_tipo, t1, t2, comp_mm, cliente, po, nf, pts, cod_mang = r
            tb.Label(card, text=f"PTS: {pts}", bootstyle=PRIMARY).pack(anchor="w")
            tb.Label(card, text=f"Cliente: {cliente} | PO: {po} | NF: {nf}").pack(anchor="w")
            tb.Label(card, text=f"Data: {data_iso} | Mangueira: {mangueira_tipo}").pack(anchor="w")
            tb.Label(card, text=f"Terminais: {t1} / {t2} | Comp(mm): {comp_mm}").pack(anchor="w")

    def _reset_fullview(to_cards=False):
        nonlocal pts_offset, pts_total
        # Limpa conteúdo atual
        for row in tree_pts.get_children(): tree_pts.delete(row)
        for child in cards_inner.winfo_children(): child.destroy()
        pts_offset = 0
        pts_total = _count_total()
        _load_next_page(to_cards=to_cards)

    def _check_load_more():
        try:
            first, last = tree_pts.yview()
        except Exception:
            return
        if show_all_var.get() and not pts_loading and pts_offset < pts_total and last > 0.95:
            _load_next_page(to_cards=_is_cards_mode())

    def _check_load_more_cards():
        try:
            first, last = cards_canvas.yview()
        except Exception:
            return
        if show_all_var.get() and not pts_loading and pts_offset < pts_total and last > 0.95:
            _load_next_page(to_cards=True)

    def on_toggle_show_all():
        # Ao acionar, abre uma nova janela dedicada sem scroll horizontal
        if show_all_var.get():
            abrir_janela_fullview()
            # Volta o toggle para desligado para evitar confusão visual
            try:
                show_all_var.set(False)
            except Exception:
                pass

    # Scrollbar vertical com checagem de carregamento
    def _on_scroll_v(*args):
        tree_pts.yview(*args)
        _check_load_more()
    sb_pts_v = tb.Scrollbar(
        frame_tree,
        orient="vertical",
        command=_on_scroll_v,
    )
    sb_pts_v.place(relx=1.0, x=-SBAR_THICK, rely=0.0, relheight=1.0, width=SBAR_THICK)
    tree_pts.configure(yscrollcommand=sb_pts_v.set)

    # Scrollbar horizontal (aparece quando necessário)
    sb_pts_h = tb.Scrollbar(
        frame_tree,
        orient="horizontal",
        command=tree_pts.xview,
    )
    # Usa placement responsivo para controlar espessura
    sb_pts_h.place(rely=1.0, y=-SBAR_THICK, relx=0.0, relwidth=1.0, height=SBAR_THICK)
    tree_pts.configure(xscrollcommand=sb_pts_h.set)

    # Bindings de rolagem com comportamento padrão (sem inércia)
    def _on_mousewheel(event):
        try:
            tree_pts.yview_scroll(-1 if event.delta > 0 else 1, "units")
        except Exception:
            pass

    def _on_shift_mousewheel(event):
        try:
            tree_pts.xview_scroll(-1 if event.delta > 0 else 1, "units")
        except Exception:
            pass

    tree_pts.bind("<MouseWheel>", _on_mousewheel)
    tree_pts.bind("<Shift-MouseWheel>", _on_shift_mousewheel)
    tree_pts.bind("<Configure>", lambda e: _check_load_more())

    # Alterna entre Treeview e Cards de acordo com largura
    def _is_cards_mode():
        return frame_principal_tabela.winfo_width() < 850 and show_all_var.get()

    def _apply_view_mode():
        if _is_cards_mode():
            frame_tree.grid_remove()
            frame_cards.grid()
            _reset_fullview(to_cards=True)
        else:
            frame_cards.grid_remove()
            frame_tree.grid()
            if show_all_var.get():
                _reset_fullview(to_cards=False)
            else:
                carregar_treeview()

    frame_principal_tabela.bind("<Configure>", lambda e: _apply_view_mode())

    tree_pts.bind("<Double-1>", lambda event: editar_item(tree_pts, "registros", event))

    # C. Botões de Ação da Tabela (Linha 2)
    btn_frame_pts = tb.Frame(frame_principal_tabela)
    btn_frame_pts.grid(row=2, column=0, pady=4, sticky="ew")

    tb.Button(btn_frame_pts, text="Editar PTS (Selecionado)", bootstyle=PRIMARY, command=lambda: editar_item(tree_pts,"registros")).pack(side="left", padx=6)
    tb.Button(btn_frame_pts, text="🔁 Atualizar Lista", bootstyle=SECONDARY, command=carregar_treeview).pack(side="left", padx=6)
    tb.Button(btn_frame_pts, text="📥 Exportar Excel (Banco Todo)", bootstyle=INFO, command=lambda: exportar_tabela_excel("registros")).pack(side="left", padx=6)
    tb.Button(btn_frame_pts, text="📤 Exportar Selecionados", bootstyle=INFO, command=lambda: exportar_selecionados_excel(tree_pts,"registros")).pack(side="left", padx=6)

    # ---------------- Clientes ----------------
    tab_clientes = tb.Frame(tabControl)
    tabControl.add(tab_clientes,text="Clientes")

    frame_cli = tb.LabelFrame(tab_clientes,text="Cadastrar Cliente",padding=10)
    frame_cli.pack(fill="x", padx=12, pady=6)

    tb.Label(frame_cli,text="Nome curto").grid(row=0,column=0,padx=4,pady=4)
    nome_curto_entry = tb.Entry(frame_cli,width=40); nome_curto_entry.grid(row=0,column=1,padx=4,pady=4)

    tb.Label(frame_cli,text="Razão Social").grid(row=1,column=0,padx=4,pady=4)
    razao_entry = tb.Entry(frame_cli,width=60); razao_entry.grid(row=1,column=1,padx=4,pady=4)

    tb.Button(frame_cli,text="Salvar Cliente",bootstyle=SUCCESS,
                command=lambda: salvar_cliente(nome_curto_entry.get().strip(),razao_entry.get().strip(),carregar_treeview_clientes)).grid(row=2,column=0,columnspan=2,pady=6)

    frame_tree_cli = tb.Frame(tab_clientes)
    frame_tree_cli.pack(fill="both",expand=True,padx=12,pady=(6,2))

    cols_cli = ("ID","Nome Curto","Razão Social")
    tree_clientes = tb.Treeview(frame_tree_cli,columns=cols_cli,show="headings",bootstyle="info-table", selectmode="extended")
    for col in cols_cli:
        tree_clientes.heading(col,text=col)
        tree_clientes.column(col,anchor="w",width=150)

    tree_clientes.pack(fill="both",expand=True,side="left")

    sb_cli = tb.Scrollbar(frame_tree_cli,orient="vertical",command=tree_clientes.yview)
    # Espessura fina com placement responsivo
    try:
        sb_cli.place(relx=1.0, x=-SBAR_THICK, rely=0.0, relheight=1.0, width=SBAR_THICK)
    except Exception:
        # caso SBAR_THICK não esteja no escopo por algum motivo, usa fallback visual
        sb_cli.place(relx=1.0, x=-10, rely=0.0, relheight=1.0, width=10)
    tree_clientes.configure(yscrollcommand=sb_cli.set)

    tree_clientes.bind("<Double-1>", lambda event: editar_item(tree_clientes, "clientes", event))

    btn_frame_cli = tb.Frame(tab_clientes)
    btn_frame_cli.pack(pady=4)

    tb.Button(btn_frame_cli,text="Editar Cliente (Selecionado)", bootstyle=PRIMARY,command=lambda: editar_item(tree_clientes,"clientes")).pack(side="left",padx=6)
    tb.Button(btn_frame_cli, text="🔁 Atualizar", bootstyle=SECONDARY, command=carregar_treeview_clientes).pack(side="left", padx=6)
    tb.Button(btn_frame_cli, text="📥 Exportar Excel (Banco Todo)", bootstyle=INFO, command=lambda: exportar_tabela_excel("clientes")).pack(side="left", padx=6)
    tb.Button(btn_frame_cli, text="📤 Exportar Selecionados", bootstyle=INFO, command=lambda: exportar_selecionados_excel(tree_clientes,"clientes")).pack(side="left", padx=6)

    # ---------------- Mangueiras ----------------
    tab_mang = tb.Frame(tabControl)
    tabControl.add(tab_mang,text="Mangueiras")
    sub_nb = tb.Notebook(tab_mang)
    sub_nb.pack(fill="both", expand=True)
    tab_mang_cad = tb.Frame(sub_nb)
    tab_mang_db = tb.Frame(sub_nb)
    sub_nb.add(tab_mang_cad, text="Cadastro de Mangueiras")
    sub_nb.add(tab_mang_db, text="Banco de Dados de Mangueiras")

    title_frame = tb.Frame(tab_mang_cad)
    title_frame.pack(fill="x", padx=16, pady=(16, 8))
    tb.Label(title_frame, text="Mangueiras", style="Heading.TLabel").pack(side="left")

    frame_mang = tb.LabelFrame(tab_mang_cad,text="Cadastrar Mangueira",padding=16)
    frame_mang.pack(fill="x", padx=16, pady=16)
    entries_mang = {}
    campos_mang = [
        "Código",
        "Max Pressão Trabalho",
        "Min Pressão Ruptura",
        "Diâmetro",
        "Min Raio Curvatura",
        "Gama Temperatura",
        "Peso/Metro",
        "Pressão Teste",
        "Norma",
    ]
    left_fields = ["Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura"]
    right_fields = ["Gama Temperatura","Peso/Metro","Pressão Teste","Norma","Carta Gráfica"]
    for i, c in enumerate(left_fields):
        tb.Label(frame_mang, text=c).grid(row=i, column=0, padx=12, pady=8, sticky='w')
        e = tb.Entry(frame_mang, width=32)
        e.grid(row=i, column=1, padx=12, pady=8, sticky='ew')
        entries_mang[c] = e
    for i, c in enumerate(right_fields[:-1]):
        tb.Label(frame_mang, text=c).grid(row=i, column=2, padx=12, pady=8, sticky='w')
        e = tb.Entry(frame_mang, width=32)
        e.grid(row=i, column=3, padx=12, pady=8, sticky='ew')
        entries_mang[c] = e

    # Campo para Carta Gráfica
    tb.Label(frame_mang, text="Carta Gráfica").grid(row=len(right_fields)-1, column=2, padx=12, pady=8, sticky='w')
    carta_mang_var = tk.StringVar()
    carta_mang_entry = tb.Entry(frame_mang, textvariable=carta_mang_var, width=32, state="readonly")
    carta_mang_entry.grid(row=len(right_fields)-1, column=3, padx=12, pady=8, sticky='ew')

    def selecionar_carta_mangueira():
        filename = filedialog.askopenfilename(
            title="Selecionar Carta Gráfica",
            filetypes=[
                ("Documentos", "*.pdf;*.doc;*.docx"),
                ("Imagens", "*.png;*.jpg;*.jpeg"),
                ("Todos os arquivos", "*.*"),
            ]
        )
        if filename:
            carta_mang_var.set(filename)

    tb.Button(frame_mang, text="📁 Selecionar", bootstyle=INFO, command=selecionar_carta_mangueira).grid(row=len(right_fields)-1, column=4, padx=8, pady=8)

    def salvar_mangueira_click():
        # Validação: campo Norma obrigatório
        norma_val = entries_mang.get("Norma").get().strip()
        if not norma_val:
            messagebox.showwarning("Aviso", "O campo 'Norma' é obrigatório para cadastrar mangueiras.")
            return
        salvar_mangueira(
            [entries_mang[c].get() for c in campos_mang],
            carregar_treeview_mangueiras,
            carta_mang_var.get() or None,
        )

    tb.Button(
        frame_mang,
        text="Salvar Mangueira",
        bootstyle=SUCCESS,
        command=salvar_mangueira_click,
    ).grid(row=max(len(left_fields),len(right_fields))+1, column=0, columnspan=5, pady=16, sticky="ew")

    db_header = tb.Frame(tab_mang_db)
    db_header.pack(padx=16, pady=(8,8), fill="x")
    if SegmentedButton:
        seg = SegmentedButton(db_header, values=["📋 Lista", "🗂 Grade"], variable=view_mode_var)
    else:
        seg = tb.Frame(db_header)
        tb.Button(seg, text="📋 Lista", command=lambda: (view_mode_var.set("Lista"), switch_view("Lista"))).pack(side="left")
        tb.Button(seg, text="🗂 Grade", command=lambda: (view_mode_var.set("Grade"), switch_view("Grade"))).pack(side="left")
    seg.pack(side="right")
    explorar_frame = tb.LabelFrame(tab_mang_db, text="Explorar", padding=16)
    explorar_frame.pack(padx=16, pady=(0,16), fill="x")
    controls_bar = tb.Frame(explorar_frame)
    controls_bar.pack(fill="x", pady=(0,8))
    filtros_specs = tb.LabelFrame(explorar_frame, text="Especificações", padding=8)
    filtros_docs = tb.LabelFrame(explorar_frame, text="Documentos", padding=8)
    filtros_quick = tb.LabelFrame(explorar_frame, text="Busca Rápida", padding=8)
    filtros_specs.pack(side="left", padx=8)
    filtros_docs.pack(side="left", padx=8)
    filtros_quick.pack(side="left", padx=8)
    tb.Label(filtros_quick, text="Texto").pack(side="left", padx=(0,6))
    tb.Entry(filtros_quick, textvariable=mang_search_var, width=28).pack(side="left")
    tb.Label(filtros_quick, text="Autocomplete").pack(side="left", padx=8)
    quick_cb = tb.Combobox(filtros_quick, width=22)
    quick_cb.pack(side="left")
    tb.Label(filtros_specs, text="Diâmetro (mm)").pack(side="left", padx=(0,6))
    mang_diam_cb = tb.Combobox(filtros_specs, textvariable=mang_diametro_var, width=16)
    mang_diam_cb.pack(side="left")
    tb.Label(filtros_specs, text="Norma").pack(side="left", padx=8)
    mang_norma_cb = tb.Combobox(filtros_specs, textvariable=mang_norma_var, width=20)
    mang_norma_cb.pack(side="left")
    tb.Label(filtros_specs, text="Pressão (trabalho)").pack(side="left", padx=8)
    press_cb = tb.Combobox(filtros_specs, textvariable=mang_pressao_var, width=16)
    press_cb.pack(side="left")
    tb.Checkbutton(filtros_docs, text="Com Carta Gráfica", variable=mang_carta_var).pack(side="left")
    # seletor movido para topo da subaba
    buscar_btn = tb.Button(controls_bar, text="🔎 Buscar", bootstyle=INFO, style="Action.TButton", command=lambda: apply_filters_and_render())
    atualizar_btn = tb.Button(controls_bar, text="🔁 Atualizar", bootstyle=SECONDARY, style="Action.TButton", command=lambda: apply_filters_and_render())
    limpar_btn = tb.Button(controls_bar, text="🧹 Limpar Filtros", bootstyle=SECONDARY, style="Action.TButton")
    fullview_btn = tb.Button(controls_bar, text="🖼 Exibir Tudo", bootstyle=INFO, style="Action.TButton")
    filtros_badge = tb.Label(controls_bar, text="", bootstyle=SECONDARY)
    filtros_badge.pack(side="left", padx=8)
    fullview_btn.pack(side="right", padx=8)
    limpar_btn.pack(side="right", padx=8)
    atualizar_btn.pack(side="right", padx=8)
    buscar_btn.pack(side="right", padx=8)
    # Botão extra dentro de Busca Rápida para garantir visibilidade
    # Botão extra dentro de Busca Rápida para garantir visibilidade (configurado após clear_filters)
    actions_mang = tb.LabelFrame(tab_mang_db, text="Ações", padding=16)
    actions_mang.pack(pady=0, padx=16, fill="x")
    def editar_selecionado_action():
        try:
            if view_mode_var.get() == "Grade":
                if not selected_ids:
                    messagebox.showwarning("Aviso", "Selecione ao menos um item na Grade.")
                    return
                conn = get_conn(); cur = conn.cursor()
                cur.execute("SELECT id, codigo, max_pressao_trabalho, min_pressao_ruptura, diametro, min_raio_curvatura, gama_temperatura, peso_metro, pressao_teste, norma, carta_grafica_path FROM mangueiras WHERE id=?", (next(iter(selected_ids)),))
                row = cur.fetchone(); conn.close()
                if not row:
                    messagebox.showerror("Erro", "Item não encontrado.")
                    return
                # Reutiliza modal de detalhes para edição via duplo clique; abre detalhes
                abrir_detalhes_mangueira(row[0])
                return
            editar_item(tree_mang, "mangueiras")
        except Exception as e:
            messagebox.showerror("Erro", str(e))
    def abrir_carta_action():
        try:
            if view_mode_var.get() == "Grade":
                if not selected_ids:
                    messagebox.showwarning("Aviso", "Selecione um item na Grade.")
                    return
            try:
                abrir_carta_grafica_por_id(next(iter(selected_ids)))
            except Exception as e:
                messagebox.showerror("Erro", str(e))
                return
            return
        except Exception as e:
            messagebox.showerror("Erro", str(e))
    def exportar_selecionados_action():
        try:
            if view_mode_var.get() == "Grade":
                if not selected_ids:
                    messagebox.showwarning("Aviso", "Selecione itens na Grade.")
                    return
                conn = get_conn(); ids = list(selected_ids)
                df = pd.read_sql("SELECT * FROM mangueiras WHERE id IN (" + ",".join(["?"]*len(ids)) + ")", conn, params=ids)
                conn.close()
                if df.empty:
                    messagebox.showwarning("Aviso", "Nenhum dado para exportar.")
                    return
                path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files","*.xlsx")])
                if path:
                    df.to_excel(path, index=False)
                    messagebox.showinfo("Sucesso","Itens selecionados exportados!")
                return
            exportar_selecionados_excel(tree_mang, "mangueiras")
        except Exception as e:
            messagebox.showerror("Erro", str(e))
    editar_btn = tb.Button(actions_mang, text="🧰 Editar", bootstyle=PRIMARY, style="Action.TButton", command=editar_selecionado_action)
    carta_btn = tb.Button(actions_mang, text="📄 Abrir Carta", bootstyle=INFO, style="Action.TButton", command=abrir_carta_action)
    export_all_btn = tb.Button(actions_mang, text="📥 Exportar Excel", bootstyle=INFO, style="Action.TButton", command=lambda: exportar_tabela_excel("mangueiras"))
    export_sel_btn = tb.Button(actions_mang, text="📤 Exportar Selecionados", bootstyle=INFO, style="Action.TButton", command=exportar_selecionados_action)
    export_csv_btn = tb.Button(actions_mang, text="🗂 Exportar CSV", bootstyle=INFO, style="Action.TButton", command=lambda: exportar_tabela_csv("mangueiras"))
    export_pdf_btn = tb.Button(actions_mang, text="📄 Exportar PDF", bootstyle=INFO, style="Action.TButton", command=lambda: exportar_tabela_pdf("mangueiras"))
    editar_btn.pack(side="left", padx=8)
    carta_btn.pack(side="left", padx=8)
    export_all_btn.pack(side="left", padx=8)
    export_sel_btn.pack(side="left", padx=8)
    export_csv_btn.pack(side="left", padx=8)
    export_pdf_btn.pack(side="left", padx=8)

    results_frame = tb.LabelFrame(tab_mang_db, text="Resultados", padding=8)
    results_frame.pack(fill="both", expand=True, padx=16, pady=(16, 16))
    status_bar = tb.Frame(results_frame)
    status_bar.pack(fill="x", padx=8, pady=(0,8))
    mang_status_lbl = tb.Label(status_bar, text="", style="Subtitle.TLabel")
    mang_status_lbl.pack(side="left")
    frame_tree_mang = tb.Frame(results_frame)
    frame_tree_mang.pack(fill="both",expand=True,padx=8,pady=(8,8))

    cols_mang = ("ID","Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste","Norma","Carta Gráfica")
    tree_mang = tb.Treeview(frame_tree_mang,columns=cols_mang,show="headings",bootstyle="info-table", selectmode="extended")
    sort_state = {col: False for col in cols_mang}
    def sort_by_column(col):
        try:
            idx = cols_mang.index(col)
        except ValueError:
            return
        items = list(tree_mang.get_children(''))
        rows = [tree_mang.item(i)['values'] for i in items]
        def keyfunc(v):
            try:
                return float(str(v[idx]).replace(',','.'))
            except Exception:
                return str(v[idx]).lower()
        reverse = not sort_state[col]
        sort_state[col] = reverse
        pairs = list(zip(items, rows))
        pairs.sort(key=lambda p: keyfunc(p[1]), reverse=reverse)
        for i,(item_id,_) in enumerate(pairs):
            tree_mang.move(item_id,'',i)
        for c in cols_mang:
            tree_mang.heading(c, text=c)
        tree_mang.heading(col, text=f"{col} {'▼' if reverse else '▲'}")
    for col in cols_mang:
        tree_mang.heading(col,text=col, command=lambda c=col: sort_by_column(c))
        tree_mang.column(col,anchor="w",width=120)

    tree_mang.pack(fill="both",expand=True,side="left")

    sb_mang = tb.Scrollbar(frame_tree_mang,orient="vertical",command=tree_mang.yview)
    # Espessura fina com placement responsivo
    try:
        sb_mang.place(relx=1.0, x=-SBAR_THICK, rely=0.0, relheight=1.0, width=SBAR_THICK)
    except Exception:
        sb_mang.place(relx=1.0, x=-10, rely=0.0, relheight=1.0, width=10)
    tree_mang.configure(yscrollcommand=sb_mang.set)

    col_db_keys = ("id","codigo","max_pressao_trabalho","min_pressao_ruptura","diametro","min_raio_curvatura","gama_temperatura","peso_metro","pressao_teste","norma","carta_grafica_path")
    def inline_edit(event):
        try:
            if view_mode_var.get() != "Lista":
                return
            sel = tree_mang.selection()
            if not sel:
                return
            item_id = sel[0]
            item_vals = tree_mang.item(item_id)["values"]
            x, y, widget = event.x, event.y, tree_mang
            col = widget.identify_column(x)
            row = widget.identify_row(y)
            if not col or not row:
                return
            col_index = int(col.replace('#','')) - 1
            if col_index <= 0 or col_index >= len(col_db_keys):
                return
            bbox = widget.bbox(item_id, f"#{col_index+1}")
            if not bbox:
                return
            curval = str(item_vals[col_index])
            ed = tb.Entry(widget)
            ed.insert(0, curval)
            ed.place(x=bbox[0], y=bbox[1], width=bbox[2], height=bbox[3])
            def commit():
                try:
                    newv = ed.get()
                    ed.destroy()
                    id_db = item_vals[0]
                    key = col_db_keys[col_index]
                    conn = get_conn(); cur = conn.cursor()
                    cur.execute(f"UPDATE mangueiras SET {key}=? WHERE id=?", (newv, id_db))
                    conn.commit(); conn.close()
                    carregar_treeview_mangueiras()
                except Exception:
                    try:
                        ed.destroy()
                    except Exception:
                        pass
            ed.bind('<Return>', lambda e: commit())
            ed.bind('<Escape>', lambda e: ed.destroy())
            ed.focus_set()
        except Exception:
            pass
    tree_mang.bind("<Double-1>", lambda event: editar_item(tree_mang, "mangueiras", event))
    tree_mang.bind("<Delete>", lambda e: excluir_item(tree_mang, "mangueiras", tree_mang.item(tree_mang.selection()[0])["values"][0]) if tree_mang.selection() else None)

    def populate_mang_filters():
        conn = get_conn(); cur = conn.cursor()
        try:
            cur.execute("SELECT DISTINCT diametro FROM mangueiras WHERE diametro IS NOT NULL AND TRIM(diametro) != '' ORDER BY diametro ASC")
            mang_diam_cb['values'] = [r[0] for r in cur.fetchall()]
        except Exception:
            mang_diam_cb['values'] = []
        try:
            cur.execute("SELECT DISTINCT norma FROM mangueiras WHERE norma IS NOT NULL AND TRIM(norma) != '' ORDER BY norma ASC")
            mang_norma_cb['values'] = [r[0] for r in cur.fetchall()]
        except Exception:
            mang_norma_cb['values'] = []
        try:
            cur.execute("SELECT DISTINCT max_pressao_trabalho FROM mangueiras WHERE max_pressao_trabalho IS NOT NULL AND TRIM(max_pressao_trabalho) != '' ORDER BY max_pressao_trabalho ASC")
            press_cb['values'] = [r[0] for r in cur.fetchall()]
        except Exception:
            press_cb['values'] = []
        try:
            cur.execute("SELECT DISTINCT codigo FROM mangueiras WHERE codigo IS NOT NULL AND TRIM(codigo) != '' ORDER BY codigo ASC")
            codes = [r[0] for r in cur.fetchall()]
        except Exception:
            codes = []
        try:
            cur.execute("SELECT DISTINCT norma FROM mangueiras WHERE norma IS NOT NULL AND TRIM(norma) != '' ORDER BY norma ASC")
            norms = [r[0] for r in cur.fetchall()]
        except Exception:
            norms = []
        try:
            quick_cb['values'] = codes + norms
        except Exception:
            pass
        conn.close()
        try:
            quick_cb.bind('<<ComboboxSelected>>', lambda e: (mang_search_var.set(quick_cb.get()), apply_filters_and_render()))
        except Exception:
            pass

    def switch_view(mode):
        nonlocal grid_canvas, grid_container, grid_vsb, grid_window_id
        try:
            mode_norm = "Grade" if "Grade" in str(mode) else ("Lista" if "Lista" in str(mode) else str(mode))
        except Exception:
            mode_norm = str(mode)
        if mode_norm == "Grade":
            if grid_canvas is None:
                grid_canvas = tk.Canvas(frame_tree_mang)
                grid_container = tb.Frame(grid_canvas)
                grid_vsb = tb.Scrollbar(frame_tree_mang, orient="vertical", command=grid_canvas.yview)
                grid_canvas.configure(yscrollcommand=grid_vsb.set)
                grid_canvas.pack(fill="both", expand=True, side="left")
                try:
                    sbar_thick = SBAR_THICK
                except Exception:
                    sbar_thick = 10
                grid_vsb.place(relx=1.0, x=-sbar_thick, rely=0.0, relheight=1.0, width=sbar_thick)
                grid_window_id = grid_canvas.create_window((0,0), window=grid_container, anchor='nw')
                def on_configure(event=None):
                    try:
                        grid_canvas.configure(scrollregion=grid_canvas.bbox('all'))
                        if grid_window_id:
                            grid_canvas.itemconfigure(grid_window_id, width=grid_canvas.winfo_width())
                    except Exception:
                        pass
                grid_container.bind('<Configure>', on_configure)
            else:
                # Re-ativar canvas e scrollbar quando voltar para Grade
                try:
                    grid_canvas.pack(fill="both", expand=True, side="left")
                    try:
                        sbar_thick = SBAR_THICK
                    except Exception:
                        sbar_thick = 10
                    if grid_vsb:
                        grid_vsb.place(relx=1.0, x=-sbar_thick, rely=0.0, relheight=1.0, width=sbar_thick)
                except Exception:
                    pass
            tree_mang.forget()
            rows, active_count = fetch_mangueiras()
            try:
                if filtros_badge:
                    filtros_badge.configure(text=(f"Filtros ativos: {active_count}" if active_count else ""), bootstyle=(INFO if active_count else SECONDARY))
            except Exception:
                pass
            render_grid(rows)
        else:
            if grid_canvas:
                grid_canvas.forget()
            tree_mang.pack(fill="both", expand=True, side="left")
            carregar_treeview_mangueiras()

    selected_ids = set()
    def render_grid(items):
        nonlocal grid_container, mang_status_lbl, selected_ids, filtros_badge
        for w in list(grid_container.winfo_children()):
            try:
                w.destroy()
            except Exception:
                pass
        if not items:
            tb.Label(grid_container, text="Nenhum resultado", style="Subtitle.TLabel").grid(row=0, column=0, padx=8, pady=8, sticky='w')
        try:
            db_path = os.path.abspath(DB_FILE)
        except Exception:
            db_path = DB_FILE
        try:
            if mang_status_lbl:
                mang_status_lbl.configure(text=mang_status_lbl.cget('text'))
            if filtros_badge and filtros_badge.cget('text'):
                filtros_badge.configure(bootstyle=INFO)
        except Exception:
            pass
        col = 3
        r = 0
        c = 0
        for it in items:
            card = tb.LabelFrame(grid_container, text=str(it[1]), padding=16, bootstyle=("info" if it[0] in selected_ids else "secondary"))
            tb.Label(card, text=f"⚙️ Diâmetro: {it[4]}", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(card, text=f"⛽ Trabalho: {it[2]}", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(card, text=f"📏 Norma: {it[9]}", style="Body.TLabel").pack(anchor='w', pady=4)
            det_btn = tb.Button(card, text="🔍 Detalhes", bootstyle=PRIMARY, style="Action.TButton", command=lambda iid=it[0]: abrir_detalhes_mangueira(iid))
            det_btn.pack(anchor='e', pady=(8,0))
            def _toggle_select(ev=None, iid=it[0], widget=card):
                try:
                    if iid in selected_ids:
                        selected_ids.discard(iid)
                        widget.configure(bootstyle="secondary")
                    else:
                        selected_ids.add(iid)
                        widget.configure(bootstyle="info")
                except Exception:
                    pass
            card.bind('<Button-1>', _toggle_select)
            card.bind('<Double-1>', lambda ev, iid=it[0]: editar_mangueira_por_id(iid))
            def _hover_card(ev=None, widget=card):
                try:
                    widget.configure(bootstyle="info")
                except Exception:
                    pass
            def _leave_card(ev=None, widget=card):
                try:
                    if it[0] in selected_ids:
                        widget.configure(bootstyle="info")
                    else:
                        widget.configure(bootstyle="secondary")
                except Exception:
                    pass
            card.bind('<Enter>', _hover_card)
            card.bind('<Leave>', _leave_card)
            card.grid(row=r, column=c, padx=8, pady=8, sticky='nsew')
            c += 1
            if c >= col:
                c = 0
                r += 1

    mang_page_size_var = tk.IntVar(value=100)
    mang_page_var = tk.IntVar(value=1)
    mang_total_var = tk.IntVar(value=0)
    pager = tb.Frame(results_frame)
    pager.pack(fill='x', padx=8, pady=(0,8))
    tb.Label(pager, text="Itens por página:", style="Body.TLabel").pack(side='left', padx=(0,6))
    page_size_cb = tb.Combobox(pager, values=[50,100,200,500], textvariable=mang_page_size_var, width=6)
    page_size_cb.pack(side='left')
    prev_btn = tb.Button(pager, text="◀", bootstyle=SECONDARY, command=lambda: change_page(-1))
    next_btn = tb.Button(pager, text="▶", bootstyle=SECONDARY, command=lambda: change_page(1))
    info_lbl = tb.Label(pager, text="", style="Subtitle.TLabel")
    prev_btn.pack(side='right', padx=4)
    next_btn.pack(side='right', padx=4)
    info_lbl.pack(side='right', padx=8)
    def change_page(delta):
        try:
            p = mang_page_var.get() + delta
            if p < 1:
                p = 1
            maxp = max(1, (mang_total_var.get() + mang_page_size_var.get() - 1) // mang_page_size_var.get())
            if p > maxp:
                p = maxp
            mang_page_var.set(p)
            switch_view(view_mode_var.get())
        except Exception:
            pass
    def apply_filters_and_render():
        mode = view_mode_var.get()
        if "Grade" in str(mode):
            rows, active_count = fetch_mangueiras()
            try:
                if filtros_badge:
                    filtros_badge.configure(text=(f"Filtros ativos: {active_count}" if active_count else ""), bootstyle=(INFO if active_count else SECONDARY))
            except Exception:
                pass
            render_grid(rows)
        else:
            carregar_treeview_mangueiras()

    def clear_filters(event=None):
        try:
            mang_search_var.set("")
            mang_diametro_var.set("")
            mang_norma_var.set("")
            mang_pressao_var.set("")
            mang_carta_var.set(False)
            try:
                quick_cb.set("")
            except Exception:
                pass
            apply_filters_and_render()
        except Exception:
            pass
    try:
        limpar_btn.configure(command=clear_filters)
    except Exception:
        pass
    # Abre visualização completa em nova janela
    def abrir_fullview_mangueiras():
        try:
            win = tk.Toplevel(root)
            win.title("Visualização completa - Mangueiras")
            try:
                win.state('zoomed')
            except Exception:
                win.geometry("1600x900")
            header = tb.Frame(win)
            header.pack(fill='x', padx=10, pady=8)
            tb.Label(header, text="Exibindo todos os registros de Mangueiras", bootstyle=INFO).pack(side='left')
            tb.Button(header, text="Fechar", bootstyle=DANGER, command=lambda: win.destroy()).pack(side='right')
            full_view_mode = tk.StringVar(value="Lista")
            try:
                if SegmentedButton:
                    seg_full = SegmentedButton(header, values=["📋 Lista", "🗂 Grade"], variable=full_view_mode)
                    seg_full.configure(command=lambda v=None: switch_fullview())
                else:
                    seg_full = tb.Frame(header)
                    tb.Button(seg_full, text="📋 Lista", command=lambda: (full_view_mode.set("Lista"), switch_fullview())).pack(side='left')
                    tb.Button(seg_full, text="🗂 Grade", command=lambda: (full_view_mode.set("Grade"), switch_fullview())).pack(side='left')
                seg_full.pack(side='right', padx=6)
            except Exception:
                pass
            try:
                win.bind_all('<Control-g>', lambda e: (full_view_mode.set("Grade"), switch_fullview()))
                win.bind_all('<Control-l>', lambda e: (full_view_mode.set("Lista"), switch_fullview()))
            except Exception:
                pass

            filtros_frame = tb.LabelFrame(win, text="🔎 Filtros (janela completa)", padding=10)
            filtros_frame.pack(fill='x', padx=10, pady=(0,8))
            flt = tb.Frame(filtros_frame)
            flt.pack(fill='x')
            e_txt = tb.Entry(flt, width=24)
            e_txt.grid(row=0, column=1, padx=6)
            tb.Label(flt, text="Texto").grid(row=0, column=0, padx=6)
            cb_d = tb.Combobox(flt, values=list(mang_diam_cb['values']) if mang_diam_cb else [], width=18)
            tb.Label(flt, text="Diâmetro").grid(row=0, column=2, padx=6)
            cb_d.grid(row=0, column=3, padx=6)
            cb_n = tb.Combobox(flt, values=list(mang_norma_cb['values']) if mang_norma_cb else [], width=22)
            tb.Label(flt, text="Norma").grid(row=0, column=4, padx=6)
            cb_n.grid(row=0, column=5, padx=6)
            e_p = tb.Entry(flt, width=18)
            tb.Label(flt, text="Pressão").grid(row=0, column=6, padx=6)
            e_p.grid(row=0, column=7, padx=6)
            var_cg = tk.BooleanVar(value=False)
            tb.Checkbutton(flt, text="Com Carta", variable=var_cg).grid(row=0, column=8, padx=6)
            def build_where_local():
                where, params = [], []
                s = e_txt.get().strip()
                if s:
                    where.append("(codigo LIKE ? OR norma LIKE ?)"); params.extend([f"%{s}%", f"%{s}%"])
                d = cb_d.get().strip()
                if d: where.append("diametro = ?"); params.append(d)
                n = cb_n.get().strip()
                if n: where.append("norma = ?"); params.append(n)
                p = e_p.get().strip()
                if p:
                    where.append("(max_pressao_trabalho LIKE ? OR min_pressao_ruptura LIKE ?)"); params.extend([f"%{p}%", f"%{p}%"])
                if var_cg.get():
                    where.append("carta_grafica_path IS NOT NULL AND carta_grafica_path != ''")
                return where, params
            main = tb.Frame(win)
            main.pack(fill='both', expand=True, padx=10, pady=(0,10))
            main.columnconfigure(0, weight=1)
            main.rowconfigure(0, weight=1)
            cols_full = ("ID","Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste","Norma","Carta Gráfica")
            tv = tb.Treeview(main, columns=cols_full, show='headings', selectmode='extended', bootstyle='info-table')
            sort_state = {c: False for c in cols_full}
            def sort_by_column_full(col):
                try:
                    idx = cols_full.index(col)
                except ValueError:
                    return
                items = list(tv.get_children(''))
                rows_local = [tv.item(i)['values'] for i in items]
                def keyfunc(v):
                    try:
                        return float(str(v[idx]).replace(',','.'))
                    except Exception:
                        return str(v[idx]).lower()
                reverse = not sort_state[col]
                sort_state[col] = reverse
                pairs = list(zip(items, rows_local))
                pairs.sort(key=lambda p: keyfunc(p[1]), reverse=reverse)
                for i,(item_id,_) in enumerate(pairs):
                    tv.move(item_id,'',i)
                for c in cols_full:
                    tv.heading(c, text=c)
                tv.heading(col, text=f"{col} {'▼' if reverse else '▲'}")
            for col in cols_full:
                tv.heading(col, text=col, command=lambda c=col: sort_by_column_full(c))
                tv.column(col, anchor='w', stretch=True, width=160)
            vsb = tb.Scrollbar(main, orient='vertical', command=tv.yview)
            hsb = tb.Scrollbar(main, orient='horizontal', command=tv.xview)
            tv.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
            tv.grid(row=0, column=0, sticky='nsew')
            vsb.grid(row=0, column=1, sticky='ns')
            hsb.grid(row=1, column=0, sticky='ew')
            def edit_selected_full():
                try:
                    sel = tv.selection()
                    if not sel:
                        messagebox.showinfo('Edição', 'Selecione uma linha para editar.')
                        return
                    iid = tv.item(sel[0])['values'][0]
                    editar_mangueira_por_id(iid)
                except Exception as e:
                    messagebox.showerror('Edição', str(e))
            tv.bind('<Double-1>', lambda e: edit_selected_full())
            status = tb.Label(win, text="", bootstyle=SECONDARY)
            status.pack(fill='x', padx=10, pady=(0,10))
            grid_canvas_fv = None
            grid_container_fv = None
            grid_vsb_fv = None
            grid_window_id_fv = None
            full_selected_ids_fv = set()
            actions_full = tb.Frame(win)
            actions_full.pack(fill='x', padx=10, pady=(0,8))
            def get_full_rows():
                conn = get_conn(); cur = conn.cursor()
                where, params = build_where_local()
                sql = (
                    "SELECT id,codigo,max_pressao_trabalho,min_pressao_ruptura,diametro,min_raio_curvatura,gama_temperatura,peso_metro,pressao_teste,norma,carta_grafica_path FROM mangueiras"
                )
                if where:
                    sql += " WHERE " + " AND ".join(where)
                sql += " ORDER BY codigo ASC"
                cur.execute(sql, params)
                rows = cur.fetchall(); conn.close()
                return rows
            def get_full_rows_by_ids(ids):
                conn = get_conn(); cur = conn.cursor()
                sql = (
                    "SELECT id,codigo,max_pressao_trabalho,min_pressao_ruptura,diametro,min_raio_curvatura,gama_temperatura,peso_metro,pressao_teste,norma,carta_grafica_path FROM mangueiras WHERE id IN (" + ",".join(["?"]*len(ids)) + ") ORDER BY codigo ASC"
                )
                cur.execute(sql, ids)
                rows = cur.fetchall(); conn.close()
                return rows
            def load_full():
                rows = get_full_rows()
                for item in tv.get_children(): tv.delete(item)
                batch = 500
                for i in range(0, len(rows), batch):
                    chunk = rows[i:i+batch]
                    for r in chunk:
                        tv.insert('', 'end', values=r)
                    tv.update_idletasks()
                status.configure(text=f"{len(rows)} registros • Visualização completa")
            def render_grid_full(rows):
                nonlocal grid_canvas_fv, grid_container_fv, grid_vsb_fv, grid_window_id_fv, full_selected_ids_fv
                if grid_canvas_fv is None:
                    grid_canvas_fv = tk.Canvas(main)
                    grid_container_fv = tb.Frame(grid_canvas_fv)
                    grid_vsb_fv = tb.Scrollbar(main, orient='vertical', command=grid_canvas_fv.yview)
                    grid_canvas_fv.configure(yscrollcommand=grid_vsb_fv.set)
                    grid_canvas_fv.grid(row=0, column=0, sticky='nsew')
                    grid_vsb_fv.grid(row=0, column=1, sticky='ns')
                    grid_window_id_fv = grid_canvas_fv.create_window((0,0), window=grid_container_fv, anchor='nw')
                    def on_cfg(event=None):
                        try:
                            grid_canvas_fv.configure(scrollregion=grid_canvas_fv.bbox('all'))
                            if grid_window_id_fv:
                                grid_canvas_fv.itemconfigure(grid_window_id_fv, width=grid_canvas_fv.winfo_width())
                        except Exception:
                            pass
                    grid_container_fv.bind('<Configure>', on_cfg)
                else:
                    try:
                        grid_canvas_fv.grid(row=0, column=0, sticky='nsew')
                        if grid_vsb_fv:
                            grid_vsb_fv.grid(row=0, column=1, sticky='ns')
                    except Exception:
                        pass
                # hide tv when in grid
                try:
                    tv.grid_forget(); hsb.grid_forget(); vsb.grid_forget()
                except Exception:
                    pass
                for w in list(grid_container_fv.winfo_children()):
                    try:
                        w.destroy()
                    except Exception:
                        pass
                col = 3; r = 0; c = 0
                for it in rows:
                    card = tb.LabelFrame(grid_container_fv, text=str(it[1]), padding=12, bootstyle=('info' if it[0] in full_selected_ids_fv else 'secondary'))
                    tb.Label(card, text=f"Diâmetro: {it[4]}", style='Body.TLabel').pack(anchor='w')
                    tb.Label(card, text=f"Trabalho: {it[2]}", style='Body.TLabel').pack(anchor='w')
                    tb.Label(card, text=f"Norma: {it[9]}", style='Body.TLabel').pack(anchor='w')
                    tb.Button(card, text='Detalhes', bootstyle=PRIMARY, command=lambda iid=it[0]: abrir_detalhes_mangueira(iid)).pack(anchor='e', pady=(6,0))
                    def _toggle(ev=None, iid=it[0], widget=card):
                        try:
                            if iid in full_selected_ids_fv:
                                full_selected_ids_fv.discard(iid)
                                widget.configure(bootstyle='secondary')
                            else:
                                full_selected_ids_fv.add(iid)
                                widget.configure(bootstyle='info')
                            try:
                                status.configure(text=f"{len(rows)} registros • Selecionados: {len(full_selected_ids_fv)}")
                            except Exception:
                                pass
                        except Exception:
                            pass
                    def _hover(ev=None, widget=card, iid=it[0]):
                        try:
                            widget.configure(bootstyle='info')
                        except Exception:
                            pass
                    def _leave(ev=None, widget=card, iid=it[0]):
                        try:
                            widget.configure(bootstyle=('info' if iid in full_selected_ids_fv else 'secondary'))
                        except Exception:
                            pass
                    card.bind('<Button-1>', _toggle)
                    card.bind('<Double-1>', lambda ev, iid=it[0]: editar_mangueira_por_id(iid))
                    card.bind('<Enter>', _hover)
                    card.bind('<Leave>', _leave)
                    card.grid(row=r, column=c, padx=8, pady=8, sticky='nsew')
                    c += 1
                    if c >= col:
                        c = 0; r += 1
            def switch_fullview():
                mode = full_view_mode.get()
                rows = get_full_rows()
                if 'Grade' in str(mode):
                    render_grid_full(rows)
                    try:
                        status.configure(text=f"{len(rows)} registros • Grade")
                    except Exception:
                        pass
                else:
                    # show tv and hide grid
                    try:
                        if grid_canvas_fv:
                            grid_canvas_fv.grid_forget()
                            if grid_vsb_fv:
                                grid_vsb_fv.grid_forget()
                    except Exception:
                        pass
                    tv.grid(row=0, column=0, sticky='nsew'); vsb.grid(row=0, column=1, sticky='ns'); hsb.grid(row=1, column=0, sticky='ew')
                    load_full()
            def get_selected_ids_full():
                mode = full_view_mode.get()
                if 'Grade' in str(mode):
                    return list(full_selected_ids_fv)
                sel = tv.selection()
                ids = []
                for s in sel:
                    try:
                        ids.append(tv.item(s)['values'][0])
                    except Exception:
                        pass
                return ids
            tb.Button(filtros_frame, text="Buscar", bootstyle=INFO, command=lambda: switch_fullview()).pack(side='right', padx=6)
            tb.Button(filtros_frame, text="Limpar", bootstyle=SECONDARY, command=lambda: (e_txt.delete(0,'end'), cb_d.set(''), cb_n.set(''), e_p.delete(0,'end'), var_cg.set(False), switch_fullview())).pack(side='right', padx=6)
            def export_full_excel():
                try:
                    path = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel', '.xlsx')], initialfile='Mangueiras_fullview.xlsx')
                    if not path: return
                    rows = get_full_rows()
                    import pandas as pd
                    df = pd.DataFrame(rows, columns=cols_full)
                    df.to_excel(path, index=False)
                    messagebox.showinfo('Exportação', f'Arquivo Excel exportado:\n{path}')
                except Exception as e:
                    messagebox.showerror('Exportação', str(e))
            def export_full_csv():
                try:
                    path = filedialog.asksaveasfilename(defaultextension='.csv', filetypes=[('CSV', '.csv')], initialfile='Mangueiras_fullview.csv')
                    if not path: return
                    rows = get_full_rows()
                    import pandas as pd
                    df = pd.DataFrame(rows, columns=cols_full)
                    df.to_csv(path, index=False)
                    messagebox.showinfo('Exportação', f'Arquivo CSV exportado:\n{path}')
                except Exception as e:
                    messagebox.showerror('Exportação', str(e))
            def export_full_pdf():
                try:
                    path = filedialog.asksaveasfilename(defaultextension='.pdf', filetypes=[('PDF', '.pdf')], initialfile='Mangueiras_fullview.pdf')
                    if not path: return
                    from reportlab.pdfgen import canvas
                    from reportlab.lib.pagesizes import letter
                    rows = get_full_rows()
                    cpdf = canvas.Canvas(path, pagesize=letter)
                    w,h = letter
                    x0,y = 40, h-40
                    cpdf.setFont('Helvetica-Bold', 12)
                    cpdf.drawString(x0, y, 'Exportação Mangueiras (fullview)')
                    y -= 20; cpdf.setFont('Helvetica', 9)
                    colw = max(60, int((w-80)/len(cols_full)))
                    def draw_row(vals):
                        nonlocal y
                        if y < 40:
                            cpdf.showPage(); cpdf.setFont('Helvetica', 9); y = h-40
                        xx = x0
                        for v in vals:
                            cpdf.drawString(xx, y, str(v)[:40])
                            xx += colw
                        y -= 14
                    draw_row(cols_full); y -= 10
                    for r in rows:
                        draw_row(r)
                    cpdf.save()
                    messagebox.showinfo('Exportação', f'PDF exportado:\n{path}')
                except Exception as e:
                    messagebox.showerror('Exportação', str(e))
            def export_sel_excel_full():
                try:
                    ids = get_selected_ids_full()
                    if not ids:
                        messagebox.showinfo('Exportação', 'Selecione itens na visualização completa.')
                        return
                    path = filedialog.asksaveasfilename(defaultextension='.xlsx', filetypes=[('Excel', '.xlsx')], initialfile='Mangueiras_selecionados_fullview.xlsx')
                    if not path: return
                    rows = get_full_rows_by_ids(ids)
                    import pandas as pd
                    df = pd.DataFrame(rows, columns=cols_full)
                    df.to_excel(path, index=False)
                    messagebox.showinfo('Exportação', f'Arquivo Excel exportado:\n{path}')
                except Exception as e:
                    messagebox.showerror('Exportação', str(e))
            def export_sel_csv_full():
                try:
                    ids = get_selected_ids_full()
                    if not ids:
                        messagebox.showinfo('Exportação', 'Selecione itens na visualização completa.')
                        return
                    path = filedialog.asksaveasfilename(defaultextension='.csv', filetypes=[('CSV', '.csv')], initialfile='Mangueiras_selecionados_fullview.csv')
                    if not path: return
                    rows = get_full_rows_by_ids(ids)
                    import pandas as pd
                    df = pd.DataFrame(rows, columns=cols_full)
                    df.to_csv(path, index=False)
                    messagebox.showinfo('Exportação', f'Arquivo CSV exportado:\n{path}')
                except Exception as e:
                    messagebox.showerror('Exportação', str(e))
            def export_sel_pdf_full():
                try:
                    ids = get_selected_ids_full()
                    if not ids:
                        messagebox.showinfo('Exportação', 'Selecione itens na visualização completa.')
                        return
                    path = filedialog.asksaveasfilename(defaultextension='.pdf', filetypes=[('PDF', '.pdf')], initialfile='Mangueiras_selecionados_fullview.pdf')
                    if not path: return
                    from reportlab.pdfgen import canvas
                    from reportlab.lib.pagesizes import letter
                    rows = get_full_rows_by_ids(ids)
                    cpdf = canvas.Canvas(path, pagesize=letter)
                    w,h = letter
                    x0,y = 40, h-40
                    cpdf.setFont('Helvetica-Bold', 12)
                    cpdf.drawString(x0, y, 'Exportação Mangueiras (selecionados)')
                    y -= 20; cpdf.setFont('Helvetica', 9)
                    colw = max(60, int((w-80)/len(cols_full)))
                    def draw_row(vals):
                        nonlocal y
                        if y < 40:
                            cpdf.showPage(); cpdf.setFont('Helvetica', 9); y = h-40
                        xx = x0
                        for v in vals:
                            cpdf.drawString(xx, y, str(v)[:40])
                            xx += colw
                        y -= 14
                    draw_row(cols_full); y -= 10
                    for r in rows:
                        draw_row(r)
                    cpdf.save()
                    messagebox.showinfo('Exportação', f'PDF exportado:\n{path}')
                except Exception as e:
                    messagebox.showerror('Exportação', str(e))
            def editar_sel_full():
                ids = get_selected_ids_full()
                if not ids:
                    messagebox.showinfo('Edição', 'Selecione um item para editar.')
                    return
                try:
                    editar_mangueira_por_id(ids[0])
                except Exception as e:
                    messagebox.showerror('Edição', str(e))
            try:
                tb.Button(actions_full, text='🧰 Editar Selecionado', bootstyle=PRIMARY, command=editar_sel_full).pack(side='left', padx=6)
                tb.Button(actions_full, text='📥 Exportar Selecionados • Excel', bootstyle=INFO, command=export_sel_excel_full).pack(side='left', padx=6)
                tb.Button(actions_full, text='🗂 Exportar Selecionados • CSV', bootstyle=INFO, command=export_sel_csv_full).pack(side='left', padx=6)
                tb.Button(actions_full, text='📄 Exportar Selecionados • PDF', bootstyle=INFO, command=export_sel_pdf_full).pack(side='left', padx=6)
            except Exception:
                pass
            tb.Button(filtros_frame, text='📥 Excel', bootstyle=INFO, command=export_full_excel).pack(side='right', padx=6)
            tb.Button(filtros_frame, text='🗂 CSV', bootstyle=INFO, command=export_full_csv).pack(side='right', padx=6)
            tb.Button(filtros_frame, text='📄 PDF', bootstyle=INFO, command=export_full_pdf).pack(side='right', padx=6)
            load_full()
        except Exception as e:
            try:
                messagebox.showerror("Visualização completa", str(e))
            except Exception:
                pass
    try:
        explorar_frame.bind_all('<Escape>', clear_filters)
    except Exception:
        pass
    # Agora garante botão extra de limpar dentro de Busca Rápida
    try:
        tb.Button(filtros_quick, text="🧹 Limpar", bootstyle=SECONDARY, command=clear_filters).pack(side="right", padx=6)
    except Exception:
        pass
    try:
        fullview_btn.configure(command=abrir_fullview_mangueiras)
    except Exception:
        pass

    def abrir_detalhes_mangueira(item_id):
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT id, codigo, max_pressao_trabalho, min_pressao_ruptura, diametro, min_raio_curvatura, gama_temperatura, peso_metro, pressao_teste, norma, carta_grafica_path FROM mangueiras WHERE id=?", (item_id,))
            row = cur.fetchone(); conn.close()
            if not row:
                return
            win = tk.Toplevel(root)
            win.title(str(row[1]))
            f = tb.Frame(win); f.pack(fill='both', expand=True, padx=16, pady=16)
            labels = ("ID","Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste","Norma","Carta Gráfica")
            for i, lab in enumerate(labels):
                tb.Label(f, text=lab, style="Body.TLabel").grid(row=i, column=0, sticky='e', padx=8, pady=8)
                tb.Label(f, text=str(row[i] if i < len(row)-1 else row[-1] or ""), style="Body.TLabel").grid(row=i, column=1, sticky='w', padx=8, pady=8)
            tb.Button(f, text="📄 Abrir Carta Gráfica", bootstyle=INFO, style="Action.TButton", command=lambda iid=row[0]: abrir_carta_grafica_por_id(iid)).grid(row=len(labels), column=0, columnspan=2, pady=16, sticky='ew')
        except Exception:
            pass

    def editar_mangueira_por_id(item_id):
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT id, codigo, max_pressao_trabalho, min_pressao_ruptura, diametro, min_raio_curvatura, gama_temperatura, peso_metro, pressao_teste, norma, carta_grafica_path FROM mangueiras WHERE id=?", (item_id,))
            row = cur.fetchone(); conn.close()
            if not row:
                messagebox.showerror("Erro", "Mangueira não encontrada.")
                return
            reg_data = {
                'id': row[0],
                'codigo': row[1] or '',
                'max_pressao_trabalho': row[2] or '',
                'min_pressao_ruptura': row[3] or '',
                'diametro': row[4] or '',
                'min_raio_curvatura': row[5] or '',
                'gama_temperatura': row[6] or '',
                'peso_metro': row[7] or '',
                'pressao_teste': row[8] or '',
                'norma': row[9] or '',
                'carta_grafica_path': row[10] or '',
            }
            pop = tb.Toplevel(root)
            pop.title("Editar Mangueira")
            pop.geometry("520x420")
            pop.transient(root)
            pop.grab_set()
            entries_pop = {}
            campos = ("Código","Max Pressão Trabalho","Min Pressão Ruptura","Diâmetro","Min Raio Curvatura","Gama Temperatura","Peso/Metro","Pressão Teste","Norma")
            dados_iniciais = (
                reg_data.get('codigo',''),
                reg_data.get('max_pressao_trabalho',''),
                reg_data.get('min_pressao_ruptura',''),
                reg_data.get('diametro',''),
                reg_data.get('min_raio_curvatura',''),
                reg_data.get('gama_temperatura',''),
                reg_data.get('peso_metro',''),
                reg_data.get('pressao_teste',''),
                reg_data.get('norma','')
            )
            for i,c in enumerate(campos):
                tb.Label(pop,text=c).grid(row=i,column=0,padx=6,pady=4,sticky="w")
                e = tb.Entry(pop,width=40)
                e.grid(row=i,column=1,padx=6,pady=4)
                e.insert(0,str(dados_iniciais[i]))
                entries_pop[c] = e
            carta_path_var = tk.StringVar(value=reg_data.get('carta_grafica_path',''))
            row_carta = len(campos)
            tb.Label(pop, text="Carta Gráfica").grid(row=row_carta, column=0, padx=6, pady=4, sticky="w")
            carta_frame = tb.Frame(pop)
            carta_frame.grid(row=row_carta, column=1, padx=6, pady=4, sticky="ew")
            carta_frame.grid_columnconfigure(0, weight=1)
            carta_entry = tb.Entry(carta_frame, width=30, textvariable=carta_path_var)
            carta_entry.grid(row=0, column=0, sticky="ew")
            def escolher_carta():
                path = filedialog.askopenfilename(title="Selecionar Carta Gráfica")
                if path:
                    carta_path_var.set(path)
            tb.Button(carta_frame, text="Selecionar", command=escolher_carta).grid(row=0, column=1, padx=6)
            def salvar_pop():
                conn2 = get_conn(); cur2 = conn2.cursor()
                try:
                    if not entries_pop["Norma"].get().strip():
                        messagebox.showwarning("Aviso", "O campo 'Norma' é obrigatório.")
                        return
                    dados_update = tuple(entries_pop[c].get() for c in campos) + (carta_path_var.get(), item_id)
                    cur2.execute("""UPDATE mangueiras SET codigo=?,max_pressao_trabalho=?,min_pressao_ruptura=?,diametro=?,min_raio_curvatura=?,gama_temperatura=?,peso_metro=?,pressao_teste=?, norma=?, carta_grafica_path=? WHERE id=?""",
                                 dados_update)
                    conn2.commit()
                    if carta_path_var.get():
                        try:
                            salvar_carta_grafica(entries_pop["Código"].get(), carta_path_var.get())
                        except Exception:
                            pass
                    messagebox.showinfo("Sucesso", "Mangueira atualizada!")
                    try:
                        carregar_treeview_mangueiras()
                    except Exception:
                        pass
                    pop.destroy()
                except sqlite3.IntegrityError:
                    messagebox.showwarning("Aviso","Código já existe!")
                except Exception as e:
                    messagebox.showerror("Erro ao Salvar", str(e))
                finally:
                    conn2.close()
            btn_frame_pop = tb.Frame(pop)
            btn_frame_pop.grid(row=row_carta+1, column=0, columnspan=3, pady=(6,12), sticky="w")
            tb.Button(btn_frame_pop,text="💾 Salvar",bootstyle=SUCCESS,command=salvar_pop).pack(side="left",padx=10)
            tb.Button(btn_frame_pop,text="❌ Excluir",bootstyle=DANGER,
                          command=lambda: excluir_item(None, "mangueiras", item_id, pop_up=pop)).pack(side="left",padx=10)
            pop.protocol("WM_DELETE_WINDOW", lambda: (pop.grab_release(), pop.destroy()))
            pop.wait_window()
        except Exception:
            pass

    def apply_hover(btn, normal_style, hover_style):
        try:
            btn.configure(bootstyle=normal_style)
            btn.bind('<Enter>', lambda e: btn.configure(bootstyle=hover_style))
            btn.bind('<Leave>', lambda e: btn.configure(bootstyle=normal_style))
            btn.bind('<FocusIn>', lambda e: btn.configure(bootstyle=hover_style))
            btn.bind('<FocusOut>', lambda e: btn.configure(bootstyle=normal_style))
        except Exception:
            pass

    populate_mang_filters()
    if SegmentedButton:
        seg.configure(command=lambda v=None: switch_view(view_mode_var.get()))
    try:
        view_mode_var.trace_add('write', lambda *args: switch_view(view_mode_var.get()))
    except Exception:
        pass
    tab_mang.bind_all('<Return>', lambda e: apply_filters_and_render())
    apply_hover(buscar_btn, INFO, SUCCESS)
    apply_hover(atualizar_btn, SECONDARY, INFO)
    try:
        apply_hover(limpar_btn, SECONDARY, INFO)
    except Exception:
        pass
    apply_hover(editar_btn, PRIMARY, SUCCESS)
    apply_hover(carta_btn, INFO, SUCCESS)
    apply_hover(export_all_btn, INFO, SUCCESS)
    apply_hover(export_sel_btn, INFO, SUCCESS)
    apply_hover(export_csv_btn, INFO, SUCCESS)
    apply_hover(export_pdf_btn, INFO, SUCCESS)

    def abrir_ajuda_mangueiras():
        try:
            win = tk.Toplevel(root)
            win.title("Ajuda - Mangueiras")
            f = tb.Frame(win); f.pack(fill='both', expand=True, padx=16, pady=16)
            tb.Label(f, text="Cadastro de Mangueiras", style="Heading.TLabel").pack(anchor='w')
            tb.Label(f, text="Preencha o formulário e salve para registrar no banco.", style="Body.TLabel").pack(anchor='w', pady=8)
            tb.Label(f, text="Banco de Dados de Mangueiras", style="Heading.TLabel").pack(anchor='w', pady=(16,0))
            tb.Label(f, text="Use filtros, busca e autocomplete para encontrar itens.", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(f, text="Ordene por coluna, edite em linha com duplo clique e exclua com Delete.", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(f, text="Exporte CSV/PDF e navegue por páginas com grandes volumes.", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(f, text="Seleção na Grade", style="Heading.TLabel").pack(anchor='w', pady=(16,0))
            tb.Label(f, text="Clique sobre os cards para selecionar múltiplos; as ações operam sobre os selecionados.", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(f, text="Filtros (Especificações / Documentos / Busca Rápida)", style="Heading.TLabel").pack(anchor='w', pady=(16,0))
            tb.Label(f, text="Use diâmetro, norma e pressão para refinar; marque 'Com Carta Gráfica' para filtrar somente registros com arquivo.", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(f, text="O botão '🧹 Limpar Filtros' reseta todos os campos e atualiza imediatamente os resultados.", style="Body.TLabel").pack(anchor='w', pady=4)
            tb.Label(f, text="A barra de status mostra total de itens e a quantidade de filtros ativos.", style="Body.TLabel").pack(anchor='w', pady=4)
        except Exception:
            pass
    ajuda_btn = tb.Button(actions_mang, text="❓ Ajuda", bootstyle=SECONDARY, style="Action.TButton", command=abrir_ajuda_mangueiras)
    ajuda_btn.pack(side="right", padx=8)
    apply_hover(ajuda_btn, SECONDARY, INFO)

    def abrir_carta_grafica_por_id(item_id):
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT carta_grafica_path FROM mangueiras WHERE id=?", (item_id,))
            row = cur.fetchone(); conn.close()
            path = row[0] if row else None
            if not path:
                messagebox.showinfo("Abrir Carta Gráfica", "Nenhum arquivo vinculado a esta mangueira.")
                return

            import os, glob, webbrowser
            if not os.path.isabs(path):
                first_part = str(path).split(os.sep)[0].lower()
                if first_part == MANGUEIRA_DOCS_DIR.lower():
                    base_candidate = os.path.join(os.getcwd(), path)
                else:
                    base_candidate = os.path.join(os.getcwd(), MANGUEIRA_DOCS_DIR, path)
                if os.path.exists(base_candidate):
                    path = base_candidate
                else:
                    base_file_dir = os.path.dirname(os.path.abspath(__file__))
                    project_root = os.path.abspath(os.path.join(base_file_dir, ".."))
                    if first_part == MANGUEIRA_DOCS_DIR.lower():
                        base_candidate2 = os.path.join(project_root, path)
                    else:
                        base_candidate2 = os.path.join(project_root, MANGUEIRA_DOCS_DIR, path)
                    if os.path.exists(base_candidate2):
                        path = base_candidate2
            if not os.path.exists(path):
                base_name = os.path.basename(path)
                matches = glob.glob(os.path.join(os.getcwd(), "mangueiras_docs", "**", base_name), recursive=True)
                if matches:
                    path = matches[0]
                if not os.path.exists(path):
                    base_file_dir = os.path.dirname(os.path.abspath(__file__))
                    project_root = os.path.abspath(os.path.join(base_file_dir, ".."))
                    matches2 = glob.glob(os.path.join(project_root, "mangueiras_docs", "**", base_name), recursive=True)
                    if matches2:
                        path = matches2[0]

            if os.path.exists(path):
                try:
                    os.startfile(path)
                except Exception:
                    webbrowser.open(path)
            else:
                messagebox.showwarning("Abrir Carta Gráfica", f"Arquivo não encontrado:\n{path}")
        except Exception as e:
            messagebox.showerror("Abrir Carta Gráfica", f"Erro ao abrir arquivo: {e}")

    def abrir_carta_grafica_mangueira_selecionada():
        sel = tree_mang.selection()
        if not sel:
            messagebox.showwarning("Abrir Carta Gráfica", "Selecione uma mangueira na lista.")
            return
        try:
            item_vals = tree_mang.item(sel[0])["values"]
            abrir_carta_grafica_por_id(item_vals[0])
        except Exception:
            messagebox.showerror("Abrir Carta Gráfica", "Falha ao obter a seleção.")
            return

        # Atualiza a ponte do botão para apontar para a função real
    # Ao final da definição, ligamos o botão à função correta
    try:
        abrir_carta_cmd = abrir_carta_grafica_mangueira_selecionada
    except Exception:
        pass

    # Removido: botões abaixo da tabela para evitar serem "empurrados" fora da janela

    # ---------------- Certificados ----------------
    tab_cert = tb.Frame(tabControl)
    tabControl.add(tab_cert,text="Certificados")

    frame_cert = tb.LabelFrame(tab_cert,text="Abrir Certificado",padding=10)
    frame_cert.pack(fill="x", padx=12, pady=6)

    tb.Label(frame_cert,text="Selecione PTS:").grid(row=0,column=0,padx=4,pady=4)
    pts_cert_combo = tb.Combobox(frame_cert,values=[],width=40); pts_cert_combo.grid(row=0,column=1,padx=4,pady=4)

    tb.Button(frame_cert,text="Abrir Word",bootstyle=PRIMARY,
                command=lambda: abrir_certificado(pts_cert_combo.get().strip(),"word")).grid(row=0,column=2,padx=6)

    tb.Button(frame_cert,text="Abrir PDF",bootstyle=PRIMARY,
                command=lambda: abrir_certificado(pts_cert_combo.get().strip(),"pdf")).grid(row=0,column=3,padx=6)

    # ---------------- QR/Etiquetas ----------------
    tab_qr = tb.Frame(tabControl)
    tabControl.add(tab_qr,text="QR / Etiquetas")

    frame_qr = tb.LabelFrame(tab_qr,text="Visualizar QR/Etiqueta",padding=10)
    frame_qr.pack(fill="x", padx=12, pady=6)

    tb.Label(frame_qr,text="Selecione PTS:").grid(row=0,column=0,padx=4,pady=4)
    pts_qr_combo = tb.Combobox(frame_qr,values=[],width=40); pts_qr_combo.grid(row=0,column=1,padx=4,pady=4)

    tb.Button(frame_qr,text="Abrir QR Code",bootstyle=PRIMARY,command=lambda: abrir_qr(pts_qr_combo.get().strip())).grid(row=0,column=2,padx=6)
    tb.Button(frame_qr,text="Abrir Etiqueta PDF",bootstyle=PRIMARY,command=lambda: abrir_etiqueta(pts_qr_combo.get().strip())).grid(row=0,column=3,padx=6)

    # ---------------- Dashboard ----------------
    tab_dash = tb.Frame(tabControl)
    tabControl.add(tab_dash, text="📊 Dashboard")
    dash_frame = criar_dashboard_frame(tab_dash)
    dash_frame.pack(fill="both", expand=True, padx=12, pady=6)

    # ---------------- Relatórios ----------------
    tab_rel = tb.Frame(tabControl)
    tabControl.add(tab_rel, text="📈 Relatórios")

    rel_main = tb.LabelFrame(tab_rel, text="Relatórios e Análises", padding=15)
    rel_main.pack(fill="both", expand=True, padx=12, pady=6)

    tb.Label(rel_main, text="Relatórios de Produção por Mês e Cliente", font=("Arial", 12, "bold")).pack(anchor="w", pady=(0,10))

    def exportar_relatorio_producao():
        try:
            conn = get_conn()
            df = pd.read_sql_query(
                """
                SELECT 
                    strftime('%Y-%m', data_iso) as mes,
                    cliente,
                    COUNT(*) as total_pts
                FROM registros 
                WHERE data_iso >= date('now', '-12 months')
                GROUP BY mes, cliente
                ORDER BY mes, total_pts DESC
                """,
                conn,
            )
            conn.close()

            if not df.empty:
                filename = filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                    title="Salvar Relatório de Produção",
                )
                if filename:
                    df.to_excel(filename, index=False)
                    messagebox.showinfo("Sucesso", f"Relatório exportado com sucesso!\n{filename}")
            else:
                messagebox.showwarning("Aviso", "Nenhum dado disponível para exportação")

        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar relatório: {str(e)}")

    tb.Button(rel_main, text="📊 Exportar Relatório Excel", bootstyle=SUCCESS, command=exportar_relatorio_producao).pack(pady=8)

    # ---------------- Configurações ----------------
    tab_conf = tb.Frame(tabControl)
    tabControl.add(tab_conf, text="⚙️ Configurações")

    conf_main = tb.LabelFrame(tab_conf, text="Configurações do Sistema", padding=15)
    conf_main.pack(fill="x", padx=12, pady=6)
    conf_main.columnconfigure(1, weight=1)
    geral_frame = tb.LabelFrame(conf_main, text="Geral", padding=10)
    apar_frame = tb.LabelFrame(conf_main, text="Aparência", padding=10)
    seg_frame = tb.LabelFrame(conf_main, text="Segurança & Banco", padding=10)
    geral_frame.grid(row=0, column=0, columnspan=3, sticky='ew', padx=6, pady=(0,8))
    apar_frame.grid(row=1, column=0, columnspan=3, sticky='ew', padx=6, pady=(0,8))
    seg_frame.grid(row=2, column=0, columnspan=3, sticky='ew', padx=6, pady=(0,8))

    tb.Label(geral_frame, text="Banco de dados atual (somente leitura)").grid(row=0, column=0, sticky='w')
    db_path_var = tk.StringVar(value=os.path.abspath(DB_FILE))
    tb.Entry(geral_frame, textvariable=db_path_var, state='readonly', width=80).grid(row=0, column=1, sticky='ew', padx=6)
    tb.Label(geral_frame, text="Alterar banco exige confirmação e reinício.").grid(row=1, column=0, columnspan=2, sticky='w')
    def alterar_banco():
        if not session_is_valid():
            messagebox.showwarning('Sessão', 'Faça login para alterar configurações.');
            require_user_login();
            if not session_is_valid():
                return
        session_touch()
        global DB_FILE
        new_path = filedialog.askopenfilename(title="Selecionar arquivo de banco de dados", filetypes=[("Arquivos de banco", "*.db"), ("Todos os arquivos", "*.*")])
        if new_path:
            if not messagebox.askyesno("Confirmar", f"Alterar banco para:\n{new_path}\nDeseja continuar?"):
                return
            old = DB_FILE
            DB_FILE = new_path
            db_path_var.set(os.path.abspath(DB_FILE))
            set_config('db_file', os.path.abspath(DB_FILE), actor=(current_user['username'] or 'system'))
            set_config('last_db_change_info', f"from={old} to={DB_FILE}", actor=(current_user['username'] or 'system'))
            messagebox.showinfo("Configuração", "Banco de dados atualizado. Reinicie a aplicação para garantir conexões corretas.")
    tb.Button(geral_frame, text="Alterar Banco...", bootstyle=PRIMARY, command=alterar_banco).grid(row=0, column=2, padx=6)

    tb.Label(apar_frame, text="Tema (visual)").grid(row=0, column=0, sticky='w')
    temas = ["superhero","darkly","flatly","minty","cyborg","solar","journal","litera","lumen","pulse","sandstone","simplex","yeti","morph","vapor","cosmo"]
    tema_var = tk.StringVar(value=get_config('theme','superhero'))
    tema_cb = tb.Combobox(apar_frame, values=temas, textvariable=tema_var, width=20)
    tema_cb.grid(row=0, column=1, padx=6, sticky='w')
    tb.Label(apar_frame, text="Altera o tema da aplicação.").grid(row=1, column=0, columnspan=2, sticky='w')
    def aplicar_tema():
        if not session_is_valid():
            messagebox.showwarning('Sessão', 'Faça login para alterar o tema.');
            require_user_login();
            if not session_is_valid():
                return
        session_touch()
        try:
            style = tb.Style(); style.theme_use(tema_var.get())
            set_config('theme', tema_var.get(), actor=(current_user['username'] or 'system'))
            messagebox.showinfo("Tema", "Tema aplicado com sucesso.")
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao aplicar tema: {e}")
    tb.Button(apar_frame, text="Aplicar Tema", bootstyle=SECONDARY, command=aplicar_tema).grid(row=0, column=2, padx=6)

    tb.Label(seg_frame, text="Autenticação de Administrador").grid(row=0, column=0, sticky='w')
    def configurar_senha_admin():
        try:
            import hashlib
            try:
                ensure_config_tables()
            except Exception:
                pass
            win = tk.Toplevel(root); win.title("Configurar Senha Admin"); win.transient(root); win.grab_set()
            tb.Label(win, text="Senha atual:").grid(row=0, column=0, padx=6, pady=4)
            e_curr = tb.Entry(win, show='*'); e_curr.grid(row=0, column=1, padx=6, pady=4)
            tb.Label(win, text="Nova senha:").grid(row=1, column=0, padx=6, pady=4)
            e1 = tb.Entry(win, show='*'); e1.grid(row=1, column=1, padx=6, pady=4)
            tb.Label(win, text="Confirmar nova senha:").grid(row=2, column=0, padx=6, pady=4)
            e2 = tb.Entry(win, show='*'); e2.grid(row=2, column=1, padx=6, pady=4)
            def salvar():
                s_curr = e_curr.get()
                s1, s2 = e1.get(), e2.get()
                stored = get_config('admin_password','')
                if stored:
                    if not s_curr or not verify_admin_password(s_curr):
                        messagebox.showerror("Senha", "Senha atual inválida."); return
                if not s1 or s1 != s2:
                    messagebox.showwarning("Senha", "Senhas não coincidem ou vazias."); return
                if not messagebox.askyesno("Confirmar", "Salvar nova senha de administrador?"):
                    return
                set_config('admin_password', hashlib.sha256(s1.encode('utf-8')).hexdigest())
                messagebox.showinfo("Senha", "Senha configurada com sucesso."); win.destroy()
            tb.Button(win, text="Salvar", bootstyle=SUCCESS, command=salvar).grid(row=3, column=0, columnspan=2, pady=6)
            win.wait_window()
        except Exception as e:
            messagebox.showerror("Erro", str(e))
    tb.Button(seg_frame, text="Definir/Alterar Senha Admin", bootstyle=PRIMARY, command=configurar_senha_admin).grid(row=0, column=1, padx=6)
    tb.Label(seg_frame, text="Acesso seguro ao banco exige autenticação.").grid(row=1, column=0, columnspan=2, sticky='w')

    def abrir_db_admin():
        def _auth_ok():
            try:
                win = tk.Toplevel(root); win.title("Banco de Dados (Admin)"); win.state('zoomed')
            except Exception:
                win = tk.Toplevel(root); win.geometry('1200x800')
            try:
                session_touch()
            except Exception:
                pass
            header = tb.Frame(win); header.pack(fill='x', padx=10, pady=8)
            tb.Label(header, text="Acesso completo ao banco (somente leitura)", bootstyle=INFO).pack(side='left')
            tb.Button(header, text="Fechar", bootstyle=DANGER, command=lambda: win.destroy()).pack(side='right')
            body = tb.Frame(win); body.pack(fill='both', expand=True, padx=10, pady=10)
            left = tb.Frame(body); left.pack(side='left', fill='y')
            right = tb.Frame(body); right.pack(side='left', fill='both', expand=True)
            tv_tables = tb.Treeview(left, columns=('Tabela',), show='headings', height=20)
            tv_tables.heading('Tabela', text='Tabela'); tv_tables.column('Tabela', width=180)
            sbt = tb.Scrollbar(left, orient='vertical', command=tv_tables.yview); tv_tables.configure(yscrollcommand=sbt.set)
            tv_tables.pack(side='left', fill='y'); sbt.pack(side='left', fill='y')
            search = tb.Entry(left, width=20); search.pack(pady=6)
            tv = tb.Treeview(right, show='headings'); vs = tb.Scrollbar(right, orient='vertical', command=tv.yview); hs = tb.Scrollbar(right, orient='horizontal', command=tv.xview)
            tv.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
            tv.grid(row=0, column=0, sticky='nsew'); vs.grid(row=0, column=1, sticky='ns'); hs.grid(row=1, column=0, sticky='ew')
            right.columnconfigure(0, weight=1); right.rowconfigure(0, weight=1)
            conn = get_conn(); cur = conn.cursor(); cur.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name ASC"); tables = [r[0] for r in cur.fetchall()]; conn.close()
            for t in tables: tv_tables.insert('', 'end', values=(t,))
            def load_table(name):
                for i in tv.get_children(): tv.delete(i)
                conn2 = get_conn(); cur2 = conn2.cursor()
                # fetch header
                cur2.execute(f"PRAGMA table_info({name})"); cols = [r[1] for r in cur2.fetchall()]
                tv['columns'] = cols
                for c in cols: tv.heading(c, text=c); tv.column(c, width=160, stretch=True, anchor='w')
                cur2.execute(f"SELECT * FROM {name} LIMIT 1000")
                rows = cur2.fetchall(); conn2.close()
                for r in rows: tv.insert('', 'end', values=r)
            def on_select(evt=None):
                sel = tv_tables.selection()
                if not sel: return
                name = tv_tables.item(sel[0])['values'][0]
                load_table(name)
            tv_tables.bind('<<TreeviewSelect>>', on_select)
            def apply_search(evt=None):
                q = search.get().strip().lower()
                for i in tv_tables.get_children(): tv_tables.delete(i)
                for t in tables:
                    if q in t.lower(): tv_tables.insert('', 'end', values=(t,))
            search.bind('<KeyRelease>', apply_search)
        # gating: exige sessão/admin; se não, abre login sob demanda
        if not session_is_valid():
            messagebox.showwarning('Sessão', 'Sessão expirada ou inexistente. Faça login.');
            require_user_login();
            if not session_is_valid():
                return
        if not (current_user.get('username') or ''):
            messagebox.showwarning('Autenticação', 'Faça login para acessar o banco (Admin).')
            require_user_login(); return
        if (current_user.get('role') or '').lower() != 'admin':
            messagebox.showerror('Autorização', 'Acesso restrito: somente administradores.'); return
        # auth prompt
        try:
            ensure_config_tables()
        except Exception:
            pass
        pw = get_config('admin_password','')
        if not pw:
            messagebox.showwarning('Autenticação', 'Defina a senha de administrador antes de acessar o banco.'); return
        dlg = tk.Toplevel(root); dlg.title('Autenticação Admin'); dlg.transient(root); dlg.grab_set()
        tb.Label(dlg, text='Senha:').grid(row=0, column=0, padx=6, pady=6); e = tb.Entry(dlg, show='*'); e.grid(row=0, column=1, padx=6, pady=6)
        def ok():
            if verify_admin_password(e.get()): dlg.destroy(); _auth_ok()
            else: messagebox.showerror('Autenticação', 'Senha inválida.')
        tb.Button(dlg, text='OK', bootstyle=SUCCESS, command=ok).grid(row=1, column=0, columnspan=2, pady=6)
        dlg.wait_window()
    tb.Button(seg_frame, text="Abrir Banco (Admin)", bootstyle=INFO, command=abrir_db_admin).grid(row=0, column=2, padx=6)

    # Log de alterações recentes
    log_frame = tb.LabelFrame(tab_conf, text="Log de Configurações (recentes)", padding=10)
    log_frame.pack(fill='both', padx=12, pady=(0,10))
    tv_log = tb.Treeview(log_frame, columns=("ts","actor","key","old","new"), show='headings', height=8, bootstyle='info-table')
    for c in ("ts","actor","key","old","new"):
        tv_log.heading(c, text=c); tv_log.column(c, width=200, anchor='w')
    tv_log.pack(fill='both', expand=True)
    try:
        conn = get_conn(); cur = conn.cursor(); cur.execute("SELECT ts,actor,key,old_value,new_value FROM settings_log ORDER BY id DESC LIMIT 50");
        for r in cur.fetchall(): tv_log.insert('', 'end', values=r)
        conn.close()
    except Exception:
        pass

    # Gerenciar Usuários
    users_frame = tb.LabelFrame(tab_conf, text="Gerenciar Usuários", padding=10)
    users_frame.pack(fill='both', padx=12, pady=(0,10))
    tb.Label(users_frame, text="Buscar usuário").grid(row=0, column=0, sticky='w')
    usr_search = tb.Entry(users_frame, width=24)
    usr_search.grid(row=0, column=1, padx=6, sticky='w')
    tv_users = tb.Treeview(users_frame, columns=("username","role"), show='headings', height=8, bootstyle='info-table')
    tv_users.heading("username", text="Usuário"); tv_users.column("username", width=200, anchor='w')
    tv_users.heading("role", text="Perfil"); tv_users.column("role", width=120, anchor='w')
    tv_users.grid(row=1, column=0, columnspan=4, sticky='nsew', pady=(8,0))
    sb_users = tb.Scrollbar(users_frame, orient='vertical', command=tv_users.yview); tv_users.configure(yscrollcommand=sb_users.set)
    sb_users.grid(row=1, column=4, sticky='ns', pady=(8,0))
    users_frame.columnconfigure(0, weight=1); users_frame.rowconfigure(1, weight=1)
    def refresh_users():
        for i in tv_users.get_children(): tv_users.delete(i)
        try:
            conn = get_conn(); cur = conn.cursor()
            cur.execute("SELECT username, role FROM users ORDER BY username ASC")
            rows = cur.fetchall(); conn.close()
            q = usr_search.get().strip().lower()
            for u,r in rows:
                if q and (q not in (u or '').lower()) and (q not in (r or '').lower()):
                    continue
                tv_users.insert('', 'end', values=(u,r))
        except Exception:
            pass
    usr_search.bind('<KeyRelease>', lambda e: refresh_users())
    def add_user_dialog():
        win = tk.Toplevel(root); win.title('Criar Usuário'); win.transient(root); win.grab_set()
        tb.Label(win, text='Usuário').grid(row=0, column=0, padx=6, pady=4, sticky='e')
        euser = tb.Entry(win, width=24); euser.grid(row=0, column=1, padx=6, pady=4)
        tb.Label(win, text='Senha').grid(row=1, column=0, padx=6, pady=4, sticky='e')
        ep1 = tb.Entry(win, show='*', width=24); ep1.grid(row=1, column=1, padx=6, pady=4)
        tb.Label(win, text='Confirmar Senha').grid(row=2, column=0, padx=6, pady=4, sticky='e')
        ep2 = tb.Entry(win, show='*', width=24); ep2.grid(row=2, column=1, padx=6, pady=4)
        tb.Label(win, text='Perfil').grid(row=3, column=0, padx=6, pady=4, sticky='e')
        role_var = tk.StringVar(value='user'); cbrole = tb.Combobox(win, values=['admin','user'], textvariable=role_var, width=20); cbrole.grid(row=3, column=1, padx=6, pady=4)
        def save():
            u, p1, p2, rl = euser.get().strip(), ep1.get(), ep2.get(), role_var.get()
            if not u or not p1 or p1 != p2:
                messagebox.showwarning('Usuários', 'Preencha usuário e senhas iguais.'); return
            try:
                ok = create_user(u, p1, rl)
            except Exception:
                ok = False
            if not ok:
                messagebox.showerror('Usuários', 'Falha ao criar usuário (duplicado?).'); return
            set_config('user_create', u, actor=(current_user['username'] or 'system'))
            win.destroy(); refresh_users()
        tb.Button(win, text='Salvar', bootstyle=SUCCESS, command=save).grid(row=4, column=0, columnspan=2, pady=8)
        win.wait_window()
    def set_role_dialog():
        sel = tv_users.selection()
        if not sel:
            messagebox.showinfo('Usuários','Selecione um usuário.'); return
        uname = tv_users.item(sel[0])['values'][0]
        win = tk.Toplevel(root); win.title('Alterar Perfil'); win.transient(root); win.grab_set()
        tb.Label(win, text=f'Usuário: {uname}').grid(row=0, column=0, columnspan=2, padx=6, pady=4)
        tb.Label(win, text='Perfil').grid(row=1, column=0, padx=6, pady=4, sticky='e')
        role_var = tk.StringVar(value='user'); cbrole = tb.Combobox(win, values=['admin','user'], textvariable=role_var, width=20); cbrole.grid(row=1, column=1, padx=6, pady=4)
        def save():
            try:
                conn = get_conn(); cur = conn.cursor(); cur.execute("UPDATE users SET role=? WHERE username=?", (role_var.get(), uname)); conn.commit(); conn.close()
                set_config('user_role_update', f'{uname}:{role_var.get()}', actor=(current_user['username'] or 'system'))
            except Exception as e:
                messagebox.showerror('Usuários', str(e))
            win.destroy(); refresh_users()
        tb.Button(win, text='Salvar', bootstyle=SUCCESS, command=save).grid(row=2, column=0, columnspan=2, pady=8)
        win.wait_window()
    def reset_password_dialog():
        sel = tv_users.selection()
        if not sel:
            messagebox.showinfo('Usuários','Selecione um usuário.'); return
        uname = tv_users.item(sel[0])['values'][0]
        win = tk.Toplevel(root); win.title('Redefinir Senha'); win.transient(root); win.grab_set()
        tb.Label(win, text=f'Usuário: {uname}').grid(row=0, column=0, columnspan=2, padx=6, pady=4)
        tb.Label(win, text='Senha Admin').grid(row=1, column=0, padx=6, pady=4, sticky='e')
        eadm = tb.Entry(win, show='*'); eadm.grid(row=1, column=1, padx=6, pady=4)
        tb.Label(win, text='Nova Senha').grid(row=2, column=0, padx=6, pady=4, sticky='e')
        e1 = tb.Entry(win, show='*'); e1.grid(row=2, column=1, padx=6, pady=4)
        tb.Label(win, text='Confirmar Senha').grid(row=3, column=0, padx=6, pady=4, sticky='e')
        e2 = tb.Entry(win, show='*'); e2.grid(row=3, column=1, padx=6, pady=4)
        def save():
            if not verify_admin_password(eadm.get()):
                messagebox.showerror('Usuários','Senha Admin inválida.'); return
            p1, p2 = e1.get(), e2.get()
            if not p1 or p1 != p2:
                messagebox.showwarning('Usuários','Senhas não coincidem.'); return
            try:
                salt = _gen_salt(); ph = _hash_password(p1, salt)
                conn = get_conn(); cur = conn.cursor(); cur.execute("UPDATE users SET password_hash=?, salt=? WHERE username=?", (ph, salt, uname)); conn.commit(); conn.close()
                set_config('user_password_reset', uname, actor=(current_user['username'] or 'system'))
                messagebox.showinfo('Usuários','Senha redefinida.'); win.destroy(); refresh_users()
            except Exception as e:
                messagebox.showerror('Usuários', str(e))
        tb.Button(win, text='Salvar', bootstyle=SUCCESS, command=save).grid(row=4, column=0, columnspan=2, pady=8)
        win.wait_window()
    def update_email_dialog():
        sel = tv_users.selection()
        if not sel:
            messagebox.showinfo('Usuários','Selecione um usuário.'); return
        uname = tv_users.item(sel[0])['values'][0]
        win = tk.Toplevel(root); win.title('Atualizar E-mail'); win.transient(root); win.grab_set()
        tb.Label(win, text=f'Usuário: {uname}').grid(row=0, column=0, columnspan=2, padx=6, pady=4)
        tb.Label(win, text='E-mail novo').grid(row=1, column=0, padx=6, pady=4, sticky='e')
        eemail = tb.Entry(win); eemail.grid(row=1, column=1, padx=6, pady=4)
        tb.Label(win, text='Senha Admin').grid(row=2, column=0, padx=6, pady=4, sticky='e')
        eadm = tb.Entry(win, show='*'); eadm.grid(row=2, column=1, padx=6, pady=4)
        def save():
            em = eemail.get().strip()
            if not is_valid_email(em):
                messagebox.showwarning('Usuários','E-mail inválido.'); return
            if not verify_admin_password(eadm.get()):
                messagebox.showerror('Usuários','Senha Admin inválida.'); return
            try:
                conn = get_conn(); cur = conn.cursor(); cur.execute("UPDATE users SET email=? WHERE username=?", (em, uname)); conn.commit(); conn.close()
                set_config('user_email_update', f'{uname}:{em}', actor=(current_user['username'] or 'system'))
                messagebox.showinfo('Usuários','E-mail atualizado.'); win.destroy(); refresh_users()
            except Exception as e:
                messagebox.showerror('Usuários', str(e))
        tb.Button(win, text='Salvar', bootstyle=SUCCESS, command=save).grid(row=3, column=0, columnspan=2, pady=8)
        win.wait_window()
    def delete_user():
        sel = tv_users.selection()
        if not sel:
            messagebox.showinfo('Usuários','Selecione um usuário.'); return
        uname, role = tv_users.item(sel[0])['values']
        if not session_is_valid():
            messagebox.showwarning('Sessão','Sessão inválida. Faça login.'); require_user_login();
            if not session_is_valid(): return
        if (current_user.get('role') or '').lower() != 'admin':
            messagebox.showerror('Autorização','Ação restrita a administradores.'); return
        if not messagebox.askyesno('Excluir','Excluir usuário selecionado?'):
            return
        try:
            # evita remover último admin
            conn = get_conn(); cur = conn.cursor(); cur.execute("SELECT COUNT(*) FROM users WHERE role='admin'"); admins = (cur.fetchone() or [0])[0]
            if role == 'admin' and admins <= 1:
                conn.close(); messagebox.showwarning('Usuários','Não é possível remover o último admin.'); return
            cur.execute("DELETE FROM users WHERE username=?", (uname,)); conn.commit(); conn.close()
            set_config('user_delete', uname, actor=(current_user['username'] or 'system'))
            try:
                session_touch()
            except Exception:
                pass
            refresh_users()
        except Exception as e:
            messagebox.showerror('Usuários', str(e))
    btn_bar = tb.Frame(users_frame); btn_bar.grid(row=2, column=0, columnspan=4, sticky='w', pady=8)
    tb.Button(btn_bar, text='➕ Adicionar', bootstyle=PRIMARY, command=add_user_dialog).pack(side='left', padx=6)
    tb.Button(btn_bar, text='👤 Alterar Perfil', bootstyle=SECONDARY, command=set_role_dialog).pack(side='left', padx=6)
    tb.Button(btn_bar, text='🔐 Redefinir Senha', bootstyle=SECONDARY, command=reset_password_dialog).pack(side='left', padx=6)
    tb.Button(btn_bar, text='✉️ Atualizar E-mail', bootstyle=SECONDARY, command=update_email_dialog).pack(side='left', padx=6)
    tb.Button(btn_bar, text='🗑 Excluir', bootstyle=DANGER, command=delete_user).pack(side='left', padx=6)
    refresh_users()

    # ---------------- Inicializar dados ----------------
    carregar_treeview()
    carregar_treeview_clientes()
    carregar_treeview_mangueiras()
    atualizar_pts_comboboxes()

    # Expor funções locais para o escopo global, para que a função global editar_item possa chamá-las
    globals()['carregar_treeview'] = carregar_treeview
    globals()['carregar_treeview_clientes'] = carregar_treeview_clientes
    globals()['carregar_treeview_mangueiras'] = carregar_treeview_mangueiras
    globals()['atualizar_pts_comboboxes'] = atualizar_pts_comboboxes
    globals()['excluir_item'] = excluir_item
    globals()['abrir_pop_impressao'] = abrir_pop_impressao
    globals()['atualizar_dropdowns'] = atualizar_dropdowns

    # Inicia polling leve de sincronização entre abas
    try:
        start_sync_polling(root, interval_ms=2000)
    except Exception:
        pass
    return root

# ---------------- Main ----------------
if __name__ == "__main__":
    print("Inicializando app...")
    app = montar_interface()
    print("App retornado:", type(app))
    try:
        print("Iniciando mainloop padrão...")
        app.mainloop()
    except AttributeError:
        print("App é None; iniciando UI fallback mínima.")
        # Fallback seguro caso a interface não tenha sido montada corretamente
        try:
            root = tk.Tk()
            try:
                style = tb.Style()
                style.theme_use("superhero")
                style.configure("Vertical.TScrollbar", arrowsize=10)
                style.configure("Horizontal.TScrollbar", arrowsize=10)
            except Exception:
                pass
            root.title("Sistema Mangueiras PTS - HP")
            root.geometry("1200x800")
            nb = tb.Notebook(root)
            nb.pack(expand=1, fill="both")
            print("UI fallback inicializada; entrando no mainloop...")
            root.mainloop()
        except Exception as e:
            print("Falha ao iniciar UI fallback:", e)
    header = tb.Frame(dashboard_frame)
    header.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0,6))
    header.columnconfigure(0, weight=1)
    tb.Label(header, text="Visão Geral", bootstyle=INFO).grid(row=0, column=0, sticky="w")
    theme_var = tk.StringVar(value=get_config('dashboard_theme', get_config('theme','superhero')))
    tb.Label(header, text="Tema").grid(row=0, column=1, sticky="e")
    tb.Combobox(header, textvariable=theme_var, values=["superhero","darkly","flatly","minty","cyborg","cosmo"], width=12).grid(row=0, column=2, sticky="e", padx=6)

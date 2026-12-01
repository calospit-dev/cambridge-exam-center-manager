import sys
import os
import threading
import json
import tkinter as tk
from tkinter import ttk, messagebox

if getattr(sys, 'frozen', False):
    CURRENT_DIR = os.path.dirname(sys.executable)
else:
    CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.append(CURRENT_DIR)

from business_engine import BusinessEngine
from excel_reporter import create_full_report

MONTH_CHOICES = [
    "Tutti", "01 - Gennaio", "02 - Febbraio", "03 - Marzo", "04 - Aprile",
    "05 - Maggio", "06 - Giugno", "07 - Luglio", "08 - Agosto",
    "09 - Settembre", "10 - Ottobre", "11 - Novembre", "12 - Dicembre"
]
AY_CHOICES = ["Tutti", "2019/2020", "2020/2021", "2021/2022", "2022/2023", "2023/2024", "2024/2025", "2025/2026", "2026/2027", "2027/2028"]
CAL_YEAR_CHOICES = ["Tutti", "2027", "2026", "2025", "2024", "2023", "2022", "2021", "2020", "2019"]
STATUS_CHOICES = ["Tutti", "Confirmed", "Saved", "Submitted"]
TRAVEL_BAND_CHOICES = ["nessuna", "entro_30_km", "entro_60_km", "entro_80_km", "entro_90_km"]

class CECPReportingApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Cambridge CECP - Sistema Direzionale & Revisione (IT000)")
        self.geometry("1160x820")
        self.minsize(980, 700)

        # Palette chiara, pulita, non stancante
        self.C_BG = "#F6F8FB"
        self.C_CARD = "#FFFFFF"
        self.C_BORDER = "#DCE3EC"
        self.C_PRIMARY = "#1E40AF"
        self.C_PRIMARY_LIGHT = "#EFF6FF"
        self.C_GREEN = "#15803D"
        self.C_TEAL = "#0F766E"
        self.C_TEXT = "#1E293B"
        self.C_MUTED = "#64748B"

        self.configure(bg=self.C_BG)

        self.config_path = os.path.join(CURRENT_DIR, "config_tariffe.json")
        self.db_path = os.path.join(CURRENT_DIR, "sessioni_estratte_raw.json")
        self.cand_db_path = os.path.join(CURRENT_DIR, "candidati_dettagliati_raw.json")
        self.output_excel_path = os.path.join(CURRENT_DIR, "Report_Cambridge_CECP_Finale.xlsx")
        self.cecp_txt_path = os.path.join(CURRENT_DIR, "CECP.txt")

        self.default_email = os.environ.get("CECP_USER", "center@example.com")
        self.default_pass = os.environ.get("CECP_PASSWORD", "")
        for p in [self.cecp_txt_path, os.path.join(os.path.dirname(CURRENT_DIR), "CECP.txt")]:
            if os.path.exists(p):
                try:
                    with open(p, "r", encoding="utf-8") as f:
                        for line in f:
                            if ("User:" in line or "user:" in line) and "CECP_USER" not in os.environ:
                                self.default_email = line.split(":", 1)[1].strip()
                            elif ("Password:" in line or "pass:" in line) and "CECP_PASSWORD" not in os.environ:
                                self.default_pass = line.split(":", 1)[1].strip()
                    self.cecp_txt_path = p
                    break
                except Exception:
                    pass

        self.engine = BusinessEngine(self.config_path)
        self.sessions = []
        self.candidates_db = {}
        self.load_databases()
        self.setup_styles()
        self.setup_ui()
        self.refresh_all_views()

    def load_databases(self):
        if os.path.exists(self.db_path):
            try:
                with open(self.db_path, "r", encoding="utf-8") as f:
                    self.sessions = json.load(f)
            except Exception:
                self.sessions = []
        if os.path.exists(self.cand_db_path):
            try:
                with open(self.cand_db_path, "r", encoding="utf-8") as f:
                    self.candidates_db = json.load(f)
            except Exception:
                self.candidates_db = {}

    def setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TNotebook", background=self.C_BG, borderwidth=0)
        style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=[16, 8], background="#E2E8F0", foreground=self.C_TEXT)
        style.map("TNotebook.Tab", background=[("selected", self.C_CARD)], foreground=[("selected", self.C_PRIMARY)])
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=25, background=self.C_CARD, fieldbackground=self.C_CARD, foreground=self.C_TEXT)
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#EBF1F8", foreground=self.C_PRIMARY)

    def setup_ui(self):
        # Header chiaro ed elegante
        header = tk.Frame(self, bg=self.C_CARD, height=72, highlightbackground=self.C_BORDER, highlightthickness=1)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        tk.Label(
            header,
            text="CAMBRIDGE CECP (IT000) — Controllo di Gestione, Revisione & Listini",
            font=("Segoe UI", 15, "bold"),
            fg=self.C_PRIMARY,
            bg=self.C_CARD
        ).pack(anchor="w", padx=22, pady=(10, 0))

        tk.Label(
            header,
            text="Example Exam Center  |  Modalità STRICT READ-ONLY sul portale Cambridge  |  Calendario standard 01/08 – 31/07",
            font=("Segoe UI", 9),
            fg=self.C_MUTED,
            bg=self.C_CARD
        ).pack(anchor="w", padx=22)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=16, pady=12)

        self.tab_main = tk.Frame(self.notebook, bg=self.C_BG)
        self.tab_rev = tk.Frame(self.notebook, bg=self.C_BG)
        self.tab_admin = tk.Frame(self.notebook, bg=self.C_BG)
        self.tab_info = tk.Frame(self.notebook, bg=self.C_BG)

        self.notebook.add(self.tab_main, text="📊 Report & Sincronizzazione")
        self.notebook.add(self.tab_rev, text="🏫 Revisione Preparation Centres & Date")
        self.notebook.add(self.tab_admin, text="⚙️ Pannello Amministrativo (Listini & Trasferte)")
        self.notebook.add(self.tab_info, text="ℹ️ Guida & Sicurezza")

        self.build_tab_main()
        self.build_tab_revision()
        self.build_tab_admin()
        self.build_tab_info()

    # =========================================================================
    # TAB 1: REPORT & SINCRONIZZAZIONE
    # =========================================================================
    def build_tab_main(self):
        # Card Credenziali
        c_card = tk.LabelFrame(self.tab_main, text=" Credenziali Portale CECP ", font=("Segoe UI", 10, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=14, pady=10, bd=1, relief="solid")
        c_card.pack(fill="x", padx=8, pady=(8, 6))

        tk.Label(c_card, text="Email:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=0, sticky="w", padx=4)
        self.ent_email = ttk.Entry(c_card, width=30, font=("Segoe UI", 9))
        self.ent_email.insert(0, self.default_email)
        self.ent_email.grid(row=0, column=1, padx=6)

        tk.Label(c_card, text="Password:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=2, sticky="w", padx=10)
        self.ent_pass = ttk.Entry(c_card, width=20, show="•", font=("Segoe UI", 9))
        self.ent_pass.insert(0, self.default_pass)
        self.ent_pass.grid(row=0, column=3, padx=6)

        self.show_pass_var = tk.BooleanVar(value=False)
        tk.Checkbutton(c_card, text="Mostra", variable=self.show_pass_var, command=self.toggle_show_pass, bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=4, padx=4)

        tk.Button(c_card, text="💾 Salva Credenziali", font=("Segoe UI", 9), bg=self.C_PRIMARY_LIGHT, fg=self.C_PRIMARY, relief="groove", padx=10, cursor="hand2", command=self.save_credentials).grid(row=0, column=5, padx=12)

        # Card Filtri Periodo
        f_card = tk.LabelFrame(self.tab_main, text=" Filtri Periodo & Stato Esami (es. Giugno 2025) ", font=("Segoe UI", 10, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=14, pady=10, bd=1, relief="solid")
        f_card.pack(fill="x", padx=8, pady=6)

        tk.Label(f_card, text="Da A.A.:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=0, padx=4, sticky="w")
        self.cb_ay_from = ttk.Combobox(f_card, values=AY_CHOICES, width=12, state="readonly")
        self.cb_ay_from.set("2019/2020")
        self.cb_ay_from.grid(row=0, column=1, padx=5)

        tk.Label(f_card, text="A A.A.:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=2, padx=6, sticky="w")
        self.cb_ay_to = ttk.Combobox(f_card, values=AY_CHOICES, width=12, state="readonly")
        self.cb_ay_to.set("2026/2027")
        self.cb_ay_to.grid(row=0, column=3, padx=5)

        tk.Label(f_card, text="Anno Solare:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=4, padx=8, sticky="w")
        self.cb_cal_year = ttk.Combobox(f_card, values=CAL_YEAR_CHOICES, width=8, state="readonly")
        self.cb_cal_year.set("Tutti")
        self.cb_cal_year.grid(row=0, column=5, padx=5)

        tk.Label(f_card, text="Mese:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=6, padx=8, sticky="w")
        self.cb_cal_month = ttk.Combobox(f_card, values=MONTH_CHOICES, width=14, state="readonly")
        self.cb_cal_month.set("Tutti")
        self.cb_cal_month.grid(row=0, column=7, padx=5)

        tk.Label(f_card, text="Stato:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_TEXT).grid(row=0, column=8, padx=8, sticky="w")
        self.cb_status = ttk.Combobox(f_card, values=STATUS_CHOICES, width=11, state="readonly")
        self.cb_status.set("Tutti")
        self.cb_status.grid(row=0, column=9, padx=5)

        for cb in (self.cb_ay_from, self.cb_ay_to, self.cb_cal_year, self.cb_cal_month, self.cb_status):
            cb.bind("<<ComboboxSelected>>", lambda e: self.update_main_kpi_preview())

        # KPI Strip Istantanea
        self.lbl_kpi_preview = tk.Label(
            self.tab_main,
            text="",
            font=("Segoe UI", 10, "bold"),
            bg=self.C_PRIMARY_LIGHT,
            fg=self.C_PRIMARY,
            pady=8,
            relief="groove"
        )
        self.lbl_kpi_preview.pack(fill="x", padx=8, pady=4)

        # Pulsanti Azione
        btn_row = tk.Frame(self.tab_main, bg=self.C_BG)
        btn_row.pack(fill="x", padx=8, pady=6)

        self.btn_fast = tk.Button(btn_row, text="🚀 GENERA REPORT EXCEL (FILTRI ATTIVI)", font=("Segoe UI", 10, "bold"), bg=self.C_GREEN, fg="white", pady=10, cursor="hand2", command=self.run_fast_report)
        self.btn_fast.pack(side="left", fill="x", expand=True, padx=(0, 5))

        self.btn_sync = tk.Button(btn_row, text="🔄 SINCRONIZZA CURRENT BOOKINGS", font=("Segoe UI", 10, "bold"), bg=self.C_PRIMARY, fg="white", pady=10, cursor="hand2", command=self.run_portal_sync)
        self.btn_sync.pack(side="left", fill="x", expand=True, padx=5)

        self.btn_deep = tk.Button(btn_row, text="🔍 SINCRONIZZA DETTAGLI CANDIDATI & PREP CENTRES", font=("Segoe UI", 10, "bold"), bg=self.C_TEAL, fg="white", pady=10, cursor="hand2", command=self.run_deep_candidate_sync)
        self.btn_deep.pack(side="left", fill="x", expand=True, padx=(5, 0))

        self.progress = ttk.Progressbar(self.tab_main, mode="indeterminate")
        self.progress.pack(fill="x", padx=8, pady=4)

        # Log chiaro e leggibile
        log_box = tk.LabelFrame(self.tab_main, text=" Log Operazioni ", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=8, pady=6, bd=1, relief="solid")
        log_box.pack(fill="both", expand=True, padx=8, pady=4)

        self.log_text = tk.Text(log_box, bg="#F8FAFC", fg=self.C_TEXT, font=("Consolas", 9), wrap="word", relief="flat")
        self.log_text.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(log_box, command=self.log_text.yview)
        sb.pack(side="right", fill="y")
        self.log_text.config(yscrollcommand=sb.set)

        bottom = tk.Frame(self.tab_main, bg=self.C_BG)
        bottom.pack(fill="x", padx=8, pady=(4, 8))
        tk.Button(bottom, text="📊 Apri File Excel", font=("Segoe UI", 9, "bold"), bg=self.C_PRIMARY, fg="white", padx=12, pady=5, cursor="hand2", command=self.open_excel_file).pack(side="left", padx=(0, 6))
        tk.Button(bottom, text="📂 Apri Cartella", font=("Segoe UI", 9), bg="#E2E8F0", fg=self.C_TEXT, padx=12, pady=5, cursor="hand2", command=self.open_output_folder).pack(side="left")
        self.lbl_status = tk.Label(bottom, text="Pronto.", font=("Segoe UI", 9, "italic"), bg=self.C_BG, fg=self.C_MUTED)
        self.lbl_status.pack(side="right")

        self.log_message("Sistema avviato in tema chiaro. Database caricato.")

    # =========================================================================
    # TAB 2: REVISIONE PREPARATION CENTRES & SESSIONI (DRILL-DOWN COMPLETO)
    # =========================================================================
    def build_tab_revision(self):
        top_bar = tk.LabelFrame(self.tab_rev, text=" Filtri Pannello di Revisione ", font=("Segoe UI", 10, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=10, pady=8, bd=1, relief="solid")
        top_bar.pack(fill="x", padx=8, pady=6)

        tk.Label(top_bar, text="Anno Solare:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=4)
        self.rev_year = ttk.Combobox(top_bar, values=CAL_YEAR_CHOICES, width=8, state="readonly")
        self.rev_year.set("Tutti")
        self.rev_year.pack(side="left", padx=4)

        tk.Label(top_bar, text="Mese:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=6)
        self.rev_month = ttk.Combobox(top_bar, values=MONTH_CHOICES, width=14, state="readonly")
        self.rev_month.set("Tutti")
        self.rev_month.pack(side="left", padx=4)

        tk.Label(top_bar, text="A.A.:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=6)
        self.rev_ay = ttk.Combobox(top_bar, values=AY_CHOICES, width=11, state="readonly")
        self.rev_ay.set("Tutti")
        self.rev_ay.pack(side="left", padx=4)

        tk.Label(top_bar, text="Cerca Scuola / Prep Centre:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=8)
        self.rev_search = ttk.Entry(top_bar, width=22, font=("Segoe UI", 9))
        self.rev_search.pack(side="left", padx=4)
        self.rev_search.bind("<KeyRelease>", lambda e: self.refresh_revision_tab())

        for cb in (self.rev_year, self.rev_month, self.rev_ay):
            cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_revision_tab())

        tk.Button(top_bar, text="📊 Esporta Vista in Excel", font=("Segoe UI", 9, "bold"), bg=self.C_GREEN, fg="white", padx=10, cursor="hand2", command=self.export_revision_view_to_excel).pack(side="right", padx=4)
        tk.Button(top_bar, text="🔄 Aggiorna Vista", font=("Segoe UI", 9, "bold"), bg=self.C_PRIMARY_LIGHT, fg=self.C_PRIMARY, relief="groove", padx=8, command=self.refresh_revision_tab).pack(side="right", padx=4)

        self.lbl_rev_summary = tk.Label(self.tab_rev, text="", font=("Segoe UI", 9, "bold"), bg=self.C_PRIMARY_LIGHT, fg=self.C_PRIMARY, pady=5)
        self.lbl_rev_summary.pack(fill="x", padx=8, pady=(0, 6))

        # Split verticale: sopra Preparation Centres globali, sotto Date/Livelli + Candidati
        paned = ttk.PanedWindow(self.tab_rev, orient="vertical")
        paned.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        f_top = tk.LabelFrame(paned, text=" 1. Visione Globale Preparation Centres (clicca una scuola per vedere date, livelli e candidati) ", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=6, pady=6)
        cols_pc = ("Preparation Centre", "Sessioni", "Candidati Tot.", "Interni", "Esterni", "Trasferta", "Fatturato (€)")
        self.tree_pc = ttk.Treeview(f_top, columns=cols_pc, show="headings", height=7)
        for c, w in zip(cols_pc, [330, 80, 100, 80, 80, 120, 120]):
            self.tree_pc.heading(c, text=c)
            self.tree_pc.column(c, width=w, anchor="w" if c == "Preparation Centre" else "center")
        self.tree_pc.pack(side="left", fill="both", expand=True)
        sb_pc = ttk.Scrollbar(f_top, command=self.tree_pc.yview)
        sb_pc.pack(side="right", fill="y")
        self.tree_pc.config(yscrollcommand=sb_pc.set)
        self.tree_pc.bind("<<TreeviewSelect>>", self.on_select_prep_centre)
        paned.add(f_top, weight=1)

        # Pannello inferiore diviso in Date/Livelli (sinistra) + Candidati & Costi Extra (destra)
        f_bot = tk.Frame(paned, bg=self.C_BG)
        f_bot_left = tk.LabelFrame(f_bot, text=" 2. Date d'Esame & Livelli della Scuola Selezionata ", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=6, pady=6)
        f_bot_left.pack(side="left", fill="both", expand=True, padx=(0, 4))

        cols_dt = ("Data", "A.A.", "Livello", "Mod.", "Cand.", "Campaign", "Extra (€)")
        self.tree_pc_dates = ttk.Treeview(f_bot_left, columns=cols_dt, show="headings", height=8)
        for c, w in zip(cols_dt, [85, 80, 175, 75, 55, 80, 70]):
            self.tree_pc_dates.heading(c, text=c)
            self.tree_pc_dates.column(c, width=w, anchor="w" if c == "Livello" else "center")
        self.tree_pc_dates.pack(side="left", fill="both", expand=True)
        sb_dt = ttk.Scrollbar(f_bot_left, command=self.tree_pc_dates.yview)
        sb_dt.pack(side="right", fill="y")
        self.tree_pc_dates.config(yscrollcommand=sb_dt.set)
        self.tree_pc_dates.bind("<<TreeviewSelect>>", self.on_select_pc_date)

        f_bot_right = tk.LabelFrame(f_bot, text=" 3. Elenco Candidati & Costi Extra Sessione ", font=("Segoe UI", 9, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=6, pady=6)
        f_bot_right.pack(side="right", fill="both", expand=True, padx=(4, 0))

        cols_cd = ("N°", "Nome", "Cognome", "Tipo", "Campaign")
        self.tree_pc_cands = ttk.Treeview(f_bot_right, columns=cols_cd, show="headings", height=6)
        for c, w in zip(cols_cd, [55, 100, 100, 110, 80]):
            self.tree_pc_cands.heading(c, text=c)
            self.tree_pc_cands.column(c, width=w, anchor="center")
        self.tree_pc_cands.pack(fill="both", expand=True)

        # Modifica costo extra per la sessione selezionata ed eventuale assegnazione scuola
        f_extra_sess = tk.Frame(f_bot_right, bg=self.C_CARD, pady=6)
        f_extra_sess.pack(fill="x")
        tk.Label(f_extra_sess, text="Extra Sessione €:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=(4, 2))
        self.ent_sess_extra = ttk.Entry(f_extra_sess, width=8)
        self.ent_sess_extra.pack(side="left", padx=2)
        tk.Button(f_extra_sess, text="💾 Salva", font=("Segoe UI", 8, "bold"), bg=self.C_GREEN, fg="white", command=self.save_selected_session_extra).pack(side="left", padx=3)

        tk.Label(f_extra_sess, text="| Assegna a:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=(6, 2))
        self.cb_assign_pc = ttk.Combobox(f_extra_sess, values=[], width=26)
        self.cb_assign_pc.pack(side="left", padx=2)
        tk.Button(f_extra_sess, text="Assegna", font=("Segoe UI", 8, "bold"), bg=self.C_PRIMARY, fg="white", command=self.assign_session_to_pc).pack(side="left", padx=3)

        paned.add(f_bot, weight=1)
        self._selected_session_key = None
        self._pc_date_keys = {}
        self._current_selected_pc = None

    # =========================================================================
    # TAB 3: PANNELLO AMMINISTRATIVO (LISTINI, ANNI, TRASFERTE & EXTRA)
    # =========================================================================
    def build_tab_admin(self):
        top_cfg = tk.LabelFrame(self.tab_admin, text=" Selezione Anno Accademico Listino & Calendario Standard ", font=("Segoe UI", 10, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=12, pady=8, bd=1, relief="solid")
        top_cfg.pack(fill="x", padx=8, pady=6)

        tk.Label(top_cfg, text="Profilo Anno:", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=4)
        self.adm_year = ttk.Combobox(top_cfg, values=["Default (Base 2026/2027)"] + [y for y in AY_CHOICES if y != "Tutti"], width=22, state="readonly")
        self.adm_year.set("Default (Base 2026/2027)")
        self.adm_year.pack(side="left", padx=6)
        self.adm_year.bind("<<ComboboxSelected>>", lambda e: self.populate_admin_tab())

        tk.Label(top_cfg, text="Inizio A.A. (GG/MM):", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=(14, 4))
        self.ent_ay_start = ttk.Entry(top_cfg, width=8)
        self.ent_ay_start.pack(side="left", padx=4)

        tk.Label(top_cfg, text="Fine A.A. (GG/MM):", font=("Segoe UI", 9, "bold"), bg=self.C_CARD).pack(side="left", padx=(10, 4))
        self.ent_ay_end = ttk.Entry(top_cfg, width=8)
        self.ent_ay_end.pack(side="left", padx=4)

        tk.Button(top_cfg, text="💾 Salva Tutto su Config", font=("Segoe UI", 9, "bold"), bg=self.C_GREEN, fg="white", padx=12, cursor="hand2", command=self.save_admin_config).pack(side="right", padx=6)

        # Tabella Listino per Livello + Editor riga
        mid_frame = tk.LabelFrame(self.tab_admin, text=" Listino Costi Cambridge & Tariffe Centro (clicca una riga per modificarla) ", font=("Segoe UI", 10, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=10, pady=8, bd=1, relief="solid")
        mid_frame.pack(fill="both", expand=True, padx=8, pady=4)

        cols_adm = ("Livello", "Costo Cambridge (€)", "Tariffa Privati Std (€)", "Tariffa Scuole ISP (€)")
        self.tree_adm = ttk.Treeview(mid_frame, columns=cols_adm, show="headings", height=9)
        for c, w in zip(cols_adm, [250, 160, 170, 170]):
            self.tree_adm.heading(c, text=c)
            self.tree_adm.column(c, width=w, anchor="w" if c == "Livello" else "center")
        self.tree_adm.pack(fill="x", pady=4)
        self.tree_adm.bind("<<TreeviewSelect>>", self.on_select_admin_level)

        edit_row = tk.Frame(mid_frame, bg=self.C_PRIMARY_LIGHT, pady=6, padx=8)
        edit_row.pack(fill="x", pady=4)
        self.lbl_edit_lvl = tk.Label(edit_row, text="Seleziona livello...", font=("Segoe UI", 9, "bold"), bg=self.C_PRIMARY_LIGHT, fg=self.C_PRIMARY, width=26, anchor="w")
        self.lbl_edit_lvl.pack(side="left", padx=4)
        tk.Label(edit_row, text="Cambridge €:", bg=self.C_PRIMARY_LIGHT).pack(side="left", padx=4)
        self.ent_adm_cost = ttk.Entry(edit_row, width=9)
        self.ent_adm_cost.pack(side="left", padx=4)
        tk.Label(edit_row, text="Std €:", bg=self.C_PRIMARY_LIGHT).pack(side="left", padx=4)
        self.ent_adm_std = ttk.Entry(edit_row, width=9)
        self.ent_adm_std.pack(side="left", padx=4)
        tk.Label(edit_row, text="ISP €:", bg=self.C_PRIMARY_LIGHT).pack(side="left", padx=4)
        self.ent_adm_isp = ttk.Entry(edit_row, width=9)
        self.ent_adm_isp.pack(side="left", padx=4)
        tk.Button(edit_row, text="✔ Applica Riga", font=("Segoe UI", 9, "bold"), bg=self.C_PRIMARY, fg="white", command=self.apply_admin_level_edit).pack(side="left", padx=10)

        # Trasferte e Costi Extra
        bot_adm = tk.LabelFrame(self.tab_admin, text=" Trasferte Km per Preparation Centre & Penali / Costi Extra ", font=("Segoe UI", 10, "bold"), bg=self.C_CARD, fg=self.C_PRIMARY, padx=10, pady=8, bd=1, relief="solid")
        bot_adm.pack(fill="x", padx=8, pady=6)

        f_tr = tk.Frame(bot_adm, bg=self.C_CARD)
        f_tr.pack(fill="x", pady=3)
        tk.Label(f_tr, text="30km €:", bg=self.C_CARD, font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        self.ent_tr30 = ttk.Entry(f_tr, width=7)
        self.ent_tr30.pack(side="left", padx=4)
        tk.Label(f_tr, text="60km €:", bg=self.C_CARD, font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        self.ent_tr60 = ttk.Entry(f_tr, width=7)
        self.ent_tr60.pack(side="left", padx=4)
        tk.Label(f_tr, text="80km €:", bg=self.C_CARD, font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        self.ent_tr80 = ttk.Entry(f_tr, width=7)
        self.ent_tr80.pack(side="left", padx=4)
        tk.Label(f_tr, text="90km €:", bg=self.C_CARD, font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        self.ent_tr90 = ttk.Entry(f_tr, width=7)
        self.ent_tr90.pack(side="left", padx=4)

        tk.Label(f_tr, text="| Soglia Min. Cand:", bg=self.C_CARD, font=("Segoe UI", 9, "bold")).pack(side="left", padx=(12, 4))
        self.ent_min_cands = ttk.Entry(f_tr, width=6)
        self.ent_min_cands.pack(side="left", padx=4)
        tk.Label(f_tr, text="Conguaglio €:", bg=self.C_CARD, font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        self.ent_conguaglio = ttk.Entry(f_tr, width=7)
        self.ent_conguaglio.pack(side="left", padx=4)

        f_pc_tr = tk.Frame(bot_adm, bg=self.C_CARD)
        f_pc_tr.pack(fill="x", pady=(6, 2))
        tk.Label(f_pc_tr, text="Assegna Fascia Trasferta a Prep Centre:", bg=self.C_CARD, font=("Segoe UI", 9, "bold")).pack(side="left", padx=4)
        self.cb_adm_pc = ttk.Combobox(f_pc_tr, values=[], width=38)
        self.cb_adm_pc.pack(side="left", padx=6)
        self.cb_adm_band = ttk.Combobox(f_pc_tr, values=TRAVEL_BAND_CHOICES, width=16, state="readonly")
        self.cb_adm_band.set("nessuna")
        self.cb_adm_band.pack(side="left", padx=6)
        tk.Button(f_pc_tr, text="Assegna & Salva", font=("Segoe UI", 9, "bold"), bg=self.C_PRIMARY, fg="white", command=self.assign_pc_travel).pack(side="left", padx=6)

        self.populate_admin_tab()

    # =========================================================================
    # TAB 4: ISTRUZIONI & SICUREZZA
    # =========================================================================
    def build_tab_info(self):
        card = tk.Frame(self.tab_info, bg=self.C_CARD, padx=24, pady=20, bd=1, relief="solid")
        card.pack(fill="both", expand=True, padx=10, pady=10)
        txt = (
            "GUIDA RAPIDA & GARANZIE OPERATIVE\n\n"
            "1. Sicurezza STRICT READ-ONLY:\n"
            "   Il software non clicca mai su Add, Edit, Withdraw o Submit sul portale Cambridge CECP.\n\n"
            "2. Pannello Revisione Preparation Centres & Filtri Mese/Anno:\n"
            "   • Puoi filtrare per Anno Solare + Mese (es. Giugno 2025) sia per generare Excel sia per revisionare.\n"
            "   • Selezionando qualsiasi Preparation Centre (inclusi eventuali nuovi centri dopo la sincronizzazione),\n"
            "     visualizzi subito tutte le date d'esame, i livelli, i candidati e puoi inserire eventuali costi extra.\n\n"
            "3. Pannello Amministrativo (Listini & Calendario Flessibile):\n"
            "   • Il calendario accademico standard è preimpostato 01/08 – 31/07 ma è modificabile manualmente.\n"
            "   • Tutti i listini (Costi Cambridge, Tariffe Standard Privati, Tariffe ISP Scuole, Fasce Trasferte Km)\n"
            "     sono personalizzabili di anno in anno direttamente dall'app."
        )
        tk.Label(card, text=txt, font=("Segoe UI", 10), justify="left", bg=self.C_CARD, fg=self.C_TEXT).pack(anchor="w")

    # =========================================================================
    # LOGICA E AZIONI
    # =========================================================================
    def toggle_show_pass(self):
        self.ent_pass.config(show="" if self.show_pass_var.get() else "•")

    def save_credentials(self):
        em = self.ent_email.get().strip()
        pw = self.ent_pass.get().strip()
        try:
            with open(self.cecp_txt_path, "w", encoding="utf-8") as f:
                f.write(f"URL: https://centres.cambridgeenglish.org/irj/portal\nUser: {em}\nPassword: {pw}\n")
            messagebox.showinfo("Credenziali Salvate", f"Credenziali salvate correttamente in:\n{self.cecp_txt_path}")
        except Exception as e:
            messagebox.showerror("Errore", f"Impossibile salvare le credenziali: {e}")

    def log_message(self, msg):
        def _app():
            self.log_text.insert("end", msg + "\n")
            self.log_text.see("end")
        self.after(0, _app)

    def _get_selected_month_num(self, combo_val):
        if not combo_val or combo_val == "Tutti":
            return "Tutti"
        return combo_val.split(" - ")[0].strip()

    def get_filtered_main_sessions(self):
        return BusinessEngine.filter_sessions(
            self.sessions,
            ay_from=self.cb_ay_from.get(),
            ay_to=self.cb_ay_to.get(),
            cal_year=self.cb_cal_year.get(),
            cal_month=self._get_selected_month_num(self.cb_cal_month.get()),
            status=self.cb_status.get()
        )

    def update_main_kpi_preview(self):
        filt = self.get_filtered_main_sessions()
        cands = sum(
            len(self.candidates_db[self.engine.make_session_key(s)])
            if self.engine.make_session_key(s) in self.candidates_db and self.candidates_db[self.engine.make_session_key(s)]
            else (int(s.get("confermati", 0)) or int(s.get("salvati", 0)) or int(s.get("totale_iscritti", 0)))
            for s in filt
        )
        real_sess = sum(1 for s in filt if self.candidates_db.get(self.engine.make_session_key(s)))
        self.lbl_kpi_preview.config(
            text=f"Anteprima Filtro Attuale:  {len(filt)} Sessioni  |  {cands:,} Candidati  |  Dettaglio reale sincronizzato: {real_sess}/{len(filt)} sessioni"
        )

    def refresh_all_views(self):
        self.load_databases()
        self.update_main_kpi_preview()
        self.refresh_revision_tab()
        self.populate_admin_tab()

    def refresh_revision_tab(self):
        for i in self.tree_pc.get_children():
            self.tree_pc.delete(i)
        for i in self.tree_pc_dates.get_children():
            self.tree_pc_dates.delete(i)
        for i in self.tree_pc_cands.get_children():
            self.tree_pc_cands.delete(i)

        filt = BusinessEngine.filter_sessions(
            self.sessions,
            ay_from=self.rev_ay.get(),
            ay_to=self.rev_ay.get(),
            cal_year=self.rev_year.get(),
            cal_month=self._get_selected_month_num(self.rev_month.get()),
        )
        q = self.rev_search.get().strip().lower()

        pc_agg = {}  # pc_name -> {sessions: set, cands: int, int: int, ext: int, rev: float, sess_objs: list}
        for s in filt:
            s_key = self.engine.make_session_key(s)
            cands_list = self.candidates_db.get(s_key, [])
            lvl = s.get("livello_standard", "Altro")
            ay = s.get("anno_accademico", "")

            if cands_list:
                # Raggruppa per prep centre nella sessione
                by_pc_in_sess = {}
                for c in cands_list:
                    pc = c.get("preparation_centre", "").strip() or "Non specificato"
                    by_pc_in_sess.setdefault(pc, []).append(c)
                for pc, clist in by_pc_in_sess.items():
                    if q and q not in pc.lower():
                        continue
                    rec = pc_agg.setdefault(pc, {"sessions": set(), "cands": 0, "int": 0, "ext": 0, "rev": 0.0, "sess_objs": []})
                    rec["sessions"].add(s_key)
                    rec["sess_objs"].append((s, clist))
                    for c in clist:
                        ctype = c.get("candidate_type", "").lower()
                        is_int = ("internal" in ctype) or ("internal" in pc.lower() and "external" not in ctype)
                        cf = self.engine.compute_candidate_financials(lvl, c, anno_accademico=ay)
                        rec["cands"] += 1
                        rec["rev"] += cf["prezzo_vendita_unitario"]
                        if is_int:
                            rec["int"] += 1
                        else:
                            rec["ext"] += 1
            else:
                pc = "⏳ In attesa di Sincronizzazione Dettagli Candidati"
                if q and q not in pc.lower():
                    continue
                rec = pc_agg.setdefault(pc, {"sessions": set(), "cands": 0, "int": 0, "ext": 0, "rev": 0.0, "sess_objs": []})
                rec["sessions"].add(s_key)
                rec["sess_objs"].append((s, []))
                fin = self.engine.compute_session_financials(s)
                rec["cands"] += fin["candidati_conteggiati"]
                rec["rev"] += fin["ricavi_totali"]

        self._pc_agg_cache = pc_agg
        all_pc_names = sorted(pc_agg.keys(), key=lambda k: pc_agg[k]["cands"], reverse=True)
        for pc in all_pc_names:
            r = pc_agg[pc]
            band = self.engine.get_prep_travel_band(pc)
            self.tree_pc.insert("", "end", iid=pc, values=(
                pc, len(r["sessions"]), r["cands"], r["int"], r["ext"], band, f"€ {r['rev']:,.2f}"
            ))

        # Aggiorna anche combobox prep centres nel pannello admin
        real_pcs = [p for p in all_pc_names if not p.startswith("⏳")]
        self.cb_adm_pc["values"] = real_pcs
        self.lbl_rev_summary.config(text=f"Scuole / Centri visibili: {len(all_pc_names)}  |  Sessioni filtrate: {len(filt)}")

    def on_select_prep_centre(self, event=None):
        sel = self.tree_pc.selection()
        if not sel:
            return
        pc = sel[0]
        for i in self.tree_pc_dates.get_children():
            self.tree_pc_dates.delete(i)
        for i in self.tree_pc_cands.get_children():
            self.tree_pc_cands.delete(i)

        rec = self._pc_agg_cache.get(pc)
        if not rec:
            return
        self._pc_date_keys = {}

        # Ordina per anno/mese decrescente
        for idx, (s, clist) in enumerate(rec["sess_objs"]):
            s_key = self.engine.make_session_key(s)
            iid = f"sess_{idx}"
            self._pc_date_keys[iid] = (s, clist)
            cc_set = sorted(list(set(c.get("campaign_code", "") for c in clist if c.get("campaign_code"))))
            cc_str = ", ".join(cc_set) if cc_set else "-"
            c_cnt = len(clist) if clist else (int(s.get("confermati", 0)) or int(s.get("salvati", 0)) or int(s.get("totale_iscritti", 0)))
            extra_val = self.engine.get_session_extra_cost(s)
            self.tree_pc_dates.insert("", "end", iid=iid, values=(
                s.get("data_esame", ""), s.get("anno_accademico", ""), s.get("livello_standard", ""),
                s.get("modalita", ""), c_cnt, cc_str, f"€ {extra_val:.2f}"
            ))

    def on_select_pc_date(self, event=None):
        sel = self.tree_pc_dates.selection()
        if not sel:
            return
        iid = sel[0]
        for i in self.tree_pc_cands.get_children():
            self.tree_pc_cands.delete(i)
        s, clist = self._pc_date_keys.get(iid, (None, []))
        if not s:
            return
        self._selected_session_key = self.engine.make_session_key(s)
        self.ent_sess_extra.delete(0, "end")
        self.ent_sess_extra.insert(0, f"{self.engine.get_session_extra_cost(s):.2f}")

        for c in clist:
            self.tree_pc_cands.insert("", "end", values=(
                c.get("candidate_number", ""),
                c.get("first_name", ""),
                c.get("last_name", ""),
                c.get("candidate_type", ""),
                c.get("campaign_code", "") or "-"
            ))

    def save_selected_session_extra(self):
        if not self._selected_session_key:
            messagebox.showinfo("Seleziona una data", "Seleziona prima una sessione nella tabella centrale.")
            return
        try:
            val = float(self.ent_sess_extra.get().replace(",", ".").strip())
            self.engine.session_extra_map[self._selected_session_key] = val
            self.engine.save_config()
            self.on_select_prep_centre()
            messagebox.showinfo("Salvato", f"Costo extra di € {val:.2f} salvato per la sessione.")
        except Exception as e:
            messagebox.showerror("Valore non valido", f"Inserisci un numero valido: {e}")

    # =========================================================================
    # LOGICA TAB 3: ADMIN PANEL
    # =========================================================================
    def _current_admin_profile(self):
        sel = self.adm_year.get()
        if sel.startswith("Default"):
            return None
        return sel

    def populate_admin_tab(self):
        for i in self.tree_adm.get_children():
            self.tree_adm.delete(i)

        ay = self._current_admin_profile()
        y_cfg = self.engine.yearly_lists.get(ay, {}) if ay else {}
        c_costs = y_cfg.get("costi_cambridge", self.engine.cambridge_costs)
        s_fees = y_cfg.get("tariffe_standard_center", self.engine.standard_fees)
        i_fees = y_cfg.get("tariffe_isp_center", self.engine.isp_fees)

        for lvl in self.engine.cambridge_costs.keys():
            c = float(c_costs.get(lvl, self.engine.cambridge_costs.get(lvl, 0.0)))
            s = float(s_fees.get(lvl, self.engine.standard_fees.get(lvl, 0.0)))
            i = float(i_fees.get(lvl, self.engine.isp_fees.get(lvl, 0.0)))
            self.tree_adm.insert("", "end", iid=lvl, values=(lvl, f"{c:.2f}", f"{s:.2f}", f"{i:.2f}"))

        self.ent_ay_start.delete(0, "end")
        self.ent_ay_start.insert(0, self.engine.academic_calendar.get("inizio_gg_mm", "01/08"))
        self.ent_ay_end.delete(0, "end")
        self.ent_ay_end.insert(0, self.engine.academic_calendar.get("fine_gg_mm", "31/07"))

        tb = self.engine.travel_bands
        for ent, k, d in [
            (self.ent_tr30, "entro_30_km", 5.0), (self.ent_tr60, "entro_60_km", 9.0),
            (self.ent_tr80, "entro_80_km", 11.0), (self.ent_tr90, "entro_90_km", 13.0)
        ]:
            ent.delete(0, "end")
            ent.insert(0, f"{float(tb.get(k, d)):.2f}")

        self.ent_min_cands.delete(0, "end")
        self.ent_min_cands.insert(0, str(self.engine.extra_costs.get("soglia_minima_candidati_sessione", 20)))
        self.ent_conguaglio.delete(0, "end")
        self.ent_conguaglio.insert(0, f"{float(self.engine.extra_costs.get('conguaglio_default_sotto_soglia', 0.0)):.2f}")

    def on_select_admin_level(self, event=None):
        sel = self.tree_adm.selection()
        if not sel:
            return
        lvl = sel[0]
        vals = self.tree_adm.item(lvl, "values")
        self.lbl_edit_lvl.config(text=lvl)
        self.ent_adm_cost.delete(0, "end")
        self.ent_adm_cost.insert(0, vals[1])
        self.ent_adm_std.delete(0, "end")
        self.ent_adm_std.insert(0, vals[2])
        self.ent_adm_isp.delete(0, "end")
        self.ent_adm_isp.insert(0, vals[3])

    def apply_admin_level_edit(self):
        lvl = self.lbl_edit_lvl.cget("text")
        if lvl not in self.engine.cambridge_costs:
            return
        try:
            c = float(self.ent_adm_cost.get().replace(",", "."))
            s = float(self.ent_adm_std.get().replace(",", "."))
            i = float(self.ent_adm_isp.get().replace(",", "."))
        except Exception as e:
            messagebox.showerror("Errore", f"Inserisci importi numerici validi: {e}")
            return

        ay = self._current_admin_profile()
        if ay is None:
            self.engine.cambridge_costs[lvl] = c
            self.engine.standard_fees[lvl] = s
            self.engine.isp_fees[lvl] = i
        else:
            prof = self.engine.yearly_lists.setdefault(ay, {
                "costi_cambridge": dict(self.engine.cambridge_costs),
                "tariffe_standard_center": dict(self.engine.standard_fees),
                "tariffe_isp_center": dict(self.engine.isp_fees),
            })
            prof["costi_cambridge"][lvl] = c
            prof["tariffe_standard_center"][lvl] = s
            prof["tariffe_isp_center"][lvl] = i

        self.populate_admin_tab()

    def assign_pc_travel(self):
        pc = self.cb_adm_pc.get().strip()
        band = self.cb_adm_band.get()
        if not pc:
            messagebox.showinfo("Info", "Seleziona o scrivi il nome di un Preparation Centre.")
            return
        self.engine.prep_travel_map[pc] = band
        self.engine.save_config()
        self.refresh_revision_tab()
        messagebox.showinfo("Salvato", f"Fascia '{band}' assegnata a:\n{pc}")

    def save_admin_config(self):
        try:
            self.engine.academic_calendar["inizio_gg_mm"] = self.ent_ay_start.get().strip()
            self.engine.academic_calendar["fine_gg_mm"] = self.ent_ay_end.get().strip()
            self.engine.travel_bands["entro_30_km"] = float(self.ent_tr30.get().replace(",", "."))
            self.engine.travel_bands["entro_60_km"] = float(self.ent_tr60.get().replace(",", "."))
            self.engine.travel_bands["entro_80_km"] = float(self.ent_tr80.get().replace(",", "."))
            self.engine.travel_bands["entro_90_km"] = float(self.ent_tr90.get().replace(",", "."))
            self.engine.extra_costs["soglia_minima_candidati_sessione"] = int(self.ent_min_cands.get().strip())
            self.engine.extra_costs["conguaglio_default_sotto_soglia"] = float(self.ent_conguaglio.get().replace(",", "."))
            self.engine.save_config()
            self.refresh_revision_tab()
            messagebox.showinfo("Configurazione Salvata", "Listini, calendario accademico e trasferte salvati correttamente.")
        except Exception as e:
            messagebox.showerror("Errore Salvataggio", str(e))

    # =========================================================================
    # AZIONI REPORT & SINCRONIZZAZIONE PORTALE
    # =========================================================================
    def _set_busy(self, busy, status_text):
        state = "disabled" if busy else "normal"
        self.after(0, lambda: self.btn_fast.config(state=state))
        self.after(0, lambda: self.btn_sync.config(state=state))
        self.after(0, lambda: self.btn_deep.config(state=state))
        self.after(0, lambda: self.lbl_status.config(text=status_text))
        if busy:
            self.after(0, lambda: self.progress.start(12))
        else:
            self.after(0, self.progress.stop)

    def run_fast_report(self):
        self._set_busy(True, "Generazione Excel in corso...")
        def task():
            try:
                self.load_databases()
                filt = self.get_filtered_main_sessions()
                desc = f"A.A. {self.cb_ay_from.get()}-{self.cb_ay_to.get()} | Anno {self.cb_cal_year.get()} | Mese {self.cb_cal_month.get()}"
                self.log_message(f"\n--- GENERAZIONE REPORT EXCEL ({len(filt)} sessioni) ---")
                create_full_report(filt, self.engine, self.output_excel_path, candidates_db=self.candidates_db, filter_desc=desc)
                self.log_message(f"SUCCESS: Salvato {self.output_excel_path}")
                self.after(0, lambda: messagebox.showinfo("Report Pronto", f"Report Excel generato con successo!\n\n{self.output_excel_path}"))
            except Exception as e:
                self.log_message(f"ERRORE: {e}")
                self.after(0, lambda: messagebox.showerror("Errore", str(e)))
            finally:
                self._set_busy(False, "Pronto.")
        threading.Thread(target=task, daemon=True).start()

    def run_portal_sync(self):
        email, pwd = self.ent_email.get().strip(), self.ent_pass.get().strip()
        if not email or not pwd:
            messagebox.showwarning("Dati mancanti", "Inserisci email e password.")
            return
        self._set_busy(True, "Sincronizzazione Current Bookings...")
        def task():
            try:
                from cecp_sync import sync_portal
                self.log_message("\n--- SINCRONIZZAZIONE CURRENT BOOKINGS (READ-ONLY) ---")
                sync_portal(email, pwd, log_cb=self.log_message, data_dir=CURRENT_DIR)
                self.after(0, self.refresh_all_views)
                self.after(0, lambda: messagebox.showinfo("Sincronizzato", "Current Bookings aggiornate con successo!"))
            except Exception as e:
                self.log_message(f"ERRORE Sync: {e}")
                self.after(0, lambda: messagebox.showerror("Errore Sync", str(e)))
            finally:
                self._set_busy(False, "Pronto.")
        threading.Thread(target=task, daemon=True).start()

    def run_deep_candidate_sync(self):
        email, pwd = self.ent_email.get().strip(), self.ent_pass.get().strip()
        if not email or not pwd:
            messagebox.showwarning("Dati mancanti", "Inserisci email e password.")
            return
        filt = self.get_filtered_main_sessions()
        if not messagebox.askyesno(
            "Conferma Estrazione Candidati & Prep Centres",
            f"Verranno ispezionate in modalità STRICT READ-ONLY le {len(filt)} sessioni filtrate per estrarre:\n"
            "• Candidati reali (Interni vs Esterni)\n"
            "• Preparation Centres (incluse nuove scuole)\n"
            "• Campaign Code (20IT0001 / 20IT0008)\n\n"
            "Il salvataggio è progressivo dopo ogni sessione. Procedere?"
        ):
            return
        self._set_busy(True, "Estrazione dettagli candidati dal portale...")
        def task():
            try:
                from cecp_sync import sync_deep_candidates
                self.log_message(f"\n--- ESTRAZIONE PROFONDA CANDIDATI ({len(filt)} sessioni) ---")
                sync_deep_candidates(email, pwd, filt, log_cb=self.log_message, data_dir=CURRENT_DIR, only_missing=True)
                self.after(0, self.refresh_all_views)
                self.after(0, lambda: messagebox.showinfo("Estrazione Completata", "Dettagli candidati, Preparation Centres e Campaign Code aggiornati!"))
            except Exception as e:
                self.log_message(f"ERRORE Estrazione: {e}")
                self.after(0, lambda: messagebox.showerror("Errore", str(e)))
            finally:
                self._set_busy(False, "Pronto.")
        threading.Thread(target=task, daemon=True).start()

    def open_excel_file(self):
        if os.path.exists(self.output_excel_path):
            os.startfile(self.output_excel_path)
        else:
            messagebox.showinfo("Info", "Genera prima il report Excel.")

    def open_output_folder(self):
        os.startfile(CURRENT_DIR)

if __name__ == "__main__":
    app = CECPReportingApp()
    app.mainloop()

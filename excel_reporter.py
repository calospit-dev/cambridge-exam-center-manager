import json
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

NAVY_HEADER = "1B4B8A"      # Clean Cambridge Blue
LIGHT_NAVY = "2D66B0"
GOLD_ACCENT = "C5A059"
LIGHT_BG = "F4F7FA"
WHITE = "FFFFFF"
LIGHT_GREEN = "D4EDDA"
DARK_GREEN = "155724"
LIGHT_RED = "F8D7DA"
DARK_RED = "721C24"

font_title = Font(name="Calibri", size=15, bold=True, color=WHITE)
font_subtitle = Font(name="Calibri", size=10, italic=True, color=WHITE)
font_header = Font(name="Calibri", size=11, bold=True, color=WHITE)
font_bold = Font(name="Calibri", size=11, bold=True, color="1E293B")
font_normal = Font(name="Calibri", size=10, color="1E293B")
font_kpi_val = Font(name="Calibri", size=17, bold=True, color=NAVY_HEADER)
font_kpi_lbl = Font(name="Calibri", size=9, bold=True, color="475569")

fill_navy = PatternFill(start_color=NAVY_HEADER, end_color=NAVY_HEADER, fill_type="solid")
fill_light_navy = PatternFill(start_color=LIGHT_NAVY, end_color=LIGHT_NAVY, fill_type="solid")
fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
fill_kpi = PatternFill(start_color=LIGHT_BG, end_color=LIGHT_BG, fill_type="solid")
fill_total = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

thin_border_side = Side(style='thin', color='CBD5E1')
border_all = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
border_top_thick = Border(top=Side(style='medium', color=NAVY_HEADER), bottom=Side(style='double', color=NAVY_HEADER))

align_center = Alignment(horizontal="center", vertical="center")
align_left = Alignment(horizontal="left", vertical="center")
align_right = Alignment(horizontal="right", vertical="center")

FMT_CURRENCY = '€ #,##0.00'
FMT_INTEGER = '#,##0'
FMT_PERCENT = '0.0%'

def auto_fit_columns(ws, min_width=12, max_width=45):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.coordinate in ws.merged_cells:
                continue
            val = cell.value
            if val is not None:
                val_str = str(val)
                if '\n' in val_str:
                    val_str = max(val_str.split('\n'), key=len)
                max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, min_width), max_width)

def style_table_header(ws, row_idx, col_start, col_end, fill_color=fill_navy):
    for c in range(col_start, col_end + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = font_header
        cell.fill = fill_color
        cell.alignment = align_center
        cell.border = border_all
    ws.row_dimensions[row_idx].height = 25

def create_full_report(sessions, business_engine, output_filepath, candidates_db=None, filter_desc="Tutti i periodi"):
    if candidates_db is None:
        candidates_db = {}

    wb = openpyxl.Workbook()

    # Aggregazioni preliminari
    by_year = {}
    by_level = {}
    prep_stats = {}  # prep_name -> {years: {ay: count}, total_cands: int, sessions_set: set, rev: float, internal: int, external: int}
    seg_by_year = {}  # ay -> {internal: int, external: int, estimated: int, rev_int: float, rev_ext: float}

    tot_sessions = len(sessions)
    tot_cands = 0
    tot_rev = 0.0
    tot_cost = 0.0
    tot_extra = 0.0
    tot_profit = 0.0
    sessions_below_20 = 0
    sessions_with_real_cands = 0

    for s in sessions:
        s_key = business_engine.make_session_key(s)
        s_cands = candidates_db.get(s_key, [])
        if s_cands:
            sessions_with_real_cands += 1

        fin = business_engine.compute_session_financials(s, session_candidates=s_cands if s_cands else None)
        ay = s.get("anno_accademico", "Altro")
        lvl = s.get("livello_standard", "Altro")
        cands = fin["candidati_conteggiati"]

        if 0 < cands < int(business_engine.extra_costs.get("soglia_minima_candidati_sessione", 20)):
            sessions_below_20 += 1

        # Anno
        if ay not in by_year:
            by_year[ay] = {"sessions": 0, "cands": 0, "rev": 0.0, "cost": 0.0, "extra": 0.0, "profit": 0.0}
        by_year[ay]["sessions"] += 1
        by_year[ay]["cands"] += cands
        by_year[ay]["rev"] += fin["ricavi_totali"]
        by_year[ay]["cost"] += fin["costi_cambridge_totali"]
        by_year[ay]["extra"] += fin["costi_extra_totali"]
        by_year[ay]["profit"] += fin["utile_netto"]

        # Livello
        if lvl not in by_level:
            by_level[lvl] = {"sessions": 0, "cands": 0, "rev": 0.0, "cost": 0.0, "profit": 0.0}
        by_level[lvl]["sessions"] += 1
        by_level[lvl]["cands"] += cands
        by_level[lvl]["rev"] += fin["ricavi_totali"]
        by_level[lvl]["cost"] += fin["costi_cambridge_totali"]
        by_level[lvl]["profit"] += fin["utile_netto"]

        # Segmentazione & Prep Centres reali dai candidati estratti
        if ay not in seg_by_year:
            seg_by_year[ay] = {"internal": 0, "external": 0, "pending": 0, "rev_int": 0.0, "rev_ext": 0.0}

        if s_cands:
            for c in s_cands:
                pc = c.get("preparation_centre", "").strip() or "Non specificato"
                ctype = c.get("candidate_type", "").lower()
                is_int = ("internal" in ctype) or ("internal" in pc.lower() and "external" not in ctype)
                cf = business_engine.compute_candidate_financials(lvl, c)

                if pc not in prep_stats:
                    prep_stats[pc] = {"years": {}, "total_cands": 0, "sessions": set(), "rev": 0.0, "internal": 0, "external": 0}
                prep_stats[pc]["years"][ay] = prep_stats[pc]["years"].get(ay, 0) + 1
                prep_stats[pc]["total_cands"] += 1
                prep_stats[pc]["sessions"].add(s_key)
                prep_stats[pc]["rev"] += cf["prezzo_vendita_unitario"]
                if is_int:
                    prep_stats[pc]["internal"] += 1
                    seg_by_year[ay]["internal"] += 1
                    seg_by_year[ay]["rev_int"] += cf["prezzo_vendita_unitario"]
                else:
                    prep_stats[pc]["external"] += 1
                    seg_by_year[ay]["external"] += 1
                    seg_by_year[ay]["rev_ext"] += cf["prezzo_vendita_unitario"]
        else:
            seg_by_year[ay]["pending"] += cands

        tot_cands += cands
        tot_rev += fin["ricavi_totali"]
        tot_cost += fin["costi_cambridge_totali"]
        tot_extra += fin["costi_extra_totali"]
        tot_profit += fin["utile_netto"]

    margin_overall_pct = (tot_profit / tot_rev) if tot_rev > 0 else 0.0
    avg_margin_cand = (tot_profit / tot_cands) if tot_cands > 0 else 0.0

    # -------------------------------------------------------------
    # FOGLIO 1: DASHBOARD DIREZIONALE & BUSINESS PLANNER
    # -------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "📊 Dashboard Direzionale"
    ws1.views.sheetView[0].showGridLines = True

    ws1.merge_cells("A1:I2")
    ws1["A1"].value = "CENTRO ESAMI CAMBRIDGE IT000 - REPORT DIREZIONALE & BUSINESS PLANNER"
    ws1["A1"].font = font_title
    ws1["A1"].fill = fill_navy
    ws1["A1"].alignment = align_center

    ws1.merge_cells("A3:I3")
    ws1["A3"].value = f"Filtro attivo: {filter_desc} | Sessioni con dettaglio candidati reale: {sessions_with_real_cands}/{tot_sessions}"
    ws1["A3"].font = font_subtitle
    ws1["A3"].fill = fill_light_navy
    ws1["A3"].alignment = align_center
    ws1.row_dimensions[3].height = 20

    kpis = [
        ("CANDIDATI TOTALI", tot_cands, FMT_INTEGER, "A", "B"),
        ("SESSIONI TOTALI", tot_sessions, FMT_INTEGER, "C", "D"),
        ("FATTURATO TOTALE", tot_rev, FMT_CURRENCY, "E", "F"),
        ("UTILE NETTO", tot_profit, FMT_CURRENCY, "G", "H"),
    ]
    for lbl, val, fmt, c1, c2 in kpis:
        ws1.merge_cells(f"{c1}5:{c2}5")
        ws1[f"{c1}5"].value = lbl
        ws1[f"{c1}5"].font = font_kpi_lbl
        ws1[f"{c1}5"].alignment = align_center
        ws1[f"{c1}5"].fill = fill_kpi

        ws1.merge_cells(f"{c1}6:{c2}6")
        ws1[f"{c1}6"].value = val
        ws1[f"{c1}6"].font = font_kpi_val
        ws1[f"{c1}6"].alignment = align_center
        ws1[f"{c1}6"].fill = fill_kpi
        ws1[f"{c1}6"].number_format = fmt

        for row in range(5, 7):
            for col in range(openpyxl.utils.column_index_from_string(c1), openpyxl.utils.column_index_from_string(c2) + 1):
                ws1.cell(row=row, column=col).border = border_all

    # KPI Business Planner in I5:I6
    ws1["I5"].value = "UTILE MEDIO / CAND."
    ws1["I5"].font = font_kpi_lbl
    ws1["I5"].alignment = align_center
    ws1["I5"].fill = fill_kpi
    ws1["I5"].border = border_all
    ws1["I6"].value = avg_margin_cand
    ws1["I6"].font = font_kpi_val
    ws1["I6"].alignment = align_center
    ws1["I6"].fill = fill_kpi
    ws1["I6"].number_format = FMT_CURRENCY
    ws1["I6"].border = border_all

    start_row = 9
    ws1.cell(row=start_row, column=1, value="RIEPILOGO ECONOMICO E CRESCITA YoY PER ANNO ACCADEMICO").font = font_bold
    headers_y = [
        "Anno Accademico", "N. Sessioni", "Candidati", "Fatturato (€)",
        "Quota Cambridge (€)", "Costi Extra (€)", "Utile Netto (€)", "Margine %", "Crescita Cand. YoY"
    ]
    h_row = start_row + 1
    for i, h in enumerate(headers_y, 1):
        ws1.cell(row=h_row, column=i, value=h)
    style_table_header(ws1, h_row, 1, len(headers_y))

    cur_row = h_row + 1
    sorted_years = sorted(by_year.keys())
    prev_cands = None
    for ay in sorted_years:
        d = by_year[ay]
        pct = (d["profit"] / d["rev"]) if d["rev"] > 0 else 0.0
        yoy = ((d["cands"] - prev_cands) / prev_cands) if (prev_cands and prev_cands > 0) else None
        prev_cands = d["cands"]

        row_vals = [ay, d["sessions"], d["cands"], d["rev"], d["cost"], d["extra"], d["profit"], pct, yoy if yoy is not None else "-"]
        for col_idx, val in enumerate(row_vals, 1):
            cell = ws1.cell(row=cur_row, column=col_idx, value=val)
            cell.font = font_normal
            cell.border = border_all
            if cur_row % 2 == 1:
                cell.fill = fill_zebra
            if col_idx == 1:
                cell.alignment = align_center
            elif col_idx in [2, 3]:
                cell.alignment = align_right
                cell.number_format = FMT_INTEGER
            elif col_idx in [4, 5, 6, 7]:
                cell.alignment = align_right
                cell.number_format = FMT_CURRENCY
            elif col_idx in [8, 9]:
                cell.alignment = align_right
                if isinstance(val, float):
                    cell.number_format = FMT_PERCENT
        cur_row += 1

    ws1.cell(row=cur_row, column=1, value="TOTALE COMPLESSIVO").alignment = align_center
    ws1.cell(row=cur_row, column=2, value=tot_sessions).number_format = FMT_INTEGER
    ws1.cell(row=cur_row, column=3, value=tot_cands).number_format = FMT_INTEGER
    ws1.cell(row=cur_row, column=4, value=tot_rev).number_format = FMT_CURRENCY
    ws1.cell(row=cur_row, column=5, value=tot_cost).number_format = FMT_CURRENCY
    ws1.cell(row=cur_row, column=6, value=tot_extra).number_format = FMT_CURRENCY
    ws1.cell(row=cur_row, column=7, value=tot_profit).number_format = FMT_CURRENCY
    ws1.cell(row=cur_row, column=8, value=margin_overall_pct).number_format = FMT_PERCENT
    ws1.cell(row=cur_row, column=9, value=f"Sessioni <20 cand: {sessions_below_20}").alignment = align_center
    for col_idx in range(1, len(headers_y) + 1):
        c = ws1.cell(row=cur_row, column=col_idx)
        c.font = font_bold
        c.fill = fill_total
        c.border = border_top_thick
        if 1 < col_idx < 9:
            c.alignment = align_right

    auto_fit_columns(ws1)

    # -------------------------------------------------------------
    # FOGLIO 2: REDDITIVITÀ PER LIVELLO
    # -------------------------------------------------------------
    ws2 = wb.create_sheet(title="🎯 Redditività per Livello")
    ws2.views.sheetView[0].showGridLines = True
    ws2.merge_cells("A1:K2")
    ws2["A1"].value = "ANALISI DI REDDITIVITÀ PER LIVELLO DI ESAME CAMBRIDGE"
    ws2["A1"].font = font_title
    ws2["A1"].fill = fill_navy
    ws2["A1"].alignment = align_center

    headers_lvl = [
        "Livello Cambridge", "N. Sessioni", "Candidati",
        "Costo Cambridge (€)", "Tariffa Std (€)", "Tariffa ISP (€)",
        "Margine Std (€)", "Margine ISP (€)",
        "Fatturato (€)", "Costi Cambridge (€)", "Utile Netto (€)"
    ]
    for i, h in enumerate(headers_lvl, 1):
        ws2.cell(row=4, column=i, value=h)
    style_table_header(ws2, 4, 1, len(headers_lvl))

    cur_row2 = 5
    for lvl in sorted(by_level.keys(), key=lambda k: by_level[k]["profit"], reverse=True):
        d = by_level[lvl]
        p_std = business_engine.get_unit_prices(lvl, campaign_code=None)
        p_isp = business_engine.get_unit_prices(lvl, campaign_code="20IT0001")
        row_vals = [
            lvl, d["sessions"], d["cands"],
            p_std["quota_cambridge"], p_std["tariffa_base_center"], p_isp["tariffa_base_center"],
            p_std["margine_unitario"], p_isp["margine_unitario"],
            d["rev"], d["cost"], d["profit"]
        ]
        for col_idx, val in enumerate(row_vals, 1):
            cell = ws2.cell(row=cur_row2, column=col_idx, value=val)
            cell.font = font_normal
            cell.border = border_all
            if cur_row2 % 2 == 1:
                cell.fill = fill_zebra
            if col_idx == 1:
                cell.alignment = align_left
            elif col_idx in [2, 3]:
                cell.alignment = align_right
                cell.number_format = FMT_INTEGER
            else:
                cell.alignment = align_right
                cell.number_format = FMT_CURRENCY
        cur_row2 += 1

    # Riga Totale Complessivo Livelli
    ws2.cell(row=cur_row2, column=1, value="TOTALE COMPLESSIVO").alignment = align_left
    ws2.cell(row=cur_row2, column=2, value=tot_sessions).number_format = FMT_INTEGER
    ws2.cell(row=cur_row2, column=3, value=tot_cands).number_format = FMT_INTEGER
    ws2.cell(row=cur_row2, column=9, value=tot_rev).number_format = FMT_CURRENCY
    ws2.cell(row=cur_row2, column=10, value=tot_cost).number_format = FMT_CURRENCY
    ws2.cell(row=cur_row2, column=11, value=tot_profit).number_format = FMT_CURRENCY
    for c_i in range(1, len(headers_lvl) + 1):
        c = ws2.cell(row=cur_row2, column=c_i)
        c.font = font_bold
        c.fill = fill_total
        c.border = border_top_thick
        if c_i > 1:
            c.alignment = align_right
    auto_fit_columns(ws2)

    # -------------------------------------------------------------
    # FOGLIO 3: PREPARATION CENTRES (REGISTRO & TENDER DOSSIER)
    # -------------------------------------------------------------
    ws3 = wb.create_sheet(title="🏫 Preparation Centres")
    ws3.views.sheetView[0].showGridLines = True
    academic_years = sorted(list(set(["2019/2020", "2020/2021", "2021/2022", "2022/2023", "2023/2024", "2024/2025", "2025/2026", "2026/2027"] + sorted_years)))
    headers_prep = ["Preparation Centre", "Tipologia", "Città / Sede", "Email Contatto", "Fascia Trasferta", "N. Sessioni"] + academic_years + ["Totale Candidati", "Stato Attività"]
    end_col_let = get_column_letter(len(headers_prep))
    ws3.merge_cells(f"A1:{end_col_let}2")
    ws3["A1"].value = "PREPARATION CENTRES — REGISTRO UFFICIALE & MONITORAGGIO VOLUMI PER GARE / TENDER"
    ws3["A1"].font = font_title
    ws3["A1"].fill = fill_navy
    ws3["A1"].alignment = align_center

    for i, h in enumerate(headers_prep, 1):
        ws3.cell(row=4, column=i, value=h)
    style_table_header(ws3, 4, 1, len(headers_prep))

    # Costruisci dizionario unificato centri (anagrafica configurata + candidati estratti)
    all_pcs_map = {}
    for reg_pc in getattr(business_engine, "prep_centres_registry", []):
        pname = reg_pc["nome"]
        all_pcs_map[pname] = {
            "years": {},
            "total_cands": 0,
            "sessions": set(),
            "rev": 0.0,
            "tipo": reg_pc.get("tipo", "Scuola Statale (ISP)"),
            "citta": reg_pc.get("citta", ""),
            "email": reg_pc.get("email", ""),
            "fascia": reg_pc.get("fascia_trasferta", "nessuna")
        }

    # Integra con prep_stats reali
    for pc, st in prep_stats.items():
        if pc not in all_pcs_map:
            all_pcs_map[pc] = {
                "years": st["years"],
                "total_cands": st["total_cands"],
                "sessions": st["sessions"],
                "rev": st["rev"],
                "tipo": "Scuola Statale (ISP)" if "scuola" in pc.lower() or "i.c." in pc.lower() or "liceo" in pc.lower() else "Partner / Privato",
                "citta": "Sede Partner",
                "email": "",
                "fascia": business_engine.get_prep_travel_band(pc)
            }
        else:
            all_pcs_map[pc]["years"].update(st["years"])
            all_pcs_map[pc]["total_cands"] += st["total_cands"]
            all_pcs_map[pc]["sessions"].update(st["sessions"])
            all_pcs_map[pc]["rev"] += st["rev"]

    cur_row3 = 5
    for pc in sorted(all_pcs_map.keys(), key=lambda k: all_pcs_map[k]["total_cands"], reverse=True):
        st = all_pcs_map[pc]
        ws3.cell(row=cur_row3, column=1, value=pc).border = border_all
        ws3.cell(row=cur_row3, column=2, value=st["tipo"]).border = border_all
        ws3.cell(row=cur_row3, column=3, value=st["citta"]).border = border_all
        ws3.cell(row=cur_row3, column=4, value=st["email"]).border = border_all
        ws3.cell(row=cur_row3, column=5, value=st["fascia"]).border = border_all
        ws3.cell(row=cur_row3, column=5).alignment = align_center
        ws3.cell(row=cur_row3, column=6, value=len(st["sessions"])).border = border_all
        ws3.cell(row=cur_row3, column=6).alignment = align_right
        ws3.cell(row=cur_row3, column=6).number_format = FMT_INTEGER

        recent_count = 0
        for y_i, ay in enumerate(academic_years, 7):
            cnt = st["years"].get(ay, 0)
            if ay in ("2025/2026", "2026/2027"):
                recent_count += cnt
            c = ws3.cell(row=cur_row3, column=y_i, value=cnt)
            c.border = border_all
            c.alignment = align_right
            c.number_format = FMT_INTEGER
            if cnt == 0:
                c.font = Font(name="Calibri", size=10, color="94A3B8")

        tot_col_idx = 7 + len(academic_years)
        c_tot = ws3.cell(row=cur_row3, column=tot_col_idx, value=st["total_cands"])
        c_tot.font = font_bold
        c_tot.alignment = align_right
        c_tot.number_format = FMT_INTEGER
        c_tot.border = border_all

        stato = "ATTIVO" if recent_count > 0 else "INATTIVO (0 recenti)"
        c_stat = ws3.cell(row=cur_row3, column=tot_col_idx + 1, value=stato)
        c_stat.font = Font(name="Calibri", size=10, bold=True, color=DARK_GREEN if "ATTIVO" in stato else DARK_RED)
        c_stat.alignment = align_center
        c_stat.border = border_all
        c_stat.fill = PatternFill(start_color=LIGHT_GREEN if "ATTIVO" in stato else LIGHT_RED, fill_type="solid")
        cur_row3 += 1

    auto_fit_columns(ws3)

    # -------------------------------------------------------------
    # FOGLIO 4: INTERNI VS PRIVATI (DATI REALI)
    # -------------------------------------------------------------
    ws4 = wb.create_sheet(title="👥 Interni vs Privati")
    ws4.views.sheetView[0].showGridLines = True
    ws4.merge_cells("A1:H2")
    ws4["A1"].value = "CANDIDATI INTERNI INTERNAL VS PRIVATI / SCUOLE ESTERNE"
    ws4["A1"].font = font_title
    ws4["A1"].fill = fill_navy
    ws4["A1"].alignment = align_center

    headers_seg = ["Anno Accademico", "Interni", "Esterni / Privati", "Da Sincronizzare", "Totale", "% Interni", "Ricavi Interni (€)", "Ricavi Esterni (€)"]
    for i, h in enumerate(headers_seg, 1):
        ws4.cell(row=4, column=i, value=h)
    style_table_header(ws4, 4, 1, len(headers_seg))

    cur_row4 = 5
    tot_seg_int = 0
    tot_seg_ext = 0
    tot_seg_pend = 0
    tot_seg_rev_int = 0.0
    tot_seg_rev_ext = 0.0

    for ay in sorted_years:
        sg = seg_by_year.get(ay, {"internal": 0, "external": 0, "pending": 0, "rev_int": 0.0, "rev_ext": 0.0})
        real_tot = sg["internal"] + sg["external"]
        tot_ay = real_tot + sg["pending"]
        pct_i = (sg["internal"] / real_tot) if real_tot > 0 else 0.0
        row_vals = [ay, sg["internal"], sg["external"], sg["pending"], tot_ay, pct_i, sg["rev_int"], sg["rev_ext"]]
        
        tot_seg_int += sg["internal"]
        tot_seg_ext += sg["external"]
        tot_seg_pend += sg["pending"]
        tot_seg_rev_int += sg["rev_int"]
        tot_seg_rev_ext += sg["rev_ext"]

        for col_idx, val in enumerate(row_vals, 1):
            c = ws4.cell(row=cur_row4, column=col_idx, value=val)
            c.font = font_normal
            c.border = border_all
            if col_idx == 1:
                c.alignment = align_center
            elif col_idx in [2, 3, 4, 5]:
                c.alignment = align_right
                c.number_format = FMT_INTEGER
            elif col_idx == 6:
                c.alignment = align_right
                c.number_format = FMT_PERCENT
            else:
                c.alignment = align_right
                c.number_format = FMT_CURRENCY
        cur_row4 += 1

    # Totale Complessivo Interni vs Privati
    tot_seg_real = tot_seg_int + tot_seg_ext
    tot_seg_grand = tot_seg_real + tot_seg_pend
    pct_i_grand = (tot_seg_int / tot_seg_real) if tot_seg_real > 0 else 0.0
    ws4.cell(row=cur_row4, column=1, value="TOTALE COMPLESSIVO").alignment = align_center
    ws4.cell(row=cur_row4, column=2, value=tot_seg_int).number_format = FMT_INTEGER
    ws4.cell(row=cur_row4, column=3, value=tot_seg_ext).number_format = FMT_INTEGER
    ws4.cell(row=cur_row4, column=4, value=tot_seg_pend).number_format = FMT_INTEGER
    ws4.cell(row=cur_row4, column=5, value=tot_seg_grand).number_format = FMT_INTEGER
    ws4.cell(row=cur_row4, column=6, value=pct_i_grand).number_format = FMT_PERCENT
    ws4.cell(row=cur_row4, column=7, value=tot_seg_rev_int).number_format = FMT_CURRENCY
    ws4.cell(row=cur_row4, column=8, value=tot_seg_rev_ext).number_format = FMT_CURRENCY
    for col_idx in range(1, len(headers_seg) + 1):
        c = ws4.cell(row=cur_row4, column=col_idx)
        c.font = font_bold
        c.fill = fill_total
        c.border = border_top_thick
        if col_idx > 1 and col_idx != 6:
            c.alignment = align_right
    auto_fit_columns(ws4)

    # -------------------------------------------------------------
    # FOGLIO 5: REGISTRO ECONOMICO SESSIONI
    # -------------------------------------------------------------
    ws5 = wb.create_sheet(title="📋 Registro Economico Sessioni")
    ws5.views.sheetView[0].showGridLines = True
    ws5.merge_cells("A1:P2")
    ws5["A1"].value = f"REGISTRO ANALITICO ECONOMICO SESSIONI ({tot_sessions} RECORD)"
    ws5["A1"].font = font_title
    ws5["A1"].fill = fill_navy
    ws5["A1"].alignment = align_center

    headers_sess = [
        "N°", "Data Esame", "Anno Accademico", "Mese", "Sessione", "Livello Standard",
        "Modalità", "Candidati", "Fonte Dati", "Campaign Code", "Tariffa Applicata",
        "Trasferte (€)", "Costi Extra (€)", "Fatturato (€)", "Costo Cambridge (€)", "Utile Netto (€)"
    ]
    for i, h in enumerate(headers_sess, 1):
        ws5.cell(row=4, column=i, value=h)
    style_table_header(ws5, 4, 1, len(headers_sess))

    cur_row5 = 5
    for idx, s in enumerate(sessions, 1):
        s_key = business_engine.make_session_key(s)
        s_cands = candidates_db.get(s_key, [])
        fin = business_engine.compute_session_financials(s, session_candidates=s_cands if s_cands else None)
        row_vals = [
            idx, s.get("data_esame", ""), s.get("anno_accademico", ""), s.get("mese_anno", ""),
            s.get("esame_completo", ""), s.get("livello_standard", ""), s.get("modalita", ""),
            fin["candidati_conteggiati"], fin["fonte_calcolo"], fin["campaign_codes"], fin["tipo_tariffa"],
            fin["trasferta_totale"], fin["costi_extra_totali"], fin["ricavi_totali"],
            fin["costi_cambridge_totali"], fin["utile_netto"]
        ]
        for col_idx, val in enumerate(row_vals, 1):
            c = ws5.cell(row=cur_row5, column=col_idx, value=val)
            c.font = font_normal
            c.border = border_all
            if cur_row5 % 2 == 1:
                c.fill = fill_zebra
            if col_idx in [1, 2, 3, 4, 7, 10]:
                c.alignment = align_center
            elif col_idx in [5, 6, 9, 11]:
                c.alignment = align_left
            elif col_idx == 8:
                c.alignment = align_right
                c.number_format = FMT_INTEGER
            else:
                c.alignment = align_right
                c.number_format = FMT_CURRENCY
        cur_row5 += 1
    auto_fit_columns(ws5)

    # -------------------------------------------------------------
    # FOGLIO 6: ELENCO ANALITICO CANDIDATI
    # -------------------------------------------------------------
    ws6 = wb.create_sheet(title="🧑‍🎓 Elenco Analitico Candidati")
    ws6.views.sheetView[0].showGridLines = True
    ws6.merge_cells("A1:L2")
    ws6["A1"].value = "ELENCO ANALITICO CANDIDATI ESTRATTI DAL PORTALE CECP"
    ws6["A1"].font = font_title
    ws6["A1"].fill = fill_navy
    ws6["A1"].alignment = align_center

    headers_cand = [
        "Data Esame", "Anno Accademico", "Livello", "N. Candidato", "Nome", "Cognome",
        "Tipo Candidato", "Preparation Centre", "Campaign Code", "Tariffa Applicata (€)",
        "Costo Cambridge (€)", "Margine (€)"
    ]
    for i, h in enumerate(headers_cand, 1):
        ws6.cell(row=4, column=i, value=h)
    style_table_header(ws6, 4, 1, len(headers_cand))

    cur_row6 = 5
    for s in sessions:
        s_key = business_engine.make_session_key(s)
        s_cands = candidates_db.get(s_key, [])
        lvl = s.get("livello_standard", "Altro")
        for c_rec in s_cands:
            cf = business_engine.compute_candidate_financials(lvl, c_rec)
            row_vals = [
                s.get("data_esame", ""), s.get("anno_accademico", ""), lvl,
                c_rec.get("candidate_number", ""), c_rec.get("first_name", ""), c_rec.get("last_name", ""),
                c_rec.get("candidate_type", ""), c_rec.get("preparation_centre", ""),
                c_rec.get("campaign_code", "") or "-",
                cf["prezzo_vendita_unitario"], cf["quota_cambridge"], cf["margine_unitario"]
            ]
            for col_idx, val in enumerate(row_vals, 1):
                cell = ws6.cell(row=cur_row6, column=col_idx, value=val)
                cell.font = font_normal
                cell.border = border_all
                if col_idx >= 10:
                    cell.alignment = align_right
                    cell.number_format = FMT_CURRENCY
            cur_row6 += 1
    auto_fit_columns(ws6)

    # -------------------------------------------------------------
    # FOGLIO 7: LISTINO & TARIFFE CONFIG
    # -------------------------------------------------------------
    ws7 = wb.create_sheet(title="⚙️ Listino & Tariffe Config")
    ws7.views.sheetView[0].showGridLines = True
    ws7.merge_cells("A1:G2")
    ws7["A1"].value = "LISTINO UFFICIALE TASSE D'ISCRIZIONE, COSTI CAMBRIDGE & FASCE TRASFERTA"
    ws7["A1"].font = font_title
    ws7["A1"].fill = fill_navy
    ws7["A1"].alignment = align_center

    headers_cfg = ["Livello Esame", "Costo Cambridge (€)", "Tariffa Privati Std (€)", "Margine Std (€)", "Tariffa Scuole ISP (€)", "Margine ISP (€)", "Codici Campagna ISP"]
    for i, h in enumerate(headers_cfg, 1):
        ws7.cell(row=4, column=i, value=h)
    style_table_header(ws7, 4, 1, len(headers_cfg))

    cur_row7 = 5
    codes_str = ", ".join(sorted(list(business_engine.isp_campaign_codes)))
    for lvl, cost in business_engine.cambridge_costs.items():
        std = float(business_engine.standard_fees.get(lvl, 0.0))
        isp = float(business_engine.isp_fees.get(lvl, 0.0))
        row_vals = [lvl, float(cost), std, std - float(cost), isp, isp - float(cost), codes_str if isp > 0 else "-"]
        for col_idx, val in enumerate(row_vals, 1):
            c = ws7.cell(row=cur_row7, column=col_idx, value=val)
            c.font = font_normal
            c.border = border_all
            if col_idx in [2, 3, 4, 5, 6]:
                c.alignment = align_right
                c.number_format = FMT_CURRENCY
        cur_row7 += 1
    auto_fit_columns(ws7)

    wb.save(output_filepath)
    return output_filepath

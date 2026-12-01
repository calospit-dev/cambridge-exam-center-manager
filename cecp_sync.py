import os
import time
import json
from playwright.sync_api import sync_playwright

def log(msg, callback=None):
    ts = time.strftime('%H:%M:%S')
    entry = f"[{ts}] {msg}"
    print(entry, flush=True)
    if callback:
        callback(entry)

def get_bookings_frame(page, timeout=35):
    start = time.time()
    while time.time() - start < timeout:
        for f in page.frames:
            if 'Z_POR_BOOKINGS' in f.url:
                return f
        page.wait_for_timeout(1000)
    return None

def open_bookings_frame(page):
    page.wait_for_timeout(6000)
    for attempt in range(2):
        b = page.locator('text="Bookings"').first
        if b.count() > 0:
            b.click()
        fr = get_bookings_frame(page, timeout=25)
        if fr:
            return fr
    return None

def normalize_level(name):
    if not name:
        return 'Altro'
    u = name.upper()
    if 'STARTERS' in u:
        return 'YLE Starters (Pre-A1)'
    elif 'MOVERS' in u:
        return 'YLE Movers (A1)'
    elif 'FLYERS' in u:
        return 'YLE Flyers (A2)'
    elif 'KEY' in u or 'KET' in u or ('A2' in u and 'FLYERS' not in u):
        return 'A2 Key (KET)'
    elif 'PRELIMINARY' in u or 'PET' in u or 'B1' in u:
        return 'B1 Preliminary (PET)'
    elif 'FIRST' in u or 'FCE' in u or 'B2' in u:
        return 'B2 First (FCE)'
    elif 'ADVANCED' in u or 'CAE' in u or 'C1' in u:
        return 'C1 Advanced (CAE)'
    elif 'PROFICIENCY' in u or 'CPE' in u or 'C2' in u:
        return 'C2 Proficiency (CPE)'
    elif 'TKT' in u:
        return 'TKT (Teaching Knowledge Test)'
    return name

def _parse_session_key(d_str, e_name, sess_ampm="AM"):
    return f"{d_str}|{e_name}|{sess_ampm}"

def _extract_candidates_from_entries_frame(target_frame):
    """Estrae tutte le righe candidati dalla vista Entries in sola lettura, evitando duplicati da tabelle nidificate."""
    return target_frame.evaluate("""() => {
        const results = [];
        const seen = new Set();
        const candidateCells = document.querySelectorAll('td[cc="2"]');
        for (const cCell of candidateCells) {
            const tr = cCell.closest('tr');
            if (!tr) continue;
            const getCol = (ccVal) => {
                const td = tr.querySelector(`:scope > td[cc="${ccVal}"]`) || tr.querySelector(`td[cc="${ccVal}"]`);
                if (!td) return '';
                return (td.innerText || '').replace(/\\u00a0/g, ' ').trim();
            };
            const num = getCol(2);
            const fname = getCol(3);
            const lname = getCol(4);
            const dob = getCol(5);
            const key = `${num}|${fname}|${lname}|${dob}`;
            if (seen.has(key)) continue;
            seen.add(key);
            if (!num && !fname && !lname) continue;
            results.push({
                candidate_number: num,
                first_name: fname,
                last_name: lname,
                date_of_birth: dob,
                gender: getCol(6),
                entry_status: getCol(7),
                candidate_type: getCol(8),
                preparation_centre: getCol(9),
                campaign_code: getCol(10),
                packing_code: getCol(13),
                confirmation_status: getCol(14)
            });
        }
        return results;
    }""")

def _safe_close_browser(browser):
    try:
        browser.close()
    except Exception:
        pass

def _select_historical_month(page, target_frame, year_str, month_name_en, log_cb=None):
    """Naviga nel menu a cascata di Historical bookings per anno e mese usando #WD25."""
    try:
        menu_top = target_frame.locator('#WD25').first
        if menu_top.count() == 0:
            log("DEBUG: #WD25 non trovato nel frame", log_cb)
            return False
        m_txt = menu_top.inner_text()
        if 'Current' in m_txt:
            menu_top.click()
            page.wait_for_timeout(1200)
            target_frame.locator('text="Historical bookings"').first.click()
            page.wait_for_timeout(5000)

        target_frame.locator('#WD25').first.click()
        page.wait_for_timeout(1000)

        row_year = target_frame.locator(f'.lsMnuTable:visible tr:has-text("{year_str}")').first
        if row_year.count() == 0:
            row_year = target_frame.locator(f'tr:has-text("{year_str}")').first
        if row_year.count() == 0:
            log(f"DEBUG: Anno {year_str} non trovato nel menu", log_cb)
            return False

        row_year.hover()
        page.wait_for_timeout(1000)

        month_row = target_frame.locator(f'.lsMnuTable:visible tr:has-text("{month_name_en}")').first
        if month_row.count() == 0 or not month_row.is_visible():
            page.keyboard.press("ArrowRight")
            page.wait_for_timeout(800)
            month_row = target_frame.locator(f'.lsMnuTable:visible tr:has-text("{month_name_en}")').last

        if month_row.count() == 0 or not month_row.is_visible():
            log(f"DEBUG: Mese {month_name_en} non visibile", log_cb)
            return False

        month_row.click()
        page.wait_for_timeout(4500)
        return True
    except Exception as ex:
        log(f"DEBUG err _select_historical_month: {ex}", log_cb)
        return False

def sync_portal(email, password, start_year=2019, end_year=2026, log_cb=None, data_dir=None):
    if data_dir is None:
        data_dir = os.path.dirname(os.path.abspath(__file__))

    log("Avvio browser Playwright (Modalità STRICT READ-ONLY)...", log_cb)
    extracted_sessions = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(viewport={'width': 1600, 'height': 1000})
        page = context.new_page()

        log("Connessione al portale Cambridge CECP...", log_cb)
        page.goto('https://centres.cambridgeenglish.org/irj/portal', wait_until='domcontentloaded')
        page.wait_for_selector('input[name="j_username"]', timeout=20000)
        page.fill('input[name="j_username"]', email)
        page.fill('input[name="j_password"]', password)
        page.click('#login_submit')
        page.wait_for_selector('text="Bookings"', state='visible', timeout=30000)

        log("Accesso alla sezione Bookings...", log_cb)
        target_frame = open_bookings_frame(page)
        if not target_frame:
            raise Exception("Impossibile caricare il frame Z_POR_BOOKINGS.")
        page.wait_for_timeout(4000)

        log("Estrazione sessioni correnti (Current Bookings)...", log_cb)
        rows = target_frame.locator('tr').all()
        for r in rows:
            txt = r.inner_text().strip()
            if not txt or 'Date of exam' in txt or 'Select a status' in txt:
                continue
            cols = [c.strip() for c in txt.split('\t') if c.strip()]
            if len(cols) >= 5 and '/' in cols[0]:
                d_str = cols[0]
                e_name = cols[1]
                parts = d_str.split('/')
                if len(parts) == 3:
                    m, y = int(parts[1]), int(parts[2])
                    ay = f"{y}/{y+1}" if m >= 8 else f"{y-1}/{y}"
                    m_str = f"{y}-{m:02d}"
                else:
                    ay, m_str = "Altro", ""

                conf = 0
                for c in cols[2:]:
                    if c.isdigit():
                        conf = int(c)

                extracted_sessions.append({
                    "data_esame": d_str,
                    "anno_accademico": ay,
                    "mese_anno": m_str,
                    "esame_completo": e_name,
                    "livello_standard": normalize_level(e_name),
                    "modalita": "Computer Based" if "DIGITAL" in e_name.upper() else "Paper Based",
                    "sessione": "AM",
                    "stato_booking": "Confirmed",
                    "salvati": 0,
                    "inviati": 0,
                    "confermati": conf,
                    "totale_iscritti": conf,
                    "fonte_menu": "Current bookings"
                })

        log(f"Estratte {len(extracted_sessions)} sessioni correnti.", log_cb)

        raw_db_path = os.path.join(data_dir, "sessioni_estratte_raw.json")
        existing_data = []
        if os.path.exists(raw_db_path):
            with open(raw_db_path, "r", encoding="utf-8") as f:
                existing_data = json.load(f)

        known_keys = set()
        merged = []
        for s in extracted_sessions + existing_data:
            k = (s.get("data_esame"), s.get("esame_completo"), s.get("confermati"))
            if k not in known_keys:
                known_keys.add(k)
                merged.append(s)

        log(f"Totale sessioni nel database: {len(merged)}", log_cb)
        with open(raw_db_path, "w", encoding="utf-8") as f:
            json.dump(merged, f, indent=2, ensure_ascii=False)

        _safe_close_browser(browser)
        return merged

def sync_deep_candidates(email, password, target_sessions, log_cb=None, data_dir=None, only_missing=True):
    """
    Entra nel dettaglio di ciascuna sessione selezionata (solo lettura) per estrarre:
    Candidate number, Name, Candidate type (Internal/External), Preparation centre, Campaign code.
    Salva incrementalmente in candidati_dettagliati_raw.json.
    """
    if data_dir is None:
        data_dir = os.path.dirname(os.path.abspath(__file__))

    cand_db_path = os.path.join(data_dir, "candidati_dettagliati_raw.json")
    cand_db = {}
    if os.path.exists(cand_db_path):
        with open(cand_db_path, "r", encoding="utf-8") as f:
            cand_db = json.load(f)

    # Raggruppiamo le sessioni da estrarre per mese_anno
    months_map = {}
    for s in target_sessions:
        key = _parse_session_key(s.get("data_esame", ""), s.get("esame_completo", ""), s.get("sessione", "AM"))
        if only_missing and key in cand_db and len(cand_db[key]) > 0:
            continue
        if int(s.get("confermati", 0)) == 0 and int(s.get("salvati", 0)) == 0 and int(s.get("totale_iscritti", 0)) == 0:
            continue
        ma = s.get("mese_anno", "")
        if ma:
            months_map.setdefault(ma, []).append(s)

    if not months_map:
        log("Tutte le sessioni selezionate hanno già il dettaglio candidati salvato.", log_cb)
        return cand_db

    month_names = {
        "01": "January", "02": "February", "03": "March", "04": "April",
        "05": "May", "06": "June", "07": "July", "08": "August",
        "09": "September", "10": "October", "11": "November", "12": "December"
    }

    log(f"Avvio estrazione profonda candidati per {len(months_map)} mesi (STRICT READ-ONLY)...", log_cb)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(viewport={'width': 1600, 'height': 1000})
        page = context.new_page()

        page.goto('https://centres.cambridgeenglish.org/irj/portal', wait_until='domcontentloaded')
        page.wait_for_selector('input[name="j_username"]', timeout=20000)
        page.fill('input[name="j_username"]', email)
        page.fill('input[name="j_password"]', password)
        page.click('#login_submit')
        page.wait_for_selector('text="Bookings"', state='visible', timeout=30000)

        target_frame = open_bookings_frame(page)
        if not target_frame:
            raise Exception("Impossibile caricare il frame Z_POR_BOOKINGS.")
        page.wait_for_timeout(4000)

        for ma in sorted(months_map.keys(), reverse=True):
            y_str, m_num = ma.split("-")
            m_en = month_names.get(m_num, "")
            log(f"--- Apertura mese {ma} ({m_en} {y_str}) ---", log_cb)

            # Verifica se siamo su Current bookings o Historical
            is_current_only = all(s.get("fonte_menu") == "Current bookings" for s in months_map[ma])
            if not is_current_only:
                ok = _select_historical_month(page, target_frame, y_str, m_en, log_cb=log_cb)
                if not ok:
                    log(f"Mese {ma} non trovato nel menu Historical, salto.", log_cb)
                    continue

            # Espandi Show all se presente
            try:
                sa = target_frame.locator('div[ct="B"]:has-text("Show all")').first
                if sa.count() > 0 and sa.is_visible():
                    sa.click()
                    page.wait_for_timeout(2000)
            except Exception:
                pass

            # Scorri le righe della tabella e clicca i link numerici delle sessioni richieste
            for s in months_map[ma]:
                d_str = s.get("data_esame", "")
                e_name = s.get("esame_completo", "")
                s_key = _parse_session_key(d_str, e_name, s.get("sessione", "AM"))

                try:
                    # Trova la riga corrispondente a data_esame + esame_completo
                    row_loc = target_frame.locator("tr").filter(has_text=d_str).filter(has_text=e_name).first
                    if row_loc.count() == 0 and not is_current_only:
                        # Se il ritorno su Schedule ha resettato il mese, riseleziona il mese
                        _select_historical_month(page, target_frame, y_str, m_en, log_cb=log_cb)
                        try:
                            sa = target_frame.locator('div[ct="B"]:has-text("Show all")').first
                            if sa.count() > 0 and sa.is_visible():
                                sa.click()
                                page.wait_for_timeout(2000)
                        except Exception:
                            pass
                        row_loc = target_frame.locator("tr").filter(has_text=d_str).filter(has_text=e_name).first
                    if row_loc.count() == 0:
                        log(f"  Riga non trovata per {d_str} - {e_name}", log_cb)
                        continue
                    links = row_loc.locator("a.lsLink, a.urLnk").all()
                    clicked = False
                    for lnk in links:
                        l_txt = lnk.inner_text().strip()
                        if l_txt.isdigit() and int(l_txt) > 0:
                            lnk.click()
                            page.wait_for_timeout(5000)
                            clicked = True
                            break
                    if not clicked:
                        continue

                    # Se presente Show all nella vista Entries, cliccalo
                    try:
                        sa_entries = target_frame.locator('#WD0215, div[ct="B"]:has-text("Show all")').first
                        if sa_entries.count() > 0 and sa_entries.is_visible():
                            sa_entries.click()
                            page.wait_for_timeout(2500)
                    except Exception:
                        pass

                    cands = _extract_candidates_from_entries_frame(target_frame)
                    cand_db[s_key] = cands
                    log(f"  Estratti {len(cands)} candidati per {d_str} - {e_name}", log_cb)

                    # Salva subito su disco
                    with open(cand_db_path, "w", encoding="utf-8") as f:
                        json.dump(cand_db, f, indent=2, ensure_ascii=False)

                    # Torna alla scheda Schedule o ricarica Bookings
                    sched_tab = target_frame.locator('div[title="Schedule"], span:text-is("Schedule")').first
                    if sched_tab.count() > 0:
                        sched_tab.click()
                        page.wait_for_timeout(3000)
                    else:
                        page.locator('text="Bookings"').first.click()
                        page.wait_for_timeout(3000)

                    target_frame = open_bookings_frame(page)
                    if not target_frame:
                        page.locator('text="Bookings"').first.click()
                        target_frame = open_bookings_frame(page)

                except Exception as ex:
                    log(f"  Avviso su sessione {s_key}: {ex}", log_cb)
                    try:
                        page.locator('text="Bookings"').first.click()
                        target_frame = open_bookings_frame(page)
                    except Exception:
                        pass

        _safe_close_browser(browser)
    return cand_db

import json
import os

class BusinessEngine:
    def __init__(self, config_path=None):
        if config_path is None:
            base_dir = os.path.dirname(os.path.abspath(__file__))
            config_path = os.path.join(base_dir, "config_tariffe.json")
        self.config_path = config_path
        self.load_config()

    def load_config(self):
        with open(self.config_path, "r", encoding="utf-8") as f:
            self.config = json.load(f)

        self.cambridge_costs = self.config.get("costi_cambridge", {})
        self.standard_fees = self.config.get("tariffe_standard_center", {})
        self.isp_fees = self.config.get("tariffe_isp_center", {})
        self.isp_campaign_codes = set(self.config.get("campaign_codes_isp", ["20IT0001", "20IT0008"]))
        self.travel_bands = self.config.get("fasce_trasferta_km", {})
        self.extra_costs = self.config.get("costi_extra_standard", {})
        self.prep_travel_map = self.config.get("trasferte_per_prep_centre", {})
        self.session_extra_map = self.config.get("costi_extra_per_sessione", {})
        self.yearly_lists = self.config.get("listini_per_anno", {})
        self.academic_calendar = self.config.get("calendario_accademico_standard", {"inizio_gg_mm": "01/08", "fine_gg_mm": "31/07"})
        self.prep_centres_registry = self.config.get("anagrafica_preparation_centres", [])

    def save_config(self):
        self.config["costi_cambridge"] = self.cambridge_costs
        self.config["tariffe_standard_center"] = self.standard_fees
        self.config["tariffe_isp_center"] = self.isp_fees
        self.config["campaign_codes_isp"] = sorted(list(self.isp_campaign_codes))
        self.config["fasce_trasferta_km"] = self.travel_bands
        self.config["costi_extra_standard"] = self.extra_costs
        self.config["trasferte_per_prep_centre"] = self.prep_travel_map
        self.config["costi_extra_per_sessione"] = self.session_extra_map
        self.config["listini_per_anno"] = self.yearly_lists
        self.config["calendario_accademico_standard"] = self.academic_calendar
        self.config["anagrafica_preparation_centres"] = self.prep_centres_registry
        with open(self.config_path, "w", encoding="utf-8") as f:
            json.dump(self.config, f, indent=2, ensure_ascii=False)

    @staticmethod
    def make_session_key(session):
        return f"{session.get('data_esame', '')}|{session.get('esame_completo', '')}|{session.get('sessione', 'AM')}"

    def is_isp_campaign(self, campaign_code):
        if not campaign_code:
            return False
        code = str(campaign_code).strip().upper()
        if not code or code in ("NONE", "-", "N/A"):
            return False
        return code in self.isp_campaign_codes or "ISP" in code or code.startswith("20IT")

    def get_prep_travel_band(self, prep_centre_name):
        if not prep_centre_name:
            return "nessuna"
        return self.prep_travel_map.get(prep_centre_name, "nessuna")

    def get_session_extra_cost(self, session):
        key = self.make_session_key(session)
        return float(self.session_extra_map.get(key, 0.0))

    def get_unit_prices(self, level, campaign_code=None, travel_distance_band=None, anno_accademico=None):
        y_cfg = self.yearly_lists.get(anno_accademico, {}) if anno_accademico else {}
        c_costs = y_cfg.get("costi_cambridge", self.cambridge_costs)
        s_fees = y_cfg.get("tariffe_standard_center", self.standard_fees)
        i_fees = y_cfg.get("tariffe_isp_center", self.isp_fees)

        cost_cambridge = float(c_costs.get(level, self.cambridge_costs.get(level, 0.0)))
        is_isp = self.is_isp_campaign(campaign_code)

        if is_isp:
            fee_selling = float(i_fees.get(level, self.isp_fees.get(level, 0.0)))
            tariff_type = "ISP (Scuola Statale)"
        else:
            fee_selling = float(s_fees.get(level, self.standard_fees.get(level, 0.0)))
            tariff_type = "Standard (Privati)"

        travel_unit = 0.0
        if travel_distance_band and travel_distance_band in self.travel_bands:
            travel_unit = float(self.travel_bands[travel_distance_band])

        fee_selling_total = fee_selling + travel_unit
        unit_margin = fee_selling_total - cost_cambridge
        unit_margin_pct = (unit_margin / fee_selling_total * 100) if fee_selling_total > 0 else 0.0

        return {
            "livello": level,
            "tipo_tariffa": tariff_type,
            "is_isp": is_isp,
            "quota_cambridge": cost_cambridge,
            "tariffa_base_center": fee_selling,
            "trasferta_unitaria": travel_unit,
            "prezzo_vendita_unitario": fee_selling_total,
            "margine_unitario": unit_margin,
            "margine_unitario_pct": unit_margin_pct,
        }

    def compute_candidate_financials(self, level, candidate_record, anno_accademico=None):
        cc = candidate_record.get("campaign_code", "")
        pc = candidate_record.get("preparation_centre", "")
        band = self.get_prep_travel_band(pc)
        return self.get_unit_prices(level, campaign_code=cc, travel_distance_band=band, anno_accademico=anno_accademico)

    def compute_session_financials(
        self,
        session,
        campaign_code=None,
        travel_distance_band=None,
        extra_costs_amount=None,
        session_candidates=None,
    ):
        level = session.get("livello_standard", "Altro")
        if extra_costs_amount is None:
            extra_costs_amount = self.get_session_extra_cost(session)
        tot_extra = float(extra_costs_amount)

        if session_candidates:
            cands = len(session_candidates)
            tot_revenue = 0.0
            tot_cambridge = 0.0
            tot_trasferta = 0.0
            isp_count = 0
            codes_found = set()
            prep_centres_found = set()

            for cand in session_candidates:
                cc = cand.get("campaign_code", "")
                if cc:
                    codes_found.add(cc)
                pc = cand.get("preparation_centre", "")
                if pc:
                    prep_centres_found.add(pc)
                p = self.compute_candidate_financials(level, cand, anno_accademico=session.get("anno_accademico"))
                tot_revenue += p["prezzo_vendita_unitario"]
                tot_cambridge += p["quota_cambridge"]
                tot_trasferta += p["trasferta_unitaria"]
                if p["is_isp"]:
                    isp_count += 1

            min_cands = int(self.extra_costs.get("soglia_minima_candidati_sessione", 20))
            if 0 < cands < min_cands:
                tot_revenue += float(self.extra_costs.get("conguaglio_default_sotto_soglia", 0.0))

            net_margin = tot_revenue - tot_cambridge - tot_extra
            margin_pct = (net_margin / tot_revenue * 100) if tot_revenue > 0 else 0.0
            avg_price = (tot_revenue / cands) if cands > 0 else 0.0
            avg_cost = (tot_cambridge / cands) if cands > 0 else 0.0

            if isp_count == cands and cands > 0:
                tariff_lbl = "ISP (Reale)"
            elif isp_count > 0:
                tariff_lbl = f"Mista ({isp_count} ISP / {cands - isp_count} Std)"
            else:
                tariff_lbl = "Standard (Reale)"

            return {
                "candidati_conteggiati": cands,
                "fonte_calcolo": "Reale (Da candidati)",
                "tipo_tariffa": tariff_lbl,
                "campaign_codes": ", ".join(sorted(codes_found)) if codes_found else "-",
                "prep_centres": ", ".join(sorted(prep_centres_found)) if prep_centres_found else "-",
                "is_isp": isp_count > 0,
                "prezzo_unitario_internal": round(avg_price, 2),
                "costo_unitario_cambridge": round(avg_cost, 2),
                "trasferta_totale": round(tot_trasferta, 2),
                "margine_unitario": round(avg_price - avg_cost, 2),
                "ricavi_totali": round(tot_revenue, 2),
                "costi_cambridge_totali": round(tot_cambridge, 2),
                "costi_extra_totali": round(tot_extra, 2),
                "utile_netto": round(net_margin, 2),
                "margine_netto_pct": round(margin_pct, 1),
            }

        cands = int(session.get("confermati", 0))
        if cands == 0 and int(session.get("salvati", 0)) > 0:
            cands = int(session.get("salvati", 0))
        if cands == 0 and int(session.get("totale_iscritti", 0)) > 0:
            cands = int(session.get("totale_iscritti", 0))

        cc = campaign_code if campaign_code is not None else session.get("campaign_code", "")
        pricing = self.get_unit_prices(level, cc, travel_distance_band, anno_accademico=session.get("anno_accademico"))

        tot_revenue = pricing["prezzo_vendita_unitario"] * cands
        tot_cambridge = pricing["quota_cambridge"] * cands
        tot_trasferta = pricing["trasferta_unitaria"] * cands

        min_cands = int(self.extra_costs.get("soglia_minima_candidati_sessione", 20))
        if 0 < cands < min_cands:
            tot_revenue += float(self.extra_costs.get("conguaglio_default_sotto_soglia", 0.0))

        net_margin = tot_revenue - tot_cambridge - tot_extra
        margin_pct = (net_margin / tot_revenue * 100) if tot_revenue > 0 else 0.0

        return {
            "candidati_conteggiati": cands,
            "fonte_calcolo": "Stimato (Sessione)",
            "tipo_tariffa": pricing["tipo_tariffa"],
            "campaign_codes": cc if cc else "-",
            "prep_centres": session.get("prep_centre_principale", "-"),
            "is_isp": pricing["is_isp"],
            "prezzo_unitario_internal": pricing["prezzo_vendita_unitario"],
            "costo_unitario_cambridge": pricing["quota_cambridge"],
            "trasferta_totale": round(tot_trasferta, 2),
            "margine_unitario": pricing["margine_unitario"],
            "ricavi_totali": round(tot_revenue, 2),
            "costi_cambridge_totali": round(tot_cambridge, 2),
            "costi_extra_totali": round(tot_extra, 2),
            "utile_netto": round(net_margin, 2),
            "margine_netto_pct": round(margin_pct, 1),
        }

    @staticmethod
    def filter_sessions(sessions, ay_from=None, ay_to=None, cal_year=None, cal_month=None, status=None):
        def ay_start(ay_str):
            try:
                return int(str(ay_str).split("/")[0])
            except Exception:
                return 0

        min_ay = ay_start(ay_from) if ay_from and ay_from != "Tutti" else 0
        max_ay = ay_start(ay_to) if ay_to and ay_to != "Tutti" else 9999

        out = []
        for s in sessions:
            y_ay = ay_start(s.get("anno_accademico", ""))
            if not (min_ay <= y_ay <= max_ay):
                continue

            mese_anno = s.get("mese_anno", "")
            if cal_year and cal_year != "Tutti":
                if not mese_anno.startswith(str(cal_year)):
                    continue
            if cal_month and cal_month != "Tutti":
                m_part = mese_anno.split("-")[1] if "-" in mese_anno else ""
                if m_part != str(cal_month).zfill(2):
                    continue

            if status and status != "Tutti":
                if str(s.get("stato_booking", "")).lower() != str(status).lower():
                    continue

            out.append(s)
        return out

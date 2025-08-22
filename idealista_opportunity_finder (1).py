# -*- coding: utf-8 -*-
"""
Idealista Opportunity Finder — API & Scrape modes
=================================================
- Modo API: usa el API oficial de Idealista (recomendado).
- Modo Scrape (opcional, bajo tu responsabilidad): descarga HTML público de listados y extrae campos básicos.
  * Respeta robots.txt y TOS. Ajusta rate limiting y selectores según cambios de la web.
  * Para evitar crawling agresivo, lo ideal es pasar **URLs de búsqueda** bien acotadas (ciudad/barrio) y **límite de páginas**.

Genera informe en Excel y CSV, aplicando:
- Filtro de barrios trabajadores (whitelist) y exclusión de conflictivos (blacklist).
- Filtro de liquidez: >= min_sale anuncios de venta y >= min_rent de alquiler en el radio/ciudad.
- Cálculo de bruta, neta, cash-on-cash, TIR y score.

Instalación:
pip install requests pandas numpy openpyxl beautifulsoup4 python-dateutil

Uso ejemplos:
API:
python idealista_opportunity_finder.py --mode api --api-key TU_KEY --api-secret TU_SECRET \
  --cities "madrid,alicante,valencia,guadalajara" --radius-km 35 --min-sale 70 --min-rent 15 \
  --output informe_api.xlsx

Scrape (pasando URLs de búsqueda de venta y alquiler separadas por comas):
python idealista_opportunity_finder.py --mode scrape \
  --sale-search-urls "https://www.idealista.com/venta-viviendas/madrid/..." \
  --rent-search-urls "https://www.idealista.com/alquiler-viviendas/madrid/..." \
  --max-pages 5 \
  --output informe_scrape.xlsx

También puedes pasar un JSON con reglas de barrios:
--rules-json reglas.json

Estructura reglas.json:
{
  "madrid": { "whitelist": ["carabanchel","usera"], "blacklist": ["cañada real"] },
  "valencia": { "whitelist": ["patraix"], "blacklist": [] }
}
"""
import os
import sys
import re
import json
import math
import time
import base64
import argparse
from dataclasses import dataclass, asdict
from typing import List, Dict, Any, Optional, Tuple

import requests
from bs4 import BeautifulSoup
import pandas as pd
import numpy as np
from dateutil import tz

# ----------------------------- Config por defecto -----------------------------

CITY_CENTERS = {
    "madrid": (40.4168, -3.7038),
    "alcala de henares": (40.4819, -3.3635),
    "guadalajara": (40.632, -3.1619),
    "valencia": (39.4699, -0.3763),
    "alicante": (38.3452, -0.4810),
    "san sebastian de los reyes": (40.5443, -3.6265),
    "alcobendas": (40.5373, -3.6370),
    "getafe": (40.3083, -3.7327),
    "leganes": (40.3319, -3.7685),
    "alcorcon": (40.3459, -3.8249),
    "mostoles": (40.3223, -3.8640),
    "fuenlabrada": (40.2902, -3.8035),
    "parla": (40.2360, -3.7676),
    "valdemoro": (40.1900, -3.6789),
    "rivas-vaciamadrid": (40.3261, -3.5111),
    "coslada": (40.4238, -3.5650),
    "torrejon de ardoz": (40.4554, -3.4751),
    "tres cantos": (40.6000, -3.7167),
    "pozuelo de alarcon": (40.4469, -3.8136),
    "majadahonda": (40.4735, -3.8718),
    "las rozas de madrid": (40.4929, -3.8737),
    "boadilla del monte": (40.4050, -3.8767),
    "arganda del rey": (40.3000, -3.4458),
    "pinto": (40.2417, -3.6992),
    "paracuellos de jarama": (40.5037, -3.5267),
}

DEFAULT_PARAMS = {
    "ltv": 0.70,
    "annual_interest": 0.04,
    "mortgage_years": 30,
    "purchase_cost_pct": 0.10,
    "sale_cost_pct": 0.04,
    "rent_uplift_irav_pct": 0.022,
    "price_appreciation_pct": 0.01,
    "vacancy_pct": 0.05,
    "mgmt_fee_pct_rent": 0.05,
    "maintenance_pct_value": 0.0075,
    "ibi_eur": 350.0,
    "comunidad_eur": 600.0,
    "insurance_eur": 180.0,
    "horizon_years": 10,
    "min_net_yield": 0.04
}

DEFAULT_BARRIO_RULES = {
    "madrid": {
        "whitelist": ["carabanchel","usera","tetuan","latina","puente de vallecas","villaverde",
                      "ciudad lineal","hortaleza","san blas-canillejas","vicalvaro","villa de vallecas","arganzuela"],
        "blacklist": ["cañada real","pozo del tio raimundo","pan bendito","orcasur","plaza elíptica"]
    },
    "valencia": {
        "whitelist": ["l'olivereta","jesus","patraix","rascanya","benicalap","poblats maritims"],
        "blacklist": []
    },
    "alicante": {
        "whitelist": ["benalua","carolinas","san blas","ciudad de asis"],
        "blacklist": []
    }
}

# ----------------------------- Utilidades de cálculo -----------------------------

def monthly_payment(principal: float, annual_rate: float, years: int) -> float:
    r = annual_rate / 12.0
    n = years * 12
    if r == 0:
        return principal / n
    return principal * (r * (1 + r) ** n) / ((1 + r) ** n - 1)

def irr_cash_flows(cash_flows: List[float]) -> float:
    if all(cf >= 0 for cf in cash_flows) or all(cf <= 0 for cf in cash_flows):
        return float("nan")
    lo, hi = -0.99, 10.0
    for _ in range(200):
        mid = (lo + hi) / 2
        npv = sum(cf / ((1 + mid) ** t) for t, cf in enumerate(cash_flows))
        if npv > 0:
            lo = mid
        else:
            hi = mid
        if abs(npv) < 1e-7:
            break
    return (lo + hi) / 2

def estimate_rent_monthly(eur_m2_month: float, m2_utiles: float, state: str = "", floor: Optional[float] = None, elevator: Optional[str] = None) -> float:
    base = eur_m2_month * m2_utiles
    factor = 1.0
    st = (state or "").lower()
    elev = (elevator or "").lower()
    if "reformar" in st or "a reformar" in st:
        factor -= 0.10
    if elev in ["no","false","0"] or ("sin" in elev and "ascensor" in elev):
        if floor is not None and isinstance(floor, (int,float)) and floor >= 3:
            factor -= 0.08
    if floor is not None and isinstance(floor, (int,float)) and floor <= 1:
        factor -= 0.02
    return max(base * factor, base * 0.7)

def profitability_metrics(price_eur: float, rent_monthly: float, params: Dict[str, Any],
                          ibi: Optional[float]=None, comunidad: Optional[float]=None, insurance: Optional[float]=None,
                          maintenance_pct: Optional[float]=None, vacancy_pct: Optional[float]=None,
                          capex_eur: float = 0.0) -> Dict[str, Any]:
    if not price_eur or not rent_monthly or price_eur <= 0 or rent_monthly <= 0:
        return {"error": "precio o alquiler inválido"}
    ibi = params["ibi_eur"] if (ibi is None or (isinstance(ibi,float) and math.isnan(ibi))) else ibi
    comunidad = params["comunidad_eur"] if (comunidad is None or (isinstance(comunidad,float) and math.isnan(comunidad))) else comunidad
    insurance = params["insurance_eur"] if (insurance is None or (isinstance(insurance,float) and math.isnan(insurance))) else insurance
    maintenance_pct = params["maintenance_pct_value"] if (maintenance_pct is None or (isinstance(maintenance_pct,float) and math.isnan(maintenance_pct))) else maintenance_pct
    vacancy_pct = params["vacancy_pct"] if (vacancy_pct is None or (isinstance(vacancy_pct,float) and math.isnan(vacancy_pct))) else vacancy_pct

    rent_gross_year = rent_monthly * 12.0
    mgmt_fee = params["mgmt_fee_pct_rent"] * rent_gross_year
    vacancy = vacancy_pct * rent_gross_year
    maintenance = maintenance_pct * price_eur
    expenses_year = mgmt_fee + vacancy + ibi + comunidad + insurance + maintenance
    rent_net_year = rent_gross_year - expenses_year
    gross_yield = rent_gross_year / price_eur
    net_yield = rent_net_year / price_eur

    ltv = params["ltv"]
    debt = price_eur * ltv
    equity = price_eur * (1 - ltv) + params["purchase_cost_pct"] * price_eur + capex_eur
    ann_payment = monthly_payment(debt, params["annual_interest"], params["mortgage_years"]) * 12.0
    cash_flow_year = rent_net_year - ann_payment
    coc = cash_flow_year / equity if equity > 0 else float("nan")

    H = int(params["horizon_years"])
    rent_growth = params["rent_uplift_irav_pct"]
    price_growth = params["price_appreciation_pct"]
    sale_cost_pct = params["sale_cost_pct"]

    value = price_eur
    flows = [-equity]
    for t in range(1, H + 1):
        rent_year_t = rent_gross_year * ((1 + rent_growth) ** (t - 1))
        mgmt_t = params["mgmt_fee_pct_rent"] * rent_year_t
        vacancy_t = vacancy_pct * rent_year_t
        maint_t = maintenance_pct * value
        exp_t = mgmt_t + vacancy_t + ibi + comunidad + insurance + maint_t
        flows.append((rent_year_t - exp_t) - ann_payment)
        value *= (1 + price_growth)

    def remaining_debt(principal, annual_rate, years_total, years_elapsed):
        r = annual_rate / 12.0
        n = years_total * 12
        k = years_elapsed * 12
        if r == 0:
            return max(0.0, principal * (1 - k / n))
        A = monthly_payment(principal, annual_rate, years_total)
        rem = principal * ((1 + r) ** k) - A * (((1 + r) ** k - 1) / r)
        return max(0.0, rem)

    rem = remaining_debt(debt, params["annual_interest"], params["mortgage_years"], H)
    sale_net = value * (1 - sale_cost_pct) - rem
    flows[-1] += sale_net
    irr = irr_cash_flows(flows)
    return {
        "rent_gross_year": rent_gross_year,
        "expenses_year": expenses_year,
        "rent_net_year": rent_net_year,
        "gross_yield": gross_yield,
        "net_yield": net_yield,
        "annual_debt_service": ann_payment,
        "cash_on_cash": coc,
        "irr_annual": irr
    }

def barrio_allowed(city: str, barrio: str, rules: Dict[str, Any]) -> bool:
    if not barrio:
        return True
    city = (city or "").lower()
    b = (barrio or "").lower()
    cfg = rules.get(city, {})
    wl = [x.lower() for x in cfg.get("whitelist", [])]
    bl = [x.lower() for x in cfg.get("blacklist", [])]
    if bl and any(x in b for x in bl):
        return False
    if wl:
        return any(x in b for x in wl)
    return True

def score_property(row: Dict[str, Any]) -> float:
    parts = []
    parts.append(0.40 * min(max(row.get("net_yield", 0), 0), 0.15) / 0.15)
    parts.append(0.25 * min(max(row.get("gross_yield", 0), 0), 0.15) / 0.15)
    coc = row.get("cash_on_cash", 0) or 0
    irr = row.get("irr_annual", 0) or 0
    parts.append(0.20 * min(max(coc, 0), 0.20) / 0.20)
    parts.append(0.15 * min(max(irr, 0), 0.20) / 0.20)
    return 100.0 * sum(parts)

# ----------------------------- API MODE -----------------------------

IDEALISTA_OAUTH_URL = "https://api.idealista.com/oauth/token"
IDEALISTA_SEARCH_URL = "https://api.idealista.com/3.5/es/search"

class IdealistaClient:
    def __init__(self, api_key: str, api_secret: str, timeout: int = 15):
        self.api_key = api_key
        self.api_secret = api_secret
        self.timeout = timeout
        self._access_token = None
        self._token_expiry = 0

    def _auth_headers(self) -> Dict[str, str]:
        raw = f"{self.api_key}:{self.api_secret}".encode("utf-8")
        return {"Authorization": "Basic " + base64.b64encode(raw).decode("utf-8")}

    def _bearer_headers(self) -> Dict[str, str]:
        return {"Authorization": f"Bearer {self._access_token}"}

    def ensure_token(self):
        now = time.time()
        if self._access_token and now < self._token_expiry - 60:
            return
        data = {"grant_type": "client_credentials", "scope": "read"}
        resp = requests.post(IDEALISTA_OAUTH_URL, data=data, headers=self._auth_headers(), timeout=self.timeout)
        if resp.status_code != 200:
            raise RuntimeError(f"OAuth failed: {resp.status_code} {resp.text}")
        j = resp.json()
        self._access_token = j.get("access_token")
        self._token_expiry = now + int(j.get("expires_in", 3600))

    def search(self, **params) -> Dict[str, Any]:
        self.ensure_token()
        headers = self._bearer_headers()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
        resp = requests.post(IDEALISTA_SEARCH_URL, data=params, headers=headers, timeout=self.timeout)
        if resp.status_code != 200:
            raise RuntimeError(f"Search failed: {resp.status_code} {resp.text}")
        return resp.json()

def locality_counts_api(client: IdealistaClient, center: Tuple[float,float], radius_km: float,
                        max_pages: int = 10) -> Tuple[int,int]:
    def count(operation: str) -> int:
        total = 0
        for page in range(1, max_pages+1):
            payload = {
                "country": "es",
                "locale": "es",
                "operation": operation,
                "propertyType": "homes",
                "center": f"{center[0]},{center[1]}",
                "distance": int(radius_km*1000),
                "maxItems": 50,
                "numPage": page,
                "sort": "relevance"
            }
            try:
                res = client.search(**payload)
            except Exception as e:
                print(f"[WARN] API count {operation} page {page}: {e}")
                break
            elements = res.get("elementList", [])
            total += len(elements)
            if len(elements) < payload["maxItems"]:
                break
        return total
    return count("sale"), count("rent")

def fetch_listings_api(client: IdealistaClient, center: Tuple[float,float], radius_km: float,
                       operation: str, max_pages: int = 50) -> List[Dict[str, Any]]:
    results = []
    for page in range(1, max_pages+1):
        payload = {
            "country": "es",
            "locale": "es",
            "operation": operation,
            "propertyType": "homes",
            "center": f"{center[0]},{center[1]}",
            "distance": int(radius_km*1000),
            "maxItems": 50,
            "numPage": page,
            "sort": "relevance"
        }
        try:
            res = client.search(**payload)
        except Exception as e:
            print(f"[WARN] API fetch {operation} page {page}: {e}")
            break
        els = res.get("elementList", [])
        for el in els:
            results.append(el)
        if len(els) < payload["maxItems"]:
            break
    return results

# ----------------------------- SCRAPE MODE -----------------------------

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36"

def fetch(url: str, sleep_sec: float = 2.0) -> Optional[str]:
    time.sleep(sleep_sec)
    try:
        r = requests.get(url, headers={"User-Agent": UA}, timeout=20)
        if r.status_code == 200:
            return r.text
        print(f"[WARN] HTTP {r.status_code} {url}")
        return None
    except Exception as e:
        print(f"[WARN] fetch error {url}: {e}")
        return None

def parse_list_page(html: str, base_url: str) -> List[Dict[str, Any]]:
    """
    Intenta extraer tarjetas de resultados. Los selectores pueden cambiar.
    Ajusta 'item' y subselectores según la estructura real.
    """
    soup = BeautifulSoup(html, "html.parser")
    items = []
    # Patrones comunes (pueden variar)
    cards = soup.select("[data-adid]") or soup.select(".item") or soup.select("article")
    for c in cards:
        try:
            adid = c.get("data-adid") or c.get("data-id") or ""
            title_el = c.select_one("a.item-link, a.item-title, a[href*='/inmueble/']")
            href = title_el.get("href") if title_el else None
            if href and href.startswith("/"):
                href = "https://www.idealista.com" + href
            price_el = c.select_one(".item-price, .price, [class*='price']")
            price_txt = price_el.get_text(" ", strip=True) if price_el else ""
            # números
            price = None
            m = re.search(r"([\d\.]+)\s*€", price_txt.replace("\xa0"," "))
            if m:
                price = float(m.group(1).replace(".",""))
            else:
                # buscar en datos embebidos
                pass
            # tamaño
            size_el = c.find(text=re.compile(r"m²|m2"))
            size = None
            if size_el:
                m2m = re.search(r"(\d+)\s*(?:m²|m2)", size_el)
                if m2m:
                    size = float(m2m.group(1))
            # barrio/distrito si aparece
            nb_el = c.select_one(".item-detail, .item-location, .item-subtitle")
            barrio = ""
            if nb_el:
                txt = nb_el.get_text(" ", strip=True).lower()
                # heurística: partes separadas por comas
                parts = [p.strip() for p in re.split(r"[·|,]\s*", txt) if p.strip()]
                if parts:
                    barrio = parts[0]
            if href and price and size and size > 15:
                items.append({
                    "url": href,
                    "price": price,
                    "size": size,
                    "neighborhood": barrio
                })
        except Exception:
            continue
    return items

def paginate_urls(seed_url: str, max_pages: int = 3) -> List[str]:
    urls = []
    for p in range(1, max_pages+1):
        if "pagina-" in seed_url or "/pagina-" in seed_url:
            u = re.sub(r"/?pagina-\d+/?", f"/pagina-{p}/", seed_url)
        else:
            u = seed_url.rstrip("/") + f"/pagina-{p}/"
        urls.append(u)
    return urls

def scrape_listings(search_urls: List[str], max_pages: int = 3) -> List[Dict[str, Any]]:
    results = []
    for su in search_urls:
        pages = paginate_urls(su, max_pages=max_pages)
        for url in pages:
            html = fetch(url, sleep_sec=2.0)
            if not html:
                continue
            items = parse_list_page(html, base_url="https://www.idealista.com")
            results.extend(items)
    return results

# ----------------------------- PIPELINES -----------------------------

def infer_rent_eur_m2_from_pool(rent_listings: List[Dict[str, Any]], barrio: str, fallback: float = 12.0) -> float:
    def norm(s): return (s or "").strip().lower()
    barrio = norm(barrio)
    same = [x for x in rent_listings if norm(x.get("neighborhood")) == barrio]
    pool = same if len(same) >= 5 else rent_listings
    vals = []
    for r in pool:
        price = r.get("price")
        size = r.get("size")
        if price and size and size > 15:
            vals.append(price / size)
    if len(vals) >= 5:
        return float(np.median(vals))
    if vals:
        return float(np.mean(vals))
    return fallback

def process_city_api(api_client: IdealistaClient, city_name: str, center: Tuple[float,float], radius_km: float,
                     min_sale: int, min_rent: int, barrio_rules: Dict[str, Any], params: Dict[str, Any]) -> List[Dict[str, Any]]:
    sale_count, rent_count = locality_counts_api(api_client, center, radius_km, max_pages=10)
    print(f"[API] {city_name}: venta={sale_count}, alquiler={rent_count}")
    if sale_count < min_sale or rent_count < min_rent:
        print(f"[API] SKIP {city_name} por liquidez insuficiente")
        return []
    rent_list = fetch_listings_api(api_client, center, radius_km, operation="rent", max_pages=50)
    sale_list = fetch_listings_api(api_client, center, radius_km, operation="sale", max_pages=50)
    out = []
    for s in sale_list:
        price = s.get("price") or s.get("priceInfo", {}).get("price", {}).get("amount")
        m2 = s.get("size") or s.get("constructedArea")
        if not price or not m2 or m2 <= 15:
            continue
        barrio = s.get("neighborhood") or s.get("district") or ""
        if not barrio_allowed(city_name.lower(), barrio, barrio_rules):
            continue
        eur_m2 = infer_rent_eur_m2_from_pool(rent_list, barrio=barrio, fallback=12.0)
        rent_month = estimate_rent_monthly(eur_m2, m2, state=s.get("status") or "", floor=s.get("floor"), elevator=str(s.get("hasLift")))
        metrics = profitability_metrics(float(price), float(rent_month), params)
        if metrics.get("error") or metrics["net_yield"] < params["min_net_yield"]:
            continue
        rec = {
            "city": city_name, "barrio": barrio, "address": s.get("address"),
            "url": s.get("url") or s.get("detailUrl"),
            "price_eur": float(price), "m2_utiles": float(m2),
            "eur_m2_mes_est": eur_m2, "alquiler_mensual_est": rent_month,
            "gross_yield": metrics["gross_yield"], "net_yield": metrics["net_yield"],
            "cash_on_cash": metrics["cash_on_cash"], "irr_annual": metrics["irr_annual"],
        }
        rec["score"] = score_property(rec)
        out.append(rec)
    return out

def process_scrape(city_name: str, sale_urls: List[str], rent_urls: List[str], barrio_rules: Dict[str, Any],
                   params: Dict[str, Any], max_pages: int = 3) -> List[Dict[str, Any]]:
    print(f"[SCRAPE] {city_name}: descargando alquiler (para estimar €/m2) y venta")
    rent_list = scrape_listings(rent_urls, max_pages=max_pages)
    sale_list = scrape_listings(sale_urls, max_pages=max_pages)
    # Liquidez: contamos por ciudad (proxy: total en URLs)
    sale_count = len(sale_list)
    rent_count = len(rent_list)
    print(f"[SCRAPE] {city_name}: venta={sale_count}, alquiler={rent_count}")
    out = []
    if sale_count < MIN_SALE or rent_count < MIN_RENT:
        print(f"[SCRAPE] SKIP {city_name} por liquidez (venta<{MIN_SALE} o alquiler<{MIN_RENT})")
        return out
    for s in sale_list:
        price = s.get("price"); m2 = s.get("size")
        barrio = s.get("neighborhood") or ""
        if not price or not m2 or m2 <= 15: 
            continue
        if not barrio_allowed(city_name.lower(), barrio, barrio_rules):
            continue
        eur_m2 = infer_rent_eur_m2_from_pool(rent_list, barrio=barrio, fallback=12.0)
        rent_month = estimate_rent_monthly(eur_m2, m2)
        metrics = profitability_metrics(float(price), float(rent_month), params)
        if metrics.get("error") or metrics["net_yield"] < params["min_net_yield"]:
            continue
        rec = {
            "city": city_name, "barrio": barrio, "address": None,
            "url": s.get("url"),
            "price_eur": float(price), "m2_utiles": float(m2),
            "eur_m2_mes_est": eur_m2, "alquiler_mensual_est": rent_month,
            "gross_yield": metrics["gross_yield"], "net_yield": metrics["net_yield"],
            "cash_on_cash": metrics["cash_on_cash"], "irr_annual": metrics["irr_annual"],
        }
        rec["score"] = score_property(rec)
        out.append(rec)
    return out

# ----------------------------- Export -----------------------------

def export_report(records: List[Dict[str, Any]], params: Dict[str, Any], rules: Dict[str, Any], output: str,
                  extras: Dict[str, pd.DataFrame] = None):
    if not records:
        df = pd.DataFrame(columns=[
            "city","barrio","address","url","price_eur","m2_utiles","eur_m2_mes_est",
            "alquiler_mensual_est","gross_yield","net_yield","cash_on_cash","irr_annual","score"
        ])
    else:
        df = pd.DataFrame(records).sort_values(by="score", ascending=False)

    base, ext = os.path.splitext(output)
    if ext.lower() not in [".xlsx",".xls"]:
        excel_path = base + ".xlsx"
    else:
        excel_path = output
    csv_path = base + ".csv"

    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="informe")
        pd.DataFrame([params]).to_excel(writer, index=False, sheet_name="parametros")
        rows = []
        for c, rr in rules.items():
            for w in rr.get("whitelist", []):
                rows.append({"city": c, "type": "whitelist", "value": w})
            for b in rr.get("blacklist", []):
                rows.append({"city": c, "type": "blacklist", "value": b})
        pd.DataFrame(rows).to_excel(writer, index=False, sheet_name="barrio_rules")
        if extras:
            for name, dfextra in extras.items():
                dfextra.to_excel(writer, index=False, sheet_name=name[:31])

    df.to_csv(csv_path, index=False, encoding="utf-8")
    print(f"[OK] Exportado: {excel_path} y {csv_path}")

# ----------------------------- CLI -----------------------------

def main():
    global MIN_SALE, MIN_RENT
    ap = argparse.ArgumentParser(description="Idealista Opportunity Finder (API & Scrape)")
    ap.add_argument("--mode", choices=["api","scrape"], required=True, help="Modo de ejecución: api o scrape")
    ap.add_argument("--api-key", help="Idealista API key (client_id)")
    ap.add_argument("--api-secret", help="Idealista API secret (client_secret)")
    ap.add_argument("--cities", default="madrid", help="Ciudades para modo API, separadas por comas")
    ap.add_argument("--radius-km", type=float, default=35.0, help="Radio de búsqueda (modo API)")
    ap.add_argument("--min-sale", type=int, default=70, help="Mínimo venta (liquidez)")
    ap.add_argument("--min-rent", type=int, default=15, help="Mínimo alquiler (liquidez)")
    ap.add_argument("--output", default="informe.xlsx", help="Archivo de salida (xlsx/csv)")
    ap.add_argument("--rules-json", default="", help="Ruta a JSON con reglas de barrios (opcional)")

    # Scrape args
    ap.add_argument("--sale-search-urls", default="", help="URLs de búsqueda de VENTA separadas por comas")
    ap.add_argument("--rent-search-urls", default="", help="URLs de búsqueda de ALQUILER separadas por comas")
    ap.add_argument("--max-pages", type=int, default=3, help="Páginas a recorrer por URL de búsqueda (scrape)")

    args = ap.parse_args()
    MIN_SALE, MIN_RENT = args.min_sale, args.min_rent

    # Reglas de barrios
    rules = DEFAULT_BARRIO_RULES.copy()
    if args.rules_json and os.path.exists(args.rules_json):
        try:
            with open(args.rules_json, "r", encoding="utf-8") as f:
                ext_rules = json.load(f)
            # merge simple (sobrescribe claves)
            for k, v in ext_rules.items():
                rules[k.lower()] = v
        except Exception as e:
            print(f"[WARN] No se pudo cargar rules-json: {e}")

    params = DEFAULT_PARAMS.copy()

    if args.mode == "api":
        if not args.api_key or not args.api_secret:
            print("[ERROR] --api-key y --api-secret son obligatorios en modo api")
            sys.exit(1)
        client = IdealistaClient(args.api_key, args.api_secret)
        all_records = []
        extras = {}
        cities = [c.strip() for c in args.cities.split(",") if c.strip()]
        for city in cities:
            ckey = city.lower()
            if ckey not in CITY_CENTERS:
                print(f"[INFO] Ciudad '{city}' no está en CITY_CENTERS. Añádela con (lat,lon).")
                continue
            center = CITY_CENTERS[ckey]
            recs = process_city_api(client, city, center, args.radius_km, args.min_sale, args.min_rent, rules, params)
            all_records.extend(recs)
        export_report(all_records, params, rules, args.output, extras=extras)

    elif args.mode == "scrape":
        sale_urls = [u.strip() for u in args.sale_search_urls.split(",") if u.strip()]
        rent_urls = [u.strip() for u in args.rent_search_urls.split(",") if u.strip()]
        if not sale_urls or not rent_urls:
            print("[ERROR] En modo scrape debes pasar --sale-search-urls y --rent-search-urls")
            sys.exit(1)
        # Intentamos deducir 'ciudad' a partir de las URLs (heurística simple)
        city_name = "custom"
        m = re.search(r"idealista\.com/(?:venta|alquiler)-viviendas/([^/]+)/", sale_urls[0])
        if m:
            city_name = m.group(1).replace("-", " ")
        all_records = process_scrape(city_name, sale_urls, rent_urls, rules, params, max_pages=args.max_pages)
        # Extras: dumps de raw
        extras = {
            "raw_sale": pd.DataFrame(scrape_listings(sale_urls, max_pages=1)),
            "raw_rent": pd.DataFrame(scrape_listings(rent_urls, max_pages=1))
        }
        export_report(all_records, params, rules, args.output, extras=extras)

if __name__ == "__main__":
    main()

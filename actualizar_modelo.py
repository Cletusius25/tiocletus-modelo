import os
import re
import unicodedata
import difflib
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo
import requests
import numpy as np
import pandas as pd
from scipy.optimize import minimize
from scipy.stats import poisson
from pitchapi import PitchAPI

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, ColorScaleRule
from openpyxl.drawing.image import Image as XLImage

# ==========================================
# CONFIGURACIÓN GENERAL (24 LIGAS)
# ==========================================
ARCHIVO_EXCEL = "Modelo_Dixon_Coles_12_Ligas.xlsx"
PITCHAPI_KEY = os.getenv("PITCHAPI_API_KEY", "")

TEMPORADAS_FD = ["2526", "2627"]
XI_DECAIMIENTO = 0.0038  # Vida media ~180 días

LIGAS_FOOTBALL_DATA = {
    "Premier League": "E0",
    "Championship": "E1",
    "La Liga": "SP1",
    "La Liga 2 (Espana)": "SP2",
    "Serie A": "I1",
    "Bundesliga": "D1",
    "Ligue 1": "F1",
    "Eredivisie (Holanda)": "N1",
    "Pro League (Belgica)": "B1",
    "Liga Portugal": "P1",
    "Super Lig (Turquia)": "T1",
    "Premiership (Escocia)": "SC0",
    "Championship (Escocia 2)": "SC1",
    "Super League (Grecia)": "G1",
}
CODIGOS_A_LIGA = {v: k for k, v in LIGAS_FOOTBALL_DATA.items()}

ESPN_CODES_FD = {
    "Premier League": "eng.1",
    "Championship": "eng.2",
    "La Liga": "esp.1",
    "La Liga 2 (Espana)": "esp.2",
    "Serie A": "ita.1",
    "Bundesliga": "ger.1",
    "Ligue 1": "fra.1",
    "Eredivisie (Holanda)": "ned.1",
    "Pro League (Belgica)": "bel.1",
    "Liga Portugal": "por.1",
    "Super Lig (Turquia)": "tur.1",
    "Premiership (Escocia)": "sco.1",
    "Championship (Escocia 2)": "sco.2",
    "Super League (Grecia)": "gre.1",
}

ALIAS_FD_A_ESPN = {
    "Man City": "Manchester City", "Man United": "Manchester United",
    "Nott'm Forest": "Nottingham Forest", "Wolves": "Wolverhampton Wanderers",
    "Newcastle": "Newcastle United", "Tottenham": "Tottenham Hotspur",
    "West Ham": "West Ham United", "Brighton": "Brighton & Hove Albion",
    "Leeds": "Leeds United", "Leicester": "Leicester City",
    "Ipswich": "Ipswich Town", "Coventry": "Coventry City", "Bournemouth": "AFC Bournemouth",
    "West Brom": "West Bromwich Albion", "Preston": "Preston North End",
    "QPR": "Queens Park Rangers", "Sheffield Weds": "Sheffield Wednesday",
    "Hull": "Hull City", "Norwich": "Norwich City", "Cardiff": "Cardiff City",
    "Swansea": "Swansea City", "Stoke": "Stoke City", "Derby": "Derby County",
    "Luton": "Luton Town", "Oxford": "Oxford United", "Birmingham": "Birmingham City",
    "Blackburn": "Blackburn Rovers", "Plymouth": "Plymouth Argyle",
    "Ath Madrid": "Atletico Madrid", "Ath Bilbao": "Athletic Club",
    "Betis": "Real Betis", "Celta": "Celta Vigo", "Sociedad": "Real Sociedad",
    "Espanol": "Espanyol", "Vallecano": "Rayo Vallecano",
    "La Coruna": "Deportivo La Coruna", "Alaves": "Deportivo Alaves",
    "Sp Gijon": "Sporting Gijon", "Santander": "Racing Santander",
    "Inter": "Inter Milan", "Milan": "AC Milan", "Roma": "AS Roma", "Verona": "Hellas Verona",
    "Dortmund": "Borussia Dortmund", "Ein Frankfurt": "Eintracht Frankfurt",
    "M'gladbach": "Borussia Monchengladbach", "Leverkusen": "Bayer Leverkusen",
    "St Pauli": "FC St. Pauli", "FC Koln": "FC Cologne",
    "Paris SG": "Paris Saint-Germain", "St Etienne": "Saint-Etienne",
    "Sp Braga": "SC Braga", "Sp Lisbon": "Sporting CP", "Guimaraes": "Vitoria de Guimaraes",
    "Estrela": "Estrela da Amadora",
    "PSV Eindhoven": "PSV Eindhoven", "AZ Alkmaar": "AZ Alkmaar",
    "For Sittard": "Fortuna Sittard", "Nijmegen": "NEC Nijmegen", "Zwolle": "PEC Zwolle",
    "St. Truiden": "Sint-Truiden", "Union SG": "Union Saint-Gilloise", "Standard": "Standard Liege",
    "Hearts": "Heart of Midlothian", "St Mirren": "St. Mirren", "St Johnstone": "St. Johnstone",
    "Partick": "Partick Thistle", "Raith Rvs": "Raith Rovers", "Ayr": "Ayr United",
    "Morton": "Greenock Morton", "Airdrie Utd": "Airdrieonians",
    "Olympiakos": "Olympiacos", "PAOK": "PAOK", "AEK": "AEK Athens",
}

LIGAS_PITCHAPI_CONFIG = [
    ("Eerste Divisie (Holanda 2)",     "Eerste Divisie",       ["ned", "nld", "nether"], "l_49KZaB"),
    ("Liga de Primera (Chile)",        "Liga de Primera",      ["chi", "chl", "chile"],  "l_3qNjzC"),
    ("Saudi Pro League (Arabia)",      "Saudi Pro League",     ["sau", "ksa", "saudi"],  None),
    ("Saudi First Division (Arabia 2)","Saudi First Division", ["sau", "ksa", "saudi"],  None),
    ("Qatar Stars League",             "Qatar Stars League",   ["qat", "qatar"],         None),
    ("Liga MX (Mexico)",               "Liga MX",              ["mex", "mexico"],        None),
    ("MLS (USA)",                      "MLS",                  ["usa", "united states"], None),
    ("Serie A (Brasil)",               "Serie A",              ["bra", "brazil"],        None),
    ("Serie B (Brasil)",               "Serie B",              ["bra", "brazil"],        None),
    ("Paulista A1 (Brasil)",           "Paulista A1",          ["bra", "brazil"],        None),
]


# ==========================================
# UTILIDADES DE ZONA HORARIA (CHILE)
# ==========================================
def tz_chile():
    try:
        return ZoneInfo("America/Santiago")
    except Exception:
        return timezone(timedelta(hours=-3))


def hoy_chile_str():
    return datetime.now(tz_chile()).date().strftime("%Y-%m-%d")


def utc_a_chile(fecha_str, hora_str):
    if not hora_str or ":" not in str(hora_str):
        return fecha_str, ""
    try:
        dt = datetime.strptime(f"{fecha_str} {str(hora_str).strip()[:5]}", "%Y-%m-%d %H:%M").replace(tzinfo=timezone.utc)
        dt_cl = dt.astimezone(tz_chile())
        return dt_cl.strftime("%Y-%m-%d"), dt_cl.strftime("%H:%M")
    except Exception:
        return fecha_str, str(hora_str).strip()[:5]


def uk_a_chile(fecha_str, hora_str):
    if not hora_str or ":" not in str(hora_str):
        return fecha_str, ""
    try:
        tz_uk = ZoneInfo("Europe/London")
        dt = datetime.strptime(f"{fecha_str} {str(hora_str).strip()[:5]}", "%Y-%m-%d %H:%M").replace(tzinfo=tz_uk)
        dt_cl = dt.astimezone(tz_chile())
        return dt_cl.strftime("%Y-%m-%d"), dt_cl.strftime("%H:%M")
    except Exception:
        return utc_a_chile(fecha_str, hora_str)


def normalizar_txt(texto):
    s = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii")
    s = s.lower().replace("&", "and").replace("-", " ").replace(".", " ").replace("'", "")
    return re.sub(r"\s+", " ", s).strip()


# ==========================================
# 1. DESCARGA DE DATOS
# ==========================================
def cargar_datos_football_data(codigo_liga):
    dfs = []
    cols_deseadas = ["Date", "HomeTeam", "AwayTeam", "FTHG", "FTAG", "HC", "AC", "HY", "AY"]
    for temp in TEMPORADAS_FD:
        url = f"https://www.football-data.co.uk/mmz4281/{temp}/{codigo_liga}.csv"
        try:
            df = pd.read_csv(url, encoding="latin1")
            cols = [c for c in cols_deseadas if c in df.columns]
            df = df[cols].dropna(subset=["Date", "HomeTeam", "AwayTeam", "FTHG", "FTAG"])
            for extra in ["HC", "AC", "HY", "AY"]:
                if extra not in df.columns:
                    df[extra] = np.nan
            df["Temporada"] = "ACTUAL" if temp == TEMPORADAS_FD[-1] else "ANTERIOR"
            dfs.append(df)
        except Exception as e:
            print(f"  Aviso: no se pudo cargar {url} ({e})")

    if not dfs:
        return pd.DataFrame()
    data = pd.concat(dfs, ignore_index=True)
    data["FTHG"] = data["FTHG"].astype(int)
    data["FTAG"] = data["FTAG"].astype(int)
    for col_num in ["HC", "AC", "HY", "AY"]:
        data[col_num] = pd.to_numeric(data[col_num], errors="coerce")
    data["Date"] = pd.to_datetime(data["Date"], dayfirst=True, format="mixed")
    return data.sort_values("Date").reset_index(drop=True)


def cargar_fixtures_football_data():
    url = "https://www.football-data.co.uk/fixtures.csv"
    try:
        try:
            fix = pd.read_csv(url, encoding="utf-8-sig")
        except UnicodeDecodeError:
            fix = pd.read_csv(url, encoding="latin1")
        fix.columns = [str(c).replace("ï»¿", "").replace("\ufeff", "").strip() for c in fix.columns]
        if "Div" in fix.columns:
            return fix[fix["Div"].isin(CODIGOS_A_LIGA.keys())].copy()
    except Exception as e:
        print(f"  Aviso: no se pudo cargar fixtures.csv ({e})")
    return pd.DataFrame()


def mapear_equipo_espn_a_modelo(display_name, short_name, equipos_modelo):
    mapa_norm = {normalizar_txt(eq): eq for eq in equipos_modelo}
    inverso_alias = {normalizar_txt(v): k for k, v in ALIAS_FD_A_ESPN.items() if k in equipos_modelo}

    for candidato in [display_name, short_name]:
        nc = normalizar_txt(candidato)
        if nc in mapa_norm:
            return mapa_norm[nc]
        if nc in inverso_alias:
            return inverso_alias[nc]
        sin_pref = re.sub(r"\b(fc|cf|afc|sc|cd|rc|ud|sd|club)\b", "", nc).strip()
        sin_pref = re.sub(r"\s+", " ", sin_pref)
        if sin_pref in mapa_norm:
            return mapa_norm[sin_pref]
        if sin_pref in inverso_alias:
            return inverso_alias[sin_pref]

    claves = list(mapa_norm.keys())
    for candidato in [short_name, display_name]:
        nc = normalizar_txt(candidato)
        sim = difflib.get_close_matches(nc, claves, n=1, cutoff=0.75)
        if sim:
            return mapa_norm[sim[0]]
    return None


def cargar_fixtures_espn(modelos):
    tz_cl = tz_chile()
    hoy_d = datetime.now(tz_cl).date()
    fechas_buscar = [(hoy_d + timedelta(days=i)).strftime("%Y%m%d") for i in range(5)]
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    proximos_espn = []
    vistos = set()

    for liga, espn_code in ESPN_CODES_FD.items():
        m = modelos.get(liga)
        if not m:
            continue
        equipos_modelo = set(m["alpha"].keys())
        cnt_liga = 0

        for f_ymd in fechas_buscar:
            try:
                r = requests.get(
                    f"https://site.api.espn.com/apis/site/v2/sports/soccer/{espn_code}/scoreboard",
                    params={"dates": f_ymd}, headers=headers, timeout=7
                )
                if r.status_code != 200:
                    continue
                for ev in r.json().get("events") or []:
                    estado = ev.get("status", {}).get("type", {}).get("state", "")
                    if estado != "pre":
                        continue
                    fecha_iso = ev.get("date", "")
                    if not fecha_iso:
                        continue
                    dt_cl = datetime.fromisoformat(fecha_iso.replace("Z", "+00:00")).astimezone(tz_cl)
                    fecha_str = dt_cl.strftime("%Y-%m-%d")
                    hora_str = dt_cl.strftime("%H:%M")

                    comps = (ev.get("competitions") or [{}])[0].get("competitors") or []
                    home_c = next((c for c in comps if c.get("homeAway") == "home"), None)
                    away_c = next((c for c in comps if c.get("homeAway") == "away"), None)
                    if not home_c or not away_c:
                        continue

                    ht, at = home_c.get("team", {}), away_c.get("team", {})
                    loc = mapear_equipo_espn_a_modelo(ht.get("displayName", ""), ht.get("shortDisplayName", ""), equipos_modelo)
                    vis = mapear_equipo_espn_a_modelo(at.get("displayName", ""), at.get("shortDisplayName", ""), equipos_modelo)

                    if loc and vis and (liga, loc, vis) not in vistos:
                        vistos.add((liga, loc, vis))
                        proximos_espn.append({
                            "liga": liga, "fecha": fecha_str, "hora": hora_str,
                            "loc": loc, "vis": vis, "b1": None, "bx": None, "b2": None
                        })
                        cnt_liga += 1
            except Exception as e:
                print(f"  Aviso ESPN ({liga}, {f_ymd}): {e}")

        if cnt_liga > 0:
            print(f"  ESPN {liga}: {cnt_liga} próximos")

    return proximos_espn


def buscar_liga_pitchapi(todas, nombre_obj, pais_claves, fallback_id=None):
    obj = nombre_obj.lower()
    for l in todas:
        pais = str(getattr(l, "country_code", getattr(l, "country", ""))).lower()
        nom = str(getattr(l, "name", "")).lower().strip()
        if nom == obj and any(pk in pais for pk in pais_claves):
            return l.id, list(l.seasons or [])
    for l in todas:
        pais = str(getattr(l, "country_code", getattr(l, "country", ""))).lower()
        nom = str(getattr(l, "name", "")).lower().strip()
        if obj in nom and any(pk in pais for pk in pais_claves):
            return l.id, list(l.seasons or [])
    if fallback_id:
        for l in todas:
            if l.id == fallback_id:
                return l.id, list(l.seasons or [])
    return None, []


def cargar_datos_pitchapi(client, league_id, temporadas_lista):
    filas_jugados, filas_proximos = [], []
    ultima_temp = temporadas_lista[-1]
    hoy_cl = hoy_chile_str()

    for temp in temporadas_lista:
        try:
            resp = client.leagues.matches(league_id, season=temp, status="all")
            matches = resp.matches if hasattr(resp, "matches") else resp
        except Exception as e:
            print(f"  Aviso PitchAPI ({league_id}, {temp}): {e}")
            continue

        for m in matches:
            if not getattr(m, "home_team", None) or not getattr(m, "away_team", None):
                continue
            fecha_raw = getattr(m, "date", None) or getattr(m, "time_utc", "")
            fecha_str = str(fecha_raw)[:10]
            loc, vis = m.home_team.name.strip(), m.away_team.name.strip()

            if m.score_home is not None and m.score_away is not None:
                filas_jugados.append({
                    "Date": fecha_str, "HomeTeam": loc, "AwayTeam": vis,
                    "FTHG": int(m.score_home), "FTAG": int(m.score_away),
                    "HC": np.nan, "AC": np.nan, "HY": np.nan, "AY": np.nan,
                    "Temporada": "ACTUAL" if temp == ultima_temp else "ANTERIOR",
                })
            elif temp == ultima_temp:
                raw_t = str(getattr(m, "time_utc", "") or "")
                if len(raw_t) >= 16 and "T" in raw_t:
                    dt_cl = datetime.fromisoformat(raw_t.replace("Z", "+00:00")).astimezone(tz_chile())
                    f_cl, h_cl = dt_cl.strftime("%Y-%m-%d"), dt_cl.strftime("%H:%M")
                else:
                    f_cl, h_cl = fecha_str, ""
                if f_cl >= hoy_cl:
                    filas_proximos.append({"Fecha": f_cl, "Hora": h_cl, "HomeTeam": loc, "AwayTeam": vis})

    df = pd.DataFrame(filas_jugados)
    if not df.empty:
        df["Date"] = pd.to_datetime(df["Date"], format="mixed")
        df = df.sort_values("Date").reset_index(drop=True)

    if filas_proximos:
        df_p = pd.DataFrame(filas_proximos).sort_values("Fecha")
        primera_fecha = pd.to_datetime(df_p["Fecha"].iloc[0])
        df_p = df_p[pd.to_datetime(df_p["Fecha"]) <= primera_fecha + pd.Timedelta(days=4)]
        filas_proximos = df_p.to_dict("records")

    return df, filas_proximos


# ==========================================
# 2. MODELOS: GOLES + CÓRNERS + AMARILLAS
# ==========================================
def entrenar_dixon_coles(df, xi=XI_DECAIMIENTO):
    equipos = sorted(list(set(df["HomeTeam"]).union(set(df["AwayTeam"]))))
    n_eq = len(equipos)
    eq_idx = {eq: i for i, eq in enumerate(equipos)}

    h_idx = df["HomeTeam"].map(eq_idx).values
    a_idx = df["AwayTeam"].map(eq_idx).values
    hg, ag = df["FTHG"].values, df["FTAG"].values
    pesos = np.exp(-xi * (df["Date"].max() - df["Date"]).dt.days.values)

    def neg_log_lik(params):
        base, gamma, rho = params[0], params[1], params[2]
        alpha, beta = params[3 : 3 + n_eq], params[3 + n_eq : 3 + 2 * n_eq]

        lam = np.exp(base + alpha[h_idx] - beta[a_idx] + gamma)
        mu = np.exp(base + alpha[a_idx] - beta[h_idx])

        tau = np.ones_like(lam)
        m00, m01 = (hg == 0) & (ag == 0), (hg == 0) & (ag == 1)
        m10, m11 = (hg == 1) & (ag == 0), (hg == 1) & (ag == 1)
        tau[m00] = 1.0 - lam[m00] * mu[m00] * rho
        tau[m01] = 1.0 + lam[m01] * rho
        tau[m10] = 1.0 + mu[m10] * rho
        tau[m11] = 1.0 - rho
        if np.any(tau <= 1e-8):
            return 1e12

        ll = pesos * (hg * np.log(lam) - lam + ag * np.log(mu) - mu + np.log(tau))
        penal = 50.0 * (np.mean(alpha)**2 + np.mean(beta)**2) + 0.30 * (np.sum(alpha**2) + np.sum(beta**2))
        return -np.sum(ll) + penal

    x0 = np.zeros(3 + 2 * n_eq)
    x0[0], x0[1], x0[2] = 0.20, 0.25, -0.08
    bounds = [(-2.0, 2.0), (-0.5, 1.5), (-0.25, 0.25)] + [(-3.0, 3.0)] * (2 * n_eq)

    res = minimize(neg_log_lik, x0, method="L-BFGS-B", bounds=bounds, options={"maxiter": 600})
    base, gamma, rho = res.x[0], res.x[1], res.x[2]
    alpha, beta = res.x[3 : 3 + n_eq], res.x[3 + n_eq : 3 + 2 * n_eq]

    ma, mb = np.mean(alpha), np.mean(beta)
    alpha -= ma; beta -= mb; base += ma - mb

    return {
        "equipos": equipos, "alpha": dict(zip(equipos, alpha)), "beta": dict(zip(equipos, beta)),
        "base": float(base), "gamma": float(gamma), "rho": float(rho),
    }


def entrenar_poisson_estadistica(df, col_h, col_a, xi=XI_DECAIMIENTO):
    df_sub = df.dropna(subset=[col_h, col_a]).copy()
    if len(df_sub) < 30:
        return None
    equipos = sorted(list(set(df_sub["HomeTeam"]).union(set(df_sub["AwayTeam"]))))
    n_eq = len(equipos)
    eq_idx = {eq: i for i, eq in enumerate(equipos)}

    h_idx = df_sub["HomeTeam"].map(eq_idx).values
    a_idx = df_sub["AwayTeam"].map(eq_idx).values
    yh = np.clip(df_sub[col_h].values, 0, None)
    ya = np.clip(df_sub[col_a].values, 0, None)
    pesos = np.exp(-xi * (df_sub["Date"].max() - df_sub["Date"]).dt.days.values)

    def neg_log_lik(params):
        base, gamma = params[0], params[1]
        alpha, beta = params[2 : 2 + n_eq], params[2 + n_eq : 2 + 2 * n_eq]

        lam = np.exp(base + alpha[h_idx] - beta[a_idx] + gamma)
        mu = np.exp(base + alpha[a_idx] - beta[h_idx])

        ll = pesos * (yh * np.log(lam) - lam + ya * np.log(mu) - mu)
        penal = 50.0 * (np.mean(alpha)**2 + np.mean(beta)**2) + 0.30 * (np.sum(alpha**2) + np.sum(beta**2))
        return -np.sum(ll) + penal

    x0 = np.zeros(2 + 2 * n_eq)
    x0[0] = float(np.log(max(0.5, np.mean(ya))))
    x0[1] = 0.15
    bounds = [(-1.0, 3.0), (-0.5, 1.0)] + [(-2.5, 2.5)] * (2 * n_eq)

    res = minimize(neg_log_lik, x0, method="L-BFGS-B", bounds=bounds, options={"maxiter": 500})
    base, gamma = res.x[0], res.x[1]
    alpha, beta = res.x[2 : 2 + n_eq], res.x[2 + n_eq : 2 + 2 * n_eq]

    ma, mb = np.mean(alpha), np.mean(beta)
    alpha -= ma; beta -= mb; base += ma - mb

    return {
        "alpha": dict(zip(equipos, alpha)), "beta": dict(zip(equipos, beta)),
        "base": float(base), "gamma": float(gamma),
    }


def predecir_dixon_coles(modelo, local, visita, max_goles=8):
    lam = np.exp(modelo["base"] + modelo["alpha"][local] - modelo["beta"][visita] + modelo["gamma"])
    mu = np.exp(modelo["base"] + modelo["alpha"][visita] - modelo["beta"][local])
    rho = modelo["rho"]

    m = np.outer([poisson.pmf(i, lam) for i in range(max_goles + 1)],
                 [poisson.pmf(j, mu) for j in range(max_goles + 1)])
    m[0, 0] *= max(0.0, 1.0 - lam * mu * rho)
    m[0, 1] *= max(0.0, 1.0 + lam * rho)
    m[1, 0] *= max(0.0, 1.0 + mu * rho)
    m[1, 1] *= max(0.0, 1.0 - rho)
    m /= np.sum(m)

    prob_1, prob_x, prob_2 = float(np.sum(np.tril(m, -1))), float(np.sum(np.diag(m))), float(np.sum(np.triu(m, 1)))
    over_25 = float(sum(m[i, j] for i in range(max_goles + 1) for j in range(max_goles + 1) if i + j > 2.5))
    btts = float(np.sum(m[1:, 1:]))
    idx_max = np.unravel_index(np.argmax(m), m.shape)

    return {
        "lam": float(lam), "mu": float(mu),
        "prob_1": prob_1, "prob_x": prob_x, "prob_2": prob_2,
        "over_25": over_25, "under_25": 1.0 - over_25,
        "btts": btts, "marcador_top": f"{idx_max[0]}-{idx_max[1]} ({m[idx_max]*100:.1f}%)",
    }


# ==========================================
# 3. GENERACIÓN DEL DASHBOARD EXCEL
# ==========================================
def estilizar_header(ws, row_idx, num_cols, bg="1F4E78"):
    fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
    font = Font(color="FFFFFF", bold=True, size=10)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col in range(1, num_cols + 1):
        c = ws.cell(row=row_idx, column=col)
        c.fill, c.font, c.alignment = fill, font, align
    ws.row_dimensions[row_idx].height = 24


def autoajustar_columnas(ws, min_width=10, max_width=28):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = str(cell.value or "")
            if not val.startswith("="):
                max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_len + 4, max_width))


def construir_excel(modelos, modelos_c, modelos_y, datos_ligas, fixtures_fd, fixtures_espn, fixtures_pitchapi):
    wb = openpyxl.Workbook()
    ahora = datetime.now(tz_chile()).strftime("%Y-%m-%d %H:%M")

    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.views.sheetView[0].showGridLines = False

    ws_param = wb.create_sheet("Parametros_Equipos")
    ws_hist = wb.create_sheet("Historico_Resultados")
    ws_prox = wb.create_sheet("Proxima_Fecha")

    headers_param = [
        "Clave_Equipo", "Liga", "Equipo", "Ataque", "Defensa",
        "Base_Liga", "Ventaja_Local", "Rho_DixonColes", "Rating_Neto", "Actualizado",
        "Lista_Equipos_Simulador", "Lista_Ligas_Simulador",
        "C_Atq", "C_Def", "C_Base", "C_Gamma",
        "Y_Atq", "Y_Def", "Y_Base", "Y_Gamma"
    ]
    ws_param.append(headers_param)
    estilizar_header(ws_param, 1, len(headers_param), bg="2F5597")

    orden_ligas = list(datos_ligas.keys())
    fila_p = 2
    for liga in orden_ligas:
        m = modelos[liga]
        mc = modelos_c.get(liga)
        my = modelos_y.get(liga)

        df_act = datos_ligas[liga]
        df_ultimo = df_act[df_act["Temporada"] == "ACTUAL"]
        equipos_actuales = set(df_ultimo["HomeTeam"]).union(set(df_ultimo["AwayTeam"]))

        for eq in sorted(m["equipos"]):
            if equipos_actuales and eq not in equipos_actuales:
                continue
            c_vals = [round(mc["alpha"][eq], 4), round(mc["beta"][eq], 4), round(mc["base"], 4), round(mc["gamma"], 4)] if mc and eq in mc["alpha"] else [None, None, None, None]
            y_vals = [round(my["alpha"][eq], 4), round(my["beta"][eq], 4), round(my["base"], 4), round(my["gamma"], 4)] if my and eq in my["alpha"] else [None, None, None, None]

            ws_param.append([
                f"{liga}|{eq}", liga, eq,
                round(m["alpha"][eq], 4), round(m["beta"][eq], 4),
                round(m["base"], 4), round(m["gamma"], 4), round(m["rho"], 4),
                f"=D{fila_p}+E{fila_p}", ahora, None, None
            ] + c_vals + y_vals)
            fila_p += 1
    max_fila_param = fila_p - 1

    for r_k in range(2, 34):
        ws_param.cell(
            r_k, 11,
            f'=IF(ROW()-1<=COUNTIF($B$2:$B${max_fila_param},Dashboard!$B$6),INDEX($C$2:$C${max_fila_param},MATCH(Dashboard!$B$6,$B$2:$B${max_fila_param},0)+ROW()-2),"")'
        )
    for idx_l, nombre_liga in enumerate(orden_ligas, start=2):
        ws_param.cell(idx_l, 12, nombre_liga)
    autoajustar_columnas(ws_param)
    ws_param.sheet_state = "hidden"

    ws_hist.append(["Liga", "Fecha", "Local", "Goles Local", "Goles Visita", "Visita", "Resumen",
                    "Corners L", "Corners V", "Amarillas L", "Amarillas V"])
    estilizar_header(ws_hist, 1, 11, bg="3A3838")
    filas_hist = []
    for liga, df in datos_ligas.items():
        df_act = df[df["Temporada"] == "ACTUAL"]
        for _, row in df_act.iterrows():
            resumen = f"{row['Date'].strftime('%d/%m')} | {row['HomeTeam']} {int(row['FTHG'])}-{int(row['FTAG'])} {row['AwayTeam']}"
            def nv(c):
                return int(row[c]) if pd.notna(row.get(c)) else None
            filas_hist.append([
                liga, row["Date"].strftime("%Y-%m-%d"),
                row["HomeTeam"], int(row["FTHG"]), int(row["FTAG"]), row["AwayTeam"], resumen,
                nv("HC"), nv("AC"), nv("HY"), nv("AY")
            ])
    filas_hist.sort(key=lambda x: x[1], reverse=True)
    for f in filas_hist:
        ws_hist.append(f)
    max_fila_hist = len(filas_hist) + 1
    autoajustar_columnas(ws_hist)
    ws_hist.sheet_state = "hidden"

    ws_prox["A1"] = f"PREDICCIONES PRÓXIMA FECHA - {len(orden_ligas)} LIGAS (Actualizado: {ahora})"
    headers_prox = [
        "Liga", "Fecha", "Hora", "Local", "Visita", "xG Local", "xG Visita",
        "Prob 1", "Prob X", "Prob 2", "Cuota 1", "Cuota X", "Cuota 2",
        "Over 2.5", "Under 2.5", "BTTS", "Marcador Top",
        "B365 1", "B365 X", "B365 2", "Valor 1", "Valor X", "Valor 2"
    ]
    ws_prox.append([])
    ws_prox.append(headers_prox)
    estilizar_header(ws_prox, 3, len(headers_prox))

    hoy_cl = hoy_chile_str()
    lista_proximos = []
    claves_fd = set()

    if not fixtures_fd.empty:
        for _, row in fixtures_fd.iterrows():
            liga = CODIGOS_A_LIGA.get(row["Div"])
            loc, vis = str(row.get("HomeTeam", "")).strip(), str(row.get("AwayTeam", "")).strip()
            fecha_dt = pd.to_datetime(row.get("Date", ""), dayfirst=True, errors="coerce")
            fecha_str = fecha_dt.strftime("%Y-%m-%d") if pd.notna(fecha_dt) else str(row.get("Date", ""))
            hora = "" if pd.isna(row.get("Time")) else str(row.get("Time"))
            fecha_str, hora = uk_a_chile(fecha_str, hora)
            if fecha_str < hoy_cl:
                continue
            def odd(col):
                v = row.get(col)
                return float(v) if pd.notna(v) and float(v) > 1.0 else None
            lista_proximos.append({
                "liga": liga, "fecha": fecha_str, "hora": hora, "loc": loc, "vis": vis,
                "b1": odd("B365H"), "bx": odd("B365D"), "b2": odd("B365A")
            })
            claves_fd.add((liga, loc, vis))

    agregados_espn = 0
    for item_e in fixtures_espn:
        if item_e["fecha"] < hoy_cl:
            continue
        if (item_e["liga"], item_e["loc"], item_e["vis"]) not in claves_fd:
            lista_proximos.append(item_e)
            claves_fd.add((item_e["liga"], item_e["loc"], item_e["vis"]))
            agregados_espn += 1
    print(f"Fixtures totales europeos: {len(lista_proximos)} ({agregados_espn} desde respaldo ESPN)")

    for liga, partidos_pa in fixtures_pitchapi.items():
        for p in partidos_pa:
            if p["Fecha"] >= hoy_cl:
                lista_proximos.append({
                    "liga": liga, "fecha": p["Fecha"], "hora": p["Hora"],
                    "loc": p["HomeTeam"], "vis": p["AwayTeam"], "b1": None, "bx": None, "b2": None
                })

    lista_proximos.sort(key=lambda x: (x["fecha"], x["liga"]))

    fila_prox = 4
    for item in lista_proximos:
        m = modelos.get(item["liga"])
        if not m or item["loc"] not in m["alpha"] or item["vis"] not in m["alpha"]:
            continue
        pred = predecir_dixon_coles(m, item["loc"], item["vis"])
        ws_prox.append([
            item["liga"], item["fecha"], item["hora"], item["loc"], item["vis"],
            pred["lam"], pred["mu"], pred["prob_1"], pred["prob_x"], pred["prob_2"],
            1.0 / pred["prob_1"], 1.0 / pred["prob_x"], 1.0 / pred["prob_2"],
            pred["over_25"], pred["under_25"], pred["btts"], pred["marcador_top"],
            item["b1"], item["bx"], item["b2"],
            f'=IF(ISNUMBER(R{fila_prox}), H{fila_prox}*R{fila_prox}-1, "")',
            f'=IF(ISNUMBER(S{fila_prox}), I{fila_prox}*S{fila_prox}-1, "")',
            f'=IF(ISNUMBER(T{fila_prox}), J{fila_prox}*T{fila_prox}-1, "")',
        ])
        fila_prox += 1
    autoajustar_columnas(ws_prox)
    ws_prox.sheet_state = "hidden"

    BG_APP    = PatternFill("solid", start_color="0F172A", end_color="0F172A")
    BG_CARD   = PatternFill("solid", start_color="1E293B", end_color="1E293B")
    BG_SUB    = PatternFill("solid", start_color="172033", end_color="172033")
    BG_HDR    = PatternFill("solid", start_color="312E81", end_color="312E81")
    BG_SUBHDR = PatternFill("solid", start_color="1E3A5F", end_color="1E3A5F")
    BG_INPUT  = PatternFill("solid", start_color="273549", end_color="273549")

    BORDE_CARD   = Side(style="thin", color="334155")
    BORDE_GOLD   = Side(style="medium", color="F59E0B")
    BORDER_SLATE = Border(left=BORDE_CARD, right=BORDE_CARD, top=BORDE_CARD, bottom=BORDE_CARD)
    BORDER_SEL   = Border(left=BORDE_GOLD, right=BORDE_GOLD, top=BORDE_GOLD, bottom=BORDE_GOLD)

    F_WHITE_B = Font(color="F8FAFC", bold=True, size=10)
    F_WHITE   = Font(color="E2E8F0", size=10)
    F_MUTED   = Font(color="94A3B8", bold=True, size=9)
    F_CYAN_B  = Font(color="38BDF8", bold=True, size=10)
    F_GOLD_B  = Font(color="FDE68A", bold=True, size=10.5)

    for r in range(1, 37):
        for c in range(1, 18):
            ws_dash.cell(r, c).fill = BG_APP
            ws_dash.cell(r, c).font = F_WHITE

    def titulo_card(rango, texto):
        ws_dash.merge_cells(rango)
        c = ws_dash[rango.split(":")[0]]
        c.value = texto
        c.font = Font(color="F8FAFC", bold=True, size=10)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        min_c, min_r, max_c, max_r = openpyxl.utils.range_boundaries(rango)
        for rr in range(min_r, max_r + 1):
            for cc in range(min_c, max_c + 1):
                ws_dash.cell(rr, cc).fill = BG_HDR

    def pintar_card_cuerpo(c1, r1, c2, r2):
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                cell = ws_dash.cell(rr, cc)
                cell.fill = BG_CARD
                cell.border = BORDER_SLATE

    ws_dash.merge_cells("B1:P1")
    ws_dash["B1"] = f"LOS PICKS DEL TIOCLETUS  |  MODELO DIXON-COLES {len(orden_ligas)} LIGAS"
    ws_dash["B1"].font = Font(bold=True, size=14, color="F8FAFC")
    ws_dash["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for cc in range(2, 17):
        ws_dash.cell(1, cc).fill = PatternFill("solid", start_color="1E1B4B", end_color="1E1B4B")
    ws_dash.row_dimensions[1].height = 34

    ws_dash.merge_cells("B2:P2")
    ws_dash["B2"] = f"Actualizado: {ahora}  |  Elige Liga, Local y Visita en los selectores dorados de la izquierda"
    ws_dash["B2"].font = Font(italic=True, size=9.5, color="93C5FD")
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for cc in range(2, 17):
        ws_dash.cell(2, cc).fill = BG_SUB
    ws_dash.row_dimensions[2].height = 22
    ws_dash.row_dimensions[3].height = 8

    for nombre_logo in ["logo_tiocletus.png", "logo_tiocletus.jpg", "logo_tiocletus.jpeg"]:
        if os.path.exists(nombre_logo):
            img_logo = XLImage(nombre_logo)
            img_logo.width = 68; img_logo.height = 68
            ws_dash.add_image(img_logo, "O1")
            break

    titulo_card("B4:F4", "1. CONFIGURACIÓN Y RADIOGRAFÍA DEL PARTIDO")
    ws_dash.row_dimensions[4].height = 22
    pintar_card_cuerpo(2, 5, 6, 11)

    for r_lbl, r_val, txt_lbl, val_def in [(5, 6, "LIGA", "La Liga"), (7, 8, "EQUIPO LOCAL", "Real Madrid"), (9, 10, "EQUIPO VISITA", "Barcelona")]:
        cl = ws_dash.cell(r_lbl, 2, txt_lbl); cl.font = F_MUTED; cl.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)
        ws_dash.row_dimensions[r_lbl].height = 17
        cv = ws_dash.cell(r_val, 2, val_def); cv.font = F_GOLD_B; cv.fill = BG_INPUT; cv.border = BORDER_SEL; cv.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash.row_dimensions[r_val].height = 23

    dv_liga = DataValidation(type="list", formula1=f"Parametros_Equipos!$L$2:$L${1 + len(orden_ligas)}", allow_blank=False)
    ws_dash.add_data_validation(dv_liga); dv_liga.add("B6")
    dv_eq = DataValidation(type="list", formula1="Parametros_Equipos!$K$2:$K$33", allow_blank=False)
    ws_dash.add_data_validation(dv_eq); dv_eq.add("B8"); dv_eq.add("B10")

    ws_dash.merge_cells("C5:D5"); ws_dash["C5"] = "=$B$8"
    ws_dash.merge_cells("E5:F5"); ws_dash["E5"] = "=$B$10"
    for cc in range(3, 7):
        c = ws_dash.cell(5, cc); c.font = Font(color="38BDF8" if cc < 5 else "A78BFA", bold=True, size=10); c.fill = BG_SUBHDR; c.alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.merge_cells("C6:D6"); ws_dash["C6"] = "=EXP(D10+D7-F8+C11)"
    ws_dash.merge_cells("E6:F6"); ws_dash["E6"] = "=EXP(D10+F7-D8)"
    for c_ref, col_hex in [("C6", "38BDF8"), ("E6", "A78BFA")]:
        c = ws_dash[c_ref]; c.number_format = "0.00"; c.font = Font(color=col_hex, bold=True, size=16); c.alignment = Alignment(horizontal="center", vertical="center")

    rango_a = f"Parametros_Equipos!$A$2:$A${max_fila_param}"
    stats_pairs = [
        (7, "Ataque L", f'=IFERROR(INDEX(Parametros_Equipos!$D$2:$D${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)',
            "Ataque V", f'=IFERROR(INDEX(Parametros_Equipos!$D$2:$D${max_fila_param},MATCH($B$6&"|"&$B$10,{rango_a},0)),0)'),
        (8, "Defensa L", f'=IFERROR(INDEX(Parametros_Equipos!$E$2:$E${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)',
            "Defensa V", f'=IFERROR(INDEX(Parametros_Equipos!$E$2:$E${max_fila_param},MATCH($B$6&"|"&$B$10,{rango_a},0)),0)'),
        (9, "Rating L", "=D7+D8", "Rating V", "=F7+F8"),
        (10, "Base Liga", f'=IFERROR(INDEX(Parametros_Equipos!$F$2:$F${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)',
             "Factor Rho", f'=IFERROR(INDEX(Parametros_Equipos!$H$2:$H${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)'),
    ]
    for r, l1, f1, l2, f2 in stats_pairs:
        ws_dash.cell(r, 3, l1).font = F_MUTED; ws_dash.cell(r, 3).alignment = Alignment(horizontal="right", vertical="center")
        v1 = ws_dash.cell(r, 4, f1); v1.font = F_WHITE_B if r == 9 else F_WHITE; v1.number_format = "0.000"; v1.alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.cell(r, 5, l2).font = F_MUTED; ws_dash.cell(r, 5).alignment = Alignment(horizontal="right", vertical="center")
        v2 = ws_dash.cell(r, 6, f2); v2.font = F_WHITE_B if r == 9 else F_WHITE; v2.number_format = "0.000"; v2.alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.cell(11, 2, "Ventaja Local (Gamma)").font = F_MUTED; ws_dash.cell(11, 2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cg = ws_dash.cell(11, 3, f'=IFERROR(INDEX(Parametros_Equipos!$G$2:$G${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)')
    cg.font = F_WHITE; cg.number_format = "0.000"; cg.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.merge_cells("D11:F11")
    cp_g = ws_dash.cell(11, 4, '="+" & TEXT(EXP(C11)-1,"0.0%") & " goles en casa"'); cp_g.font = F_CYAN_B; cp_g.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[11].height = 21; ws_dash.row_dimensions[12].height = 10

    titulo_card("B13:F13", "2. MERCADOS Y CALCULADORA DE VALOR")
    ws_dash.row_dimensions[13].height = 22
    pintar_card_cuerpo(2, 14, 6, 25)
    for c_i, txt in [(2, "Mercado"), (3, "Prob."), (4, "C. Justa"), (5, "Tu Cuota"), (6, "Valor")]:
        c = ws_dash.cell(14, c_i, txt); c.font = Font(color="38BDF8", bold=True, size=9.5); c.fill = BG_SUBHDR
        c.alignment = Alignment(horizontal="center" if c_i > 2 else "left", vertical="center", indent=1 if c_i == 2 else 0)
    ws_dash.row_dimensions[14].height = 21

    mercados = [
        (15, "Victoria Local (1)",  "=SUMPRODUCT(($H$6:$H$13>$I$5:$P$5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (16, "Empate (X)",          "=SUMPRODUCT(($H$6:$H$13=$I$5:$P$5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (17, "Victoria Visita (2)", "=SUMPRODUCT(($H$6:$H$13<$I$5:$P$5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (18, "Doble Op. 1X",        "=C15+C16"), (19, "Doble Op. X2", "=C16+C17"), (20, "Doble Op. 12", "=C15+C17"),
        (21, "Over 1.5 Goles",      "=SUMPRODUCT((($H$6:$H$13+$I$5:$P$5)>1.5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (22, "Over 2.5 Goles",      "=SUMPRODUCT((($H$6:$H$13+$I$5:$P$5)>2.5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (23, "Under 2.5 Goles",     "=1-C22"),
        (24, "Over 3.5 Goles",      "=SUMPRODUCT((($H$6:$H$13+$I$5:$P$5)>3.5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (25, "Ambos Marcan (BTTS)", "=SUM($J$7:$P$13)/SUM($I$6:$P$13)"),
    ]
    for r, lbl, form in mercados:
        ws_dash.row_dimensions[r].height = 20
        cl = ws_dash.cell(r, 2, lbl); cl.font = F_WHITE_B; cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cp = ws_dash.cell(r, 3, form); cp.font = F_WHITE; cp.number_format = "0.0%"; cp.alignment = Alignment(horizontal="center", vertical="center")
        cc = ws_dash.cell(r, 4, f"=IF(C{r}>0, 1/C{r}, 0)"); cc.font = F_CYAN_B; cc.number_format = "0.00"; cc.alignment = Alignment(horizontal="center", vertical="center")
        ctu = ws_dash.cell(r, 5, None); ctu.fill = BG_INPUT; ctu.font = F_GOLD_B; ctu.number_format = "0.00"; ctu.alignment = Alignment(horizontal="center", vertical="center")
        cv = ws_dash.cell(r, 6, f'=IF(ISNUMBER(E{r}), C{r}*E{r}-1, "")'); cv.font = F_WHITE_B; cv.number_format = "+0.0%;-0.0%;0.0%"; cv.alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.conditional_formatting.add("F15:F25", FormulaRule(formula=["AND(ISNUMBER(F15),F15>0.05)"], fill=PatternFill("solid", start_color="064E3B", end_color="064E3B"), font=Font(color="34D399", bold=True)))
    ws_dash.conditional_formatting.add("F15:F25", FormulaRule(formula=["AND(ISNUMBER(F15),F15<0)"], fill=PatternFill("solid", start_color="450A0A", end_color="450A0A"), font=Font(color="F87171")))

    titulo_card("B27:F27", "GUÍA RÁPIDA DE VALOR")
    pintar_card_cuerpo(2, 28, 6, 29)
    ws_dash.merge_cells("B28:F28"); ws_dash["B28"] = "Escribe la cuota de tu casa en 'Tu Cuota' (recuadro dorado)."; ws_dash["B28"].font = Font(color="94A3B8", size=9); ws_dash["B28"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.merge_cells("B29:F29"); ws_dash["B29"] = "Verde (> +5%): Valor matemático   |   Rojo (< 0%): Cuota baja"; ws_dash["B29"].font = Font(color="34D399", bold=True, size=9); ws_dash["B29"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    titulo_card("H4:P4", "3. MATRIZ DE MARCADORES EXACTOS (Local en filas \\ Visita en columnas)")
    pintar_card_cuerpo(8, 5, 16, 13)
    ws_dash.cell(5, 8, "L \\ V").font = F_CYAN_B; ws_dash.cell(5, 8).fill = BG_SUBHDR; ws_dash.cell(5, 8).alignment = Alignment(horizontal="center", vertical="center")
    for j in range(8):
        c = ws_dash.cell(5, 9 + j, j); c.font = F_CYAN_B; c.fill = BG_SUBHDR; c.alignment = Alignment(horizontal="center", vertical="center")

    for i in range(8):
        r = 6 + i
        cr = ws_dash.cell(r, 8, i); cr.font = F_CYAN_B; cr.fill = BG_SUBHDR; cr.alignment = Alignment(horizontal="center", vertical="center")
        for j in range(8):
            col_let = get_column_letter(9 + j)
            if i == 0 and j == 0: f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1-$C$6*$E$6*$F$10)"
            elif i == 0 and j == 1: f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1+$C$6*$F$10)"
            elif i == 1 and j == 0: f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1+$E$6*$F$10)"
            elif i == 1 and j == 1: f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1-$F$10)"
            else: f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)"
            c = ws_dash.cell(r, 9 + j, f_c); c.number_format = "0.0%"; c.font = Font(color="F8FAFC", size=9); c.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.conditional_formatting.add("I6:P13", ColorScaleRule(start_type="min", start_color="1E293B", end_type="max", end_color="059669"))

    for k in range(64):
        i, j = k // 8, k % 8
        ref_m = f"{get_column_letter(9 + j)}{6 + i}"
        ws_dash.cell(6 + k, 27, f"={ref_m}+(64-{k})*0.0000000001")
        ws_dash.cell(6 + k, 28, f"{i}-{j}")
        ws_dash.cell(6 + k, 29, f"={ref_m}")
    for col_hid in ["AA", "AB", "AC"]:
        ws_dash.column_dimensions[col_hid].hidden = True

    titulo_card("H15:P15", "4. TOP 5 MARCADORES MÁS PROBABLES")
    pintar_card_cuerpo(8, 16, 16, 21)
    ws_dash.cell(16, 8, "#")
    ws_dash.merge_cells("I16:J16"); ws_dash["I16"] = "Marcador"
    ws_dash.merge_cells("K16:L16"); ws_dash["K16"] = "Probabilidad"
    ws_dash.merge_cells("M16:N16"); ws_dash["M16"] = "Cuota Justa"
    ws_dash.merge_cells("O16:P16"); ws_dash["O16"] = "Resultado"
    for c_i in range(8, 17):
        c = ws_dash.cell(16, c_i); c.font = Font(color="38BDF8", bold=True, size=9); c.fill = BG_SUBHDR; c.alignment = Alignment(horizontal="center", vertical="center")

    for rank in range(1, 6):
        r = 16 + rank
        ws_dash.cell(r, 8, f"{rank}°").font = F_MUTED; ws_dash.cell(r, 8).alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.merge_cells(f"I{r}:J{r}"); cm = ws_dash.cell(r, 9, f"=INDEX($AB$6:$AB$69,MATCH(LARGE($AA$6:$AA$69,{rank}),$AA$6:$AA$69,0))"); cm.font = F_CYAN_B; cm.alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.merge_cells(f"K{r}:L{r}"); cp = ws_dash.cell(r, 11, f"=INDEX($AC$6:$AC$69,MATCH(LARGE($AA$6:$AA$69,{rank}),$AA$6:$AA$69,0))"); cp.font = F_WHITE_B; cp.number_format = "0.0%"; cp.alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.merge_cells(f"M{r}:N{r}"); cc = ws_dash.cell(r, 13, f"=IF(K{r}>0,1/K{r},0)"); cc.font = F_WHITE; cc.number_format = "0.00"; cc.alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.merge_cells(f"O{r}:P{r}"); cr = ws_dash.cell(r, 15, f'=IF(VALUE(LEFT(I{r},1))>VALUE(RIGHT(I{r},1)),"Gana Local",IF(VALUE(LEFT(I{r},1))<VALUE(RIGHT(I{r},1)),"Gana Visita","Empate"))'); cr.font = F_MUTED; cr.alignment = Alignment(horizontal="center", vertical="center")

    titulo_card("H23:P23", "5. FORMA RECIENTE (ÚLTIMOS 5 PARTIDOS EN LIGA)")
    pintar_card_cuerpo(8, 24, 16, 29)
    ws_dash.merge_cells("H24:K24"); ws_dash["H24"] = '="Local: "&B8'
    ws_dash.merge_cells("L24:P24"); ws_dash["L24"] = '="Visita: "&B10'
    for c_i in range(8, 17):
        c = ws_dash.cell(24, c_i); c.font = Font(color="38BDF8" if c_i < 12 else "A78BFA", bold=True, size=9); c.fill = BG_SUBHDR; c.alignment = Alignment(horizontal="center", vertical="center")
    for k in range(1, 6):
        r = 24 + k; ws_dash.row_dimensions[r].height = 20
        ws_dash.merge_cells(f"H{r}:K{r}")
        fl = (f'=IFERROR(INDEX(Historico_Resultados!$G$2:$G${max_fila_hist},_xlfn.AGGREGATE(15,6,(ROW(Historico_Resultados!$A$2:$A${max_fila_hist})-1)/'
              f'((Historico_Resultados!$A$2:$A${max_fila_hist}=$B$6)*((Historico_Resultados!$C$2:$C${max_fila_hist}=$B$8)+(Historico_Resultados!$F$2:$F${max_fila_hist}=$B$8))),{k})),"")')
        cl = ws_dash.cell(r, 8, fl); cl.font = Font(color="E2E8F0", size=9); cl.alignment = Alignment(horizontal="left", indent=1, vertical="center")
        ws_dash.merge_cells(f"L{r}:P{r}")
        fv = (f'=IFERROR(INDEX(Historico_Resultados!$G$2:$G${max_fila_hist},_xlfn.AGGREGATE(15,6,(ROW(Historico_Resultados!$A$2:$A${max_fila_hist})-1)/'
              f'((Historico_Resultados!$A$2:$A${max_fila_hist}=$B$6)*((Historico_Resultados!$C$2:$C${max_fila_hist}=$B$10)+(Historico_Resultados!$F$2:$F${max_fila_hist}=$B$10))),{k})),"")')
        cv = ws_dash.cell(r, 12, fv); cv.font = Font(color="E2E8F0", size=9); cv.alignment = Alignment(horizontal="left", indent=1, vertical="center")

    ws_dash.row_dimensions[30].height = 10
    titulo_card("B31:P31", "6. CÓRNERS Y TARJETAS AMARILLAS ESPERADAS (LIGAS EUROPEAS)")
    ws_dash.row_dimensions[31].height = 22
    pintar_card_cuerpo(2, 32, 16, 34)
    ws_dash.cell(32, 2, "Mercado"); ws_dash.cell(32, 3, "Local"); ws_dash.cell(32, 4, "Visita")
    ws_dash.merge_cells("E32:F32"); ws_dash["E32"] = "Total Esperado"
    ws_dash.merge_cells("H32:I32"); ws_dash["H32"] = "Línea Baja"
    ws_dash.merge_cells("J32:K32"); ws_dash["J32"] = "Línea Media"
    ws_dash.merge_cells("L32:M32"); ws_dash["L32"] = "Línea Alta"
    ws_dash.merge_cells("N32:P32"); ws_dash["N32"] = "Nota"
    for c_i in list(range(2, 7)) + list(range(8, 17)):
        c = ws_dash.cell(32, c_i); c.font = Font(color="38BDF8", bold=True, size=9.5); c.fill = BG_SUBHDR
        c.alignment = Alignment(horizontal="center" if c_i > 2 else "left", vertical="center", indent=1 if c_i == 2 else 0)
    ws_dash.row_dimensions[32].height = 21

    for r_e, nom_e, c_a, c_d, c_b, c_g, l1, l2, l3, t1, t2, t3 in [
        (33, "Córners", "$M$", "$N$", "$O$", "$P$", 8, 9, 10, "+8.5", "+9.5", "+10.5"),
        (34, "Tarjetas Amarillas", "$Q$", "$R$", "$S$", "$T$", 3, 4, 5, "+3.5", "+4.5", "+5.5"),
    ]:
        ws_dash.row_dimensions[r_e].height = 22
        ws_dash.cell(r_e, 2, nom_e).font = F_WHITE_B; ws_dash.cell(r_e, 2).alignment = Alignment(horizontal="left", indent=1, vertical="center")
        idx_b  = f"INDEX(Parametros_Equipos!{c_b}2:{c_b}{max_fila_param},MATCH($B$6&\"|\"&$B$8,{rango_a},0))"
        idx_al = f"INDEX(Parametros_Equipos!{c_a}2:{c_a}{max_fila_param},MATCH($B$6&\"|\"&$B$8,{rango_a},0))"
        idx_av = f"INDEX(Parametros_Equipos!{c_a}2:{c_a}{max_fila_param},MATCH($B$6&\"|\"&$B$10,{rango_a},0))"
        idx_dl = f"INDEX(Parametros_Equipos!{c_d}2:{c_d}{max_fila_param},MATCH($B$6&\"|\"&$B$8,{rango_a},0))"
        idx_dv = f"INDEX(Parametros_Equipos!{c_d}2:{c_d}{max_fila_param},MATCH($B$6&\"|\"&$B$10,{rango_a},0))"
        idx_g  = f"INDEX(Parametros_Equipos!{c_g}2:{c_g}{max_fila_param},MATCH($B$6&\"|\"&$B$8,{rango_a},0))"
        cl_e = ws_dash.cell(r_e, 3, f'=IF(ISNUMBER({idx_b}),EXP({idx_b}+{idx_al}-{idx_dv}+{idx_g}),"N/D")')
        cv_e = ws_dash.cell(r_e, 4, f'=IF(ISNUMBER(C{r_e}),EXP({idx_b}+{idx_av}-{idx_dl}),"N/D")')
        for cell_x in (cl_e, cv_e):
            cell_x.font = F_WHITE; cell_x.number_format = "0.00"; cell_x.alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.merge_cells(f"E{r_e}:F{r_e}")
        ctot = ws_dash.cell(r_e, 5, f'=IF(ISNUMBER(C{r_e}),C{r_e}+D{r_e},"N/D")'); ctot.font = F_CYAN_B; ctot.number_format = "0.00"; ctot.alignment = Alignment(horizontal="center", vertical="center")
        for col_m, k_lin, txt_lin in [(8, l1, t1), (10, l2, t2), (12, l3, t3)]:
            ws_dash.merge_cells(start_row=r_e, start_column=col_m, end_row=r_e, end_column=col_m + 1)
            cm = ws_dash.cell(r_e, col_m, f'=IF(ISNUMBER(E{r_e}),"{txt_lin}: "&TEXT(1-POISSON({k_lin},E{r_e},TRUE),"0.0%"),"N/D")')
            cm.font = F_WHITE_B; cm.alignment = Alignment(horizontal="center", vertical="center")
        ws_dash.merge_cells(f"N{r_e}:P{r_e}")
        cn = ws_dash.cell(r_e, 14, f'=IF(ISNUMBER(E{r_e}),"Modelo Poisson activo","Sin datos en fuente")'); cn.font = F_MUTED; cn.alignment = Alignment(horizontal="center", vertical="center")

    anchos = {"A": 2, "B": 30, "C": 11, "D": 11, "E": 11, "F": 11, "G": 3, "H": 8, "I": 9.5, "J": 9.5, "K": 9.5, "L": 9.5, "M": 9.5, "N": 9.5, "O": 9.5, "P": 9.5, "Q": 2}
    for col_let, w in anchos.items():
        ws_dash.column_dimensions[col_let].width = w

    wb.active = ws_dash
    try:
        wb.save(ARCHIVO_EXCEL)
        print(f"\nDashboard actualizado ({len(orden_ligas)} ligas): {os.path.abspath(ARCHIVO_EXCEL)}")
    except PermissionError:
        respaldo = f"Modelo_Dixon_Coles_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        wb.save(respaldo)
        print(f"\nCierra '{ARCHIVO_EXCEL}'. Se guardó copia en: {respaldo}")


if __name__ == "__main__":
    modelos, modelos_c, modelos_y, datos_ligas = {}, {}, {}, {}

    for nombre, codigo in LIGAS_FOOTBALL_DATA.items():
        print(f"Entrenando [FD]: {nombre}...")
        df_l = cargar_datos_football_data(codigo)
        if not df_l.empty:
            datos_ligas[nombre] = df_l
            modelos[nombre] = entrenar_dixon_coles(df_l)
            modelos_c[nombre] = entrenar_poisson_estadistica(df_l, "HC", "AC")
            modelos_y[nombre] = entrenar_poisson_estadistica(df_l, "HY", "AY")

    print("Descargando fixtures europeos (Football-Data)...")
    fixtures_fd = cargar_fixtures_football_data()

    print("Completando fixtures día a día desde ESPN...")
    fixtures_espn = cargar_fixtures_espn(modelos)

    fixtures_pitchapi = {}
    if PITCHAPI_KEY:
        try:
            with PitchAPI(api_key=PITCHAPI_KEY) as client:
                resp_ligas = client.leagues.list()
                todas = resp_ligas.leagues if hasattr(resp_ligas, "leagues") else resp_ligas

                for etiqueta, nom_api, paises, fb_id in LIGAS_PITCHAPI_CONFIG:
                    lid, seasons = buscar_liga_pitchapi(todas, nom_api, paises, fb_id)
                    if not lid or not seasons:
                        print(f"  Aviso: no encontré '{nom_api}' en PitchAPI.")
                        continue
                    temps = seasons[-2:]
                    print(f"Entrenando [PitchAPI]: {etiqueta} ({lid}, {temps})...")
                    df_pa, prox_pa = cargar_datos_pitchapi(client, lid, temps)
                    if not df_pa.empty and len(df_pa) >= 20:
                        datos_ligas[etiqueta] = df_pa
                        modelos[etiqueta] = entrenar_dixon_coles(df_pa)
                        fixtures_pitchapi[etiqueta] = prox_pa
                    else:
                        print(f"  Aviso: pocos partidos para {etiqueta} ({len(df_pa)}).")
        except Exception as e:
            print(f"Error conectando con PitchAPI: {e}")

    construir_excel(modelos, modelos_c, modelos_y, datos_ligas, fixtures_fd, fixtures_espn, fixtures_pitchapi)
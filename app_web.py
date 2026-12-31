import os
import re
import base64
import unicodedata
import difflib
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo
import requests
import numpy as np
import pandas as pd
import openpyxl
import streamlit as st
from scipy.stats import poisson

st.set_page_config(page_title="Los Picks del TioCletus", page_icon="🐶", layout="wide")

ARCHIVO_MODELO = "Modelo_Dixon_Coles_12_Ligas.xlsx"
ARCHIVO_TOP10 = "Top_10_Picks.xlsx"
ARCHIVO_HISTORIAL = "historial_picks.csv"
TELEGRAM_URL = "https://t.me/+EqKVOPX7EQE2NGIx"

ALIAS_ESCUDOS = {
    "Man City": "Manchester City", "Man United": "Manchester United",
    "Nott'm Forest": "Nottingham Forest", "Wolves": "Wolverhampton Wanderers",
    "Newcastle": "Newcastle United", "Tottenham": "Tottenham Hotspur",
    "West Ham": "West Ham United", "Brighton": "Brighton and Hove Albion",
    "Leeds": "Leeds United", "Leicester": "Leicester City",
    "Ipswich": "Ipswich Town", "Coventry": "Coventry City", "Bournemouth": "AFC Bournemouth",
    "West Brom": "West Bromwich Albion", "Preston": "Preston North End", "QPR": "Queens Park Rangers",
    "Sheffield Weds": "Sheffield Wednesday",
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
    "Sp Braga": "SC Braga", "Sp Lisbon": "Sporting CP", "Guimaraes": "Vitoria Guimaraes",
    "Estrela": "Estrela da Amadora",
    "PSV Eindhoven": "PSV", "AZ Alkmaar": "AZ", "For Sittard": "Fortuna Sittard",
    "Nijmegen": "NEC Nijmegen", "Zwolle": "PEC Zwolle",
    "St. Truiden": "Sint-Truiden", "Union SG": "Union Saint-Gilloise", "Standard": "Standard Liege",
    "Hearts": "Heart of Midlothian", "St Mirren": "St. Mirren", "St Johnstone": "St. Johnstone",
    "Partick": "Partick Thistle", "Raith Rvs": "Raith Rovers", "Ayr": "Ayr United",
    "Morton": "Greenock Morton", "Airdrie Utd": "Airdrieonians",
    "Olympiakos": "Olympiacos", "PAOK": "PAOK Salonika", "AEK": "AEK Athens",
    "Al Hazem": "Al Hazm", "Al Kholood": "Al-Kholood",
    "Colo Colo": "Colo-Colo", "U. De Chile": "Universidad de Chile", "U. Catolica": "Universidad Catolica",
    "Guadalajara": "CD Guadalajara", "Pumas": "Pumas UNAM", "America": "Club America",
    "Atletico-MG": "Atletico Mineiro", "Athletico-PR": "Athletico Paranaense",
    "Bragantino": "Red Bull Bragantino", "Vasco": "Vasco da Gama", "Vitoria": "EC Vitoria",
}

MAPA_LIGAS_FUENTES = {
    "Premier League":                  ("eng.1",             "England",       ["english premier league"]),
    "Championship":                    ("eng.2",             "England",       ["english league championship"]),
    "La Liga":                         ("esp.1",             "Spain",         ["spanish la liga"]),
    "La Liga 2 (Espana)":              ("esp.2",             "Spain",         ["spanish la liga 2", "la liga 2"]),
    "Serie A":                         ("ita.1",             "Italy",         ["italian serie a"]),
    "Bundesliga":                      ("ger.1",             "Germany",       ["german bundesliga"]),
    "Ligue 1":                         ("fra.1",             "France",        ["french ligue 1"]),
    "Eredivisie (Holanda)":            ("ned.1",             "Netherlands",   ["dutch eredivisie", "eredivisie"]),
    "Eerste Divisie (Holanda 2)":      ("ned.2",             "Netherlands",   ["eerste divisie"]),
    "Pro League (Belgica)":            ("bel.1",             "Belgium",       ["belgian pro league", "pro league"]),
    "Liga Portugal":                   ("por.1",             "Portugal",      ["portuguese primeira liga", "primeira liga"]),
    "Super Lig (Turquia)":             ("tur.1",             "Turkey",        ["turkish super lig", "super lig"]),
    "Premiership (Escocia)":           ("sco.1",             "Scotland",      ["scottish premier", "premiership"]),
    "Championship (Escocia 2)":        ("sco.2",             "Scotland",      ["scottish championship"]),
    "Super League (Grecia)":           ("gre.1",             "Greece",        ["greek superleague", "super league"]),
    "Liga de Primera (Chile)":         ("chi.1",             "Chile",         ["chilean primera", "primera"]),
    "Saudi Pro League (Arabia)":       ("ksa.1",             "Saudi Arabia",  ["pro league", "saudi"]),
    "Saudi First Division (Arabia 2)": ("ksa.2",             "Saudi Arabia",  ["first division", "division 1"]),
    "Qatar Stars League":              ("qat.1",             "Qatar",         ["stars league", "qatar"]),
    "Liga MX (Mexico)":                ("mex.1",             "Mexico",        ["mexican primera", "liga mx"]),
    "MLS (USA)":                       ("usa.1",             "United States", ["major league soccer", "mls"]),
    "Serie A (Brasil)":                ("bra.1",             "Brazil",        ["brazilian serie a", "serie a"]),
    "Serie B (Brasil)":                ("bra.2",             "Brazil",        ["brazilian serie b", "serie b"]),
    "Paulista A1 (Brasil)":            ("bra.camp.paulista", "Brazil",        ["paulista"]),
}

SVG_TELEGRAM = (
    '<svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor" style="flex-shrink:0;">'
    '<path d="M9.78 18.65l.28-4.23 7.68-6.92c.34-.31-.07-.46-.52-.19L7.74 13.3 3.64 12'
    'c-.88-.25-.89-.86.2-1.3l15.97-6.16c.73-.33 1.43.18 1.15 1.3l-2.72 12.81c-.19.91-.74 '
    '1.13-1.5.71L12.6 16.3l-1.99 1.93c-.23.23-.42.42-.83.42z"/></svg>'
)

st.markdown("""
<style>
.stApp { background-color: #0b0d12; color: #f8fafc; }
.block-container { padding-top: 1.2rem !important; padding-bottom: 2rem !important; max-width: 1220px; }

.stTabs [data-baseweb="tab-list"] { gap: 6px; border-bottom: 2px solid #252b3b; padding-bottom: 0; }
.stTabs [data-baseweb="tab"] {
  background: transparent; color: #94a3b8; font-weight: 800; font-size: 13.5px;
  padding: 10px 18px; border-radius: 8px 8px 0 0; letter-spacing: 0.4px;
}
.stTabs [aria-selected="true"] {
  background: #141821 !important; color: #ffffff !important;
  border-bottom: 3px solid #e50914 !important;
}

.topbar {
  background: linear-gradient(90deg, #141821 0%, #1a1014 60%, #141821 100%);
  border: 1px solid #252b3b; border-top: 3px solid #e50914;
  border-radius: 14px; padding: 14px 20px; margin-bottom: 14px;
  display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 12px;
}
.brand-box { display: flex; align-items: center; gap: 14px; }
.brand-logo {
  width: 62px; height: 62px; border-radius: 50%; object-fit: cover;
  border: 2.5px solid #e50914; box-shadow: 0 0 14px rgba(229,9,20,0.35);
}
.brand-name { font-size: 21px; font-weight: 900; letter-spacing: 0.6px; color: #ffffff; line-height: 1.1; }
.brand-sub { font-size: 12px; color: #94a3b8; margin-top: 3px; font-weight: 600; }
.topbar-right { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; }
.roi-pill {
  background: #064e3b; color: #34d399; border: 1px solid #10b981;
  padding: 7px 14px; border-radius: 999px; font-weight: 800; font-size: 12px; white-space: nowrap;
}
.tg-btn {
  display: inline-flex; align-items: center; gap: 7px;
  background: #229ed9; color: #ffffff !important; text-decoration: none !important;
  padding: 8px 16px; border-radius: 999px; font-weight: 800; font-size: 12.5px;
  box-shadow: 0 3px 12px rgba(34,158,217,0.35); white-space: nowrap;
}
.tg-btn:hover { background: #1a8bc1; color: #ffffff !important; }

.espn-card { background: #141821; border: 1px solid #252b3b; border-radius: 14px; padding: 16px 18px; margin-bottom: 14px; }
.espn-sec {
  color: #f8fafc; font-size: 12px; font-weight: 900; letter-spacing: 1.3px;
  text-transform: uppercase; border-left: 4px solid #e50914; padding-left: 9px; margin: 14px 0 10px;
}

.hero-board {
  background: linear-gradient(135deg, #141821 0%, #1c2230 50%, #141821 100%);
  border: 1px solid #252b3b; border-radius: 16px; padding: 20px 22px 16px; margin: 8px 0 14px;
}
.hero-row { display: flex; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap; }
.hero-team { flex: 1; min-width: 140px; display: flex; flex-direction: column; align-items: center; text-align: center; gap: 6px; }
.hero-tname { font-size: 20px; font-weight: 900; color: #ffffff; letter-spacing: 0.3px; }
.hero-meta { font-size: 11px; color: #94a3b8; font-weight: 600; }
.hero-center { text-align: center; min-width: 180px; }
.xg-lbl { font-size: 10px; font-weight: 800; letter-spacing: 1.6px; color: #e50914; text-transform: uppercase; }
.xg-score { font-size: 46px; font-weight: 900; color: #ffffff; line-height: 1.08; letter-spacing: 1px; margin: 2px 0; }
.xg-sub { font-size: 11px; color: #94a3b8; font-weight: 600; }
.prob-bar-wrap { margin-top: 16px; padding-top: 12px; border-top: 1px solid #252b3b; }
.prob-bar-labels { display: flex; justify-content: space-between; font-size: 13px; font-weight: 800; margin-bottom: 6px; }
.prob-bar { display: flex; height: 10px; border-radius: 999px; overflow: hidden; gap: 2px; }

.pick-banner {
  background: linear-gradient(90deg, #064e3b 0%, #065f46 70%, #047857 100%);
  border: 1px solid #10b981; border-left: 6px solid #34d399;
  border-radius: 14px; padding: 14px 22px; margin-bottom: 16px;
  display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 10px;
}
.pb-kicker { font-size: 10px; font-weight: 800; letter-spacing: 1.5px; color: #a7f3d0; text-transform: uppercase; }
.pb-title { font-size: 21px; font-weight: 900; color: #ffffff; }
.pb-sub { font-size: 12px; color: #d1fae5; font-weight: 600; }
.pb-pct { font-size: 38px; font-weight: 900; color: #34d399; line-height: 1; }

.mkt-row { display: flex; align-items: center; justify-content: space-between; padding: 8px 0; border-bottom: 1px solid #1f2636; gap: 10px; }
.mkt-row:last-child { border-bottom: none; }
.mkt-name { font-size: 13px; font-weight: 700; color: #e2e8f0; min-width: 145px; }
.mkt-bar-bg { flex: 1; height: 7px; background: #252b3b; border-radius: 999px; overflow: hidden; }
.mkt-bar-fill { height: 100%; border-radius: 999px; }
.mkt-pct { font-size: 13px; font-weight: 900; color: #ffffff; min-width: 48px; text-align: right; }
.mkt-odd { font-size: 12px; font-weight: 700; color: #38bdf8; min-width: 42px; text-align: right; }

.sc-grid { display: grid; grid-template-columns: repeat(5, 1fr); gap: 8px; margin-bottom: 14px; }
.sc-tile { background: #141821; border: 1px solid #252b3b; border-radius: 12px; padding: 10px 6px; text-align: center; }
.sc-tile.top1 { border-color: #10b981; background: #0f241f; }
.sc-val { font-size: 20px; font-weight: 900; color: #ffffff; }
.sc-pct { font-size: 12px; font-weight: 800; color: #34d399; margin-top: 2px; }
.sc-odd { font-size: 10.5px; color: #94a3b8; }

.stat-line { margin-bottom: 9px; }
.stat-line:last-child { margin-bottom: 0; }
.sl-top { display: flex; justify-content: space-between; font-size: 12.5px; font-weight: 700; margin-bottom: 3px; }

.kpi-card { background: #141821; border: 1px solid #252b3b; border-top: 3px solid #e50914; border-radius: 14px; padding: 15px 16px; text-align: center; }
.kpi-lbl { color: #94a3b8; font-size: 10.5px; font-weight: 800; letter-spacing: 1.2px; text-transform: uppercase; }
.kpi-val { font-size: 28px; font-weight: 900; margin-top: 4px; }

.badge-w { background:#059669; color:#fff; padding:4px 10px; border-radius:6px; font-weight:800; font-size:12px; display:inline-block; margin-right:5px; }
.badge-d { background:#64748b; color:#fff; padding:4px 10px; border-radius:6px; font-weight:800; font-size:12px; display:inline-block; margin-right:5px; }
.badge-l { background:#dc2626; color:#fff; padding:4px 10px; border-radius:6px; font-weight:800; font-size:12px; display:inline-block; margin-right:5px; }

/* Tarjetas Broadcast con Escudos (Top 10 y Próxima Fecha) */
.fx-card { background: #141821; border: 1px solid #252b3b; border-radius: 12px; padding: 12px 16px; margin-bottom: 10px; }
.fx-top {
  display: flex; justify-content: space-between; align-items: center;
  border-bottom: 1px solid #1f2636; padding-bottom: 8px; margin-bottom: 10px;
  font-size: 11.5px; color: #94a3b8; font-weight: 700;
}
.fx-league { display: inline-flex; align-items: center; gap: 7px; color: #f8fafc; font-weight: 800; }
.fx-league img { width: 22px; height: 22px; object-fit: contain; }
.fx-rank { background: #e50914; color: #fff; font-size: 10.5px; font-weight: 900; padding: 2px 7px; border-radius: 6px; margin-right: 4px; }
.fx-main { display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 12px; }
.fx-matchup { display: flex; align-items: center; gap: 10px; flex: 1.3; min-width: 250px; flex-wrap: wrap; }
.fx-team { display: inline-flex; align-items: center; gap: 7px; font-size: 14.5px; font-weight: 900; color: #ffffff; }
.fx-team img { width: 28px; height: 28px; object-fit: contain; filter: drop-shadow(0 2px 4px rgba(0,0,0,0.4)); }
.fx-vs { font-size: 11px; font-weight: 900; color: #e50914; background: #1f2636; padding: 2px 7px; border-radius: 6px; }
.fx-metrics { display: flex; align-items: center; gap: 10px; flex-wrap: wrap; font-size: 12px; color: #cbd5e1; font-weight: 700; }
.fx-pill { background: #1c2230; border: 1px solid #2b3347; padding: 5px 11px; border-radius: 8px; white-space: nowrap; }
.fx-pick-ok { background: #064e3b; border: 1px solid #10b981; color: #ecfdf5; padding: 5px 12px; border-radius: 8px; font-weight: 900; white-space: nowrap; }

table.heatmap { width:100%; border-collapse:collapse; text-align:center; font-size:13px; }
table.heatmap th { background:#1c2230; color:#e50914; padding:6px; border:1px solid #252b3b; font-weight:900; }
table.heatmap td { padding:6px; border:1px solid #252b3b; font-weight:700; color:#f8fafc; }

.footer-cta {
  background: linear-gradient(90deg, #141821 0%, #0f2940 50%, #141821 100%);
  border: 1px solid #1e4b6e; border-radius: 14px; padding: 18px 22px; margin-top: 22px;
  display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 12px;
}
</style>
""", unsafe_allow_html=True)


def hoy_chile_str():
    try:
        tz = ZoneInfo("America/Santiago")
    except Exception:
        tz = timezone(timedelta(hours=-3))
    return datetime.now(tz).date().strftime("%Y-%m-%d")


def normalizar(texto):
    s = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii")
    s = s.lower().replace("-", " ").replace(".", " ").replace("'", "")
    return re.sub(r"\s+", " ", s).strip()


def limpio_str(v):
    return "" if pd.isna(v) else str(v).strip()


def fmt_pct(v):
    try:
        x = float(v)
        return f"{x*100:.1f}%" if x <= 1.0 else f"{x:.1f}%"
    except Exception:
        return limpio_str(v)


def fmt_num(v):
    try:
        return f"{float(v):.2f}"
    except Exception:
        return limpio_str(v)


def logo_b64():
    for nombre in ["logo_tiocletus.png", "logo_tiocletus.jpg", "logo_tiocletus.jpeg"]:
        if os.path.exists(nombre):
            with open(nombre, "rb") as f:
                data = base64.b64encode(f.read()).decode("utf-8")
            mime = "jpeg" if nombre.lower().endswith((".jpg", ".jpeg")) else "png"
            return f"data:image/{mime};base64,{data}"
    return None


@st.cache_data(ttl=300)
def cargar_datos(mtime_modelo, mtime_top10):
    wb = openpyxl.load_workbook(ARCHIVO_MODELO, data_only=False)
    ws_p, ws_h, ws_f = wb["Parametros_Equipos"], wb["Historico_Resultados"], wb["Proxima_Fecha"]

    def f_opt(v):
        return float(v) if v is not None and isinstance(v, (int, float)) else None

    parametros, actualizado = {}, ""
    for r in range(2, ws_p.max_row + 1):
        liga, eq = ws_p.cell(r, 2).value, ws_p.cell(r, 3).value
        if liga and eq:
            parametros.setdefault(liga, {})[eq] = {
                "alpha": float(ws_p.cell(r, 4).value),
                "beta": float(ws_p.cell(r, 5).value),
                "base": float(ws_p.cell(r, 6).value),
                "gamma": float(ws_p.cell(r, 7).value),
                "rho": float(ws_p.cell(r, 8).value),
                "c_alpha": f_opt(ws_p.cell(r, 13).value), "c_beta": f_opt(ws_p.cell(r, 14).value),
                "c_base": f_opt(ws_p.cell(r, 15).value),  "c_gamma": f_opt(ws_p.cell(r, 16).value),
                "y_alpha": f_opt(ws_p.cell(r, 17).value), "y_beta": f_opt(ws_p.cell(r, 18).value),
                "y_base": f_opt(ws_p.cell(r, 19).value),  "y_gamma": f_opt(ws_p.cell(r, 20).value),
            }
            actualizado = str(ws_p.cell(r, 10).value or "")

    historico = {}
    for r in range(2, ws_h.max_row + 1):
        liga = ws_h.cell(r, 1).value
        if liga:
            historico.setdefault(liga, []).append({
                "fecha": str(ws_h.cell(r, 2).value),
                "local": str(ws_h.cell(r, 3).value),
                "gl": int(ws_h.cell(r, 4).value),
                "gv": int(ws_h.cell(r, 5).value),
                "visita": str(ws_h.cell(r, 6).value),
            })

    proximos = []
    for r in range(4, ws_f.max_row + 1):
        liga, loc, vis = ws_f.cell(r, 1).value, ws_f.cell(r, 4).value, ws_f.cell(r, 5).value
        if liga and loc and vis:
            proximos.append({
                "Liga": liga, "Fecha": str(ws_f.cell(r, 2).value)[:10],
                "Hora": str(ws_f.cell(r, 3).value or ""), "Local": loc, "Visita": vis,
                "xG L": float(ws_f.cell(r, 6).value), "xG V": float(ws_f.cell(r, 7).value),
                "Prob 1": f"{float(ws_f.cell(r, 8).value)*100:.1f}%",
                "Prob X": f"{float(ws_f.cell(r, 9).value)*100:.1f}%",
                "Prob 2": f"{float(ws_f.cell(r, 10).value)*100:.1f}%",
                "Over 2.5": f"{float(ws_f.cell(r, 14).value)*100:.1f}%",
                "BTTS": f"{float(ws_f.cell(r, 16).value)*100:.1f}%",
                "Marcador Top": str(ws_f.cell(r, 17).value or ""),
            })

    df_sol, df_val, df_cy = pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    if os.path.exists(ARCHIVO_TOP10):
        xl = pd.ExcelFile(ARCHIVO_TOP10)
        if "Top_10_Solidos" in xl.sheet_names: df_sol = pd.read_excel(xl, "Top_10_Solidos", skiprows=2)
        if "Top_10_Valor_B365" in xl.sheet_names: df_val = pd.read_excel(xl, "Top_10_Valor_B365", skiprows=2)
        if "Top_5_Corners_Tarjetas" in xl.sheet_names: df_cy = pd.read_excel(xl, "Top_5_Corners_Tarjetas", skiprows=2)

    return parametros, historico, pd.DataFrame(proximos), df_sol, df_val, df_cy, actualizado


@st.cache_data(ttl=120)
def cargar_historial_roi(mtime_hist):
    if not os.path.exists(ARCHIVO_HISTORIAL):
        return pd.DataFrame()
    df = pd.read_csv(ARCHIVO_HISTORIAL)
    if df.empty:
        return df
    df["Resultado"] = df["Resultado"].astype(str).str.strip().str.upper()
    df["Cuota"] = pd.to_numeric(df["Cuota"], errors="coerce").fillna(1.0)
    df["Stake"] = pd.to_numeric(df["Stake"], errors="coerce").fillna(1.0)
    df["Prob_Modelo"] = pd.to_numeric(df["Prob_Modelo"], errors="coerce")

    def calc_gan(row):
        r = row["Resultado"]
        if r == "G": return row["Stake"] * (row["Cuota"] - 1.0)
        if r == "P": return -row["Stake"]
        if r == "N": return 0.0
        return np.nan

    df["Ganancia_u"] = df.apply(calc_gan, axis=1)
    return df


@st.cache_data(ttl=86400)
def cargar_liga_espn(espn_code):
    if not espn_code:
        return None, {}
    try:
        r = requests.get(
            f"https://site.api.espn.com/apis/site/v2/sports/soccer/{espn_code}/teams",
            params={"limit": 100}, timeout=6
        )
        if r.status_code != 200:
            return None, {}
        data = r.json()
        lg = data.get("sports", [{}])[0].get("leagues", [{}])[0]
        logos_lg = lg.get("logos") or []
        logo_liga = logos_lg[0].get("href") if logos_lg else None

        mapa = {}
        for item in lg.get("teams") or []:
            t = item.get("team", {})
            logos_t = t.get("logos") or []
            if not logos_t:
                continue
            url_t = logos_t[0].get("href")
            for campo in ["displayName", "shortDisplayName", "name", "location"]:
                val = normalizar(t.get(campo, ""))
                if val and len(val) >= 3:
                    mapa[val] = url_t
        return logo_liga, mapa
    except Exception:
        return None, {}


@st.cache_data(ttl=86400)
def cargar_ligas_pais_tsdb(country):
    try:
        r = requests.get(
            "https://www.thesportsdb.com/api/v1/json/123/search_all_leagues.php",
            params={"c": country, "s": "Soccer"}, timeout=6
        )
        return r.json().get("countrys") or r.json().get("countries") or []
    except Exception:
        return []


@st.cache_data(ttl=86400)
def cargar_escudos_tsdb_por_id(id_league):
    if not id_league:
        return {}
    try:
        r = requests.get(
            "https://www.thesportsdb.com/api/v1/json/123/lookup_all_teams.php",
            params={"id": id_league}, timeout=6
        )
        mapa = {}
        for t in (r.json().get("teams") or []):
            badge = t.get("strBadge")
            if not badge:
                continue
            for campo in ["strTeam", "strTeamShort", "strAlternate"]:
                raw = str(t.get(campo) or "")
                for parte in raw.split(","):
                    nv = normalizar(parte)
                    if nv and len(nv) >= 3:
                        mapa[nv] = badge
        return mapa
    except Exception:
        return {}


@st.cache_data(ttl=86400)
def obtener_logo_liga(liga):
    info = MAPA_LIGAS_FUENTES.get(liga)
    if not info:
        return None
    espn_code, country, keywords = info
    logo_espn, _ = cargar_liga_espn(espn_code)
    if logo_espn:
        return logo_espn

    ligas_c = cargar_ligas_pais_tsdb(country)
    for kw in keywords:
        for item in ligas_c:
            nom = normalizar(item.get("strLeague", ""))
            alt = normalizar(item.get("strLeagueAlternate", ""))
            if (kw in nom or kw in alt) and item.get("strBadge"):
                return item["strBadge"]
    return None


def buscar_en_mapa(mapa, equipo):
    if not mapa:
        return None
    alias = ALIAS_ESCUDOS.get(equipo, equipo)
    for cand in [normalizar(equipo), normalizar(alias)]:
        if cand in mapa:
            return mapa[cand]
    claves = list(mapa.keys())
    for cand in [normalizar(alias), normalizar(equipo)]:
        similares = difflib.get_close_matches(cand, claves, n=1, cutoff=0.76)
        if similares:
            return mapa[similares[0]]
    return None


@st.cache_data(ttl=86400)
def obtener_escudo_url(liga, equipo):
    info = MAPA_LIGAS_FUENTES.get(liga)
    if info:
        espn_code, country, keywords = info
        _, mapa_espn = cargar_liga_espn(espn_code)
        url = buscar_en_mapa(mapa_espn, equipo)
        if url:
            return url

        ligas_c = cargar_ligas_pais_tsdb(country)
        for kw in keywords:
            for item in ligas_c:
                if kw in normalizar(item.get("strLeague", "")):
                    mapa_tsdb = cargar_escudos_tsdb_por_id(item.get("idLeague"))
                    url2 = buscar_en_mapa(mapa_tsdb, equipo)
                    if url2:
                        return url2

    busq = "Everton de Vina del Mar" if ("Chile" in liga and equipo == "Everton") else ALIAS_ESCUDOS.get(equipo, equipo)
    for intento in [busq, busq.replace("-", " ")]:
        try:
            r = requests.get("https://www.thesportsdb.com/api/v1/json/123/searchteams.php", params={"t": intento}, timeout=5)
            teams = [t for t in (r.json().get("teams") or []) if t.get("strSport") == "Soccer"]
            if "Chile" in liga:
                ch = [t for t in teams if t.get("strCountry") == "Chile"]
                if ch: teams = ch
            if teams and teams[0].get("strBadge"):
                return teams[0]["strBadge"]
        except Exception:
            pass
    return None


def escudo_html(url, nombre, color="#2563eb", size=72):
    if url:
        return f'<img src="{url}" style="width:{size}px;height:{size}px;object-fit:contain;" alt="{nombre}">'
    sig = re.sub(r"[^A-Z]", "", nombre.upper())[:3] or nombre[:3].upper()
    fs = max(10, size // 4)
    return (
        f'<div style="width:{size}px;height:{size}px;border-radius:50%;background:{color};'
        f'border:2px solid #fff;display:inline-flex;align-items:center;justify-content:center;'
        f'font-weight:900;font-size:{fs}px;color:#fff;flex-shrink:0;">{sig}</div>'
    )


def render_tarjeta_partido(rank_num, liga, fecha, hora, local, visita, extra_pills_html):
    badge_liga = obtener_logo_liga(liga)
    el_url = obtener_escudo_url(liga, local)
    ev_url = obtener_escudo_url(liga, visita)
    logo_lg_html = f'<img src="{badge_liga}" alt="{liga}">' if badge_liga else '<span>⚽</span>'
    rank_badge = f'<span class="fx-rank">#{rank_num}</span>' if rank_num is not None else ""
    hora_s = f" · {hora}" if hora else ""

    return (
        f'<div class="fx-card">'
        f'<div class="fx-top"><span class="fx-league">{rank_badge}{logo_lg_html}<span>{liga}</span></span>'
        f'<span>{fecha}{hora_s}</span></div>'
        f'<div class="fx-main">'
        f'<div class="fx-matchup">'
        f'<span class="fx-team">{escudo_html(el_url, local, "#2563eb", 28)}<span>{local}</span></span>'
        f'<span class="fx-vs">VS</span>'
        f'<span class="fx-team"><span>{visita}</span>{escudo_html(ev_url, visita, "#e50914", 28)}</span>'
        f'</div>'
        f'<div class="fx-metrics">{extra_pills_html}</div>'
        f'</div></div>'
    )


def calcular_matriz(params_liga, local, visita, max_goles=7):
    pl, pv = params_liga[local], params_liga[visita]
    lam = float(np.exp(pl["base"] + pl["alpha"] - pv["beta"] + pl["gamma"]))
    mu = float(np.exp(pl["base"] + pv["alpha"] - pl["beta"]))
    rho = pl["rho"]

    m = np.outer([poisson.pmf(i, lam) for i in range(max_goles + 1)],
                 [poisson.pmf(j, mu) for j in range(max_goles + 1)])
    m[0, 0] *= max(0.0, 1.0 - lam * mu * rho)
    m[0, 1] *= max(0.0, 1.0 + lam * rho)
    m[1, 0] *= max(0.0, 1.0 + mu * rho)
    m[1, 1] *= max(0.0, 1.0 - rho)
    m /= np.sum(m)

    p1, px, p2 = float(np.sum(np.tril(m, -1))), float(np.sum(np.diag(m))), float(np.sum(np.triu(m, 1)))
    o15 = float(sum(m[i, j] for i in range(8) for j in range(8) if i + j > 1.5))
    o25 = float(sum(m[i, j] for i in range(8) for j in range(8) if i + j > 2.5))
    o35 = float(sum(m[i, j] for i in range(8) for j in range(8) if i + j > 3.5))
    btts = float(np.sum(m[1:, 1:]))

    mercados = [
        (f"Victoria {local} (1)", p1, "#2563eb"), ("Empate (X)", px, "#64748b"),
        (f"Victoria {visita} (2)", p2, "#e50914"), (f"{local} o Empate (1X)", p1 + px, "#10b981"),
        (f"Empate o {visita} (X2)", px + p2, "#10b981"), ("Más de 1.5 Goles", o15, "#38bdf8"),
        ("Más de 2.5 Goles", o25, "#38bdf8"), ("Menos de 2.5 Goles", 1.0 - o25, "#94a3b8"),
        ("Más de 3.5 Goles", o35, "#38bdf8"), ("Ambos Marcan (BTTS)", btts, "#f59e0b"),
    ]
    utiles = [x for x in mercados if 0.62 <= x[1] <= 0.88]
    pick_top = sorted(utiles, key=lambda x: x[1], reverse=True)[0] if utiles else sorted(mercados, key=lambda x: x[1], reverse=True)[0]

    marcs = []
    for i in range(8):
        for j in range(8):
            desc = "Empate" if i == j else (f"Gana {local}" if i > j else f"Gana {visita}")
            marcs.append((f"{i}-{j}", float(m[i, j]), desc))
    marcs.sort(key=lambda x: x[1], reverse=True)

    corners, tarjetas = None, None
    if pl["c_base"] is not None and pv["c_base"] is not None:
        cl = float(np.exp(pl["c_base"] + pl["c_alpha"] - pv["c_beta"] + pl["c_gamma"]))
        cv = float(np.exp(pl["c_base"] + pv["c_alpha"] - pl["c_beta"]))
        ct = cl + cv
        corners = {"l": cl, "v": cv, "tot": ct, "o85": float(1 - poisson.cdf(8, ct)), "o95": float(1 - poisson.cdf(9, ct)), "o105": float(1 - poisson.cdf(10, ct))}
    if pl["y_base"] is not None and pv["y_base"] is not None:
        yl = float(np.exp(pl["y_base"] + pl["y_alpha"] - pv["y_beta"] + pl["y_gamma"]))
        yv = float(np.exp(pl["y_base"] + pv["y_alpha"] - pl["y_beta"]))
        yt = yl + yv
        tarjetas = {"l": yl, "v": yv, "tot": yt, "o35": float(1 - poisson.cdf(3, yt)), "o45": float(1 - poisson.cdf(4, yt)), "o55": float(1 - poisson.cdf(5, yt))}

    return lam, mu, p1, px, p2, pl, pv, m, mercados, pick_top, marcs[:5], corners, tarjetas


def forma_equipo(partidos_liga, equipo):
    ult5 = list(reversed([p for p in partidos_liga if p["local"] == equipo or p["visita"] == equipo][:5]))
    badges, pts, gf_t, ga_t, marco, btts = [], 0, 0, 0, 0, 0
    for p in ult5:
        es_l = p["local"] == equipo
        gf, ga = (p["gl"], p["gv"]) if es_l else (p["gv"], p["gl"])
        res = "w" if gf > ga else ("d" if gf == ga else "l")
        pts += 3 if res == "w" else (1 if res == "d" else 0)
        gf_t += gf; ga_t += ga
        if gf > 0: marco += 1
        if gf > 0 and ga > 0: btts += 1
        badges.append((res, f"{gf}-{ga}"))
    n = max(1, len(ult5))
    return badges, pts, len(ult5), gf_t / n, ga_t / n, marco, btts


# ==========================================
# CARGA Y CABECERA BROADCAST
# ==========================================
if not os.path.exists(ARCHIVO_MODELO):
    st.error(f"No se encontró {ARCHIVO_MODELO}.")
    st.stop()

mt_m = os.path.getmtime(ARCHIVO_MODELO)
mt_t = os.path.getmtime(ARCHIVO_TOP10) if os.path.exists(ARCHIVO_TOP10) else 0
mt_h = os.path.getmtime(ARCHIVO_HISTORIAL) if os.path.exists(ARCHIVO_HISTORIAL) else 0

parametros, historico, df_prox, df_sol, df_val, df_cy, actualizado = cargar_datos(mt_m, mt_t)
df_roi_global = cargar_historial_roi(mt_h)

roi_pill_html = ""
if not df_roi_global.empty:
    res_g = df_roi_global[df_roi_global["Resultado"].isin(["G", "P", "N"])]
    g_cnt = int((res_g["Resultado"] == "G").sum())
    p_cnt = int((res_g["Resultado"] == "P").sum())
    stk_g = float(res_g["Stake"].sum())
    ben_g = float(res_g["Ganancia_u"].sum()) if not res_g.empty else 0.0
    roi_g = (ben_g / stk_g * 100) if stk_g > 0 else 0.0
    roi_pill_html = f'<span class="roi-pill">🔥 {g_cnt}-{p_cnt} · ROI {roi_g:+.1f}%</span>'

l_src = logo_b64()
logo_tag = f'<img src="{l_src}" class="brand-logo" alt="TioCletus">' if l_src else ""

st.markdown(
    f'<div class="topbar">'
    f'<div class="brand-box">{logo_tag}'
    f'<div><div class="brand-name">LOS PICKS DEL TIOCLETUS</div>'
    f'<div class="brand-sub">Modelo Estadístico Dixon-Coles · {len(parametros)} Ligas · Actualizado {actualizado}</div></div></div>'
    f'<div class="topbar-right">{roi_pill_html}'
    f'<a href="{TELEGRAM_URL}" target="_blank" class="tg-btn">{SVG_TELEGRAM}<span>Únete a Telegram</span></a>'
    f'</div></div>',
    unsafe_allow_html=True,
)

tab1, tab2, tab3, tab4 = st.tabs([
    "⚽ Matchcast / Simulador",
    "🔥 Top 10 del Día",
    "📅 Próxima Fecha",
    "📈 Track Record / ROI",
])

with tab1:
    ligas = list(parametros.keys())
    col_s1, col_s2, col_s3 = st.columns(3)
    with col_s1:
        liga_sel = st.selectbox("Liga", ligas, index=ligas.index("La Liga") if "La Liga" in ligas else 0)
    equipos_liga = sorted(parametros[liga_sel].keys())
    with col_s2:
        loc_sel = st.selectbox("Equipo Local", equipos_liga, index=equipos_liga.index("Real Madrid") if "Real Madrid" in equipos_liga else 0)
    with col_s3:
        vis_sel = st.selectbox("Equipo Visita", equipos_liga, index=equipos_liga.index("Barcelona") if "Barcelona" in equipos_liga else min(1, len(equipos_liga) - 1))

    if loc_sel == vis_sel:
        st.warning("Elige dos equipos distintos.")
    else:
        lam, mu, p1, px, p2, pl, pv, m, mercados, pick_top, top5_marcs, corners, tarjetas = calcular_matriz(parametros[liga_sel], loc_sel, vis_sel)
        url_l, url_v = obtener_escudo_url(liga_sel, loc_sel), obtener_escudo_url(liga_sel, vis_sel)

        st.markdown(
            f'<div class="hero-board"><div class="hero-row">'
            f'<div class="hero-team">{escudo_html(url_l, loc_sel, "#2563eb", 72)}<div class="hero-tname">{loc_sel}</div>'
            f'<div class="hero-meta">ATQ {pl["alpha"]:.2f} · DEF {pl["beta"]:.2f} · RTG {pl["alpha"]+pl["beta"]:.2f}</div></div>'
            f'<div class="hero-center"><div class="xg-lbl">Goles Esperados (xG)</div>'
            f'<div class="xg-score">{lam:.2f} <span style="color:#475569;font-size:30px;">-</span> {mu:.2f}</div>'
            f'<div class="xg-sub">Ventaja Local +{(np.exp(pl["gamma"])-1)*100:.1f}% · Rho {pl["rho"]:.3f}</div></div>'
            f'<div class="hero-team">{escudo_html(url_v, vis_sel, "#e50914", 72)}<div class="hero-tname">{vis_sel}</div>'
            f'<div class="hero-meta">ATQ {pv["alpha"]:.2f} · DEF {pv["beta"]:.2f} · RTG {pv["alpha"]+pv["beta"]:.2f}</div></div>'
            f'</div><div class="prob-bar-wrap"><div class="prob-bar-labels">'
            f'<span style="color:#60a5fa;">{loc_sel} {p1*100:.1f}%</span>'
            f'<span style="color:#94a3b8;">Empate {px*100:.1f}%</span>'
            f'<span style="color:#f87171;">{vis_sel} {p2*100:.1f}%</span></div>'
            f'<div class="prob-bar"><div style="width:{p1*100:.1f}%;background:#2563eb;"></div>'
            f'<div style="width:{px*100:.1f}%;background:#64748b;"></div>'
            f'<div style="width:{p2*100:.1f}%;background:#e50914;"></div></div></div></div>',
            unsafe_allow_html=True,
        )

        pk_nom, pk_prob, _ = pick_top
        st.markdown(
            f'<div class="pick-banner"><div><div class="pb-kicker">PICK MÁS SÓLIDO · MODELO DIXON-COLES</div>'
            f'<div class="pb-title">🔥 {pk_nom}</div><div class="pb-sub">Cuota justa estimada: {1/pk_prob:.2f} · {liga_sel}</div></div>'
            f'<div class="pb-pct">{pk_prob*100:.1f}%</div></div>',
            unsafe_allow_html=True,
        )

        col_izq, col_der = st.columns([1.05, 1.15])
        with col_izq:
            st.markdown('<div class="espn-sec">Mercados y Cuotas Justas</div>', unsafe_allow_html=True)
            rows_html = "".join(
                f'<div class="mkt-row"><div class="mkt-name">{nom}</div>'
                f'<div class="mkt-bar-bg"><div class="mkt-bar-fill" style="width:{pr*100:.1f}%;background:{col_b};"></div></div>'
                f'<div class="mkt-pct">{pr*100:.1f}%</div><div class="mkt-odd">@{1/pr:.2f}</div></div>'
                for nom, pr, col_b in mercados
            )
            st.markdown(f'<div class="espn-card">{rows_html}</div>', unsafe_allow_html=True)

            st.markdown('<div class="espn-sec">Calculadora Rápida de Valor</div>', unsafe_allow_html=True)
            c_m1, c_m2 = st.columns([1.4, 1])
            with c_m1: m_elegido = st.selectbox("Mercado", [x[0] for x in mercados], label_visibility="collapsed")
            with c_m2: cuota_casa = st.number_input("Tu cuota", min_value=1.01, max_value=30.0, value=2.00, step=0.05, label_visibility="collapsed")
            prob_sel = {x[0]: x[1] for x in mercados}[m_elegido]
            edge = prob_sel * cuota_casa - 1.0
            if edge > 0.05: st.success(f"VALOR FUERTE: +{edge*100:.1f}% (Cuota justa: {1/prob_sel:.2f})")
            elif edge >= 0: st.info(f"Valor leve: +{edge*100:.1f}% (Cuota justa: {1/prob_sel:.2f})")
            else: st.error(f"Sin valor: {edge*100:.1f}% (Cuota justa: {1/prob_sel:.2f})")

        with col_der:
            st.markdown('<div class="espn-sec">Top 5 Marcadores Exactos</div>', unsafe_allow_html=True)
            tiles = "".join(
                f'<div class="{"sc-tile top1" if idx==0 else "sc-tile"}"><div class="sc-val">{sc}</div><div class="sc-pct">{pr*100:.1f}%</div><div class="sc-odd">@{1/pr:.2f}</div></div>'
                for idx, (sc, pr, _) in enumerate(top5_marcs)
            )
            st.markdown(f'<div class="sc-grid">{tiles}</div>', unsafe_allow_html=True)

            st.markdown('<div class="espn-sec">Córners y Tarjetas Amarillas</div>', unsafe_allow_html=True)
            if corners or tarjetas:
                cy_html = ""
                if corners:
                    cy_html += f'<div style="font-size:13px;font-weight:900;color:#fff;margin-bottom:8px;">🚩 Córners Esperados: <span style="color:#38bdf8;">{corners["tot"]:.1f}</span> <span style="color:#94a3b8;font-size:11.5px;font-weight:600;">({loc_sel} {corners["l"]:.1f} · {vis_sel} {corners["v"]:.1f})</span></div>'
                    for lbl_c, pr_c in [("Más de 8.5 córners", corners["o85"]), ("Más de 9.5 córners", corners["o95"]), ("Más de 10.5 córners", corners["o105"])]:
                        cy_html += f'<div class="stat-line"><div class="sl-top"><span style="color:#e2e8f0;">{lbl_c}</span><span style="color:#38bdf8;">{pr_c*100:.1f}% <span style="color:#64748b;">(@{1/pr_c:.2f})</span></span></div><div class="mkt-bar-bg"><div class="mkt-bar-fill" style="width:{pr_c*100:.1f}%;background:#38bdf8;"></div></div></div>'
                if corners and tarjetas:
                    cy_html += '<div style="height:1px;background:#252b3b;margin:13px 0;"></div>'
                if tarjetas:
                    cy_html += f'<div style="font-size:13px;font-weight:900;color:#fff;margin-bottom:8px;">🟨 Amarillas Esperadas: <span style="color:#fbbf24;">{tarjetas["tot"]:.1f}</span> <span style="color:#94a3b8;font-size:11.5px;font-weight:600;">({loc_sel} {tarjetas["l"]:.1f} · {vis_sel} {tarjetas["v"]:.1f})</span></div>'
                    for lbl_y, pr_y in [("Más de 3.5 amarillas", tarjetas["o35"]), ("Más de 4.5 amarillas", tarjetas["o45"]), ("Más de 5.5 amarillas", tarjetas["o55"])]:
                        cy_html += f'<div class="stat-line"><div class="sl-top"><span style="color:#e2e8f0;">{lbl_y}</span><span style="color:#fbbf24;">{pr_y*100:.1f}% <span style="color:#64748b;">(@{1/pr_y:.2f})</span></span></div><div class="mkt-bar-bg"><div class="mkt-bar-fill" style="width:{pr_y*100:.1f}%;background:#fbbf24;"></div></div></div>'
                st.markdown(f'<div class="espn-card">{cy_html}</div>', unsafe_allow_html=True)
            else:
                st.info("Córners y tarjetas disponibles solo para las ligas europeas de Football-Data.")

        st.markdown('<div class="espn-sec">Forma Reciente (Últimos 5 en Liga)</div>', unsafe_allow_html=True)
        cf1, cf2 = st.columns(2)
        for col_w, eq_n in [(cf1, loc_sel), (cf2, vis_sel)]:
            with col_w:
                bgs, pts, n_p, mgf, mga, marc, bts = forma_equipo(historico.get(liga_sel, []), eq_n)
                pills = "".join(f'<span class="badge-{r}">{txt}</span>' for r, txt in bgs)
                st.markdown(
                    f'<div class="espn-card"><div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">'
                    f'<b style="font-size:15px;">{eq_n}</b>'
                    f'<span style="background:#252b3b;color:#38bdf8;padding:3px 10px;border-radius:999px;font-size:12px;font-weight:800;">{pts} PTS</span></div>'
                    f'{pills}<div style="color:#94a3b8;font-size:12px;margin-top:10px;">Marcó en {marc}/{n_p} · Media {mgf:.1f} a favor ({mga:.1f} en contra) · Ambos marcan {bts}/{n_p}</div>'
                    f'</div>', unsafe_allow_html=True,
                )

        with st.expander("🔍 Ver matriz exacta de probabilidades (0–7 goles)"):
            max_p = float(np.max(m))
            html_tbl = "<table class='heatmap'><tr><th>L \\ V</th>" + "".join(f"<th>{j}</th>" for j in range(8)) + "</tr>"
            for i in range(8):
                html_tbl += f"<tr><th>{i}</th>"
                for j in range(8):
                    val = m[i, j]
                    ratio = val / max_p if max_p > 0 else 0
                    bg = f"rgba(16, 185, 129, {round(0.14 + 0.72 * ratio, 2)})" if ratio > 0.14 else "#141821"
                    html_tbl += f"<td style='background:{bg};'>{val*100:.1f}%</td>"
                html_tbl += "</tr>"
            st.markdown(html_tbl + "</table>", unsafe_allow_html=True)

        with st.expander("⏱️ Calculadora En Vivo (simular partido en juego)"):
            ev_c1, ev_c2, ev_c3, ev_c4 = st.columns([1, 1, 1, 1.3])
            with ev_c1: minuto = st.number_input("Minuto actual", min_value=1, max_value=89, value=60, step=1)
            with ev_c2: gl_act = st.number_input(f"Goles {loc_sel}", min_value=0, max_value=10, value=0, step=1)
            with ev_c3: gv_act = st.number_input(f"Goles {vis_sel}", min_value=0, max_value=10, value=0, step=1)
            with ev_c4: roja = st.selectbox("Tarjeta roja", ["Ninguna", f"Roja {loc_sel}", f"Roja {vis_sel}"])

            factor_t = max(0.03, (92.0 - minuto) / 92.0)
            lam_r, mu_r = lam * factor_t, mu * factor_t
            if roja == f"Roja {loc_sel}": lam_r *= 0.72; mu_r *= 1.28
            elif roja == f"Roja {vis_sel}": mu_r *= 0.72; lam_r *= 1.28

            mr = np.outer([poisson.pmf(i, lam_r) for i in range(7)], [poisson.pmf(j, mu_r) for j in range(7)])
            mr[0, 0] *= max(0.0, 1.0 - lam_r * mu_r * pl["rho"])
            mr[0, 1] *= max(0.0, 1.0 + lam_r * pl["rho"])
            mr[1, 0] *= max(0.0, 1.0 + mu_r * pl["rho"])
            mr[1, 1] *= max(0.0, 1.0 - pl["rho"])
            mr /= np.sum(mr)

            p1_v = float(sum(mr[i, j] for i in range(7) for j in range(7) if gl_act + i > gv_act + j))
            px_v = float(sum(mr[i, j] for i in range(7) for j in range(7) if gl_act + i == gv_act + j))
            p2_v = float(sum(mr[i, j] for i in range(7) for j in range(7) if gl_act + i < gv_act + j))
            mercs_v = [
                (f"Gana {loc_sel} (1)", p1_v), ("Empate (X)", px_v), (f"Gana {vis_sel} (2)", p2_v),
                (f"Más de {gl_act + gv_act + 0.5:.1f} goles (1+ gol más)", 1.0 - float(mr[0, 0])),
                ("Ambos Marcan (BTTS)", float(sum(mr[i, j] for i in range(7) for j in range(7) if gl_act + i >= 1 and gv_act + j >= 1))),
            ]
            st.dataframe(pd.DataFrame([{
                "Mercado en Vivo": nm, "Prob. Restante": f"{pr*100:.1f}%", "Cuota Justa En Vivo": round(1.0 / pr, 2) if pr > 0.005 else "-"
            } for nm, pr in mercs_v]), hide_index=True, use_container_width=True)

            cv1, cv2 = st.columns([1.4, 1])
            with cv1: mv_sel = st.selectbox("Comparar cuota en vivo", [x[0] for x in mercs_v])
            with cv2: cuota_v = st.number_input("Cuota en vivo", min_value=1.01, max_value=50.0, value=2.20, step=0.05)
            pr_v = dict(mercs_v)[mv_sel]
            edge_v = pr_v * cuota_v - 1.0
            if edge_v > 0.05: st.success(f"VALOR EN VIVO: +{edge_v*100:.1f}% (Cuota justa: {1/pr_v:.2f})")
            elif edge_v >= 0: st.info(f"Valor leve: +{edge_v*100:.1f}% (Cuota justa: {1/pr_v:.2f})")
            else: st.error(f"Sin valor ahora: {edge_v*100:.1f}% (Cuota justa: {1/pr_v:.2f})")

# ==========================================
# TAB 2: TOP 10 DEL DÍA CON ESCUDOS (ESPN)
# ==========================================
with tab2:
    st.markdown('<div class="espn-sec">🔥 Top 10 Más Sólidos (Alta Probabilidad)</div>', unsafe_allow_html=True)
    if not df_sol.empty:
        sol_html = ""
        for idx, row in df_sol.iterrows():
            lg = limpio_str(row.get("Liga"))
            loc = limpio_str(row.get("Local"))
            vis = limpio_str(row.get("Visita"))
            if not (lg and loc and vis):
                continue
            rank_n = int(row["#"]) if pd.notna(row.get("#")) else (idx + 1)
            nota_s = limpio_str(row.get("Nota"))
            alerta = f'<span class="fx-pill" style="color:#fbbf24;">⚠️ {nota_s}</span>' if nota_s else ""
            pills = (
                f'<span class="fx-pick-ok">✅ {limpio_str(row.get("Pick Recomendado"))} · {fmt_pct(row.get("Probabilidad"))}</span>'
                f'<span class="fx-pill">C. Justa: <b style="color:#38bdf8;">@{fmt_num(row.get("Cuota Justa"))}</b></span>'
                f'<span class="fx-pill">xG: <b>{limpio_str(row.get("xG (L-V)"))}</b></span>'
                f'<span class="fx-pill">Top: <b>{limpio_str(row.get("Marcador Top"))}</b></span>'
                f'{alerta}'
            )
            sol_html += render_tarjeta_partido(rank_n, lg, limpio_str(row.get("Fecha"))[:10], limpio_str(row.get("Hora")), loc, vis, pills)
        st.markdown(sol_html, unsafe_allow_html=True)
    else:
        st.info("Aún no hay Top 10 generado para los próximos días.")

    st.markdown('<div class="espn-sec">🚩🟨 Top 5 Córners y Tarjetas Amarillas</div>', unsafe_allow_html=True)
    if not df_cy.empty:
        cy_cards = ""
        for idx, row in df_cy.iterrows():
            lg = limpio_str(row.get("Liga"))
            loc = limpio_str(row.get("Local"))
            vis = limpio_str(row.get("Visita"))
            if not (lg and loc and vis):
                continue
            rank_n = int(row["#"]) if pd.notna(row.get("#")) else (idx + 1)
            pills = (
                f'<span class="fx-pick-ok">📌 {limpio_str(row.get("Mercado"))} · {fmt_pct(row.get("Probabilidad"))}</span>'
                f'<span class="fx-pill">Esperado: <b style="color:#fbbf24;">{limpio_str(row.get("Esperado"))}</b></span>'
                f'<span class="fx-pill">C. Justa: <b style="color:#38bdf8;">@{fmt_num(row.get("Cuota Justa"))}</b></span>'
            )
            cy_cards += render_tarjeta_partido(rank_n, lg, limpio_str(row.get("Fecha"))[:10], "", loc, vis, pills)
        st.markdown(cy_cards, unsafe_allow_html=True)
    else:
        st.info("Se generará en la próxima actualización automática.")

    st.markdown('<div class="espn-sec">💎 Top Value Bets vs Bet365</div>', unsafe_allow_html=True)
    if not df_val.empty:
        val_cards = ""
        for idx, row in df_val.iterrows():
            lg = limpio_str(row.get("Liga"))
            loc = limpio_str(row.get("Local"))
            vis = limpio_str(row.get("Visita"))
            if not (lg and loc and vis):
                continue
            rank_n = int(row["#"]) if pd.notna(row.get("#")) else (idx + 1)
            pills = (
                f'<span class="fx-pick-ok">💰 {limpio_str(row.get("Pick de Valor"))} · +{fmt_pct(row.get("Valor (Edge)"))}</span>'
                f'<span class="fx-pill">B365: <b style="color:#fbbf24;">@{fmt_num(row.get("Cuota B365"))}</b></span>'
                f'<span class="fx-pill">Justa: <b style="color:#38bdf8;">@{fmt_num(row.get("Cuota Justa"))}</b></span>'
                f'<span class="fx-pill">Prob: <b>{fmt_pct(row.get("Prob. Modelo"))}</b></span>'
            )
            val_cards += render_tarjeta_partido(rank_n, lg, limpio_str(row.get("Fecha"))[:10], limpio_str(row.get("Hora")), loc, vis, pills)
        st.markdown(val_cards, unsafe_allow_html=True)
    else:
        st.info("No hay Value Bets con cuotas Bet365 publicados para esta ventana.")

# ==========================================
# TAB 3: PRÓXIMA FECHA CON ESCUDOS (ESPN)
# ==========================================
with tab3:
    hoy_cl = hoy_chile_str()
    df_prox_hoy = df_prox[df_prox["Fecha"] >= hoy_cl].copy() if not df_prox.empty else pd.DataFrame()

    if not df_prox_hoy.empty:
        fp1, fp2 = st.columns(2)
        with fp1:
            ligas_p = ["Todas"] + sorted(df_prox_hoy["Liga"].unique().tolist())
            f_liga = st.selectbox("Filtrar por Liga", ligas_p)
        with fp2:
            fechas_p = ["Todas"] + sorted(df_prox_hoy["Fecha"].unique().tolist())
            f_fecha = st.selectbox("Filtrar por Fecha", fechas_p)

        vista = df_prox_hoy.copy()
        if f_liga != "Todas": vista = vista[vista["Liga"] == f_liga]
        if f_fecha != "Todas": vista = vista[vista["Fecha"] == f_fecha]

        if vista.empty:
            st.info("No hay partidos con ese filtro.")
        else:
            max_mostrar = 30
            if len(vista) > max_mostrar:
                st.caption(f"Mostrando los primeros {max_mostrar} de {len(vista)} partidos. Usa los filtros arriba para ver una liga o fecha puntual.")
                vista = vista.head(max_mostrar)

            cards_html = ""
            for _, row in vista.iterrows():
                pills = (
                    f'<span class="fx-pill">xG <b style="color:#38bdf8;">{row["xG L"]:.2f}-{row["xG V"]:.2f}</b></span>'
                    f'<span class="fx-pill">1X2: <b>{row["Prob 1"]}</b> / {row["Prob X"]} / <b>{row["Prob 2"]}</b></span>'
                    f'<span class="fx-pill">+2.5: <b style="color:#34d399;">{row["Over 2.5"]}</b></span>'
                    f'<span class="fx-pill">BTTS: <b style="color:#fbbf24;">{row["BTTS"]}</b></span>'
                    f'<span class="fx-pill">Top: <b>{row["Marcador Top"]}</b></span>'
                )
                cards_html += render_tarjeta_partido(None, row["Liga"], row["Fecha"], row["Hora"], row["Local"], row["Visita"], pills)
            st.markdown(cards_html, unsafe_allow_html=True)
    else:
        st.info(f"No hay partidos programados desde hoy ({hoy_cl}). Apenas se publique la próxima fecha aparecerán aquí solos.")

# ==========================================
# TAB 4: TRACK RECORD / ROI
# ==========================================
with tab4:
    st.markdown('<div class="espn-sec">Track Record Público & ROI</div>', unsafe_allow_html=True)
    if df_roi_global.empty:
        st.info("Aún no hay picks registrados en `historial_picks.csv`.")
    else:
        resueltos = df_roi_global[df_roi_global["Resultado"].isin(["G", "P", "N"])].copy()
        pendientes = df_roi_global[df_roi_global["Resultado"] == "PEND"]

        ganadas = int((resueltos["Resultado"] == "G").sum())
        perdidas = int((resueltos["Resultado"] == "P").sum())
        nulas = int((resueltos["Resultado"] == "N").sum())
        total_dec = ganadas + perdidas
        win_rate = (ganadas / total_dec * 100) if total_dec > 0 else 0.0
        total_stake = float(resueltos["Stake"].sum())
        beneficio = float(resueltos["Ganancia_u"].sum()) if not resueltos.empty else 0.0
        roi_pct = (beneficio / total_stake * 100) if total_stake > 0 else 0.0

        racha_txt, racha_col = "—", "#94a3b8"
        dec_list = [r for r in resueltos["Resultado"].tolist() if r in ("G", "P")]
        if dec_list:
            ultimo = dec_list[-1]
            cnt = 0
            for val in reversed(dec_list):
                if val == ultimo: cnt += 1
                else: break
            racha_txt = f"{cnt} {'Verde(s) 🔥' if ultimo == 'G' else 'Rojo(s)'}"
            racha_col = "#34d399" if ultimo == "G" else "#f87171"

        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(f'<div class="kpi-card"><div class="kpi-lbl">Récord (G / P)</div><div class="kpi-val" style="color:#38bdf8;">{ganadas} - {perdidas}</div><div style="color:#94a3b8;font-size:12px;">{win_rate:.1f}% acierto · {len(pendientes)} pend.</div></div>', unsafe_allow_html=True)
        with k2:
            c_ben = "#34d399" if beneficio >= 0 else "#f87171"
            st.markdown(f'<div class="kpi-card"><div class="kpi-lbl">Beneficio Neto</div><div class="kpi-val" style="color:{c_ben};">{beneficio:+.2f} u</div><div style="color:#94a3b8;font-size:12px;">Apostado: {total_stake:.1f} u</div></div>', unsafe_allow_html=True)
        with k3:
            c_roi = "#34d399" if roi_pct >= 0 else "#f87171"
            st.markdown(f'<div class="kpi-card"><div class="kpi-lbl">ROI / Yield</div><div class="kpi-val" style="color:{c_roi};">{roi_pct:+.1f}%</div><div style="color:#94a3b8;font-size:12px;">Nulas: {nulas}</div></div>', unsafe_allow_html=True)
        with k4:
            st.markdown(f'<div class="kpi-card"><div class="kpi-lbl">Racha Actual</div><div class="kpi-val" style="color:{racha_col};font-size:23px;padding-top:6px;">{racha_txt}</div><div style="color:#94a3b8;font-size:12px;">Transparencia total</div></div>', unsafe_allow_html=True)

        if not resueltos.empty:
            st.markdown('<div class="espn-sec">Curva de Ganancia Acumulada (Unidades)</div>', unsafe_allow_html=True)
            df_curva = resueltos.reset_index(drop=True).copy()
            df_curva["#"] = df_curva.index + 1
            df_curva["Unidades Acumuladas"] = df_curva["Ganancia_u"].cumsum()
            st.line_chart(df_curva.set_index("#")[["Unidades Acumuladas"]], color="#a855f7", use_container_width=True)

            st.markdown('<div class="espn-sec">Rendimiento por Liga</div>', unsafe_allow_html=True)
            res_liga = resueltos.groupby("Liga").agg(
                Picks=("Resultado", "count"),
                Ganados=("Resultado", lambda s: int((s == "G").sum())),
                Apostado=("Stake", "sum"),
                Ganancia_u=("Ganancia_u", "sum"),
            ).reset_index()
            res_liga["Acierto %"] = (res_liga["Ganados"] / res_liga["Picks"] * 100).round(1)
            res_liga["ROI %"] = (res_liga["Ganancia_u"] / res_liga["Apostado"] * 100).round(1)
            res_liga["Ganancia_u"] = res_liga["Ganancia_u"].round(2)
            st.dataframe(res_liga.sort_values("ROI %", ascending=False), hide_index=True, use_container_width=True)

        st.markdown('<div class="espn-sec">Historial Completo de Picks</div>', unsafe_allow_html=True)
        fc1, fc2 = st.columns(2)
        with fc1: est_f = st.selectbox("Estado", ["Todos", "G", "P", "PEND", "N"])
        with fc2: lig_f = st.selectbox("Liga historial", ["Todas"] + sorted(df_roi_global["Liga"].dropna().unique().tolist()))
        vista_h = df_roi_global.copy()
        if est_f != "Todos": vista_h = vista_h[vista_h["Resultado"] == est_f]
        if lig_f != "Todas": vista_h = vista_h[vista_h["Liga"] == lig_f]
        st.dataframe(vista_h.sort_values("Fecha", ascending=False), hide_index=True, use_container_width=True)

st.markdown(
    f'<div class="footer-cta">'
    f'<div><div style="font-size:15px;font-weight:900;color:#ffffff;">¿Quieres los 3 mejores picks automáticos cada noche a las 21:00?</div>'
    f'<div style="font-size:12px;color:#94a3b8;margin-top:2px;">Recíbelos gratis en tu celular con análisis Dixon-Coles · @LosPicksDelTioCletus</div></div>'
    f'<a href="{TELEGRAM_URL}" target="_blank" class="tg-btn">{SVG_TELEGRAM}<span>Entrar al Canal de Telegram</span></a>'
    f'</div>',
    unsafe_allow_html=True,
)
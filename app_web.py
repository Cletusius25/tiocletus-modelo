import os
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

ALIAS_ESCUDOS = {
    "Man City": "Manchester City", "Man United": "Manchester United",
    "Nott'm Forest": "Nottingham Forest", "Wolves": "Wolverhampton Wanderers",
    "Newcastle": "Newcastle United", "Tottenham": "Tottenham Hotspur",
    "West Ham": "West Ham United", "Brighton": "Brighton and Hove Albion",
    "Leeds": "Leeds United", "Leicester": "Leicester City",
    "Ath Madrid": "Atletico Madrid", "Ath Bilbao": "Athletic Bilbao",
    "Betis": "Real Betis", "Celta": "Celta Vigo", "Sociedad": "Real Sociedad",
    "Espanol": "Espanyol", "Vallecano": "Rayo Vallecano",
    "La Coruna": "Deportivo La Coruna", "Alaves": "Deportivo Alaves",
    "Inter": "Inter Milan", "Milan": "AC Milan", "Roma": "AS Roma",
    "Dortmund": "Borussia Dortmund", "Ein Frankfurt": "Eintracht Frankfurt",
    "Leverkusen": "Bayer Leverkusen", "Paris SG": "Paris Saint-Germain",
    "Sp Braga": "SC Braga", "Sp Lisbon": "Sporting CP",
    "PSV Eindhoven": "PSV", "AZ Alkmaar": "AZ",
    "Colo Colo": "Colo-Colo", "U. De Chile": "Universidad de Chile",
    "U. Catolica": "Universidad Catolica",
}

st.markdown("""
<style>
  .stApp { background-color: #0f172a; color: #f8fafc; }
  .fm-card { background: #1e293b; border: 1px solid #334155; border-radius: 14px; padding: 16px 20px; margin-bottom: 14px; }
  .fm-title { color: #38bdf8; font-size: 13px; font-weight: 800; letter-spacing: 1.2px; text-transform: uppercase; margin-bottom: 10px; }
  .kpi-card { background: #1e293b; border: 1px solid #334155; border-radius: 14px; padding: 16px 18px; text-align: center; }
  .kpi-lbl { color: #94a3b8; font-size: 11px; font-weight: 800; letter-spacing: 1.2px; text-transform: uppercase; }
  .kpi-val { font-size: 30px; font-weight: 900; margin-top: 4px; }
  .xg-big { font-size: 42px; font-weight: 900; line-height: 1.1; }
  .badge-w { background:#059669; color:#fff; padding:4px 9px; border-radius:6px; font-weight:800; font-size:12px; display:inline-block; margin-right:4px; }
  .badge-d { background:#64748b; color:#fff; padding:4px 9px; border-radius:6px; font-weight:800; font-size:12px; display:inline-block; margin-right:4px; }
  .badge-l { background:#dc2626; color:#fff; padding:4px 9px; border-radius:6px; font-weight:800; font-size:12px; display:inline-block; margin-right:4px; }
  table.heatmap { width:100%; border-collapse:collapse; text-align:center; font-size:13px; }
  table.heatmap th { background:#1e3a5f; color:#38bdf8; padding:6px; border:1px solid #334155; }
  table.heatmap td { padding:6px; border:1px solid #334155; font-weight:700; color:#f8fafc; }
</style>
""", unsafe_allow_html=True)


@st.cache_data(ttl=300)
def cargar_datos():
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
                "xG L": ws_f.cell(r, 6).value, "xG V": ws_f.cell(r, 7).value,
                "Prob 1": f"{float(ws_f.cell(r, 8).value)*100:.1f}%",
                "Prob X": f"{float(ws_f.cell(r, 9).value)*100:.1f}%",
                "Prob 2": f"{float(ws_f.cell(r, 10).value)*100:.1f}%",
                "Over 2.5": f"{float(ws_f.cell(r, 14).value)*100:.1f}%",
                "BTTS": f"{float(ws_f.cell(r, 16).value)*100:.1f}%",
                "Marcador Top": ws_f.cell(r, 17).value,
            })

    df_sol, df_val, df_cy = pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    if os.path.exists(ARCHIVO_TOP10):
        xl = pd.ExcelFile(ARCHIVO_TOP10)
        if "Top_10_Solidos" in xl.sheet_names: df_sol = pd.read_excel(xl, "Top_10_Solidos", skiprows=2)
        if "Top_10_Valor_B365" in xl.sheet_names: df_val = pd.read_excel(xl, "Top_10_Valor_B365", skiprows=2)
        if "Top_5_Corners_Tarjetas" in xl.sheet_names: df_cy = pd.read_excel(xl, "Top_5_Corners_Tarjetas", skiprows=2)

    return parametros, historico, pd.DataFrame(proximos), df_sol, df_val, df_cy, actualizado


@st.cache_data(ttl=120)
def cargar_historial_roi():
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
def obtener_escudo_url(liga, equipo):
    busqueda = "Everton de Vina del Mar" if ("Chile" in liga and equipo == "Everton") else ALIAS_ESCUDOS.get(equipo, equipo)
    try:
        r = requests.get("https://www.thesportsdb.com/api/v1/json/123/searchteams.php", params={"t": busqueda}, timeout=5)
        teams = [t for t in (r.json().get("teams") or []) if t.get("strSport") == "Soccer"]
        if "Chile" in liga:
            ch = [t for t in teams if t.get("strCountry") == "Chile"]
            if ch: teams = ch
        if teams and teams[0].get("strBadge"):
            return teams[0]["strBadge"]
    except Exception:
        pass
    return None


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
        (f"Victoria {local} (1)", p1), ("Empate (X)", px), (f"Victoria {visita} (2)", p2),
        ("Doble Op. 1X", p1 + px), ("Doble Op. X2", px + p2), ("Doble Op. 12", p1 + p2),
        ("Over 1.5 Goles", o15), ("Over 2.5 Goles", o25), ("Under 2.5 Goles", 1.0 - o25),
        ("Over 3.5 Goles", o35), ("Ambos Marcan (BTTS)", btts),
    ]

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

    return lam, mu, pl, pv, m, mercados, marcs[:5], corners, tarjetas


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


if not os.path.exists(ARCHIVO_MODELO):
    st.error(f"No se encontró {ARCHIVO_MODELO}.")
    st.stop()

parametros, historico, df_prox, df_sol, df_val, df_cy, actualizado = cargar_datos()

c_logo, c_tit = st.columns([1, 8])
with c_logo:
    if os.path.exists("logo_tiocletus.png"):
        st.image("logo_tiocletus.png", width=85)
with c_tit:
    st.title("LOS PICKS DEL TIOCLETUS | Modelo Dixon-Coles")
    st.caption(f"12 Ligas (Europa + Chile)  ·  Última actualización: {actualizado}")

tab1, tab2, tab3, tab4 = st.tabs([
    "⚽ Simulador de Partido",
    "🔥 Top 10 Automático",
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
        vis_sel = st.selectbox("Equipo Visita", equipos_liga, index=equipos_liga.index("Barcelona") if "Barcelona" in equipos_liga else min(1, len(equipos_liga)-1))

    if loc_sel == vis_sel:
        st.warning("Elige dos equipos distintos.")
    else:
        lam, mu, pl, pv, m, mercados, top5_marcs, corners, tarjetas = calcular_matriz(parametros[liga_sel], loc_sel, vis_sel)
        url_l, url_v = obtener_escudo_url(liga_sel, loc_sel), obtener_escudo_url(liga_sel, vis_sel)

        c1, c2, c3 = st.columns([2, 3, 2])
        with c1:
            if url_l: st.image(url_l, width=80)
            st.markdown(f"### {loc_sel}")
            st.caption(f"Ataque: {pl['alpha']:.3f} | Defensa: {pl['beta']:.3f} | Rating: {pl['alpha']+pl['beta']:.3f}")
        with c2:
            st.markdown(
                f"<div class='fm-card' style='text-align:center;'>"
                f"<div class='fm-title'>Goles Esperados (xG)</div>"
                f"<div class='xg-big'><span style='color:#38bdf8'>{lam:.2f}</span> &nbsp;-&nbsp; <span style='color:#a78bfa'>{mu:.2f}</span></div>"
                f"<div style='color:#94a3b8; font-size:12px; margin-top:6px;'>Ventaja Local: +{(np.exp(pl['gamma'])-1)*100:.1f}% | Rho: {pl['rho']:.3f}</div>"
                f"</div>", unsafe_allow_html=True
            )
        with c3:
            if url_v: st.image(url_v, width=80)
            st.markdown(f"### {vis_sel}")
            st.caption(f"Ataque: {pv['alpha']:.3f} | Defensa: {pv['beta']:.3f} | Rating: {pv['alpha']+pv['beta']:.3f}")

        col_izq, col_der = st.columns([1.05, 1.25])
        with col_izq:
            st.markdown("<div class='fm-title'>Mercados y Cuotas Justas</div>", unsafe_allow_html=True)
            st.dataframe(pd.DataFrame([{
                "Mercado": nom, "Probabilidad": f"{pr*100:.1f}%", "Cuota Justa": round(1.0 / pr, 2) if pr > 0 else 0
            } for nom, pr in mercados]), hide_index=True, use_container_width=True)

            st.markdown("<div class='fm-title' style='margin-top:14px;'>Calculadora Rápida de Valor</div>", unsafe_allow_html=True)
            c_m1, c_m2 = st.columns([1.4, 1])
            with c_m1: m_elegido = st.selectbox("Mercado", [x[0] for x in mercados], label_visibility="collapsed")
            with c_m2: cuota_casa = st.number_input("Tu cuota", min_value=1.01, max_value=30.0, value=2.00, step=0.05, label_visibility="collapsed")
            prob_sel = dict(mercados)[m_elegido]
            edge = prob_sel * cuota_casa - 1.0
            if edge > 0.05: st.success(f"VALOR FUERTE: +{edge*100:.1f}% (Cuota justa: {1/prob_sel:.2f})")
            elif edge >= 0: st.info(f"Valor leve: +{edge*100:.1f}% (Cuota justa: {1/prob_sel:.2f})")
            else: st.error(f"Sin valor: {edge*100:.1f}% (Cuota justa: {1/prob_sel:.2f})")

        with col_der:
            st.markdown("<div class='fm-title'>Matriz de Marcadores</div>", unsafe_allow_html=True)
            max_p = float(np.max(m))
            html_tbl = "<table class='heatmap'><tr><th>L \\ V</th>" + "".join(f"<th>{j}</th>" for j in range(8)) + "</tr>"
            for i in range(8):
                html_tbl += f"<tr><th>{i}</th>"
                for j in range(8):
                    val = m[i, j]
                    ratio = val / max_p if max_p > 0 else 0
                    bg = f"rgba(5, 150, 105, {round(0.12 + 0.78 * ratio, 2)})" if ratio > 0.15 else "#1e293b"
                    html_tbl += f"<td style='background:{bg};'>{val*100:.1f}%</td>"
                html_tbl += "</tr>"
            st.markdown(html_tbl + "</table>", unsafe_allow_html=True)

            st.markdown("<div class='fm-title' style='margin-top:14px;'>Top 5 Marcadores Exactos</div>", unsafe_allow_html=True)
            st.dataframe(pd.DataFrame([{
                "Marcador": sc, "Probabilidad": f"{pr*100:.1f}%", "Cuota Justa": round(1/pr, 2), "Resultado": d
            } for sc, pr, d in top5_marcs]), hide_index=True, use_container_width=True)

        st.markdown("<div class='fm-title' style='margin-top:10px;'>Córners y Tarjetas Amarillas</div>", unsafe_allow_html=True)
        cc1, cc2 = st.columns(2)
        with cc1:
            if corners:
                st.markdown(
                    f"<div class='fm-card'><b>🚩 Córners Esperados: <span style='color:#38bdf8'>{corners['tot']:.1f}</span></b> "
                    f"<span style='color:#94a3b8; font-size:13px;'>({loc_sel} {corners['l']:.1f} · {vis_sel} {corners['v']:.1f})</span><br><br>"
                    f"• Más de 8.5: <b>{corners['o85']*100:.1f}%</b> (Cuota {1/corners['o85']:.2f})<br>"
                    f"• Más de 9.5: <b>{corners['o95']*100:.1f}%</b> (Cuota {1/corners['o95']:.2f})<br>"
                    f"• Más de 10.5: <b>{corners['o105']*100:.1f}%</b> (Cuota {1/corners['o105']:.2f})</div>",
                    unsafe_allow_html=True
                )
            else:
                st.info("Córners disponibles solo para las 10 ligas europeas.")
        with cc2:
            if tarjetas:
                st.markdown(
                    f"<div class='fm-card'><b>🟨 Amarillas Esperadas: <span style='color:#fbbf24'>{tarjetas['tot']:.1f}</span></b> "
                    f"<span style='color:#94a3b8; font-size:13px;'>({loc_sel} {tarjetas['l']:.1f} · {vis_sel} {tarjetas['v']:.1f})</span><br><br>"
                    f"• Más de 3.5: <b>{tarjetas['o35']*100:.1f}%</b> (Cuota {1/tarjetas['o35']:.2f})<br>"
                    f"• Más de 4.5: <b>{tarjetas['o45']*100:.1f}%</b> (Cuota {1/tarjetas['o45']:.2f})<br>"
                    f"• Más de 5.5: <b>{tarjetas['o55']*100:.1f}%</b> (Cuota {1/tarjetas['o55']:.2f})</div>",
                    unsafe_allow_html=True
                )
            else:
                st.info("Tarjetas disponibles solo para las 10 ligas europeas.")

        st.markdown("<div class='fm-title' style='margin-top:6px;'>Forma Reciente (Últimos 5 en Liga)</div>", unsafe_allow_html=True)
        cf1, cf2 = st.columns(2)
        for col_w, eq_n in [(cf1, loc_sel), (cf2, vis_sel)]:
            with col_w:
                bgs, pts, n_p, mgf, mga, marc, bts = forma_equipo(historico.get(liga_sel, []), eq_n)
                pills = "".join(f"<span class='badge-{r}'>{txt}</span>" for r, txt in bgs)
                st.markdown(
                    f"<div class='fm-card'><b>{eq_n}</b> &nbsp; <span style='color:#38bdf8;'>({pts} pts)</span><br><br>"
                    f"{pills}<br><br>"
                    f"<span style='color:#94a3b8; font-size:13px;'>Marcó en {marc}/{n_p} · Media {mgf:.1f} a favor ({mga:.1f} en contra) · BTTS {bts}/{n_p}</span></div>",
                    unsafe_allow_html=True
                )

with tab2:
    st.subheader("Top 10 Más Sólidos (Alta Probabilidad)")
    if not df_sol.empty: st.dataframe(df_sol, hide_index=True, use_container_width=True)
    else: st.info("Aún no hay Top 10 generado.")

    st.subheader("Top 5 Córners y Tarjetas Amarillas")
    if not df_cy.empty: st.dataframe(df_cy, hide_index=True, use_container_width=True)
    else: st.info("Se generará en la próxima actualización automática.")

    st.subheader("Top Value Bets vs Bet365")
    if not df_val.empty: st.dataframe(df_val, hide_index=True, use_container_width=True)
    else: st.info("No hay Value Bets con cuotas Bet365 publicados para esta ventana.")

with tab3:
    if not df_prox.empty:
        ligas_p = ["Todas"] + sorted(df_prox["Liga"].unique().tolist())
        f_liga = st.selectbox("Filtrar por Liga", ligas_p)
        st.dataframe(df_prox if f_liga == "Todas" else df_prox[df_prox["Liga"] == f_liga], hide_index=True, use_container_width=True)
    else:
        st.info("No hay partidos próximos cargados.")

with tab4:
    st.subheader("📈 Track Record Transparente & ROI")
    df_roi = cargar_historial_roi()
    if df_roi.empty:
        st.info("Aún no hay picks registrados en `historial_picks.csv`.")
    else:
        resueltos = df_roi[df_roi["Resultado"].isin(["G", "P", "N"])].copy()
        pendientes = df_roi[df_roi["Resultado"] == "PEND"]

        ganadas = int((resueltos["Resultado"] == "G").sum())
        perdidas = int((resueltos["Resultado"] == "P").sum())
        nulas = int((resueltos["Resultado"] == "N").sum())
        total_dec = ganadas + perdidas
        win_rate = (ganadas / total_dec * 100) if total_dec > 0 else 0.0
        total_stake = float(resueltos["Stake"].sum())
        beneficio = float(resueltos["Ganancia_u"].sum()) if not resueltos.empty else 0.0
        roi_pct = (beneficio / total_stake * 100) if total_stake > 0 else 0.0

        # Racha actual
        racha_txt = "—"
        racha_col = "#94a3b8"
        dec_list = [r for r in resueltos["Resultado"].tolist() if r in ("G", "P")]
        if dec_list:
            ultimo = dec_list[-1]
            cnt = 0
            for val in reversed(dec_list):
                if val == ultimo:
                    cnt += 1
                else:
                    break
            racha_txt = f"{cnt} {'Verde(s) 🔥' if ultimo == 'G' else 'Rojo(s)'}"
            racha_col = "#34d399" if ultimo == "G" else "#f87171"

        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(f"<div class='kpi-card'><div class='kpi-lbl'>Récord (G / P)</div><div class='kpi-val' style='color:#38bdf8;'>{ganadas} - {perdidas}</div><div style='color:#94a3b8;font-size:12px;'>{win_rate:.1f}% acierto · {len(pendientes)} pend.</div></div>", unsafe_allow_html=True)
        with k2:
            c_ben = "#34d399" if beneficio >= 0 else "#f87171"
            st.markdown(f"<div class='kpi-card'><div class='kpi-lbl'>Beneficio Neto</div><div class='kpi-val' style='color:{c_ben};'>{beneficio:+.2f} u</div><div style='color:#94a3b8;font-size:12px;'>Apostado: {total_stake:.1f} u</div></div>", unsafe_allow_html=True)
        with k3:
            c_roi = "#34d399" if roi_pct >= 0 else "#f87171"
            st.markdown(f"<div class='kpi-card'><div class='kpi-lbl'>ROI / Yield</div><div class='kpi-val' style='color:{c_roi};'>{roi_pct:+.1f}%</div><div style='color:#94a3b8;font-size:12px;'>Nulas: {nulas}</div></div>", unsafe_allow_html=True)
        with k4:
            st.markdown(f"<div class='kpi-card'><div class='kpi-lbl'>Racha Actual</div><div class='kpi-val' style='color:{racha_col}; font-size:24px; padding-top:6px;'>{racha_txt}</div><div style='color:#94a3b8;font-size:12px;'>Transparencia total</div></div>", unsafe_allow_html=True)

        # Curva de ganancia acumulada (estilo línea morada FM)
        if not resueltos.empty:
            st.markdown("<div class='fm-title' style='margin-top:18px;'>Curva de Ganancia Acumulada (Unidades)</div>", unsafe_allow_html=True)
            df_curva = resueltos.reset_index(drop=True).copy()
            df_curva["#"] = df_curva.index + 1
            df_curva["Unidades Acumuladas"] = df_curva["Ganancia_u"].cumsum()
            st.line_chart(df_curva.set_index("#")[["Unidades Acumuladas"]], color="#a855f7", use_container_width=True)

            # Desglose por Liga
            st.markdown("<div class='fm-title' style='margin-top:12px;'>Rendimiento por Liga</div>", unsafe_allow_html=True)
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

        # Tabla histórica filtrable
        st.markdown("<div class='fm-title' style='margin-top:12px;'>Historial Completo de Picks</div>", unsafe_allow_html=True)
        fc1, fc2 = st.columns(2)
        with fc1:
            est_f = st.selectbox("Estado", ["Todos", "G", "P", "PEND", "N"])
        with fc2:
            lig_f = st.selectbox("Liga historial", ["Todas"] + sorted(df_roi["Liga"].dropna().unique().tolist()))

        vista_h = df_roi.copy()
        if est_f != "Todos": vista_h = vista_h[vista_h["Resultado"] == est_f]
        if lig_f != "Todas": vista_h = vista_h[vista_h["Liga"] == lig_f]
        vista_h = vista_h.sort_values("Fecha", ascending=False)
        st.dataframe(vista_h, hide_index=True, use_container_width=True)
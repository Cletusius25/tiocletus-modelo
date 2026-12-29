import os
from datetime import datetime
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

# ==========================================
# CONFIGURACIÓN GENERAL
# ==========================================
ARCHIVO_EXCEL = "Modelo_Dixon_Coles_12_Ligas.xlsx"
PITCHAPI_KEY = os.getenv("PITCHAPI_API_KEY", "pk_live_Eg5ruZ2YIKF1Nt9jRkh5rln6CuZTf_6DIjpXGf0uCYM")

TEMPORADAS_FD = ["2526", "2627"]
XI_DECAIMIENTO = 0.0038  # Vida media ~180 días

LIGAS_FOOTBALL_DATA = {
    "Premier League": "E0",
    "Championship": "E1",
    "La Liga": "SP1",
    "Serie A": "I1",
    "Bundesliga": "D1",
    "Ligue 1": "F1",
    "Eredivisie (Holanda)": "N1",
    "Pro League (Belgica)": "B1",
    "Liga Portugal": "P1",
    "Super Lig (Turquia)": "T1",
}
CODIGOS_A_LIGA = {v: k for k, v in LIGAS_FOOTBALL_DATA.items()}

LIGAS_PITCHAPI = {
    "Eerste Divisie (Holanda 2)": "l_49KZaB",
    "Liga de Primera (Chile)": "l_3qNjzC",
}


# ==========================================
# 1. DESCARGA DE DATOS (FOOTBALL-DATA + PITCHAPI)
# ==========================================
def cargar_datos_football_data(codigo_liga):
    dfs = []
    for temp in TEMPORADAS_FD:
        url = f"https://www.football-data.co.uk/mmz4281/{temp}/{codigo_liga}.csv"
        try:
            df = pd.read_csv(url, encoding="latin1")
            df = df[["Date", "HomeTeam", "AwayTeam", "FTHG", "FTAG"]].dropna()
            df["Temporada"] = "ACTUAL" if temp == TEMPORADAS_FD[-1] else "ANTERIOR"
            dfs.append(df)
        except Exception as e:
            print(f"  Aviso: no se pudo cargar {url} ({e})")

    data = pd.concat(dfs, ignore_index=True)
    data["FTHG"] = data["FTHG"].astype(int)
    data["FTAG"] = data["FTAG"].astype(int)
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


def cargar_datos_pitchapi(client, league_id, temporadas_lista):
    filas_jugados, filas_proximos = [], []
    ultima_temp = temporadas_lista[-1]

    for temp in temporadas_lista:
        try:
            resp = client.leagues.matches(league_id, season=temp, status="all")
            matches = resp.matches if hasattr(resp, "matches") else resp
        except Exception as e:
            print(f"  Aviso PitchAPI ({league_id}, {temp}): {e}")
            continue

        for m in matches:
            fecha_raw = getattr(m, "date", None) or getattr(m, "time_utc", "")
            fecha_str = str(fecha_raw)[:10]
            loc = m.home_team.name.strip()
            vis = m.away_team.name.strip()

            if m.score_home is not None and m.score_away is not None:
                filas_jugados.append({
                    "Date": fecha_str, "HomeTeam": loc, "AwayTeam": vis,
                    "FTHG": int(m.score_home), "FTAG": int(m.score_away),
                    "Temporada": "ACTUAL" if temp == ultima_temp else "ANTERIOR",
                })
            elif temp == ultima_temp:
                hora = str(getattr(m, "time_utc", "") or "")[11:16]
                filas_proximos.append({"Fecha": fecha_str, "Hora": hora, "HomeTeam": loc, "AwayTeam": vis})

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
# 2. MODELO DIXON-COLES
# ==========================================
def entrenar_dixon_coles(df, xi=XI_DECAIMIENTO):
    equipos = sorted(list(set(df["HomeTeam"]).union(set(df["AwayTeam"]))))
    n_eq = len(equipos)
    eq_idx = {eq: i for i, eq in enumerate(equipos)}

    h_idx = df["HomeTeam"].map(eq_idx).values
    a_idx = df["AwayTeam"].map(eq_idx).values
    hg = df["FTHG"].values
    ag = df["FTAG"].values
    pesos = np.exp(-xi * (df["Date"].max() - df["Date"]).dt.days.values)

    def neg_log_lik(params):
        base, gamma, rho = params[0], params[1], params[2]
        alpha = params[3 : 3 + n_eq]
        beta = params[3 + n_eq : 3 + 2 * n_eq]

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
    alpha = res.x[3 : 3 + n_eq]
    beta = res.x[3 + n_eq : 3 + 2 * n_eq]

    mean_a, mean_b = np.mean(alpha), np.mean(beta)
    alpha -= mean_a
    beta -= mean_b
    base += mean_a - mean_b

    return {
        "equipos": equipos,
        "alpha": dict(zip(equipos, alpha)),
        "beta": dict(zip(equipos, beta)),
        "base": float(base), "gamma": float(gamma), "rho": float(rho),
    }


def predecir_dixon_coles(modelo, local, visita, max_goles=8):
    lam = np.exp(modelo["base"] + modelo["alpha"][local] - modelo["beta"][visita] + modelo["gamma"])
    mu = np.exp(modelo["base"] + modelo["alpha"][visita] - modelo["beta"][local])
    rho = modelo["rho"]

    p_loc = [poisson.pmf(i, lam) for i in range(max_goles + 1)]
    p_vis = [poisson.pmf(j, mu) for j in range(max_goles + 1)]
    matriz = np.outer(p_loc, p_vis)

    matriz[0, 0] *= max(0.0, 1.0 - lam * mu * rho)
    matriz[0, 1] *= max(0.0, 1.0 + lam * rho)
    matriz[1, 0] *= max(0.0, 1.0 + mu * rho)
    matriz[1, 1] *= max(0.0, 1.0 - rho)
    matriz /= np.sum(matriz)

    prob_1 = float(np.sum(np.tril(matriz, -1)))
    prob_x = float(np.sum(np.diag(matriz)))
    prob_2 = float(np.sum(np.triu(matriz, 1)))
    over_25 = float(sum(matriz[i, j] for i in range(max_goles + 1) for j in range(max_goles + 1) if i + j > 2.5))
    btts = float(np.sum(matriz[1:, 1:]))

    idx_max = np.unravel_index(np.argmax(matriz), matriz.shape)
    return {
        "lam": float(lam), "mu": float(mu),
        "prob_1": prob_1, "prob_x": prob_x, "prob_2": prob_2,
        "over_25": over_25, "under_25": 1.0 - over_25,
        "btts": btts, "marcador_top": f"{idx_max[0]}-{idx_max[1]} ({matriz[idx_max]*100:.1f}%)",
    }


# ==========================================
# 3. DASHBOARD DARK MODE (ESTILO FOOTBALL MANAGER)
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


def construir_excel(modelos, datos_ligas, fixtures_fd, fixtures_pitchapi):
    wb = openpyxl.Workbook()
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M")

    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.views.sheetView[0].showGridLines = False

    ws_param = wb.create_sheet("Parametros_Equipos")
    ws_hist = wb.create_sheet("Historico_Resultados")
    ws_prox = wb.create_sheet("Proxima_Fecha")

    # -------------------------------------------------
    # HOJAS OCULTAS DE SOPORTE
    # -------------------------------------------------
    headers_param = [
        "Clave_Equipo", "Liga", "Equipo", "Ataque", "Defensa",
        "Base_Liga", "Ventaja_Local", "Rho_DixonColes", "Rating_Neto", "Actualizado",
        "Lista_Equipos_Simulador", "Lista_Ligas_Simulador"
    ]
    ws_param.append(headers_param)
    estilizar_header(ws_param, 1, len(headers_param), bg="2F5597")

    orden_ligas = list(datos_ligas.keys())
    fila_p = 2
    for liga in orden_ligas:
        m = modelos[liga]
        df_act = datos_ligas[liga]
        df_ultimo = df_act[df_act["Temporada"] == "ACTUAL"]
        equipos_actuales = set(df_ultimo["HomeTeam"]).union(set(df_ultimo["AwayTeam"]))
        for eq in sorted(m["equipos"]):
            if equipos_actuales and eq not in equipos_actuales:
                continue
            ws_param.append([
                f"{liga}|{eq}", liga, eq,
                round(m["alpha"][eq], 4), round(m["beta"][eq], 4),
                round(m["base"], 4), round(m["gamma"], 4), round(m["rho"], 4),
                f"=D{fila_p}+E{fila_p}", ahora
            ])
            fila_p += 1
    max_fila_param = fila_p - 1

    # Apunta a Dashboard!$B$6 (celda sin combinar de Liga)
    for r_k in range(2, 26):
        ws_param.cell(
            r_k, 11,
            f'=IF(ROW()-1<=COUNTIF($B$2:$B${max_fila_param},Dashboard!$B$6),INDEX($C$2:$C${max_fila_param},MATCH(Dashboard!$B$6,$B$2:$B${max_fila_param},0)+ROW()-2),"")'
        )
    for idx_l, nombre_liga in enumerate(orden_ligas, start=2):
        ws_param.cell(idx_l, 12, nombre_liga)
    autoajustar_columnas(ws_param)
    ws_param.sheet_state = "hidden"

    # Historico_Resultados
    ws_hist.append(["Liga", "Fecha", "Local", "Goles Local", "Goles Visita", "Visita", "Resumen"])
    estilizar_header(ws_hist, 1, 7, bg="3A3838")
    filas_hist = []
    for liga, df in datos_ligas.items():
        df_act = df[df["Temporada"] == "ACTUAL"]
        for _, row in df_act.iterrows():
            resumen = f"{row['Date'].strftime('%d/%m')} | {row['HomeTeam']} {int(row['FTHG'])}-{int(row['FTAG'])} {row['AwayTeam']}"
            filas_hist.append([
                liga, row["Date"].strftime("%Y-%m-%d"),
                row["HomeTeam"], int(row["FTHG"]), int(row["FTAG"]), row["AwayTeam"], resumen
            ])
    filas_hist.sort(key=lambda x: x[1], reverse=True)
    for f in filas_hist:
        ws_hist.append(f)
    max_fila_hist = len(filas_hist) + 1
    autoajustar_columnas(ws_hist)
    ws_hist.sheet_state = "hidden"

    # Proxima_Fecha
    ws_prox["A1"] = f"PREDICCIONES PRÓXIMA FECHA - 12 LIGAS (Actualizado: {ahora})"
    headers_prox = [
        "Liga", "Fecha", "Hora", "Local", "Visita", "xG Local", "xG Visita",
        "Prob 1", "Prob X", "Prob 2", "Cuota 1", "Cuota X", "Cuota 2",
        "Over 2.5", "Under 2.5", "BTTS", "Marcador Top",
        "B365 1", "B365 X", "B365 2", "Valor 1", "Valor X", "Valor 2"
    ]
    ws_prox.append([])
    ws_prox.append(headers_prox)
    estilizar_header(ws_prox, 3, len(headers_prox))

    lista_proximos = []
    if not fixtures_fd.empty:
        for _, row in fixtures_fd.iterrows():
            liga = CODIGOS_A_LIGA.get(row["Div"])
            loc, vis = str(row.get("HomeTeam", "")).strip(), str(row.get("AwayTeam", "")).strip()
            fecha_dt = pd.to_datetime(row.get("Date", ""), dayfirst=True, errors="coerce")
            fecha_str = fecha_dt.strftime("%Y-%m-%d") if pd.notna(fecha_dt) else str(row.get("Date", ""))
            hora = "" if pd.isna(row.get("Time")) else str(row.get("Time"))
            def odd(col):
                v = row.get(col)
                return float(v) if pd.notna(v) and float(v) > 1.0 else None
            lista_proximos.append({
                "liga": liga, "fecha": fecha_str, "hora": hora, "loc": loc, "vis": vis,
                "b1": odd("B365H"), "bx": odd("B365D"), "b2": odd("B365A")
            })
    for liga, partidos_pa in fixtures_pitchapi.items():
        for p in partidos_pa:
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
            1.0/pred["prob_1"], 1.0/pred["prob_x"], 1.0/pred["prob_2"],
            pred["over_25"], pred["under_25"], pred["btts"], pred["marcador_top"],
            item["b1"], item["bx"], item["b2"],
            f'=IF(ISNUMBER(R{fila_prox}), H{fila_prox}*R{fila_prox}-1, "")',
            f'=IF(ISNUMBER(S{fila_prox}), I{fila_prox}*S{fila_prox}-1, "")',
            f'=IF(ISNUMBER(T{fila_prox}), J{fila_prox}*T{fila_prox}-1, "")',
        ])
        fila_prox += 1
    autoajustar_columnas(ws_prox)
    ws_prox.sheet_state = "hidden"

    # -------------------------------------------------
    # PALETA DARK MODE (FOOTBALL MANAGER)
    # -------------------------------------------------
    BG_APP      = PatternFill("solid", start_color="0F172A", end_color="0F172A")  # Azul noche profundo
    BG_CARD     = PatternFill("solid", start_color="1E293B", end_color="1E293B")  # Pizarra oscuro tarjetas
    BG_SUB      = PatternFill("solid", start_color="172033", end_color="172033")  # Subfila oscura
    BG_HDR      = PatternFill("solid", start_color="312E81", end_color="312E81")  # Índigo FM
    BG_SUBHDR   = PatternFill("solid", start_color="1E3A5F", end_color="1E3A5F")  # Azul medio
    BG_INPUT    = PatternFill("solid", start_color="273549", end_color="273549")  # Celda interactiva

    BORDE_CARD  = Side(style="thin", color="334155")
    BORDE_GOLD  = Side(style="medium", color="F59E0B")
    BORDER_SLATE = Border(left=BORDE_CARD, right=BORDE_CARD, top=BORDE_CARD, bottom=BORDE_CARD)
    BORDER_SEL   = Border(left=BORDE_GOLD, right=BORDE_GOLD, top=BORDE_GOLD, bottom=BORDE_GOLD)

    F_WHITE_B = Font(color="F8FAFC", bold=True, size=10)
    F_WHITE   = Font(color="E2E8F0", size=10)
    F_MUTED   = Font(color="94A3B8", bold=True, size=9)
    F_CYAN_B  = Font(color="38BDF8", bold=True, size=10)
    F_GOLD_B  = Font(color="FDE68A", bold=True, size=10.5)

    # Pintar todo el lienzo de fondo oscuro (A1:Q31)
    for r in range(1, 32):
        for c in range(1, 18):
            ws_dash.cell(r, c).fill = BG_APP
            ws_dash.cell(r, c).font = F_WHITE

    def titulo_card(rango, texto):
        ws_dash.merge_cells(rango)
        c = ws_dash[rango.split(":")[0]]
        c.value = texto
        c.font = Font(color="F8FAFC", bold=True, size=10)
        c.fill = BG_HDR
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        # Pintar todas las celdas del merge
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

    # Banner superior
    ws_dash.merge_cells("B1:P1")
    ws_dash["B1"] = "MODELO PREDICTIVO DIXON-COLES  |  12 LIGAS EUROPEAS Y CHILE"
    ws_dash["B1"].font = Font(bold=True, size=14, color="F8FAFC")
    ws_dash["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for cc in range(2, 17):
        ws_dash.cell(1, cc).fill = PatternFill("solid", start_color="1E1B4B", end_color="1E1B4B")
    ws_dash.row_dimensions[1].height = 30

    ws_dash.merge_cells("B2:P2")
    ws_dash["B2"] = f"Actualizado: {ahora}  |  Elige Liga, Local y Visita en los selectores dorados de la izquierda"
    ws_dash["B2"].font = Font(italic=True, size=9.5, color="93C5FD")
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for cc in range(2, 17):
        ws_dash.cell(2, cc).fill = BG_SUB
    ws_dash.row_dimensions[2].height = 20
    ws_dash.row_dimensions[3].height = 8

    # -------------------------------------------------
    # BLOQUE 1: SELECTOR (UNMERGED!) + RADIOGRAFÍA (B4:F11)
    # -------------------------------------------------
    titulo_card("B4:F4", "1. CONFIGURACIÓN Y RADIOGRAFÍA DEL PARTIDO")
    ws_dash.row_dimensions[4].height = 22
    pintar_card_cuerpo(2, 5, 6, 11)

    # Celdas desplegables individuales sin combinar en B6, B8, B10 (ancho 29 -> flechita limpia!)
    selectores = [
        (5, 6, "LIGA",          "La Liga"),
        (7, 8, "EQUIPO LOCAL",  "Real Madrid"),
        (9, 10,"EQUIPO VISITA", "Barcelona"),
    ]
    for r_lbl, r_val, txt_lbl, val_def in selectores:
        cl = ws_dash.cell(r_lbl, 2, txt_lbl)
        cl.font = F_MUTED
        cl.alignment = Alignment(horizontal="left", vertical="bottom", indent=1)
        ws_dash.row_dimensions[r_lbl].height = 17

        cv = ws_dash.cell(r_val, 2, val_def)
        cv.font = F_GOLD_B
        cv.fill = BG_INPUT
        cv.border = BORDER_SEL
        cv.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash.row_dimensions[r_val].height = 23

    dv_liga = DataValidation(type="list", formula1=f"Parametros_Equipos!$L$2:$L${1 + len(orden_ligas)}", allow_blank=False)
    ws_dash.add_data_validation(dv_liga)
    dv_liga.add("B6")

    dv_eq = DataValidation(type="list", formula1="Parametros_Equipos!$K$2:$K$25", allow_blank=False)
    ws_dash.add_data_validation(dv_eq)
    dv_eq.add("B8")
    dv_eq.add("B10")

    # Marcador xG esperado y métricas en C5:F11
    ws_dash.merge_cells("C5:D5"); ws_dash["C5"] = "=$B$8"
    ws_dash.merge_cells("E5:F5"); ws_dash["E5"] = "=$B$10"
    for cc in range(3, 7):
        c = ws_dash.cell(5, cc)
        c.font = Font(color="38BDF8" if cc < 5 else "A78BFA", bold=True, size=10)
        c.fill = BG_SUBHDR
        c.alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.merge_cells("C6:D6"); ws_dash["C6"] = "=EXP(D10+D7-F8+C11)"
    ws_dash.merge_cells("E6:F6"); ws_dash["E6"] = "=EXP(D10+F7-D8)"
    for c_ref, col_hex in [("C6", "38BDF8"), ("E6", "A78BFA")]:
        c = ws_dash[c_ref]
        c.number_format = "0.00"
        c.font = Font(color=col_hex, bold=True, size=16)
        c.alignment = Alignment(horizontal="center", vertical="center")

    rango_a = f"Parametros_Equipos!$A$2:$A${max_fila_param}"
    stats_pairs = [
        (7, "Ataque L",
            f'=IFERROR(INDEX(Parametros_Equipos!$D$2:$D${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)',
            "Ataque V",
            f'=IFERROR(INDEX(Parametros_Equipos!$D$2:$D${max_fila_param},MATCH($B$6&"|"&$B$10,{rango_a},0)),0)'),
        (8, "Defensa L",
            f'=IFERROR(INDEX(Parametros_Equipos!$E$2:$E${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)',
            "Defensa V",
            f'=IFERROR(INDEX(Parametros_Equipos!$E$2:$E${max_fila_param},MATCH($B$6&"|"&$B$10,{rango_a},0)),0)'),
        (9, "Rating L", "=D7+D8", "Rating V", "=F7+F8"),
        (10,"Base Liga",
            f'=IFERROR(INDEX(Parametros_Equipos!$F$2:$F${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)',
            "Factor Rho",
            f'=IFERROR(INDEX(Parametros_Equipos!$H$2:$H${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)'),
    ]
    for r, l1, f1, l2, f2 in stats_pairs:
        ws_dash.cell(r, 3, l1).font = F_MUTED
        ws_dash.cell(r, 3).alignment = Alignment(horizontal="right", vertical="center")
        v1 = ws_dash.cell(r, 4, f1)
        v1.font = F_WHITE_B if r == 9 else F_WHITE
        v1.number_format = "0.000"
        v1.alignment = Alignment(horizontal="center", vertical="center")

        ws_dash.cell(r, 5, l2).font = F_MUTED
        ws_dash.cell(r, 5).alignment = Alignment(horizontal="right", vertical="center")
        v2 = ws_dash.cell(r, 6, f2)
        v2.font = F_WHITE_B if r == 9 else F_WHITE
        v2.number_format = "0.000"
        v2.alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.cell(11, 2, "Ventaja Local (Gamma)").font = F_MUTED
    ws_dash.cell(11, 2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    cg = ws_dash.cell(11, 3, f'=IFERROR(INDEX(Parametros_Equipos!$G$2:$G${max_fila_param},MATCH($B$6&"|"&$B$8,{rango_a},0)),0)')
    cg.font = F_WHITE
    cg.number_format = "0.000"
    cg.alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.merge_cells("D11:F11")
    cp_g = ws_dash.cell(11, 4, '="+" & TEXT(EXP(C11)-1,"0.0%") & " goles en casa"')
    cp_g.font = F_CYAN_B
    cp_g.alignment = Alignment(horizontal="center", vertical="center")
    ws_dash.row_dimensions[11].height = 21
    ws_dash.row_dimensions[12].height = 10

    # -------------------------------------------------
    # BLOQUE 2: MERCADOS Y CALCULADORA DE VALOR (B13:F25)
    # -------------------------------------------------
    titulo_card("B13:F13", "2. MERCADOS Y CALCULADORA DE VALOR")
    ws_dash.row_dimensions[13].height = 22
    pintar_card_cuerpo(2, 14, 6, 25)

    for c_i, txt in [(2, "Mercado"), (3, "Prob."), (4, "C. Justa"), (5, "Tu Cuota"), (6, "Valor")]:
        c = ws_dash.cell(14, c_i, txt)
        c.font = Font(color="38BDF8", bold=True, size=9.5)
        c.fill = BG_SUBHDR
        c.alignment = Alignment(horizontal="center" if c_i > 2 else "left", vertical="center", indent=1 if c_i == 2 else 0)
    ws_dash.row_dimensions[14].height = 21

    mercados = [
        (15, "Victoria Local (1)",  "=SUMPRODUCT(($H$6:$H$13>$I$5:$P$5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (16, "Empate (X)",          "=SUMPRODUCT(($H$6:$H$13=$I$5:$P$5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (17, "Victoria Visita (2)", "=SUMPRODUCT(($H$6:$H$13<$I$5:$P$5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (18, "Doble Op. 1X",        "=C15+C16"),
        (19, "Doble Op. X2",        "=C16+C17"),
        (20, "Doble Op. 12",        "=C15+C17"),
        (21, "Over 1.5 Goles",      "=SUMPRODUCT((($H$6:$H$13+$I$5:$P$5)>1.5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (22, "Over 2.5 Goles",      "=SUMPRODUCT((($H$6:$H$13+$I$5:$P$5)>2.5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (23, "Under 2.5 Goles",     "=1-C22"),
        (24, "Over 3.5 Goles",      "=SUMPRODUCT((($H$6:$H$13+$I$5:$P$5)>3.5)*$I$6:$P$13)/SUM($I$6:$P$13)"),
        (25, "Ambos Marcan (BTTS)", "=SUM($J$7:$P$13)/SUM($I$6:$P$13)"),
    ]
    for r, lbl, form in mercados:
        ws_dash.row_dimensions[r].height = 20
        cl = ws_dash.cell(r, 2, lbl)
        cl.font = F_WHITE_B
        cl.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        cp = ws_dash.cell(r, 3, form)
        cp.font = F_WHITE
        cp.number_format = "0.0%"
        cp.alignment = Alignment(horizontal="center", vertical="center")

        cc = ws_dash.cell(r, 4, f"=IF(C{r}>0, 1/C{r}, 0)")
        cc.font = F_CYAN_B
        cc.number_format = "0.00"
        cc.alignment = Alignment(horizontal="center", vertical="center")

        ctu = ws_dash.cell(r, 5, None)
        ctu.fill = BG_INPUT
        ctu.font = F_GOLD_B
        ctu.number_format = "0.00"
        ctu.alignment = Alignment(horizontal="center", vertical="center")

        cv = ws_dash.cell(r, 6, f'=IF(ISNUMBER(E{r}), C{r}*E{r}-1, "")')
        cv.font = F_WHITE_B
        cv.number_format = "+0.0%;-0.0%;0.0%"
        cv.alignment = Alignment(horizontal="center", vertical="center")

    # Regla condicional CORREGIDA con ISNUMBER (no pinta celdas vacías!)
    ws_dash.conditional_formatting.add(
        "F15:F25",
        FormulaRule(
            formula=["AND(ISNUMBER(F15),F15>0.05)"],
            fill=PatternFill("solid", start_color="064E3B", end_color="064E3B"),
            font=Font(color="34D399", bold=True)
        )
    )
    ws_dash.conditional_formatting.add(
        "F15:F25",
        FormulaRule(
            formula=["AND(ISNUMBER(F15),F15<0)"],
            fill=PatternFill("solid", start_color="450A0A", end_color="450A0A"),
            font=Font(color="F87171")
        )
    )

    # -------------------------------------------------
    # BLOQUE 6 (IZQ INFERIOR): GUÍA RÁPIDA (B27:F29)
    # -------------------------------------------------
    titulo_card("B27:F27", "GUÍA RÁPIDA DE VALOR")
    pintar_card_cuerpo(2, 28, 6, 29)
    ws_dash.merge_cells("B28:F28")
    ws_dash["B28"] = "Escribe la cuota de tu casa en 'Tu Cuota' (recuadro dorado)."
    ws_dash["B28"].font = Font(color="94A3B8", size=9)
    ws_dash["B28"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws_dash.merge_cells("B29:F29")
    ws_dash["B29"] = "Verde (> +5%): Valor matemático   |   Rojo (< 0%): Cuota baja"
    ws_dash["B29"].font = Font(color="34D399", bold=True, size=9)
    ws_dash["B29"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # -------------------------------------------------
    # BLOQUE 3: MATRIZ DE MARCADORES 0-7 (H4:P13)
    # -------------------------------------------------
    titulo_card("H4:P4", "3. MATRIZ DE MARCADORES EXACTOS (Local en filas \\ Visita en columnas)")
    pintar_card_cuerpo(8, 5, 16, 13)

    ws_dash.cell(5, 8, "L \\ V").font = F_CYAN_B
    ws_dash.cell(5, 8).fill = BG_SUBHDR
    ws_dash.cell(5, 8).alignment = Alignment(horizontal="center", vertical="center")

    for j in range(8):
        c = ws_dash.cell(5, 9 + j, j)
        c.font = F_CYAN_B
        c.fill = BG_SUBHDR
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i in range(8):
        r = 6 + i
        cr = ws_dash.cell(r, 8, i)
        cr.font = F_CYAN_B
        cr.fill = BG_SUBHDR
        cr.alignment = Alignment(horizontal="center", vertical="center")

        for j in range(8):
            col_let = get_column_letter(9 + j)
            if i == 0 and j == 0:
                f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1-$C$6*$E$6*$F$10)"
            elif i == 0 and j == 1:
                f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1+$C$6*$F$10)"
            elif i == 1 and j == 0:
                f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1+$E$6*$F$10)"
            elif i == 1 and j == 1:
                f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)*(1-$F$10)"
            else:
                f_c = f"=POISSON($H{r},$C$6,FALSE)*POISSON({col_let}$5,$E$6,FALSE)"
            c = ws_dash.cell(r, 9 + j, f_c)
            c.number_format = "0.0%"
            c.font = Font(color="F8FAFC", size=9)
            c.alignment = Alignment(horizontal="center", vertical="center")

    ws_dash.conditional_formatting.add(
        "I6:P13",
        ColorScaleRule(start_type="min", start_color="1E293B", end_type="max", end_color="059669")
    )

    # Auxiliar oculto AA6:AC69
    for k in range(64):
        i, j = k // 8, k % 8
        ref_m = f"{get_column_letter(9 + j)}{6 + i}"
        ws_dash.cell(6 + k, 27, f"={ref_m}+(64-{k})*0.0000000001")
        ws_dash.cell(6 + k, 28, f"{i}-{j}")
        ws_dash.cell(6 + k, 29, f"={ref_m}")
    for col_hid in ["AA", "AB", "AC"]:
        ws_dash.column_dimensions[col_hid].hidden = True

    # -------------------------------------------------
    # BLOQUE 4: TOP 5 MARCADORES EXACTOS (H15:P21)
    # -------------------------------------------------
    titulo_card("H15:P15", "4. TOP 5 MARCADORES MÁS PROBABLES")
    pintar_card_cuerpo(8, 16, 16, 21)

    ws_dash.cell(16, 8, "#")
    ws_dash.merge_cells("I16:J16"); ws_dash["I16"] = "Marcador"
    ws_dash.merge_cells("K16:L16"); ws_dash["K16"] = "Probabilidad"
    ws_dash.merge_cells("M16:N16"); ws_dash["M16"] = "Cuota Justa"
    ws_dash.merge_cells("O16:P16"); ws_dash["O16"] = "Resultado"
    for c_i in range(8, 17):
        c = ws_dash.cell(16, c_i)
        c.font = Font(color="38BDF8", bold=True, size=9)
        c.fill = BG_SUBHDR
        c.alignment = Alignment(horizontal="center", vertical="center")

    for rank in range(1, 6):
        r = 16 + rank
        ws_dash.cell(r, 8, f"{rank}°").font = F_MUTED
        ws_dash.cell(r, 8).alignment = Alignment(horizontal="center", vertical="center")

        ws_dash.merge_cells(f"I{r}:J{r}")
        cm = ws_dash.cell(r, 9, f"=INDEX($AB$6:$AB$69,MATCH(LARGE($AA$6:$AA$69,{rank}),$AA$6:$AA$69,0))")
        cm.font = F_CYAN_B
        cm.alignment = Alignment(horizontal="center", vertical="center")

        ws_dash.merge_cells(f"K{r}:L{r}")
        cp = ws_dash.cell(r, 11, f"=INDEX($AC$6:$AC$69,MATCH(LARGE($AA$6:$AA$69,{rank}),$AA$6:$AA$69,0))")
        cp.font = F_WHITE_B
        cp.number_format = "0.0%"
        cp.alignment = Alignment(horizontal="center", vertical="center")

        ws_dash.merge_cells(f"M{r}:N{r}")
        cc = ws_dash.cell(r, 13, f"=IF(K{r}>0,1/K{r},0)")
        cc.font = F_WHITE
        cc.number_format = "0.00"
        cc.alignment = Alignment(horizontal="center", vertical="center")

        ws_dash.merge_cells(f"O{r}:P{r}")
        cr = ws_dash.cell(
            r, 15,
            f'=IF(VALUE(LEFT(I{r},1))>VALUE(RIGHT(I{r},1)),"Gana Local",IF(VALUE(LEFT(I{r},1))<VALUE(RIGHT(I{r},1)),"Gana Visita","Empate"))'
        )
        cr.font = F_MUTED
        cr.alignment = Alignment(horizontal="center", vertical="center")

    # -------------------------------------------------
    # BLOQUE 5: FORMA RECIENTE (H23:P29)
    # -------------------------------------------------
    titulo_card("H23:P23", "5. FORMA RECIENTE (ÚLTIMOS 5 PARTIDOS EN LIGA)")
    pintar_card_cuerpo(8, 24, 16, 29)

    ws_dash.merge_cells("H24:K24"); ws_dash["H24"] = '="Local: "&B8'
    ws_dash.merge_cells("L24:P24"); ws_dash["L24"] = '="Visita: "&B10'
    for c_i in range(8, 17):
        c = ws_dash.cell(24, c_i)
        c.font = Font(color="38BDF8" if c_i < 12 else "A78BFA", bold=True, size=9)
        c.fill = BG_SUBHDR
        c.alignment = Alignment(horizontal="center", vertical="center")

    for k in range(1, 6):
        r = 24 + k
        ws_dash.row_dimensions[r].height = 20
        ws_dash.merge_cells(f"H{r}:K{r}")
        fl = (
            f'=IFERROR(INDEX(Historico_Resultados!$G$2:$G${max_fila_hist},'
            f'_xlfn.AGGREGATE(15,6,(ROW(Historico_Resultados!$A$2:$A${max_fila_hist})-1)/'
            f'((Historico_Resultados!$A$2:$A${max_fila_hist}=$B$6)*'
            f'((Historico_Resultados!$C$2:$C${max_fila_hist}=$B$8)+(Historico_Resultados!$F$2:$F${max_fila_hist}=$B$8))),{k})),"")'
        )
        cl = ws_dash.cell(r, 8, fl)
        cl.font = Font(color="E2E8F0", size=9)
        cl.alignment = Alignment(horizontal="left", indent=1, vertical="center")

        ws_dash.merge_cells(f"L{r}:P{r}")
        fv = (
            f'=IFERROR(INDEX(Historico_Resultados!$G$2:$G${max_fila_hist},'
            f'_xlfn.AGGREGATE(15,6,(ROW(Historico_Resultados!$A$2:$A${max_fila_hist})-1)/'
            f'((Historico_Resultados!$A$2:$A${max_fila_hist}=$B$6)*'
            f'((Historico_Resultados!$C$2:$C${max_fila_hist}=$B$10)+(Historico_Resultados!$F$2:$F${max_fila_hist}=$B$10))),{k})),"")'
        )
        cv = ws_dash.cell(r, 12, fv)
        cv.font = Font(color="E2E8F0", size=9)
        cv.alignment = Alignment(horizontal="left", indent=1, vertical="center")

    anchos = {
        "A": 2, "B": 29, "C": 11, "D": 11, "E": 11, "F": 11, "G": 3,
        "H": 8, "I": 9.5, "J": 9.5, "K": 9.5, "L": 9.5, "M": 9.5, "N": 9.5, "O": 9.5, "P": 9.5, "Q": 2
    }
    for col_let, w in anchos.items():
        ws_dash.column_dimensions[col_let].width = w

    wb.active = ws_dash

    try:
        wb.save(ARCHIVO_EXCEL)
        print(f"\nDashboard Dark Mode generado con éxito: {os.path.abspath(ARCHIVO_EXCEL)}")
    except PermissionError:
        respaldo = f"Modelo_Dixon_Coles_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        wb.save(respaldo)
        print(f"\nCierra '{ARCHIVO_EXCEL}' para sobrescribirlo. Se guardó copia en: {respaldo}")


# ==========================================
# EJECUCIÓN PRINCIPAL
# ==========================================
if __name__ == "__main__":
    modelos, datos_ligas = {}, {}

    for nombre, codigo in LIGAS_FOOTBALL_DATA.items():
        print(f"Entrenando {nombre}...")
        df_l = cargar_datos_football_data(codigo)
        datos_ligas[nombre] = df_l
        modelos[nombre] = entrenar_dixon_coles(df_l)

    print("Descargando fixtures europeos...")
    fixtures_fd = cargar_fixtures_football_data()

    fixtures_pitchapi = {}
    if PITCHAPI_KEY and "PEGA_AQUI" not in PITCHAPI_KEY:
        try:
            with PitchAPI(api_key=PITCHAPI_KEY) as client:
                resp_ligas = client.leagues.list()
                todas = resp_ligas.leagues if hasattr(resp_ligas, "leagues") else resp_ligas
                mapa_seasons = {l.id: l.seasons for l in todas}

                for nombre, lid in LIGAS_PITCHAPI.items():
                    temps = mapa_seasons.get(lid, [])[-2:]
                    if not temps:
                        continue
                    print(f"Entrenando {nombre} (PitchAPI {temps})...")
                    df_pa, prox_pa = cargar_datos_pitchapi(client, lid, temps)
                    if not df_pa.empty:
                        datos_ligas[nombre] = df_pa
                        modelos[nombre] = entrenar_dixon_coles(df_pa)
                        fixtures_pitchapi[nombre] = prox_pa
        except Exception as e:
            print(f"Error conectando con PitchAPI: {e}")
    else:
        print("Aviso: falta configurar PITCHAPI_KEY para cargar Chile y Holanda 2.")

    construir_excel(modelos, datos_ligas, fixtures_fd, fixtures_pitchapi)
import os
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from scipy.stats import poisson

ARCHIVO_MODELO = "Modelo_Dixon_Coles_12_Ligas.xlsx"
ARCHIVO_SALIDA_XLSX = "Top_10_Picks.xlsx"
ARCHIVO_SALIDA_TXT = "ultimo_top10.txt"
LINK_WEB = "https://tiocletus-futbol.streamlit.app/"
DIAS_ADELANTE = 7
MIN_PARTIDOS_TEMP = 8


def hoy_chile_dt():
    try:
        tz = ZoneInfo("America/Santiago")
    except Exception:
        tz = timezone(timedelta(hours=-3))
    return datetime.now(tz)


def cargar_datos_modelo():
    wb = openpyxl.load_workbook(ARCHIVO_MODELO, data_only=False)
    ws_p, ws_h, ws_f = wb["Parametros_Equipos"], wb["Historico_Resultados"], wb["Proxima_Fecha"]

    def f_opt(v):
        return float(v) if v is not None and isinstance(v, (int, float)) else None

    parametros = {}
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

    conteo_partidos = {}
    for r in range(2, ws_h.max_row + 1):
        liga, loc, vis = ws_h.cell(r, 1).value, ws_h.cell(r, 3).value, ws_h.cell(r, 6).value
        if liga and loc and vis:
            conteo_partidos[(liga, loc)] = conteo_partidos.get((liga, loc), 0) + 1
            conteo_partidos[(liga, vis)] = conteo_partidos.get((liga, vis), 0) + 1

    proximos = []
    for r in range(4, ws_f.max_row + 1):
        liga, fecha = ws_f.cell(r, 1).value, ws_f.cell(r, 2).value
        loc, vis = ws_f.cell(r, 4).value, ws_f.cell(r, 5).value
        if not (liga and loc and vis) or liga not in parametros or loc not in parametros[liga] or vis not in parametros[liga]:
            continue
        def to_f(v):
            try: return float(v) if v is not None and float(v) > 1.0 else None
            except (TypeError, ValueError): return None
        proximos.append({
            "liga": str(liga), "fecha": str(fecha)[:10], "hora": str(ws_f.cell(r, 3).value or ""),
            "local": str(loc), "visita": str(vis),
            "b1": to_f(ws_f.cell(r, 18).value), "bx": to_f(ws_f.cell(r, 19).value), "b2": to_f(ws_f.cell(r, 20).value),
        })
    return parametros, conteo_partidos, proximos


def evaluar_partido(params_liga, local, visita, max_goles=8):
    pl, pv = params_liga[local], params_liga[visita]
    lam = np.exp(pl["base"] + pl["alpha"] - pv["beta"] + pl["gamma"])
    mu = np.exp(pl["base"] + pv["alpha"] - pl["beta"])
    rho = pl["rho"]

    m = np.outer([poisson.pmf(i, lam) for i in range(max_goles + 1)],
                 [poisson.pmf(j, mu) for j in range(max_goles + 1)])
    m[0, 0] *= max(0.0, 1.0 - lam * mu * rho)
    m[0, 1] *= max(0.0, 1.0 + lam * rho)
    m[1, 0] *= max(0.0, 1.0 + mu * rho)
    m[1, 1] *= max(0.0, 1.0 - rho)
    m /= np.sum(m)

    p1, px, p2 = float(np.sum(np.tril(m, -1))), float(np.sum(np.diag(m))), float(np.sum(np.triu(m, 1)))
    o15 = float(sum(m[i, j] for i in range(9) for j in range(9) if i + j > 1.5))
    o25 = float(sum(m[i, j] for i in range(9) for j in range(9) if i + j > 2.5))
    btts = float(np.sum(m[1:, 1:]))
    idx_max = np.unravel_index(np.argmax(m), m.shape)

    mercados = [
        (f"Gana {local} (1)", p1), ("Empate (X)", px), (f"Gana {visita} (2)", p2),
        (f"{local} o Empate (1X)", p1 + px), (f"Empate o {visita} (X2)", px + p2),
        ("Más de 1.5 goles", o15), ("Más de 2.5 goles", o25),
        ("Menos de 2.5 goles", 1.0 - o25), ("Ambos Marcan (BTTS)", btts),
    ]

    cy_opciones = []
    if pl["c_base"] is not None and pv["c_base"] is not None:
        ct = float(np.exp(pl["c_base"] + pl["c_alpha"] - pv["c_beta"] + pl["c_gamma"]) +
                   np.exp(pl["c_base"] + pv["c_alpha"] - pl["c_beta"]))
        cy_opciones.extend([
            ("Más de 8.5 Córners", float(1 - poisson.cdf(8, ct)), ct),
            ("Más de 9.5 Córners", float(1 - poisson.cdf(9, ct)), ct),
        ])
    if pl["y_base"] is not None and pv["y_base"] is not None:
        yt = float(np.exp(pl["y_base"] + pl["y_alpha"] - pv["y_beta"] + pl["y_gamma"]) +
                   np.exp(pl["y_base"] + pv["y_alpha"] - pl["y_beta"]))
        cy_opciones.extend([
            ("Más de 3.5 Amarillas", float(1 - poisson.cdf(3, yt)), yt),
            ("Más de 4.5 Amarillas", float(1 - poisson.cdf(4, yt)), yt),
        ])

    return {
        "lam": float(lam), "mu": float(mu), "p1": p1, "px": px, "p2": p2,
        "mercados": mercados, "marcador_top": f"{idx_max[0]}-{idx_max[1]} ({m[idx_max]*100:.1f}%)",
        "cy_opciones": cy_opciones,
    }


def filtrar_ventana_fechas(proximos):
    ahora_cl = hoy_chile_dt().date()
    hoy = ahora_cl.strftime("%Y-%m-%d")
    limite = (ahora_cl + timedelta(days=DIAS_ADELANTE)).strftime("%Y-%m-%d")
    v = [p for p in proximos if hoy <= p["fecha"] <= limite]
    if v: return v, f"Próximos {DIAS_ADELANTE} días ({hoy} a {limite})"
    f = [p for p in proximos if p["fecha"] >= hoy]
    return (f, "Próximos partidos disponibles") if f else (proximos, "Partidos cargados")


def construir_rankings(parametros, conteo_partidos, proximos):
    candidatos, nota_ventana = filtrar_ventana_fechas(proximos)
    ranking_solidos, ranking_valor, ranking_cy = [], [], []

    for p in candidatos:
        liga, loc, vis = p["liga"], p["local"], p["visita"]
        muestra_ok = min(conteo_partidos.get((liga, loc), 0), conteo_partidos.get((liga, vis), 0)) >= MIN_PARTIDOS_TEMP
        ev = evaluar_partido(parametros[liga], loc, vis)

        en_rango = sorted([(n, pr) for n, pr in ev["mercados"] if 0.60 <= pr <= 0.88], key=lambda x: x[1], reverse=True)
        pick_nom, pick_prob = en_rango[0] if en_rango else sorted(ev["mercados"], key=lambda x: x[1], reverse=True)[0]

        ranking_solidos.append({
            "fecha": p["fecha"], "hora": p["hora"], "liga": liga, "local": loc, "visita": vis,
            "xg": f"{ev['lam']:.2f} - {ev['mu']:.2f}", "pick": pick_nom, "prob": pick_prob,
            "cuota_justa": 1.0 / pick_prob, "marcador_top": ev["marcador_top"],
            "alerta": "" if muestra_ok else "Pocos datos",
        })

        if muestra_ok:
            for nom_v, pr_v, cb in [(f"Gana {loc} (1)", ev["p1"], p["b1"]), ("Empate (X)", ev["px"], p["bx"]), (f"Gana {vis} (2)", ev["p2"], p["b2"])]:
                if cb and 1.35 <= cb <= 4.50 and (pr_v * cb - 1.0) >= 0.03:
                    ranking_valor.append({
                        "fecha": p["fecha"], "hora": p["hora"], "liga": liga, "local": loc, "visita": vis,
                        "xg": f"{ev['lam']:.2f} - {ev['mu']:.2f}", "pick": nom_v, "prob": pr_v,
                        "cuota_justa": 1.0 / pr_v, "cuota_b365": cb, "edge": pr_v * cb - 1.0,
                    })
                    break

            if ev["cy_opciones"]:
                cy_en_rango = sorted([(n, pr, esp) for n, pr, esp in ev["cy_opciones"] if 0.62 <= pr <= 0.86], key=lambda x: x[1], reverse=True)
                if cy_en_rango:
                    cy_n, cy_pr, cy_esp = cy_en_rango[0]
                    ranking_cy.append({
                        "fecha": p["fecha"], "liga": liga, "local": loc, "visita": vis,
                        "pick": cy_n, "esperado": round(cy_esp, 1), "prob": cy_pr, "cuota_justa": 1.0 / cy_pr
                    })

    ranking_solidos.sort(key=lambda x: (x["alerta"] == "", x["prob"]), reverse=True)
    ranking_valor.sort(key=lambda x: x["edge"], reverse=True)
    ranking_cy.sort(key=lambda x: x["prob"], reverse=True)
    return ranking_solidos[:10], ranking_valor[:10], ranking_cy[:5], nota_ventana


def guardar_excel_top10(top_sol, top_val, top_cy, nota_ventana):
    wb = openpyxl.Workbook()
    ahora = hoy_chile_dt().strftime("%Y-%m-%d %H:%M")

    def prep_sheet(ws, titulo, hdr, color_bg):
        ws["A1"] = titulo
        ws["A1"].font = Font(bold=True, size=12, color=color_bg)
        ws.append([]); ws.append(hdr)
        fill = PatternFill("solid", start_color=color_bg, end_color=color_bg)
        for c_i in range(1, len(hdr) + 1):
            c = ws.cell(3, c_i); c.fill = fill; c.font = Font(bold=True, color="FFFFFF"); c.alignment = Alignment(horizontal="center")

    ws1 = wb.active; ws1.title = "Top_10_Solidos"
    prep_sheet(ws1, f"TOP 10 MÁS SÓLIDOS ({nota_ventana}) | {ahora}",
               ["#", "Fecha", "Hora", "Liga", "Local", "Visita", "xG (L-V)", "Pick Recomendado", "Probabilidad", "Cuota Justa", "Marcador Top", "Nota"], "1F4E78")
    for i, it in enumerate(top_sol, 1):
        ws1.append([i, it["fecha"], it["hora"], it["liga"], it["local"], it["visita"], it["xg"], it["pick"], it["prob"], it["cuota_justa"], it["marcador_top"], it["alerta"]])
        ws1.cell(3 + i, 9).number_format = "0.0%"; ws1.cell(3 + i, 10).number_format = "0.00"

    ws2 = wb.create_sheet("Top_10_Valor_B365")
    prep_sheet(ws2, f"TOP 10 VALUE BETS vs BET365 ({nota_ventana}) | {ahora}",
               ["#", "Fecha", "Hora", "Liga", "Local", "Visita", "xG (L-V)", "Pick de Valor", "Prob. Modelo", "Cuota Justa", "Cuota B365", "Valor (Edge)"], "065F46")
    for i, it in enumerate(top_val, 1):
        ws2.append([i, it["fecha"], it["hora"], it["liga"], it["local"], it["visita"], it["xg"], it["pick"], it["prob"], it["cuota_justa"], it["cuota_b365"], it["edge"]])
        ws2.cell(3 + i, 9).number_format = "0.0%"; ws2.cell(3 + i, 10).number_format = "0.00"; ws2.cell(3 + i, 11).number_format = "0.00"; ws2.cell(3 + i, 12).number_format = "+0.0%"

    ws3 = wb.create_sheet("Top_5_Corners_Tarjetas")
    prep_sheet(ws3, f"TOP 5 CÓRNERS Y TARJETAS AMARILLAS ({nota_ventana}) | {ahora}",
               ["#", "Fecha", "Liga", "Local", "Visita", "Mercado", "Esperado", "Probabilidad", "Cuota Justa"], "312E81")
    for i, it in enumerate(top_cy, 1):
        ws3.append([i, it["fecha"], it["liga"], it["local"], it["visita"], it["pick"], it["esperado"], it["prob"], it["cuota_justa"]])
        ws3.cell(3 + i, 8).number_format = "0.0%"; ws3.cell(3 + i, 9).number_format = "0.00"

    for ws in (ws1, ws2, ws3):
        for col in ws.columns:
            let = get_column_letter(col[0].column)
            ancho = max(len(str(c.value or "")) for c in col if not str(c.value or "").startswith("TOP"))
            ws.column_dimensions[let].width = max(10, min(ancho + 4, 28))
    wb.save(ARCHIVO_SALIDA_XLSX)


def generar_texto_resumen(top_sol, top_val, top_cy, nota_ventana):
    lineas = [f"🐶📊 *LOS PICKS DEL TIOCLETUS - TOP AUTOMÁTICO*", f"🗓 {nota_ventana}\n"]
    lineas.append("🔥 *TOP 10 MÁS SÓLIDOS:*")
    for i, it in enumerate(top_sol, 1):
        lineas.append(f"{i}. *{it['local']} vs {it['visita']}* ({it['liga']} · {it['fecha']})\n   ✅ {it['pick']} — *{it['prob']*100:.1f}%* (Justa: {it['cuota_justa']:.2f})")

    if top_cy:
        lineas.append("\n🚩🟨 *TOP 5 CÓRNERS Y TARJETAS:*")
        for i, it in enumerate(top_cy, 1):
            lineas.append(f"{i}. *{it['local']} vs {it['visita']}* ({it['fecha']})\n   📌 {it['pick']} — *{it['prob']*100:.1f}%* (Esp: {it['esperado']} | Justa: {it['cuota_justa']:.2f})")

    if top_val:
        lineas.append("\n💎 *TOP VALUE BETS (vs Bet365):*")
        for i, it in enumerate(top_val, 1):
            lineas.append(f"{i}. *{it['local']} vs {it['visita']}* ({it['fecha']})\n   💰 {it['pick']} @ *{it['cuota_b365']:.2f}* (Justa: {it['cuota_justa']:.2f} | Valor: *+{it['edge']*100:.1f}%*)")

    lineas.append(f"\n💻 Simulador y Track Record ROI en vivo:\n{LINK_WEB}")
    texto = "\n".join(lineas)
    with open(ARCHIVO_SALIDA_TXT, "w", encoding="utf-8") as f:
        f.write(texto)
    return texto


if __name__ == "__main__":
    if os.path.exists(ARCHIVO_MODELO):
        parametros, conteo, proximos = cargar_datos_modelo()
        top_sol, top_val, top_cy, nota = construir_rankings(parametros, conteo, proximos)
        guardar_excel_top10(top_sol, top_val, top_cy, nota)
        resumen = generar_texto_resumen(top_sol, top_val, top_cy, nota)
        print("\n" + resumen.replace("*", ""))
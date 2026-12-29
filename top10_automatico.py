import os
from datetime import datetime, timedelta
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from scipy.stats import poisson

ARCHIVO_MODELO = "Modelo_Dixon_Coles_12_Ligas.xlsx"
ARCHIVO_SALIDA_XLSX = "Top_10_Picks.xlsx"
ARCHIVO_SALIDA_TXT = "ultimo_top10.txt"
DIAS_ADELANTE = 7
MIN_PARTIDOS_TEMP = 8  # Mínimo de partidos en la temporada para confiar en Value Bets


def cargar_datos_modelo():
    wb = openpyxl.load_workbook(ARCHIVO_MODELO, data_only=False)
    ws_p = wb["Parametros_Equipos"]
    ws_h = wb["Historico_Resultados"]
    ws_f = wb["Proxima_Fecha"]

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
            }

    conteo_partidos = {}
    for r in range(2, ws_h.max_row + 1):
        liga = ws_h.cell(r, 1).value
        loc = ws_h.cell(r, 3).value
        vis = ws_h.cell(r, 6).value
        if not liga or not loc or not vis:
            continue
        conteo_partidos[(liga, loc)] = conteo_partidos.get((liga, loc), 0) + 1
        conteo_partidos[(liga, vis)] = conteo_partidos.get((liga, vis), 0) + 1

    proximos = []
    for r in range(4, ws_f.max_row + 1):
        liga = ws_f.cell(r, 1).value
        fecha = ws_f.cell(r, 2).value
        hora = ws_f.cell(r, 3).value or ""
        loc = ws_f.cell(r, 4).value
        vis = ws_f.cell(r, 5).value
        if not (liga and loc and vis):
            continue
        if liga not in parametros or loc not in parametros[liga] or vis not in parametros[liga]:
            continue

        def to_float(v):
            try:
                return float(v) if v is not None and float(v) > 1.0 else None
            except (TypeError, ValueError):
                return None

        proximos.append({
            "liga": str(liga),
            "fecha": str(fecha)[:10],
            "hora": str(hora),
            "local": str(loc),
            "visita": str(vis),
            "b1": to_float(ws_f.cell(r, 18).value),
            "bx": to_float(ws_f.cell(r, 19).value),
            "b2": to_float(ws_f.cell(r, 20).value),
        })

    return parametros, conteo_partidos, proximos


def evaluar_partido(params_liga, local, visita, max_goles=8):
    pl, pv = params_liga[local], params_liga[visita]
    lam = np.exp(pl["base"] + pl["alpha"] - pv["beta"] + pl["gamma"])
    mu = np.exp(pl["base"] + pv["alpha"] - pl["beta"])
    rho = pl["rho"]

    m = np.outer(
        [poisson.pmf(i, lam) for i in range(max_goles + 1)],
        [poisson.pmf(j, mu) for j in range(max_goles + 1)],
    )
    m[0, 0] *= max(0.0, 1.0 - lam * mu * rho)
    m[0, 1] *= max(0.0, 1.0 + lam * rho)
    m[1, 0] *= max(0.0, 1.0 + mu * rho)
    m[1, 1] *= max(0.0, 1.0 - rho)
    m /= np.sum(m)

    p1 = float(np.sum(np.tril(m, -1)))
    px = float(np.sum(np.diag(m)))
    p2 = float(np.sum(np.triu(m, 1)))
    o15 = float(sum(m[i, j] for i in range(max_goles + 1) for j in range(max_goles + 1) if i + j > 1.5))
    o25 = float(sum(m[i, j] for i in range(max_goles + 1) for j in range(max_goles + 1) if i + j > 2.5))
    u25 = 1.0 - o25
    btts = float(np.sum(m[1:, 1:]))

    idx_max = np.unravel_index(np.argmax(m), m.shape)
    marcador_top = f"{idx_max[0]}-{idx_max[1]} ({m[idx_max]*100:.1f}%)"

    mercados = [
        (f"Gana {local} (1)", p1),
        ("Empate (X)", px),
        (f"Gana {visita} (2)", p2),
        (f"{local} o Empate (1X)", p1 + px),
        (f"Empate o {visita} (X2)", px + p2),
        ("Más de 1.5 goles", o15),
        ("Más de 2.5 goles", o25),
        ("Menos de 2.5 goles", u25),
        ("Ambos Marcan (BTTS)", btts),
    ]

    return {
        "lam": float(lam),
        "mu": float(mu),
        "p1": p1,
        "px": px,
        "p2": p2,
        "mercados": mercados,
        "marcador_top": marcador_top,
    }


def filtrar_ventana_fechas(proximos):
    hoy = datetime.now().strftime("%Y-%m-%d")
    limite = (datetime.now() + timedelta(days=DIAS_ADELANTE)).strftime("%Y-%m-%d")

    ventana = [p for p in proximos if hoy <= p["fecha"] <= limite]
    if ventana:
        return ventana, f"Próximos {DIAS_ADELANTE} días ({hoy} a {limite})"

    futuros = [p for p in proximos if p["fecha"] >= hoy]
    if futuros:
        return futuros, "Próximos partidos disponibles"

    return proximos, "Partidos cargados en Proxima_Fecha"


def construir_rankings(parametros, conteo_partidos, proximos):
    candidatos, nota_ventana = filtrar_ventana_fechas(proximos)
    ranking_solidos = []
    ranking_valor = []

    for p in candidatos:
        liga, loc, vis = p["liga"], p["local"], p["visita"]
        pj_loc = conteo_partidos.get((liga, loc), 0)
        pj_vis = conteo_partidos.get((liga, vis), 0)
        muestra_ok = min(pj_loc, pj_vis) >= MIN_PARTIDOS_TEMP

        ev = evaluar_partido(parametros[liga], loc, vis)

        # 1) Mejor pick sólido en rango útil (60% a 88%, cuota justa 1.14 a 1.67)
        en_rango = [(nom, pr) for nom, pr in ev["mercados"] if 0.60 <= pr <= 0.88]
        if en_rango:
            en_rango.sort(key=lambda x: x[1], reverse=True)
            pick_nom, pick_prob = en_rango[0]
        else:
            ordenados = sorted(ev["mercados"], key=lambda x: x[1], reverse=True)
            pick_nom, pick_prob = ordenados[0]

        ranking_solidos.append({
            "fecha": p["fecha"],
            "hora": p["hora"],
            "liga": liga,
            "local": loc,
            "visita": vis,
            "xg": f"{ev['lam']:.2f} - {ev['mu']:.2f}",
            "pick": pick_nom,
            "prob": pick_prob,
            "cuota_justa": 1.0 / pick_prob,
            "marcador_top": ev["marcador_top"],
            "alerta": "" if muestra_ok else "Pocos datos",
        })

        # 2) Mejor Value Bet 1X2 vs Bet365 (exige muestra >= MIN_PARTIDOS_TEMP)
        if muestra_ok:
            opciones_b365 = [
                (f"Gana {loc} (1)", ev["p1"], p["b1"]),
                ("Empate (X)", ev["px"], p["bx"]),
                (f"Gana {vis} (2)", ev["p2"], p["b2"]),
            ]
            mejores_edge = []
            for nom_v, pr_v, cuota_b in opciones_b365:
                if cuota_b and 1.35 <= cuota_b <= 4.50:
                    edge = pr_v * cuota_b - 1.0
                    if edge >= 0.03:  # Mínimo +3% de ventaja matemática
                        mejores_edge.append((nom_v, pr_v, cuota_b, edge))

            if mejores_edge:
                mejores_edge.sort(key=lambda x: x[3], reverse=True)
                v_nom, v_prob, v_cuota, v_edge = mejores_edge[0]
                ranking_valor.append({
                    "fecha": p["fecha"],
                    "hora": p["hora"],
                    "liga": liga,
                    "local": loc,
                    "visita": vis,
                    "xg": f"{ev['lam']:.2f} - {ev['mu']:.2f}",
                    "pick": v_nom,
                    "prob": v_prob,
                    "cuota_justa": 1.0 / v_prob,
                    "cuota_b365": v_cuota,
                    "edge": v_edge,
                })

    # Priorizar partidos con muestra suficiente en Top Sólidos
    ranking_solidos.sort(key=lambda x: (x["alerta"] == "", x["prob"]), reverse=True)
    ranking_valor.sort(key=lambda x: x["edge"], reverse=True)

    return ranking_solidos[:10], ranking_valor[:10], nota_ventana


def guardar_excel_top10(top_solidos, top_valor, nota_ventana):
    wb = openpyxl.Workbook()
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M")

    # Hoja 1: Top 10 Sólidos
    ws1 = wb.active
    ws1.title = "Top_10_Solidos"
    ws1["A1"] = f"TOP 10 MÁS SÓLIDOS - LOS PICKS DEL TIOCLETUS ({nota_ventana}) | {ahora}"
    ws1["A1"].font = Font(bold=True, size=12, color="1F4E78")

    hdr1 = ["#", "Fecha", "Hora", "Liga", "Local", "Visita", "xG (L-V)", "Pick Recomendado", "Probabilidad", "Cuota Justa", "Marcador Top", "Nota"]
    ws1.append([])
    ws1.append(hdr1)
    fill_h = PatternFill("solid", start_color="1F4E78", end_color="1F4E78")
    for c_i in range(1, len(hdr1) + 1):
        c = ws1.cell(3, c_i)
        c.fill = fill_h
        c.font = Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i, it in enumerate(top_solidos, 1):
        r = 3 + i
        ws1.append([
            i, it["fecha"], it["hora"], it["liga"], it["local"], it["visita"],
            it["xg"], it["pick"], it["prob"], it["cuota_justa"], it["marcador_top"], it["alerta"]
        ])
        ws1.cell(r, 9).number_format = "0.0%"
        ws1.cell(r, 10).number_format = "0.00"

    # Hoja 2: Top 10 Value Bets
    ws2 = wb.create_sheet("Top_10_Valor_B365")
    ws2["A1"] = f"TOP 10 VALUE BETS vs BET365 ({nota_ventana}) | {ahora}"
    ws2["A1"].font = Font(bold=True, size=12, color="065F46")

    hdr2 = ["#", "Fecha", "Hora", "Liga", "Local", "Visita", "xG (L-V)", "Pick de Valor", "Prob. Modelo", "Cuota Justa", "Cuota B365", "Valor (Edge)"]
    ws2.append([])
    ws2.append(hdr2)
    fill_v = PatternFill("solid", start_color="065F46", end_color="065F46")
    for c_i in range(1, len(hdr2) + 1):
        c = ws2.cell(3, c_i)
        c.fill = fill_v
        c.font = Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i, it in enumerate(top_valor, 1):
        r = 3 + i
        ws2.append([
            i, it["fecha"], it["hora"], it["liga"], it["local"], it["visita"],
            it["xg"], it["pick"], it["prob"], it["cuota_justa"], it["cuota_b365"], it["edge"]
        ])
        ws2.cell(r, 9).number_format = "0.0%"
        ws2.cell(r, 10).number_format = "0.00"
        ws2.cell(r, 11).number_format = "0.00"
        ws2.cell(r, 12).number_format = "+0.0%"

    for ws in (ws1, ws2):
        for col in ws.columns:
            let = get_column_letter(col[0].column)
            ancho = max(len(str(c.value or "")) for c in col if not str(c.value or "").startswith("TOP 10"))
            ws.column_dimensions[let].width = max(10, min(ancho + 4, 28))

    wb.save(ARCHIVO_SALIDA_XLSX)


def generar_texto_resumen(top_solidos, top_valor, nota_ventana):
    lineas = [f"🐶📊 *LOS PICKS DEL TIOCLETUS - TOP 10 AUTOMÁTICO*", f"🗓 {nota_ventana}\n"]

    lineas.append("🔥 *TOP 10 MÁS SÓLIDOS (Alta Probabilidad):*")
    if not top_solidos:
        lineas.append("No hay partidos próximos cargados. Ejecuta actualizar_modelo.py.")
    for i, it in enumerate(top_solidos, 1):
        lineas.append(
            f"{i}. *{it['local']} vs {it['visita']}* ({it['liga']} · {it['fecha']})\n"
            f"   ✅ {it['pick']} — *{it['prob']*100:.1f}%* (C. Justa: {it['cuota_justa']:.2f})"
        )

    if top_valor:
        lineas.append("\n💎 *TOP VALUE BETS (Ventaja vs Bet365):*")
        for i, it in enumerate(top_valor, 1):
            lineas.append(
                f"{i}. *{it['local']} vs {it['visita']}* ({it['fecha']})\n"
                f"   💰 {it['pick']} @ *{it['cuota_b365']:.2f}* (Justa: {it['cuota_justa']:.2f} | Valor: *+{it['edge']*100:.1f}%*)"
            )

    texto = "\n".join(lineas)
    with open(ARCHIVO_SALIDA_TXT, "w", encoding="utf-8") as f:
        f.write(texto)
    return texto


if __name__ == "__main__":
    if not os.path.exists(ARCHIVO_MODELO):
        print(f"No encontré '{ARCHIVO_MODELO}'. Ejecuta primero 'python actualizar_modelo.py'.")
    else:
        parametros, conteo, proximos = cargar_datos_modelo()
        top_sol, top_val, nota = construir_rankings(parametros, conteo, proximos)
        guardar_excel_top10(top_sol, top_val, nota)
        resumen = generar_texto_resumen(top_sol, top_val, nota)

        print("\n" + resumen.replace("*", ""))
        print(f"\nExcel generado: {os.path.abspath(ARCHIVO_SALIDA_XLSX)}")
        print(f"Texto para Telegram guardado en: {os.path.abspath(ARCHIVO_SALIDA_TXT)}")
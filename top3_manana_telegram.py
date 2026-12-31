import os
import csv
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo
import requests
import numpy as np
import openpyxl
from scipy.stats import poisson

ARCHIVO_MODELO = "Modelo_Dixon_Coles_12_Ligas.xlsx"
ARCHIVO_HISTORIAL = "historial_picks.csv"
TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "")
CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "")
LINK_WEB = "https://tiocletus-modelo-chrqtka9darqnobcf2tswz.streamlit.app/"
MIN_PARTIDOS_TEMP = 8


def obtener_fecha_manana_chile():
    try:
        tz_cl = ZoneInfo("America/Santiago")
    except Exception:
        tz_cl = timezone(timedelta(hours=-3))
    ahora_cl = datetime.now(tz_cl)
    manana_cl = ahora_cl.date() + timedelta(days=1)
    return manana_cl.strftime("%Y-%m-%d"), manana_cl.strftime("%d/%m/%Y")


def cargar_datos():
    wb = openpyxl.load_workbook(ARCHIVO_MODELO, data_only=False)
    ws_p, ws_h, ws_f = wb["Parametros_Equipos"], wb["Historico_Resultados"], wb["Proxima_Fecha"]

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

    conteo = {}
    for r in range(2, ws_h.max_row + 1):
        liga, loc, vis = ws_h.cell(r, 1).value, ws_h.cell(r, 3).value, ws_h.cell(r, 6).value
        if liga and loc and vis:
            conteo[(liga, loc)] = conteo.get((liga, loc), 0) + 1
            conteo[(liga, vis)] = conteo.get((liga, vis), 0) + 1

    proximos = []
    for r in range(4, ws_f.max_row + 1):
        liga = ws_f.cell(r, 1).value
        fecha = ws_f.cell(r, 2).value
        hora = ws_f.cell(r, 3).value or ""
        loc = ws_f.cell(r, 4).value
        vis = ws_f.cell(r, 5).value
        if liga and loc and vis and liga in parametros and loc in parametros[liga] and vis in parametros[liga]:
            proximos.append({
                "liga": str(liga),
                "fecha": str(fecha)[:10],
                "hora": str(hora),
                "local": str(loc),
                "visita": str(vis),
            })
    return parametros, conteo, proximos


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

    p1, px, p2 = float(np.sum(np.tril(m, -1))), float(np.sum(np.diag(m))), float(np.sum(np.triu(m, 1)))
    o15 = float(sum(m[i, j] for i in range(9) for j in range(9) if i + j > 1.5))
    o25 = float(sum(m[i, j] for i in range(9) for j in range(9) if i + j > 2.5))
    btts = float(np.sum(m[1:, 1:]))
    idx_max = np.unravel_index(np.argmax(m), m.shape)

    mercados = [
        (f"Gana {local} (1)", p1),
        (f"Gana {visita} (2)", p2),
        (f"{local} o Empate (1X)", p1 + px),
        (f"Empate o {visita} (X2)", px + p2),
        ("Más de 1.5 goles", o15),
        ("Más de 2.5 goles", o25),
        ("Menos de 2.5 goles", 1.0 - o25),
        ("Ambos Marcan (BTTS)", btts),
    ]
    en_rango = sorted([(n, pr) for n, pr in mercados if 0.62 <= pr <= 0.86], key=lambda x: x[1], reverse=True)
    pick_nom, pick_prob = en_rango[0] if en_rango else sorted(mercados, key=lambda x: x[1], reverse=True)[0]

    return {
        "lam": float(lam),
        "mu": float(mu),
        "pick": pick_nom,
        "prob": pick_prob,
        "cuota_justa": 1.0 / pick_prob,
        "marcador": f"{idx_max[0]}-{idx_max[1]} ({m[idx_max]*100:.1f}%)",
    }


def registrar_picks_pendientes(top3, fecha_iso):
    encabezados = ["Fecha", "Liga", "Partido", "Pick", "Prob_Modelo", "Cuota", "Stake", "Resultado"]
    existentes = set()
    archivo_existe = os.path.exists(ARCHIVO_HISTORIAL)

    if archivo_existe:
        with open(ARCHIVO_HISTORIAL, "r", encoding="utf-8", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                existentes.add((row.get("Fecha", "").strip(), row.get("Partido", "").strip()))

    agregados = 0
    with open(ARCHIVO_HISTORIAL, "a", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        if not archivo_existe:
            writer.writerow(encabezados)
        for it in top3:
            partido = f"{it['local']} vs {it['visita']}"
            if (fecha_iso, partido) in existentes:
                continue
            pick_limpio = it["pick"].replace(",", ".")
            writer.writerow([
                fecha_iso,
                it["liga"],
                partido,
                pick_limpio,
                round(it["prob"] * 100, 1),
                round(it["cuota_justa"], 2),
                1.0,
                "PEND",
            ])
            existentes.add((fecha_iso, partido))
            agregados += 1
    print(f"Historial ROI actualizado: {agregados} pick(s) nuevos anotados como PEND.")


def enviar_telegram(texto):
    url = f"https://api.telegram.org/bot{TOKEN}/sendMessage"
    for modo in ("Markdown", None):
        payload = {"chat_id": CHAT_ID, "text": texto}
        if modo:
            payload["parse_mode"] = modo
        r = requests.post(url, json=payload, timeout=15)
        if r.status_code == 200:
            return True
    print("Error Telegram:", r.text)
    return False


if __name__ == "__main__":
    manana_iso, manana_txt = obtener_fecha_manana_chile()
    parametros, conteo, proximos = cargar_datos()

    candidatos = [p for p in proximos if p["fecha"] == manana_iso]
    if not candidatos:
        print(f"No hay partidos cargados para mañana ({manana_iso}). No se envió mensaje.")
        exit(0)

    evaluados = []
    for p in candidatos:
        muestra_ok = min(conteo.get((p["liga"], p["local"]), 0), conteo.get((p["liga"], p["visita"]), 0)) >= MIN_PARTIDOS_TEMP
        ev = evaluar_partido(parametros[p["liga"]], p["local"], p["visita"])
        evaluados.append({**p, **ev, "muestra_ok": muestra_ok})

    evaluados.sort(key=lambda x: (x["muestra_ok"], x["prob"]), reverse=True)
    top3 = evaluados[:3]

    # Registrar automáticamente en historial_picks.csv como PEND
    registrar_picks_pendientes(top3, manana_iso)

    lineas = [
        f"🐶🌙 *ADELANTO DEL TÍO CLETUS: TOP 3 PARA MAÑANA ({manana_txt})*",
        "Filtrados con el modelo Dixon-Coles tras el cierre de hoy:\n",
    ]
    for i, it in enumerate(top3, 1):
        hora_txt = f" · {it['hora']}" if it["hora"] else ""
        lineas.append(
            f"{i}️⃣ *{it['local']} vs {it['visita']}* ({it['liga']}{hora_txt})\n"
            f"   🔥 Pick: *{it['pick']}* — *{it['prob']*100:.1f}%* (Cuota justa: {it['cuota_justa']:.2f})\n"
            f"   📊 xG: {it['lam']:.2f}-{it['mu']:.2f} | Marcador Top: {it['marcador']}\n"
        )

    lineas.append(f"💻 Simulador + Track Record ROI en la web:\n{LINK_WEB}")
    mensaje = "\n".join(lineas)
    print(mensaje.replace("*", ""))

    if TOKEN and CHAT_ID:
        if enviar_telegram(mensaje):
            print("\nTop 3 para mañana enviado a Telegram con éxito!")
    else:
        print("\nFalta TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID.")
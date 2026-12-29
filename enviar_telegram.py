import os
import requests

TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "9108575096:AAFE1-mtJM_qPm6x1SwiHvtvL65GCuyky1c")
CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "AUTO")  # Déjalo en "-5171647136" primero para detectarlo
ARCHIVO_TXT = "ultimo_top10.txt"
ARCHIVO_XLSX = "Top_10_Picks.xlsx"
ENVIAR_EXCEL = True  # Cambia a False si solo quieres el mensaje de texto


def detectar_chat_id(token):
    url = f"https://api.telegram.org/bot{token}/getUpdates"
    r = requests.get(url, timeout=10).json()
    if not r.get("ok"):
        raise RuntimeError(f"Error con el Token: {r}")

    chats = {}
    for upd in r.get("result", []):
        msg = upd.get("message") or upd.get("channel_post") or upd.get("my_chat_member", {}).get("chat")
        if not msg:
            continue
        chat = msg.get("chat", msg)
        cid = chat.get("id")
        nombre = chat.get("title") or chat.get("first_name") or chat.get("username") or str(cid)
        tipo = chat.get("type", "")
        if cid:
            chats[cid] = f"{nombre} ({tipo})"
    return chats


def enviar_mensaje(token, chat_id, texto):
    url = f"https://api.telegram.org/bot{token}/sendMessage"
    for modo in ("Markdown", None):
        payload = {"chat_id": chat_id, "text": texto[:4090]}
        if modo:
            payload["parse_mode"] = modo
        r = requests.post(url, json=payload, timeout=15)
        if r.status_code == 200:
            return True
    print("Error enviando mensaje:", r.text)
    return False


def enviar_documento(token, chat_id, ruta_archivo):
    url = f"https://api.telegram.org/bot{token}/sendDocument"
    with open(ruta_archivo, "rb") as f:
        r = requests.post(url, data={"chat_id": chat_id}, files={"document": f}, timeout=20)
    return r.status_code == 200


if __name__ == "__main__":
    if "PEGA_AQUI" in TOKEN:
        print("Primero pega el Token que te dio @BotFather dentro de enviar_telegram.py.")
        exit()

    chat_destino = CHAT_ID
    if chat_destino == "AUTO":
        chats = detectar_chat_id(TOKEN)
        if not chats:
            print("No encontré mensajes recientes. Ve a Telegram, mándale 'Hola' a tu bot (o al canal donde es admin) y vuelve a correr este script.")
            exit()
        print("\nChats detectados:")
        lista = list(chats.items())
        for i, (cid, desc) in enumerate(lista, 1):
            print(f"  {i}. {desc} -> CHAT_ID: {cid}")
        elegido = lista[0][0] if len(lista) == 1 else lista[int(input("\nElige número de chat: ")) - 1][0]
        chat_destino = str(elegido)
        print(f"\nTip: Para que no vuelva a preguntar en modo automático, reemplaza 'AUTO' por '{chat_destino}' en la línea 5 de enviar_telegram.py.")

    if not os.path.exists(ARCHIVO_TXT):
        print(f"No encontré '{ARCHIVO_TXT}'. Ejecuta primero 'python top10_automatico.py'.")
        exit()

    with open(ARCHIVO_TXT, "r", encoding="utf-8") as f:
        texto = f.read()

    if enviar_mensaje(TOKEN, chat_destino, texto):
        print("Top 10 enviado a Telegram con éxito!")
    if ENVIAR_EXCEL and os.path.exists(ARCHIVO_XLSX):
        if enviar_documento(TOKEN, chat_destino, ARCHIVO_XLSX):
            print("Archivo Top_10_Picks.xlsx enviado a Telegram!")
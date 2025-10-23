import requests
import pandas as pd
from datetime import datetime
import os


# ----------------------------
# API-Key und URL
# ----------------------------
API_KEY = "db37c696e3072f4739dee40763ae5d48"
URL = "https://agsi.gie.eu/api?country=DE&limit=5"
headers = {"x-key": API_KEY}


# ----------------------------
# Speicherort Excel
# ----------------------------
base_path = "/content/drive/MyDrive/Gasspeicherstände"
os.makedirs(base_path, exist_ok=True)
file_path = os.path.join(base_path, "gasspeicher.xlsx")


# ----------------------------
# Telegram
# ----------------------------
BOT_TOKEN = "8489455973:AAEugJnykTagyAzZqfZQfcTppt7hZarRcrc"
CHAT_ID = "1036934477"


# ----------------------------
# Daten abrufen
# ----------------------------
def get_storage_data():
    try:
        r = requests.get(URL, headers=headers, timeout=15)
        r.raise_for_status()
        data = r.json()
        latest = data["data"][-1]
        injection = float(latest["injection"])
        withdrawal = float(latest["withdrawal"])
        record = {
            "Datum": latest["gasDayStart"],
            "Füllstand (%)": float(latest["full"]),
            "Füllmenge (TWh)": float(latest["gasInStorage"]),
            "Einspeicherung (GWh)": injection,
            "Ausspeicherung (GWh)": withdrawal,
            "Delta (GWh)": injection - withdrawal,
            "Aktualisiert": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        return record
    except Exception as e:
        print("❌ Fehler beim Abrufen der Gasspeicherdaten:", e)
        return None


# ----------------------------
# Daten in Excel speichern
# ----------------------------
def save_to_excel(record):
    df_new = pd.DataFrame([record])
    if os.path.exists(file_path):
        df = pd.read_excel(file_path)
        if record["Datum"] in df["Datum"].values:
            print("ℹ️ Eintrag für dieses Datum existiert bereits")
            return
        df = pd.concat([df, df_new], ignore_index=True)
    else:
        df = df_new
    df.to_excel(file_path, index=False)
    print(f"✅ Daten in {file_path} gespeichert")


# ----------------------------
# Telegram senden mit Debug
# ----------------------------
def send_telegram_message(record):
    try:
        msg = (
            f"🇩🇪 Gasspeicherstand Deutschland\n\n"
            f"Datum: {record['Datum']}\n"
            f"Füllstand: {record['Füllstand (%)']:.2f}%\n"
            f"Füllmenge: {record['Füllmenge (TWh)']:.2f} TWh\n"
            f"Einspeisung: {record['Einspeicherung (GWh)']:.2f} GWh\n"
            f"Ausspeisung: {record['Ausspeicherung (GWh)']:.2f} GWh\n"
            f"Delta: {record['Delta (GWh)']:.2f} GWh\n"
        )
        url = f"https://api.telegram.org/bot{BOT_TOKEN}/sendMessage"
        params = {"chat_id": CHAT_ID, "text": msg}
        resp = requests.get(url, params=params)
        print("Telegram Status Code:", resp.status_code)
        print("Telegram Response:", resp.text)
        if resp.status_code == 200:
            print("✅ Telegram-Nachricht gesendet")
        else:
            print("❌ Telegram-Fehler")
    except Exception as e:
        print("❌ Fehler beim Senden an Telegram:", e)


# ----------------------------
# Hauptausführung
# ----------------------------
record = get_storage_data()
if record:
    save_to_excel(record)
    send_telegram_message(record)
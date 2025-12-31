import sys
sys.stdout.reconfigure(encoding="utf-8")

import re
import threading
import time
import requests
from openpyxl import load_workbook
from concurrent.futures import ThreadPoolExecutor

API_KEY = "37ccf055-9510-43af-bd21-0578424cc578"

# Her thread'e ayrı Session (thread-safe)
_tls = threading.local()

def get_session() -> requests.Session:
    if not hasattr(_tls, "session"):
        s = requests.Session()
        _tls.session = s
    return _tls.session

def normalize(adres: str) -> str:
    adres = "" if adres is None else str(adres).strip()

    # Parantez içi notları at (opsiyonel ama faydalı)
    adres = re.sub(r"\(.*?\)", " ", adres)

    # Telefon vb. uzun sayı kümelerini at (8+ rakam)
    adres = re.sub(r"\b\d{8,}\b", " ", adres)

    # Fazla boşlukları düzelt
    adres = re.sub(r"\s+", " ", adres).strip()

    # Sık kısaltmalar
    adres = adres.replace("МО", "Московская область")

    # Rusça kısaltmaları standartlaştır
    adres = re.sub(r"\bг\b\.?", "г.", adres)
    adres = re.sub(r"\bул\b\.?", "ул.", adres)
    adres = re.sub(r"\bд\b\.?", "д.", adres)

    # "3 а" -> "3А" (ev numarası + harf)
    adres = re.sub(r"(\d+)\s*([А-Яа-я])\b", lambda m: f"{m.group(1)}{m.group(2).upper()}", adres)

    # Virgül çevresini temizle
    adres = re.sub(r"\s*,\s*", ", ", adres)
    adres = re.sub(r"\s+", " ", adres).strip()

    return adres

def adres_kontrol(adres: str, retries: int = 2):
    norm = normalize(adres)
    if not norm:
        return "YANLIŞ", None, None, norm, "Boş adres"

    url = "https://geocode-maps.yandex.ru/1.x/"
    params = {
        "apikey": API_KEY,
        "geocode": norm,
        "format": "json",
        "lang": "ru_RU",
        "results": 1
    }

    last_err = ""
    for attempt in range(retries + 1):
        try:
            sess = get_session()
            r = sess.get(url, params=params, timeout=10)

            # HTTP hatası
            if r.status_code != 200:
                last_err = f"HTTP {r.status_code}"
                raise RuntimeError(last_err)

            data = r.json()

            # API kendi hata döndürürse
            if "error" in data:
                return "HATA", None, None, norm, str(data["error"])

            if "response" not in data:
                return "HATA", None, None, norm, "Yanıt formatı beklenmedik (response yok)"

            collection = data["response"]["GeoObjectCollection"]
            meta = collection["metaDataProperty"]["GeocoderResponseMetaData"]

            found = int(meta.get("found", 0))
            if found == 0:
                return "YANLIŞ", None, None, norm, ""

            geo = collection["featureMember"][0]["GeoObject"]
            lon, lat = geo["Point"]["pos"].split()
            return "DOĞRU", lat, lon, norm, ""

        except Exception as e:
            last_err = str(e)
            # küçük backoff (çok kısa, hız öldürmez)
            time.sleep(0.2 * (attempt + 1))

    return "HATA", None, None, norm, last_err

# --- EXCEL ---
wb = load_workbook("adresler.xlsx")
ws = wb.active

ws["C1"] = "DURUM"
ws["D1"] = "ENLEM"
ws["E1"] = "BOYLAM"
ws["F1"] = "NORMAL_ADRES"
ws["G1"] = "HATA_MESAJI"

rows = [(r, ws[f"B{r}"].value) for r in range(2, ws.max_row + 1)]

def worker(item):
    r, adres = item
    durum, lat, lon, norm, err = adres_kontrol(adres)
    return r, durum, lat, lon, norm, err

# Not: 25 hızlıdır ama limit varsa HATA artabilir.
# 15 genelde en iyi denge. İstersen 25 yap.
MAX_WORKERS = 15

with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
    for r, durum, lat, lon, norm, err in pool.map(worker, rows):
        ws[f"C{r}"] = durum
        ws[f"D{r}"] = lat
        ws[f"E{r}"] = lon
        ws[f"F{r}"] = norm
        ws[f"G{r}"] = err

wb.save("adresler_sonuc.xlsx")
print(" Bitti: adresler_sonuc.xlsx")

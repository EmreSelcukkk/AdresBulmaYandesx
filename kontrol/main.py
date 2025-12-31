import pandas as pd
import requests
from concurrent.futures import ThreadPoolExecutor, as_completed

GIRIS = r"C:\Users\Emre\OneDrive\Desktop\kontrol\emre.xlsx"
CIKIS = r"C:\Users\Emre\OneDrive\Desktop\kontrol\emre_adresli.xlsx"
API_KEY = "37ccf055-9510-43af-bd21-0578424cc578"

df = pd.read_excel(GIRIS)

def adres_parcala(geo):
    comp = geo["GeoObject"]["metaDataProperty"]["GeocoderMetaData"]["Address"]["Components"]
    il = ilce = ""
    for c in comp:
        if c["kind"] == "province":
            il = c["name"]
        if c["kind"] in ["area","district"]:
            ilce = c["name"]
    return il, ilce

def adres_getir(row):
    lat = str(row["ENLEM"]).replace(",", ".")
    lon = str(row["BOYLAM"]).replace(",", ".")
    try:
        url = f"https://geocode-maps.yandex.ru/1.x/?apikey={API_KEY}&format=json&geocode={lon},{lat}&lang=ru_RU&kind=house"
        r = requests.get(url, timeout=10)
        geo = r.json()["response"]["GeoObjectCollection"]["featureMember"]
        if not geo:
            return "Bulunamadi", "", ""
        text = geo[0]["GeoObject"]["metaDataProperty"]["GeocoderMetaData"]["text"]
        il, ilce = adres_parcala(geo[0])
        return text, il, ilce
    except:
        return "Hata", "", ""

sonuclar = [None] * len(df)

with ThreadPoolExecutor(max_workers=15) as ex:
    futures = {ex.submit(adres_getir, row): i for i, row in df.iterrows()}
    for f in as_completed(futures):
        i = futures[f]
        sonuclar[i] = f.result()

df["TAM_ADRES"] = [s[0] for s in sonuclar]
df["IL"] = [s[1] for s in sonuclar]
df["ILCE"] = [s[2] for s in sonuclar]

df.to_excel(CIKIS, index=False)
print("Bitti. emre_adresli.xlsx hazir.")

# -*- coding: utf-8 -*-
"""Dört yıllık bakım simülasyonu: geçmiş 2 yıl (2025-2026) + gelecek 2 yıl (2027-2028).

Geçmiş yarı: bakim_veri.xlsx > Bakim_Kaydi sayfasındaki gerçekleşmiş (örnek vaka) kayıtlar.
Gelecek yarı: bakim_planlayici.plan_calistir ile ay ay kurulan plan (çift eşik + ILP kapasite).
Bu dosya ekran çizmez; hem Streamlit arayüzü (app.py) hem rapor şekilleri (simulasyon_sekiller.py)
aynı fonksiyonları kullanır.

Komut satırı:
    python simulasyon.py            # Excel çıktısını yazar (bakim_ciktilari_simulasyon.xlsx)
"""
from __future__ import annotations

from datetime import date
from pathlib import Path

import pandas as pd

import bakim_planlayici as bp

KLASOR = Path(__file__).resolve().parent
CIKTI = KLASOR / "bakim_ciktilari_simulasyon.xlsx"
GECMIS_BAS = date(2025, 1, 1)
GELECEK_AY = 24
KADEMELER = ["A", "B", "C", "D"]


def aylar(gecmis_bas: date = GECMIS_BAS, gelecek_ay: int = GELECEK_AY) -> list[str]:
    ilk = pd.Period(gecmis_bas, "M")
    son = pd.Period(date(2027, 1, 1), "M") + gelecek_ay - 1
    return [str(p) for p in pd.period_range(ilk, son, freq="M")]


def olay_tablosu(veri: bp.Veri, senaryo_adi: str = "S0", gelecek_ay: int = GELECEK_AY):
    """Geçmiş kayıtlar + planlanan olaylar tek tabloda. Ayrıca planın aylık ILP özeti döner."""
    gecmis = veri.kayit.copy()
    gecmis["tarih"] = pd.to_datetime(gecmis["tarih"])
    gecmis = gecmis[(gecmis["tarih"] >= pd.Timestamp(GECMIS_BAS)) & (gecmis["tarih"] <= pd.Timestamp(veri.referans))]
    g = pd.DataFrame({
        "tarih": gecmis["tarih"], "kod": gecmis["cihaz_kodu"], "kademe": gecmis["kademe"],
        "mek_saat": gecmis["adam_saat_mek"], "elek_saat": gecmis["adam_saat_elek"],
        "maliyet_tl": gecmis["maliyet_tl"], "donem": "Geçmiş (kayıt)"})
    ol, plan_ay = bp.plan_calistir(veri, veri.senaryolar[senaryo_adi], 2027, gelecek_ay)
    f = pd.DataFrame({
        "tarih": pd.to_datetime(ol["planlanan"]), "kod": ol["kod"], "kademe": ol["kademe"],
        "mek_saat": ol["mek_saat"], "elek_saat": ol["elek_saat"],
        "maliyet_tl": ol["maliyet_tl"], "donem": "Gelecek (plan)"})
    tum = pd.concat([g, f], ignore_index=True)
    tum["ay"] = tum["tarih"].dt.strftime("%Y-%m")
    tum["model"] = tum["kod"].map(veri.cihaz["model"])
    tum["merkez"] = tum["kod"].map(veri.cihaz["merkez"])
    return tum.sort_values(["tarih", "kod"]).reset_index(drop=True), plan_ay


def aylik_tablo(veri: bp.Veri, olaylar: pd.DataFrame, plan_ay: pd.DataFrame) -> pd.DataFrame:
    """Ay bazında bakım sayısı (kademeye göre), yük, doluluk, maliyet, kümülatif maliyet."""
    b_mek, b_elek = veri.par["kapasite_mekanik_saat_ay"], veri.par["kapasite_elektronik_saat_ay"]
    e = veri.par["verimlilik_e"]
    ay_liste = aylar()
    say = olaylar.pivot_table(index="ay", columns="kademe", values="kod", aggfunc="count", fill_value=0)
    say = say.reindex(index=ay_liste, columns=KADEMELER, fill_value=0)
    yuk = olaylar.groupby("ay").agg(mek_yuk=("mek_saat", "sum"), elek_yuk=("elek_saat", "sum"),
                                    maliyet_tl=("maliyet_tl", "sum")).reindex(ay_liste, fill_value=0.0)
    a = say.join(yuk)
    a["toplam"] = say.sum(axis=1)
    a["mek_doluluk"] = a["mek_yuk"] / (e * b_mek)
    a["elek_doluluk"] = a["elek_yuk"] / (e * b_elek)
    a["donem"] = ["Geçmiş (kayıt)" if m <= veri.referans.strftime("%Y-%m") else "Gelecek (plan)" for m in a.index]
    acik = set(plan_ay.loc[plan_ay["kapasite_acigi"] == "EVET", "ay"])
    a["kapasite_acigi"] = ["EVET" if m in acik else "" for m in a.index]
    a["kumulatif_maliyet_tl"] = a["maliyet_tl"].cumsum()
    a.index.name = "ay"
    return a.reset_index()


def cihaz_ay_matrisi(veri: bp.Veri, olaylar: pd.DataFrame) -> pd.DataFrame:
    """Satır = cihaz, sütun = ay, değer = o ay yapılan en üst kademe (0 = bakım yok)."""
    sira = bp.SIRA
    o = olaylar.assign(s=olaylar["kademe"].map(sira))
    m = o.pivot_table(index="kod", columns="ay", values="s", aggfunc="max")
    m = m.reindex(index=list(veri.cihaz.index), columns=aylar()).fillna(0).astype(int)
    return m


def senaryo_karsilastir(veri: bp.Veri, gelecek_ay: int = GELECEK_AY) -> pd.DataFrame:
    """Tüm senaryoların 24 aylık özeti (S0-S4)."""
    satir = []
    b_mek, b_elek = veri.par["kapasite_mekanik_saat_ay"], veri.par["kapasite_elektronik_saat_ay"]
    e = veri.par["verimlilik_e"]
    for ad, s in veri.senaryolar.items():
        ol, ay = bp.plan_calistir(veri, s, 2027, gelecek_ay)
        satir.append(dict(
            senaryo=ad, aciklama=s["aciklama"], bakim_sayisi=len(ol), maliyet_tl=ol["maliyet_tl"].sum(),
            ertelenen=int(ay["ertelenen"].sum()), kapasite_acigi_ay=int((ay["kapasite_acigi"] == "EVET").sum()),
            en_yuksek_mek_doluluk=ay["mek_yuk"].max() / (e * b_mek),
            en_yuksek_elek_doluluk=ay["elek_yuk"].max() / (e * b_elek)))
    return pd.DataFrame(satir)


def yillik_ozet(aylik: pd.DataFrame) -> pd.DataFrame:
    a = aylik.assign(yil=aylik["ay"].str[:4])
    y = a.groupby("yil").agg(donem=("donem", "first"), A=("A", "sum"), B=("B", "sum"), C=("C", "sum"),
                             D=("D", "sum"), toplam=("toplam", "sum"), mek_yuk=("mek_yuk", "sum"),
                             elek_yuk=("elek_yuk", "sum"), maliyet_tl=("maliyet_tl", "sum"),
                             tepe_mek_doluluk=("mek_doluluk", "max"),
                             tepe_elek_doluluk=("elek_doluluk", "max")).reset_index()
    return y


def simule_et(veri: bp.Veri, senaryo_adi: str = "S0"):
    ol, plan_ay = olay_tablosu(veri, senaryo_adi)
    ay = aylik_tablo(veri, ol, plan_ay)
    return dict(olaylar=ol, aylik=ay, matris=cihaz_ay_matrisi(veri, ol), yillik=yillik_ozet(ay))


def excel_yaz(veri: bp.Veri, dosya: Path = CIKTI):
    s = simule_et(veri, "S0")
    kars = senaryo_karsilastir(veri)
    with pd.ExcelWriter(dosya, engine="openpyxl") as w:
        pd.DataFrame([
            ("Bu dosya", "simulasyon.py tarafından üretilmiştir (örnek vaka; gerçek hastane verisi değildir)."),
            ("Aylik_48", "2025-01 ... 2028-12: ilk 24 ay kayıt (geçmiş), son 24 ay plan (gelecek); kademe sayıları, yük, doluluk, maliyet"),
            ("Yillik_Ozet", "Yıl bazında özet"),
            ("Senaryo_24ay", "S0-S4 senaryolarının 2027-2028 karşılaştırması"),
            ("Cihaz_Ay_Matrisi", "Satır cihaz, sütun ay; değer o ay yapılan en üst kademe (1=A, 2=B, 3=C, 4=D, 0=yok)"),
            ("Olaylar", "Geçmiş kayıtlar ve planlanan tüm bakım olayları")], columns=["Sayfa", "Açıklama"]
        ).to_excel(w, "Okubeni", index=False)
        s["aylik"].to_excel(w, "Aylik_48", index=False)
        s["yillik"].to_excel(w, "Yillik_Ozet", index=False)
        kars.to_excel(w, "Senaryo_24ay", index=False)
        s["matris"].to_excel(w, "Cihaz_Ay_Matrisi")
        s["olaylar"].assign(tarih=s["olaylar"]["tarih"].dt.date).to_excel(w, "Olaylar", index=False)
    return s, kars


if __name__ == "__main__":
    v = bp.Veri()
    s, k = excel_yaz(v)
    pd.set_option("display.width", 220, "display.max_columns", 30)
    print(s["yillik"].round(3).to_string())
    print(k.drop(columns="aciklama").round(3).to_string())
    print("yazıldı:", CIKTI)

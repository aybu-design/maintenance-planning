"""Gülhane EAH vaka verisi (gerçek cihaz listesi) — okuma ve özet.

Veri bakim_veri.xlsx içindeki 'Gulhane_Vaka' sayfasındadır. Mevcut 70 cihazlık yapay filodan
(Cihaz sayfası) ayrıdır. Marka-model ve geliş yılı doğrulanana kadar 'tahmin' sütunlarıdır.
Kullanım: python gulhane_vaka.py
"""
import pandas as pd
from bakim_planlayici import VERI_DOSYASI


def yukle(dosya=VERI_DOSYASI) -> pd.DataFrame:
    d = pd.read_excel(dosya, sheet_name="Gulhane_Vaka", dtype={"seri_no": str, "kunye_no": str})
    return d[d["tur"] == "diyaliz cihazı"].reset_index(drop=True)


def ozet(d: pd.DataFrame, yil: int = 2026) -> dict:
    yas = yil - d["gelis_yili_tahmin"]
    return dict(
        cihaz=len(d),
        yil_dagilimi=d["gelis_yili_tahmin"].value_counts().sort_index().to_dict(),
        ortalama_yas=round(float(yas.mean()), 1),
        yas_8_ustu=int((yas > 8).sum()),
        model_dagilimi=d["marka_model"].value_counts().to_dict(),
    )


YEDEK_SIRA = 15                  # cihaz üstündeki '15 YEDEK' etiketi
PROFIL_ESLEME = {"4008": "4008S", "Dialog": "DLG-12"}     # marka-model -> bakım profili (4008 ailesi ortak profil)


def profil_bul(marka_model: str) -> str:
    for anahtar, p in PROFIL_ESLEME.items():
        if anahtar in str(marka_model):
            return p
    return "4008S"      # modeli doğrulanmamış cihaz: 4008 profili varsayılır


def kural_karsilastir(veri, d: pd.DataFrame, ic_bakim_saat: float = 4.5, ic_bakim_gun: int = 365) -> pd.DataFrame:
    """Üretici kuralı ile hastane uygulaması (yılda bir iç bakım) yan yana, profil bazında.

    Üretici: profilin tüm kademeleri; üst kademe alt kademeyi kapsar (4008 S için A-C kademeleri varsayımdır).
    Hastane: teknisyen beyanı (yılda bir iç bakım, cihaz başına ortalama 4-5 saat); kalibrasyon ayrı ekiptedir ve dahil değildir.
    """
    sat = []
    for profil, g in d.assign(profil=d["marka_model"].map(profil_bul)).groupby("profil"):
        kad = veri.kad[profil]
        sirali = sorted(kad, key=lambda k: {"A": 1, "B": 2, "C": 3, "D": 4}[k])
        n = len(g)
        bakim_yil, a_s_yil = 0.0, 0.0
        for j, k in enumerate(sirali):
            o = kad[k]
            ust = kad[sirali[j + 1]]["takvim"] if j + 1 < len(sirali) else None
            sik = 365 / o["takvim"] - (365 / ust if ust else 0.0)      # üst kademe alt kademeyi kapsar
            bakim_yil += sik
            a_s_yil += sik * (o["mek"] + o["elek"])
        hastane_a_s = n * ic_bakim_saat * 365 / ic_bakim_gun
        sat.append(dict(profil=profil, cihaz=n, uretici_kademe="/".join(sirali), uretici_aralik_gun=kad[sirali[-1]]["takvim"],
                        uretici_bakim_yil=round(n * bakim_yil, 1), uretici_adam_saat_yil=round(n * a_s_yil, 1),
                        hastane_aralik_gun=ic_bakim_gun, hastane_bakim_yil=round(n * 365 / ic_bakim_gun, 1),
                        hastane_adam_saat_yil=round(hastane_a_s, 1)))
    return pd.DataFrame(sat)


def yenileme_sinyali(veri, d: pd.DataFrame, yil: int = 2026) -> pd.DataFrame:
    """Planlayıcının yenileme kararını (E ve Y) yaş tetikleyicisiyle çalıştırır.

    Yalnızca yaşa bakılır: ortak saat sayacı bilinmediği için saat tetikleyicisi kullanılmaz.
    Maliyet parametreleri planlayıcıdaki varsayımlardır; sonuç bir karar değil, ön sinyaldir."""
    import bakim_planlayici as bp
    from datetime import date
    sonuc = []
    bugun = date(yil, 12, 31)
    for r in d.itertuples():
        if pd.isna(r.gelis_yili_tahmin):
            continue
        profil = profil_bul(r.marka_model)
        o = veri.kad[profil][max(veri.kad[profil], key=lambda k: {"A": 1, "B": 2, "C": 3, "D": 4}[k])]
        devreye = date(int(r.gelis_yili_tahmin), 7, 1)
        durum = bp.Durum(str(r.seri_no), profil, "-", devreye, bugun, 0.0, {}, 0,
                         [(date(yil, 6, 30), "D", 0.0, o["mek"], o["elek"], o["maliyet"])], "", "")
        x = bp.yenileme_degerlendir(durum, bugun, veri.par)
        sonuc.append(dict(seri_no=r.seri_no, marka_model=r.marka_model, gelis_yili=int(r.gelis_yili_tahmin),
                          yas=round(yil - r.gelis_yili_tahmin), tetik=x["tetik"] if x else "-",
                          E=None if not x else x["E"], Y=None if not x else x["Y"],
                          karar=x["karar"] if x else "Yaş sınırının altında"))
    return pd.DataFrame(sonuc)


if __name__ == "__main__":
    d = yukle()
    print(ozet(d))
    import bakim_planlayici as _bp
    v = _bp.Veri()
    print(kural_karsilastir(v, d).to_string(index=False))
    print(yenileme_sinyali(v, d)["karar"].value_counts().to_dict())

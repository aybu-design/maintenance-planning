# -*- coding: utf-8 -*-
"""Senaryoları (S0-S4) çalıştırır; yenileme ve kapasite analizini yapar; makaledeki Tablo 7-10'un
karşılığı olan sayfaları bakim_ciktilari.xlsx dosyasına yazar.

  python senaryo_calistir.py
"""
from collections import Counter
from datetime import date

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import bakim_planlayici as bp

CIKTI = bp.KLASOR / "bakim_ciktilari.xlsx"
SENARYO_SIRASI = ["S0", "S1", "S2", "S3", "S4"]


def filo_tablosu(veri, durumlar):
    """Tablo 7a: örnek vaka filosunun merkez/model/yaş dağılımı."""
    satir = []
    for d in durumlar:
        satir.append(dict(merkez=d.merkez, model=veri.model_df.loc[d.model, "model_adi"],
                          yas=(veri.referans - d.devreye).days / 365.25, saat=d.c))
    df = pd.DataFrame(satir)
    g = df.groupby(["merkez", "model"]).agg(cihaz=("yas", "size"), ort_yas=("yas", "mean"), maks_yas=("yas", "max"),
                                           ort_saat=("saat", "mean")).round(1).reset_index()
    toplam = df.groupby("model").agg(cihaz=("yas", "size"), ort_yas=("yas", "mean"), maks_yas=("yas", "max"),
                                     ort_saat=("saat", "mean")).round(1).reset_index()
    toplam.insert(0, "merkez", "Tüm filo")
    yas10 = (df.yas >= 10).sum()
    return pd.concat([g, toplam], ignore_index=True), int(yas10), len(df)


def siradaki_tablosu(veri, durumlar, senaryo):
    """Tablo 7b ve cihaz takvimi: referans tarihte her cihazın sıradaki kademesi ve ilk dolan eşik."""
    satir = []
    for d in durumlar:
        ku = veri.kullanim(senaryo, d.merkez)
        s = bp.siradaki(d, veri.kad[d.tip], ku)
        son = sorted(d.kayit)[-1] if d.kayit else None
        satir.append(dict(cihaz_kodu=d.kod, model=veri.model_df.loc[d.model, "model_adi"], profil=d.tip, merkez=d.merkez,
                          yas=round((veri.referans - d.devreye).days / 365.25, 1), saat_sayaci=round(d.c),
                          d_sayaci=d.d_sayac, son_kademe=son[1] if son else "-", son_tarih=son[0] if son else None,
                          siradaki_kademe=s["kademe"], tarih=s["tarih"], kalan_gun=(s["tarih"] - veri.referans).days,
                          ilk_dolan=s["ilk"]))
    return pd.DataFrame(satir)


def senaryo_ozeti(veri):
    ozet, aylik_tum, olay_tum = [], [], []
    for ad in SENARYO_SIRASI:
        sen = veri.senaryolar[ad]
        olay, aylik = bp.plan_calistir(veri, sen, kapasite_var=True)
        olay_k, _ = bp.plan_calistir(veri, sen, kapasite_var=False)
        kad = Counter(olay.kademe)
        saatli = olay.dropna(subset=["verim"])          # yalnızca saat eşiği olan kademeler
        ozet.append(dict(
            senaryo=ad, aciklama=sen["aciklama"], bakim_sayisi=len(olay), kapasitesiz_bakim=len(olay_k),
            A=kad.get("A", 0), B=kad.get("B", 0), C=kad.get("C", 0), D=kad.get("D", 0),
            saat_once_dolan=int((olay.ilk_dolan == "saat").sum()), takvim_once_dolan=int((olay.ilk_dolan == "takvim").sum()),
            esit=int((olay.ilk_dolan == "eşzamanlı").sum()),
            saat_esikli_bakimlarda_saat_payi=round((saatli.ilk_dolan == "saat").mean(), 3) if len(saatli) else 0,
            one_cekilen=int((olay.tur == "öne çekilen").sum()),
            mek_saat=round(olay.mek_saat.sum(), 1), elek_saat=round(olay.elek_saat.sum(), 1),
            maliyet_tl=int(olay.maliyet_tl.sum()),
            ort_doluluk_mek=round(aylik.mek_doluluk.mean(), 3), ort_doluluk_elek=round(aylik.elek_doluluk.mean(), 3),
            maks_doluluk_mek=round(aylik.mek_doluluk.max(), 3),
            kapasite_acigi_ay=int((aylik.kapasite_acigi == "EVET").sum()),
            ay_sonu_bekleyen_toplam=int(aylik.ertelenen.sum())))
        aylik = aylik.copy(); aylik.insert(0, "senaryo", ad)
        olay = olay.copy(); olay.insert(0, "senaryo", ad)
        aylik_tum.append(aylik); olay_tum.append(olay)
    return pd.DataFrame(ozet), pd.concat(aylik_tum, ignore_index=True), pd.concat(olay_tum, ignore_index=True)


def yenileme_tablosu(veri, durumlar):
    satir = [x for x in (bp.yenileme_degerlendir(d, veri.referans, veri.par) for d in durumlar) if x]
    df = pd.DataFrame(satir).sort_values(["karar", "yas"], ascending=[False, False]).reset_index(drop=True)
    df["model"] = df["model"].map(veri.model_df["model_adi"])
    df = df.rename(columns={"tip": "profil"})
    duyarlilik = []
    for oc in (0.75, 1.0, 1.25):
        for bc in (0.8, 1.0, 1.2):
            n = sum(1 for d in durumlar
                    if (x := bp.yenileme_degerlendir(d, veri.referans, veri.par, oc, bc)) and x["karar"] == "Yenileme önerilir")
            duyarlilik.append(dict(onarim_maliyeti_carpani=oc, cihaz_bedeli_carpani=bc, yenileme_onerilen=n))
    return df, pd.DataFrame(duyarlilik)


def biçimle(dosya):
    wb = load_workbook(dosya)
    dolgu = PatternFill("solid", start_color="D9E1F2")
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for h in ws[1]:
            h.font = Font(name="Arial", size=10, bold=True)
            h.fill = dolgu
            h.alignment = Alignment(wrap_text=True, vertical="center")
        for satir in ws.iter_rows(min_row=2):
            for c in satir:
                c.font = Font(name="Arial", size=10)
                if isinstance(c.value, float) and ("doluluk" in str(ws.cell(1, c.column).value) or "payi" in str(ws.cell(1, c.column).value)):
                    c.number_format = "0.0%"
                if hasattr(c.value, "year"):
                    c.number_format = "yyyy-mm-dd"
        for i, kol in enumerate(ws.columns, 1):
            en = max((len(str(c.value)) if c.value is not None else 0) for c in kol)
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, en + 2), 60)
    wb.save(dosya)


def verim_tablosu(olay):
    """Demiral (2006) tarzı verim göstergesi: bakım anına kadar kullanılan saat / saat eşiği.
    Yalnızca saat eşiği olan kademeler (Fresenius 2008 ailelerinde A, C, D) hesaba girer."""
    o = olay.dropna(subset=["verim"])
    satirlar = []
    for ad, g in o.groupby("senaryo", sort=False):
        for kad, h in [("Tümü", g)] + [(k, g[g.kademe == k]) for k in sorted(o.kademe.unique())]:
            if len(h) == 0:
                continue
            tak, saa = h[h.ilk_dolan == "takvim"], h[h.ilk_dolan == "saat"]
            satirlar.append(dict(
                senaryo=ad, kademe=kad, olay=len(h), ort_verim=round(h.verim.mean(), 3),
                takvim_once_ort=round(tak.verim.mean(), 3) if len(tak) else None,
                saat_once_ort=round(saa.verim.mean(), 3) if len(saa) else None,
                esik_asimi_olay=int((h.verim > 1.0).sum()),
                kullanilmayan_saat_payi=round(1 - h.verim.clip(upper=1.0).mean(), 3)))
    return pd.DataFrame(satirlar)


def calistir():
    veri = bp.Veri()
    durumlar = veri.durumlar()
    s0 = veri.senaryolar["S0"]
    filo, yas10, n = filo_tablosu(veri, durumlar)
    takvim = siradaki_tablosu(veri, durumlar, s0)
    t7b = (takvim.groupby(["profil", "siradaki_kademe"]).agg(
        cihaz=("cihaz_kodu", "size"), takvim_once=("ilk_dolan", lambda x: (x == "takvim").sum()),
        saat_once=("ilk_dolan", lambda x: (x == "saat").sum()), esit=("ilk_dolan", lambda x: (x == "eşzamanlı").sum()),
        gecikmis=("kalan_gun", lambda x: (x < 0).sum()), ort_kalan_gun=("kalan_gun", "mean")).round(1).reset_index())
    ozet, aylik, olay = senaryo_ozeti(veri)
    yen, duyarlilik = yenileme_tablosu(veri, durumlar)
    verim = verim_tablosu(olay)
    kolon_x = [c for c in aylik.columns if c.startswith("x_")]
    with pd.ExcelWriter(CIKTI, engine="openpyxl") as w:
        pd.DataFrame([("Bu dosya", "senaryo_calistir.py tarafından üretilmiştir; değerler bakim_veri.xlsx girdilerinin sonucudur."),
                      ("Tablo7a_Filo", "Örnek vaka filosunun merkez, model ve yaş dağılımı (M1: Gülhane EAH bağlamında kurgulanmış örnek vaka; gerçek veri değil)"),
                      ("Tablo7b_Siradaki", "Referans tarihte (31.12.2026) sıradaki kademenin dağılımı ve ilk dolan eşik"),
                      ("Tablo8_Senaryo", "Senaryolara göre 12 aylık plan özeti (2027)"),
                      ("Tablo9_Yenileme", "Yenileme analizine giren cihazlar, E ve Y karşılaştırması + duyarlılık"),
                      ("Tablo10_Kapasite", "Aylık ILP çıktısı: x_j, doluluk oranı, kapasite açığı"),
                      ("Cihaz_Takvimi", "Her cihaz için son kademe ve sıradaki kademe/tarih"),
                      ("Plan_Olaylari", "Planlanan tüm bakım olayları (senaryo bazlı; kullanilan_saat ve verim sütunları dahil)"),
                      ("Verim_Gostergesi", "Bakım anına kadar kullanılan saat / saat eşiği (senaryo ve kademe bazlı)"),
                      ("Not", "Adam-saat, süre ve TL değerleri VARSAYIMDIR; filo sentetiktir ve gerçek bir hastaneden alınmış veri içermez.")],
                     columns=["Sayfa", "Açıklama"]).to_excel(w, "Okubeni", index=False)
        filo.to_excel(w, "Tablo7a_Filo", index=False)
        t7b.to_excel(w, "Tablo7b_Siradaki", index=False)
        ozet.to_excel(w, "Tablo8_Senaryo", index=False)
        yen.to_excel(w, "Tablo9_Yenileme", index=False)
        duyarlilik.to_excel(w, "Tablo9_Yenileme", index=False, startrow=len(yen) + 3)
        aylik[["senaryo", "ay", "zorunlu", "yapilan", "ertelenen", *kolon_x, "mek_yuk", "elek_yuk", "mek_doluluk",
               "elek_doluluk", "kapasite_acigi"]].to_excel(w, "Tablo10_Kapasite", index=False)
        takvim.to_excel(w, "Cihaz_Takvimi", index=False)
        olay.to_excel(w, "Plan_Olaylari", index=False)
        verim.to_excel(w, "Verim_Gostergesi", index=False)
    biçimle(CIKTI)
    return dict(veri=veri, filo=filo, yas10=yas10, n=n, t7b=t7b, ozet=ozet, aylik=aylik, olay=olay, yen=yen,
                duyarlilik=duyarlilik, takvim=takvim, verim=verim)


if __name__ == "__main__":
    r = calistir()
    pd.set_option("display.width", 250, "display.max_columns", 40)
    print("Tablo 7a\n", r["filo"], f"\nyaş>=10: {r['yas10']}/{r['n']}")
    print("\nTablo 7b\n", r["t7b"])
    print("\nTablo 8\n", r["ozet"].drop(columns="aciklama").T)
    print("\nTablo 9 (ilk 12)\n", r["yen"].head(12), f"\nyenileme listesi: {len(r['yen'])} cihaz, "
          f"önerilen: {(r['yen'].karar == 'Yenileme önerilir').sum()}")
    print(r["duyarlilik"])
    print("\nTablo 10 (S0)\n", r["aylik"][r["aylik"].senaryo == "S0"][["ay", "zorunlu", "yapilan", "ertelenen", "mek_yuk", "elek_yuk", "mek_doluluk", "elek_doluluk", "kapasite_acigi"]])

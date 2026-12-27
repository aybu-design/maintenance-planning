# -*- coding: utf-8 -*-
"""Planlı bakımın üstüne rastgele arıza (düzeltici bakım) simülasyonu.

Her cihazın arızaları çalışma saatinde Weibull(β, η) aralıklarla üretilir (yenileme süreci; 2025 başında cihazlar rastgele yaşta başlar).
Bu kısım SİMÜLASYONDUR: gerçek arıza kaydı değildir. Parametreler (β, η, şiddet) arayüzdeki kaydırıcılardan gelir.
Arıza maliyeti ve süresi = şiddet × cihaz profilinin ortanca kademe maliyeti/süresi (varsayım).

Geçmiş dönem (referans tarihe kadar) ve gelecek dönem (sonrası) aynı süreçle üretilir; geçmişin de yapay olduğu
tablolarda ve grafiklerde açıkça yazılır.

    python ariza_sim.py          # kısa deneme ve test
"""
from __future__ import annotations

import math
import statistics
from datetime import date, timedelta

import numpy as np
import pandas as pd

import bakim_planlayici as bp
import parca_modeli as pm

BAS, BIT = date(2025, 1, 1), date(2028, 12, 31)


def _taban(veri: bp.Veri, profil: str) -> tuple[float, float, float]:
    """Profilin ortanca kademe maliyeti (TL), adam-saati ve süresi."""
    k = list(veri.kad[profil].values())
    return (statistics.median(o["maliyet"] for o in k), statistics.median(o["mek"] + o["elek"] for o in k),
            statistics.median(o["sure"] for o in k))


def simule(veri: bp.Veri, beta: float = 2.5, eta: float = 12000.0, siddet: float = 2.5, tohum: int = 42,
           bas: date = BAS, bit: date = BIT, parca: dict | None = None) -> pd.DataFrame:
    """Tüm filo için arıza olayları: tarih, kod, model, merkez, maliyet_tl, adam_saat, durus_saat, donem.

    parca verilirse (dict: kur, ucret) maliyet, adam-saat ve duruş seçilen parçanın fiyat bandından gelir
    (parca_modeli.py); arıza zamanları aynı kalır (parça seçimi ayrı bir rastgele akıştan çekilir)."""
    if beta <= 0 or eta <= 0 or siddet < 0:
        raise ValueError("β, η pozitif; şiddet negatif olmayan bir sayı olmalıdır.")
    gun = (bit - bas).days
    satir = []
    for idx, (kod, c) in enumerate(veri.cihaz.iterrows()):
        profil = veri.varyant_df.loc[c["varyant_id"], "profil"]
        r = float(veri.merkez.loc[c["merkez"], "hasta_cihaz_orani"])
        u = bp.gunluk_kullanim(r, veri.par)
        rng = np.random.default_rng(np.random.SeedSequence([int(tohum), idx]))
        maliyet, adam, sure = _taban(veri, profil)
        rng_p = np.random.default_rng(np.random.SeedSequence([int(tohum), idx, 7]))
        t = -5.0 * eta                       # ön ısınma: 2025 başında cihazlar rastgele yaşta başlasın
        while True:
            t += eta * rng.weibull(beta)
            d = t / u
            if d > gun:
                break
            if t < 0:
                continue
            kayit = dict(tarih=bas + timedelta(days=int(d)), kod=kod, model=c["model"], merkez=c["merkez"],
                         maliyet_tl=round(siddet * maliyet), adam_saat=round(siddet * adam, 1),
                         durus_saat=round(siddet * sure, 1), parca_kod=None, parca_ad=None)
            if parca is not None:
                b, pr = pm.parca_sec(rng_p, parca["liste"])
                m_, a_, d_ = pm.arizada_maliyet(float(pr["fiyat_eur"]), b, parca.get("kur", pm.KUR), parca.get("ucret", pm.ISCILIK_UCRET))
                kayit.update(maliyet_tl=m_, adam_saat=a_, durus_saat=d_, parca_kod=str(pr["kod"]), parca_ad=str(pr["ad"]))
            satir.append(kayit)
    df = pd.DataFrame(satir, columns=["tarih", "kod", "model", "merkez", "maliyet_tl", "adam_saat", "durus_saat", "parca_kod", "parca_ad"])
    df["tarih"] = pd.to_datetime(df["tarih"])
    df["ay"] = df["tarih"].dt.strftime("%Y-%m")
    df["donem"] = np.where(df["tarih"] <= pd.Timestamp(veri.referans), "Geçmiş (simüle)", "Gelecek (simüle)")
    return df.sort_values(["tarih", "kod"]).reset_index(drop=True)


def eta_hedef(yillik_ariza_cihaz: float, yillik_saat: float, beta: float = 2.5) -> float:
    """Cihaz başına yılda verilen arıza sayısını tutturan Weibull ölçeği η (saat).
    Ortalama arıza aralığı = η Γ(1 + 1/β); cihaz yılda `yillik_saat` çalışıyorsa aralık = yillik_saat / yillik_ariza_cihaz."""
    if yillik_ariza_cihaz <= 0 or yillik_saat <= 0 or beta <= 0:
        raise ValueError("Arıza hızı, yıllık saat ve β pozitif olmalıdır.")
    return (yillik_saat / yillik_ariza_cihaz) / math.gamma(1 + 1 / beta)


def donem_ozeti(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("donem").agg(ariza=("kod", "count"), maliyet_tl=("maliyet_tl", "sum"),
                                adam_saat=("adam_saat", "sum"), durus_saat=("durus_saat", "sum"))
    return g.reindex(["Geçmiş (simüle)", "Gelecek (simüle)"]).fillna(0).reset_index()


def aylik(veri: bp.Veri, df: pd.DataFrame) -> pd.DataFrame:
    """Aylık arıza sayısı ve kümülatif maliyet (boş aylar dahil)."""
    ay_liste = [str(p) for p in pd.period_range(BAS, BIT, freq="M")]
    a = df.groupby("ay").agg(ariza=("kod", "count"), maliyet_tl=("maliyet_tl", "sum")).reindex(ay_liste).fillna(0)
    a["kumulatif_maliyet_tl"] = a["maliyet_tl"].cumsum()
    return a


def monte_carlo(veri: bp.Veri, beta: float, eta: float, siddet: float, tohum: int = 42, n: int = 200,
                parca: dict | None = None) -> dict:
    """Gelecek 2 yıl için n rastgele koşu: ortalama, %5-%95 aralığı, ortalama maliyet."""
    sayi, maliyet = [], []
    for i in range(n):
        d = simule(veri, beta, eta, siddet, tohum * 1000 + i, parca=parca)
        g = d[d["donem"] == "Gelecek (simüle)"]
        sayi.append(len(g))
        maliyet.append(float(g["maliyet_tl"].sum()))
    sayi = np.array(sayi)
    return dict(n=n, ort=float(sayi.mean()), p5=float(np.percentile(sayi, 5)), p95=float(np.percentile(sayi, 95)),
                ort_maliyet_tl=float(np.mean(maliyet)))


def test_et() -> bool:
    veri = bp.Veri()
    tamam = True

    def kontrol(ad, ok):
        nonlocal tamam
        tamam &= bool(ok)
        print(f"[{'OK ' if ok else 'HATA'}] {ad}")

    a = simule(veri, 2.5, 12000, 2.5, 42)
    b = simule(veri, 2.5, 12000, 2.5, 42)
    kontrol("Aynı tohum aynı sonuç", a.equals(b))
    kontrol("Tarihler pencere içinde", a["tarih"].min() >= pd.Timestamp(BAS) and a["tarih"].max() <= pd.Timestamp(BIT))
    kontrol("Cihaz kodları filoda", set(a["kod"]) <= set(veri.cihaz.index))
    kisa = simule(veri, 2.5, 3000, 2.5, 42)
    kontrol("Daha küçük η daha çok arıza", len(kisa) > len(a))
    agir = simule(veri, 2.5, 12000, 5.0, 42)
    kontrol("Şiddet maliyeti orantılı artırır", agir["maliyet_tl"].sum() > a["maliyet_tl"].sum())
    mc = monte_carlo(veri, 2.5, 12000, 2.5, 42, n=20)
    kontrol("Monte Carlo aralığı tutarlı", mc["p5"] <= mc["ort"] <= mc["p95"])
    pl = pm.parca_listesi()
    pa = simule(veri, 2.5, 12000, 2.5, 42, parca={"liste": pl, "kur": 55.03})
    kontrol("Parça modunda arıza zamanları değişmez", list(pa["tarih"]) == list(a["tarih"]) and list(pa["kod"]) == list(a["kod"]))
    kontrol("Parça kodları fiyat listesinden", set(pa["parca_kod"]) <= set(pl["kod"].astype(str)))
    pb = simule(veri, 2.5, 12000, 2.5, 42, parca={"liste": pl, "kur": 110.06})
    kontrol("Kur ikiye katlanınca maliyet artar", pb["maliyet_tl"].sum() > pa["maliyet_tl"].sum())
    kontrol("η hedefi: 3,2 arıza/cihaz/yıl, 3600 saat -> yaklaşık 1270", 1200 < eta_hedef(70 / 22, 3600) < 1350)
    try:
        simule(veri, 0, 12000, 2.5)
        kontrol("β=0 hata verir", False)
    except ValueError:
        kontrol("β=0 hata verir", True)
    print(donem_ozeti(a).to_string(index=False))
    print("TÜM TESTLER GEÇTİ" if tamam else "BAZI TESTLER BAŞARISIZ")
    return tamam


if __name__ == "__main__":
    raise SystemExit(0 if test_et() else 1)

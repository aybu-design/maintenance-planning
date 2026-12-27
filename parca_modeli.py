# -*- coding: utf-8 -*-
"""Parça fiyatına bağlı arıza maliyeti.

Veri: bakim_veri.xlsx 'Yedek_Parca_Ornek' sayfası (ECE 4008 S Classic fiyat listesinden 18 kalem, EUR).
Bir arızada hangi parçanın değiştiği, fiyat bandına göre rastgele seçilir. Bant ağırlıkları, süreleri ve işçilik ücreti
VARSAYIMDIR; teknisyen beyanına göre (arızalı parçaların çoğu kullanıcının dokunduğu ucuz parçalar ve zamanla aşınan contalar)
ucuz bantlara daha çok ağırlık verilmiştir. Fiyat listesi 4008 S içindir; diğer modellere vekil olarak uygulanır.
"""
from __future__ import annotations

import numpy as np
import pandas as pd

from bakim_planlayici import VERI_DOSYASI

BANTLAR = ["< 10 €", "10 - 99,99 €", "100 - 499,99 €", "500 € ve üzeri"]
SINIRLAR = (10.0, 100.0, 500.0)
AGIRLIK = (0.45, 0.30, 0.18, 0.07)              # varsayım: arızanın hangi bantta parça gerektirdiği
ISCILIK_SAAT = (0.5, 1.5, 3.0, 6.0)             # varsayım: onarım adam-saati
DURUS_SAAT = (1.0, 3.0, 6.0, 12.0)              # varsayım: cihazın hizmet dışı kaldığı süre
KUR = 55.03                                     # EUR/TL, TCMB gösterge döviz satış kuru 24.12.2026 (değiştirilebilir)
ISCILIK_UCRET = 600.0                           # varsayım: TL/adam-saat


def bant_no(eur: float) -> int:
    return int(np.searchsorted(SINIRLAR, eur, side="right"))


def parca_listesi(dosya=VERI_DOSYASI) -> pd.DataFrame:
    d = pd.read_excel(dosya, sheet_name="Yedek_Parca_Ornek", dtype={"kod": str})
    d = d[d["kod"].astype(str).str.fullmatch(r"\d{6,8}")].copy()      # özet satırlarını ve notları ele
    d["fiyat_eur"] = d["fiyat_eur"].astype(float)
    d["bant"] = d["fiyat_eur"].map(bant_no)
    return d.reset_index(drop=True)


def bant_ozeti(p: pd.DataFrame, kur: float = KUR, agirlik=AGIRLIK, iscilik_saat=ISCILIK_SAAT,
               ucret: float = ISCILIK_UCRET) -> pd.DataFrame:
    """Her bant için kalem sayısı, ortalama parça fiyatı ve beklenen arıza maliyeti."""
    satir = []
    for b in range(4):
        g = p[p["bant"] == b]
        ort = float(g["fiyat_eur"].mean()) if len(g) else 0.0
        satir.append({"Bant": BANTLAR[b], "Kalem": len(g), "Ort. parça (€)": round(ort, 2),
                      "Ağırlık": agirlik[b], "İşçilik (adam-saat)": iscilik_saat[b],
                      "Duruş (saat)": DURUS_SAAT[b],
                      "Arıza maliyeti (TL)": round(ort * kur + iscilik_saat[b] * ucret)})
    return pd.DataFrame(satir)


def beklenen_maliyet(p: pd.DataFrame, kur: float = KUR, agirlik=AGIRLIK, ucret: float = ISCILIK_UCRET) -> float:
    b = bant_ozeti(p, kur, agirlik, ISCILIK_SAAT, ucret)
    return float((b["Arıza maliyeti (TL)"] * np.array(agirlik)).sum())


def parca_sec(rng: np.random.Generator, p: pd.DataFrame, agirlik=AGIRLIK):
    """Bir arıza için parça seçer (önce bant, sonra banttaki kalemlerden biri)."""
    uygun = [b for b in range(4) if (p["bant"] == b).any()]
    w = np.array([agirlik[b] for b in uygun], float)
    b = int(rng.choice(uygun, p=w / w.sum()))
    g = p[p["bant"] == b]
    return b, g.iloc[int(rng.integers(len(g)))]


def arizada_maliyet(parca_eur: float, bant: int, kur: float = KUR, ucret: float = ISCILIK_UCRET):
    """(maliyet TL, adam-saat, duruş saat)"""
    return round(parca_eur * kur + ISCILIK_SAAT[bant] * ucret), float(ISCILIK_SAAT[bant]), float(DURUS_SAAT[bant])

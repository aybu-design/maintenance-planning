# -*- coding: utf-8 -*-
"""Gülhane vakası için ayrı bir Veri nesnesi kurar: gerçek cihaz listesi + yapay bakım geçmişi.

Gerçek (hastane listesi ve teknisyen beyanı): 22 cihazın modeli, tahmini geliş yılı, günlük hasta sayısı,
iki vardiya, yıllık iç bakım. Yapay: geliş tarihinden bugüne bakım geçmişi (programın kuralı ve
bakim_planlayici'nın gecikme dağılımıyla, sabit tohum), saat sayaçları (yaş ve kullanımdan), arızalar.
Gelecek iki yıl simülasyondur.
"""
import copy
from datetime import date, timedelta

import numpy as np
import pandas as pd

import bakim_planlayici as bp
import gulhane_vaka as gv

TOHUM = 22
R_GULHANE = 4.0            # cihaz başına günde genelde 2 hasta, haftada 3 seans, 6 çalışma günü
MERKEZ = "G1"
YEDEK_SIRA = 15            # cihaz üstündeki "15 YEDEK" etiketi
EN_SIK_YIL = 2013          # geliş yılı bilinmeyen cihaz için en sık görülen yıl


def hasta_cihaz_orani(cihaz_sayisi: int) -> float:
    """r = hasta / cihaz. Teknisyen beyanı: cihaz başına günde genelde 2 hasta (ara sıra 3), 2 vardiya.
    Haftada 3 seans ve 6 çalışma gününde günde 2 hasta r = 4 eder (3 hasta olsaydı 6, üst sınır)."""
    return R_GULHANE


def kur(taban: bp.Veri) -> bp.Veri:
    """taban: örnek filonun Veri nesnesi (kademe, varyant, parametre tabloları için)."""
    d = gv.yukle()
    n = len(d)
    r = hasta_cihaz_orani(n)
    ref = taban.referans
    v = copy.copy(taban)
    v.merkez = pd.DataFrame([dict(
        merkez=MERKEZ, ad="Gülhane Training Hospital", tur="State", bolge="Central", vardiya=2.0, hasta_cihaz_orani=r,
        aciklama="Real device list and usage; synthetic maintenance history",
        veri_notu="Real devices; past maintenance, hour counters and failures are synthetic")]).set_index("merkez")
    rng = np.random.default_rng(TOHUM)
    ku = bp.Kullanim(lambda t: r, taban.par)
    cihazlar, kayitlar = [], []
    for i, satir in d.iterrows():
        profil = gv.profil_bul(satir["marka_model"])
        if profil == "4008S":
            model, var = "4008S", "V-4008S"
        else:
            model, var = "DLG", "V-DLG-1"          # yazılım ve seri bilinmiyor: kısa aralıklı (temkinli) varyant
        yil = satir["gelis_yili_tahmin"]
        yil = EN_SIK_YIL if pd.isna(yil) else int(yil)
        devreye = date(yil, 7, 1)
        kad_tip = taban.kad[profil]
        kod = f"{model}-{MERKEZ}-{int(satir['sira']):03d}"
        dur = bp.Durum(kod, profil, MERKEZ, devreye, devreye, 0.0, {k: (devreye, 0.0) for k in kad_tip})
        while True:
            s = bp.siradaki(dur, kad_tip, ku)
            u = rng.random()
            gecikme = int(rng.integers(0, 11)) if u < 0.75 else int(rng.integers(11, 31)) if u < 0.95 else int(rng.integers(31, 76))
            t = max(s["tarih"], dur.now) + timedelta(days=gecikme)
            if t > ref:
                break
            bp.uygula(dur, s["kademe"], t, ku, kad_tip)
        saat = dur.c + ku.saat(dur.now, ref)
        for t, k2, h, mek, elek, mal in dur.kayit:
            kayitlar.append((kod, t, k2, round(h, 1), mek, elek, mal))
        notu = "real device"
        if int(satir["sira"]) == YEDEK_SIRA:
            notu = "real device, standby (labelled 15 YEDEK)"
        cihazlar.append((kod, model, var, MERKEZ, devreye, round(saat, 1), ref - timedelta(days=int(rng.integers(2, 28))), "", notu))
    v.cihaz = pd.DataFrame(cihazlar, columns=["cihaz_kodu", "model", "varyant_id", "merkez", "devreye_alis", "saat_sayaci",
                                              "son_r2_tarihi", "seri_no", "veri_notu"]).set_index("cihaz_kodu")
    v.kayit = pd.DataFrame(kayitlar, columns=["cihaz_kodu", "tarih", "kademe", "saat_sayaci", "adam_saat_mek",
                                              "adam_saat_elek", "maliyet_tl"])
    return v


def cihaz_tablosu(v: bp.Veri) -> pd.DataFrame:
    """Gerçek liste ile program kodunu eşleştirir (ekranda cihaz listesi görünümü için)."""
    d = gv.yukle()
    kodlar = list(v.cihaz.index)
    d = d.assign(kod=kodlar[: len(d)])
    return d

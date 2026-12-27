# -*- coding: utf-8 -*-
"""Simülasyon sekmesi için ek koşan grafikler ve göstergeler.

  kare_ozet   : aylık adam-saat (planlı + arıza) ve kümülatif maliyet (planlı mavi, arıza siyah)
  kare_cihaz  : tek cihaz, son bakımdan beri çalışma saati (testere dişi), eşikler ve bakım/arıza işaretleri
  gostergeler : geçmiş 2 yıl ve gelecek 2 yıl için bakım, arıza, adam-saat, maliyet, kullanılabilirlik

Ekran çizmez; app.py çağırır. Arıza verisi ariza_sim.simule çıktısıdır (simüle).
"""
from __future__ import annotations

import io
from datetime import date, timedelta

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

import bakim_planlayici as bp
import simulasyon as sim
import simulasyon_sekiller as simsek

RENK = simsek.RENK_KADEME
METIN, IKINCIL, IZGARA, GECMIS_ZEMIN = simsek.METIN, simsek.IKINCIL, simsek.IZGARA, simsek.GECMIS_ZEMIN
PLAN_MAVI, ARIZA_SIYAH = "#257de0", "#191919"


def _profil(veri: bp.Veri, kod: str) -> str:
    return veri.varyant_df.loc[veri.cihaz.loc[kod, "varyant_id"], "profil"]


def _plan_ol(veri: bp.Veri, ol: pd.DataFrame) -> pd.DataFrame:
    """Planlı olaylara profil, kademe süresi ekler."""
    o = ol.copy()
    prof = o["kod"].map(lambda k: _profil(veri, k))
    o["sure_saat"] = [veri.kad[p][k]["sure"] for p, k in zip(prof, o["kademe"])]
    return o


def gostergeler(veri: bp.Veri, s: dict, ar: pd.DataFrame) -> pd.DataFrame:
    """İki dönem için KPI tablosu. Kullanılabilirlik = 1 - (planlı süre + arıza duruşu) / (cihaz × gün × 24)."""
    o = _plan_ol(veri, s["olaylar"])
    n = len(veri.cihaz)
    satir = []
    for donem_o, donem_a in (("Geçmiş (kayıt)", "Geçmiş (simüle)"), ("Gelecek (plan)", "Gelecek (simüle)")):
        p, a = o[o["donem"] == donem_o], ar[ar["donem"] == donem_a]
        gun = 730
        durus = p["sure_saat"].sum() + a["durus_saat"].sum()
        satir.append(dict(
            donem="Geçmiş 2 yıl" if donem_o.startswith("Geç") else "Gelecek 2 yıl",
            planli_bakim=len(p), ariza=len(a),
            adam_saat=round(p["mek_saat"].sum() + p["elek_saat"].sum() + a["adam_saat"].sum()),
            maliyet_tl=round(p["maliyet_tl"].sum() + a["maliyet_tl"].sum()),
            planli_maliyet_tl=round(p["maliyet_tl"].sum()), ariza_maliyet_tl=round(a["maliyet_tl"].sum()),
            kullanilabilirlik=1 - durus / (n * gun * 24)))
    return pd.DataFrame(satir)


def _png(fig) -> bytes:
    b = io.BytesIO()
    fig.savefig(b, format="png", bbox_inches="tight")
    plt.close(fig)
    return b.getvalue()


def _ay_bitis(ay: str) -> date:
    p = pd.Period(ay, "M")
    return p.end_time.date()


def kare_ozet(veri: bp.Veri, s: dict, ar: pd.DataFrame, n_gecmis: int, i: int) -> bytes:
    """i. aya kadar: aylık adam-saat (planlı mekanik, planlı elektronik, arıza) ve kümülatif maliyet."""
    a = s["aylik"]
    ay_liste = list(a["ay"])
    n = len(ay_liste)
    ara = ar.groupby("ay").agg(adam=("adam_saat", "sum"), mal=("maliyet_tl", "sum")).reindex(ay_liste).fillna(0)
    x = np.arange(n)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.8, 3.8), dpi=100, gridspec_kw=dict(wspace=0.18))
    for ax in (ax1, ax2):
        ax.axvspan(-0.5, n_gecmis - 0.5, color=GECMIS_ZEMIN, zorder=0)
        ax.axvline(n_gecmis - 0.5, color="#999999", lw=1, ls=(0, (4, 3)), zorder=1)
        ax.axvline(i, color="#b00020", lw=1.2, zorder=4)
        ax.set_xlim(-0.5, n - 0.5)
        simsek._eksen_ay(ax, ay_liste, 6)
        ax.yaxis.grid(True, color=IZGARA, zorder=0)
        ax.spines[["top", "right"]].set_visible(False)

    def kes(v):
        v = np.asarray(v, dtype=float).copy()
        v[i + 1:] = 0
        return v

    mek, elek, arz = kes(a["mek_yuk"]), kes(a["elek_yuk"]), kes(ara["adam"])
    ax1.bar(x, mek, color=simsek.RENK_MEK, width=0.82, edgecolor="white", linewidth=0.5, label="Planlı mekanik", zorder=2)
    ax1.bar(x, elek, bottom=mek, color=simsek.RENK_ELEK, width=0.82, edgecolor="white", linewidth=0.5,
            label="Planlı elektronik", zorder=2)
    ax1.bar(x, arz, bottom=mek + elek, color=ARIZA_SIYAH, width=0.82, edgecolor="white", linewidth=0.5,
            label="Arıza (simüle)", zorder=2)
    ust = float((a["mek_yuk"].to_numpy() + a["elek_yuk"].to_numpy() + ara["adam"].to_numpy()).max())
    ax1.set_ylim(0, ust * 1.2 if ust else 1)
    ax1.set_ylabel("Adam-saat", fontsize=9)
    ax1.set_title("Aylık adam-saat", fontsize=10, loc="left")
    ax1.legend(frameon=False, fontsize=8, ncol=3, loc="upper left")

    planli = np.cumsum(a["maliyet_tl"].to_numpy(dtype=float)) / 1e6
    ariz = np.cumsum(ara["mal"].to_numpy(dtype=float)) / 1e6
    ax2.plot(x[: i + 1], planli[: i + 1], color=PLAN_MAVI, lw=2.2, label="Planlı bakım", zorder=3)
    ax2.plot(x[: i + 1], ariz[: i + 1], color=ARIZA_SIYAH, lw=2.2, label="Arıza (simüle)", zorder=3)
    ax2.set_ylim(0, max(planli.max(), ariz.max()) * 1.1)
    ax2.set_ylabel("Milyon TL", fontsize=9)
    ax2.set_title("Kümülatif maliyet (planlı mavi, arıza siyah)", fontsize=10, loc="left")
    ax2.legend(frameon=False, fontsize=8, loc="upper left")
    return _png(fig)


def _gecmis_kayit(veri: bp.Veri, kod: str):
    """Pencere öncesi son bakım (tarih): 2025 öncesi kayıtlar ya da devreye alış."""
    g = veri.kayit[veri.kayit["cihaz_kodu"] == kod].copy()
    g["tarih"] = pd.to_datetime(g["tarih"])
    onc = g[g["tarih"] < pd.Timestamp(sim.GECMIS_BAS)]
    if len(onc):
        return onc["tarih"].max().date()
    return bp.tarih(veri.cihaz.loc[kod, "devreye_alis"])


def cihaz_serisi(veri: bp.Veri, s: dict, kod: str, senaryo: str = "S0"):
    """Tek cihaz için günlük seri: (günler, y, mod, olaylar). mod 'saat' ya da 'gun'."""
    profil = _profil(veri, kod)
    kad = veri.kad[profil]
    saatli = any(o["saat"] is not None for o in kad.values())
    ku = veri.kullanim(veri.senaryolar[senaryo], veri.cihaz.loc[kod, "merkez"])
    ol = s["olaylar"][s["olaylar"]["kod"] == kod].sort_values("tarih")
    ev = [(r.tarih.date(), r.kademe) for r in ol.itertuples()]
    ilk = sim.GECMIS_BAS
    son = date(2028, 12, 31)
    onceki = _gecmis_kayit(veri, kod)
    gunler = [ilk + timedelta(days=i) for i in range((son - ilk).days + 1)]
    y, j, t0 = [], 0, onceki
    for d in gunler:
        while j < len(ev) and ev[j][0] <= d:
            t0 = ev[j][0]
            j += 1
        y.append(ku.saat(t0, d) if saatli else (d - t0).days)
    return gunler, np.array(y, dtype=float), ("saat" if saatli else "gun"), ev, kad, profil


def kare_cihaz(veri: bp.Veri, s: dict, ar: pd.DataFrame, kod: str, i: int, n_gecmis: int, senaryo: str = "S0") -> bytes:
    """i. aya kadar tek cihazın son bakımdan beri çalışma saati (ya da günü), eşikler, bakım ve arıza işaretleri."""
    gunler, y, mod, ev, kad, profil = cihaz_serisi(veri, s, kod, senaryo)
    ay_liste = list(s["aylik"]["ay"])
    kesim = _ay_bitis(ay_liste[i])
    ik = max(0, min((kesim - gunler[0]).days, len(gunler) - 1))
    ref_i = (veri.referans - gunler[0]).days
    fig, ax = plt.subplots(figsize=(12.8, 3.8), dpi=100)
    ax.axvspan(0, ref_i, color=GECMIS_ZEMIN, zorder=0)
    ax.axvline(ref_i, color="#999999", lw=1, ls=(0, (4, 3)), zorder=1)
    ax.plot(np.arange(ik + 1), y[: ik + 1], color=PLAN_MAVI, lw=1.8, zorder=3)
    for k, o in sorted(kad.items(), key=lambda kv: bp.SIRA[kv[0]]):
        esik = o["saat"] if mod == "saat" else o["takvim"]
        if esik is None:
            continue
        ax.axhline(esik, color=RENK[k], lw=1, ls=(0, (3, 3)), zorder=2)
        ax.text(len(gunler) - 1, esik, f" {k}", color=RENK[k], fontsize=8, va="center", ha="left", fontweight="bold")
    for t, k in ev:
        j = (t - gunler[0]).days
        if j <= ik:
            ax.scatter([j], [0], marker="o", s=46, color=RENK[k], edgecolor="white", linewidth=1.2, zorder=5)
    a = ar[ar["kod"] == kod]
    for r in a.itertuples():
        j = (r.tarih.date() - gunler[0]).days
        if 0 <= j <= ik:
            ax.scatter([j], [y[j]], marker="x", s=60, color=ARIZA_SIYAH, linewidths=2, zorder=6)
    ax.set_xlim(0, len(gunler) - 1)
    tepe = max(float(np.nanmax(y)), max((o["saat"] if mod == "saat" else o["takvim"]) or 0 for o in kad.values()))
    ax.set_ylim(0, tepe * 1.08)
    adim = max(1, len(gunler) // 8)
    idx = list(range(0, len(gunler), adim))
    ax.set_xticks(idx)
    ax.set_xticklabels([gunler[j].strftime("%m/%y") for j in idx], fontsize=8)
    ax.yaxis.grid(True, color=IZGARA, zorder=0)
    ax.set_ylabel("Son bakımdan beri çalışma saati" if mod == "saat" else "Son bakımdan beri geçen gün", fontsize=9)
    ax.spines[["top", "right"]].set_visible(False)
    ad = veri.model_df.loc[veri.cihaz.loc[kod, "model"], "model_adi"]
    ax.set_title(f"{kod}  ({ad})  |  {gunler[ik].strftime('%d.%m.%Y')}  |  yuvarlak: planlı bakım, çarpı: simüle arıza"
                 + ("  |  bu profilde saat eşiği yok, gün gösteriliyor" if mod == "gun" else ""), fontsize=9.5, loc="left")
    return _png(fig)


def test_et() -> bool:
    import ariza_sim
    veri = bp.Veri()
    s = sim.simule_et(veri, "S0")
    ar = ariza_sim.simule(veri)
    n_g = int(s["aylik"]["donem"].str.startswith("Geç").sum())
    tamam = True

    def kontrol(ad, ok):
        nonlocal tamam
        tamam &= bool(ok)
        print(f"[{'OK ' if ok else 'HATA'}] {ad}")

    g = gostergeler(veri, s, ar)
    print(g.to_string(index=False))
    kontrol("İki dönem var", list(g["donem"]) == ["Geçmiş 2 yıl", "Gelecek 2 yıl"])
    kontrol("Kullanılabilirlik 0-1 arası", g["kullanilabilirlik"].between(0.9, 1).all())
    kontrol("Özet kare PNG", kare_ozet(veri, s, ar, n_g, 30)[:4] == b"\x89PNG")
    for m in ("2008K", "4008S", "DLG", "SRDX"):
        kod = next(k for k in veri.cihaz.index if veri.cihaz.loc[k, "model"] == m)
        kontrol(f"Cihaz karesi {kod}", kare_cihaz(veri, s, ar, kod, 40, n_g)[:4] == b"\x89PNG")
    print("TÜM TESTLER GEÇTİ" if tamam else "BAZI TESTLER BAŞARISIZ")
    return tamam


if __name__ == "__main__":
    raise SystemExit(0 if test_et() else 1)

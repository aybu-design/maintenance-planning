# -*- coding: utf-8 -*-
"""Makale şekillerini üretir: örnek ekran çıktısı ve senaryo grafikleri (PNG).
  python sekiller_uret.py
"""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

import bakim_planlayici as bp
import senaryo_calistir as sc

PLT = {"S0": "#257de0", "S1": "#00b894", "S3": "#f47230", "S4": "#6a4ce2", "S2": "#f2a600"}
YAZI, IKINCIL, IZGARA = "#191919", "#666666", "#e5e5e5"
plt.rcParams.update({"font.family": "DejaVu Sans", "axes.edgecolor": IZGARA, "axes.labelcolor": IKINCIL,
                     "xtick.color": IKINCIL, "ytick.color": IKINCIL, "axes.spines.top": False,
                     "axes.spines.right": False})


def ekran_cikti(veri, kod=None, dosya="sekil2_ekran_ciktisi.png"):
    if kod is None:                      # örnek vaka merkezindeki (M1) ilk 2008T cihazı
        kod = next(k for k, r in veri.cihaz.iterrows() if r["model"] == "2008T" and r["merkez"] == "M1")
    metin = bp.kart_metni(bp.sorgula(veri, kod), veri)
    satir = metin.count("\n") + 1
    fig = plt.figure(figsize=(9.2, 0.128 * satir + 0.4))
    fig.patch.set_facecolor("#f7f7f7")
    fig.text(0.02, 0.98, metin, family="DejaVu Sans Mono", fontsize=8, va="top", ha="left", color=YAZI)
    fig.savefig(bp.KLASOR / dosya, dpi=200)
    plt.close(fig)


def doluluk_grafigi(aylik, dosya="sekil4_aylik_doluluk.png"):
    fig, ax = plt.subplots(figsize=(8.2, 4.0))
    ay = sorted(aylik.ay.unique())
    for s in ["S1", "S0", "S3", "S4"]:
        g = aylik[aylik.senaryo == s].set_index("ay").reindex(ay)
        ax.plot(range(len(ay)), g.mek_doluluk * 100, color=PLT[s], lw=2, marker="o", ms=4, label=s)
    ax.axhline(100, color=IKINCIL, lw=1, ls="--")
    ax.text(len(ay) - 1, 101.5, "kullanılabilir kapasite (%100)", ha="right", color=IKINCIL, fontsize=8)
    ax.set_xticks(range(len(ay)))
    ax.set_xticklabels([a[5:] for a in ay])
    ax.set_xlabel("2027, ay")
    ax.set_ylabel("Mekanik grup doluluk oranı (%)")
    ax.set_ylim(0, 112)
    ax.grid(axis="y", color=IZGARA, lw=0.8)
    ax.legend(frameon=False, ncol=4, loc="lower center", fontsize=8)
    fig.tight_layout()
    fig.savefig(bp.KLASOR / dosya, dpi=200)
    plt.close(fig)


def esik_grafigi(ozet, dosya="sekil3_ilk_dolan_esik.png"):
    fig, ax = plt.subplots(figsize=(7.2, 3.8))
    sen = ["S1", "S2", "S4", "S0", "S3"]
    ad = {"S1": "S1 r=3", "S2": "S2 r=4", "S4": "S4 yaz r=5", "S0": "S0 taban", "S3": "S3 r=6"}
    g = ozet.set_index("senaryo").loc[sen]
    saat = g.saat_once_dolan
    takvim = g.takvim_once_dolan + g.esit
    x = range(len(sen))
    ax.bar(x, takvim, color="#257de0", width=0.55, label="takvim eşiği önce doldu")
    ax.bar(x, saat, bottom=takvim, color="#f47230", width=0.55, label="saat eşiği önce doldu")
    ax.set_xticks(list(x))
    ax.set_xticklabels([ad[s] for s in sen])
    ax.set_ylabel("2027'de planlanan bakım sayısı")
    ax.grid(axis="y", color=IZGARA, lw=0.8)
    ax.set_axisbelow(True)
    ax.legend(frameon=False, fontsize=8, loc="upper left")
    fig.tight_layout()
    fig.savefig(bp.KLASOR / dosya, dpi=200)
    plt.close(fig)


if __name__ == "__main__":
    r = sc.calistir()
    ekran_cikti(r["veri"])
    doluluk_grafigi(r["aylik"])
    esik_grafigi(r["ozet"])
    print("Şekiller üretildi: sekil2_ekran_ciktisi.png, sekil3_ilk_dolan_esik.png, sekil4_aylik_doluluk.png")

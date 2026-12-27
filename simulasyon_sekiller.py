# -*- coding: utf-8 -*-
"""Rapor şekilleri ve ekran kaydı için simülasyon videosu (2025-2028).

    python simulasyon_sekiller.py            # PNG şekilleri + simulasyon_videosu.mp4
    python simulasyon_sekiller.py --video-yok
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker
import numpy as np
import pandas as pd
from matplotlib.colors import ListedColormap
from matplotlib.patches import Patch

import bakim_planlayici as bp
import simulasyon as sim

KLASOR = Path(__file__).resolve().parent
RENK_KADEME = {"A": "#a9cdf2", "B": "#6aa7e8", "C": "#257de0", "D": "#123f78"}   # tek renk, açıktan koyuya
RENK_MEK, RENK_ELEK = "#257de0", "#f47230"
METIN, IKINCIL, IZGARA, GECMIS_ZEMIN = "#191919", "#666666", "#e3e3e3", "#f2f2f2"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10, "axes.edgecolor": "#999999",
                     "axes.spines.top": False, "axes.spines.right": False, "axes.labelcolor": METIN,
                     "xtick.color": IKINCIL, "ytick.color": IKINCIL, "text.color": METIN})


def _etiket_ay(m: str) -> str:
    return f"{m[5:]}/{m[2:4]}"


def _eksen_ay(ax, ay_liste, adim=3):
    idx = list(range(0, len(ay_liste), adim))
    ax.set_xticks(idx)
    ax.set_xticklabels([_etiket_ay(ay_liste[i]) for i in idx], fontsize=8)


def _donem_zemini(ax, n_gecmis, n):
    ax.axvspan(-0.5, n_gecmis - 0.5, color=GECMIS_ZEMIN, zorder=0)
    ax.axvline(n_gecmis - 0.5, color="#999999", lw=1, ls=(0, (4, 3)), zorder=1)


def sekil_aylik(s, n_gecmis, dosya):
    a = s["aylik"]
    x = np.arange(len(a))
    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(10, 6.4), sharex=True, gridspec_kw={"height_ratios": [1.1, 1]})
    for ax in (ax1, ax2):
        _donem_zemini(ax, n_gecmis, len(a))
    alt = np.zeros(len(a))
    for k in sim.KADEMELER:
        ax1.bar(x, a[k], bottom=alt, color=RENK_KADEME[k], width=0.82, label=f"Kademe {k}", zorder=2,
                edgecolor="white", linewidth=0.6)
        alt += a[k].to_numpy()
    ax1.set_ylabel("Aylık bakım sayısı")
    ax1.yaxis.set_major_locator(matplotlib.ticker.MaxNLocator(integer=True))
    ax1.yaxis.grid(True, color=IZGARA, zorder=0)
    ax1.set_ylim(0, a["toplam"].max() * 1.22)
    ax1.legend(handles=[Patch(color=RENK_KADEME[k], label=f"Kademe {k}") for k in sim.KADEMELER], ncol=4,
               frameon=False, loc="lower left", bbox_to_anchor=(0, 1.0), fontsize=9)
    ax1.text(n_gecmis / 2 - 0.5, ax1.get_ylim()[1] * 0.95, "GEÇMİŞ (2025-2026, kayıt)", ha="center", color=IKINCIL, fontsize=9)
    ax1.text(n_gecmis + (len(a) - n_gecmis) / 2 - 0.5, ax1.get_ylim()[1] * 0.95, "GELECEK (2027-2028, plan)",
             ha="center", color=IKINCIL, fontsize=9)
    ax2.plot(x, a["mek_doluluk"] * 100, color=RENK_MEK, lw=2, zorder=3)
    ax2.plot(x, a["elek_doluluk"] * 100, color=RENK_ELEK, lw=2, zorder=3)
    ax2.axhline(100, color="#b00020", lw=1, ls=(0, (2, 2)), zorder=2)
    ax2.text(len(a) - 0.4, 101.5, "Kapasite sınırı (%100)", ha="right", color="#b00020", fontsize=8)
    ax2.text(0.2, 6, "Mekanik", color=RENK_MEK, fontsize=9, fontweight="bold")
    ax2.text(5.5, 6, "Elektronik", color="#c4511b", fontsize=9, fontweight="bold")
    ax2.set_ylim(0, 112)
    ax2.set_ylabel("Teknisyen doluluğu (%)")
    ax2.yaxis.grid(True, color=IZGARA, zorder=0)
    _eksen_ay(ax2, list(a["ay"]))
    fig.tight_layout()
    fig.savefig(dosya, dpi=170)
    plt.close(fig)


def sekil_isi(veri, s, n_gecmis, dosya):
    m = s["matris"]
    kod_sira = sorted(m.index, key=lambda k: (veri.cihaz.loc[k, "merkez"], veri.cihaz.loc[k, "model"], k))
    z = m.loc[kod_sira].to_numpy()
    cm = ListedColormap(["#ffffff", *[RENK_KADEME[k] for k in sim.KADEMELER]])
    fig, ax = plt.subplots(figsize=(10, 8.2))
    ax.imshow(z, aspect="auto", cmap=cm, vmin=0, vmax=4, interpolation="nearest")
    ax.axvline(n_gecmis - 0.5, color="#b00020", lw=1.4, ls=(0, (4, 3)))
    ax.text(n_gecmis - 0.8, -1.4, "referans tarih 31.12.2026", ha="right", color="#b00020", fontsize=8)
    ay_liste = list(m.columns)
    _eksen_ay(ax, ay_liste)
    merkezler = [veri.cihaz.loc[k, "merkez"] for k in kod_sira]
    sinir = [i for i in range(1, len(merkezler)) if merkezler[i] != merkezler[i - 1]]
    for i in sinir:
        ax.axhline(i - 0.5, color="#555555", lw=0.8)
    orta = np.mean([0, *sinir, len(merkezler)][0:2])
    uc = [0, *sinir, len(merkezler)]
    ax.set_yticks([(uc[i] + uc[i + 1] - 1) / 2 for i in range(len(uc) - 1)])
    ax.set_yticklabels([f"Merkez {merkezler[uc[i]]}" for i in range(len(uc) - 1)], fontsize=9)
    ax.set_xlabel("Ay")
    ax.spines[:].set_visible(False)
    ax.legend(handles=[Patch(facecolor=RENK_KADEME[k], label=f"Kademe {k}") for k in sim.KADEMELER],
              ncol=4, frameon=False, loc="lower center", bbox_to_anchor=(0.5, -0.1))
    ax.set_title("")
    fig.tight_layout()
    fig.savefig(dosya, dpi=170)
    plt.close(fig)


def sekil_senaryo(kars, dosya):
    fig, (a1, a2) = plt.subplots(1, 2, figsize=(10, 3.8))
    x = np.arange(len(kars))
    a1.bar(x - 0.2, kars["en_yuksek_mek_doluluk"] * 100, width=0.4, color=RENK_MEK)
    a1.bar(x + 0.2, kars["en_yuksek_elek_doluluk"] * 100, width=0.4, color=RENK_ELEK)
    a1.axhline(100, color="#b00020", lw=1, ls=(0, (2, 2)))
    a1.set_xticks(x)
    a1.set_xticklabels(kars["senaryo"])
    a1.set_ylim(0, 115)
    a1.set_ylabel("En yüksek aylık doluluk (%)")
    a1.text(-0.45, 106, "Mekanik", color=RENK_MEK, fontsize=9, fontweight="bold")
    a1.text(0.55, 106, "Elektronik", color="#c4511b", fontsize=9, fontweight="bold")
    a1.yaxis.grid(True, color=IZGARA)
    a1.set_axisbelow(True)
    a2.bar(x, kars["maliyet_tl"] / 1e6, color=RENK_KADEME["C"], width=0.55)
    for i, v in enumerate(kars["maliyet_tl"] / 1e6):
        a2.text(i, v + 0.05, f"{v:.2f}".replace(".", ","), ha="center", fontsize=9)
    a2.set_xticks(x)
    a2.set_xticklabels(kars["senaryo"])
    a2.set_ylim(0, kars["maliyet_tl"].max() / 1e6 * 1.15)
    a2.set_ylabel("24 aylık bakım maliyeti (milyon TL)")
    a2.yaxis.grid(True, color=IZGARA)
    a2.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(dosya, dpi=170)
    plt.close(fig)


# ------------------------------------------------------------------------------ video
def _kare(veri, s, n_gecmis, i, kod_sira, z_tam, ariza=None):
    a, ay_liste = s["aylik"], list(s["aylik"]["ay"])
    n = len(a)
    fig = plt.figure(figsize=(12.8, 7.2), dpi=100)
    gs = fig.add_gridspec(3, 2, width_ratios=[1.05, 1], height_ratios=[0.01, 1, 1], hspace=0.42, wspace=0.18,
                          left=0.06, right=0.97, top=0.78, bottom=0.07)
    donem = a["donem"].iloc[i]
    fig.text(0.06, 0.945, f"Hemodiyaliz cihazı bakım simülasyonu  |  {ay_liste[i][5:]}.{ay_liste[i][:4]}", fontsize=17,
             fontweight="bold", va="center")
    fig.text(0.06, 0.903, "Örnek vaka: veriler yapaydır, gerçek hastane verisi değildir", fontsize=9, color=IKINCIL, va="center")
    gecen = a.iloc[: i + 1]
    kpi = [("Dönem", "GEÇMİŞ (kayıt)" if donem.startswith("Geç") else "GELECEK (plan)"),
           ("Bu ay bakım", f"{int(a['toplam'].iloc[i])}"),
           ("Toplam bakım", f"{int(gecen['toplam'].sum())}"),
           ("Kümülatif maliyet", f"{gecen['maliyet_tl'].sum() / 1e6:.2f} milyon TL".replace(".", ",")),
           ("Mekanik doluluk", f"%{a['mek_doluluk'].iloc[i] * 100:.0f}"),
           ("Elektronik doluluk", f"%{a['elek_doluluk'].iloc[i] * 100:.0f}")]
    for j, (b, d) in enumerate(kpi):
        xk = 0.06 + j * 0.155
        fig.text(xk, 0.862, b, fontsize=8.5, color=IKINCIL, va="center")
        renk = "#b00020" if (b.startswith("Elektronik") or b.startswith("Mekanik")) and float(d[1:]) >= 95 else METIN
        fig.text(xk, 0.825, d, fontsize=13, fontweight="bold", color=renk, va="center")
    # ısı haritası (şimdiye kadar)
    ax = fig.add_subplot(gs[1:, 0])
    cm = ListedColormap(["#ffffff", *[RENK_KADEME[k] for k in sim.KADEMELER]])
    z = np.full_like(z_tam, 0, dtype=float)
    z[:, : i + 1] = z_tam[:, : i + 1]
    maske = np.ma.masked_where(np.broadcast_to(np.arange(n)[None, :] > i, z.shape), z)
    ax.imshow(np.full_like(z_tam, 0), aspect="auto", cmap=ListedColormap(["#f7f7f7"]), vmin=0, vmax=1)
    ax.imshow(maske, aspect="auto", cmap=cm, vmin=0, vmax=4, interpolation="nearest")
    ax.axvline(i, color="#b00020", lw=1.6)
    ax.axvline(n_gecmis - 0.5, color="#555555", lw=1, ls=(0, (4, 3)))
    if ariza is not None and len(ariza):                     # isteğe bağlı: simüle arıza işaretleri (çarpı)
        satir = {k: j for j, k in enumerate(kod_sira)}
        ay_idx = {m: j for j, m in enumerate(ay_liste)}
        xs, ys = [], []
        for r in ariza.itertuples():
            j = ay_idx.get(r.ay)
            if j is not None and j <= i and r.kod in satir:
                xs.append(j)
                ys.append(satir[r.kod])
        ax.scatter(xs, ys, marker="x", s=18, color="#191919", linewidths=1.3, zorder=6)
    _eksen_ay(ax, ay_liste, 6)
    merkezler = [veri.cihaz.loc[k, "merkez"] for k in kod_sira]
    uc = [0, *[j for j in range(1, len(merkezler)) if merkezler[j] != merkezler[j - 1]], len(merkezler)]
    for u in uc[1:-1]:
        ax.axhline(u - 0.5, color="#555555", lw=0.8)
    ax.set_yticks([(uc[j] + uc[j + 1] - 1) / 2 for j in range(len(uc) - 1)])
    ax.set_yticklabels([f"Merkez {merkezler[uc[j]]}" for j in range(len(uc) - 1)], fontsize=8)
    ax.set_title("Cihaz × ay bakım takvimi (70 cihaz)" + ("  |  çarpı: simüle arıza" if ariza is not None else ""),
                 fontsize=10, loc="left")
    ax.spines[:].set_visible(False)
    ax.legend(handles=[Patch(facecolor=RENK_KADEME[k], label=k) for k in sim.KADEMELER], ncol=4, frameon=False,
              loc="lower center", bbox_to_anchor=(0.5, -0.13), fontsize=8, title="Kademe", title_fontsize=8)
    # aylık bakım sayısı
    ax1 = fig.add_subplot(gs[1, 1])
    _donem_zemini(ax1, n_gecmis, n)
    x = np.arange(n)
    alt = np.zeros(n)
    for k in sim.KADEMELER:
        v = a[k].to_numpy().astype(float).copy()
        v[i + 1:] = 0
        ax1.bar(x, v, bottom=alt, color=RENK_KADEME[k], width=0.82, edgecolor="white", linewidth=0.5, zorder=2)
        alt += v
    ax1.axvline(i, color="#b00020", lw=1.2, zorder=3)
    ax1.set_xlim(-0.5, n - 0.5)
    ax1.set_ylim(0, a["toplam"].max() * 1.15)
    ax1.set_ylabel("Bakım sayısı", fontsize=9)
    ax1.set_title("Aylık bakım sayısı", fontsize=10, loc="left")
    _eksen_ay(ax1, ay_liste, 6)
    ax1.yaxis.grid(True, color=IZGARA, zorder=0)
    # doluluk
    ax2 = fig.add_subplot(gs[2, 1])
    _donem_zemini(ax2, n_gecmis, n)
    ax2.plot(x[: i + 1], a["mek_doluluk"].iloc[: i + 1] * 100, color=RENK_MEK, lw=2, zorder=3)
    ax2.plot(x[: i + 1], a["elek_doluluk"].iloc[: i + 1] * 100, color=RENK_ELEK, lw=2, zorder=3)
    ax2.axhline(100, color="#b00020", lw=1, ls=(0, (2, 2)))
    ax2.axvline(i, color="#b00020", lw=1.2, zorder=3)
    ax2.text(n - 0.6, 102, "kapasite sınırı", ha="right", color="#b00020", fontsize=8)
    ax2.text(0.2, 6, "Mekanik", color=RENK_MEK, fontsize=9, fontweight="bold")
    ax2.text(7, 6, "Elektronik", color="#c4511b", fontsize=9, fontweight="bold")
    ax2.set_xlim(-0.5, n - 0.5)
    ax2.set_ylim(0, 115)
    ax2.set_ylabel("Doluluk (%)", fontsize=9)
    ax2.set_title("Teknisyen kapasitesi doluluğu", fontsize=10, loc="left")
    _eksen_ay(ax2, ay_liste, 6)
    ax2.yaxis.grid(True, color=IZGARA, zorder=0)
    fig.canvas.draw()
    kare = np.asarray(fig.canvas.buffer_rgba())[:, :, :3].copy()
    plt.close(fig)
    return kare


def video(veri, s, n_gecmis, dosya, fps=2):
    m = s["matris"]
    kod_sira = sorted(m.index, key=lambda k: (veri.cihaz.loc[k, "merkez"], veri.cihaz.loc[k, "model"], k))
    z_tam = m.loc[kod_sira].to_numpy()
    n = len(s["aylik"])
    cmd = ["ffmpeg", "-y", "-loglevel", "error", "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", "1280x720",
           "-r", str(fps), "-i", "-", "-c:v", "libx264", "-preset", "veryfast", "-crf", "20",
           "-pix_fmt", "yuv420p", str(dosya)]
    p = subprocess.Popen(cmd, stdin=subprocess.PIPE)
    for i in range(n):
        p.stdin.write(_kare(veri, s, n_gecmis, i, kod_sira, z_tam).tobytes())
    son = _kare(veri, s, n_gecmis, n - 1, kod_sira, z_tam).tobytes()
    for _ in range(fps * 3):
        p.stdin.write(son)
    p.stdin.close()
    p.wait()


def ana(video_var=True):
    veri = bp.Veri()
    s = sim.simule_et(veri, "S0")
    n_gecmis = int((s["aylik"]["donem"].str.startswith("Geç")).sum())
    kars = sim.senaryo_karsilastir(veri)
    sekil_aylik(s, n_gecmis, KLASOR / "sekil5_aylik_48ay.png")
    sekil_isi(veri, s, n_gecmis, KLASOR / "sekil6_cihaz_ay_takvimi.png")
    sekil_senaryo(kars, KLASOR / "sekil7_senaryo_24ay.png")
    if video_var:
        video(veri, s, n_gecmis, KLASOR / "simulasyon_videosu.mp4")
    return s


if __name__ == "__main__":
    ana("--video-yok" not in sys.argv)
    print("tamam")

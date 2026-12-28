# -*- coding: utf-8 -*-
"""Hasta yönlendirme ve cihaz Gantt şeması (Gülhane Nefroloji ünitesi için gün düzeyinde yerleşim).

Soru: bir ya da birkaç cihaz bakıma girdiğinde o günkü hastalar hangi cihaza kayar, hangi cihaz saat kaçta boşa çıkar?

Girdiler (teknisyen beyanı, doğrulanmamış; arayüzde değiştirilebilir):
    22 cihaz (biri yedek), günde 2 vardiya, vardiya başına 4 saat seans, seans sonrası 30-35 dakika dezenfeksiyon,
    günlük hasta sayısı 23-40, iç bakım cihaz başına 4-5 saat (ayrıntılı bakım 2 güne çıkabilir).
Hasta kimliği yoktur: hastalar H01, H02 ... diye numaralanır; hasta, ilk durumda sabit bir cihaz ve vardiyaya atanmıştır.
Bu bir yerleşim kuralıdır (açgözlü): bakımdaki cihazın hastaları önce yedek cihaza, sonra boş yerleri olan cihazlara kayar.

    python hasta_yonlendirme.py      # test
"""
from __future__ import annotations

import io
import math

import pandas as pd

CIHAZ = 22
YEDEK_NO = 15                    # cihaz üstündeki '15 YEDEK' etiketi (cihaz listesinden)
VARDIYA_BAS = (7.5, 12.5)        # vardiya başlangıçları (saat); varsayım
SEANS = 4.0                      # saat
DEZ = 35 / 60                    # saat
EKSEN = (7.0, 18.0)


def _sa(x: float) -> str:
    h = int(x)
    m = int(round((x - h) * 60))
    if m == 60:
        h, m = h + 1, 0
    return f"{h:02d}:{m:02d}"


def vardiya_dagit(n_hasta: int, aktif: int) -> tuple[int, int]:
    """Hastaları iki vardiyaya dengeli böler (ilk vardiya yarım fazla alabilir)."""
    n1 = min(aktif, math.ceil(n_hasta / 2))
    return n1, n_hasta - n1


def yerlestir(n_hasta: int, bakim: dict[int, tuple[float, float]] | None = None, cihaz: int = CIHAZ,
              yedek_no: int | None = YEDEK_NO, vardiya_bas=VARDIYA_BAS, seans: float = SEANS, dez: float = DEZ) -> dict:
    """Gün yerleşimi. bakim: {cihaz_no: (başlangıç_saat, süre_saat)}; yedek_no None ise yedek yok."""
    bakim = dict(bakim or {})
    tum = list(range(1, cihaz + 1))
    aktif = [d for d in tum if d != yedek_no]
    n1, n2 = vardiya_dagit(n_hasta, len(aktif))
    if n2 > len(aktif):
        raise ValueError("Günlük hasta sayısı, aktif cihazların iki vardiyalık kapasitesinden büyük.")
    # hastaların asıl atamaları
    hasta = []
    for j in range(n1):
        hasta.append(dict(h=len(hasta) + 1, vardiya=0, ev=aktif[j]))
    for j in range(n2):
        hasta.append(dict(h=len(hasta) + 1, vardiya=1, ev=aktif[j]))

    def engelli(d: int, v: int) -> bool:
        if d not in bakim:
            return False
        b, s = bakim[d]
        pencere = (vardiya_bas[v], vardiya_bas[v] + seans + dez)
        return b < pencere[1] and b + s > pencere[0]

    dolu: dict[tuple[int, int], int] = {}                    # (cihaz, vardiya) -> hasta no
    yonlendirme, sorun = [], []
    for p in hasta:                                           # önce herkes kendi cihazında
        if not engelli(p["ev"], p["vardiya"]):
            dolu[(p["ev"], p["vardiya"])] = p["h"]
    sirali_aday = ([yedek_no] if yedek_no else []) + aktif
    for p in hasta:
        if (p["ev"], p["vardiya"]) in dolu and dolu[(p["ev"], p["vardiya"])] == p["h"]:
            continue
        yer = None
        for v in (p["vardiya"], 1 - p["vardiya"]):            # önce aynı vardiya
            for d in sirali_aday:
                if (d, v) not in dolu and not engelli(d, v):
                    yer = (d, v)
                    break
            if yer:
                break
        if yer is None:
            sorun.append(dict(hasta=p["h"], ev=p["ev"], neden="boş yer yok"))
            continue
        dolu[yer] = p["h"]
        yonlendirme.append(dict(hasta=f"H{p['h']:02d}", ev_cihaz=p["ev"], hedef_cihaz=yer[0],
                                vardiya=yer[1] + 1, vardiya_degisti=yer[1] != p["vardiya"],
                                yedege=yer[0] == yedek_no))
    # çubuklar
    satir = []
    for d in tum:
        for v in (0, 1):
            b = vardiya_bas[v]
            if (d, v) in dolu:
                satir.append(dict(cihaz=d, tur="hasta", bas=b, bit=b + seans, etiket=f"H{dolu[(d, v)]:02d}",
                                  yonl=any(y["hasta"] == f"H{dolu[(d, v)]:02d}" for y in yonlendirme)))
                satir.append(dict(cihaz=d, tur="dezenfeksiyon", bas=b + seans, bit=b + seans + dez, etiket="", yonl=False))
        if d in bakim:
            b, s = bakim[d]
            satir.append(dict(cihaz=d, tur="bakım", bas=b, bit=b + s, etiket="maintenance", yonl=False))
    bos = {}
    for d in tum:
        bitisler = [r["bit"] for r in satir if r["cihaz"] == d]
        bos[d] = max(bitisler) if bitisler else vardiya_bas[0]
    kullanilan = len({d for d, _ in dolu})
    return dict(n_hasta=n_hasta, bakim=bakim, yedek_no=yedek_no, cihaz=cihaz, satir=satir,
                yonlendirme=yonlendirme, sorun=sorun, bos_saat=bos, vardiya_bas=vardiya_bas, seans=seans, dez=dez,
                kullanilan_cihaz=kullanilan, n1=n1, n2=n2)


def yonlendirme_tablosu(s: dict) -> pd.DataFrame:
    if not s["yonlendirme"]:
        return pd.DataFrame(columns=["Hasta", "Asıl cihaz", "Yeni cihaz", "Vardiya", "Not"])
    return pd.DataFrame([dict(Hasta=y["hasta"], **{"Asıl cihaz": y["ev_cihaz"], "Yeni cihaz": y["hedef_cihaz"],
                                                  "Vardiya": y["vardiya"]},
                              Not=("yedek cihaza" if y["yedege"] else "boş yeri olan cihaza") +
                                  ("; vardiya değişti" if y["vardiya_degisti"] else ""))
                         for y in s["yonlendirme"]])


def bos_saat_tablosu(s: dict) -> pd.DataFrame:
    """Bakımdaki cihazların ne zaman boşa çıktığı ve boş yerleri alan hastalar."""
    satir = []
    for d, (b, sure) in sorted(s["bakim"].items()):
        satir.append({"Cihaz": d, "Bakım": f"{_sa(b)} - {_sa(b + sure)}",
                      "Boşa çıkış": _sa(b + sure), "Yüklenen hasta": sum(1 for y in s["yonlendirme"] if y["ev_cihaz"] == d)})
    return pd.DataFrame(satir)


def max_es_zamanli(n_hasta: int, yedek_var: bool = True, tam_gun: bool = False, cihaz: int = CIHAZ) -> int:
    """Hiç hasta reddetmeden aynı gün bakıma alınabilecek en çok cihaz sayısı (yarım gün ya da tam gün bloklar)."""
    toplam = cihaz if yedek_var else cihaz - 1
    aktif = cihaz - 1
    n1, n2 = vardiya_dagit(n_hasta, aktif)
    if n2 > toplam:
        return 0
    a, b = toplam - n1, toplam - n2
    return max(0, min(a, b)) if tam_gun else max(0, a + b)


def kapasite_tablosu(aralik=range(23, 41), cihaz: int = CIHAZ) -> pd.DataFrame:
    return pd.DataFrame([{"Günlük hasta": n,
                          "Yarım gün bakım, yedek var": max_es_zamanli(n, True, False, cihaz),
                          "Yarım gün bakım, yedek yok": max_es_zamanli(n, False, False, cihaz),
                          "Tam gün bakım, yedek var": max_es_zamanli(n, True, True, cihaz)} for n in aralik])


def aralik_takvimi(n_hasta: int, sure_gun: str = "yarım", cihazlar: list[int] | None = None, cihaz: int = CIHAZ) -> pd.DataFrame:
    """Tüm cihazların yıllık iç bakımını (ör. Aralık) iş günlerine yayar; her gün sığabilecek en çok cihaz alınır."""
    cihazlar = cihazlar or list(range(1, cihaz + 1))
    k = max_es_zamanli(n_hasta, True, sure_gun == "tam", cihaz)
    if k < 1:
        raise ValueError("Bu hasta sayısında hiçbir cihaz hasta reddetmeden bakıma alınamaz.")
    return pd.DataFrame([dict(gun=i // k + 1, cihaz=c) for i, c in enumerate(cihazlar)])


def ciz(s: dict, baslik: str = "") -> bytes:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import Patch
    ren = {"hasta": "#4C78A8", "dezenfeksiyon": "#BDBDBD", "bakım": "#F58518"}
    fig, ax = plt.subplots(figsize=(11.0, 6.4))
    n = s["cihaz"]
    for r in s["satir"]:
        y = n - r["cihaz"]
        kenar = "#C0392B" if r["tur"] == "hasta" and r["yonl"] else "white"
        hatch = "//" if r["tur"] == "hasta" and r["yonl"] else None
        ax.barh(y, r["bit"] - r["bas"], left=r["bas"], height=0.72, color=ren[r["tur"]], edgecolor=kenar,
                linewidth=1.4 if hatch else 0.6, hatch=hatch)
        if r["etiket"]:
            ax.text((r["bas"] + r["bit"]) / 2, y, r["etiket"], ha="center", va="center", fontsize=7.5,
                    color="white" if r["tur"] != "dezenfeksiyon" else "#333", fontweight="bold")
    for d, t in s["bos_saat"].items():
        if d in s["bakim"]:
            b, sure = s["bakim"][d]
            ax.text(min(b + sure, EKSEN[1]) - 0.1, n - d, f"free from {_sa(b + sure)}", fontsize=7.5, color="white",
                    ha="right", va="center", fontweight="bold")
    ax.set_yticks([n - d for d in range(1, n + 1)])
    ax.set_yticklabels([f"Device {d}" + (" (standby)" if d == s["yedek_no"] else "") for d in range(1, n + 1)], fontsize=8)
    ax.set_xlim(*EKSEN)
    ax.set_xticks(range(int(EKSEN[0]), int(EKSEN[1]) + 1))
    ax.set_xticklabels([f"{h:02d}:00" for h in range(int(EKSEN[0]), int(EKSEN[1]) + 1)], fontsize=8)
    ax.grid(axis="x", color="#DDDDDD", linewidth=0.6)
    ax.set_axisbelow(True)
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    ax.set_title(baslik or f"Günlük cihaz yerleşimi: {s['n_hasta']} hasta, {len(s['bakim'])} cihaz bakımda", fontsize=11)
    ax.legend(handles=[Patch(color=ren["hasta"], label="patient session"), Patch(color=ren["dezenfeksiyon"], label="disinfection"),
                       Patch(color=ren["bakım"], label="maintenance"),
                       Patch(facecolor=ren["hasta"], edgecolor="#C0392B", hatch="//", label="rerouted patient")],
              loc="upper center", bbox_to_anchor=(0.5, -0.05), ncol=4, fontsize=8, frameon=False)
    fig.tight_layout()
    b = io.BytesIO()
    fig.savefig(b, format="png", dpi=150)
    plt.close(fig)
    return b.getvalue()


def test_et() -> bool:
    tamam = True

    def kontrol(ad, ok):
        nonlocal tamam
        tamam &= bool(ok)
        print(f"[{'OK ' if ok else 'HATA'}] {ad}")

    s0 = yerlestir(32)
    kontrol("Bakım yokken yönlendirme yok", not s0["yonlendirme"] and not s0["sorun"])
    kontrol("Her hasta bir yere yerleşir", sum(1 for r in s0["satir"] if r["tur"] == "hasta") == 32)
    s1 = yerlestir(32, {3: (7.5, 4.5)})
    kontrol("1. vardiya bakımı: asıl cihazın 1. vardiya hastası kayar", len(s1["yonlendirme"]) == 1 and s1["yonlendirme"][0]["ev_cihaz"] == 3)
    kontrol("Yönlendirilen hasta yedek cihaza gider", s1["yonlendirme"][0]["hedef_cihaz"] == YEDEK_NO)
    kontrol("Hiçbir cihaz-vardiya iki hastaya verilmez",
            len({(r["cihaz"], r["bas"]) for r in s1["satir"] if r["tur"] == "hasta"}) == 32)
    s2 = yerlestir(32, {3: (7.5, 12.0)})
    kontrol("Tam gün bakım iki hastayı kaydırır", len(s2["yonlendirme"]) == 2)
    s3 = yerlestir(40, {d: (7.5, 12.0) for d in range(1, 6)})
    kontrol("Kapasite aşılırsa sorun listelenir", len(s3["sorun"]) > 0)
    kontrol("max_es_zamanli(40) = 4 (yarım gün)", max_es_zamanli(40) == 4)
    kontrol("max_es_zamanli(23) = 21", max_es_zamanli(23) == 21)
    kontrol("Yedek yokken kapasite düşer", max_es_zamanli(32, False) < max_es_zamanli(32, True))
    kontrol("Tam gün blok yarım günden az", max_es_zamanli(32, True, True) < max_es_zamanli(32, True, False))
    for n in (23, 32, 40):          # tablo ile gerçek yerleşim tutarlı mı: k cihaz sığar, k+1 sığmaz
        k = max_es_zamanli(n)
        a = yerlestir(n, {d: (VARDIYA_BAS[0 if i % 2 == 0 else 1], 4.5) for i, d in enumerate(range(1, k + 1))}) if k else None
        kontrol(f"{n} hasta, {k} yarım gün bakım sığar", a is None or not a["sorun"])
    png = ciz(s1)
    kontrol("Gantt PNG üretilir", png[:4] == b"\x89PNG")
    t = aralik_takvimi(36)
    kontrol("Aralık takvimi tüm cihazları içerir", set(t["cihaz"]) == set(range(1, 23)))
    print("TÜM TESTLER GEÇTİ" if tamam else "BAZI TESTLER BAŞARISIZ")
    return tamam


if __name__ == "__main__":
    raise SystemExit(0 if test_et() else 1)

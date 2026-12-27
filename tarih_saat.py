# -*- coding: utf-8 -*-
"""Tarih + çalışma saati girişi: bu tarihte ve bu saat sayacıyla hangi bakım kademesi geçerli?

Kullanıcı bir cihaz tipini (profil), değerlendirme tarihini, son bakım kayıtlarını (tarih ve o andaki saat
sayacı), güncel saat sayacını ve günlük kullanımı girer. Motor, bakim_planlayici.py içindeki çift eşik
kuralını (takvim ya da saat, hangisi önce dolarsa) aynen kullanır; burada yalnızca giriş-çıkış katmanı vardır.

Bu dosya ekran çizmez. app.py (Streamlit) ve komut satırı aynı işlevleri çağırır.

Komut satırı denemesi:
    python tarih_saat.py            # örnek bir hesap yazdırır ve testleri çalıştırır
"""
from __future__ import annotations

import io
from datetime import date, timedelta

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

import bakim_planlayici as bp

SIRA = bp.SIRA
RENK = {"A": "#a9cdf2", "B": "#6aa7e8", "C": "#257de0", "D": "#123f78"}
METIN, IKINCIL, IZGARA, GECMIS_ZEMIN = "#191919", "#666666", "#e3e3e3", "#f2f2f2"
DURUM_RENK = {"Gecikmiş": "#b00020", "Bugün": "#c2410c", "Yaklaşıyor": "#92400e", "Planlı": "#166534"}
YAKLASMA_GUN = 30


def saat_oranindan_r(veri: bp.Veri, saat_gun: float) -> float:
    """Günlük makine saatini planlayıcının r (hasta/cihaz oranı) karşılığına çevirir."""
    return saat_gun / bp.gunluk_kullanim(1.0, veri.par)


def kullanim_olustur(veri: bp.Veri, saat_gun: float) -> bp.Kullanim:
    """Sabit günlük kullanım için saat sayacı dizisi (planlayıcıyla aynı sınıf)."""
    r = saat_oranindan_r(veri, saat_gun)
    return bp.Kullanim.al(("giris", round(r, 6)), lambda d: r, veri.par)


def profil_listesi(veri: bp.Veri) -> dict[str, str]:
    """profil kodu -> görünen ad (aile adı)."""
    return {p: f"{p}: {veri.aile_profil.loc[p, 'aile_adi']}" for p in veri.aile_profil.index}


def _durum_etiketi(kalan_gun: int) -> str:
    if kalan_gun < 0:
        return "Gecikmiş"
    if kalan_gun == 0:
        return "Bugün"
    if kalan_gun <= YAKLASMA_GUN:
        return "Yaklaşıyor"
    return "Planlı"


def gecerli_kayitlar(veri: bp.Veri, profil: str, son_tarih: date, son_saat: float,
                     ayri: dict | None = None) -> dict:
    """Her kademe için son yapılma (tarih, saat). `ayri` verilirse o kademeler ayrı girilmiştir.

    Varsayılan: son bakım tüm kademeleri kapsıyor kabul edilir (örnek senaryo)."""
    son = {k: (son_tarih, float(son_saat)) for k in veri.kad[profil]}
    for k, (t, h) in (ayri or {}).items():
        if k in son and t is not None:
            son[k] = (t, float(h))
    return son


def hesapla(veri: bp.Veri, profil: str, degerlendirme: date, son: dict, guncel_saat: float,
            saat_gun: float) -> dict:
    """Bir cihaz için tarih + saat sorgusu.

    Döner: satirlar (kademe başına), gecerli (şu an dolmuş en üst kademe ya da None), siradaki (en yakın kademe).
    """
    kad = veri.kad[profil]
    for k, (t, h) in son.items():
        if t > degerlendirme:
            raise ValueError(f"{k} kademesi için son bakım tarihi değerlendirme tarihinden sonra olamaz.")
        if h > guncel_saat:
            raise ValueError(f"{k} kademesi için son bakımdaki saat sayacı güncel sayaçtan büyük olamaz.")
    if saat_gun <= 0:
        raise ValueError("Günlük kullanım saati sıfırdan büyük olmalıdır.")
    ku = kullanim_olustur(veri, saat_gun)
    durum = bp.Durum("GİRİŞ", profil, "-", min(t for t, _ in son.values()), degerlendirme, float(guncel_saat),
                     dict(son), 0, [], "", "")
    satirlar = []
    for a in bp.kademe_tarihleri(durum, kad, ku):
        k = a["kademe"]
        t_son, h_son = son[k]
        o = kad[k]
        gecen_gun = (degerlendirme - t_son).days
        gecen_saat = guncel_saat - h_son
        kalan_gun = (a["tarih"] - degerlendirme).days
        satirlar.append(dict(
            kademe=k, takvim_esigi_gun=o["takvim"], saat_esigi=o["saat"], gecen_gun=gecen_gun,
            gecen_saat=round(gecen_saat), takvim_doluluk=gecen_gun / o["takvim"],
            saat_doluluk=None if o["saat"] is None else gecen_saat / o["saat"],
            takvim_tarihi=a["takvim"], saat_tarihi=a["saat"], gecerli_tarih=a["tarih"], ilk=a["ilk"],
            kalan_gun=kalan_gun,
            kalan_saat=None if o["saat"] is None else round(o["saat"] - gecen_saat),
            durum=_durum_etiketi(kalan_gun), mek=o["mek"], elek=o["elek"], sure=o["sure"],
            maliyet=o["maliyet"], gorev=o["gorev"]))
    dolmus = [s for s in satirlar if s["kalan_gun"] <= 0]
    gecerli = max(dolmus, key=lambda s: SIRA[s["kademe"]]) if dolmus else None
    siradaki = bp.siradaki(durum, kad, ku)
    return dict(satirlar=satirlar, gecerli=gecerli, siradaki=siradaki, ku=ku, durum=durum, kad=kad,
                saat_gun=saat_gun, degerlendirme=degerlendirme, guncel_saat=float(guncel_saat), son=dict(son))


def ileri_sar(veri: bp.Veri, sonuc: dict, ay: int = 24) -> list[dict]:
    """Değerlendirme tarihinden `ay` ay sonrasına kadar kademeleri sırayla uygular (zamanında yapıldığı varsayımı).

    Gecikmiş bakım değerlendirme tarihinde yapılmış sayılır."""
    d = sonuc["durum"].kopya()
    ku, kad = sonuc["ku"], sonuc["kad"]
    son_tarih = sonuc["degerlendirme"] + timedelta(days=round(ay * 30.4375))
    olaylar = []
    for _ in range(500):
        s = bp.siradaki(d, kad, ku)
        t = max(s["tarih"], d.now)
        if t > son_tarih:
            break
        # t gününde dolmuş birden çok kademe varsa üst kademe alt kademeleri kapsar: yalnızca en üstü uygulanır
        dolu = [a for a in bp.kademe_tarihleri(d, kad, ku) if a["tarih"] <= t]
        s = max(dolu, key=lambda a: SIRA[a["kademe"]]) if dolu else s
        bp.uygula(d, s["kademe"], t, ku, kad)
        o = kad[s["kademe"]]
        olaylar.append(dict(tarih=t, kademe=s["kademe"], saat_sayaci=round(d.c), ilk=s["ilk"],
                            mek=o["mek"], elek=o["elek"], sure=o["sure"], maliyet=o["maliyet"]))
    return olaylar


def doluluk_serisi(sonuc: dict, olaylar: list[dict], gun_oncesi: int | None = None, ay: int = 24):
    """Kademe başına günlük 'eşik doluluğu' (1,0 = bakım zamanı). Geçmiş kısım girilen son bakımdan başlar.

    Doluluk = max(takvim doluluğu, saat doluluğu); hangisi önce dolarsa o belirler. Bakım günü sıfırlanır."""
    ev, u, c0 = sonuc["degerlendirme"], sonuc["saat_gun"], sonuc["guncel_saat"]
    ilk = min(t for t, _ in sonuc["son"].values())
    if gun_oncesi is not None:
        ilk = max(ilk, ev - timedelta(days=gun_oncesi))
    bitis = ev + timedelta(days=round(ay * 30.4375))
    gunler = [ilk + timedelta(days=i) for i in range((bitis - ilk).days + 1)]

    def saat(d):
        return c0 + u * (d - ev).days

    seri = {}
    for k, o in sonuc["kad"].items():
        sifir = [sonuc["son"][k]]
        sifir += [(e["tarih"], saat(e["tarih"])) for e in olaylar if SIRA[e["kademe"]] >= SIRA[k]]
        y, j = [], 0
        for d in gunler:
            while j + 1 < len(sifir) and sifir[j + 1][0] <= d:
                j += 1
            t0, h0 = sifir[j]
            if d < t0:
                y.append(np.nan)
                continue
            tak = (d - t0).days / o["takvim"]
            sa = 0.0 if o["saat"] is None else (saat(d) - h0) / o["saat"]
            y.append(max(tak, sa))
        seri[k] = np.array(y, dtype=float)
    return gunler, seri


def _eksen_tarih(ax, gunler):
    n = len(gunler)
    adim = max(1, n // 8)
    idx = list(range(0, n, adim))
    ax.set_xticks(idx)
    ax.set_xticklabels([gunler[i].strftime("%m/%y") for i in idx], fontsize=8)


def kare(sonuc: dict, olaylar: list[dict], gunler, seri, i: int, baslik: str = "") -> bytes:
    """i. günü gösteren tek kare (PNG baytları). i = len(gunler)-1 olunca tüm grafik görünür."""
    ev = sonuc["degerlendirme"]
    ev_i = (ev - gunler[0]).days
    i = max(0, min(i, len(gunler) - 1))
    fig, ax = plt.subplots(figsize=(11, 4.6), dpi=100)
    ax.axvspan(0, ev_i, color=GECMIS_ZEMIN, zorder=0)
    ax.axvline(ev_i, color="#555555", lw=1, ls=(0, (4, 3)), zorder=1)
    ax.axhline(1.0, color="#b00020", lw=1, ls=(0, (2, 2)), zorder=1)
    ax.text(len(gunler) - 1, 1.02, "bakım zamanı", ha="right", va="bottom", fontsize=8, color="#b00020")
    zirve = 1.15
    for k, y in seri.items():
        yy = np.where(np.arange(len(y)) <= i, y, np.nan)
        zirve = max(zirve, float(np.nanmax(yy)) * 1.05 if not np.all(np.isnan(yy)) else zirve)
        ax.plot(np.arange(len(y)), yy, color=RENK[k], lw=2, label=f"Kademe {k}", zorder=3)
    for e in olaylar:
        j = (e["tarih"] - gunler[0]).days
        if j <= i:
            ax.scatter([j], [1.0], marker="o", s=42, color=RENK[e["kademe"]], edgecolor="white", linewidth=1.2, zorder=5)
    ax.set_xlim(0, len(gunler) - 1)
    ax.set_ylim(0, min(zirve, 3.0))
    ust = min(zirve, 3.0)
    ax.set_yticks([0, 0.25, 0.5, 0.75, 1.0] + [v for v in (1.5, 2.0, 2.5, 3.0) if v <= ust])
    ax.set_yticklabels([f"%{int(round(v * 100))}" for v in ax.get_yticks()])
    _eksen_tarih(ax, gunler)
    ax.grid(axis="y", color=IZGARA, lw=0.7)
    ax.set_ylabel("Eşik doluluğu (takvim ya da saat, hangisi önce)")
    ax.spines[["top", "right"]].set_visible(False)
    ax.legend(ncol=len(seri), frameon=False, loc="upper left", fontsize=8)
    ax.set_title((baslik + "  |  " if baslik else "") + gunler[i].strftime("%d.%m.%Y") +
                 ("  (geçmiş)" if i <= ev_i else "  (tahmin)"), fontsize=10, loc="left")
    tam = io.BytesIO()
    fig.savefig(tam, format="png", bbox_inches="tight")
    plt.close(fig)
    return tam.getvalue()


def ozet_cumlesi(sonuc: dict) -> str:
    g, s = sonuc["gecerli"], sonuc["siradaki"]
    if g is not None:
        ilk = {"takvim": "takvim eşiği", "saat": "saat eşiği", "eşzamanlı": "iki eşik aynı gün"}[g["ilk"]]
        return (f"Bu tarihte {g['kademe']} kademesi bakımı zamanı gelmiş ({ilk} önce doldu). "
                f"Üst kademe alt kademeleri de kapsar.")
    return (f"Bu tarihte dolmuş kademe yok. Sıradaki: {s['kademe']} kademesi, "
            f"{s['tarih'].strftime('%d.%m.%Y')} ({(s['tarih'] - sonuc['degerlendirme']).days} gün sonra).")


# --------------------------------------------------------------------------------------
def test_et() -> bool:
    veri = bp.Veri()
    tamam = True

    def kontrol(ad, ok):
        nonlocal tamam
        tamam &= bool(ok)
        print(f"[{'OK ' if ok else 'HATA'}] {ad}")

    ev = date(2027, 3, 1)
    # 2008K: A 91 gün/1000 saat, C 365/4000, D 730/8000. Son bakım 2027-01-01, sayaç 10000.
    son = gecerli_kayitlar(veri, "2008K", date(2027, 1, 1), 10000)
    # Günlük 20 saat: 59 günde 1180 saat -> A'nın saat eşiği (1000) takvimden (91 gün) önce dolar.
    s = hesapla(veri, "2008K", ev, son, 10000 + 59 * 20, 20)
    a = next(x for x in s["satirlar"] if x["kademe"] == "A")
    kontrol("A kademesinde saat eşiği önce doldu", a["ilk"] == "saat" and a["kalan_gun"] <= 0)
    kontrol("Geçerli kademe A", s["gecerli"]["kademe"] == "A")
    # Günlük 5 saat: 59 günde 295 saat; takvim 91 gün önce dolar (A: 2027-04-02).
    s2 = hesapla(veri, "2008K", ev, son, 10000 + 59 * 5, 5)
    a2 = next(x for x in s2["satirlar"] if x["kademe"] == "A")
    kontrol("A kademesinde takvim eşiği önce doldu", a2["ilk"] == "takvim" and a2["takvim_tarihi"] == date(2027, 4, 2))
    kontrol("Dolmuş kademe yok", s2["gecerli"] is None)
    # 4008S: yalnızca takvim; A 91, B 182, C 365, D 730 gün (A-C varsayım).
    sonS = gecerli_kayitlar(veri, "4008S", date(2025, 1, 1), 0)
    sS = hesapla(veri, "4008S", date(2027, 1, 1), sonS, 6000, 8)
    kontrol("4008S D kademesi 2027-01-01'de dolu (730 gün)", sS["gecerli"] and sS["gecerli"]["kademe"] == "D"
            and sS["satirlar"][0]["saat_esigi"] is None)
    # ileri sarma: gecikmiş bakım değerlendirme tarihinde yapılır; ardışık olaylar tarih sıralı.
    ol = ileri_sar(veri, sS, 48)
    kontrol("4008S 48 ayda en az 1 olay ve tarih sıralı", len(ol) >= 1 and all(
        ol[i]["tarih"] <= ol[i + 1]["tarih"] for i in range(len(ol) - 1)))
    kontrol("İlk olay değerlendirme tarihinde ve en üst dolmuş kademe (D)", ol[0]["tarih"] == date(2027, 1, 1) and ol[0]["kademe"] == "D")
    kontrol("Aynı gün tek olay", len({e["tarih"] for e in ol[:1]}) == 1 and (len(ol) < 2 or ol[1]["tarih"] > ol[0]["tarih"]))
    # doluluk serisi uzunluğu ve çizim
    gunler, seri = doluluk_serisi(sS, ol)
    kontrol("Seri uzunluğu gün sayısına eşit", all(len(v) == len(gunler) for v in seri.values()))
    png = kare(sS, ol, gunler, seri, len(gunler) - 1, "deneme")
    kontrol("Grafik PNG üretildi", png[:4] == b"\x89PNG")
    # hata kontrolleri
    try:
        hesapla(veri, "2008K", date(2026, 1, 1), son, 10000, 10)
        kontrol("Son bakım ileri tarihliyse hata", False)
    except ValueError:
        kontrol("Son bakım ileri tarihliyse hata", True)
    try:
        hesapla(veri, "2008K", ev, son, 9000, 10)
        kontrol("Saat sayacı geri giderse hata", False)
    except ValueError:
        kontrol("Saat sayacı geri giderse hata", True)
    print("TÜM TESTLER GEÇTİ" if tamam else "BAZI TESTLER BAŞARISIZ")
    return tamam


if __name__ == "__main__":
    raise SystemExit(0 if test_et() else 1)

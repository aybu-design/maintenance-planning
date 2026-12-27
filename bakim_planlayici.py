# -*- coding: utf-8 -*-
"""
Hemodiyaliz cihazları için saat ve takvim eşikli kademeli bakım planlayıcı.

Ne yapar?
  1) Cihaz kodundan: tip, bakım geçmişi, son kademe, sıradaki kademe + tarih, görev listesi,
     adam-saat, süre, maliyet, rutin katman (R1/R2) ve yenileme uyarısı üretir (sorgula).
  2) Filo için ay ay plan kurar; aylık teknisyen kapasitesini tamsayılı doğrusal programlama (ILP)
     ile çözer (plan_calistir).
  3) Veri, bakim_veri.xlsx dosyasındaki tablolardan okunur; yeni tip/kademe/cihaz eklemek kod
     değiştirmeyi gerektirmez.

Kullanım:
  python bakim_planlayici.py 2008K-M1-001                 # tek cihaz sorgusu
  python bakim_planlayici.py 2008K-M1-001 --tarih 2027-03-01 --senaryo S3
  python bakim_planlayici.py --liste                      # örnek cihaz kodları
  python bakim_planlayici.py --test                       # kendi kendini doğrulama

Notlar:
  * Eşik değerleri (takvim/saat) üretici belgelerinden alınmıştır; adam-saat, süre ve TL değerleri
    VARSAYIMDIR (bakim_veri.xlsx > Parametreler ve Kademe sayfalarında işaretlidir).
  * Görev listeleri özet düzeyindedir; üretici kontrol listeleri kopyalanmamıştır.
"""
from __future__ import annotations

import argparse
import sys
import textwrap
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.optimize import Bounds, LinearConstraint, milp

KLASOR = Path(__file__).resolve().parent
VERI_DOSYASI = KLASOR / "bakim_veri.xlsx"
SIRA = {"A": 1, "B": 2, "C": 3, "D": 4}          # kademe sırası: üst kademe alt kademeyi kapsar
KUM_BAS, KUM_SON = date(2005, 1, 1), date(2045, 12, 31)


def tarih(x) -> date:
    return pd.Timestamp(x).date()


# --------------------------------------------------------------------------------------
# 1. Kullanım yoğunluğu ve saat sayacı
# --------------------------------------------------------------------------------------
class Kullanim:
    """Günlük kullanım saati u(t) = hafta·seans·saat·r(t)/365 üzerinden saat sayacı hesabı.

    r_fn(date) -> hasta/cihaz oranı. Birikimli dizi sayesinde "iki tarih arası kaç saat" ve
    "şu kadar saat kaç gün sonra dolar" soruları sabit sürede cevaplanır.
    """

    _onbellek: dict = {}

    def __init__(self, r_fn, par):
        carpan = par["hafta_sayisi"] * par["seans_hafta"] * par["saat_seans"] / 365.0
        n = (KUM_SON - KUM_BAS).days + 1
        r = np.array([r_fn(KUM_BAS + timedelta(i)) for i in range(n)], dtype=float)
        self.kum = np.concatenate([[0.0], np.cumsum(r * carpan)])   # kum[i]: i. günden önce biriken saat

    @classmethod
    def al(cls, anahtar, r_fn, par):
        if anahtar not in cls._onbellek:
            cls._onbellek[anahtar] = cls(r_fn, par)
        return cls._onbellek[anahtar]

    def _i(self, d: date) -> int:
        return (d - KUM_BAS).days

    def saat(self, d0: date, d1: date) -> float:
        """d0 (dahil) ile d1 (hariç) arasında çalışılan makine saati."""
        return float(self.kum[self._i(d1)] - self.kum[self._i(d0)])

    def tarih_bul(self, d0: date, saat: float) -> date:
        """d0 anından itibaren `saat` kadar saatin dolduğu ilk gün (saat negatifse geçmişte)."""
        hedef = self.kum[self._i(d0)] + saat
        i = int(np.searchsorted(self.kum, hedef - 1e-9, side="left"))
        return KUM_BAS + timedelta(days=i)


def gunluk_kullanim(r: float, par) -> float:
    """u = 52·3·5·r/365 = 780r/365 saat/gün."""
    return par["hafta_sayisi"] * par["seans_hafta"] * par["saat_seans"] * r / 365.0


def r_fonksiyonu(senaryo: dict, merkez_r: float):
    def f(d: date) -> float:
        if senaryo.get("mevsim_aylar") and d.month in senaryo["mevsim_aylar"] and senaryo.get("mevsim_r"):
            return float(senaryo["mevsim_r"])
        return float(senaryo["r"]) if senaryo.get("r") else float(merkez_r)
    return f


# --------------------------------------------------------------------------------------
# 2. Veri
# --------------------------------------------------------------------------------------
@dataclass
class Durum:
    kod: str
    tip: str
    merkez: str
    devreye: date
    now: date
    c: float                                   # `now` anındaki saat sayacı
    son: dict                                  # kademe -> (son yapılma tarihi, o andaki saat sayacı)
    d_sayac: int = 0
    kayit: list = field(default_factory=list)  # (tarih, kademe, saat, mek, elek, maliyet)
    model: str = ""                            # kullanıcının seçtiği model kodu (ör. DLG)
    varyant: str = ""                          # yazılım/seri/program koşulunu belirleyen varyant

    # Not: `tip` alanı bakım PROFİLİNİ taşır (Kademe sayfasının anahtarı); model ve aile ondan ayrıdır.

    def kopya(self):
        return Durum(self.kod, self.tip, self.merkez, self.devreye, self.now, self.c,
                     dict(self.son), self.d_sayac, list(self.kayit), self.model, self.varyant)


class Veri:
    def __init__(self, dosya: Path = VERI_DOSYASI):
        x = pd.read_excel(dosya, sheet_name=None)
        self.aile_profil = x["Aile_Profil"].set_index("profil")
        self.model_df = x["Model"].set_index("model_kodu")
        self.varyant_df = x["Varyant"].set_index("varyant_id")
        self.kademe_df = x["Kademe"]
        self.merkez = x["Merkez"].set_index("merkez")
        self.cihaz = x["Cihaz"].set_index("cihaz_kodu")
        self.kayit = x["Bakim_Kaydi"]
        self.senaryo_df = x["Senaryo"]
        self.kaynak = x["Kaynak"]
        p = x["Parametreler"]
        self.par = {r.parametre: r.deger for r in p.itertuples()}
        for k, v in list(self.par.items()):
            if k in ("referans_tarih", "iletisim_eposta"):
                continue
            self.par[k] = float(v)
        self.referans = tarih(self.par["referans_tarih"])
        # tip -> kademe -> özellikler
        self.kad = {}
        for r in self.kademe_df.itertuples():
            self.kad.setdefault(r.profil, {})[r.kademe] = dict(
                takvim=int(r.takvim_esigi_gun),
                saat=None if pd.isna(r.saat_esigi) else float(r.saat_esigi),
                mek=float(r.mekanik_adam_saat), elek=float(r.elektronik_adam_saat),
                sure=float(r.sure_saat), maliyet=float(r.maliyet_tl), gorev=r.gorev_listesi,
                kaynak_turu=r.kaynak_turu)
        self.senaryolar = {r.ad: dict(ad=r.ad, aciklama=r.aciklama,
                                      r=None if pd.isna(r.r) else float(r.r),
                                      mevsim_aylar=[] if pd.isna(r.mevsim_aylar) else
                                      [int(a) for a in str(r.mevsim_aylar).split(",")],
                                      mevsim_r=None if pd.isna(r.mevsim_r) else float(r.mevsim_r))
                          for r in self.senaryo_df.itertuples()}

    # -- cihazların referans tarihindeki durumu -----------------------------------------
    def durumlar(self) -> list[Durum]:
        sonuc = []
        kayit_grup = {k: g.sort_values("tarih") for k, g in self.kayit.groupby("cihaz_kodu")}
        for kod, r in self.cihaz.iterrows():
            devreye = tarih(r["devreye_alis"])
            g = kayit_grup.get(kod)
            kayitlar, son = [], {}
            profil = self.varyant_df.loc[r["varyant_id"], "profil"]
            for k in self.kad[profil]:
                son[k] = (devreye, 0.0)
            d_say = 0
            if g is not None:
                for q in g.itertuples():
                    t = tarih(q.tarih)
                    kayitlar.append((t, q.kademe, float(q.saat_sayaci), float(q.adam_saat_mek),
                                     float(q.adam_saat_elek), float(q.maliyet_tl)))
                    for k in son:
                        if SIRA[k] <= SIRA[q.kademe]:
                            son[k] = (t, float(q.saat_sayaci))
                    d_say += q.kademe == "D"
            sonuc.append(Durum(kod, profil, r["merkez"], devreye, self.referans,
                               float(r["saat_sayaci"]), son, int(d_say), kayitlar,
                               r["model"], r["varyant_id"]))
        return sonuc

    def kullanim(self, senaryo: dict, merkez: str) -> Kullanim:
        merkez_r = float(self.merkez.loc[merkez, "hasta_cihaz_orani"])
        anahtar = (senaryo["ad"], None if senaryo.get("r") else merkez_r,
                   tuple(senaryo.get("mevsim_aylar") or []), senaryo.get("mevsim_r"))
        return Kullanim.al(anahtar, r_fonksiyonu(senaryo, merkez_r), self.par)


# --------------------------------------------------------------------------------------
# 3. Kademe ve tarih hesabı (çift eşik)
# --------------------------------------------------------------------------------------
def kademe_tarihleri(durum: Durum, kad_tip: dict, ku: Kullanim) -> list[dict]:
    """Her kademe için takvim ve saat eşiğinin dolacağı tarihleri hesaplar."""
    sonuc = []
    for k, ozel in kad_tip.items():
        t_son, h_son = durum.son[k]
        d_tak = t_son + timedelta(days=ozel["takvim"])
        if ozel["saat"] is None:
            d_saat = None
        else:
            kalan = ozel["saat"] - (durum.c - h_son)
            d_saat = max(ku.tarih_bul(durum.now, kalan), t_son)
        d = d_tak if d_saat is None else min(d_tak, d_saat)
        if d_saat is None or d_tak < d_saat:
            ilk = "takvim"
        elif d_saat < d_tak:
            ilk = "saat"
        else:
            ilk = "eşzamanlı"
        sonuc.append(dict(kademe=k, takvim=d_tak, saat=d_saat, tarih=d, ilk=ilk))
    return sonuc


def siradaki(durum: Durum, kad_tip: dict, ku: Kullanim) -> dict:
    """En erken tarihli kademe; eşitlikte üst kademe seçilir."""
    adaylar = kademe_tarihleri(durum, kad_tip, ku)
    adaylar.sort(key=lambda a: (a["tarih"], -SIRA[a["kademe"]]))
    return adaylar[0]


def uygula(durum: Durum, kademe: str, t: date, ku: Kullanim, kad_tip: dict):
    """Bakımı t tarihinde yapar: üst kademe alt kademeleri kapsar ve sayaçlarını sıfırlar."""
    if t > durum.now:
        durum.c += ku.saat(durum.now, t)
        durum.now = t
    for k in kad_tip:
        if SIRA[k] <= SIRA[kademe]:
            durum.son[k] = (t, durum.c)
    if kademe == "D":
        durum.d_sayac += 1
    o = kad_tip[kademe]
    durum.kayit.append((t, kademe, durum.c, o["mek"], o["elek"], o["maliyet"]))


# --------------------------------------------------------------------------------------
# 4. Yenileme (ömür sonu) karar fonksiyonu
# --------------------------------------------------------------------------------------
def yenileme_degerlendir(durum: Durum, bugun: date, par: dict, onarim_carpan=1.0, bedel_carpan=1.0):
    yas = (bugun - durum.devreye).days / 365.25
    c = durum.c
    tetik = []
    if durum.d_sayac >= par["d_sayac_siniri"]:
        tetik.append("D sayacı")
    if yas >= par["yas_siniri"]:
        tetik.append("yaş")
    if c >= par["saat_siniri"]:
        tetik.append("saat")
    if not tetik:
        return None
    son2y = [q for q in durum.kayit if (bugun - q[0]).days <= 730]
    m_i = sum(q[5] for q in son2y) / 2.0                                   # yıllık planlı bakım
    fazla_yil = max(0.0, yas - 5.0)
    o_i = par["onarim_taban_tl_yil"] * onarim_carpan * (1 + par["onarim_artis"]) ** fazla_yil
    z_i = par["durus_taban_tl_yil"] * (1 + par["durus_artis"]) ** fazla_yil
    E = m_i + o_i + z_i
    P = par["yeni_cihaz_bedeli"] * bedel_carpan
    Y = (P - par["hurda_degeri"]) / par["planlanan_yil"] + par["yeni_bakim_tl_yil"]
    return dict(kod=durum.kod, model=durum.model, tip=durum.tip, yas=round(yas, 1), saat=round(c), d_sayac=durum.d_sayac,
                tetik=", ".join(tetik), m=round(m_i), o=round(o_i), z=round(z_i), E=round(E), Y=round(Y),
                karar="Yenileme önerilir" if E > Y else "Bakıma devam")


# --------------------------------------------------------------------------------------
# 5. Aylık kapasite modeli (ILP)
# --------------------------------------------------------------------------------------
def kapasite_coz(kombinasyonlar, AS, US, a, b, e):
    """max Σ x_j  |  Σ_j a_ij x_j ≤ e·b_i (i=1,2)  |  AS_j ≤ x_j ≤ US_j,  x_j ∈ Z≥0.

    AS toplamı kapasiteyi aşarsa model çözülemez: kapasite açığı uyarısı verilir ve zorunlu alt
    sınırlar gevşetilerek (0 ≤ x_j ≤ AS_j) yapılabilecek en çok bakım seçilir.
    """
    J = list(kombinasyonlar)
    A = np.array([[a[j][0] for j in J], [a[j][1] for j in J]], dtype=float)
    ust = e * np.array(b, dtype=float)
    kisit = LinearConstraint(A, -np.inf, ust)
    c = -np.ones(len(J))
    lb = np.array([AS[j] for j in J], dtype=float)
    ub = np.array([US[j] for j in J], dtype=float)
    res = milp(c, constraints=kisit, integrality=np.ones(len(J)), bounds=Bounds(lb, ub))
    acik = False
    if res.status != 0:
        acik = True
        res = milp(c, constraints=kisit, integrality=np.ones(len(J)), bounds=Bounds(np.zeros(len(J)), lb))
    x = {j: int(round(v)) for j, v in zip(J, res.x)}
    return x, acik


def plan_calistir(veri: Veri, senaryo: dict, yil: int = 2027, ay_sayisi: int = 12, kapasite_var=True):
    """Filo için ay ay plan: (olaylar, aylik) DataFrame'leri döndürür."""
    par = veri.par
    durumlar = veri.durumlar()
    a_tablosu = {(tip, k): (o["mek"], o["elek"]) for tip, d in veri.kad.items() for k, o in d.items()}
    kombinasyonlar = list(a_tablosu)
    b = [par["kapasite_mekanik_saat_ay"], par["kapasite_elektronik_saat_ay"]]
    e, w = par["verimlilik_e"], int(par["tolerans_gun_w"])
    olaylar, aylik = [], []
    for m in range(ay_sayisi):
        ay_bas = date(yil + (m // 12), m % 12 + 1, 1) if m < 12 else date(yil + (m // 12), m % 12 + 1, 1)
        ay_son = (pd.Timestamp(ay_bas) + pd.offsets.MonthEnd(0)).date()
        bekleyen = {}
        AS = {j: 0 for j in kombinasyonlar}
        US = {j: 0 for j in kombinasyonlar}
        for d in durumlar:
            ku = veri.kullanim(senaryo, d.merkez)
            if ay_bas > d.now:
                d.c += ku.saat(d.now, ay_bas)
                d.now = ay_bas
            s = siradaki(d, veri.kad[d.tip], ku)
            bekleyen[d.kod] = s
            j = (d.tip, s["kademe"])
            if s["tarih"] <= ay_son:
                AS[j] += 1
                US[j] += 1
            elif s["tarih"] <= ay_son + timedelta(days=w):
                US[j] += 1
        if kapasite_var:
            x, acik = kapasite_coz(kombinasyonlar, AS, US, a_tablosu, b, e)
        else:
            x, acik = {j: AS[j] for j in kombinasyonlar}, False
        yuk = [0.0, 0.0]
        sayac = 0
        for j in kombinasyonlar:
            adaylar = sorted([d for d in durumlar if (d.tip, bekleyen[d.kod]["kademe"]) == j],
                             key=lambda d: bekleyen[d.kod]["tarih"])
            for d in adaylar[:x[j]]:
                s = bekleyen[d.kod]
                zorunlu = s["tarih"] <= ay_son
                t = min(max(s["tarih"], ay_bas), ay_son) if zorunlu else ay_son
                ku = veri.kullanim(senaryo, d.merkez)
                ozel = veri.kad[d.tip][s["kademe"]]
                # Verim: bakım anına kadar kullanılan saat / saat eşiği (saat eşiği olmayan kademede boş)
                c_bakim = d.c + (ku.saat(d.now, t) if t > d.now else 0.0)
                kullanilan = c_bakim - d.son[s["kademe"]][1]
                verim = None if ozel["saat"] is None else kullanilan / ozel["saat"]
                olaylar.append(dict(ay=ay_bas.strftime("%Y-%m"), kod=d.kod, model=d.model, tip=d.tip,
                                    aile=veri.aile_profil.loc[d.tip, "aile_id"], merkez=d.merkez,
                                    kademe=s["kademe"], planlanan=t, hedef_tarih=s["tarih"],
                                    ilk_dolan=s["ilk"], tur="zorunlu" if zorunlu else "öne çekilen",
                                    mek_saat=ozel["mek"], elek_saat=ozel["elek"], sure_saat=ozel["sure"],
                                    maliyet_tl=ozel["maliyet"], kullanilan_saat=round(kullanilan, 1),
                                    verim=None if verim is None else round(verim, 4)))
                uygula(d, s["kademe"], t, ku, veri.kad[d.tip])
                yuk[0] += ozel["mek"]
                yuk[1] += ozel["elek"]
                sayac += 1
        zorunlu_toplam = sum(AS.values())
        aylik.append(dict(ay=ay_bas.strftime("%Y-%m"), zorunlu=zorunlu_toplam, yapilan=sayac,
                          ertelenen=max(0, zorunlu_toplam - sum(min(x[j], AS[j]) for j in kombinasyonlar)),
                          mek_yuk=yuk[0], elek_yuk=yuk[1],
                          mek_doluluk=yuk[0] / (e * b[0]), elek_doluluk=yuk[1] / (e * b[1]),
                          kapasite_acigi="EVET" if acik else "", **{f"x_{t}-{k}": x[(t, k)] for t, k in kombinasyonlar}))
    return pd.DataFrame(olaylar), pd.DataFrame(aylik)


# --------------------------------------------------------------------------------------
# 6a. Model, varyant ve genel takvim (tip -> yazılım/seri -> bakım takvimi)
# --------------------------------------------------------------------------------------
def _dolu(x):
    return None if (x is None or (isinstance(x, float) and pd.isna(x)) or str(x).strip() == "") else str(x)


def modeller(veri: Veri) -> list[dict]:
    """Tip kutusunun listesi: seçilebilir tüm modeller."""
    return [dict(kod=k, ad=r.model_adi, uretici=r.uretici) for k, r in veri.model_df.iterrows()]


def kosul_secenekleri(veri: Veri, model_kodu: str) -> dict:
    """Seçilen modele özgü koşul listeleri: {'program': [...], 'yazilim': [...], 'seri': [...]}.
    Boş liste, o koşulun bu model için gerekmediği anlamına gelir (arayüzde alan kilitli kalır)."""
    if model_kodu not in veri.model_df.index:
        raise KeyError(f"Model bulunamadı: {model_kodu}")
    v = veri.varyant_df[veri.varyant_df.model_kodu == model_kodu]
    sec = {}
    for ad, kol in (("program", "program_kosulu"), ("yazilim", "yazilim_kosulu"), ("seri", "seri_kosulu")):
        degerler = []
        for x in v[kol]:
            x = _dolu(x)
            if x and x not in degerler:
                degerler.append(x)
        sec[ad] = degerler
    return sec


def varyant_coz(veri: Veri, model_kodu: str, program=None, yazilim=None, seri=None) -> str:
    """Model ve koşul seçimlerinden varyant kimliğini bulur. Gerekli koşul seçilmediyse ValueError verir
    (program varsayımda bulunmaz: kullanıcı bilmiyorsa bile bir seçenek seçmek zorundadır)."""
    sec = kosul_secenekleri(veri, model_kodu)
    v = veri.varyant_df[veri.varyant_df.model_kodu == model_kodu]
    eksik = []
    for ad, deger, kol in (("program", program, "program_kosulu"), ("yazilim", yazilim, "yazilim_kosulu"),
                           ("seri", seri, "seri_kosulu")):
        if not sec[ad]:
            continue
        if deger is None:
            eksik.append({"program": "bakım programı", "yazilim": "yazılım sürümü", "seri": "seri numarası"}[ad])
        elif deger not in sec[ad]:
            raise ValueError(f"Geçersiz seçim ({ad}): {deger}")
        else:
            v = v[v[kol].map(_dolu) == deger]
    if eksik:
        raise ValueError("Seçilmesi gereken koşul: " + ", ".join(eksik))
    return str(v.index[0])


def kosul_metni(veri: Veri, varyant_id: str) -> str:
    vr = veri.varyant_df.loc[varyant_id]
    return "; ".join(x for x in (_dolu(vr.program_kosulu), _dolu(vr.yazilim_kosulu), _dolu(vr.seri_kosulu)) if x)


def genel_takvim(veri: Veri, varyant_id: str, r: float | None = None) -> dict:
    """Cihaz kaydı olmayan bir cihaz için modelin/varyantın genel bakım takvimi.
    r verilirse saat eşiklerinin kaç günde dolacağı da hesaplanır (u = 780r/365 saat/gün)."""
    vr = veri.varyant_df.loc[varyant_id]
    profil = vr.profil
    kad = veri.kad[profil]
    satir = []
    for k, o in sorted(kad.items(), key=lambda kv: SIRA[kv[0]]):
        saat_gun = round(o["saat"] / gunluk_kullanim(r, veri.par)) if (o["saat"] is not None and r) else None
        gecerli = o["takvim"] if saat_gun is None else min(o["takvim"], saat_gun)
        satir.append(dict(kademe=k, takvim_gun=o["takvim"], saat_esigi=o["saat"], saat_dolma_gunu=saat_gun,
                          gecerli_gun=gecerli if (saat_gun is not None or o["saat"] is None) else None,
                          mek=o["mek"], elek=o["elek"], sure=o["sure"], maliyet=o["maliyet"], gorev=o["gorev"]))
    kd = veri.kademe_df[veri.kademe_df.profil == profil]
    return dict(model_kodu=vr.model_kodu, model_adi=veri.model_df.loc[vr.model_kodu, "model_adi"],
                varyant_id=varyant_id, kosul=kosul_metni(veri, varyant_id), aciklama=_dolu(vr.aciklama),
                profil=profil, aile_id=veri.aile_profil.loc[profil, "aile_id"],
                aile_adi=veri.aile_profil.loc[profil, "aile_adi"], kademeler=satir,
                kaynak=str(kd.esik_kaynagi.iloc[0]), r=r)


def merkez_cihazlari(veri: Veri, merkez: str) -> list[dict]:
    """Merkez seçilince cihaz listesi: kod, model, koşul, yaş."""
    c = veri.cihaz[veri.cihaz.merkez == merkez]
    return [dict(kod=kod, model_adi=veri.model_df.loc[r["model"], "model_adi"], kosul=kosul_metni(veri, r["varyant_id"]),
                 yas=(veri.referans - tarih(r["devreye_alis"])).days / 365.25) for kod, r in c.iterrows()]


def merkez_adi(veri: Veri, merkez: str) -> str:
    return str(veri.merkez.loc[merkez, "ad"]) if "ad" in veri.merkez.columns else merkez


def kayit_sayilari(veri: Veri) -> dict:
    """Arayüzdeki sayaç: kayıtlı model, varyant ve bakım profili sayısı (aile sayısı raporda kullanılır)."""
    return dict(model=len(veri.model_df), varyant=len(veri.varyant_df), profil=len(veri.kad),
                aile=int(veri.aile_profil.aile_id.nunique()))


# --------------------------------------------------------------------------------------
# 6. Cihaz sorgusu (cihaz kodu -> kart)
# --------------------------------------------------------------------------------------
def sorgula(veri: Veri, kod: str, bugun: date | None = None, senaryo_adi: str = "S0"):
    bugun = bugun or veri.referans
    if bugun < veri.referans:
        raise ValueError(f"Tarih, referans tarihten ({veri.referans}) önce olamaz.")
    d = next((x for x in veri.durumlar() if x.kod == kod), None)
    if d is None:
        raise KeyError(f"Cihaz bulunamadı: {kod}")
    senaryo = veri.senaryolar[senaryo_adi]
    ku = veri.kullanim(senaryo, d.merkez)
    if bugun > d.now:
        d.c += ku.saat(d.now, bugun)
        d.now = bugun
    kad_tip = veri.kad[d.tip]
    tum = kademe_tarihleri(d, kad_tip, ku)
    s = siradaki(d, kad_tip, ku)
    ozel = kad_tip[s["kademe"]]
    r = float(veri.merkez.loc[d.merkez, "hasta_cihaz_orani"]) if not senaryo.get("r") else senaryo["r"]
    yas = (bugun - d.devreye).days / 365.25
    gecmis = sorted(d.kayit)[-5:]
    son_kayit = sorted(d.kayit)[-1] if d.kayit else None
    # R1/R2 rutin katman
    r2_son = tarih(veri.cihaz.loc[kod, "son_r2_tarihi"]) if "son_r2_tarihi" in veri.cihaz.columns else None
    yen = yenileme_degerlendir(d, bugun, veri.par)
    vnot = _dolu(veri.merkez.loc[d.merkez, "veri_notu"]) if "veri_notu" in veri.merkez.columns else None
    return dict(kod=kod, tip=d.tip, model=d.model, model_adi=veri.model_df.loc[d.model, "model_adi"],
                kosul=kosul_metni(veri, d.varyant), merkez=d.merkez, merkez_ad=merkez_adi(veri, d.merkez),
                veri_notu=vnot, r=r, yas=yas, saat=d.c, bugun=bugun, d_sayac=d.d_sayac,
                gecmis=gecmis, son=son_kayit, tum=tum, siradaki=s, ozel=ozel, r2_son=r2_son, yenileme=yen)


def kart_metni(sonuc: dict, veri: Veri) -> str:
    s, o = sonuc["siradaki"], sonuc["ozel"]
    sat = []
    ekle = sat.append
    ekle(f"CİHAZ {sonuc['kod']}   |   sorgu tarihi: {sonuc['bugun']:%d.%m.%Y}")
    ekle("=" * 78)
    ekle(f"Model: {sonuc['model_adi']}   Merkez: {sonuc['merkez_ad']}   Hasta/cihaz oranı r = {sonuc['r']:g}")
    if sonuc["kosul"]:
        ekle(f"Koşul: {sonuc['kosul']}")
    ekle(f"Yaş: {sonuc['yas']:.1f} yıl   Saat sayacı: {sonuc['saat']:,.0f} saat   D sayacı: {sonuc['d_sayac']}".replace(",", "."))
    ekle("-" * 78)
    ekle("BAKIM GEÇMİŞİ (son 5 kayıt)")
    for t, k, h, mk, el, tl in sonuc["gecmis"]:
        ekle(f"  {t:%d.%m.%Y}   Kademe {k}   saat sayacı {h:>8,.0f}".replace(",", "."))
    if sonuc["son"]:
        ekle(f"Son kademe: {sonuc['son'][1]} ({sonuc['son'][0]:%d.%m.%Y})")
    ekle("-" * 78)
    ekle(f"SIRADAKİ BAKIM: Kademe {s['kademe']}   tahmini tarih: {s['tarih']:%d.%m.%Y}   "
         f"({(s['tarih'] - sonuc['bugun']).days:+d} gün)")
    ilk = {"takvim": "takvim eşiği önce doluyor", "saat": "saat eşiği önce doluyor",
           "eşzamanlı": "takvim ve saat eşiği aynı gün doluyor"}[s["ilk"]]
    ekle(f"  İlk dolan eşik: {ilk}")
    digerleri = [a for a in sonuc["tum"] if a["kademe"] != s["kademe"]]
    if digerleri:
        ekle("  Diğer kademeler: " + "; ".join(f"{a['kademe']} {a['tarih']:%d.%m.%Y}" for a in digerleri))
    ekle(f"  Görevler: {o['gorev']}")
    ekle(f"  Adam-saat: mekanik {o['mek']:g} + elektronik/kalibrasyon {o['elek']:g}   Süre: {o['sure']:g} saat   "
         f"Maliyet: {o['maliyet']:,.0f} TL (varsayım)".replace(",", "."))
    ekle("-" * 78)
    ekle("RUTİN KATMAN: R1 her seans (silme, dezenfeksiyon, cihaz programı)")
    if sonuc["r2_son"]:
        r2_sonraki = (pd.Timestamp(sonuc["r2_son"]) + pd.DateOffset(months=1)).date()
        ekle(f"                R2 aylık: son {sonuc['r2_son']:%d.%m.%Y}, sonraki {r2_sonraki:%d.%m.%Y}")
    ekle("-" * 78)
    y = sonuc["yenileme"]
    if y:
        E, Y = f"{y['E']:,}".replace(",", "."), f"{y['Y']:,}".replace(",", ".")
        ekle(f"YENİLEME UYARISI ({y['tetik']}):  E = {E} TL/yıl   Y = {Y} TL/yıl   -> {y['karar']}")
    else:
        ekle("Yenileme uyarısı: yok (D sayacı, yaş ve saat sınırları aşılmadı)")
    if sonuc.get("veri_notu"):
        ekle("-" * 78)
        for parca in textwrap.wrap("VERİ NOTU: " + sonuc["veri_notu"], 76):
            ekle(parca)
    return "\n".join(sat)


# --------------------------------------------------------------------------------------
# 7. Kendi kendini doğrulama
# --------------------------------------------------------------------------------------
def test_et():
    par = dict(hafta_sayisi=52.0, seans_hafta=3.0, saat_seans=5.0)
    hata = 0

    def kontrol(ad, bulunan, beklenen):
        nonlocal hata
        tamam = bulunan == beklenen
        hata += (not tamam)
        print(f"  [{'OK ' if tamam else 'HATA'}] {ad}: {bulunan}  (beklenen {beklenen})")

    print("Tablo 5 (saat eşiğinin dolma süresi, gün):")
    beklenen = {(1000, 3): 156, (1000, 4): 117, (1000, 6): 78, (4000, 3): 624, (4000, 4): 468, (4000, 6): 312,
                (8000, 3): 1248, (8000, 4): 936, (8000, 6): 624}
    for (h, r), gun in beklenen.items():
        ku = Kullanim(lambda d, r=r: r, par)
        d0 = date(2027, 1, 1)
        kontrol(f"H={h} r={r}", (ku.tarih_bul(d0, h) - d0).days, gun)
    print("Çalışılmış örnek (A kademesi 1 Ocak, r=4, bugün 1 Mart):")
    ku = Kullanim(lambda d: 4.0, par)
    d = Durum("TEST", "2008K", "M", date(2027, 1, 1), date(2027, 3, 1), ku.saat(date(2027, 1, 1), date(2027, 3, 1)),
              {k: (date(2027, 1, 1), 0.0) for k in "ACD"})
    kad = {"A": dict(takvim=91, saat=1000.0), "C": dict(takvim=365, saat=4000.0), "D": dict(takvim=730, saat=8000.0)}
    A = [x for x in kademe_tarihleri(d, kad, ku) if x["kademe"] == "A"][0]
    kontrol("takvim eşiği", A["takvim"], date(2027, 4, 2))
    kontrol("saat eşiği", A["saat"], date(2027, 4, 28))
    kontrol("ilk dolan", A["ilk"], "takvim")
    print("Eşitlikte üst kademe:")
    d2 = Durum("T2", "2008K", "M", date(2027, 1, 1), date(2027, 1, 1), 0.0, {k: (date(2027, 1, 1), 0.0) for k in "AC"})
    kad2 = {"A": dict(takvim=365, saat=None), "C": dict(takvim=365, saat=None)}
    kontrol("seçilen kademe", siradaki(d2, kad2, ku)["kademe"], "C")
    print("Kapasite ILP:")
    x, acik = kapasite_coz(["a", "b"], {"a": 1, "b": 0}, {"a": 3, "b": 2}, {"a": (2, 1), "b": (3, 1)}, [10, 10], 1.0)
    kontrol("x_a, x_b", (x["a"], x["b"], acik), (3, 1, False))
    x, acik = kapasite_coz(["a"], {"a": 6}, {"a": 6}, {"a": (2, 1)}, [10, 10], 1.0)
    kontrol("kapasite açığı bayrağı", (acik, x["a"]), (True, 5))
    # ---- model / varyant / örnek vaka testleri (bakim_veri.xlsx üzerinden)
    print("Model, varyant ve örnek vaka:")
    v = Veri()
    kontrol("kayıt sayıları (model, varyant, profil, aile)", tuple(kayit_sayilari(v).values()), (8, 15, 7, 6))
    kontrol("cihaz sayısı", len(v.cihaz), 70)
    kontrol("merkez bazlı cihaz sayısı", tuple(int((v.cihaz.merkez == m).sum()) for m in ("M1", "M2", "M3")), (25, 25, 20))
    kontrol("her cihaz bir profile bağlı", all(d.tip in v.kad for d in v.durumlar()), True)
    kontrol("model koşulu gerekmeyen tip (Surdial X)", kosul_secenekleri(v, "SRDX"), dict(program=[], yazilim=[], seri=[]))
    sec = kosul_secenekleri(v, "DLG")
    kontrol("Dialog+ koşulları (yazılım, seri)", (len(sec["yazilim"]), len(sec["seri"])), (2, 2))
    ok = lambda y, sr: v.varyant_df.loc[varyant_coz(v, "DLG", None, sec["yazilim"][y], sec["seri"][sr]), "profil"]
    kontrol("Dialog+ eski yazılım + eşik öncesi", ok(0, 0), "DLG-12")
    kontrol("Dialog+ yeni yazılım + eşik öncesi", ok(1, 0), "DLG-12")
    kontrol("Dialog+ eski yazılım + eşik sonrası", ok(0, 1), "DLG-12")
    kontrol("Dialog+ yeni yazılım + eşik sonrası", ok(1, 1), "DLG-24")
    try:
        varyant_coz(v, "DLG", None, sec["yazilim"][1], None)
        eksik_hata = False
    except ValueError:
        eksik_hata = True
    kontrol("seri seçilmezse uyarı verir", eksik_hata, True)
    k2 = v.varyant_df.loc[varyant_coz(v, "2008K", kosul_secenekleri(v, "2008K")["program"][1]), "profil"]
    kontrol("2008K yarıyıllık program -> 6 aylık profil", k2, "2008-6A")
    kontrol("K2 ve K@home aynı profil", (v.varyant_df.loc["V-2008K2", "profil"], v.varyant_df.loc["V-2008KH", "profil"]),
            ("2008-6A", "2008-6A"))
    g = genel_takvim(v, "V-2008T", 4.0)
    kontrol("2008T C kademesi r=4 saat eşiği (gün)", [x["saat_dolma_gunu"] for x in g["kademeler"] if x["kademe"] == "C"][0], 468)
    kontrol("örnek vaka notu M1 kartında", "gerçek veri" in (sorgula(v, [k for k in v.cihaz.index if "-M1-" in k][0])["veri_notu"] or ""), True)
    print("TÜM TESTLER GEÇTİ" if hata == 0 else f"{hata} TEST BAŞARISIZ")
    return hata == 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="Hemodiyaliz cihazı bakım planlayıcı")
    ap.add_argument("kod", nargs="?", help="cihaz kodu (ör. 2008T-M1-001; kodlar için --liste)")
    ap.add_argument("--tarih", help="sorgu tarihi (YYYY-AA-GG); varsayılan: referans tarih")
    ap.add_argument("--senaryo", default="S0", help="S0 (taban), S1..S4")
    ap.add_argument("--liste", action="store_true", help="örnek cihaz kodlarını listele")
    ap.add_argument("--test", action="store_true", help="doğrulama testlerini çalıştır")
    a = ap.parse_args(argv)
    if a.test:
        return 0 if test_et() else 1
    veri = Veri()
    if a.liste or not a.kod:
        print("Modeller:", ", ".join(f"{m['kod']} ({m['ad']})" for m in modeller(veri)))
        print("Örnek cihaz kodları:", ", ".join(list(veri.cihaz.index)[::6]))
        return 0
    kod = a.kod.strip().upper()
    if kod not in veri.cihaz.index:
        yakin = [k for k in veri.cihaz.index if kod.split("-")[-1] in k][:5]
        print(f"Cihaz bulunamadı: {a.kod}. Benzer kodlar: {', '.join(yakin) or '-'}  (tümü için --liste)")
        return 1
    sonuc = sorgula(veri, kod, tarih(a.tarih) if a.tarih else None, a.senaryo)
    print(kart_metni(sonuc, veri))
    return 0


if __name__ == "__main__":
    sys.exit(main())

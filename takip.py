# -*- coding: utf-8 -*-
"""Bakım takibi: geciken/yaklaşan listesi, 'tamamlandı' girişi, aktif arıza, ziyaret gruplama ve hastane döngüleri.

Arayüzden bağımsızdır (Streamlit yalnızca bu işlevleri çağırır).

    python takip.py      # test
"""
from __future__ import annotations

from datetime import date, timedelta

import pandas as pd

import bakim_planlayici as bp
import hasta_yonlendirme as hy
import parca_modeli as pm


# ---------------------------------------------------------------- takip listesi ve tamamlandı girişi
def _durum_adi(kalan: int, pencere: int) -> str:
    if kalan < 0:
        return "Gecikmiş"
    if kalan <= 7:
        return "Bu hafta"
    if kalan <= pencere:
        return "Yaklaşan"
    return "Planlı"


class Takip:
    """Filonun güncel durumunu tutar; 'tamamlandı' girişleri durumu değiştirir ve sıradaki bakımı yeniden hesaplar."""

    def __init__(self, veri: bp.Veri, senaryo: str = "S0"):
        self.veri = veri
        self.senaryo = veri.senaryolar[senaryo]
        self.durum = {d.kod: d for d in veri.durumlar()}
        self.tamamlanan: list[dict] = []
        self.arizalar: list[dict] = []

    def _ku(self, d: bp.Durum):
        return self.veri.kullanim(self.senaryo, d.merkez)

    def _ileri(self, d: bp.Durum, bugun: date) -> bp.Durum:
        k = d.kopya()
        if bugun > k.now:
            k.c += self._ku(k).saat(k.now, bugun)
            k.now = bugun
        return k

    def liste(self, bugun: date | None = None, pencere: int = 30) -> pd.DataFrame:
        bugun = bugun or self.veri.referans
        satir = []
        for kod, d in self.durum.items():
            k = self._ileri(d, max(bugun, d.now))
            s = bp.siradaki(k, self.veri.kad[k.tip], self._ku(k))
            kalan = (s["tarih"] - bugun).days
            satir.append(dict(kod=kod, model=k.model, merkez=k.merkez, kademe=s["kademe"], tarih=s["tarih"],
                              kalan_gun=kalan, durum=_durum_adi(kalan, pencere), ilk=s["ilk"], saat_sayaci=round(k.c)))
        return pd.DataFrame(satir).sort_values(["kalan_gun", "kod"]).reset_index(drop=True)

    def tamamla(self, kod: str, kademe: str, tarih: date, saat_sayaci: float | None = None, bugun: date | None = None) -> dict:
        """Bakımı kaydeder; üst kademe alt kademeleri kapsar. Dönen sözlük: yeni sıradaki bakım ve gecikme."""
        if kod not in self.durum:
            raise KeyError(f"Cihaz bulunamadı: {kod}")
        d = self.durum[kod]
        if kademe not in self.veri.kad[d.tip]:
            raise ValueError(f"{kod} için {kademe} kademesi tanımlı değil (profil {d.tip}).")
        if tarih < d.now:
            raise ValueError("Tamamlanma tarihi cihazın son kayıt tarihinden önce olamaz.")
        planli = bp.siradaki(self._ileri(d, d.now), self.veri.kad[d.tip], self._ku(d))
        bp.uygula(d, kademe, tarih, self._ku(d), self.veri.kad[d.tip])
        if saat_sayaci is not None:
            if saat_sayaci < d.kayit[-1][2] - 1e-6 and len(d.kayit) > 1 and saat_sayaci < d.kayit[-2][2]:
                raise ValueError("Saat sayacı önceki kayıttan küçük olamaz.")
            d.c = float(saat_sayaci)
            for k in d.son:
                if bp.SIRA[k] <= bp.SIRA[kademe]:
                    d.son[k] = (tarih, float(saat_sayaci))
            t, kad, _, mek, elek, mal = d.kayit[-1]
            d.kayit[-1] = (t, kad, float(saat_sayaci), mek, elek, mal)
        yeni = bp.siradaki(d, self.veri.kad[d.tip], self._ku(d))
        kayit = dict(kod=kod, kademe=kademe, tarih=tarih, planli_kademe=planli["kademe"], planli_tarih=planli["tarih"],
                     gecikme_gun=(tarih - planli["tarih"]).days, yeni_kademe=yeni["kademe"], yeni_tarih=yeni["tarih"])
        self.tamamlanan.append(kayit)
        return kayit

    def ariza_bildir(self, kod: str, tarih: date, parca_kod: str | None = None, kur: float = pm.KUR,
                     ucret: float = pm.ISCILIK_UCRET, bant: int | None = None) -> dict:
        """Aktif arıza kaydı: onarım maliyeti (parça + işçilik) ve cihazın sıradaki planlı bakımıyla ilişkisi."""
        if kod not in self.durum:
            raise KeyError(f"Cihaz bulunamadı: {kod}")
        pl = pm.parca_listesi()
        if parca_kod is not None:
            satir = pl[pl["kod"].astype(str) == str(parca_kod)]
            if satir.empty:
                raise KeyError(f"Parça bulunamadı: {parca_kod}")
            eur, b = float(satir.iloc[0]["fiyat_eur"]), int(satir.iloc[0]["bant"])
            ad = str(satir.iloc[0]["ad"])
        else:
            b = 0 if bant is None else bant
            eur, ad = float(pl[pl["bant"] == b]["fiyat_eur"].mean()), f"bant ortalaması ({pm.BANTLAR[b]})"
        m, a, dur = pm.arizada_maliyet(eur, b, kur, ucret)
        d = self._ileri(self.durum[kod], max(tarih, self.durum[kod].now))
        s = bp.siradaki(d, self.veri.kad[d.tip], self._ku(d))
        kayit = dict(kod=kod, tarih=tarih, parca=ad, maliyet_tl=m, adam_saat=a, durus_saat=dur,
                     siradaki_kademe=s["kademe"], siradaki_tarih=s["tarih"], siradaki_kalan_gun=(s["tarih"] - tarih).days)
        kayit["oneri"] = ("Planlı bakım 30 gün içinde: onarımla aynı ziyarette yapılabilir."
                          if kayit["siradaki_kalan_gun"] <= 30 else "Planlı bakım uzakta: onarım ayrı iş olarak kalır.")
        self.arizalar.append(kayit)
        return kayit


# ---------------------------------------------------------------- ziyaret gruplama
def ziyaret_grupla(olaylar: pd.DataFrame, pencere_gun: int = 7) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Aynı merkezdeki bakımları, ilk tarihi gelen bakımdan başlayarak `pencere_gun` içinde tek ziyarette toplar.

    Bakımlar yalnızca öne çekilir (hiçbiri gecikmez). Dönen: (ziyaretler, olay-ziyaret eşlemesi).
    Beklenen sütunlar: tarih, kod, merkez, kademe, mek_saat, elek_saat.
    """
    o = olaylar.copy()
    o["tarih"] = pd.to_datetime(o["tarih"])
    o = o.sort_values(["merkez", "tarih", "kod"]).reset_index(drop=True)
    ziyaret, esle = [], []
    for merkez, g in o.groupby("merkez"):
        bas = None
        grup = []
        for r in g.itertuples():
            if bas is None or (r.tarih - bas).days > pencere_gun:
                if grup:
                    ziyaret.append(_ziyaret(merkez, grup))
                bas, grup = r.tarih, []
            grup.append(r)
        if grup:
            ziyaret.append(_ziyaret(merkez, grup))
    z = pd.DataFrame(ziyaret)
    for i, zz in enumerate(ziyaret):
        for r in zz.pop("_olaylar", []):
            esle.append(dict(ziyaret=i, kod=r.kod, kademe=r.kademe, plan_tarihi=r.tarih, one_cekme_gun=(r.tarih - zz["tarih"]).days))
    return z, pd.DataFrame(esle)


def _ziyaret(merkez, grup) -> dict:
    return dict(merkez=merkez, tarih=grup[0].tarih, cihaz=len(grup), adam_saat=float(sum(r.mek_saat + r.elek_saat for r in grup)),
                kademeler="".join(sorted(r.kademe for r in grup)), _olaylar=list(grup))


def ziyaret_ozeti(olaylar: pd.DataFrame, pencere_gun: int = 7) -> dict:
    z, e = ziyaret_grupla(olaylar, pencere_gun)
    return dict(pencere_gun=pencere_gun, olay=len(olaylar), ziyaret=len(z),
                tasarruf=len(olaylar) - len(z),
                ort_one_cekme_gun=float(e["one_cekme_gun"].abs().mean()) if len(e) else 0.0,
                en_cok_one_cekme_gun=int(e["one_cekme_gun"].abs().max()) if len(e) else 0)


# ---------------------------------------------------------------- hastane döngüleri (görev olarak)
# Teknisyen beyanı (Aralık 2026); doğrulanmamıştır. 'katman' sütunu rutin / hastane / üretici ayrımını taşır.
DONGU = [
    dict(gorev="Seans sonrası yüzey silme ve dezenfeksiyon (R1)", katman="rutin (operatör)", periyot="her seans", ay="her ay",
         sure_saat=0.58, yapan="operatör", dayanak="Teknisyen beyanı: dezenfeksiyon 30-35 dk; Prokalite (2026); Fresenius Medical Care (2020)"),
    dict(gorev="Aylık periyodik bakım (R2)", katman="rutin", periyot="aylık", ay="her ay",
         sure_saat=0.0, yapan="yüklenici / hastane", dayanak="Pirim ve Bulut (2023); Gülhane için uygulama bilgisi yok"),
    dict(gorev="Kalibrasyon", katman="hastane", periyot="yıllık", ay="Şubat",
         sure_saat=0.0, yapan="ayrı kalibrasyon ekibi", dayanak="Teknisyen beyanı; cihaz meşgulse 15-20 gün sonra döner"),
    dict(gorev="Periyodik kontrol formu", katman="hastane", periyot="yıllık", ay="Nisan",
         sure_saat=0.0, yapan="biyomedikal birimi", dayanak="2026 yıllık bakım formu (Nisan 2026) ve teknisyen beyanı"),
    dict(gorev="Yıllık iç bakım", katman="hastane", periyot="yıllık", ay="Aralık",
         sure_saat=4.5, yapan="hastane teknisyeni", dayanak="Teknisyen beyanı: cihaz başına 4-5 saat; ayrıntılı bakım 2 güne çıkabilir"),
    dict(gorev="Teknik kademe A (varsayım)", katman="üretici (varsayım)", periyot="3 ay", ay="takvim",
         sure_saat=2.0, yapan="teknisyen", dayanak="4008 S için ara kademe aralığı varsayımdır"),
    dict(gorev="Teknik kademe B (varsayım)", katman="üretici (varsayım)", periyot="6 ay", ay="takvim",
         sure_saat=3.0, yapan="teknisyen", dayanak="4008 S için ara kademe aralığı varsayımdır"),
    dict(gorev="Teknik kademe C (varsayım)", katman="üretici (varsayım)", periyot="12 ay", ay="takvim",
         sure_saat=5.0, yapan="teknisyen", dayanak="4008 S için ara kademe aralığı varsayımdır"),
    dict(gorev="Teknik kademe D: teknik güvenlik kontrolü", katman="üretici", periyot="24 ay", ay="takvim",
         sure_saat=6.0, yapan="yetkili teknisyen", dayanak="Fresenius Medical Care (2020)"),
]
AYLAR = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]


def dongu_takvimi(cihaz: int = hy.CIHAZ) -> pd.DataFrame:
    """Hastane döngülerinin yıl içinde hangi ayda kaç cihaz-saat yük getirdiği (iç bakım: cihaz × süre)."""
    satir = []
    for ay in AYLAR:
        yuk = 0.0
        gorev = []
        for g in DONGU:
            if g["ay"] == ay and g["sure_saat"] > 0:
                yuk += cihaz * g["sure_saat"]
                gorev.append(g["gorev"])
            elif g["ay"] == ay:
                gorev.append(g["gorev"])
        satir.append(dict(ay=ay, gorevler="; ".join(gorev), hastane_adam_saat=round(yuk, 1)))
    return pd.DataFrame(satir)


def seans_yuku(cihaz: int = 22, saat_ay: float = 240.0, dez_dk: float = 35.0, seans_saat: float = 4.0) -> dict:
    """Teknisyen beyanından türetilen rutin yük: cihaz başına aylık seans sayısı ve dezenfeksiyon saati."""
    seans = saat_ay / seans_saat
    return dict(seans_cihaz_ay=seans, dez_saat_cihaz_ay=seans * dez_dk / 60, dez_saat_unite_ay=cihaz * seans * dez_dk / 60,
                seans_cihaz_yil=seans * 12)


def test_et() -> bool:
    tamam = True

    def kontrol(ad, ok):
        nonlocal tamam
        tamam &= bool(ok)
        print(f"[{'OK ' if ok else 'HATA'}] {ad}")

    veri = bp.Veri()
    t = Takip(veri)
    L = t.liste()
    kontrol("Liste her cihazı içerir", len(L) == len(veri.cihaz))
    kontrol("Liste kalan güne göre sıralı", L["kalan_gun"].is_monotonic_increasing)
    kontrol("Durum etiketleri geçerli", set(L["durum"]) <= {"Gecikmiş", "Bu hafta", "Yaklaşan", "Planlı"})
    ilk = L.iloc[0]
    kod = ilk["kod"]
    onceki = L[L["kod"] == kod].iloc[0]
    r = t.tamamla(kod, onceki["kademe"], max(veri.referans, onceki["tarih"]) if onceki["kalan_gun"] > 0 else veri.referans)
    L2 = t.liste()
    yeni = L2[L2["kod"] == kod].iloc[0]
    kontrol("Tamamlanan bakım sonrası sıradaki tarih ileri gider", yeni["tarih"] > onceki["tarih"] or yeni["kademe"] != onceki["kademe"])
    kontrol("Tamamlanan kayıt listelenir", len(t.tamamlanan) == 1 and t.tamamlanan[0]["kod"] == kod)
    try:
        t.tamamla("YOK-000", "A", veri.referans)
        kontrol("Bilinmeyen cihaz hata verir", False)
    except KeyError:
        kontrol("Bilinmeyen cihaz hata verir", True)
    try:
        t.tamamla(kod, "Z", veri.referans)
        kontrol("Geçersiz kademe hata verir", False)
    except ValueError:
        kontrol("Geçersiz kademe hata verir", True)
    a = t.ariza_bildir(kod, veri.referans, parca_kod="6700371")
    kontrol("Arıza maliyeti parça + işçilik", a["maliyet_tl"] == round(0.48 * pm.KUR + 0.5 * pm.ISCILIK_UCRET))
    a2 = t.ariza_bildir(kod, veri.referans, bant=3)
    kontrol("Pahalı bant daha yüksek maliyet", a2["maliyet_tl"] > a["maliyet_tl"])
    # ziyaret gruplama
    ol = pd.DataFrame(dict(tarih=["2027-01-01", "2027-01-04", "2027-01-20", "2027-01-05"], kod=["a", "b", "c", "d"],
                           merkez=["M1", "M1", "M1", "M2"], kademe=["A", "B", "C", "A"], mek_saat=[1, 1, 1, 1], elek_saat=[.5, .5, .5, .5]))
    z, e = ziyaret_grupla(ol, 7)
    kontrol("3 gün farklı iki bakım tek ziyarette", len(z[z["merkez"] == "M1"]) == 2 and z.iloc[0]["cihaz"] == 2)
    kontrol("Bakımlar yalnızca öne çekilir (ziyaret, bakımın tarihinden önce ya da aynı gün)", (e["one_cekme_gun"] >= 0).all())
    kontrol("Farklı merkezler karışmaz", len(z) == 3)
    oz = ziyaret_ozeti(ol, 7)
    kontrol("Ziyaret özeti tasarrufu verir", oz["tasarruf"] == 1)
    kontrol("Döngü takvimi 12 ay", len(dongu_takvimi()) == 12 and dongu_takvimi().query("ay=='Aralık'")["hastane_adam_saat"].iloc[0] == 99.0)
    kontrol("Seans yükü: 60 seans/cihaz/ay", abs(seans_yuku()["seans_cihaz_ay"] - 60) < 1e-9)
    print("TÜM TESTLER GEÇTİ" if tamam else "BAZI TESTLER BAŞARISIZ")
    return tamam


if __name__ == "__main__":
    raise SystemExit(0 if test_et() else 1)

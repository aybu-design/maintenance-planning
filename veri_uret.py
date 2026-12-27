# -*- coding: utf-8 -*-
"""bakim_veri.xlsx dosyasını üretir: bakım aileleri, modeller, seri/yazılım varyantları, eşik tabloları
(üretici belgelerinden) ve sentetik örnek vaka filosu (sabit tohum).

Gerçek veri geldiğinde yalnızca bu Excel dosyasındaki Cihaz, Bakim_Kaydi, Merkez ve Parametreler
sayfaları değiştirilir; program kodu aynı kalır.
  python veri_uret.py            # sabit tohum 42 ile yeniden üretir

Kavramlar
  Model     : kullanıcının seçtiği cihaz tipi (ör. Dialog+, 2008K2).
  Varyant   : modelin yazılım sürümü / seri numarası / bakım programı koşuluna göre ayrışmış hâli.
  Profil    : bir varyantın uyduğu kademe tablosu (Kademe sayfasının anahtarı).
  Aile      : aynı üretici belgesinde aynı takvimle tanımlanan profillerin grubu (raporda kullanılır).
"""
from datetime import date, timedelta

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import bakim_planlayici as bp

TOHUM = 42
REF = date(2026, 12, 31)

PARAMETRELER = [
    # parametre, değer, birim, kaynak türü, dayanak
    ("referans_tarih", "2026-12-31", "tarih", "türetilmiş", "Sentetik filo geçmişi bu tarihe kadar üretilir; planlama 2027'den başlar"),
    ("seans_hafta", 3, "seans/hafta", "varsayım", "Hasta başına haftalık seans sayısı (rutin tedavi varsayımı)"),
    ("saat_seans", 5, "makine saati/seans", "varsayım", "Yaklaşık 4 saat tedavi + yaklaşık 1 saat hazırlık ve dezenfeksiyon"),
    ("hafta_sayisi", 52, "hafta/yıl", "varsayım", "Yıl 52 hafta kabul edilir"),
    ("d_sayac_siniri", 3, "adet", "tasarım kararı", "D kademesi bu kadar uygulanınca ömür sonu analizi açılır (kaynak yok)"),
    ("yas_siniri", 10, "yıl", "mevzuat/kılavuz", "Mactier (2007) aralığının üst sınırı; Sağlık Bakanlığı (2026) md. 7 ikinci el yaş sınırı"),
    ("saat_siniri", 40000, "saat", "kılavuz", "Mactier (2007): 25.000-40.000 saat aralığının üst sınırı"),
    ("verimlilik_e", 0.85, "oran", "varsayım", "Gürbüz ve Cömert (2012, s. 117) %94,5 almıştır; burada konservatif varsayım"),
    ("tolerans_gun_w", 15, "gün", "varsayım", "Ay sonundan sonraki bu kadar gün içinde dolacak bakımlar öne çekilebilir"),
    ("kapasite_mekanik_saat_ay", 70, "saat/ay", "varsayım", "Bu filoya ayrılan mekanik teknisyen saati (b1)"),
    ("kapasite_elektronik_saat_ay", 30, "saat/ay", "varsayım", "Bu filoya ayrılan elektronik/kalibrasyon teknisyen saati (b2)"),
    ("yeni_cihaz_bedeli", 574000, "TL", "türetilmiş varsayım", "Yeni cihaz bedeli P (Aralık 2026 fiyatlarıyla, tek alım): EKAP 2026/692550 birim fiyatı 489.296 TL (964 adet, Haziran 2026) x TÜFE endekslemesi 1,1035 (Haziran 2026-Aralık 2026) / (1 - 0,06 toplu alım indirimi); 574.404 TL yuvarlanmıştır. Tüm ailelerde aynı kabul edilir (aile bazlı fiyat verisi yoktur)"),
    ("hurda_degeri", 30000, "TL", "varsayım", "Eski cihazın hurda/devir değeri S"),
    ("planlanan_yil", 8, "yıl", "varsayım", "Yeni cihazın planlanan kullanım süresi n"),
    ("yeni_bakim_tl_yil", 40000, "TL/yıl", "varsayım", "Yeni cihazın yıllık planlı bakım maliyeti m_yeni"),
    ("onarim_taban_tl_yil", 25000, "TL/yıl", "varsayım", "5 yaşındaki cihazın yıllık onarım maliyeti o_i tabanı"),
    ("onarim_artis", 0.15, "oran/yıl", "varsayım", "5 yaşından sonra onarım maliyetinin yıllık artışı"),
    ("durus_taban_tl_yil", 15000, "TL/yıl", "varsayım", "5 yaşındaki cihazın yıllık duruş (seans kaybı) maliyeti z_i tabanı"),
    ("durus_artis", 0.15, "oran/yıl", "varsayım", "5 yaşından sonra duruş maliyetinin yıllık artışı"),
    ("r2_aylik_bakim_sayisi", 12, "adet/yıl", "kaynaklı", "Pirim ve Bulut (2023): tek hastane örneğinde yılda 12 aylık bakım"),
    ("amortisman_suresi", 6, "yıl", "muhasebe referansı", "TÜRMOB (2018): %16,66; analiz tetikleyicisi olarak kullanılmaz"),
    ("iletisim_eposta", "(e-posta adresi buraya yazılacak)", "metin", "yer tutucu", "Arayüzdeki genel İletişim bağlantısı bu adrese yönlenir; hocayla görüşmeden sonra güncellenecek"),
]

# --------------------------------------------------------------------------------------
# Kademe tablosu: profil -> kademeler
# --------------------------------------------------------------------------------------
KADEMELER = [
    # profil, kademe, takvim(gün), saat, kapsar, görev, mek, elek, süre, maliyet, kaynak, not
    ("2008K", "A", 91, 1000, "Hayır", "Filtre ve O-ring değişimi [mekanik]; kalibrasyon kontrolü [kalibrasyon]; elektrik güvenliği ölçümü [elektrik]", 1.5, 0.5, 2.0, 4000, "FMCNA (2017)", "3 ay veya 1000 saat, hangisi önce"),
    ("2008K", "C", 365, 4000, "Evet (A)", "A kademesi işleri; yıllık bakım: aşınan parça değişimi [mekanik]; kalibrasyon [kalibrasyon]; elektrik güvenliği [elektrik]", 4.0, 2.0, 5.0, 15000, "FMCNA (2017)", "12 ay veya 4000 saat, hangisi önce"),
    ("2008K", "D", 730, 8000, "Evet (A, C)", "C kademesi işleri; motor fırçalarının değişimi [elektrik/mekanik]", 6.0, 3.0, 8.0, 26000, "FMCNA (2017)", "Kısmen: belgede yalnızca 8000 saatte motor fırçaları; 24 ay takvim eşiği Tablo 3'e uyumlu varsayım"),
    ("2008-6A", "B", 182, None, "Hayır", "Altı aylık önleyici bakım: filtre ve O-ring [mekanik]; kalibrasyon [kalibrasyon]; elektrik güvenliği [elektrik]", 2.5, 1.0, 3.0, 7000, "FMCNA (2008K2, 2008K@home ve 2008K yarıyıllık PM prosedürleri; yıllar Kaynakça'da tamamlanacak)", "6 ay; saat eşiği yok"),
    ("2008-6A", "C", 365, 4000, "Evet (B)", "B kademesi işleri; yıllık bakım [mekanik, kalibrasyon, elektrik]", 4.0, 2.0, 5.0, 15000, "FMCNA (2008K2, 2008K@home ve 2008K yarıyıllık PM prosedürleri; yıllar Kaynakça'da tamamlanacak)", "12 ay veya 4000 saat, hangisi önce"),
    ("2008T", "B", 182, None, "Hayır", "Altı aylık önleyici bakım: filtre ve O-ring [mekanik]; kalibrasyon [kalibrasyon]; elektrik güvenliği [elektrik]", 2.5, 1.0, 3.0, 7000, "FMCNA (2025)", "6 ay; saat eşiği yok"),
    ("2008T", "C", 365, 4000, "Evet (B)", "B kademesi işleri; yıllık bakım [mekanik, kalibrasyon, elektrik]", 4.0, 2.0, 5.0, 15000, "FMCNA (2025)", "12 ay veya 4000 saat, hangisi önce"),
    ("2008T", "D", 730, 8000, "Evet (B, C)", "C kademesi işleri; pompaların yeniden yapımı [mekanik/hidrolik]", 8.0, 3.0, 10.0, 34000, "FMCNA (2025)", "24 ay veya 8000 saat (pompa yeniden yapımı)"),
    ("4008S", "A", 91, None, "Hayır", "Çeyreklik kontrol: filtre ve O-ring [mekanik]; kalibrasyon kontrolü [kalibrasyon]; elektrik güvenliği ölçümü [elektrik]", 1.5, 0.5, 2.0, 4000, "A, B, C: VARSAYIM (4008 S teknik kılavuzunda ara kademe aralığı bulunamadı); D: Fresenius Medical Care (2020)", "3 ay; yalnızca takvim. Varsayım: 4008 S teknik kılavuzunda 3-6-12 aylık aralıklar bulunduğu kabul edildi; teknisyen görüşmesiyle doğrulanacak"),
    ("4008S", "B", 182, None, "Evet (A)", "Altı aylık önleyici bakım: filtre ve O-ring [mekanik]; kalibrasyon [kalibrasyon]; elektrik güvenliği [elektrik]", 2.5, 1.0, 3.0, 7000, "A, B, C: VARSAYIM (4008 S teknik kılavuzunda ara kademe aralığı bulunamadı); D: Fresenius Medical Care (2020)", "6 ay; yalnızca takvim. Varsayım (bkz. A kademesi)"),
    ("4008S", "C", 365, None, "Evet (A, B)", "B kademesi işleri; yıllık bakım [mekanik, kalibrasyon, elektrik]", 4.0, 2.0, 5.0, 15000, "A, B, C: VARSAYIM (4008 S teknik kılavuzunda ara kademe aralığı bulunamadı); D: Fresenius Medical Care (2020)", "12 ay; yalnızca takvim. Varsayım (bkz. A kademesi)"),
    ("4008S", "D", 730, None, "Evet (A, B, C)", "Teknik güvenlik kontrolü (TGK) ve bakım önlemleri (BÖ) [elektrik, kalibrasyon, mekanik]", 5.0, 3.0, 6.0, 24000, "Fresenius Medical Care (2020)", "En geç 24 ay; yalnızca takvim"),
    ("DLG-12", "C", 365, None, "—", "Teknik güvenlik kontrolü (TGK) ve önleyici bakım [elektrik, kalibrasyon, mekanik]", 4.0, 2.0, 5.0, 15000, "B. Braun Avitum (2022)", "En az 12 ayda bir; yalnızca takvim"),
    ("DLG-24", "D", 730, None, "—", "Teknik güvenlik kontrolü (TGK) ve önleyici bakım, 24 ay aralığı [elektrik, kalibrasyon, mekanik]", 5.0, 3.0, 6.0, 24000, "B. Braun Avitum (2022)", "24 ay: yalnızca yazılım 9.1E ve üzeri ve eşik seri numarası sonrası cihazlarda, B. Braun onayıyla; yalnızca takvim"),
    ("SRD-24", "D", 730, None, "—", "Güvenlik kontrolü ve önleyici bakım [elektrik, kalibrasyon, mekanik]", 5.0, 3.0, 6.0, 24000, "Nipro Medical Europe (t.y.)", "24 ayda bir; yalnızca takvim (üretici servis planı broşürü)"),
]
KAYNAK_TURU_4008 = "varsayım (veri bulunamadı)"
KAYNAK_TURU = {"DLG-12": "üretici ek belgesi", "DLG-24": "üretici ek belgesi", "SRD-24": "üretici broşürü (servis planı)"}

# profil, aile_id, aile adı, üretici, açıklama
AILE_PROFIL = [
    ("2008K", "F1", "Fresenius 2008K (çeyreklik/1000 saat)", "Fresenius Medical Care", "Çeyreklik/1000 saat ve yıllık/4000 saat kontrol listeleri"),
    ("2008-6A", "F2", "Fresenius 6 aylık + yıllık/4000 saat (2008K2, 2008K@home, 2008K yarıyıllık program)", "Fresenius Medical Care", "6 aylık ve yıllık/4000 saat kontrol listeleri"),
    ("2008T", "F3", "Fresenius 2008T", "Fresenius Medical Care", "6 ay, yıllık/4000 saat, 2 yıl/8000 saat"),
    ("4008S", "F4", "Fresenius 4008 S", "Fresenius Medical Care", "D: en geç 24 ay (üretici belgesi); A, B, C: 3, 6, 12 ay VARSAYIMDIR (teknik kılavuz bulunamadı); yalnızca takvim"),
    ("DLG-12", "F5", "B. Braun Dialog+", "B. Braun Avitum", "12 ay; yalnızca takvim"),
    ("DLG-24", "F5", "B. Braun Dialog+", "B. Braun Avitum", "24 ay (koşullu uzatma); yalnızca takvim"),
    ("SRD-24", "F6", "Nipro Surdial X", "Nipro", "24 ay; yalnızca takvim"),
]

# model_kodu, model adı, üretici, not
MODELLER = [
    ("2008K", "Fresenius 2008K", "Fresenius Medical Care", "Saat sayacı var"),
    ("2008K2", "Fresenius 2008K2", "Fresenius Medical Care", "Saat sayacı var"),
    ("2008KH", "Fresenius 2008K@home", "Fresenius Medical Care", "Evde hemodiyaliz sürümü; örnek vaka filosunda yok, tip sorgusunda var"),
    ("2008T", "Fresenius 2008T", "Fresenius Medical Care", "Saat sayacı var"),
    ("4008S", "Fresenius 4008 S", "Fresenius Medical Care", "Saat eşiği kullanılmaz; yalnızca takvim. D kademesi belgeli, A-C kademeleri varsayım"),
    ("DLG", "B. Braun Dialog+", "B. Braun Avitum", "12 ay; koşullar sağlanırsa 24 ay"),
    ("DLGH", "B. Braun Dialog+ HDF-Online", "B. Braun Avitum", "Dialog+ ile aynı servis kılavuzu kapsamında; aralık Dialog+ ile aynı kabul edilmiştir (varsayım)"),
    ("SRDX", "Nipro Surdial X", "Nipro", "24 ay; üretici servis planı"),
]

YAZ_ESKI, YAZ_YENI = "Yazılım 9.1E'den eski", "Yazılım 9.1E ve üzeri"
SERI_ONCE = "Eşik seri numarasından önce üretilmiş (233163 / 309020 / 504168; alt modele göre)"
SERI_SONRA = "Eşik seri numarasından sonra üretilmiş"


def _varyantlar():
    v = [
        ("V-2008K-STD", "2008K", "Standart program (çeyreklik/1000 saat)", "", "", "2008K", ""),
        ("V-2008K-YA", "2008K", "Yarıyıllık program (2003 ve sonrası üretim)", "", "", "2008-6A",
         "FMCNA'ya göre 2003 ve sonrasında üretilen veya yenilenen 2008K cihazları yarıyıllık programa uygun olabilir"),
        ("V-2008K2", "2008K2", "", "", "", "2008-6A", ""),
        ("V-2008KH", "2008KH", "", "", "", "2008-6A", ""),
        ("V-2008T", "2008T", "", "", "", "2008T", ""),
        ("V-4008S", "4008S", "", "", "", "4008S", ""),
    ]
    for model in ("DLG", "DLGH"):
        i = 0
        for yaz in (YAZ_ESKI, YAZ_YENI):
            for seri in (SERI_ONCE, SERI_SONRA):
                i += 1
                profil = "DLG-24" if (yaz == YAZ_YENI and seri == SERI_SONRA) else "DLG-12"
                acik = ("24 ay aralığı B. Braun onayına bağlıdır" if profil == "DLG-24"
                        else "12 ayda bir (temkinli seçenek)")
                v.append((f"V-{model}-{i}", model, "", yaz, seri, profil, acik))
    v.append(("V-SRDX", "SRDX", "", "", "", "SRD-24", ""))
    return v


VARYANTLAR = _varyantlar()

# merkez, ad, tür, bölge, vardiya, r, açıklama, veri notu
MERKEZLER = [
    ("M1", "Gülhane EAH (örnek vaka)", "Devlet", "Merkez", 3.0, 6.0, "Merkezi bölgede devlet eğitim ve araştırma hastanesi, üç vardiya",
     "Gülhane Eğitim ve Araştırma Hastanesi bağlamında kurgulanmış ÖRNEK VAKA. Cihaz sayıları, modeller, çalışma saatleri ve bakım geçmişi yapaydır; hastaneden alınmış gerçek veri kullanılmamıştır."),
    ("M2", "Özel diyaliz merkezi (örnek)", "Özel", "Merkez", 2.0, 4.0, "Merkezi bölgede özel diyaliz merkezi, iki vardiya",
     "Kurgusal örnek merkez; tüm veriler yapaydır."),
    ("M3", "Kırsal devlet hastanesi (örnek)", "Devlet", "Kırsal", 1.5, 3.0, "Kırsal devlet hastanesi, düşük yoğunluk",
     "Kurgusal örnek merkez; tüm veriler yapaydır."),
]

# Merkez bazlı filo planı (varsayım): (model, varyant_id ya da None, adet)
FILO_PLANI = {
    "M1": [("2008K", "V-2008K-STD", 6), ("2008K2", "V-2008K2", 3), ("2008T", "V-2008T", 6), ("4008S", "V-4008S", 4),
           ("DLG", None, 3), ("DLGH", None, 1), ("SRDX", "V-SRDX", 2)],
    "M2": [("2008K", "V-2008K-YA", 3), ("2008K2", "V-2008K2", 3), ("2008T", "V-2008T", 5), ("4008S", "V-4008S", 3),
           ("DLG", None, 4), ("DLGH", None, 2), ("SRDX", "V-SRDX", 5)],
    "M3": [("2008K", "V-2008K-STD", 6), ("2008K2", "V-2008K2", 2), ("2008T", "V-2008T", 4), ("4008S", "V-4008S", 3),
           ("DLG", None, 3), ("DLGH", None, 0), ("SRDX", "V-SRDX", 2)],
}
# Model başına yaş aralığı (yıl): kurgusal varsayım
YAS_ARALIGI = {"2008K": (2.0, 11.6), "2008K2": (1.0, 10.5), "2008T": (0.5, 9.8), "4008S": (2.0, 11.6),
               "DLG": (1.0, 11.0), "DLGH": (0.5, 8.0), "SRDX": (0.5, 5.0)}

SENARYOLAR = [
    ("S0", "Taban durum: her merkez kendi hasta/cihaz oranıyla (6 / 4 / 3)", None, None, None),
    ("S1", "Düşük yoğunluk: tüm filo r = 3", 3.0, None, None),
    ("S2", "Orta yoğunluk (iki vardiya): tüm filo r = 4", 4.0, None, None),
    ("S3", "Yüksek yoğunluk (üç vardiya): tüm filo r = 6", 6.0, None, None),
    ("S4", "Mevsimsel artış: r = 4, haziran-ağustos arasında r = 5", 4.0, "6,7,8", 5.0),
]

KAYNAKLAR = [
    ("Teknik kademe eşikleri", "FMCNA (2017, 2025; 2008K2, 2008K@home ve 2008K yarıyıllık PM prosedürleri); B. Braun Avitum (2022); Nipro Medical Europe (t.y.); Fresenius Medical Care (2020)", "üretici belgesi"),
    ("Bakım ailesi ölçütü", "Aynı üretici belgesinde aynı takvimle tanımlanan modeller tek ailede toplanır; bkz. Aile_Profil, Model ve Varyant sayfaları", "tasarım kararı"),
    ("Dialog+ 12/24 ay koşulu", "B. Braun Avitum (2022): en az 12 ay; yazılım 9.1E ve üzeri ile belirli seri numarası sonrası cihazlarda B. Braun onayıyla 24 ay", "üretici belgesi"),
    ("4008 S ara kademeleri (A, B, C)", "Fresenius 4008 S için yalnızca en geç 24 ayda bir teknik güvenlik kontrolü (D) belgelenmiştir; 3, 6 ve 12 aylık aralıklar 2008 serisi yapısına benzetilerek VARSAYILMIŞTIR (teknik kılavuz kamuya açık değil)", "varsayım (veri bulunamadı)"),
    ("Kapsam dışı modeller", "Fresenius 5008/5008S, Gambro/Baxter AK 200 S, AK 95, AK 98 ve Nipro Surdial 55Plus: bakım belgesi var, sayısal aralık kamuya açık metinde görülemedi (hocaya sorulacak)", "kapsam sınırı"),
    ("Rutin katman R1", "Prokalite (2026); Fresenius Medical Care (2020)", "kurum belgesi / üretici belgesi"),
    ("Rutin katman R2 (aylık)", "Pirim ve Bulut (2023)", "tek hastane örneği"),
    ("Ömür sonu yaş ve saat sınırı", "Mactier (2007); Sağlık Bakanlığı (2026, md. 7)", "kılavuz / mevzuat"),
    ("Amortisman süresi", "TÜRMOB (2018)", "muhasebe referansı"),
    ("Kapasite modeli yapısı", "Gürbüz ve Cömert (2012)", "yöntem kaynağı"),
    ("Adam-saat, süre, TL maliyetleri", "—", "varsayım: yeni ailelerde en yakın belgeli kademeye benzetilmiştir; teknisyen görüşmesi ve EKAP ile güncellenecek"),
    ("Yeni cihaz bedeli P (referans fiyat)", "KİK (2026), EKAP İKN 2026/692550: 964 adet hemodiyaliz cihazı, 471.681.344 TL (birim 489.296 TL)", "kamu alımı kaydı"),
    ("P endeksleme (Haziran 2026-Aralık 2026)", "TCMB (2026a) Tüketici fiyatları tablosu, TÜİK serisi: Temmuz-Kasım 2026 aylık %1,78; 1,84; 1,84; 2,58; 1,11 (zincirleme 1,0949); TCMB (2026b) Aralık 2026 Piyasa Katılımcıları Anketi (Aralık 2026 aylık beklenti %0,79)", "resmi istatistik / anket beklentisi"),
    ("P tek alım farkı (toplu alım indirimi %6)", "Callea vd. (2017, merkezî bölgesel alımda aynı ürün için ortalama %10,1 daha düşük fiyat); Wang ve Lin (2025'ten akt. Alberta School of Business, 2025; GPO ölçeği, yaklaşık %4,8); Aalto-Setälä ve Mäkelä (2012, %2-6; en yüksek kademe %6); Clark vd. (2021, yaklaşık %15); U.S. GAO (1985, %11-15)", "cihaz çalışmalarının aralığının (%4,8-10,1) alt yarısı, varsayım"),
    ("Örnek vaka (M1)", "Gülhane Eğitim ve Araştırma Hastanesi bağlamında kurgulanmıştır; gerçek veri kullanılmamıştır", "kurgu"),
    ("Filo, merkez, model dağılımı, bakım geçmişi", "—", "sentetik (sabit tohum 42); model dağılımı ve model yaş aralıkları varsayım"),
]


def kad_sozluk():
    kad = {}
    for profil, k, tak, saat, kapsar, gorev, mek, elek, sure, mal, kaynak, _ in KADEMELER:
        kad.setdefault(profil, {})[k] = dict(takvim=tak, saat=saat, mek=mek, elek=elek, sure=sure, maliyet=mal, gorev=gorev)
    return kad


def filo_uret(rng, par):
    kad = kad_sozluk()
    rng_4008 = np.random.default_rng(TOHUM + 4008)
    var_profil = {v[0]: v[5] for v in VARYANTLAR}
    r_ku = {}
    cihazlar, kayitlar = [], []
    for mk, ad, tur, bolge, vardiya, r, aciklama, vnot in MERKEZLER:
        if r not in r_ku:
            r_ku[r] = bp.Kullanim(lambda d, r=r: r, par)
        ku = r_ku[r]
        liste = []
        for model, var, n in FILO_PLANI[mk]:
            liste += [(model, var)] * n
        siraya = rng.permutation(len(liste))
        for i, idx in enumerate(siraya, 1):
            model, var = liste[idx]
            lo, hi = YAS_ARALIGI[model]
            yas = rng.uniform(lo, hi)
            if var is None:                      # Dialog+ ve HDF-Online: yazılım ve seri koşulu
                yazilim_yeni = rng.random() < 0.7
                seri_sonra = yas < 7.5
                k = 1 + (2 if yazilim_yeni else 0) + (1 if seri_sonra else 0)
                var = f"V-{model}-{k}"
            profil = var_profil[var]
            kod = f"{model}-{mk}-{i:03d}"
            devreye = REF - timedelta(days=int(yas * 365.25))
            kad_tip = kad[profil]
            gen = rng
            if profil == "4008S":
                # 4008 S'ye A-C kademeleri eklendi (varsayım). Filonun geri kalanı değişmesin diye ana akış eski
                # (yalnızca D) kademe tablosuyla aynı sayıda çekilir; yeni geçmiş ayrı bir akıştan üretilir.
                kad_eski = {"D": kad_tip["D"]}
                d0 = bp.Durum(kod, profil, mk, devreye, devreye, 0.0, {"D": (devreye, 0.0)})
                while True:
                    s0 = bp.siradaki(d0, kad_eski, ku)
                    u0 = rng.random()
                    g0 = int(rng.integers(0, 11)) if u0 < 0.75 else int(rng.integers(11, 31)) if u0 < 0.95 else int(rng.integers(31, 76))
                    t0 = max(s0["tarih"], d0.now) + timedelta(days=g0)
                    if t0 > REF:
                        break
                    bp.uygula(d0, s0["kademe"], t0, ku, kad_eski)
                gen = rng_4008
            d = bp.Durum(kod, profil, mk, devreye, devreye, 0.0, {k: (devreye, 0.0) for k in kad_tip})
            while True:
                s = bp.siradaki(d, kad_tip, ku)
                u = gen.random()
                gecikme = int(gen.integers(0, 11)) if u < 0.75 else int(gen.integers(11, 31)) if u < 0.95 else int(gen.integers(31, 76))
                t = max(s["tarih"], d.now) + timedelta(days=gecikme)
                if t > REF:
                    break
                bp.uygula(d, s["kademe"], t, ku, kad_tip)
            c_ref = d.c + ku.saat(d.now, REF)
            for t, k2, h, mek, elek, mal in d.kayit:
                kayitlar.append((kod, t, k2, round(h, 1), mek, elek, mal))
            r2_son = REF - timedelta(days=int(rng.integers(2, 28)))
            nota = "yapay (Gülhane EAH örnek vakası; gerçek veri değil)" if mk == "M1" else "yapay (örnek merkez)"
            cihazlar.append((kod, model, var, mk, devreye, round(c_ref, 1), r2_son, "", nota))
    return cihazlar, kayitlar


def uret(dosya=bp.VERI_DOSYASI):
    rng = np.random.default_rng(TOHUM)
    par = {"seans_hafta": 3.0, "saat_seans": 5.0, "hafta_sayisi": 52.0}
    cihazlar, kayitlar = filo_uret(rng, par)
    with pd.ExcelWriter(dosya, engine="openpyxl") as w:
        pd.DataFrame([("Bu dosya", "Programın veri kaynağıdır: Cihaz, Bakim_Kaydi, Merkez, Parametreler, Kademe, Aile_Profil, Model ve Varyant sayfalarını değiştirerek yeni veriyle çalıştırabilirsiniz.", ""),
                      ("Mavi yazı", "Elle girilmiş giriş değerleri", ""),
                      ("Sarı dolgu", "Varsayım: gerçek veri (teknisyen görüşmesi, EKAP) geldikçe güncellenecek değerler", ""),
                      ("ÖRNEK VAKA", "M1 merkezi, Gülhane Eğitim ve Araştırma Hastanesi bağlamında kurgulanmış bir örnek vakadır. Cihaz sayıları, modeller, çalışma saatleri ve bakım geçmişi yapaydır; hastaneden alınmış gerçek veri kullanılmamıştır.", ""),
                      ("Sentetik veri", "Cihaz ve Bakim_Kaydi sayfaları sabit tohumla (42) üretilmiş sentetik veridir; gerçek bir merkezi temsil etmez", ""),
                      ("Model > Varyant > Profil > Aile", "Kullanıcı modeli seçer; yazılım sürümü, seri numarası veya bakım programı koşulu varyantı belirler; varyant bir profile (Kademe sayfasındaki kademe tablosu) bağlanır; aynı üretici belgesinde aynı takvimle tanımlanan profiller bir ailede toplanır.", ""),
                      ("Yeni model eklemek", "Model sayfasına satır; Varyant sayfasına en az bir satır (koşul yoksa boş bırakın); yeni takvim gerekiyorsa Kademe ve Aile_Profil sayfasına profil ekleyin. Kod değişmez.", ""),
                      ("Örnek cihaz satırı", "cihaz_kodu=DLG-M1-099 | model=DLG | varyant_id=V-DLG-4 | merkez=M1 | devreye_alis=2024-05-01 | saat_sayaci=9800 | son_r2_tarihi=2026-12-10", ""),
                      ("Kapsam dışı", "Fresenius 5008/5008S, Gambro/Baxter AK 200 S/AK 95/AK 98 ve Nipro Surdial 55Plus: bakım belgesi var, sayısal aralık kamuya açık metinde görülemediği için eklenmedi (hocaya sorulacak).", "")],
                     columns=["Başlık", "Açıklama", ""]).to_excel(w, "Okubeni", index=False)
        pd.DataFrame(AILE_PROFIL, columns=["profil", "aile_id", "aile_adi", "uretici", "aciklama"]).to_excel(w, "Aile_Profil", index=False)
        pd.DataFrame(MODELLER, columns=["model_kodu", "model_adi", "uretici", "not"]).to_excel(w, "Model", index=False)
        pd.DataFrame(VARYANTLAR, columns=["varyant_id", "model_kodu", "program_kosulu", "yazilim_kosulu", "seri_kosulu",
                                          "profil", "aciklama"]).to_excel(w, "Varyant", index=False)
        pd.DataFrame([(t, k, tak, saat, kapsar, gorev, mek, elek, sure, mal, (KAYNAK_TURU_4008 if (t == "4008S" and k != "D") else KAYNAK_TURU.get(t, "üretici belgesi")), kaynak, "varsayım", nt)
                      for t, k, tak, saat, kapsar, gorev, mek, elek, sure, mal, kaynak, nt in KADEMELER],
                     columns=["profil", "kademe", "takvim_esigi_gun", "saat_esigi", "alt_kademeyi_kapsar", "gorev_listesi",
                              "mekanik_adam_saat", "elektronik_adam_saat", "sure_saat", "maliyet_tl",
                              "kaynak_turu", "esik_kaynagi", "deger_dayanagi", "not"]).to_excel(w, "Kademe", index=False)
        pd.DataFrame([(m, ad, t, b, v, r, a, n) for m, ad, t, b, v, r, a, n in MERKEZLER],
                     columns=["merkez", "ad", "tur", "bolge", "vardiya", "hasta_cihaz_orani", "aciklama", "veri_notu"]).to_excel(w, "Merkez", index=False)
        pd.DataFrame(cihazlar, columns=["cihaz_kodu", "model", "varyant_id", "merkez", "devreye_alis", "saat_sayaci",
                                        "son_r2_tarihi", "seri_no", "veri_notu"]).to_excel(w, "Cihaz", index=False)
        pd.DataFrame(kayitlar, columns=["cihaz_kodu", "tarih", "kademe", "saat_sayaci", "adam_saat_mek", "adam_saat_elek", "maliyet_tl"]).to_excel(w, "Bakim_Kaydi", index=False)
        pd.DataFrame(SENARYOLAR, columns=["ad", "aciklama", "r", "mevsim_aylar", "mevsim_r"]).to_excel(w, "Senaryo", index=False)
        pd.DataFrame(PARAMETRELER, columns=["parametre", "deger", "birim", "kaynak_turu", "dayanak"]).to_excel(w, "Parametreler", index=False)
        pd.DataFrame(KAYNAKLAR, columns=["kayit", "kaynak", "kaynak_turu"]).to_excel(w, "Kaynak", index=False)
    bicimle(dosya)
    return len(cihazlar), len(kayitlar)


def bicimle(dosya):
    wb = load_workbook(dosya)
    baslik_dolgu = PatternFill("solid", start_color="D9E1F2")
    sari = PatternFill("solid", start_color="FFFF00")
    mavi = Font(name="Arial", size=10, color="0000FF")
    siyah = Font(name="Arial", size=10)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for h in ws[1]:
            h.font = Font(name="Arial", size=10, bold=True)
            h.fill = baslik_dolgu
            h.alignment = Alignment(wrap_text=True, vertical="center")
        for satir in ws.iter_rows(min_row=2):
            for c in satir:
                c.font = siyah
                c.alignment = Alignment(wrap_text=True, vertical="top")
        for i, kol in enumerate(ws.columns, 1):
            en = max((len(str(c.value)) if c.value is not None else 0) for c in kol)
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, en + 2), 70)
    # giriş değerleri mavi, varsayımlar sarı
    ws = wb["Parametreler"]
    for satir in ws.iter_rows(min_row=2):
        satir[1].font = mavi
        if satir[3].value in ("varsayım", "tasarım kararı", "yer tutucu"):
            satir[1].fill = sari
    ws = wb["Kademe"]
    basliklar = [c.value for c in ws[1]]
    for satir in ws.iter_rows(min_row=2):
        for c, b in zip(satir, basliklar):
            if b in ("takvim_esigi_gun", "saat_esigi"):
                c.font = mavi
            if b in ("mekanik_adam_saat", "elektronik_adam_saat", "sure_saat", "maliyet_tl"):
                c.font = mavi
                c.fill = sari
    for ad in ("Cihaz", "Bakim_Kaydi", "Merkez"):
        for satir in wb[ad].iter_rows(min_row=2):
            for c in satir:
                c.font = mavi
    # örnek vaka uyarısı sarı
    for satir in wb["Okubeni"].iter_rows(min_row=2):
        if satir[0].value in ("ÖRNEK VAKA", "Kapsam dışı"):
            for c in satir[:2]:
                c.fill = sari
    ws = wb["Cihaz"]
    ws.column_dimensions["E"].width = 14
    for kol in ("E", "G"):
        for c in ws[kol][1:]:
            c.number_format = "yyyy-mm-dd"
    for c in wb["Bakim_Kaydi"]["B"][1:]:
        c.number_format = "yyyy-mm-dd"
    wb.save(dosya)


if __name__ == "__main__":
    n, m = uret()
    print(f"bakim_veri.xlsx üretildi: {n} cihaz, {m} bakım kaydı")

"""Hastane vakası (Gülhane EAH, Nefroloji) cihaz listesini bakim_veri.xlsx'e AYRI sayfalar olarak ekler.

Mevcut 70 cihazlık yapay filoya (Cihaz, Merkez, Bakim_Kaydi sayfaları) dokunmaz.
Sütunlarda 'beyan' ile 'tahmin' ayrıdır; tahmin edilen her değer doğrulanana kadar işaretlidir.
Kaynaklar:
  - Hastane cihaz listesi (Excel ekran fotoğrafı), 25.12.2026; seri ve künye numaraları
    Aysima Ergin tarafından 25.12.2026'da teyit edildi.
  - Yıllık Periyodik Bakım Formu (Nefroloji, sayfa 4) fotoğrafı: model, künye no.
  - Cihaz üstü etiket ve arka panel fotoğrafları (kalibrasyon etiketi, el yazısı bakım notu, saat sayacı).
Personel adları ve imzalar hiçbir sütunda yer almaz.
"""
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

DOSYA = Path(__file__).with_name("bakim_veri.xlsx")

# (sıra, seri_no, künye_no)
LISTE = [
    (1, "5SXA6F75", "1020955118"), (2, "1SXA3F1H", "1017979160"), (3, "1SXA3F1J", "1017979161"),
    (4, "1SXA3F1K", "1017979159"), (5, "3SXAQ120", "1008306098"), (6, "3SXAP017", "1009108625"),
    (7, "3SXAQ110", "1008305954"), (8, "3SXAQ103", "1008306099"), (9, "5SXA6F72", "1020955117"),
    (10, "3SXAQ516", "1008305953"), (11, "3SXAQ092", "1008305955"), (12, "5SXA6F66", "1020955116"),
    (13, "5SXA6F6D", "1020955114"), (14, "5SXA6F6S", "1020955115"), (15, "3SXAQ512", "1008305957"),
    (16, "3SXAQ420", "1008305956"), (17, "1V5ARR69", "1007796504"), (18, "1V5ARR13", "1007766845"),
    (19, "1V5ARR09", "1007767086"), (20, "217798", "1011284471"), (21, "1V5ARR20", "1008284678"),
]

# 2026 yıllık formunun 4. sayfasında yer alan seriler ve formdaki model adı
FORMDA = {
    "3SXAQ120": "4008 S Classic", "3SXAQ420": "4008 S Classic", "3SXAQ512": "4008 S Classic",
    "3SXAQ516": "4008 S Classic", "1V5ARR69": "4008 B", "1V5ARR13": "4008 B", "1V5ARR09": "4008 B",
    "1SXA3F1H": "4008 S", "1SXA3F1J": "4008 S", "1SXA3F1K": "4008 S",
    "5SXA6F66": "V10 - 4008S", "5SXA6F6D": "V10 - 4008S", "5SXA6F6S": "V10 - 4008S",
    "5SXA6F72": "V10 - 4008S", "5SXA6F75": "V10 - 4008S",
}
FORM_NOTU = "var (sayfa 4); 2026 yıllık kontrol Nisan 2026 (kullanıcı teyidi; teknisyen de nisan dedi)"
FORM_YOK = "bu sayfada yok (başka sayfada olabilir)"

# Cihaz üstü etiketlerden gözlenenler (yalnız fotoğrafı olan iki cihaz)
ETIKET = {
    "5SXA6F75": dict(kal="04/2026 (sonraki 04/2027)", bakim="11.12.2026",
                     durum="cihaz üstünde '1' etiketi; plakada üretim/yıl olarak 2026 yazıyor"),
    "3SXAQ512": dict(kal="02/2026 (sonraki 02/2027)", bakim="18.11.2026",
                     durum="cihaz üstünde '15 YEDEK' etiketi (yedek cihaz); fotoğrafta hasta hattı bağlı"),
}

def grup(seri):
    for onek in ("3SXAQ", "3SXAP", "1SXA3F", "5SXA6F", "1V5ARR"):
        if seri.startswith(onek):
            return {"3SXAQ": "3SXAQ/3SXAP", "3SXAP": "3SXAQ/3SXAP"}.get(onek, onek)
    return "217798 (Dialog)"

BILGI = {
    "3SXAQ/3SXAP": dict(
        yil=2013, guven="orta", yil_dayanak="Beyan: yarısından fazlası 2013. Seri grubuyla eşleme doğrulanmadı"),
    "1SXA3F": dict(
        yil=2022, guven="orta", yil_dayanak="Beyan: 2022'de 3 cihaz geldi. 3 cihazlık seri grubu ve ardışık künye no (159-161) ile eşlendi; doğrulanmadı"),
    "5SXA6F": dict(
        yil=2026, guven="orta", yil_dayanak="Beyan: 2026'da 5 cihaz geldi. 5 cihazlık seri grubu ve ardışık künye no (114-118) ile eşlendi; 5SXA6F75'in plakasında 2026 yazıyor"),
    "1V5ARR": dict(
        yil=2013, guven="düşük", yil_dayanak="Eleme ile: 21 - 3 (2022) - 5 (2026) = 13 cihaz 2013; grup eşlemesi doğrulanmadı"),
    "217798 (Dialog)": dict(
        yil=2013, guven="düşük", yil_dayanak="Eleme ile (bkz. 1V5ARR); doğrulanmadı"),
}


def model_bilgisi(seri, g):
    """(marka_model, dayanak) döndürür."""
    if seri in FORMDA:
        m = FORMDA[seri]
        ad = "Fresenius " + m
        return ad, "2026 yıllık bakım formunda (sayfa 4) bu model adıyla yazılı"
    if g == "3SXAQ/3SXAP":
        return "Fresenius 4008 S", "Bu serinin formda olmayan cihazı; 6 aylık kontrol formunda 4008 S yazılı. 4008 S Classic olabilir, doğrulanmadı"
    if g == "1V5ARR":
        return "Fresenius 4008 B", "Formda yok. Aynı seri önekli üç cihaz formda 4008 B; buna göre tahmin, doğrulanmadı"
    return "B. Braun Dialog+", "Hastanenin 6 aylık kontrol formunda Dialog olarak yazılı"

KAYNAK = "Hastane cihaz listesi (Excel ekran fotoğrafı) 25.12.2026; 2026 yıllık bakım formu sayfa 4 ve cihaz fotoğrafları"

def stil_baslik(ws, genislikler):
    ince = Side(style="thin", color="BBBBBB")
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, size=10)
        c.fill = PatternFill("solid", fgColor="D9E1F2")
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.border = Border(bottom=ince)
    for i, w in enumerate(genislikler):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    ws.freeze_panes = "A2"

KAYNAK_GORUSME = "Biyomedikal tekniker, kişisel görüşme (Aralık 2026)"

# (konu, beyan, güven, nasıl kullanılacak)
BEYAN = [
    ("Cihaz sayısı", "Nefroloji hemodiyaliz ünitesinde 21-22 cihaz var; sayı genel olarak 22'de sabit kalıyor", "sözlü", "Filo büyüklüğü"),
    ("Cihaz modeli", "Üniteyi oluşturan cihazların hepsi 4008 S ve 4008 B", "sözlü; form ve etiketlerle uyumlu", "Model katmanı"),
    ("Yoğun bakım cihazları", "Yoğun bakımda farklı cihazlar var: multiFiltrate 9, multiFiltrate Pro 4 (toplam 13); çalışmaya dahil değil", "sözlü", "Kapsam dışı notu"),
    ("Cihaz akışı", "2022'de 3 cihaz geldi (3 cihaz HEK edildi). 2026'da 5 yeni cihaz geldi, aynı anda 5 cihaz Sinop'taki daha küçük hastanelere gitti", "sözlü", "Yenileme ve devir senaryosu"),
    ("HEK uygulaması", "HEK edilen cihaz listede tutulmuyor; parçaları sökülüp saymanlığa gönderiliyor. Listede HEK cihaz yok", "sözlü", "Listenin kapsamı"),
    ("Kullanım yoğunluğu", "8 saatlik vardiyada cihaz başına standart 2 hasta; günlük hasta sayısı 23 ile 40 arasında değişiyor; olağanüstü durumda 3. vardiya bile yetmeyebilir", "sözlü", "Yük ve kapasite"),
    ("Çalışma süresi", "Cihaz başına ayda yaklaşık 240 saat hasta, dezenfeksiyon ve hazırlıkla yaklaşık 300 saat", "sözlü", "Saat tetikleyicisi için yıllık yaklaşık 3.600 saat"),
    ("Saat sayacı", "Cihazın arka panelinde mekanik sayaç var, menüden okunmuyor. Bir cihazda yaklaşık 26.757 saat okundu", "sayaç fotoğrafı + sözlü", "Gerçek saat örneği"),
    ("Yıllık iç bakım", "Genel olarak Aralık ayında; Ekim'de de başlanabiliyor. Cihaz başına ortalama 4-5 saat; ayrıntılı bakım bir cihazda 2 güne çıkabiliyor. Birkaç gün içinde bitiriliyor, yıla yayılmıyor", "sözlü; cihaz üstü etiketlerle uyumlu (18.11.2026, 11.12.2026)", "Hastane kural katmanı"),
    ("Kalibrasyon", "Yılda bir, genel olarak Şubat'ta; yeni gelen cihazlarda Nisan. Kalibrasyonu ayrı bir ekip yapıyor, kayıt dijital. Cihaz meşgulse ekip 15-20 gün sonra döner", "sözlü; yeşil etiketlerle uyumlu", "Hastane kural katmanı"),
    ("Fiziksel ve fonksiyonel kontrol", "Yıllık periyodik bakım formunda fiziksel ve fonksiyonel kontrol işaretleniyor. 2024'te 4008'lerin hepsi 2 Nisan ve 8 Ekim tarihlerinde yapılmış (6 ayda bir). Nefroloji hastane planında Nisan: 2024, 2025 ve 2026 (ortalama)", "sözlü; 2025 kayıtları elde yok", "Hastane kural katmanı"),
    ("Yedek cihaz", "Tek yedek cihaz var; bakıma alınan cihazın yerine konuyor. Yedek yoksa vardiya düzenine göre idare ediliyor", "sözlü; cihaz üstündeki '15 YEDEK' etiketi", "Kapasite analizi"),
    ("Arıza sayısı", "Son 1 yılda 70 civarı (70'in üzerinde); bir önceki yıl 50'nin üzerinde, 5 yeni cihaz geldiği için daha az", "sözlü, kayıttan bakılmadı", "Düzeltici bakım yükü"),
    ("En sık arızalanan parçalar", "Kullanıcı eli değen yerler: kan pompası kapağı, kan pompası, hava dedektörü kapağı, bakalit ve plastik aksam. Zamana bağlı olarak contalar", "sözlü", "Parça sınıfı ve fiyat eşleme"),
    ("Parça ve fiyat", "Cihaz başına 700-800 parça; fiyatlar 2 € ile 3.000 €'nun üzerinde (önceki görüşme). 4008 S Classic fiyat listesi var (ECE, sayfa 2/8)", "sözlü + fiyat listesi", "Maliyet parametresi"),
    ("Üretici bakım kılavuzu", "Kullanım kılavuzunun 'Maintenance' bölümü yalnızca teknik kılavuza yönlendiriyor, aralık vermiyor", "kılavuz fotoğrafı", "Üretici aralıkları internet kaynaklarından kalır"),
    ("Kayıt tutma", "Bakım cihaz üstüne tarihli etiketle (kaşe ve imza) işleniyor; yıllık form dosyalanıyor; toplu bakım tarih listesi henüz yok; 2025 formları başka birimde", "sözlü", "Gerçek bakım tarihi bulunamıyor"),
]

def beyan_sayfasi(wb):
    if "Gulhane_Beyan" in wb.sheetnames:
        del wb["Gulhane_Beyan"]
    ws = wb.create_sheet("Gulhane_Beyan")
    ws.append(["konu", "beyan", "guven", "kullanim", "kaynak"])
    for k, b, g, u in BEYAN:
        ws.append([k, b, g, u, KAYNAK_GORUSME])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
    stil_baslik(ws, [26, 90, 34, 34, 34])


# 4008 S (Classic) fiyat listesinden (ECE Tıbbi Ürünler ve Sistemleri, sayfa 2/8) örnek kalemler
# (kod, ad, grup, fiyat €). Tam liste hastaneden alınan dosyadadır; burada örnek seçilmiştir.
PARCA = [
    ("6707451", "BLOOD PUMP MODULE ARTERIAL 4008", "pompa", 1653.13),
    ("6707461", "BLOOD PUMP MODULE SN W. 20PIN CABLE 4008", "pompa", 1587.00),
    ("6715481", "HOUSING WITH BOGIE 4008B/S", "gövde", 1418.38),
    ("6718071", "BALANCE CHAMBER COMPLETE 4008", "hidrolik", 1248.18),
    ("6717121", "P.C.B. LP 649 DISPLAY BOARD 4008B", "elektronik", 661.91),
    ("6704301", "P.C.B. LP 632, CPU 2 (SW < 3.0) 4008", "elektronik", 586.26),
    ("6707061", "ULTRAFILTRATION PUMP COMPLETE 4008", "pompa", 471.07),
    ("6707051", "AIR SEPARATION PUMP COMPLETE 4008", "pompa", 353.65),
    ("6712371", "HEATER BLOCK 4008", "hidrolik", 340.41),
    ("6517881", "BLOOD LEAK DETECTOR 4008/5008/S", "sensör", 330.95),
    ("6525681", "RINSE CHAMBER COMPLETE 4008", "hidrolik", 126.91),
    ("6502341", "COMPENSATION VESSEL F.SN BLOOD PUMP 4008", "pompa", 78.90),
    ("6717251", "FRONT FOIL FOR BLOOD PUMP 4008", "pompa", 17.50),
    ("6520291", "SEAL PISTON F.RINSE CHAMBER (VP 10)4008", "conta", 8.04),
    ("6467281", "FILTER 7,0/7,0MM 4008 (PACK.UNIT 10)", "filtre", 6.81),
    ("6711871", "FLAT SEAL FOR HEATER ROD 4008 /VPE10)", "conta", 2.10),
    ("6715771", "FILTER FOR FAN 4008/5008S", "filtre", 1.38),
    ("6700371", "O-RING 12.37X2.62", "conta", 0.48),
]
# Tüm listenin (63 kalem) fiyat bandı özeti; kalem başına 1 adet. 6502341 için fotoğraftaki 78,90 kullanıldı.
BANT = [("< 10 €", 24, 82.73), ("10 - 99,99 €", 20, 860.98), ("100 - 499,99 €", 13, 3485.01), ("500 € ve üzeri", 6, 7154.86)]

def parca_sayfasi(wb):
    if "Yedek_Parca_Ornek" in wb.sheetnames:
        del wb["Yedek_Parca_Ornek"]
    ws = wb.create_sheet("Yedek_Parca_Ornek")
    ws.append(["kod", "ad", "grup", "fiyat_eur", "kaynak"])
    for kod, ad, g, f in PARCA:
        ws.append([kod, ad, g, f, "ECE 4008 S (Classic) fiyat listesi, sayfa 2/8; hastaneden alınan fotoğraf (Aralık 2026)"])
    n = len(PARCA)
    ws.append([])
    ws.append(["Fiyat bandı özeti (63 kalem, 1'er adet)", "kalem", "toplam_eur", "pay", None])
    ilk = ws.max_row + 1
    for ad, adet, tutar in BANT:
        ws.append([ad, adet, tutar, None, None])
    son = ws.max_row
    ws.append(["Toplam", f"=SUM(B{ilk}:B{son})", f"=SUM(C{ilk}:C{son})", None, None])
    top = ws.max_row
    for r in range(ilk, son + 1):
        ws[f"D{r}"] = f"=C{r}/$C${top}"; ws[f"D{r}"].number_format = "0%"
    ws.append([])
    ws.append(["Not: Kalem adları fiyat listesindeki gibi (İngilizce). 6502341 için fotoğraftaki 78,90 yazıldı; Excel dosyasında 78,96 görünüyor. 586,26 ve 126,91 gibi birkaç fiyat okunurken kontrol önerilmişti. Kalem sayısı ve tutarlar fiyat listesinin yalnızca 2. sayfasına aittir (listenin 8 sayfası var). "
               "Fiyatlar avro ve liste fiyatıdır; hastanenin ödediği tutar değildir. Tam liste bu dosyada yoktur."])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in range(2, n + 2):
        ws[f"D{r}"].number_format = "#,##0.00"
    for r in range(ilk, top + 1):
        ws[f"C{r}"].number_format = "#,##0.00"
    stil_baslik(ws, [34, 46, 14, 12, 60])


def dongu_sayfasi(wb):
    """Hastane döngüleri ve parça maliyeti parametreleri (tek kaynak: takip.py ve parca_modeli.py)."""
    import takip, parca_modeli as pm
    for ad in ("Gulhane_Dongu", "Parca_Parametre"):
        if ad in wb.sheetnames:
            del wb[ad]
    ws = wb.create_sheet("Gulhane_Dongu")
    ws.append(["gorev", "katman", "periyot", "ay", "sure_saat_cihaz", "yapan", "dayanak", "dogrulama"])
    for g in takip.DONGU:
        ws.append([g["gorev"], g["katman"], g["periyot"], g["ay"], g["sure_saat"], g["yapan"], g["dayanak"],
                   "varsayım (4008 S ara kademe aralığı bulunamadı)" if "varsayım" in g["katman"] else "teknisyen beyanı, kayıttan doğrulanmadı"
                   if g["katman"].startswith(("hastane", "rutin (operatör)")) else "kaynak belgesi"])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
    stil_baslik(ws, [44, 22, 14, 12, 16, 24, 70, 44])

    pw = wb.create_sheet("Parca_Parametre")
    pw.append(["parametre", "deger", "aciklama"])
    pw.append(["Kur (EUR/TL)", pm.KUR, "TCMB gösterge döviz satış kuru, 24.12.2026 (Foreks aktarımı); arayüzde değiştirilebilir"])
    pw.append(["İşçilik ücreti (TL/adam-saat)", pm.ISCILIK_UCRET, "Varsayım"])
    pw.append([])
    pw.append(["bant", "agirlik", "isciilik_saat", "durus_saat", "aciklama"])
    for i, b in enumerate(pm.BANTLAR):
        pw.append([b, pm.AGIRLIK[i], pm.ISCILIK_SAAT[i], pm.DURUS_SAAT[i],
                   "Varsayım. Ağırlıklar teknisyen beyanına göre ucuz parçalara (kullanıcı eli değen parça, conta) kaydırılmıştır"])
    for row in pw.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
    stil_baslik(pw, [34, 12, 16, 14, 80])


def main():
    wb = openpyxl.load_workbook(DOSYA)
    for ad in ("Gulhane_Vaka", "Gulhane_Yas_Ozeti"):
        if ad in wb.sheetnames:
            del wb[ad]

    ws = wb.create_sheet("Gulhane_Vaka")
    baslik = ["sira", "tur", "cihaz_etiketi", "seri_no", "kunye_no", "seri_grubu", "marka_model",
              "model_dayanagi", "gelis_yili_tahmin", "yas_2026", "tahmin_guveni", "yil_dayanagi",
              "durum", "kalibrasyon_etiketi", "elle_bakim_notu", "yillik_form_2026", "saat_sayaci",
              "kaynak", "dogrulama"]
    ws.append(baslik)
    for sira, seri, kunye in LISTE:
        g = grup(seri); b = BILGI[g]; e = ETIKET.get(seri, {})
        marka, dayanak = model_bilgisi(seri, g)
        r = ws.max_row + 1
        guven = "yüksek" if seri == "5SXA6F75" else b["guven"]
        ws.append([sira, "diyaliz cihazı", f"{sira}. Cihaz", seri, kunye, g, marka, dayanak, b["yil"],
                   f'=IF(I{r}="","",2026-I{r})', guven, b["yil_dayanak"],
                   e.get("durum", "belirtilmedi (faal / kullanımda / HEK bilgisi alınacak)"),
                   e.get("kal", "bilinmiyor"), e.get("bakim", "bilinmiyor"),
                   FORM_NOTU if seri in FORMDA else FORM_YOK, "bilinmiyor", KAYNAK,
                   "Seri ve künye no teyit edildi (25.12.2026); geliş yılı doğrulanmadı"
                   + ("" if seri in FORMDA else "; model formdan doğrulanamadı")])
    # Listede olmayan ama arka panel fotoğrafı bulunan cihaz
    r = ws.max_row + 1
    ws.append([22, "diyaliz cihazı", "Listede yok (sayaç fotoğrafı)", "3XKAQ937", None, "3XKAQ", "Fresenius (model doğrulanmadı)",
               "Arka panel etiketi Fresenius Medical Care; ön panel/model etiketi fotoğrafta yok", None,
               f'=IF(I{r}="","",2026-I{r})', None, "Geliş yılı bilinmiyor",
               "listede yok; Nefroloji'nin 22. cihazı olabilir (teknisyen 22 demişti), doğrulanmadı",
               "bilinmiyor", "bilinmiyor", "bilinmiyor",
               "yaklaşık 26.757 saat (mekanik sayaç; teknisyen sözlü olarak okudu, fotoğrafta son basamak dönerken çekilmiş)",
               "Arka panel ve saat sayacı fotoğrafı, 25.12.2026; teknisyenle konuşma, Aralık 2026",
               "Seri etiketten okunduğu gibi yazıldı (3XKAQ937); hangi cihaza karşılık geldiği ve listeyle ilişkisi doğrulanmadı"])
    # Hurdaya ayrılmış cihaz
    ws.append([None, "hurda (HEK)", "Tek pompalı cihaz", "7VCAJC87", "1010970552", None, "Fresenius 4008-S (tek pompalı)",
               "2026 yıllık bakım formunda (sayfa 4) yazılı", None, None, None, None,
               "HEK edildi (formda elle yazılı)", "bilinmiyor", "bilinmiyor", "formda satırı var, 'HEK edildi' notuyla",
               "bilinmiyor", KAYNAK, "Diyaliz cihazı sayımına girmez"])
    ws.append([None, "yardımcı sistem", "Su arıtma sistemi", None, "1016243668", None, "su arıtma sistemi",
               None, None, None, None, None, None, None, None, None, None,
               "Hastane cihaz listesi (Excel ekran fotoğrafı) 25.12.2026",
               "Künye no listeden okundu; diyaliz cihazı sayımına girmez"])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
    stil_baslik(ws, [6, 14, 18, 12, 13, 16, 20, 42, 12, 9, 12, 52, 36, 22, 14, 40, 22, 40, 44])
    for row in ws.iter_rows(min_row=2, min_col=4, max_col=5):
        for c in row:
            c.number_format = "@"

    oz = wb.create_sheet("Gulhane_Yas_Ozeti")
    oz.append(["kalem", "deger", "aciklama"])
    oz.append(["Diyaliz cihazı sayısı (listede + sayaç cihazı)", '=COUNTIF(Gulhane_Vaka!$B$2:$B$30,"diyaliz cihazı")',
               "21 cihaz listeden, 1 cihaz (3XKAQ937) sayaç fotoğrafından. Teknisyen Nefroloji'de 22 cihaz demişti; eşleşme doğrulanmadı"])
    oz.append(["2013 (tahmin)", '=COUNTIF(Gulhane_Vaka!$I$2:$I$30,2013)', "Beyan: yarısından fazlası 2013. Cihaz bazlı eşleme tahmindir"])
    oz.append(["2022 (tahmin)", '=COUNTIF(Gulhane_Vaka!$I$2:$I$30,2022)', "Beyan: 2022'de 3 cihaz geldi"])
    oz.append(["2026 (tahmin)", '=COUNTIF(Gulhane_Vaka!$I$2:$I$30,2026)', "Beyan: 2026'da 5 cihaz geldi"])
    oz.append(["Ortalama yaş (2026, tahmin)", '=ROUND(AVERAGE(Gulhane_Vaka!$J$2:$J$30),1)', "Geliş yılı bilinen 21 cihaz üzerinden; geliş yılı tahminlerine bağlıdır"])
    oz.append(["13 yaşındaki cihaz oranı (tahmin)", '=B3/(B3+B4+B5)', "Geliş yılı bilinen cihazlar içinde; yenileme analizindeki 8 yıllık ekonomik ömürle karşılaştırılacak"])
    oz.append(["Fresenius 4008 S Classic", '=COUNTIF(Gulhane_Vaka!$G$2:$G$30,"Fresenius 4008 S Classic")', "Formda 4 cihaz (Acil Hemodiyaliz Ünitesi satırları)"])
    oz.append(["Fresenius 4008 S", '=COUNTIF(Gulhane_Vaka!$G$2:$G$30,"Fresenius 4008 S")', "Formda 3 cihaz; 3SXAQ/3SXAP grubunun formda olmayan 4 cihazı tahminle dahil"])
    oz.append(["Fresenius V10 - 4008S", '=COUNTIF(Gulhane_Vaka!$G$2:$G$30,"Fresenius V10 - 4008S")', "Formda 5 cihaz"])
    oz.append(["Fresenius 4008 B", '=COUNTIF(Gulhane_Vaka!$G$2:$G$30,"Fresenius 4008 B")', "Formda 3 cihaz; 1V5ARR20 tahminle dahil"])
    oz.append(["B. Braun Dialog+", '=COUNTIF(Gulhane_Vaka!$G$2:$G$30,"B. Braun Dialog+")', "Bir cihaz"])
    oz.append(["Model doğrulanmamış", '=COUNTIF(Gulhane_Vaka!$G$2:$G$30,"Fresenius (model doğrulanmadı)")', "3XKAQ937"])
    oz.append(["HEK edilmiş cihaz", '=COUNTIF(Gulhane_Vaka!$B$2:$B$30,"hurda (HEK)")', "Formdaki tek pompalı 4008-S; sayıma girmez"])
    for row in oz.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10); c.alignment = Alignment(wrap_text=True, vertical="top")
    oz["B7"].number_format = "0%"
    stil_baslik(oz, [44, 12, 80])
    beyan_sayfasi(wb)
    parca_sayfasi(wb)
    dongu_sayfasi(wb)
    wb.save(DOSYA)
    print("Eklendi:", ["Gulhane_Vaka", "Gulhane_Yas_Ozeti", "Gulhane_Beyan", "Yedek_Parca_Ornek", "Gulhane_Dongu", "Parca_Parametre"])

if __name__ == "__main__":
    main()

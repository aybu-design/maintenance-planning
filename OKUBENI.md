# Hemodiyaliz cihazı bakım planlayıcı (Python + Excel)

Bakım Planlama dersi projesi. Hesaplar Python'da, veri ve çıktılar Excel'dedir.

**Örnek vaka uyarısı:** M1 merkezi Gülhane Eğitim ve Araştırma Hastanesi bağlamında kurgulanmış bir örnek vakadır.
Cihaz sayıları, modeller, çalışma saatleri ve bakım geçmişi yapaydır; hastaneden alınmış gerçek veri kullanılmamıştır.

## Kurulum
    pip install -r requirements.txt

## Veri modeli: model > varyant > profil > aile
* **Model:** kullanıcının seçtiği cihaz tipi (ör. B. Braun Dialog+, Fresenius 2008K2).
* **Varyant:** modelin yazılım sürümü, seri numarası veya bakım programı koşuluna göre ayrışmış hâli.
* **Profil:** bir varyantın uyduğu kademe tablosu (`Kademe` sayfasının anahtarı).
* **Aile:** aynı üretici belgesinde aynı takvimle tanımlanan profillerin grubu (raporda kullanılır, arayüzde görünmez).

Kayıtlı: 8 model, 15 varyant, 7 profil, 6 aile. Yeni model eklemek için `Model` ve `Varyant` sayfalarına satır ekleyin;
yeni takvim gerekiyorsa `Kademe` ve `Aile_Profil` sayfalarına profil ekleyin. Kod değişmez.

Kapsam dışı (bakım belgesi var, sayısal aralık kamuya açık metinde görülemedi): Fresenius 5008/5008S,
Gambro/Baxter AK 200 S / AK 95 / AK 98, Nipro Surdial 55Plus.

## Dosyalar
| Dosya | Görevi |
|---|---|
| `bakim_veri.xlsx` | Programın veri kaynağı (Aile_Profil, Model, Varyant, Kademe, Merkez, Cihaz, Bakim_Kaydi, Senaryo, Parametreler, Kaynak; hastane vakası ve parça sayfaları: Gulhane_Vaka, Gulhane_Yas_Ozeti, Gulhane_Beyan, Yedek_Parca_Ornek, Gulhane_Dongu, Parca_Parametre; toplam 17 sayfa). Mavi yazı = giriş değeri, sarı dolgu = varsayım |
| `bakim_planlayici.py` | Çekirdek: kademe/tarih hesabı, model/varyant çözümleme, genel takvim, yenileme kararı, kapasite ILP, cihaz sorgusu |
| `veri_uret.py` | bakim_veri.xlsx dosyasını üretir (sentetik örnek vaka, sabit tohum 42) |
| `senaryo_calistir.py` | S0–S4 senaryoları, yenileme ve kapasite analizi → `bakim_ciktilari.xlsx` |
| `sekiller_uret.py` | Makale şekilleri (PNG) |
| `tarih_saat.py` | Tarih + saat sayacı girişinden hangi kademenin geldiği, kalan gün/saat, eşik doluluğu serisi ve koşan grafik karesi (`python tarih_saat.py` testleri çalıştırır) |
| `ariza_sim.py` | Planlı bakımın üstüne Weibull aralıklı rastgele arıza simülasyonu (simüle; `python ariza_sim.py` testler) |
| `sim_grafik.py` | Simülasyon sekmesinin ek grafikleri: aylık adam-saat, kümülatif maliyet (planlı/arıza), tek cihaz testere dişi grafiği ve kullanılabilirlik göstergeleri (`python sim_grafik.py` testler) |
| `parca_modeli.py` | Parça fiyat bantları (avro), kur ve işçilikle arıza başına onarım maliyeti (`python parca_modeli.py` testler) |
| `hasta_yonlendirme.py` | Bakıma giren cihazın hastalarını yedek/boş cihaza yerleştiren kural, Gantt çizimi, eşzamanlı bakım kapasitesi (`python hasta_yonlendirme.py --test`) |
| `takip.py` | Takip listesi (gecikmiş / bu hafta / yaklaşan / planlı), tamamlandı ve arıza girişi, hastane döngüleri, ziyaret gruplama (`python takip.py --test`) |
| `akis_semalari.py` | Raporun akış şemaları (işlev adlarını taşır): `python akis_semalari.py cikti_klasoru` |
| `gulhane_vaka_ekle.py`, `gulhane_vaka.py` | Hastane vakası sayfalarını Excel'e ekler; okur ve özetler |
| `simulasyon.py`, `simulasyon_sekiller.py`, `senaryo_calistir.py` | 48 aylık simülasyon, şekiller ve video; senaryo çıktıları |
| `gulhane_veri.py` | Gülhane vakası için 22 gerçek cihazdan Veri nesnesi kurar (yapay geçmiş, sabit tohum) |
| `app.py` | Streamlit arayüzü (kesin araç değildir; mantık `bakim_planlayici.py` içindedir) |

## Kullanım
    python veri_uret.py                                   # veriyi (yeniden) üret
    python bakim_planlayici.py --test                     # doğrulama
    python bakim_planlayici.py --liste                    # modeller ve örnek cihaz kodları
    python bakim_planlayici.py 2008T-M1-001               # cihaz sorgusu (kodlar için --liste)
    python bakim_planlayici.py DLG-M1-013 --tarih 2027-03-01 --senaryo S3
    python senaryo_calistir.py                            # Tablo 7-10 sayfaları
    python sekiller_uret.py                               # şekiller

## Arayüz akışları
1. **Merkez → cihaz → bakım kartı:** merkez seçilir, cihaz listesi o merkeze göre süzülür (yazarak aranabilir), kart gelir.
   Cihaz kodu doğrudan da yazılabilir.
2. **Tip → bakım takvimi (veritabanında kaydı olmayan cihaz):** tip listeden seçilir ya da yazılır. Tip seçilmeden
   program, yazılım sürümü ve seri numarası alanları kilitlidir; seçilince yalnızca o tipin seçenekleri açılır, gerekmeyen
   alan kilitli kalır. Gerekli koşul seçilmeden sonuç çıkmaz. Sonuç, tipin genel bakım takvimidir (kademeler, takvim ve saat
   eşikleri, görevler, adam-saat, süre, maliyet).
3. Sağ üst köşede genel **İletişim** bağlantısı vardır. Adres `Parametreler` sayfasındaki `iletisim_eposta` hücresinden okunur
   (şimdilik yer tutucu; hocayla görüştükten sonra güncellenecek).

## Gerçek veriye geçiş
Cihaz, Bakim_Kaydi, Merkez ve Parametreler sayfalarını gerçek veriyle değiştirin; kod aynı kalır.

## Yöntem (özet)
* Her kademe için takvim eşiği `son + T_k`, saat eşiği `son + (H_k − (c − h))/u`; erken olan geçerlidir, eşitlikte üst kademe.
* u = 52·3·5·r/365 saat/gün (r: hasta/cihaz oranı).
* Üst kademe alt kademenin işlerini kapsar ve sayaçlarını sıfırlar (tasarım kararı).
* Yalnızca takvimli profillerde (4008S, Dialog+, Surdial X) saat eşiği yoktur; saat sayacı yine de tutulur ve yenileme analizinde kullanılır.
* Yenileme analizi: D sayacı ≥ 3, yaş ≥ 10 ya da saat ≥ 40.000 iken açılır; E > Y ise yenileme önerilir.
* Kapasite ILP: max Σ x_j; Σ a_ij x_j ≤ e·b_i; AS_j ≤ x_j ≤ US_j. AS toplamı kapasiteyi aşarsa
  "kapasite açığı" uyarısı verilir, zorunlu alt sınırlar gevşetilir, kalan bakımlar ertesi aya devreder.
* Verim göstergesi: saat eşiği olan kademelerde bakım anına kadar kullanılan saatin eşiğe oranı (`Verim_Gostergesi` sayfası).

## Uyarı
Adam-saat, süre, TL maliyetleri ve kapasite (b_i, e, w) VARSAYIMDIR; yeni ailelerde en yakın belgeli kademeye benzetilmiştir.
Filo, model dağılımı ve model yaş aralıkları sentetiktir. Görev listeleri özet düzeyindedir, üretici kontrol listeleri kopyalanmamıştır.

## Simülasyon (2025-2028)
Geçmiş 2 yıl (bakım kayıtları) ve gelecek 2 yıl (plan) tek zaman çizelgesinde:
- `python simulasyon.py`: 48 aylık tablo ve `bakim_ciktilari_simulasyon.xlsx` (Aylik_48, Yillik_Ozet, Senaryo_24ay, Cihaz_Ay_Matrisi, Olaylar).
- `python simulasyon_sekiller.py`: rapor şekilleri (sekil5-7) ve `simulasyon_videosu.mp4` (ay ay ilerleyen simülasyon).
- `streamlit run app.py` > "Tarih + saat → bakım" sekmesi: tip, değerlendirme tarihi, güncel saat sayacı, günlük kullanım ve son bakım girilir; hangisi önce dolarsa kuralıyla geçerli kademe, durum etiketi, 24 aylık takvim ve oynatılabilir eşik doluluğu grafiği gelir; sonuç Excel olarak indirilir.
- "Hastane vakası (Gülhane)" sekmesi: gerçek cihaz listesi, üretici kuralı ile yılda bir iç bakımın yan yana adam-saati, yedek cihazlı kapasite ve yaş tetikleyicili yenileme ön sinyali (parametreler varsayımdır).
- `streamlit run app.py` > "Simülasyon 2025-2028" sekmesi (rastgele arıza kaydırıcıları β, η, şiddet, tohum; üstte göstergeler: planlı bakım, arıza, adam-saat, maliyet, kullanılabilirlik; Oynat üç grafiği birlikte ilerletir: cihaz×ay takvimi (arıza çarpılı), aylık adam-saat ve kümülatif maliyet, seçilen tek cihazın son bakımdan beri çalışma saati; Excel indirme): Oynat düğmesi zamanı ay ay ilerletir, kaydırıcıyla ay seçilir.
Veriler yapaydır; geçmiş kayıtlar da örnek vakanın kayıtlarıdır.

## 4008 S kademeleri (varsayım)
- Fresenius 4008 S için yalnızca D (en geç 24 ay, TGK ve BÖ) belgelenmiştir. A (3 ay), B (6 ay) ve C (12 ay) kademeleri, 4008 S teknik kılavuzunda ara aralıkların bulunduğu VARSAYILARAK eklenmiştir; yalnızca takvim eşiği vardır, adam-saat ve maliyet 2008 serisindeki karşılık kademelerden alınmıştır.
- `veri_uret.py` filonun geri kalanını değiştirmez (4008 S dışı cihaz ve bakım kayıtları önceki sürümle aynıdır); yalnızca 10 adet 4008 S cihazın geçmiş kayıtları yeniden üretilmiştir.
- Teknik kılavuzdan gerçek aralıklar öğrenilince yalnızca `Kademe` sayfasındaki 4008S satırları güncellenir.

## Hastane vakası (Gülhane EAH, Nefroloji) — gerçek cihaz listesi
- `bakim_veri.xlsx` içinde iki ayrı sayfa: `Gulhane_Vaka` (listedeki 21 cihaz + sayaç fotoğrafından 3XKAQ937 + HEK edilen 1 cihaz: seri no, künye no, marka-model, geliş yılı tahmini, kalibrasyon etiketi, el yazısı bakım notu, yıllık form durumu, saat sayacı) ve `Gulhane_Yas_Ozeti` (sayım ve yaş özeti; formüllü).
- İki sayfa daha: `Gulhane_Beyan` (teknisyenin sözlü anlattıkları: kullanım saati, bakım döngüleri, yedek cihaz, arıza sayısı; hepsi beyan, kayıttan doğrulanmadı) ve `Yedek_Parca_Ornek` (ECE 4008 S fiyat listesi sayfa 2/8'den örnek parçalar ve 63 kalemin fiyat bandı özeti, avro).
- Saat sayacı: 3XKAQ937'de yaklaşık 26.757 saat (teknisyen okudu).
- Mevcut 70 cihazlık yapay filoya (Cihaz, Merkez, Bakim_Kaydi) dokunulmaz.
- Seri ve künye numaraları teyit edilmiştir. Modeller 2026 yıllık bakım formundan alındı (formda olmayan 6 cihazın modeli tahmindir). Geliş yılları DOĞRULANMAMIŞ tahmindir; sayfada işaretlidir. 3XKAQ937'nin listeyle ilişkisi doğrulanmadı.
- Okuma ve özet: `python gulhane_vaka.py`. Ekleme betiği: `gulhane_vaka_ekle.py`.

## Arayüz sayfaları

Arayüz İngilizcedir. Soldaki menüde iki grup vardır, aralarında çizgi bulunur: GÜLHANE Maintenance Planner (gerçek 22 cihaz) ve Maintenance Planner (70 cihazlık örnek filo). Sayfa seçilince öbür gruptaki seçim kalkar.

1. Device lookup (iki grupta): bir cihazın sıradaki bakımı, yapılacak işler, A-D kademe tablosu (aralık, adam-saat, kontrol listesi), geçmiş 2 yıl kayıt ve gelecek 2 yıl plan, "Mark maintenance completed" ve "Report a failure" girişleri, bakım geçmişi Excel indirme.
2. Simulation (iki grupta): 2025-2028 tek zaman çizelgesi (satır = cihaz, işaret = bakım, etiket A1/B2, x = arıza, 31 Aralık 2026 çizgisi, oynat düğmesi), aylık adam-saat ve kümülatif maliyet, tek cihaz simülasyonu, "up to 2026-12" ve "up to 2028-12" olay listeleri (Excel).
3. Maintenance tracking (iki grupta): takip listesi, tamamlandı ve arıza girişleri, replacement analysis; Gülhane grubunda active failure da aynı sayfadadır.
4. Patient routing (yalnız Gülhane): bakıma giren cihazlar için hasta yönlendirme.
5. Due-date calculator (yalnız örnek filo): kayıtsız bir cihaz için hangi kademenin ne zaman geldiğini hesaplar.

Gülhane grubunda cihazlar ve kullanım gerçektir (`gulhane_veri.py`); geçmiş bakım kayıtları, saat sayaçları ve arızalar yapaydır, sonraki iki yıl simülasyondur. Zaman çizelgesi için `plotly` gerekir (requirements.txt içinde).

Yerel: `pip install -r requirements.txt`, sonra `streamlit run app.py` (tarayıcıda açılır).
Çevrimiçi bağlantı için klasörü bir GitHub deposuna yükleyip Streamlit Community Cloud'da `app.py` dosyasını yayımlamak gerekir.

## Gizlilik notu
`Gulhane_Vaka` sayfası cihaz seri ve künye numaralarını içerir. Excel dosyasını paylaşmadan önce bu sütunları silip silmemeye karar verin.

# -*- coding: utf-8 -*-
"""Akış şemalarını (Graphviz) üretir. Her kutunun altındaki işlev adı programdaki gerçek işlevdir.

    python akis_semalari.py [çıktı_klasörü]
Üretilen dosyalar: akis1_genel.png, akis2_siradaki.png, akis3_plan.png, akis4_yonlendirme.png, akis5_ariza_takip.png
"""
import subprocess
import sys
from pathlib import Path

FONT = "DejaVu Sans"
STIL = {"basla": 'shape=box, style="rounded,filled", fillcolor="#DCE8F4"',
        "adim": 'shape=box, style="rounded,filled", fillcolor="#F4F6F8"',
        "karar": 'shape=diamond, style=filled, fillcolor="#FFF2D6"',
        "iyi": 'shape=box, style="rounded,filled", fillcolor="#DDEFDD"',
        "uyari": 'shape=box, style="rounded,filled", fillcolor="#F7D9D9"'}


def dot(ad, dugumler, kenarlar, klasor, rankdir="TB"):
    s = [f'digraph G {{ rankdir={rankdir}; nodesep=0.35; ranksep=0.32; dpi=150;',
         f'node [fontname="{FONT}", fontsize=11, color="#5B6770", penwidth=1.3, margin="0.18,0.10"];',
         f'edge [fontname="{FONT}", fontsize=10, color="#5B6770", penwidth=1.3];']
    for k, (tur, metin) in dugumler.items():
        s.append(f'{k} [{STIL[tur]}, label="{metin}"];')
    for e in kenarlar:
        a, b = e[0], e[1]
        et = f' [label="{e[2]}"]' if len(e) > 2 else ""
        s.append(f"{a} -> {b}{et};")
    s.append("}")
    kaynak = "\n".join(s)
    Path(klasor, ad + ".dot").write_text(kaynak, encoding="utf-8")
    subprocess.run(["dot", "-Tpng", f"-o{Path(klasor, ad + '.png')}", str(Path(klasor, ad + ".dot"))], check=True)


def uret(klasor="."):
    Path(klasor).mkdir(parents=True, exist_ok=True)
    dot("akis1_genel", {
        "a": ("basla", "Başla: Excel veri dosyası okunur\\nVeri()"),
        "b": ("adim", "Kullanıcı cihaz kodunu ve tarihi girer\\nsorgula()"),
        "c": ("karar", "Cihaz kodu kayıtlı mı?"),
        "d": ("adim", "Model ve koşul (yazılım, seri, program)\\nseçilir; varyant bulunur\\nvaryant_coz(), genel_takvim()"),
        "e": ("adim", "Cihaz, varyant ve bakım profili bulunur\\ndurumlar()"),
        "f": ("adim", "Merkezin r değerinden günlük kullanım\\nu = 780·r / 365\\ngunluk_kullanim()"),
        "g": ("adim", "Her kademe için takvim ve saat eşiğinin\\ndolacağı tarih bulunur\\nkademe_tarihleri()"),
        "h": ("adim", "En erken tarihli kademe seçilir (Şekil 3.2)\\nsiradaki()"),
        "i": ("karar", "D sayacı ≥ 3 veya yaş ≥ 10 yıl\\nveya saat ≥ 40.000 mi?"),
        "j": ("adim", "Yıllık bakım + onarım + duruş maliyeti (E)\\nile yeni cihaz maliyeti (Y) karşılaştırılır\\nyenileme_degerlendir()"),
        "k": ("karar", "E > Y mi?"),
        "l": ("uyari", "Karar: Yenileme önerilir"),
        "m": ("iyi", "Karar: Bakıma devam"),
        "n": ("adim", "Bakım kartı: kademe, tarih, görevler,\\nadam-saat, süre, maliyet, geçmiş\\nkart_metni()"),
        "o": ("basla", "Bitir"),
    }, [("a", "b"), ("b", "c"), ("c", "d", "hayır"), ("c", "e", "evet"), ("d", "f"), ("e", "f"), ("f", "g"), ("g", "h"), ("h", "i"),
        ("i", "j", "evet"), ("i", "m", "hayır"), ("j", "k"), ("k", "l", "evet"), ("k", "m", "hayır"), ("l", "n"), ("m", "n"), ("n", "o")],
        klasor)
    dot("akis2_siradaki", {
        "a": ("basla", "Cihaz durumu: son bakım tarihi ve sayaçları\\nsiradaki()"),
        "b": ("adim", "Sıradaki kademe k için\\nkademe_tarihleri()"),
        "c": ("adim", "Takvim tarihi = son bakım + T(k)"),
        "d": ("karar", "Kademe k'nin saat\\neşiği var mı?"),
        "e": ("adim", "Saat tarihi = bugün + kalan saat / günlük kullanım"),
        "f": ("adim", "Kademenin tarihi = iki tarihten erken olan\\nilk dolan eşik: takvim, saat ya da eşzamanlı"),
        "g": ("karar", "Başka kademe\\nkaldı mı?"),
        "h": ("adim", "Tarihe göre sırala; tarihler eşitse üst kademeyi seç"),
        "i": ("basla", "Sıradaki bakım: kademe, tarih, ilk dolan eşik"),
        "j": ("adim", "Bakım yapılınca uygula():\\nüst kademe alt kademelerin sayaçlarını sıfırlar;\\nD yapılırsa D sayacı artar"),
    }, [("a", "b"), ("b", "c"), ("c", "d"), ("d", "e", "evet"), ("d", "f", "hayır"), ("e", "f"), ("f", "g"), ("g", "b", "evet"),
        ("g", "h", "hayır"), ("h", "i"), ("i", "j")], klasor)
    dot("akis3_plan", {
        "a": ("basla", "Plan yılı ve kullanım senaryosu (S0-S4) seçilir\\nplan_calistir()"),
        "b": ("adim", "Ay m = 1"),
        "c": ("adim", "Her cihazın sıradaki bakımı bulunur (Şekil 3.2)\\nAy içinde dolanlar: zorunlu (alt sınır)\\nAy sonundan w gün içinde dolanlar: öne çekilebilir (üst sınır)"),
        "d": ("adim", "Kapasite modeli (tamsayılı doğrusal programlama):\\nen çok bakım; mekanik ve elektronik\\nteknisyen saati kapasiteyi aşmasın\\nkapasite_coz()"),
        "e": ("karar", "Çözüm var mı?"),
        "f": ("uyari", "Kapasite açığı uyarısı;\\nzorunlu alt sınır gevşetilir"),
        "g": ("adim", "Seçilen bakımlar en erken tarihli cihazlardan\\nbaşlayarak atanır; sayaçlar güncellenir\\nuygula()"),
        "h": ("adim", "Aylık yük, doluluk, maliyet ve verim kaydedilir"),
        "i": ("karar", "Son ay mı?"),
        "j": ("adim", "m = m + 1"),
        "k": ("basla", "Excel çıktısı: bakım olayları ve aylık plan\\nsenaryo_calistir(), simulasyon.py"),
    }, [("a", "b"), ("b", "c"), ("c", "d"), ("d", "e"), ("e", "g", "evet"), ("e", "f", "hayır"), ("f", "g"), ("g", "h"), ("h", "i"),
        ("i", "k", "evet"), ("i", "j", "hayır"), ("j", "c")], klasor)
    dot("akis4_yonlendirme", {
        "a": ("basla", "Gün, günlük hasta sayısı ve bakıma giren\\ncihazlar (başlangıç, süre) girilir\\nyerlestir()"),
        "b": ("adim", "Hastalar iki vardiyaya dengeli bölünür;\\nher hasta bir cihaza ve vardiyaya atanır\\nvardiya_dagit()"),
        "c": ("adim", "Bakımla çakışan cihaz-vardiya çiftleri engellenir;\\nengelsiz hastalar kendi yerinde kalır"),
        "d": ("karar", "Engellenen hasta var mı?"),
        "e": ("adim", "Aynı vardiyada önce yedek cihazda,\\nsonra boş yeri olan cihazda yer aranır"),
        "f": ("karar", "Yer bulundu mu?"),
        "g": ("adim", "Diğer vardiyada yer aranır"),
        "h": ("karar", "Yer bulundu mu?"),
        "i": ("uyari", "Hasta 'yer yok' listesine alınır"),
        "j": ("adim", "Hasta yeni cihaza yazılır;\\nyönlendirme kaydı tutulur"),
        "k": ("adim", "Cihaz çubukları (seans, dezenfeksiyon, bakım) ve\\nboşa çıkış saatleri hesaplanır\\nciz(), bos_saat_tablosu()"),
        "l": ("basla", "Gantt şeması, yönlendirme tablosu, boşa çıkış saatleri"),
    }, [("a", "b"), ("b", "c"), ("c", "d"), ("d", "e", "evet"), ("d", "k", "hayır"), ("e", "f"), ("f", "j", "evet"), ("f", "g", "hayır"),
        ("g", "h"), ("h", "j", "evet"), ("h", "i", "hayır"), ("i", "d"), ("j", "d"), ("k", "l")], klasor)
    dot("akis5_ariza_takip", {
        "a": ("basla", "Filo durumu ve tarih\\nTakip.liste()"),
        "b": ("adim", "Her cihazın sıradaki bakımı ve kalan günü;\\ndurum: gecikmiş, bu hafta, yaklaşan, planlı"),
        "c": ("karar", "Olay nedir?"),
        "d": ("adim", "Bakım yapıldı: Takip.tamamla()\\nuygula() ile sayaçlar güncellenir;\\nplana göre fark kaydedilir"),
        "e": ("adim", "Arıza bildirildi: Takip.ariza_bildir()\\nparça fiyatı × kur + işçilik = maliyet"),
        "f": ("karar", "Sıradaki planlı bakım\\n30 gün içinde mi?"),
        "g": ("iyi", "Öneri: onarımla aynı ziyarette yap"),
        "h": ("adim", "Öneri: ayrı iş olarak planla"),
        "i": ("adim", "Plan olayları merkez bazında gruplanır;\\nbakımlar yalnızca öne çekilir\\nziyaret_grupla()"),
        "j": ("basla", "Güncel liste, ziyaret planı, Excel çıktısı"),
        "k": ("adim", "Simüle arıza: Weibull(β, η) aralıklarla\\nparça bandı seçilir; maliyet ve duruş yazılır\\nariza_sim.simule()"),
    }, [("a", "b"), ("b", "c"), ("c", "d", "bakım"), ("c", "e", "arıza"), ("c", "i", "gruplama"), ("e", "f"), ("f", "g", "evet"),
        ("f", "h", "hayır"), ("d", "j"), ("g", "j"), ("h", "j"), ("i", "j"), ("k", "j")], klasor)


if __name__ == "__main__":
    uret(sys.argv[1] if len(sys.argv) > 1 else ".")

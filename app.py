# -*- coding: utf-8 -*-
"""Hemodiyaliz cihazı bakım planlayıcı: Streamlit arayüzü.

Kurulum ve çalıştırma:
    pip install -r requirements.txt
    streamlit run app.py

Hesaplar bakim_planlayici.py içindeki aynı motorla yapılır; bu dosya yalnızca ekranı kurar.
Arayüz aracı henüz kesin değildir: tüm hesap ve seçenek mantığı bakim_planlayici.py içindedir
(modeller, kosul_secenekleri, varyant_coz, genel_takvim, merkez_cihazlari), bu yüzden bu dosya başka bir
arayüz aracıyla (ör. Gradio, Tkinter, web sayfası) yeniden yazılabilir.
Senaryo, yenileme ve kapasite sekmeleri için önce `python senaryo_calistir.py` çalıştırılmış olmalıdır.
"""
from urllib.parse import quote

import time
from datetime import timedelta
from io import BytesIO

import pandas as pd
import streamlit as st

import bakim_planlayici as bp
import simulasyon as sim
import simulasyon_sekiller as simsek
import tarih_saat as ts
import ariza_sim as ariza
import sim_grafik as sg
import gulhane_vaka as gv
import takip as tk
import hasta_yonlendirme as hy
import parca_modeli as pm

st.set_page_config(page_title="Bakım Planlayıcı", layout="wide")


@st.cache_resource
def veri_yukle():
    return bp.Veri()


@st.cache_data
def ciktilari_yukle():
    dosya = bp.KLASOR / "bakim_ciktilari.xlsx"
    return pd.read_excel(dosya, sheet_name=None) if dosya.exists() else None


veri = veri_yukle()
cikti = ciktilari_yukle()
sayac = bp.kayit_sayilari(veri)

# ---------------------------------------------------------------- Başlık ve köşede genel iletişim
sol, sag = st.columns([6, 1])
sol.title("Hemodiyaliz cihazı bakım planlayıcı")
mail = str(veri.par.get("iletisim_eposta", ""))
if "@" in mail:
    konu = quote("Bakım planlayıcı: öneri veya listede olmayan cihaz tipi")
    sag.markdown(f"<div style='text-align:right;padding-top:1.4rem'><a href='mailto:{mail}?subject={konu}'>✉ İletişim</a></div>",
                 unsafe_allow_html=True)
else:
    sag.markdown("<div style='text-align:right;padding-top:1.4rem;color:#888'>İletişim (adres tanımlı değil)</div>",
                 unsafe_allow_html=True)
st.caption("Örnek vaka: veriler yapaydır, gerçek hastane verisi içermez. Adam-saat, süre ve TL değerleri varsayımdır.")

(sekme_sorgu, sekme_tarih, sekme_takip, sekme_tip, sekme_senaryo, sekme_yenileme, sekme_kapasite, sekme_sim,
 sekme_vaka, sekme_parca) = st.tabs(
    ["Merkez → cihaz", "Tarih + saat → bakım", "Takip ve arıza", "Tip → bakım takvimi", "Senaryolar", "Yenileme analizi",
     "Kapasite", "Simülasyon 2025-2028", "Hastane vakası (Gülhane)", "Parça ve fiyat"])

with sekme_sorgu:
    c1, c2, c3, c4 = st.columns([2, 3, 1, 1])
    merkez = c1.selectbox("Merkez", list(veri.merkez.index), format_func=lambda m: f"{m}: {bp.merkez_adi(veri, m)}")
    cihazlar = bp.merkez_cihazlari(veri, merkez)
    etiket = {c["kod"]: f'{c["kod"]}: {c["model_adi"]}' + (f' ({c["kosul"]})' if c["kosul"] else "") for c in cihazlar}
    kod = c2.selectbox("Cihaz (yazarak arayabilirsiniz)", list(etiket), format_func=lambda k: etiket[k])
    tarih = c3.date_input("Sorgu tarihi", value=veri.referans, min_value=veri.referans)
    senaryo = c4.selectbox("Senaryo", list(veri.senaryolar))
    yazilan = st.text_input("Ya da cihaz kodunu doğrudan yazın (ör. 2008T-M1-007)", "")
    if yazilan.strip():
        kod = yazilan.strip().upper()

    try:
        s = bp.sorgula(veri, kod, tarih, senaryo)
    except (KeyError, ValueError) as hata:
        st.error(str(hata))
    else:
        sira = s["siradaki"]
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Sıradaki kademe", sira["kademe"])
        m2.metric("Tahmini tarih", sira["tarih"].strftime("%d.%m.%Y"), f"{(sira['tarih'] - tarih).days} gün")
        m3.metric("İlk dolan eşik", sira["ilk"])
        m4.metric("Saat sayacı", f"{s['saat']:,.0f}".replace(",", "."), f"yaş {s['yas']:.1f}", delta_color="off")
        st.caption(f"{s['model_adi']}" + (f": {s['kosul']}" if s["kosul"] else ""))

        gecmis = pd.DataFrame(s["gecmis"], columns=["Tarih", "Kademe", "Saat sayacı", "Mekanik a-s",
                                                    "Elektronik a-s", "Maliyet (TL)"])
        st.subheader("Bakım geçmişi (son 5 kayıt)")
        st.dataframe(gecmis, hide_index=True, use_container_width=True)

        st.subheader("Kademelere göre eşik tarihleri (hangisi önce dolarsa o geçerli)")
        tarihler = pd.DataFrame([dict(
            Kademe=a["kademe"],
            **{"Takvim eşiği": a["takvim"].strftime("%d.%m.%Y"),
               "Saat eşiği": a["saat"].strftime("%d.%m.%Y") if a["saat"] else "saat eşiği yok",
               "Geçerli tarih": a["tarih"].strftime("%d.%m.%Y"), "İlk dolan": a["ilk"]}) for a in s["tum"]])
        st.dataframe(tarihler, hide_index=True, use_container_width=True)

        yen = s["yenileme"]
        if yen:
            E, Y = f"{yen['E']:,}".replace(",", "."), f"{yen['Y']:,}".replace(",", ".")
            mesaj = f"Yenileme analizi açık ({yen['tetik']}): E = {E} TL/yıl, Y = {Y} TL/yıl. Karar: {yen['karar']}."
            (st.warning if yen["karar"] == "Yenileme önerilir" else st.info)(mesaj)

        with st.expander("Tam kart (Şekil 2 biçimi)"):
            st.code(bp.kart_metni(s, veri), language=None)

# ---------------------------------------------------------------- Tarih + çalışma saati → hangi bakım
with sekme_tarih:
    st.markdown("**Tarihi ve saat sayacını girin, hangi bakım kademesine denk geldiğini görün.** "
                "Kademe, takvim ya da saat eşiğinden hangisi önce dolarsa o tarihte gelir; üst kademe alt kademeleri kapsar.")
    adlar_t = {m["kod"]: m["ad"] for m in bp.modeller(veri)}
    t1, t2, t3, t4 = st.columns([3, 2, 2, 2])
    model_t = t1.selectbox("Cihaz tipi", list(adlar_t), index=None, placeholder="Tip seçin veya yazmaya başlayın",
                           format_func=lambda k: adlar_t[k], key="ts_model")
    sec_t = bp.kosul_secenekleri(veri, model_t) if model_t else dict(program=[], yazilim=[], seri=[])
    program_t = t2.selectbox("Bakım programı", sec_t["program"], index=None, disabled=not sec_t["program"],
                             placeholder="Gerekmez" if model_t else "Önce tip seçin", key=f"ts_program_{model_t}")
    yazilim_t = t3.selectbox("Yazılım sürümü", sec_t["yazilim"], index=None, disabled=not sec_t["yazilim"],
                             placeholder="Gerekmez" if model_t else "Önce tip seçin", key=f"ts_yazilim_{model_t}")
    seri_t = t4.selectbox("Seri numarası", sec_t["seri"], index=None, disabled=not sec_t["seri"],
                          placeholder="Gerekmez" if model_t else "Önce tip seçin", key=f"ts_seri_{model_t}")
    if not model_t:
        st.info("Başlamak için cihaz tipini seçin.")
    else:
        try:
            vid_t = bp.varyant_coz(veri, model_t, program_t, yazilim_t, seri_t)
        except ValueError as hata:
            st.info(str(hata))
            vid_t = None
        if vid_t:
            profil_t = veri.varyant_df.loc[vid_t, "profil"]
            kad_t = veri.kad[profil_t]
            kosul_t = bp.kosul_metni(veri, vid_t)
            if kosul_t:
                st.caption(kosul_t)
            g1, g2, g3, g4, g5 = st.columns(5)
            ev_t = g1.date_input("Değerlendirme tarihi", value=veri.referans, min_value=bp.KUM_BAS, max_value=bp.KUM_SON,
                                 key="ts_ev")
            guncel_t = g2.number_input("Güncel saat sayacı", min_value=0.0, value=20000.0, step=100.0, key="ts_guncel")
            kul_t = g3.number_input("Günlük kullanım (saat/gün)", min_value=0.5, max_value=24.0, value=8.5, step=0.5,
                                    key="ts_kul", help="Cihazın ortalama günlük çalışma saati. Hasta/cihaz oranı r=4 için yaklaşık 8,5.")
            son_t = g4.date_input("Son bakım tarihi", value=ev_t - timedelta(days=120), min_value=bp.KUM_BAS,
                                  max_value=ev_t, key="ts_son")
            son_saat_t = g5.number_input("Son bakımdaki saat sayacı", min_value=0.0,
                                         value=max(0.0, guncel_t - 120 * kul_t), step=100.0, key="ts_son_saat")
            ayri_t = {}
            with st.expander("Kademe bazında ayrı kayıt gireceğim (isteğe bağlı)"):
                st.caption("Boş bırakırsanız son bakımın tüm kademeleri kapsadığı varsayılır.")
                for k in kad_t:
                    a1, a2 = st.columns(2)
                    tk = a1.date_input(f"{k}: son yapılma tarihi", value=None, min_value=bp.KUM_BAS, max_value=ev_t,
                                       key=f"ts_{profil_t}_{k}_t")
                    hk = a2.number_input(f"{k}: o andaki saat sayacı", min_value=0.0, value=float(son_saat_t), step=100.0,
                                         key=f"ts_{profil_t}_{k}_h")
                    if tk is not None:
                        ayri_t[k] = (tk, hk)
            try:
                son_kay = ts.gecerli_kayitlar(veri, profil_t, son_t, son_saat_t, ayri_t)
                sn = ts.hesapla(veri, profil_t, ev_t, son_kay, guncel_t, kul_t)
            except ValueError as hata:
                st.error(str(hata))
                sn = None
            if sn:
                gec, sira_t = sn["gecerli"], sn["siradaki"]
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Bu tarihte geçerli kademe", gec["kademe"] if gec else "Dolmuş kademe yok")
                m2.metric("Sıradaki kademe", sira_t["kademe"], f"{(sira_t['tarih'] - ev_t).days} gün", delta_color="off")
                m3.metric("Sıradaki bakım tarihi", sira_t["tarih"].strftime("%d.%m.%Y"))
                m4.metric("İlk dolan eşik", sira_t["ilk"])
                (st.warning if gec else st.success)(ts.ozet_cumlesi(sn))

                tablo_t = pd.DataFrame([{
                    "Kademe": s_["kademe"],
                    "Takvim eşiği (gün)": s_["takvim_esigi_gun"],
                    "Geçen gün": s_["gecen_gun"],
                    "Saat eşiği": "yok" if s_["saat_esigi"] is None else int(s_["saat_esigi"]),
                    "Geçen saat": s_["gecen_saat"],
                    "Kalan saat": "-" if s_["kalan_saat"] is None else s_["kalan_saat"],
                    "Takvim tarihi": s_["takvim_tarihi"].strftime("%d.%m.%Y"),
                    "Saat tarihi": "-" if s_["saat_tarihi"] is None else s_["saat_tarihi"].strftime("%d.%m.%Y"),
                    "Geçerli tarih": s_["gecerli_tarih"].strftime("%d.%m.%Y"),
                    "İlk dolan": s_["ilk"], "Kalan gün": s_["kalan_gun"], "Durum": s_["durum"],
                    "Mek a-s": s_["mek"], "Elek a-s": s_["elek"], "Süre (saat)": s_["sure"],
                    "Maliyet (TL, varsayım)": s_["maliyet"]} for s_ in sn["satirlar"]])

                def renk_durum(v):
                    ton = {"Gecikmiş": "background-color:#FEE2E2;color:#B91C1C", "Bugün": "background-color:#FED7AA;color:#C2410C",
                           "Yaklaşıyor": "background-color:#FEF3C7;color:#92400E", "Planlı": "background-color:#DCFCE7;color:#166534"}
                    return ton.get(v, "")

                stil_t = tablo_t.style
                stil_t = (stil_t.map if hasattr(stil_t, "map") else stil_t.applymap)(renk_durum, subset=["Durum"])
                st.dataframe(stil_t, hide_index=True, use_container_width=True)
                st.caption("Gecikmiş: geçerli tarih geçmiş. Yaklaşıyor: 30 gün içinde. Eşikler üretici belgelerinden; "
                           "adam-saat, süre ve maliyet varsayımdır.")

                # ---- koşan grafik
                st.subheader("Eşik doluluğu: geçmişten gelecek 2 yıla")
                st.caption("Çizgi, her kademenin eşiğine ne kadar yaklaştığını gösterir (%100 = bakım zamanı). "
                           "Gri alan geçmiştir, kesikli çizgi değerlendirme tarihidir; sonrası zamanında bakım yapılacağı "
                           "varsayımıyla bir tahmindir. Bakım günü çizgi sıfırlanır.")
                olay_t = ts.ileri_sar(veri, sn, 24)
                gunler_t, seri_t_ = ts.doluluk_serisi(sn, olay_t)
                h1, h2 = st.columns([1, 3])
                hiz_t = h1.select_slider("Hız", options=["Yavaş", "Normal", "Hızlı"], value="Normal", key="ts_hiz")
                oynat_t = h2.button("▶ Oynat (baştan)", key="ts_oynat")
                if "ts_gun" not in st.session_state or st.session_state["ts_gun"] >= len(gunler_t):
                    st.session_state["ts_gun"] = len(gunler_t) - 1
                gun_sec = st.slider("Gün", 0, len(gunler_t) - 1, key="ts_gun",
                                    format="%d", help="Kaydırıcı, başlangıçtan itibaren kaçıncı gün olduğunu gösterir.")
                kare_t = st.empty()
                adim_t, bekle_t = {"Yavaş": (5, 0.12), "Normal": (7, 0.06), "Hızlı": (14, 0.04)}[hiz_t]
                baslik_t = f"{adlar_t[model_t]}"
                if oynat_t:
                    for j in list(range(0, len(gunler_t), adim_t)) + [len(gunler_t) - 1]:
                        kare_t.image(ts.kare(sn, olay_t, gunler_t, seri_t_, j, baslik_t), use_container_width=True)
                        time.sleep(bekle_t)
                else:
                    kare_t.image(ts.kare(sn, olay_t, gunler_t, seri_t_, gun_sec, baslik_t), use_container_width=True)

                st.subheader("Önümüzdeki 24 ayın bakım takvimi")
                if olay_t:
                    ot = pd.DataFrame(olay_t)
                    tablo_o = ot.assign(tarih=ot["tarih"].apply(lambda d: d.strftime("%d.%m.%Y")))[
                        ["tarih", "kademe", "saat_sayaci", "ilk", "mek", "elek", "sure", "maliyet"]]
                    tablo_o.columns = ["Tarih", "Kademe", "Saat sayacı", "İlk dolan", "Mek a-s", "Elek a-s", "Süre (saat)",
                                       "Maliyet (TL, varsayım)"]
                    st.dataframe(tablo_o, hide_index=True, use_container_width=True)
                    o1, o2, o3 = st.columns(3)
                    o1.metric("Bakım sayısı", len(ot))
                    o2.metric("Toplam adam-saat", f"{(ot['mek'] + ot['elek']).sum():,.0f}".replace(",", "."))
                    o3.metric("Toplam maliyet (TL)", f"{ot['maliyet'].sum():,.0f}".replace(",", "."))
                    aylik_t = ot.assign(ay=ot["tarih"].apply(lambda d: d.strftime("%Y-%m"))).groupby("ay").size()
                    st.bar_chart(aylik_t.rename("Bakım sayısı"))
                else:
                    tablo_o = pd.DataFrame()
                    st.info("24 ay içinde planlanan bakım yok.")

                cikti_t = BytesIO()
                with pd.ExcelWriter(cikti_t, engine="openpyxl") as yaz:
                    pd.DataFrame({"Bilgi": ["Cihaz tipi", "Bakım profili", "Değerlendirme tarihi", "Güncel saat sayacı",
                                            "Günlük kullanım (saat/gün)", "Not"],
                                  "Değer": [adlar_t[model_t], profil_t, ev_t.strftime("%d.%m.%Y"), guncel_t, kul_t,
                                            "Eşikler üretici belgelerinden; adam-saat, süre, maliyet varsayımdır"]}
                                 ).to_excel(yaz, sheet_name="Girdi", index=False)
                    tablo_t.to_excel(yaz, sheet_name="Kademe sonuçları", index=False)
                    tablo_o.to_excel(yaz, sheet_name="24 aylık takvim", index=False)
                st.download_button("Sonucu Excel olarak indir", data=cikti_t.getvalue(),
                                   file_name="tarih_saat_bakim_sonucu.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------------------------------------------------------------- Tip → genel bakım takvimi
# ---------------------------------------------------------------- Takip ve arıza: geciken/yaklaşan, tamamlandı, aktif arıza, ziyaret
@st.cache_data(show_spinner="Plan olayları hesaplanıyor...")
def plan_olaylari(senaryo_adi):
    v = veri_yukle()
    s_ = sim.simule_et(v, senaryo_adi)
    o = s_["olaylar"]
    return o[o["donem"].str.startswith("Gel")].reset_index(drop=True)


with sekme_takip:
    st.markdown("**Bakım takibi.** Her cihazın sıradaki bakımı, kalan günü ve durumu listelenir. Bir bakım yapıldığında "
                "'Tamamlandı' ile işlenir; program üst kademenin alt kademeleri kapsadığını uygular ve sıradaki bakımı yeniden hesaplar. "
                "Bu sekmedeki değişiklikler yalnızca oturum boyunca tutulur ve Excel olarak indirilebilir.")
    if "takip" not in st.session_state:
        st.session_state["takip"] = tk.Takip(veri)
    tp = st.session_state["takip"]
    ust1, ust2 = st.columns([1, 1])
    pencere = ust1.slider("'Yaklaşan' penceresi (gün)", 7, 90, 30, key="tp_pencere")
    sadece = ust2.multiselect("Durum", ["Gecikmiş", "Bu hafta", "Yaklaşan", "Planlı"], default=["Gecikmiş", "Bu hafta", "Yaklaşan"],
                              key="tp_durum")
    L = tp.liste(pencere=pencere)
    m1, m2, m3, m4 = st.columns(4)
    for kol, ad in zip((m1, m2, m3, m4), ("Gecikmiş", "Bu hafta", "Yaklaşan", "Planlı")):
        kol.metric(ad, int((L["durum"] == ad).sum()))
    renk = {"Gecikmiş": "background-color:#F4C7C3", "Bu hafta": "background-color:#FCE8B2",
            "Yaklaşan": "background-color:#FFF8D6", "Planlı": ""}
    G = L[L["durum"].isin(sadece)].copy()
    G["tarih"] = pd.to_datetime(G["tarih"]).dt.strftime("%d.%m.%Y")
    G = G.rename(columns={"kod": "Cihaz", "model": "Model", "merkez": "Merkez", "kademe": "Sıradaki kademe", "tarih": "Tarih",
                          "kalan_gun": "Kalan gün", "durum": "Durum", "ilk": "İlk dolan eşik", "saat_sayaci": "Saat sayacı"})
    stil = G.style
    stil = (stil.map if hasattr(stil, "map") else stil.applymap)(lambda v: renk.get(v, ""), subset=["Durum"])
    st.dataframe(stil, hide_index=True, use_container_width=True)

    st.subheader("Bakımı 'tamamlandı' olarak işle")
    t1, t2, t3, t4 = st.columns(4)
    kod_t = t1.selectbox("Cihaz", list(L["kod"]), key="tp_kod")
    sat = L[L["kod"] == kod_t].iloc[0]
    kad_t = t2.selectbox("Yapılan kademe", list(veri.kad[tp.durum[kod_t].tip]),
                         index=list(veri.kad[tp.durum[kod_t].tip]).index(sat["kademe"]), key="tp_kad")
    tar_t = t3.date_input("Yapılış tarihi", value=max(veri.referans, tp.durum[kod_t].now), min_value=tp.durum[kod_t].now, key="tp_tar")
    say_t = t4.number_input("Saat sayacı (0 = hesaplanan)", min_value=0.0, value=0.0, step=100.0, key="tp_say")
    if st.button("Tamamlandı", key="tp_tamam"):
        try:
            r = tp.tamamla(kod_t, kad_t, tar_t, saat_sayaci=(say_t or None))
            st.success(f"{kod_t}: {r['kademe']} kademesi {r['tarih']:%d.%m.%Y} tarihinde işlendi "
                       f"(plan {r['planli_tarih']:%d.%m.%Y}, fark {r['gecikme_gun']:+d} gün). "
                       f"Sıradaki bakım: {r['yeni_kademe']} kademesi, {r['yeni_tarih']:%d.%m.%Y}.")
        except Exception as hata:
            st.error(str(hata))
    if tp.tamamlanan:
        st.dataframe(pd.DataFrame(tp.tamamlanan), hide_index=True, use_container_width=True)

    st.subheader("Aktif arıza")
    pl = pm.parca_listesi()
    a1, a2, a3, a4 = st.columns(4)
    kod_a = a1.selectbox("Arızalı cihaz", list(L["kod"]), key="ak_kod")
    secenek = ["(parça bilinmiyor: bant seç)"] + [f"{r.kod}: {r.ad} ({r.fiyat_eur:.2f} €)" for r in pl.itertuples()]
    par_a = a2.selectbox("Değişen parça", secenek, key="ak_parca")
    bant_a = a3.selectbox("Bant (parça bilinmiyorsa)", list(range(4)), format_func=lambda b: pm.BANTLAR[b], key="ak_bant")
    kur_t = a4.number_input("Kur (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5, key="ak_kur")
    ak_tar = st.date_input("Arıza tarihi", value=max(veri.referans, tp.durum[kod_a].now), min_value=tp.durum[kod_a].now, key="ak_tar")
    if st.button("Arızayı kaydet", key="ak_kaydet"):
        k = tp.ariza_bildir(kod_a, ak_tar, parca_kod=None if par_a == secenek[0] else par_a.split(":")[0], kur=kur_t, bant=bant_a)
        n1, n2, n3 = st.columns(3)
        n1.metric("Onarım maliyeti (TL)", f"{k['maliyet_tl']:,.0f}".replace(",", "."))
        n2.metric("Adam-saat / duruş (saat)", f"{k['adam_saat']:.1f} / {k['durus_saat']:.0f}".replace(".", ","))
        n3.metric("Sıradaki planlı bakım", f"{k['siradaki_kademe']}, {k['siradaki_kalan_gun']} gün sonra")
        st.info(k["oneri"])
    if tp.arizalar:
        st.dataframe(pd.DataFrame(tp.arizalar).assign(tarih=lambda d: pd.to_datetime(d["tarih"]).dt.strftime("%d.%m.%Y"),
                                                       siradaki_tarih=lambda d: pd.to_datetime(d["siradaki_tarih"]).dt.strftime("%d.%m.%Y")),
                     hide_index=True, use_container_width=True)

    st.subheader("Ziyaret gruplama (aynı merkezdeki bakımları tek ziyarette topla)")
    st.caption("Gelecek 2 yılın plan olayları (S0). Bakımlar yalnızca öne çekilir, hiçbiri geciktirilmez.")
    pen = st.slider("Gruplama penceresi (gün)", 0, 30, 7, key="zy_pencere")
    ol = plan_olaylari("S0")
    zo = tk.ziyaret_ozeti(ol, pen)
    y1, y2, y3, y4 = st.columns(4)
    y1.metric("Bakım olayı", zo["olay"])
    y2.metric("Ziyaret", zo["ziyaret"], f"-{zo['tasarruf']}", delta_color="off")
    y3.metric("Ort. öne çekme (gün)", f"{zo['ort_one_cekme_gun']:.1f}".replace(".", ","))
    y4.metric("En çok öne çekme (gün)", zo["en_cok_one_cekme_gun"])
    zz, _ = tk.ziyaret_grupla(ol, pen)
    st.dataframe(zz.assign(tarih=pd.to_datetime(zz["tarih"]).dt.strftime("%d.%m.%Y")).head(40), hide_index=True, use_container_width=True)

    ti = BytesIO()
    with pd.ExcelWriter(ti, engine="openpyxl") as yaz:
        L.assign(tarih=pd.to_datetime(L["tarih"]).dt.date).to_excel(yaz, sheet_name="Takip_listesi", index=False)
        pd.DataFrame(tp.tamamlanan if tp.tamamlanan else [dict(bilgi="Bu oturumda tamamlanan bakım yok")]).to_excel(yaz, sheet_name="Tamamlanan", index=False)
        pd.DataFrame(tp.arizalar if tp.arizalar else [dict(bilgi="Bu oturumda arıza kaydı yok")]).to_excel(yaz, sheet_name="Arizalar", index=False)
        zz.assign(tarih=pd.to_datetime(zz["tarih"]).dt.date).to_excel(yaz, sheet_name="Ziyaretler", index=False)
    st.download_button("Takip kayıtlarını Excel olarak indir", data=ti.getvalue(), file_name="bakim_takip.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


with sekme_tip:
    st.caption(f"Kayıtlı: {sayac['model']} cihaz tipi, {sayac['varyant']} seri/yazılım/program varyantı. "
               "Veritabanında kaydı olmayan bir cihaz için tipine göre genel bakım takvimini gösterir.")
    adlar = {m["kod"]: m["ad"] for m in bp.modeller(veri)}
    secili = st.selectbox("Cihaz tipi (listeden seçin ya da yazarak arayın)", list(adlar), index=None,
                          placeholder="Tip seçin veya yazmaya başlayın", format_func=lambda k: adlar[k], key="tip_sec")
    sec = bp.kosul_secenekleri(veri, secili) if secili else dict(program=[], yazilim=[], seri=[])

    def ipucu(liste):
        return "Önce cihaz tipini seçin" if not secili else ("Bu tip için gerekmez" if not liste else "Seçin")

    k1, k2, k3 = st.columns(3)
    program = k1.selectbox("Bakım programı", sec["program"], index=None, placeholder=ipucu(sec["program"]),
                           disabled=not sec["program"], key=f"program_{secili}")
    yazilim = k2.selectbox("Yazılım sürümü", sec["yazilim"], index=None, placeholder=ipucu(sec["yazilim"]),
                           disabled=not sec["yazilim"], key=f"yazilim_{secili}")
    seri = k3.selectbox("Seri numarası", sec["seri"], index=None, placeholder=ipucu(sec["seri"]),
                        disabled=not sec["seri"], key=f"seri_{secili}")
    if secili and (sec["program"] or sec["yazilim"] or sec["seri"]):
        st.caption("Bilmiyorsanız cihaz etiketine veya servis ekranına bakın. Emin değilseniz kısa aralıklı "
                   "seçeneği (eski yazılım, eşik öncesi üretim) seçmek temkinli sonuç verir.")
    r_gir = st.number_input("Hasta/cihaz oranı r (saat eşiklerini güne çevirmek için)", min_value=0.5, max_value=10.0,
                            value=4.0, step=0.5)
    if secili:
        try:
            vid = bp.varyant_coz(veri, secili, program, yazilim, seri)
        except ValueError as hata:
            st.info(str(hata))
        else:
            g = bp.genel_takvim(veri, vid, r_gir)
            st.subheader(g["model_adi"])
            if g["kosul"]:
                st.caption(g["kosul"])
            if g["aciklama"]:
                st.caption(g["aciklama"])
            tablo = pd.DataFrame([{
                "Kademe": k["kademe"], "Takvim eşiği (gün)": k["takvim_gun"],
                "Saat eşiği": "yok" if k["saat_esigi"] is None else int(k["saat_esigi"]),
                f"Saat eşiği r={r_gir:g}'de (gün)": "yok" if k["saat_dolma_gunu"] is None else k["saat_dolma_gunu"],
                "Geçerli aralık (gün)": "-" if k["gecerli_gun"] is None else k["gecerli_gun"],
                "Mekanik a-s": k["mek"], "Elektronik a-s": k["elek"], "Süre (saat)": k["sure"],
                "Maliyet (TL, varsayım)": k["maliyet"], "Görevler": k["gorev"]} for k in g["kademeler"]])
            st.dataframe(tablo, hide_index=True, use_container_width=True)
            st.caption(f"Eşik kaynağı: {g['kaynak']}. Hangi eşik önce dolarsa o geçerlidir; üst kademe alt kademeyi kapsar.")

# ---------------------------------------------------------------- Senaryolar
with sekme_senaryo:
    if cikti is None:
        st.info("Önce `python senaryo_calistir.py` çalıştırın.")
    else:
        t = cikti["Tablo8_Senaryo"]
        st.dataframe(t.drop(columns="aciklama"), hide_index=True, use_container_width=True)
        grafik = t.set_index("senaryo")[["takvim_once_dolan", "saat_once_dolan"]]
        grafik.columns = ["Takvim eşiği önce", "Saat eşiği önce"]
        st.bar_chart(grafik)

        if "Verim_Gostergesi" in cikti:
            st.subheader("Verim göstergesi: bakım anına kadar kullanılan saat / saat eşiği")
            st.caption("Yalnızca saat eşiği olan kademeler (Fresenius 2008 ailelerinde A, C, D). 1,00 = eşiğin tamamı kullanıldı; "
                       "1,00 üstü eşiğin aşıldığını, düşük değer ise saat payının kullanılmadan bakım yapıldığını gösterir.")
            v = cikti["Verim_Gostergesi"]
            kademeler = ["Tümü"] + sorted(k for k in v["kademe"].unique() if k != "Tümü")
            sec_kademe = st.radio("Kademe", kademeler, horizontal=True, key="verim_kademe")
            vt = v[v["kademe"] == sec_kademe].drop(columns="kademe")
            st.dataframe(vt, hide_index=True, use_container_width=True)
            st.bar_chart(vt.set_index("senaryo")[["ort_verim"]].rename(columns={"ort_verim": "Ortalama verim"}))

# ---------------------------------------------------------------- Yenileme
with sekme_yenileme:
    if cikti is None:
        st.info("Önce `python senaryo_calistir.py` çalıştırın.")
    else:
        y = cikti["Tablo9_Yenileme"].dropna(subset=["model"])
        sadece = st.checkbox("Yalnızca 'Yenileme önerilir'", value=False)
        st.dataframe(y[y["karar"] == "Yenileme önerilir"] if sadece else y, hide_index=True,
                     use_container_width=True)

# ---------------------------------------------------------------- Kapasite
with sekme_kapasite:
    if cikti is None:
        st.info("Önce `python senaryo_calistir.py` çalıştırın.")
    else:
        k = cikti["Tablo10_Kapasite"]
        sec = st.selectbox("Senaryo", sorted(k["senaryo"].unique()), key="kap")
        g = k[k["senaryo"] == sec].set_index("ay")
        st.line_chart(g[["mek_doluluk", "elek_doluluk"]].rename(
            columns={"mek_doluluk": "Mekanik", "elek_doluluk": "Elektronik"}))
        st.dataframe(g[["zorunlu", "yapilan", "ertelenen", "mek_yuk", "elek_yuk", "kapasite_acigi"]],
                     use_container_width=True)


# ---------------------------------------------------------------- Simülasyon: geçmiş 2 yıl + gelecek 2 yıl
@st.cache_data(show_spinner="Simülasyon hesaplanıyor...")
def simulasyon_hesapla(senaryo_adi):
    v = veri_yukle()
    s = sim.simule_et(v, senaryo_adi)
    m = s["matris"]
    kod_sira = sorted(m.index, key=lambda k: (v.cihaz.loc[k, "merkez"], v.cihaz.loc[k, "model"], k))
    n_gecmis = int(s["aylik"]["donem"].str.startswith("Geç").sum())
    return s, kod_sira, m.loc[kod_sira].to_numpy(), n_gecmis


@st.cache_data(show_spinner="Arıza simülasyonu hesaplanıyor...")
def ariza_hesapla(b, e, sd, t, parca_modu=False, kur=pm.KUR):
    v = veri_yukle()
    par = dict(liste=pm.parca_listesi(), kur=kur) if parca_modu else None
    return ariza.simule(v, b, e, sd, t, parca=par), ariza.monte_carlo(v, b, e, sd, t, n=200, parca=par)


with sekme_sim:
    st.markdown("**Geçmiş 2 yıl (2025-2026, kayıt) ve gelecek 2 yıl (2027-2028, plan).** "
                "Oynat düğmesi zamanı ay ay ilerletir; kaydırıcıyla istediğiniz aya gidebilirsiniz. "
                "Geçmiş dönem örnek vakanın yapay kaydıdır; arızalar simülasyondur.")
    c1, c2 = st.columns([1, 1])
    sim_senaryo = c1.selectbox("Senaryo", list(veri.senaryolar), key="sim_senaryo")
    bekleme = c2.select_slider("Hız (ay başına saniye)", options=[0.2, 0.5, 1.0, 2.0], value=0.5, key="sim_hiz")
    z1, z2, z3, z4 = st.columns(4)
    beta_a = z1.slider("Weibull şekil (β)", 1.0, 4.0, 2.5, 0.1, key="ar_beta",
                       help="1: yaştan bağımsız rastgele arıza. Büyüdükçe aşınma arızası baskın olur.")
    eta_gv = st.checkbox("η'yı Gülhane beyanından türet (yılda yaklaşık 70 arıza, 22 cihaz, yıllık 3.600 saat)", value=False, key="ar_eta_gv",
                         help="Teknisyen beyanı doğrulanmamıştır; işaretlenince η kaydırıcısı yerine ~1.270 saat kullanılır.")
    if eta_gv:
        eta_a = round(ariza.eta_hedef(70 / 22, 3600.0, beta_a))
        z2.markdown(f"**Weibull ölçek (η): {eta_a:,} saat**".replace(",", "."))
    else:
        eta_a = z2.slider("Weibull ölçek (η), saat", 500, 30000, 12000, 500, key="ar_eta",
                          help="Arızalar arası tipik çalışma saati. Küçüldükçe arıza sıklaşır.")
    sid_a = z3.slider("Arıza şiddeti (× ortanca kademe)", 1.0, 5.0, 2.5, 0.5, key="ar_sid",
                      help="Arıza maliyeti ve süresi, cihaz profilinin ortanca kademe maliyeti ve süresi ile çarpılır.")
    toh_a = z4.number_input("Rastgele tohum", min_value=0, value=42, step=1, key="ar_toh")
    p1_, p2_ = st.columns([2, 1])
    parca_modu = p1_.checkbox("Arıza maliyetini parça fiyatına bağla (yedek parça listesi + işçilik; şiddet kaydırıcısı devre dışı kalır)",
                              value=False, key="ar_parca",
                              help="Her arızada fiyat bandına göre bir parça seçilir; maliyet = parça fiyatı × kur + işçilik. Bant ağırlıkları varsayımdır.")
    kur_a = p2_.number_input("Kur (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5, key="ar_kur",
                             help="TCMB gösterge döviz satış kuru, 24.12.2026.") if parca_modu else pm.KUR

    s, kod_sira, z_tam, n_gecmis = simulasyon_hesapla(sim_senaryo)
    ar_df, ar_mc = ariza_hesapla(beta_a, eta_a, sid_a, int(toh_a), bool(parca_modu), float(kur_a))
    ay_liste = list(s["aylik"]["ay"])

    # ---- göstergeler: geçmiş 2 yıl ve gelecek 2 yıl
    gos = sg.gostergeler(veri, s, ar_df).set_index("donem")
    g_, f_ = gos.loc["Geçmiş 2 yıl"], gos.loc["Gelecek 2 yıl"]

    def tr(x):
        return f"{x:,.0f}".replace(",", ".")

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Planlı bakım (gelecek 2 yıl)", tr(f_["planli_bakim"]), f"geçmiş 2 yıl: {tr(g_['planli_bakim'])}", delta_color="off")
    k2.metric("Simüle arıza", tr(f_["ariza"]), f"geçmiş 2 yıl: {tr(g_['ariza'])}", delta_color="off")
    k3.metric("Adam-saat", tr(f_["adam_saat"]), f"geçmiş 2 yıl: {tr(g_['adam_saat'])}", delta_color="off")
    k4.metric("Maliyet (TL)", tr(f_["maliyet_tl"]), f"geçmiş 2 yıl: {tr(g_['maliyet_tl'])}", delta_color="off")
    k5.metric("Kullanılabilirlik", f"%{f_['kullanilabilirlik'] * 100:.2f}".replace(".", ","),
              f"geçmiş 2 yıl: %{g_['kullanilabilirlik'] * 100:.2f}".replace(".", ","), delta_color="off")
    st.caption("Kullanılabilirlik = 1 - (planlı bakım süresi + arıza duruşu) / (cihaz sayısı × gün × 24 saat). "
               f"Rastgele koşular ({ar_mc['n']} deneme, gelecek 2 yıl): ortalama {ar_mc['ort']:.1f} arıza, koşuların "
               f"%90'ı {ar_mc['p5']:.0f} ile {ar_mc['p95']:.0f} arasında, ortalama arıza maliyeti {tr(ar_mc['ort_maliyet_tl'])} TL.")

    if "sim_ay" not in st.session_state:
        st.session_state["sim_ay"] = 0
    oynat = st.button("▶ Oynat (baştan)", key="sim_oynat")
    secili = st.select_slider("Ay", options=list(range(len(ay_liste))), format_func=lambda i: ay_liste[i],
                              key="sim_ay")
    kare_yeri = st.empty()
    ozet_yeri = st.empty()
    st.markdown("**Tek cihaz:** son bakımdan beri çalışma saati")
    cihaz_sec = st.selectbox("Cihaz", kod_sira, key="sim_cihaz",
                             format_func=lambda k: f"{k}: {veri.model_df.loc[veri.cihaz.loc[k, 'model'], 'model_adi']}")
    cihaz_yeri = st.empty()
    tablo_yeri = st.empty()

    def ciz(i):
        kare_yeri.image(simsek._kare(veri, s, n_gecmis, i, kod_sira, z_tam, ariza=ar_df), use_container_width=True)
        ozet_yeri.image(sg.kare_ozet(veri, s, ar_df, n_gecmis, i), use_container_width=True)
        cihaz_yeri.image(sg.kare_cihaz(veri, s, ar_df, cihaz_sec, i, n_gecmis, sim_senaryo), use_container_width=True)
        bu_ay = s["olaylar"][s["olaylar"]["ay"] == ay_liste[i]]
        tablo_yeri.dataframe(
            bu_ay.assign(tarih=bu_ay["tarih"].dt.strftime("%d.%m.%Y"))[
                ["tarih", "kod", "model", "merkez", "kademe", "mek_saat", "elek_saat", "maliyet_tl", "donem"]],
            hide_index=True, use_container_width=True)

    if oynat:
        for i in range(len(ay_liste)):
            ciz(i)
            time.sleep(bekleme)
    else:
        ciz(secili)
    with st.expander("Yıllık özet ve senaryo karşılaştırması"):
        st.dataframe(s["yillik"].round(3), hide_index=True, use_container_width=True)
        st.dataframe(sim.senaryo_karsilastir(veri).drop(columns="aciklama").round(3), hide_index=True,
                     use_container_width=True)
    with st.expander("Arıza olayları (simüle)"):
        st.dataframe(ar_df.assign(tarih=ar_df["tarih"].dt.strftime("%d.%m.%Y"))[
            ["tarih", "kod", "model", "merkez", "maliyet_tl", "adam_saat", "durus_saat", "parca_kod", "parca_ad", "donem"]],
            hide_index=True, use_container_width=True)
    with st.expander("Tüm bakım olayları"):
        st.dataframe(s["olaylar"].assign(tarih=s["olaylar"]["tarih"].dt.strftime("%d.%m.%Y")),
                     hide_index=True, use_container_width=True)

    cikti_s = BytesIO()
    with pd.ExcelWriter(cikti_s, engine="openpyxl") as yaz:
        gos.reset_index().to_excel(yaz, sheet_name="Gostergeler", index=False)
        s["aylik"].to_excel(yaz, sheet_name="Aylik_bakim", index=False)
        s["olaylar"].assign(tarih=s["olaylar"]["tarih"].dt.date).to_excel(yaz, sheet_name="Bakim_olaylari", index=False)
        ar_df.assign(tarih=ar_df["tarih"].dt.date).to_excel(yaz, sheet_name="Ariza_simule", index=False)
    st.download_button("Simülasyon verisini Excel olarak indir", data=cikti_s.getvalue(),
                       file_name="bakim_simulasyonu.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------- Hastane vakası (Gülhane): gerçek cihaz listesi
with sekme_vaka:
    st.markdown("**Gülhane EAH Nefroloji diyaliz ünitesi: gerçek cihaz listesi.** Seri, künye ve model bilgileri liste ve "
                "yıllık formdan alınmıştır. Geliş yılları tahmindir; teknisyen beyanları kayıttan doğrulanmamıştır. "
                "Bu sekme yukarıdaki 70 cihazlık yapay filodan ayrıdır.")
    try:
        gd = gv.yukle()
    except Exception as hata:
        st.info(f"Hastane sayfası okunamadı: {hata}")
        gd = None
    if gd is not None and len(gd):
        oz = gv.ozet(gd)
        v1, v2, v3, v4 = st.columns(4)
        v1.metric("Cihaz", oz["cihaz"])
        v2.metric("Ortalama yaş (2026)", f"{oz['ortalama_yas']:.1f}".replace(".", ","), "geliş yılı tahminine göre", delta_color="off")
        v3.metric("8 yaşından büyük", oz["yas_8_ustu"])
        v4.metric("Yıllık bakım ve kalibrasyon", "Aralık / Şubat", "teknisyen beyanı", delta_color="off")
        gc1, gc2 = st.columns(2)
        gc1.bar_chart(pd.Series(oz["yil_dagilimi"]).rename("Cihaz sayısı (geliş yılı tahmini)"))
        gc2.bar_chart(pd.Series(oz["model_dagilimi"]).rename("Cihaz sayısı"))
        gozter = [c for c in ["sira", "seri_no", "kunye_no", "marka_model", "gelis_yili_tahmin", "tahmin_guveni",
                              "kalibrasyon_etiketi", "elle_bakim_notu", "yillik_form_2026", "saat_sayaci"] if c in gd.columns]
        st.dataframe(gd[gozter], hide_index=True, use_container_width=True)

        st.subheader("Üretici kuralı ile hastane uygulaması")
        st.caption("Üretici tarafı: bakım profilinin en üst kademesi (eşikler belgelerden, adam-saat varsayım). Hastane tarafı: "
                   "teknisyenin anlattığı yılda bir iç bakım. Kalibrasyonu ayrı ekip yapar; buraya dahil değildir.")
        q1, q2 = st.columns(2)
        ic_saat = q1.number_input("İç bakım süresi (saat/cihaz)", min_value=1.0, max_value=16.0, value=4.5, step=0.5,
                                  key="gv_saat", help="Teknisyen: cihaz başına ortalama 4-5 saat; ayrıntılı bakım 2 güne çıkabilir.")
        ic_gun = q2.number_input("İç bakım aralığı (gün)", min_value=90, max_value=1095, value=365, step=30, key="gv_gun")
        kk = gv.kural_karsilastir(veri, gd, ic_saat, int(ic_gun))
        st.dataframe(kk.rename(columns={
            "profil": "Profil", "cihaz": "Cihaz", "uretici_kademe": "Üretici kademesi",
            "uretici_aralik_gun": "Üretici aralığı (gün)", "uretici_bakim_yil": "Üretici bakım/yıl",
            "uretici_adam_saat_yil": "Üretici adam-saat/yıl", "hastane_aralik_gun": "Hastane aralığı (gün)",
            "hastane_bakim_yil": "Hastane bakım/yıl", "hastane_adam_saat_yil": "Hastane adam-saat/yıl"}),
            hide_index=True, use_container_width=True)
        w1, w2 = st.columns(2)
        w1.metric("Üretici kuralı, toplam adam-saat/yıl", f"{kk['uretici_adam_saat_yil'].sum():.0f}".replace(".", ","))
        w2.metric("Hastane uygulaması, toplam adam-saat/yıl", f"{kk['hastane_adam_saat_yil'].sum():.0f}".replace(".", ","))

        st.subheader("Kapasite: yedek cihaz bakım sırasında yeterli mi?")
        p1, p2, p3 = st.columns(3)
        hasta = p1.slider("Günlük hasta sayısı", 15, 50, 32, key="gv_hasta",
                          help="Teknisyen: günlük 23 ile 40 arası.")
        seans = p2.number_input("Cihaz başına günlük hasta", min_value=1, max_value=4, value=2, key="gv_seans")
        yedek = p3.number_input("Yedek cihaz", min_value=0, max_value=5, value=1, key="gv_yedek")
        aktif = len(gd) - int(yedek)
        kap = aktif * int(seans)
        c1_, c2_, c3_ = st.columns(3)
        c1_.metric("Günlük kapasite (hasta)", kap)
        c2_.metric("Doluluk", f"%{hasta / kap * 100:.0f}" if kap else "-")
        bakimda = max(0, aktif - 1) * int(seans) if yedek == 0 else kap
        c3_.metric("Bir cihaz bakımdayken doluluk", f"%{hasta / bakimda * 100:.0f}" if bakimda else "-",
                   "yedek devrede" if yedek else "yedek yok", delta_color="off")

        st.subheader("Yenileme ön sinyali (yaş tetikleyicisi)")
        ys = gv.yenileme_sinyali(veri, gd)
        st.caption("Planlayıcının E ve Y karşılaştırması, yalnızca yaşa göre. Onarım ve duruş maliyetleri varsayımdır; "
                   "sonuç karar değil, ön sinyaldir. Geliş yılı tahmin olduğu için yaş da tahmindir.")
        st.dataframe(ys, hide_index=True, use_container_width=True)

        st.subheader("Hasta yönlendirme: hangi cihaz bakıma girerse hastalar nereye kayar")
        st.caption("Gün düzeyinde yerleşim. 22 cihazın biri yedektir (15). Her hasta bir cihaz ve vardiyaya atanmıştır; bakımdaki cihazın "
                   "hastaları önce yedek cihaza, sonra boş yeri olan cihaza kayar. Vardiya başlangıcı ve seans süreleri teknisyen beyanından alınmış "
                   "varsayımlardır. Hasta kimlikleri yoktur (H01, H02, ...).")
        g1, g2, g3, g4 = st.columns(4)
        gh = g1.slider("Günlük hasta", 23, 40, 36, key="gy_hasta")
        gc = g2.multiselect("Bakıma giren cihazlar", list(range(1, 23)), default=[3, 8], key="gy_cihaz")
        gb = g3.selectbox("Bakım bloğu", ["1. vardiya", "2. vardiya", "Tam gün"], key="gy_blok")
        gs = g4.number_input("Bakım süresi (saat)", min_value=1.0, max_value=12.0, value=4.5, step=0.5, key="gy_sure",
                             help="Teknisyen: cihaz başına 4-5 saat; ayrıntılı bakım iki güne çıkabilir.")
        gy = st.checkbox("Yedek cihaz kullanılabilir", value=True, key="gy_yedek")
        bas = {"1. vardiya": hy.VARDIYA_BAS[0], "2. vardiya": hy.VARDIYA_BAS[1], "Tam gün": hy.VARDIYA_BAS[0]}[gb]
        sure = gs if gb != "Tam gün" else max(gs, 12.0)
        try:
            sy = hy.yerlestir(gh, {int(d): (bas, sure) for d in gc}, yedek_no=hy.YEDEK_NO if gy else None)
            st.image(hy.ciz(sy), use_container_width=True)
            if sy["sorun"]:
                st.error(f"{len(sy['sorun'])} hastaya yer bulunamadı: " + ", ".join(f"H{x['hasta']:02d}" for x in sy["sorun"]))
            gg1, gg2 = st.columns(2)
            gg1.markdown("**Yönlendirilen hastalar**")
            gg1.dataframe(hy.yonlendirme_tablosu(sy), hide_index=True, use_container_width=True)
            gg2.markdown("**Cihaz ne zaman boşa çıkıyor**")
            gg2.dataframe(hy.bos_saat_tablosu(sy), hide_index=True, use_container_width=True)
        except ValueError as hata:
            st.error(str(hata))
        with st.expander("Hasta sayısına göre aynı gün bakıma alınabilecek en çok cihaz"):
            st.dataframe(hy.kapasite_tablosu(), hide_index=True, use_container_width=True)
        with st.expander("Yıllık iç bakımı (Aralık) iş günlerine yay"):
            ay_h = st.slider("O dönemdeki günlük hasta", 23, 40, 32, key="gy_aralik")
            ay_t = hy.aralik_takvimi(ay_h)
            st.write(f"Günde en çok {hy.max_es_zamanli(ay_h)} cihaz (yarım gün) alınabilir; 22 cihaz {ay_t['gun'].max()} iş gününde biter.")
            st.dataframe(ay_t.groupby("gun")["cihaz"].apply(lambda x: ", ".join(map(str, x))).reset_index().rename(
                columns={"gun": "İş günü", "cihaz": "Cihazlar"}), hide_index=True, use_container_width=True)

        st.subheader("Aktif arıza: cihaz çalışırken durursa")
        ac1, ac2, ac3 = st.columns(3)
        a_cihaz = ac1.selectbox("Arızalanan cihaz", list(range(1, 23)), key="ga_cihaz")
        a_saat = ac2.slider("Arıza saati", 7.5, 17.0, 9.0, 0.5, key="ga_saat")
        a_parca = ac3.selectbox("Parça bandı", list(range(4)), format_func=lambda b: pm.BANTLAR[b], key="ga_bant")
        pl_ = pm.parca_listesi()
        eur_ = float(pl_[pl_["bant"] == a_parca]["fiyat_eur"].mean())
        mal_, adam_, dur_ = pm.arizada_maliyet(eur_, a_parca)
        try:
            ay_ = hy.yerlestir(gh, {a_cihaz: (a_saat, max(dur_, 4.0))}, yedek_no=hy.YEDEK_NO if gy else None)
            st.image(hy.ciz(ay_, f"Aktif arıza: cihaz {a_cihaz}, saat {hy._sa(a_saat)}"), use_container_width=True)
            e1, e2, e3 = st.columns(3)
            e1.metric("Yönlendirilen hasta", len(ay_["yonlendirme"]))
            e2.metric("Onarım maliyeti (TL)", f"{mal_:,.0f}".replace(",", "."), "bant ortalaması", delta_color="off")
            e3.metric("Duruş (saat)", f"{dur_:.0f}")
        except ValueError as hata:
            st.error(str(hata))

        st.subheader("Hastane döngüleri (görev olarak)")
        st.caption("Rutin katman, hastanenin kendi döngüleri ve üretici kademeleri aynı çizelgede. Süreler teknisyen beyanıdır, doğrulanmamıştır.")
        st.dataframe(pd.DataFrame(tk.DONGU).rename(columns={"gorev": "Görev", "katman": "Katman", "periyot": "Periyot", "ay": "Ay",
                                                            "sure_saat": "Süre (saat/cihaz)", "yapan": "Yapan", "dayanak": "Dayanak"}),
                     hide_index=True, use_container_width=True)
        sy_ = tk.seans_yuku(len(gd))
        d1, d2, d3 = st.columns(3)
        d1.metric("Cihaz başına aylık seans", f"{sy_['seans_cihaz_ay']:.0f}")
        d2.metric("Dezenfeksiyon (saat/cihaz/ay)", f"{sy_['dez_saat_cihaz_ay']:.0f}")
        d3.metric("Ünite dezenfeksiyon (saat/ay)", f"{sy_['dez_saat_unite_ay']:.0f}")
        st.bar_chart(tk.dongu_takvimi(len(gd)).set_index("ay")["hastane_adam_saat"].rename("Hastane iç bakım yükü (adam-saat)"))


# ---------------------------------------------------------------- Parça ve fiyat
with sekme_parca:
    st.markdown("**Yedek parça fiyatları.** ECE 4008 S (Classic) fiyat listesinin 2. sayfasından 18 kalem (avro, liste fiyatı). "
                "Hastanenin ödediği tutar değildir. Kalemler fiyat bandına göre gruplanır ve simülasyondaki arıza maliyeti bu bantlardan türetilebilir.")
    pl2 = pm.parca_listesi()
    kur_p = st.number_input("Kur (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5, key="pp_kur",
                            help="TCMB gösterge döviz satış kuru, 24.12.2026.")
    isc = st.number_input("İşçilik ücreti (TL/adam-saat)", min_value=0.0, value=float(pm.ISCILIK_UCRET), step=50.0, key="pp_isc")
    q = pl2.assign(fiyat_tl=(pl2["fiyat_eur"] * kur_p).round(0), bant=pl2["bant"].map(lambda b: pm.BANTLAR[b]))
    st.dataframe(q[["kod", "ad", "grup", "fiyat_eur", "fiyat_tl", "bant"]].rename(columns={
        "kod": "Kod", "ad": "Kalem", "grup": "Grup", "fiyat_eur": "Fiyat (€)", "fiyat_tl": "Fiyat (TL)", "bant": "Bant"}),
        hide_index=True, use_container_width=True)
    st.subheader("Bant özeti ve beklenen arıza maliyeti")
    bo = pm.bant_ozeti(pl2, kur_p, ucret=isc)
    st.dataframe(bo, hide_index=True, use_container_width=True)
    st.metric("Arıza başına beklenen maliyet (TL)", f"{pm.beklenen_maliyet(pl2, kur_p, ucret=isc):,.0f}".replace(",", "."),
              "bant ağırlıklarıyla; ağırlıklar varsayımdır", delta_color="off")
    st.bar_chart(pl2.set_index("ad")["fiyat_eur"].sort_values(ascending=False).rename("Fiyat (€)"))

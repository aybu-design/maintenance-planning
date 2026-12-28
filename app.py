# -*- coding: utf-8 -*-
"""Hemodialysis device maintenance planner: Streamlit interface.

Run:
    pip install -r requirements.txt
    streamlit run app.py

All calculations live in bakim_planlayici.py and the modules next to it; this file only builds the screen.
Layout: section selector and inputs in the left sidebar, results (metric cards, charts, tables) on the right.
The Scenarios, Replacement and Capacity sections read bakim_ciktilari.xlsx (created by senaryo_calistir.py).
"""
from datetime import timedelta
from io import BytesIO

import pandas as pd
import streamlit as st

import ariza_sim as ariza
import bakim_planlayici as bp
import gulhane_vaka as gv
import hasta_yonlendirme as hy
import parca_modeli as pm
import sim_grafik as sg
import simulasyon as sim
import takip as tk
import tarih_saat as ts

st.set_page_config(page_title="Hemodialysis Maintenance Planner", page_icon="🛠", layout="wide")

st.markdown("""
<style>
.block-container {padding-top: 2.2rem; padding-bottom: 2rem; max-width: 1500px;}
div[data-testid="stMetric"] {background: #F4F7FB; border: 1px solid #DCE4EF; border-radius: 10px; padding: 14px 18px;}
div[data-testid="stMetricLabel"] p {font-size: 0.82rem; color: #51607A;}
div[data-testid="stMetricValue"] {font-size: 1.75rem; color: #123F78;}
section[data-testid="stSidebar"] {background: #F8FAFC;}
h1 {font-size: 2rem !important; color: #123F78;}
h3 {color: #123F78;}
</style>
""", unsafe_allow_html=True)

# ------------------------------------------------------------------ data and helpers
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TIER_COLORS = ["#A9CDF2", "#6AA7E8", "#257DE0", "#123F78"]


@st.cache_resource
def load_data():
    return bp.Veri()


@st.cache_data
def load_outputs():
    f = bp.KLASOR / "bakim_ciktilari.xlsx"
    return pd.read_excel(f, sheet_name=None) if f.exists() else None


veri = load_data()
outputs = load_outputs()

CENTERS = {"M1": "Gülhane Training Hospital", "M2": "Private dialysis center", "M3": "Rural state hospital"}
STATUS = {"Gecikmiş": "Overdue", "Bu hafta": "This week", "Yaklaşan": "Upcoming", "Planlı": "Planned",
          "Bugün": "Today", "Yaklaşıyor": "Approaching"}
FIRST = {"takvim": "calendar", "saat": "hours"}
TRIGGER = {"D sayacı": "D counter", "yaş": "age", "saat": "hours"}
DECISION = {"Yenileme önerilir": "Replacement recommended", "Bakıma devam": "Keep maintaining",
            "Yaş sınırının altında": "Below age limit"}
CONFIDENCE = {"yüksek": "high", "orta": "medium", "düşük": "low"}
TASKS = {
    "A kademesi işleri": "Tier A tasks", "B kademesi işleri": "Tier B tasks", "C kademesi işleri": "Tier C tasks",
    "Altı aylık önleyici bakım: filtre ve O-ring [mekanik]": "Six-monthly preventive maintenance: filter and O-ring [mechanical]",
    "Filtre ve O-ring değişimi [mekanik]": "Filter and O-ring replacement [mechanical]",
    "Güvenlik kontrolü ve önleyici bakım [elektrik, kalibrasyon, mekanik]":
        "Safety check and preventive maintenance [electrical, calibration, mechanical]",
    "Teknik güvenlik kontrolü (TGK) ve bakım önlemleri (BÖ) [elektrik, kalibrasyon, mekanik]":
        "Technical safety check and maintenance measures [electrical, calibration, mechanical]",
    "Teknik güvenlik kontrolü (TGK) ve önleyici bakım [elektrik, kalibrasyon, mekanik]":
        "Technical safety check and preventive maintenance [electrical, calibration, mechanical]",
    "Teknik güvenlik kontrolü (TGK) ve önleyici bakım, 24 ay aralığı [elektrik, kalibrasyon, mekanik]":
        "Technical safety check and preventive maintenance, 24-month interval [electrical, calibration, mechanical]",
    "elektrik güvenliği [elektrik]": "electrical safety [electrical]",
    "elektrik güvenliği ölçümü [elektrik]": "electrical safety measurement [electrical]",
    "kalibrasyon [kalibrasyon]": "calibration [calibration]",
    "kalibrasyon kontrolü [kalibrasyon]": "calibration check [calibration]",
    "motor fırçalarının değişimi [elektrik/mekanik]": "motor brush replacement [electrical/mechanical]",
    "pompaların yeniden yapımı [mekanik/hidrolik]": "pump rebuild [mechanical/hydraulic]",
    "yıllık bakım [mekanik, kalibrasyon, elektrik]": "annual maintenance [mechanical, calibration, electrical]",
    "yıllık bakım: aşınan parça değişimi [mekanik]": "annual maintenance: worn part replacement [mechanical]",
    "Çeyreklik kontrol: filtre ve O-ring [mekanik]": "Quarterly check: filter and O-ring [mechanical]",
}
CYCLE = {
    "Seans sonrası yüzey silme ve dezenfeksiyon (R1)": "Post-session surface wiping and disinfection (R1)",
    "Aylık periyodik bakım (R2)": "Monthly periodic maintenance (R2)",
    "Kalibrasyon": "Calibration", "Periyodik kontrol formu": "Periodic inspection form",
    "Yıllık iç bakım": "Annual in-house maintenance",
    "Teknik kademe A (varsayım)": "Technical tier A", "Teknik kademe B (varsayım)": "Technical tier B",
    "Teknik kademe C (varsayım)": "Technical tier C", "Teknik kademe D: teknik güvenlik kontrolü": "Technical tier D: safety check",
}
CYCLE_VALUES = {"rutin (operatör)": "routine (operator)", "rutin": "routine", "hastane": "hospital",
                "üretici (varsayım)": "manufacturer", "üretici": "manufacturer", "her seans": "every session",
                "aylık": "monthly", "yıllık": "yearly", "3 ay": "3 months", "6 ay": "6 months", "12 ay": "12 months",
                "24 ay": "24 months", "her ay": "every month", "takvim": "calendar", "operatör": "operator",
                "yüklenici / hastane": "contractor / hospital", "ayrı kalibrasyon ekibi": "calibration team",
                "biyomedikal birimi": "biomedical unit", "hastane teknisyeni": "hospital technician",
                "teknisyen": "technician", "yetkili teknisyen": "authorized technician",
                "Şubat": "February", "Nisan": "April", "Aralık": "December"}
MONTHS = {"Ocak": "Jan", "Şubat": "Feb", "Mart": "Mar", "Nisan": "Apr", "Mayıs": "May", "Haziran": "Jun",
          "Temmuz": "Jul", "Ağustos": "Aug", "Eylül": "Sep", "Ekim": "Oct", "Kasım": "Nov", "Aralık": "Dec"}
PART_GROUP = {"pompa": "pump", "gövde": "housing", "hidrolik": "hydraulic", "elektronik": "electronic",
              "sensör": "sensor", "conta": "seal", "filtre": "filter"}
BANDS = ["< 10 €", "10 - 99.99 €", "100 - 499.99 €", "500 € and above"]
COND_PARTS = [("Yazılım 9.1E ve üzeri", "Software 9.1E or newer"), ("Yazılım 9.1E'den eski", "Software older than 9.1E"),
              ("Eşik seri numarasından sonra üretilmiş", "built after the threshold serial number"),
              ("Eşik seri numarasından önce üretilmiş", "built before the threshold serial number"),
              ("alt modele göre", "by sub-model")]


def en_cond(text):
    text = str(text or "")
    for a, b in COND_PARTS:
        text = text.replace(a, b)
    return text


def en_task(text):
    return "; ".join(TASKS.get(p.strip(), p.strip()) for p in str(text).split("; "))


def n0(x):
    return f"{x:,.0f}"


def dstr(d):
    return d.strftime("%d %b %Y") if d is not None and not pd.isna(d) else "-"


def center_label(code):
    return f"{code}: {CENTERS.get(code, code)}"


def excel_bytes(sheets):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name, index=False)
    return buf.getvalue()


def style_status(df, col):
    colors = {"Overdue": "background-color:#FEE2E2;color:#B91C1C", "Today": "background-color:#FED7AA;color:#C2410C",
              "This week": "background-color:#FED7AA;color:#C2410C", "Approaching": "background-color:#FEF3C7;color:#92400E",
              "Upcoming": "background-color:#FEF3C7;color:#92400E", "Planned": "background-color:#DCFCE7;color:#166534"}
    stl = df.style
    return (stl.map if hasattr(stl, "map") else stl.applymap)(lambda v: colors.get(v, ""), subset=[col])


def show(df, **kw):
    st.dataframe(df, hide_index=True, use_container_width=True, **kw)


def page_header(title, subtitle):
    st.title(title)
    st.caption(subtitle)


# ------------------------------------------------------------------ sidebar: section selector
SECTIONS = ["Device lookup", "Date and hours check", "Maintenance tracking", "Schedule by device type",
            "Scenarios", "Replacement analysis", "Capacity", "Simulation 2025-2028", "Hospital case", "Parts and prices"]
st.sidebar.markdown("### Maintenance Planner")
st.sidebar.caption("Hemodialysis devices · tiered maintenance")
section = st.sidebar.radio("Section", SECTIONS, key="section")
st.sidebar.markdown("---")


# ------------------------------------------------------------------ 1. Device lookup
def page_lookup():
    page_header("Device Lookup", "Next maintenance tier, due date and history for one device")
    with st.sidebar:
        st.markdown("**Inputs**")
        center = st.selectbox("Center", list(veri.merkez.index), format_func=center_label)
        devices = bp.merkez_cihazlari(veri, center)
        labels = {c["kod"]: f'{c["kod"]}: {c["model_adi"]}' for c in devices}
        code = st.selectbox("Device", list(labels), format_func=lambda k: labels[k])
        typed = st.text_input("Or type a device code")
        qdate = st.date_input("Query date", value=veri.referans, min_value=veri.referans)
        scenario = st.selectbox("Scenario", list(veri.senaryolar))
    if typed.strip():
        code = typed.strip().upper()
    try:
        s = bp.sorgula(veri, code, qdate, scenario)
    except (KeyError, ValueError) as err:
        st.error(f"Device not found: {err}")
        return
    nxt = s["siradaki"]
    st.subheader(f'{s["model_adi"]}  ·  {code}')
    st.caption(f'{center_label(s["merkez"])}  ·  patients per device r = {s["r"]:g}')
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Next tier", nxt["kademe"])
    c2.metric("Due date", dstr(nxt["tarih"]), f'{(nxt["tarih"] - qdate).days} days')
    c3.metric("Limit reached first", FIRST.get(nxt["ilk"], nxt["ilk"]).capitalize())
    c4.metric("Hour counter", n0(s["saat"]), f'age {s["yas"]:.1f} years', delta_color="off")

    left, right = st.columns([1, 1])
    with left:
        st.markdown("##### Maintenance history (last 5)")
        hist = pd.DataFrame(s["gecmis"], columns=["Date", "Tier", "Hour counter", "Mechanical man-hours",
                                                  "Electronic man-hours", "Cost (TL)"])
        hist["Date"] = hist["Date"].apply(dstr)
        show(hist)
    with right:
        st.markdown("##### Due date by tier")
        rows = [{"Tier": a["kademe"], "Calendar limit": dstr(a["takvim"]),
                 "Hour limit": dstr(a["saat"]) if a["saat"] else "none", "Due date": dstr(a["tarih"]),
                 "First reached": FIRST.get(a["ilk"], a["ilk"])} for a in s["tum"]]
        show(pd.DataFrame(rows))
    yen = s["yenileme"]
    if yen:
        trig = ", ".join(TRIGGER.get(t.strip(), t.strip()) for t in str(yen["tetik"]).split(","))
        decision = DECISION.get(yen["karar"], yen["karar"])
        st.markdown("##### Replacement check")
        r1, r2, r3, r4 = st.columns(4)
        r1.metric("Triggered by", trig)
        r2.metric("Keep maintaining, TL/year (E)", n0(yen["E"]))
        r3.metric("Replace, TL/year (Y)", n0(yen["Y"]))
        r4.metric("Decision", decision)


# ------------------------------------------------------------------ 2. Date and hours check
def page_dates():
    page_header("Date and Hours Check", "Enter a date and the hour counter to see which maintenance tier is due")
    names = {m["kod"]: m["ad"] for m in bp.modeller(veri)}
    with st.sidebar:
        st.markdown("**Device**")
        model = st.selectbox("Device type", list(names), index=None, placeholder="Select a type",
                             format_func=lambda k: names[k])
        opt = bp.kosul_secenekleri(veri, model) if model else dict(program=[], yazilim=[], seri=[])
        program = st.selectbox("Maintenance program", opt["program"], index=None, disabled=not opt["program"],
                               key=f"p_{model}")
        software = st.selectbox("Software version", opt["yazilim"], index=None, disabled=not opt["yazilim"],
                                key=f"y_{model}")
        serial = st.selectbox("Serial number range", opt["seri"], index=None, disabled=not opt["seri"], key=f"s_{model}")
    if not model:
        st.info("Select a device type in the sidebar.")
        return
    try:
        vid = bp.varyant_coz(veri, model, program, software, serial)
    except ValueError as err:
        st.warning(en_cond(err))
        return
    profile = veri.varyant_df.loc[vid, "profil"]
    tiers = veri.kad[profile]
    with st.sidebar:
        st.markdown("**Usage**")
        ev = st.date_input("Evaluation date", value=veri.referans, min_value=bp.KUM_BAS, max_value=bp.KUM_SON)
        counter = st.number_input("Current hour counter", min_value=0.0, value=20000.0, step=100.0)
        daily = st.number_input("Daily use (hours/day)", min_value=0.5, max_value=24.0, value=8.5, step=0.5)
        last = st.date_input("Last maintenance date", value=ev - timedelta(days=120), min_value=bp.KUM_BAS, max_value=ev)
        last_h = st.number_input("Hour counter at last maintenance", min_value=0.0,
                                 value=max(0.0, counter - 120 * daily), step=100.0)
        per_tier = {}
        with st.expander("Per-tier records (optional)"):
            for k in tiers:
                tk_ = st.date_input(f"Tier {k}: last done", value=None, min_value=bp.KUM_BAS, max_value=ev,
                                    key=f"d_{profile}_{k}")
                hk_ = st.number_input(f"Tier {k}: hour counter", min_value=0.0, value=float(last_h), step=100.0,
                                      key=f"h_{profile}_{k}")
                if tk_ is not None:
                    per_tier[k] = (tk_, hk_)
    try:
        records = ts.gecerli_kayitlar(veri, profile, last, last_h, per_tier)
        res = ts.hesapla(veri, profile, ev, records, counter, daily)
    except ValueError as err:
        st.error(str(err))
        return
    cur, nxt = res["gecerli"], res["siradaki"]
    st.subheader(names[model])
    cond = en_cond(bp.kosul_metni(veri, vid))
    if cond:
        st.caption(cond)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Tier due on this date", cur["kademe"] if cur else "None")
    c2.metric("Next tier", nxt["kademe"], f'{(nxt["tarih"] - ev).days} days', delta_color="off")
    c3.metric("Next maintenance date", dstr(nxt["tarih"]))
    c4.metric("Limit reached first", FIRST.get(nxt["ilk"], nxt["ilk"]).capitalize())

    table = pd.DataFrame([{
        "Tier": r["kademe"], "Calendar limit (days)": r["takvim_esigi_gun"], "Days elapsed": r["gecen_gun"],
        "Hour limit": "none" if r["saat_esigi"] is None else int(r["saat_esigi"]), "Hours elapsed": r["gecen_saat"],
        "Hours left": "-" if r["kalan_saat"] is None else r["kalan_saat"], "Calendar date": dstr(r["takvim_tarihi"]),
        "Hour date": "-" if r["saat_tarihi"] is None else dstr(r["saat_tarihi"]), "Due date": dstr(r["gecerli_tarih"]),
        "First reached": FIRST.get(r["ilk"], r["ilk"]), "Days left": r["kalan_gun"],
        "Status": STATUS.get(r["durum"], r["durum"]), "Mech. man-hours": r["mek"], "Elec. man-hours": r["elek"],
        "Duration (h)": r["sure"], "Cost (TL)": r["maliyet"]} for r in res["satirlar"]])
    st.markdown("##### Tier status")
    st.dataframe(style_status(table, "Status"), hide_index=True, use_container_width=True)

    events = ts.ileri_sar(veri, res, 24)
    days, series = ts.doluluk_serisi(res, events)
    chart = pd.DataFrame({f"Tier {k}": [None if pd.isna(x) else float(x) * 100 for x in y] for k, y in series.items()},
                         index=pd.to_datetime(list(days)))
    st.markdown("##### Threshold fill over time (100 % = maintenance due)")
    st.line_chart(chart, height=320)

    st.markdown("##### Maintenance schedule for the next 24 months")
    if events:
        ot = pd.DataFrame(events)
        out = pd.DataFrame({"Date": ot["tarih"].apply(dstr), "Tier": ot["kademe"], "Hour counter": ot["saat_sayaci"],
                            "First reached": ot["ilk"].map(lambda x: FIRST.get(x, x)), "Mech. man-hours": ot["mek"],
                            "Elec. man-hours": ot["elek"], "Duration (h)": ot["sure"], "Cost (TL)": ot["maliyet"]})
        m1, m2, m3 = st.columns(3)
        m1.metric("Maintenance events", len(ot))
        m2.metric("Total man-hours", n0((ot["mek"] + ot["elek"]).sum()))
        m3.metric("Total cost (TL)", n0(ot["maliyet"].sum()))
        show(out)
        st.download_button("Download as Excel", excel_bytes({"Tier status": table, "24-month schedule": out}),
                           "maintenance_result.xlsx", EXCEL_MIME)
    else:
        st.info("No maintenance falls within the next 24 months.")


# ------------------------------------------------------------------ 3. Maintenance tracking
@st.cache_data(show_spinner="Calculating plan events...")
def plan_events(scenario_name):
    v = load_data()
    o = sim.simule_et(v, scenario_name)["olaylar"]
    return o[o["donem"].str.startswith("Gel")].reset_index(drop=True)


def page_tracking():
    page_header("Maintenance Tracking", "Overdue and upcoming maintenance, completion entries, failures and visit grouping")
    if "tracker" not in st.session_state:
        st.session_state["tracker"] = tk.Takip(veri)
    tp = st.session_state["tracker"]
    with st.sidebar:
        st.markdown("**View**")
        view = st.radio("Action", ["Follow-up list", "Mark maintenance completed", "Report a failure", "Visit grouping"],
                        label_visibility="collapsed")
    L = tp.liste(pencere=30)

    if view == "Follow-up list":
        with st.sidebar:
            window = st.slider("Upcoming window (days)", 7, 90, 30)
            wanted = st.multiselect("Status", ["Overdue", "This week", "Upcoming", "Planned"],
                                    default=["Overdue", "This week", "Upcoming"])
        L = tp.liste(pencere=window)
        L["durum"] = L["durum"].map(lambda x: STATUS.get(x, x))
        cols = st.columns(4)
        for col, name in zip(cols, ["Overdue", "This week", "Upcoming", "Planned"]):
            col.metric(name, int((L["durum"] == name).sum()))
        G = L[L["durum"].isin(wanted)].copy()
        G["tarih"] = pd.to_datetime(G["tarih"]).apply(dstr)
        G["ilk"] = G["ilk"].map(lambda x: FIRST.get(x, x))
        G = G.rename(columns={"kod": "Device", "model": "Model", "merkez": "Center", "kademe": "Next tier", "tarih": "Due date",
                              "kalan_gun": "Days left", "durum": "Status", "ilk": "Limit reached first",
                              "saat_sayaci": "Hour counter"})
        st.dataframe(style_status(G, "Status"), hide_index=True, use_container_width=True)
        st.download_button("Download list as Excel", excel_bytes({"Follow-up": G}), "maintenance_follow_up.xlsx", EXCEL_MIME)

    elif view == "Mark maintenance completed":
        with st.sidebar:
            code = st.selectbox("Device", list(L["kod"]))
            row = L[L["kod"] == code].iloc[0]
            tiers = list(veri.kad[tp.durum[code].tip])
            tier = st.selectbox("Tier performed", tiers, index=tiers.index(row["kademe"]))
            when = st.date_input("Date performed", value=max(veri.referans, tp.durum[code].now), min_value=tp.durum[code].now)
            counter = st.number_input("Hour counter (0 = calculated)", min_value=0.0, value=0.0, step=100.0)
            go = st.button("Mark as completed", type="primary")
        c1, c2, c3 = st.columns(3)
        c1.metric("Planned tier", row["kademe"])
        c2.metric("Planned date", dstr(pd.to_datetime(row["tarih"])))
        c3.metric("Days left", int(row["kalan_gun"]))
        if go:
            try:
                r = tp.tamamla(code, tier, when, saat_sayaci=(counter or None))
                st.success(f'{code}: tier {r["kademe"]} recorded on {dstr(r["tarih"])} '
                           f'(planned {dstr(r["planli_tarih"])}, difference {r["gecikme_gun"]:+d} days). '
                           f'Next: tier {r["yeni_kademe"]} on {dstr(r["yeni_tarih"])}.')
            except Exception as err:
                st.error(str(err))
        if tp.tamamlanan:
            st.markdown("##### Completed in this session")
            show(pd.DataFrame(tp.tamamlanan))

    elif view == "Report a failure":
        plist = pm.parca_listesi()
        with st.sidebar:
            code = st.selectbox("Failed device", list(L["kod"]))
            options = ["Part unknown (use price band)"] + [f"{r.kod}: {r.ad} ({r.fiyat_eur:.2f} €)" for r in plist.itertuples()]
            part = st.selectbox("Replaced part", options)
            band = st.selectbox("Price band (if part unknown)", list(range(4)), format_func=lambda b: BANDS[b])
            fx = st.number_input("Exchange rate (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5)
            when = st.date_input("Failure date", value=max(veri.referans, tp.durum[code].now), min_value=tp.durum[code].now)
            go = st.button("Record failure", type="primary")
        if go:
            k = tp.ariza_bildir(code, when, parca_kod=None if part == options[0] else part.split(":")[0], kur=fx, bant=band)
            c1, c2, c3 = st.columns(3)
            c1.metric("Repair cost (TL)", n0(k["maliyet_tl"]))
            c2.metric("Man-hours / downtime (h)", f'{k["adam_saat"]:.1f} / {k["durus_saat"]:.0f}')
            c3.metric("Next planned tier", f'{k["siradaki_kademe"]} in {k["siradaki_kalan_gun"]} days')
        if tp.arizalar:
            st.markdown("##### Failures recorded in this session")
            F = pd.DataFrame(tp.arizalar)
            keep = [c for c in ["tarih", "kod", "maliyet_tl", "adam_saat", "durus_saat", "siradaki_kademe", "siradaki_tarih"] if c in F]
            F = F[keep].copy()
            for c in ("tarih", "siradaki_tarih"):
                if c in F:
                    F[c] = pd.to_datetime(F[c]).apply(dstr)
            F = F.rename(columns={"tarih": "Date", "kod": "Device", "maliyet_tl": "Cost (TL)", "adam_saat": "Man-hours",
                                  "durus_saat": "Downtime (h)", "siradaki_kademe": "Next tier", "siradaki_tarih": "Next date"})
            show(F)
        elif not go:
            st.info("Choose the failed device and part in the sidebar, then press Record failure.")

    else:
        with st.sidebar:
            window = st.slider("Grouping window (days)", 0, 30, 7)
        ev = plan_events("S0")
        zo = tk.ziyaret_ozeti(ev, window)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Maintenance events", zo["olay"])
        c2.metric("Visits", zo["ziyaret"], f'-{zo["tasarruf"]}', delta_color="off")
        c3.metric("Average advance (days)", f'{zo["ort_one_cekme_gun"]:.1f}')
        c4.metric("Largest advance (days)", zo["en_cok_one_cekme_gun"])
        zz, _ = tk.ziyaret_grupla(ev, window)
        out = zz.copy()
        out["tarih"] = pd.to_datetime(out["tarih"]).apply(dstr)
        out = out.drop(columns=[c for c in ["kademeler"] if c in out]).rename(columns={
            "merkez": "Center", "tarih": "Visit date", "cihaz": "Devices", "adam_saat": "Man-hours"})
        st.markdown("##### Planned visits (first 40)")
        show(out.head(40))


# ------------------------------------------------------------------ 4. Schedule by device type
def page_type():
    page_header("Schedule by Device Type", "Generic maintenance schedule for a device type, with calendar and hour limits")
    names = {m["kod"]: m["ad"] for m in bp.modeller(veri)}
    with st.sidebar:
        st.markdown("**Inputs**")
        model = st.selectbox("Device type", list(names), index=None, placeholder="Select a type", format_func=lambda k: names[k])
        opt = bp.kosul_secenekleri(veri, model) if model else dict(program=[], yazilim=[], seri=[])
        program = st.selectbox("Maintenance program", opt["program"], index=None, disabled=not opt["program"], key=f"tp_{model}")
        software = st.selectbox("Software version", opt["yazilim"], index=None, disabled=not opt["yazilim"], key=f"ty_{model}")
        serial = st.selectbox("Serial number range", opt["seri"], index=None, disabled=not opt["seri"], key=f"ts_{model}")
        r = st.number_input("Patients per device (r)", min_value=0.5, max_value=10.0, value=4.0, step=0.5)
    if not model:
        st.info("Select a device type in the sidebar.")
        return
    try:
        vid = bp.varyant_coz(veri, model, program, software, serial)
    except ValueError as err:
        st.warning(en_cond(err))
        return
    g = bp.genel_takvim(veri, vid, r)
    st.subheader(g["model_adi"])
    cond = en_cond(g["kosul"])
    if cond:
        st.caption(cond)
    tbl = pd.DataFrame([{
        "Tier": k["kademe"], "Calendar limit (days)": k["takvim_gun"],
        "Hour limit": "none" if k["saat_esigi"] is None else int(k["saat_esigi"]),
        f"Hour limit at r = {r:g} (days)": "none" if k["saat_dolma_gunu"] is None else k["saat_dolma_gunu"],
        "Effective interval (days)": "-" if k["gecerli_gun"] is None else k["gecerli_gun"],
        "Mech. man-hours": k["mek"], "Elec. man-hours": k["elek"], "Duration (h)": k["sure"], "Cost (TL)": k["maliyet"],
        "Tasks": en_task(k["gorev"])} for k in g["kademeler"]])
    c1, c2, c3 = st.columns(3)
    c1.metric("Tiers in program", len(tbl))
    c2.metric("Shortest interval (days)", int(pd.to_numeric(tbl["Effective interval (days)"], errors="coerce").min()))
    c3.metric("Hour limit on tier A", tbl["Hour limit"].iloc[0] if len(tbl) else "-")
    show(tbl)


# ------------------------------------------------------------------ 5. Scenarios
def need_outputs():
    if outputs is None:
        st.error("bakim_ciktilari.xlsx was not found. Run senaryo_calistir.py first.")
        return False
    return True


def page_scenarios():
    page_header("Scenarios", "Twelve-month plan for the 2027 fleet under five usage scenarios")
    if not need_outputs():
        return
    t = outputs["Tablo8_Senaryo"]
    tiers = sorted(k for k in outputs["Verim_Gostergesi"]["kademe"].unique() if k != "Tümü") if "Verim_Gostergesi" in outputs else []
    with st.sidebar:
        st.markdown("**Inputs**")
        show_scn = st.multiselect("Scenarios", list(t["senaryo"]), default=list(t["senaryo"]))
        tier_filter = st.radio("Efficiency by tier", ["All"] + tiers, horizontal=True)
    t = t[t["senaryo"].isin(show_scn)]
    if t.empty:
        st.info("Select at least one scenario.")
        return
    best = t.set_index("senaryo")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Scenarios shown", len(t))
    c2.metric("Maintenance events (max)", int(best["bakim_sayisi"].max()))
    c3.metric("Cost, TL (max)", n0(best["maliyet_tl"].max()))
    c4.metric("Peak mechanical load (max)", f'{best["maks_doluluk_mek"].max() * 100:.0f} %')
    out = t.drop(columns=["aciklama"]).rename(columns={
        "senaryo": "Scenario", "bakim_sayisi": "Events", "kapasitesiz_bakim": "Events without capacity limit",
        "saat_once_dolan": "Hours limit first", "takvim_once_dolan": "Calendar limit first", "esit": "Equal",
        "saat_esikli_bakimlarda_saat_payi": "Hour share (hour-limit tiers)", "one_cekilen": "Advanced events",
        "mek_saat": "Mechanical man-hours", "elek_saat": "Electronic man-hours", "maliyet_tl": "Cost (TL)",
        "ort_doluluk_mek": "Avg. mechanical load", "ort_doluluk_elek": "Avg. electronic load",
        "maks_doluluk_mek": "Peak mechanical load", "kapasite_acigi_ay": "Months with capacity gap",
        "ay_sonu_bekleyen_toplam": "Backlog at year end"})
    show(out)
    left, right = st.columns(2)
    with left:
        st.markdown("##### Which limit is reached first")
        ch = t.set_index("senaryo")[["takvim_once_dolan", "saat_once_dolan"]]
        ch.columns = ["Calendar limit first", "Hours limit first"]
        st.bar_chart(ch, height=300)
    with right:
        st.markdown("##### Efficiency: hours used / hour limit")
        if "Verim_Gostergesi" in outputs:
            v = outputs["Verim_Gostergesi"]
            key = "Tümü" if tier_filter == "All" else tier_filter
            vt = v[(v["kademe"] == key) & v["senaryo"].isin(show_scn)]
            st.bar_chart(vt.set_index("senaryo")[["ort_verim"]].rename(columns={"ort_verim": "Average efficiency"}), height=300)


# ------------------------------------------------------------------ 6. Replacement
def page_replacement():
    page_header("Replacement Analysis", "Keep maintaining (E) compared with replacing (Y), per device and year")
    if not need_outputs():
        return
    y = outputs["Tablo9_Yenileme"].copy()
    y = y[y["model"].notna() & y["kod"].notna()].copy()
    with st.sidebar:
        st.markdown("**Inputs**")
        only = st.checkbox("Only devices where replacement is recommended", value=False)
        models = st.multiselect("Model", sorted(y["model"].astype(str).unique()))
    y["karar"] = y["karar"].map(lambda x: DECISION.get(x, x))
    if only:
        y = y[y["karar"] == "Replacement recommended"]
    if models:
        y = y[y["model"].isin(models)]
    c1, c2, c3 = st.columns(3)
    c1.metric("Devices evaluated", len(y))
    c2.metric("Replacement recommended", int((y["karar"] == "Replacement recommended").sum()))
    c3.metric("Average age (years)", f'{y["yas"].mean():.1f}' if len(y) else "-")
    y["tetik"] = y["tetik"].map(lambda s: ", ".join(TRIGGER.get(p.strip(), p.strip()) for p in str(s).split(",")) if isinstance(s, str) else "-")
    out = y.rename(columns={"kod": "Device", "model": "Model", "profil": "Profile", "yas": "Age (years)", "saat": "Hours",
                            "d_sayac": "D counter", "tetik": "Triggered by", "m": "Parts (TL)", "o": "Labor (TL)",
                            "z": "Downtime (TL)", "E": "Keep, TL/year (E)", "Y": "Replace, TL/year (Y)", "karar": "Decision"})
    show(out)


# ------------------------------------------------------------------ 7. Capacity
def page_capacity():
    page_header("Technician Capacity", "Monthly maintenance workload against technician hours")
    if not need_outputs():
        return
    k = outputs["Tablo10_Kapasite"]
    with st.sidebar:
        st.markdown("**Inputs**")
        scn = st.selectbox("Scenario", sorted(k["senaryo"].unique()))
    g = k[k["senaryo"] == scn].set_index("ay")
    gap = g["kapasite_acigi"].astype(str).str.upper().eq("EVET")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Mandatory maintenance", int(g["zorunlu"].sum()))
    c2.metric("Performed", int(g["yapilan"].sum()))
    c3.metric("Deferred", int(g["ertelenen"].sum()))
    c4.metric("Months with a capacity gap", int(gap.sum()))
    st.markdown("##### Monthly technician load (1.0 = full capacity)")
    st.line_chart(g[["mek_doluluk", "elek_doluluk"]].rename(columns={"mek_doluluk": "Mechanical", "elek_doluluk": "Electronic"}),
                  height=320)
    tbl = g[["zorunlu", "yapilan", "ertelenen", "mek_yuk", "elek_yuk", "mek_doluluk", "elek_doluluk"]].copy()
    tbl["Capacity gap"] = gap.map({True: "yes", False: ""})
    tbl = tbl.rename(columns={"zorunlu": "Mandatory", "yapilan": "Performed", "ertelenen": "Deferred",
                              "mek_yuk": "Mechanical load (h)", "elek_yuk": "Electronic load (h)",
                              "mek_doluluk": "Mechanical load ratio", "elek_doluluk": "Electronic load ratio"})
    tbl.index.name = "Month"
    st.dataframe(tbl.reset_index().round(2), hide_index=True, use_container_width=True)


# ------------------------------------------------------------------ 8. Simulation
@st.cache_data(show_spinner="Running the simulation...")
def run_sim(name):
    v = load_data()
    return sim.simule_et(v, name)


@st.cache_data(show_spinner="Running the failure simulation...")
def run_failures(b, e, sd, t, parts, fx):
    v = load_data()
    par = dict(liste=pm.parca_listesi(), kur=fx) if parts else None
    return ariza.simule(v, b, e, sd, t, parca=par), ariza.monte_carlo(v, b, e, sd, t, n=200, parca=par)


def page_simulation():
    page_header("Simulation 2025-2028", "Two years of records and two years of plan for the 70-device fleet, with simulated failures")
    with st.sidebar:
        st.markdown("**Maintenance plan**")
        scn = st.selectbox("Scenario", list(veri.senaryolar))
        st.markdown("**Failure model (Weibull)**")
        beta = st.slider("Shape (β)", 1.0, 4.0, 2.5, 0.1)
        eta = st.slider("Scale (η), hours", 500, 30000, 12000, 500)
        sev = st.slider("Failure severity (× median tier)", 1.0, 5.0, 2.5, 0.5)
        seed = st.number_input("Random seed", min_value=0, value=42, step=1)
        parts = st.checkbox("Link failure cost to part prices", value=False)
        fx = st.number_input("Exchange rate (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5) if parts else pm.KUR
    s = run_sim(scn)
    ar_df, ar_mc = run_failures(beta, eta, sev, int(seed), bool(parts), float(fx))
    months = list(s["aylik"]["ay"])
    with st.sidebar:
        st.markdown("**Month**")
        mi = st.select_slider("Month", options=list(range(len(months))), value=len(months) // 2,
                              format_func=lambda i: months[i], label_visibility="collapsed")
    gos = sg.gostergeler(veri, s, ar_df).set_index("donem")
    past, fut = gos.loc["Geçmiş 2 yıl"], gos.loc["Gelecek 2 yıl"]
    c = st.columns(5)
    c[0].metric("Planned maintenance, next 2 years", n0(fut["planli_bakim"]), f'past 2 years: {n0(past["planli_bakim"])}', delta_color="off")
    c[1].metric("Simulated failures", n0(fut["ariza"]), f'past 2 years: {n0(past["ariza"])}', delta_color="off")
    c[2].metric("Man-hours", n0(fut["adam_saat"]), f'past 2 years: {n0(past["adam_saat"])}', delta_color="off")
    c[3].metric("Cost (TL)", n0(fut["maliyet_tl"]), f'past 2 years: {n0(past["maliyet_tl"])}', delta_color="off")
    c[4].metric("Availability", f'{fut["kullanilabilirlik"] * 100:.2f} %', f'past 2 years: {past["kullanilabilirlik"] * 100:.2f} %',
                delta_color="off")
    st.caption(f'Monte Carlo ({ar_mc["n"]} runs, next 2 years): mean {ar_mc["ort"]:.1f} failures, 90 % of runs between '
               f'{ar_mc["p5"]:.0f} and {ar_mc["p95"]:.0f}, mean failure cost {n0(ar_mc["ort_maliyet_tl"])} TL.')

    a = s["aylik"].set_index("ay")
    left, right = st.columns(2)
    with left:
        st.markdown("##### Maintenance events per month, by tier")
        st.bar_chart(a[["A", "B", "C", "D"]].rename(columns=lambda x: f"Tier {x}"), color=TIER_COLORS, height=300)
    with right:
        st.markdown("##### Technician load (1.0 = full capacity)")
        st.line_chart(a[["mek_doluluk", "elek_doluluk"]].rename(columns={"mek_doluluk": "Mechanical", "elek_doluluk": "Electronic"}),
                      height=300)
    left, right = st.columns(2)
    with left:
        st.markdown("##### Cumulative planned maintenance cost (TL)")
        st.line_chart(a[["kumulatif_maliyet_tl"]].rename(columns={"kumulatif_maliyet_tl": "Cumulative cost"}), height=260)
    with right:
        st.markdown("##### Simulated failures per month")
        fm = ar_df.groupby("ay").size().reindex(months, fill_value=0)
        st.bar_chart(fm.rename("Failures"), color="#222222", height=260)

    m = months[mi]
    row = a.loc[m]
    st.markdown(f"##### {m}: maintenance events")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Events this month", int(row["toplam"]))
    k2.metric("Mechanical load", f'{row["mek_doluluk"] * 100:.0f} %')
    k3.metric("Electronic load", f'{row["elek_doluluk"] * 100:.0f} %')
    k4.metric("Cost this month (TL)", n0(row["maliyet_tl"]))
    ev = s["olaylar"][s["olaylar"]["ay"] == m]
    ev_out = ev.assign(tarih=ev["tarih"].apply(dstr))[["tarih", "kod", "model", "merkez", "kademe", "mek_saat", "elek_saat", "maliyet_tl"]]
    ev_out["donem"] = ev["donem"].map(lambda x: "Record" if str(x).startswith("Geç") else "Plan")
    ev_out.columns = ["Date", "Device", "Model", "Center", "Tier", "Mech. man-hours", "Elec. man-hours", "Cost (TL)", "Period"]
    show(ev_out)

    with st.expander("Yearly summary"):
        yy = s["yillik"].round(3).copy()
        yy["donem"] = yy["donem"].map(lambda x: "Record" if str(x).startswith("Geç") else "Plan")
        yy = yy.rename(columns={"yil": "Year", "donem": "Period", "toplam": "Total", "mek_yuk": "Mechanical load (h)",
                                "elek_yuk": "Electronic load (h)", "maliyet_tl": "Cost (TL)",
                                "tepe_mek_doluluk": "Peak mechanical load", "tepe_elek_doluluk": "Peak electronic load"})
        show(yy)
    with st.expander("Simulated failure events"):
        fe = ar_df.assign(tarih=ar_df["tarih"].apply(dstr))[["tarih", "kod", "model", "merkez", "maliyet_tl", "adam_saat", "durus_saat"]]
        fe.columns = ["Date", "Device", "Model", "Center", "Cost (TL)", "Man-hours", "Downtime (h)"]
        show(fe)
    out = {"Indicators": gos.reset_index(), "Monthly": s["aylik"],
           "Maintenance events": s["olaylar"].assign(tarih=s["olaylar"]["tarih"].dt.date),
           "Failures": ar_df.assign(tarih=ar_df["tarih"].dt.date)}
    st.download_button("Download simulation as Excel", excel_bytes(out), "maintenance_simulation.xlsx", EXCEL_MIME)


# ------------------------------------------------------------------ 9. Hospital case
def page_case():
    page_header("Hospital Case: Gülhane Training Hospital", "Real device list of the dialysis unit, compared with the manufacturer rule")
    try:
        gd = gv.yukle()
    except Exception as err:
        st.error(f"Hospital sheet could not be read: {err}")
        return
    with st.sidebar:
        st.markdown("**View**")
        view = st.radio("View", ["Device list", "Manufacturer rule vs hospital practice", "Capacity with a standby device",
                                 "Replacement signal", "Patient routing", "Active failure", "Hospital cycles"],
                        label_visibility="collapsed")
    oz = gv.ozet(gd)
    if view == "Device list":
        c = st.columns(4)
        c[0].metric("Devices", oz["cihaz"])
        c[1].metric("Average age (2026)", f'{oz["ortalama_yas"]:.1f}')
        c[2].metric("Older than 8 years", oz["yas_8_ustu"])
        c[3].metric("Annual maintenance", "December")
        left, right = st.columns(2)
        left.markdown("##### Devices by estimated arrival year")
        left.bar_chart(pd.Series(oz["yil_dagilimi"]).rename("Devices"), height=260)
        right.markdown("##### Devices by model")
        right.bar_chart(pd.Series(oz["model_dagilimi"]).rename("Devices"), height=260)
        cols = [c for c in ["sira", "seri_no", "kunye_no", "marka_model", "gelis_yili_tahmin", "yas_2026", "tahmin_guveni",
                            "saat_sayaci"] if c in gd.columns]
        d = gd[cols].copy()
        if "tahmin_guveni" in d:
            d["tahmin_guveni"] = d["tahmin_guveni"].map(lambda x: CONFIDENCE.get(x, x))
        d = d.rename(columns={"sira": "No.", "seri_no": "Serial number", "kunye_no": "Registry number", "marka_model": "Model",
                              "gelis_yili_tahmin": "Estimated arrival year", "yas_2026": "Age (2026)",
                              "tahmin_guveni": "Estimate confidence", "saat_sayaci": "Hour counter"})
        show(d)

    elif view == "Manufacturer rule vs hospital practice":
        with st.sidebar:
            hours = st.number_input("In-house maintenance (hours/device)", min_value=1.0, max_value=16.0, value=4.5, step=0.5)
            days = st.number_input("In-house interval (days)", min_value=90, max_value=1095, value=365, step=30)
        kk = gv.kural_karsilastir(veri, gd, hours, int(days))
        c1, c2 = st.columns(2)
        c1.metric("Manufacturer rule, man-hours/year", n0(kk["uretici_adam_saat_yil"].sum()))
        c2.metric("Hospital practice, man-hours/year", n0(kk["hastane_adam_saat_yil"].sum()))
        show(kk.rename(columns={"profil": "Profile", "cihaz": "Devices", "uretici_kademe": "Manufacturer tier",
                                "uretici_aralik_gun": "Manufacturer interval (days)", "uretici_bakim_yil": "Manufacturer events/year",
                                "uretici_adam_saat_yil": "Manufacturer man-hours/year", "hastane_aralik_gun": "Hospital interval (days)",
                                "hastane_bakim_yil": "Hospital events/year", "hastane_adam_saat_yil": "Hospital man-hours/year"}))

    elif view == "Capacity with a standby device":
        with st.sidebar:
            patients = st.slider("Patients per day", 15, 50, 32)
            sessions = st.number_input("Patients per device per day", min_value=1, max_value=4, value=2)
            standby = st.number_input("Standby devices", min_value=0, max_value=5, value=1)
        active = len(gd) - int(standby)
        cap = active * int(sessions)
        during = max(0, active - 1) * int(sessions) if standby == 0 else cap
        c1, c2, c3 = st.columns(3)
        c1.metric("Daily capacity (patients)", cap)
        c2.metric("Utilization", f"{patients / cap * 100:.0f} %" if cap else "-")
        c3.metric("Utilization while one device is in maintenance", f"{patients / during * 100:.0f} %" if during else "-",
                  "standby covers" if standby else "no standby", delta_color="off")

    elif view == "Replacement signal":
        ys = gv.yenileme_sinyali(veri, gd).copy()
        ys["karar"] = ys["karar"].map(lambda x: DECISION.get(x, x))
        ys["tetik"] = ys["tetik"].map(lambda x: TRIGGER.get(x, x))
        c1, c2 = st.columns(2)
        c1.metric("Devices evaluated", len(ys))
        c2.metric("Replacement recommended", int((ys["karar"] == "Replacement recommended").sum()))
        show(ys.rename(columns={"seri_no": "Serial number", "marka_model": "Model", "gelis_yili": "Arrival year", "yas": "Age",
                                "tetik": "Trigger", "karar": "Decision"}))

    elif view == "Patient routing":
        with st.sidebar:
            n_pat = st.slider("Patients per day", 23, 40, 36)
            devices = st.multiselect("Devices in maintenance", list(range(1, 23)), default=[3, 8])
            block = st.selectbox("Maintenance block", ["First shift", "Second shift", "Full day"])
            hours = st.number_input("Maintenance duration (hours)", min_value=1.0, max_value=12.0, value=4.5, step=0.5)
            use_standby = st.checkbox("Standby device available", value=True)
        start = {"First shift": hy.VARDIYA_BAS[0], "Second shift": hy.VARDIYA_BAS[1], "Full day": hy.VARDIYA_BAS[0]}[block]
        dur = hours if block != "Full day" else max(hours, 12.0)
        try:
            r = hy.yerlestir(n_pat, {int(d): (start, dur) for d in devices}, yedek_no=hy.YEDEK_NO if use_standby else None)
        except ValueError as err:
            st.error(str(err))
            return
        c1, c2, c3 = st.columns(3)
        c1.metric("Patients per day", n_pat)
        c2.metric("Devices in maintenance", len(devices))
        c3.metric("Patients rerouted", len(r["yonlendirme"]))
        st.image(hy.ciz(r, f"Daily device schedule: {n_pat} patients, {len(devices)} devices in maintenance"),
                 use_container_width=True)
        if r["sorun"]:
            st.error(f'{len(r["sorun"])} patients could not be placed: ' + ", ".join(f'H{x["hasta"]:02d}' for x in r["sorun"]))
        left, right = st.columns(2)
        yt = hy.yonlendirme_tablosu(r).rename(columns={"Asıl cihaz": "Original device", "Yeni cihaz": "New device",
                                                       "Vardiya": "Shift", "Hasta": "Patient"})
        if "Not" in yt:
            yt["Not"] = yt["Not"].map(lambda x: str(x).replace("yedek cihaza", "to standby device")
                                      .replace("boş yeri olan cihaza", "to a device with free capacity")
                                      .replace("vardiya değişti", "shift changed"))
            yt = yt.rename(columns={"Not": "Note"})
        left.markdown("##### Rerouted patients")
        left.dataframe(yt, hide_index=True, use_container_width=True)
        bt = hy.bos_saat_tablosu(r).rename(columns={"Cihaz": "Device", "Bakım": "Maintenance", "Boşa çıkış": "Free from",
                                                    "Yüklenen hasta": "Patients taken"})
        right.markdown("##### When each device becomes free")
        right.dataframe(bt, hide_index=True, use_container_width=True)

    elif view == "Active failure":
        with st.sidebar:
            n_pat = st.slider("Patients per day", 23, 40, 36)
            dev = st.selectbox("Failed device", list(range(1, 23)))
            hour = st.slider("Failure time (hour of day)", 7.5, 17.0, 9.0, 0.5)
            band = st.selectbox("Part price band", list(range(4)), format_func=lambda b: BANDS[b])
            use_standby = st.checkbox("Standby device available", value=True)
        pl = pm.parca_listesi()
        eur = float(pl[pl["bant"] == band]["fiyat_eur"].mean())
        cost, man, down = pm.arizada_maliyet(eur, band)
        try:
            r = hy.yerlestir(n_pat, {dev: (hour, max(down, 4.0))}, yedek_no=hy.YEDEK_NO if use_standby else None)
        except ValueError as err:
            st.error(str(err))
            return
        c1, c2, c3 = st.columns(3)
        c1.metric("Patients rerouted", len(r["yonlendirme"]))
        c2.metric("Repair cost (TL)", n0(cost))
        c3.metric("Downtime (h)", f"{down:.0f}")
        st.image(hy.ciz(r, f"Active failure: device {dev}, {hy._sa(hour)}"), use_container_width=True)

    else:
        rows = pd.DataFrame(tk.DONGU)
        rows["gorev"] = rows["gorev"].map(lambda x: CYCLE.get(x, x))
        for col in ["katman", "periyot", "ay", "yapan"]:
            rows[col] = rows[col].map(lambda x: CYCLE_VALUES.get(x, x))
        rows = rows.rename(columns={"gorev": "Task", "katman": "Layer", "periyot": "Period", "ay": "Month",
                                    "sure_saat": "Duration (h/device)", "yapan": "Performed by"}).drop(columns=["dayanak"], errors="ignore")
        sy = tk.seans_yuku(len(gd))
        c1, c2, c3 = st.columns(3)
        c1.metric("Sessions per device per month", f'{sy["seans_cihaz_ay"]:.0f}')
        c2.metric("Disinfection (h/device/month)", f'{sy["dez_saat_cihaz_ay"]:.0f}')
        c3.metric("Disinfection, whole unit (h/month)", f'{sy["dez_saat_unite_ay"]:.0f}')
        show(rows)
        cyc = tk.dongu_takvimi(len(gd))
        cyc["ay"] = cyc["ay"].map(lambda x: MONTHS.get(x, x))
        st.markdown("##### Hospital in-house maintenance load (man-hours per month)")
        st.bar_chart(cyc.set_index("ay")["hastane_adam_saat"].rename("Man-hours"), height=280)


# ------------------------------------------------------------------ 10. Parts and prices
def page_parts():
    page_header("Parts and Prices", "Spare part price list grouped by price band, and the expected cost of one failure")
    with st.sidebar:
        st.markdown("**Inputs**")
        fx = st.number_input("Exchange rate (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5)
        labor = st.number_input("Labor rate (TL/man-hour)", min_value=0.0, value=float(pm.ISCILIK_UCRET), step=50.0)
    pl = pm.parca_listesi()
    exp = pm.beklenen_maliyet(pl, fx, ucret=labor)
    c1, c2, c3 = st.columns(3)
    c1.metric("Parts in list", len(pl))
    c2.metric("Highest price (€)", n0(pl["fiyat_eur"].max()))
    c3.metric("Expected cost per failure (TL)", n0(exp))
    q = pl.assign(fiyat_tl=(pl["fiyat_eur"] * fx).round(0), bant=pl["bant"].map(lambda b: BANDS[b]),
                  grup=pl["grup"].map(lambda g: PART_GROUP.get(g, g)))
    left, right = st.columns([3, 2])
    with left:
        st.markdown("##### Price list")
        show(q[["kod", "ad", "grup", "fiyat_eur", "fiyat_tl", "bant"]].rename(columns={
            "kod": "Code", "ad": "Part", "grup": "Group", "fiyat_eur": "Price (€)", "fiyat_tl": "Price (TL)", "bant": "Band"}))
    with right:
        st.markdown("##### Band summary")
        bo = pm.bant_ozeti(pl, fx, ucret=labor).copy()
        bo["Bant"] = BANDS[: len(bo)]
        show(bo.rename(columns={"Bant": "Band", "Kalem": "Parts", "Ort. parça (€)": "Avg. part (€)", "Ağırlık": "Weight",
                                "İşçilik (adam-saat)": "Labor (man-hours)", "Duruş (saat)": "Downtime (h)",
                                "Arıza maliyeti (TL)": "Failure cost (TL)"})[
            ["Band", "Parts", "Avg. part (€)", "Weight", "Labor (man-hours)", "Downtime (h)", "Failure cost (TL)"]])
    st.markdown("##### Price by part (€)")
    st.bar_chart(pl.set_index("ad")["fiyat_eur"].sort_values(ascending=False).rename("Price (€)"), height=320)


PAGES = {"Device lookup": page_lookup, "Date and hours check": page_dates, "Maintenance tracking": page_tracking,
         "Schedule by device type": page_type, "Scenarios": page_scenarios, "Replacement analysis": page_replacement,
         "Capacity": page_capacity, "Simulation 2025-2028": page_simulation, "Hospital case": page_case,
         "Parts and prices": page_parts}

try:
    PAGES[section]()
except Exception as err:  # keep the sidebar usable if one section fails
    st.error(f"This section could not be displayed: {err}")
    raise

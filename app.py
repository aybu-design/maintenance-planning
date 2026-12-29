# -*- coding: utf-8 -*-
"""Hemodialysis device maintenance planner: Streamlit interface.

Run:
    pip install -r requirements.txt
    streamlit run app.py

All calculations live in bakim_planlayici.py and the modules next to it; this file only builds the screen.
Layout: section selector and inputs in the left sidebar, results (metric cards, charts, tables) on the right.
The "Gülhane case study" section runs the same screens on the real device list of the hospital
(gulhane_veri.py builds that fleet; past maintenance records and failures are synthetic).
"""
import re
import time
from datetime import timedelta
from io import BytesIO

import pandas as pd
import streamlit as st

import ariza_sim as ariza
import bakim_planlayici as bp
import gulhane_vaka as gv
import gulhane_veri as gz
import hasta_yonlendirme as hy
import parca_modeli as pm
import simulasyon as sim
import takip as tk
import tarih_saat as ts

st.set_page_config(page_title="Hemodialysis Maintenance Planner", page_icon="🛠", layout="wide")

st.markdown("""
<style>
.block-container {padding-top: 2.2rem; padding-bottom: 2rem; max-width: 1500px;}
div[data-testid="stMetric"] {background: #F4F7FB; border: 1px solid #DCE4EF; border-radius: 10px; padding: 14px 18px;}
div[data-testid="stMetricLabel"] p {font-size: 0.82rem; color: #51607A;}
div[data-testid="stMetricValue"] {font-size: 1.35rem; color: #123F78;}
div[data-testid="stMetricValue"] > div {white-space: normal !important; overflow: visible !important;
    text-overflow: clip !important; line-height: 1.2;}
section[data-testid="stSidebar"] {background: #F8FAFC;}
h1 {font-size: 2rem !important; color: #123F78;}
h3 {color: #123F78;}
</style>
""", unsafe_allow_html=True)

EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TIER_COLORS = ["#A9CDF2", "#6AA7E8", "#257DE0", "#123F78"]
TR_CHARS = re.compile("[ığüşöçİĞÜŞÖÇ]")


@st.cache_resource
def load_example():
    return bp.Veri()


@st.cache_resource
def load_gulhane():
    return gz.kur(load_example())


def get_veri(case):
    return load_gulhane() if case else load_example()


# ------------------------------------------------------------------ English labels for stored Turkish values
CENTERS = {"M1": "Large state hospital (example)", "M2": "Private dialysis center", "M3": "Rural state hospital",
           "G1": "Gülhane Training Hospital"}
SCENARIOS = {"S0": "S0 (Base case: each center's own usage)", "S1": "S1 (Low usage)",
             "S2": "S2 (Medium usage, about 2 shifts)", "S3": "S3 (High usage, about 3 shifts)",
             "S4": "S4 (Seasonal peak: higher usage from June to August)"}
STATUS = {"Gecikmiş": "Overdue", "Bu hafta": "This week", "Yaklaşan": "Upcoming", "Planlı": "Planned",
          "Bugün": "Today", "Yaklaşıyor": "Approaching"}
FIRST = {"takvim": "calendar", "saat": "hours"}
TRIGGER = {"D sayacı": "D counter", "yaş": "age", "saat": "hours"}
DECISION = {"Yenileme önerilir": "Replacement recommended", "Bakıma devam": "Keep maintaining",
            "Yaş sınırının altında": "Below age limit"}
CONFIDENCE = {"yüksek": "high", "orta": "medium", "düşük": "low"}
TASKS = {
    "A kademesi işleri": "Tier A routine work (assumed, no published task list)",
    "B kademesi işleri": "Tier B routine work (assumed, no published task list)",
    "C kademesi işleri": "Tier C routine work (assumed, no published task list)",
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
    "elektrik güvenliği [elektrik]": "Electrical safety [electrical]",
    "elektrik güvenliği ölçümü [elektrik]": "Electrical safety measurement [electrical]",
    "kalibrasyon [kalibrasyon]": "Calibration [calibration]",
    "kalibrasyon kontrolü [kalibrasyon]": "Calibration check [calibration]",
    "motor fırçalarının değişimi [elektrik/mekanik]": "Motor brush replacement [electrical/mechanical]",
    "pompaların yeniden yapımı [mekanik/hidrolik]": "Pump rebuild [mechanical/hydraulic]",
    "yıllık bakım [mekanik, kalibrasyon, elektrik]": "Annual maintenance [mechanical, calibration, electrical]",
    "yıllık bakım: aşınan parça değişimi [mekanik]": "Annual maintenance: worn part replacement [mechanical]",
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
BANDS = ["< 10 €", "10 - 99.99 €", "100 - 499.99 €", "500 € and above"]
OPTION_TEXT = {
    "Standart program (çeyreklik/1000 saat)": "Standard program (quarterly / 1000 hours)",
    "Yarıyıllık program (2003 ve sonrası üretim)": "Semi-annual program (manufactured 2003 or later)",
    "Yazılım 9.1E'den eski": "Software older than 9.1E",
    "Yazılım 9.1E ve üzeri": "Software 9.1E or newer",
    "Eşik seri numarasından önce üretilmiş (233163 / 309020 / 504168; alt modele göre)":
        "Manufactured before the threshold serial number (233163 / 309020 / 504168, depending on sub-model)",
    "Eşik seri numarasından sonra üretilmiş": "Manufactured after the threshold serial number",
}


def en_opt(x):
    return OPTION_TEXT.get(x, x)


def en_cond(text):
    return "; ".join(OPTION_TEXT.get(p, p) for p in str(text or "").split("; "))


def en_task_list(text):
    return [TASKS.get(p.strip(), p.strip()) for p in str(text).split("; ") if p.strip()]


def en_msg(err):
    """Stored error messages are Turkish, so the screen shows a fixed English line instead."""
    s = str(err)
    return s if not TR_CHARS.search(s) else "The entered values are not valid. Please check the dates and counters."


def n0(x):
    return f"{x:,.0f}"


def dstr(d):
    return d.strftime("%d %b %Y") if d is not None and not pd.isna(d) else "-"


def center_label(code):
    return CENTERS.get(code, code)


def excel_bytes(sheets):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name[:31], index=False)
    return buf.getvalue()


def style_status(df, col):
    colors = {"Overdue": "background-color:#FEE2E2;color:#B91C1C", "Today": "background-color:#FED7AA;color:#C2410C",
              "This week": "background-color:#FED7AA;color:#C2410C", "Approaching": "background-color:#FEF3C7;color:#92400E",
              "Upcoming": "background-color:#FEF3C7;color:#92400E", "Planned": "background-color:#DCFCE7;color:#166534"}
    stl = df.style
    return (stl.map if hasattr(stl, "map") else stl.applymap)(lambda v: colors.get(v, ""), subset=[col])


def show(df, **kw):
    st.dataframe(df, hide_index=True, use_container_width=True, **kw)


def page_header(title, subtitle, case=False):
    st.title(title)
    st.caption(subtitle)
    if case:
        st.info("Real devices and usage hours from the hospital. Past maintenance records, hour counters and failures are "
                "synthetic, and the next two years are simulated.")


# ------------------------------------------------------------------ sidebar: sections
SECTIONS = ["Registered device lookup", "Due-date calculator", "Maintenance tracking", "Replacement analysis",
            "Simulation 2025-2028", "Gülhane case study"]
CASE_SHARED = ["Registered device lookup", "Due-date calculator", "Maintenance tracking", "Replacement analysis",
               "Simulation 2025-2028"]
CASE_SPECIFIC = ["Patient routing", "Active failure"]

st.sidebar.markdown("### Maintenance Planner")
st.sidebar.caption("Hemodialysis devices · tiered maintenance")
section = st.sidebar.radio("Section", SECTIONS, key="section")
case_view = None
if section == "Gülhane case study":
    st.sidebar.markdown("---")
    st.sidebar.caption("The first five views are the same screens as the sections above, running on the real devices. "
                       "The last two are specific to the hospital.")
    case_view = st.sidebar.radio("View", CASE_SHARED + CASE_SPECIFIC, key="case_view")
st.sidebar.markdown("---")


# ------------------------------------------------------------------ Device lookup
def page_lookup(case=False):
    v = get_veri(case)
    page_header("Registered Device Lookup",
                f"Look up any of the {len(v.cihaz)} registered devices: next maintenance, checklist and history", case)
    with st.sidebar:
        st.markdown("**Inputs**")
        if case:
            center, scenario = gz.MERKEZ, "S0"
        else:
            center = st.selectbox("Center", list(v.merkez.index), format_func=center_label)
        devices = bp.merkez_cihazlari(v, center)
        labels = {c["kod"]: f'{c["kod"]}: {c["model_adi"]}' for c in devices}
        code = st.selectbox("Device", list(labels), format_func=lambda k: labels[k])
        typed = st.text_input("Or type a device code")
        qdate = st.date_input("Query date", value=v.referans, min_value=v.referans)
        if not case:
            scenario = st.selectbox("Usage scenario", list(v.senaryolar), format_func=lambda k: SCENARIOS.get(k, k))
    if typed.strip():
        code = typed.strip().upper()
    try:
        s = bp.sorgula(v, code, qdate, scenario)
    except (KeyError, ValueError):
        st.error("Device code not found. Choose a device from the list.")
        return
    nxt = s["siradaki"]
    st.subheader(f'{s["model_adi"]}  ·  {code}')
    note = "  ·  standby device" if "standby" in str(s.get("veri_notu") or "") else ""
    st.caption(f'{center_label(s["merkez"])}  ·  patients per device r = {s["r"]:g}{note}')
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Next tier", nxt["kademe"])
    c2.metric("Due date", dstr(nxt["tarih"]), f'{(nxt["tarih"] - qdate).days} days')
    c3.metric("Limit reached first", FIRST.get(nxt["ilk"], nxt["ilk"]).capitalize())
    c4.metric("Hour counter", n0(s["saat"]), f'age {s["yas"]:.1f} years', delta_color="off")

    profile = v.varyant_df.loc[v.cihaz.loc[code, "varyant_id"], "profil"]
    tier = v.kad[profile][nxt["kademe"]]
    st.markdown(f'##### Maintenance checklist: Tier {nxt["kademe"]}')
    left, right = st.columns([3, 2])
    with left:
        for item in en_task_list(tier["gorev"]):
            st.markdown(f"- {item}")
    with right:
        k1, k2 = st.columns(2)
        k1.metric("Mechanical man-hours", f'{tier["mek"]:g}')
        k2.metric("Electronic man-hours", f'{tier["elek"]:g}')
        k3, k4 = st.columns(2)
        k3.metric("Duration (h)", f'{tier["sure"]:g}')
        k4.metric("Cost (TL)", n0(tier["maliyet"]))

    ev_all = run_sim(case, scenario)["olaylar"]
    ev_d = ev_all[ev_all["kod"] == code].copy()
    ev_d["Period"] = ev_d["donem"].map(lambda x: "Record" if str(x).startswith("Geç") else "Plan")
    ev_d["Date"] = ev_d["tarih"].apply(dstr)
    ev_d = ev_d.rename(columns={"kademe": "Tier", "mek_saat": "Mech. man-hours", "elek_saat": "Elec. man-hours",
                                "maliyet_tl": "Cost (TL)"})
    st.markdown("##### Maintenance timeline 2025-2028")
    left, right = st.columns(2)
    for col, label, per in ((left, "Records 2025-2026", "Record"), (right, "Plan 2027-2028", "Plan")):
        d = ev_d[ev_d["Period"] == per]
        with col:
            st.markdown(f"**{label}**")
            k1, k2, k3 = st.columns(3)
            k1.metric("Events", len(d))
            k2.metric("Man-hours", n0((d["Mech. man-hours"] + d["Elec. man-hours"]).sum()))
            k3.metric("Cost (TL)", n0(d["Cost (TL)"].sum()))
            show(d[["Date", "Tier", "Mech. man-hours", "Elec. man-hours", "Cost (TL)"]])
    st.markdown("##### Due date by tier")
    rows = [{"Tier": a_["kademe"], "Calendar limit": dstr(a_["takvim"]),
             "Hour limit": dstr(a_["saat"]) if a_["saat"] else "none", "Due date": dstr(a_["tarih"]),
             "First reached": FIRST.get(a_["ilk"], a_["ilk"])} for a_ in s["tum"]]
    show(pd.DataFrame(rows))
    yen = s["yenileme"]
    if yen:
        trig = ", ".join(TRIGGER.get(t.strip(), t.strip()) for t in str(yen["tetik"]).split(","))
        st.markdown("##### Replacement check")
        r1, r2, r3, r4 = st.columns(4)
        r1.metric("Triggered by", trig)
        r2.metric("Keep maintaining, TL/year (E)", n0(yen["E"]))
        r3.metric("Replace, TL/year (Y)", n0(yen["Y"]))
        r4.metric("Decision", DECISION.get(yen["karar"], yen["karar"]))


# ------------------------------------------------------------------ Due-date calculator
def page_calculator(case=False):
    v = get_veri(case)
    page_header("Due-date Calculator", "Enter a device's hour counter and last maintenance to find which tier is due", case)
    names = {m["kod"]: m["ad"] for m in bp.modeller(v) if not case or m["kod"] in set(v.cihaz["model"])}
    with st.sidebar:
        st.markdown("**Device**")
        model = st.selectbox("Device type", list(names), index=None, placeholder="Select a type",
                             format_func=lambda k: names[k])
        opt = bp.kosul_secenekleri(v, model) if model else dict(program=[], yazilim=[], seri=[])
        program = st.selectbox("Maintenance program", opt["program"], index=None, disabled=not opt["program"],
                               key=f"p_{model}", format_func=en_opt)
        software = st.selectbox("Software version", opt["yazilim"], index=None, disabled=not opt["yazilim"],
                                key=f"y_{model}", format_func=en_opt)
        serial = st.selectbox("Serial number range", opt["seri"], index=None, disabled=not opt["seri"],
                              key=f"s_{model}", format_func=en_opt)
    if not model:
        st.info("Select a device type in the sidebar.")
        return
    try:
        vid = bp.varyant_coz(v, model, program, software, serial)
    except ValueError:
        st.info("Select the maintenance program, software version and serial number range for this device type.")
        return
    profile = v.varyant_df.loc[vid, "profil"]
    tiers = v.kad[profile]
    with st.sidebar:
        st.markdown("**Usage**")
        ev = st.date_input("Evaluation date", value=v.referans, min_value=bp.KUM_BAS, max_value=bp.KUM_SON)
        counter = st.number_input("Current hour counter", min_value=0.0, value=20000.0, step=100.0)
        daily = st.number_input("Daily use (hours/day)", min_value=0.5, max_value=24.0,
                                value=round(float(v.merkez["hasta_cihaz_orani"].iloc[0]) * 780 / 365, 1) if case else 8.5, step=0.5)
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
        records = ts.gecerli_kayitlar(v, profile, last, last_h, per_tier)
        res = ts.hesapla(v, profile, ev, records, counter, daily)
    except ValueError as err:
        st.error(en_msg(err))
        return
    cur, nxt = res["gecerli"], res["siradaki"]
    st.subheader(names[model])
    cond = en_cond(bp.kosul_metni(v, vid))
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
        "Duration (h)": r["sure"], "Cost (TL)": r["maliyet"],
        "Tasks": "; ".join(en_task_list(tiers[r["kademe"]]["gorev"]))} for r in res["satirlar"]])
    st.markdown("##### Tier status")
    st.dataframe(style_status(table, "Status"), hide_index=True, use_container_width=True)

    events = ts.ileri_sar(v, res, 24)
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


# ------------------------------------------------------------------ Maintenance tracking
def page_tracking(case=False):
    v = get_veri(case)
    page_header("Maintenance Tracking", "Overdue and upcoming maintenance, completion entries and failures", case)
    skey = "tracker_gz" if case else "tracker_ex"
    if skey not in st.session_state:
        st.session_state[skey] = tk.Takip(v)
    tp = st.session_state[skey]
    with st.sidebar:
        st.markdown("**View**")
        view = st.radio("Action", ["Follow-up list", "Mark maintenance completed", "Report a failure"],
                        label_visibility="collapsed", key=f"track_view_{case}")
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
        G["merkez"] = G["merkez"].map(center_label)
        G = G.rename(columns={"kod": "Device", "model": "Model", "merkez": "Center", "kademe": "Next tier", "tarih": "Due date",
                              "kalan_gun": "Days left", "durum": "Status", "ilk": "Limit reached first",
                              "saat_sayaci": "Hour counter"})
        st.dataframe(style_status(G, "Status"), hide_index=True, use_container_width=True)
        st.download_button("Download list as Excel", excel_bytes({"Follow-up": G}), "maintenance_follow_up.xlsx", EXCEL_MIME)

    elif view == "Mark maintenance completed":
        with st.sidebar:
            code = st.selectbox("Device", list(L["kod"]))
            row = L[L["kod"] == code].iloc[0]
            tiers = list(v.kad[tp.durum[code].tip])
            tier = st.selectbox("Tier performed", tiers, index=tiers.index(row["kademe"]))
            when = st.date_input("Date performed", value=max(v.referans, tp.durum[code].now), min_value=tp.durum[code].now)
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
                st.error(en_msg(err))
        if tp.tamamlanan:
            st.markdown("##### Completed in this session")
            C = pd.DataFrame(tp.tamamlanan)
            for c in ("tarih", "planli_tarih", "yeni_tarih"):
                C[c] = pd.to_datetime(C[c]).apply(dstr)
            C = C.rename(columns={"kod": "Device", "kademe": "Tier performed", "tarih": "Date performed",
                                  "planli_kademe": "Planned tier", "planli_tarih": "Planned date",
                                  "gecikme_gun": "Difference (days)", "yeni_kademe": "Next tier", "yeni_tarih": "Next date"})
            show(C)

    else:
        plist = pm.parca_listesi()
        with st.sidebar:
            code = st.selectbox("Failed device", list(L["kod"]))
            options = ["Part unknown (use price band)"] + [f"{r.kod}: {r.ad} ({r.fiyat_eur:.2f} €)" for r in plist.itertuples()]
            part = st.selectbox("Replaced part", options)
            band = st.selectbox("Price band (if part unknown)", list(range(4)), format_func=lambda b: BANDS[b])
            fx = st.number_input("Exchange rate (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5)
            when = st.date_input("Failure date", value=max(v.referans, tp.durum[code].now), min_value=tp.durum[code].now)
            go = st.button("Record failure", type="primary")
        if go:
            try:
                k = tp.ariza_bildir(code, when, parca_kod=None if part == options[0] else part.split(":")[0], kur=fx, bant=band)
                c1, c2, c3 = st.columns(3)
                c1.metric("Repair cost (TL)", n0(k["maliyet_tl"]))
                c2.metric("Man-hours / downtime (h)", f'{k["adam_saat"]:.1f} / {k["durus_saat"]:.0f}')
                c3.metric("Next planned tier", f'{k["siradaki_kademe"]} in {k["siradaki_kalan_gun"]} days')
            except Exception as err:
                st.error(en_msg(err))
        if tp.arizalar:
            st.markdown("##### Failures recorded in this session")
            F = pd.DataFrame(tp.arizalar)
            keep = ["tarih", "kod", "maliyet_tl", "adam_saat", "durus_saat", "siradaki_kademe", "siradaki_tarih"]
            F = F[[c for c in keep if c in F]].copy()
            for c in ("tarih", "siradaki_tarih"):
                if c in F:
                    F[c] = pd.to_datetime(F[c]).apply(dstr)
            F = F.rename(columns={"tarih": "Date", "kod": "Device", "maliyet_tl": "Cost (TL)", "adam_saat": "Man-hours",
                                  "durus_saat": "Downtime (h)", "siradaki_kademe": "Next tier", "siradaki_tarih": "Next date"})
            show(F)
        elif not go:
            st.info("Choose the failed device and part in the sidebar, then press Record failure.")


# ------------------------------------------------------------------ Replacement analysis
def page_replacement(case=False):
    v = get_veri(case)
    page_header("Replacement Analysis", "Keep maintaining (E) compared with replacing (Y), per device and year", case)
    rows = [x for x in (bp.yenileme_degerlendir(d, v.referans, v.par) for d in v.durumlar()) if x]
    y = pd.DataFrame(rows, columns=["kod", "model", "tip", "yas", "saat", "d_sayac", "tetik", "m", "o", "z", "E", "Y", "karar"])
    with st.sidebar:
        st.markdown("**Inputs**")
        only = st.checkbox("Only devices where replacement is recommended", value=False)
        models = st.multiselect("Model", sorted(y["model"].astype(str).unique()))
    y["karar"] = y["karar"].map(lambda x: DECISION.get(x, x))
    y["tetik"] = y["tetik"].map(lambda s: ", ".join(TRIGGER.get(p.strip(), p.strip()) for p in str(s).split(",")))
    if only:
        y = y[y["karar"] == "Replacement recommended"]
    if models:
        y = y[y["model"].astype(str).isin(models)]
    c1, c2, c3 = st.columns(3)
    c1.metric("Devices evaluated", len(y))
    c2.metric("Replacement recommended", int((y["karar"] == "Replacement recommended").sum()))
    c3.metric("Average age (years)", f'{y["yas"].mean():.1f}' if len(y) else "-")
    if y.empty:
        st.info("No device reaches a replacement trigger with these filters.")
        return
    out = y.drop(columns=["tip"]).rename(columns={
        "kod": "Device", "model": "Model", "yas": "Age (years)", "saat": "Hours", "d_sayac": "D counter",
        "tetik": "Triggered by", "m": "Planned maintenance (TL)", "o": "Repairs (TL)", "z": "Downtime (TL)",
        "E": "Keep, TL/year (E)", "Y": "Replace, TL/year (Y)", "karar": "Decision"})
    show(out)


# ------------------------------------------------------------------ Simulation
@st.cache_data(show_spinner="Running the simulation...")
def run_sim(case, name):
    return sim.simule_et(get_veri(case), name)


@st.cache_data(show_spinner="Running the failure simulation...")
def run_failures(case, b, e, sd, t, parts, fx):
    v = get_veri(case)
    par = dict(liste=pm.parca_listesi(), kur=fx) if parts else None
    return ariza.simule(v, b, e, sd, t, parca=par), ariza.monte_carlo(v, b, e, sd, t, n=200, parca=par)


def plan_durations(v, ev):
    o = ev.copy()
    prof = o["kod"].map(lambda k: v.varyant_df.loc[v.cihaz.loc[k, "varyant_id"], "profil"])
    o["sure_saat"] = [v.kad[p][k]["sure"] for p, k in zip(prof, o["kademe"])]
    return o


def page_simulation(case=False):
    v = get_veri(case)
    page_header("Simulation 2025-2028", "Two years of records and two years of plan, with simulated failures", case)
    models = sorted(v.cihaz["model"].unique())
    type_names = {m: v.model_df.loc[m, "model_adi"] for m in models}
    with st.sidebar:
        st.markdown("**Fleet**")
        dev_type = st.selectbox("Device type", ["All"] + models,
                                format_func=lambda m: "All devices" if m == "All" else type_names[m])
        if case:
            scn = "S0"
        else:
            scn = st.selectbox("Usage scenario", list(v.senaryolar), format_func=lambda k: SCENARIOS.get(k, k))
        st.markdown("**Failure model**")
        beta = st.slider("Wear-out effect", 1.0, 4.0, 2.5, 0.1,
                         help="1 = failures happen at random, 4 = failures mostly come from aging.")
        eta = st.slider("Typical hours between failures", 500, 30000, 12000, 500,
                        help="Smaller values mean more frequent failures.")
        parts = st.checkbox("Link failure cost to part prices", value=False,
                            help="Each failure replaces a part drawn from the spare-part price list; cost = part price + labor.")
        sev = st.slider("Repair size", 1.0, 5.0, 2.5, 0.5, disabled=parts,
                        help="How many times longer and costlier a failure is than a usual maintenance.")
        seed = st.number_input("Run number", min_value=0, value=42, step=1,
                               help="The same number gives the same simulated failures.")
        fx = st.number_input("Exchange rate (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5) if parts else pm.KUR
    s = run_sim(case, scn)
    ar_all, ar_mc = run_failures(case, beta, eta, sev, int(seed), bool(parts), float(fx))
    months = list(s["aylik"]["ay"])
    sel = (lambda df: df) if dev_type == "All" else (lambda df: df[df["model"] == dev_type])
    ev = plan_durations(v, sel(s["olaylar"]))
    ar = sel(ar_all)
    if case:        # no failures before a device arrived
        arrival = pd.to_datetime(v.cihaz["devreye_alis"])
        ar = ar[ar["tarih"] >= ar["kod"].map(arrival)]
    n_dev = int(len(v.cihaz) if dev_type == "All" else (v.cihaz["model"] == dev_type).sum())
    ev = ev.assign(hours=ev["mek_saat"] + ev["elek_saat"])
    ar = ar.assign(hours=ar["adam_saat"])

    def monthly(df, col=None):
        g = df.groupby("ay").size() if col is None else df.groupby("ay")[col].sum()
        return g.reindex(months, fill_value=0)

    cnt = monthly(ev)
    fail_cnt = monthly(ar)
    hrs = monthly(ev, "hours") + monthly(ar, "hours")
    cost = monthly(ev, "maliyet_tl") + monthly(ar, "maliyet_tl")
    down = monthly(ev, "sure_saat") + monthly(ar, "durus_saat")
    tiers = pd.DataFrame({f"Tier {k}": monthly(ev[ev["kademe"] == k]) for k in "ABCD"})

    with st.sidebar:
        st.markdown("**Time**")
        speed = st.select_slider("Play speed", options=["Slow", "Normal", "Fast"], value="Normal")
        mi = st.select_slider("Month", options=list(range(len(months))), value=len(months) - 1, key="sim_month",
                              format_func=lambda i: months[i])
        play = st.button("▶ Play from the start", type="primary")
    delay = {"Slow": 0.6, "Normal": 0.3, "Fast": 0.1}[speed]

    panels = [("Records 2025-2026", months[:24], "Geç"), ("Plan 2027-2028", months[24:], "Gel")]
    cols = st.columns(2)
    slots = []
    for col, (title, _m, _k) in zip(cols, panels):
        with col:
            st.subheader(title)
            slots.append(dict(cards=st.empty(), charts=st.empty(), events=st.empty(), grid=st.empty()))

    def grid_for(pm_months, kind):
        e = ev[ev["donem"].str.startswith(kind)]
        f = ar[ar["donem"].str.startswith(kind)]
        codes = list(v.cihaz.index if dev_type == "All" else v.cihaz.index[v.cihaz["model"] == dev_type])
        g = pd.DataFrame("", index=codes, columns=[m[2:] for m in pm_months])
        for (k, m), t in e.groupby(["kod", "ay"])["kademe"].agg("".join).items():
            g.loc[k, m[2:]] = t
        for (k, m), n in f.groupby(["kod", "ay"]).size().items():
            g.loc[k, m[2:]] += "x" * int(n)
        g.index.name = "Device"
        return g.reset_index()

    def draw(i, final=False):
        for slot, (title, pm_months, kind) in zip(slots, panels):
            shown = [m for m in pm_months if months.index(m) <= i]
            if not shown:
                with slot["cards"].container():
                    st.caption("Not reached yet.")
                continue
            e_all = ev[ev["donem"].str.startswith(kind)]
            f_all = ar[ar["donem"].str.startswith(kind)]
            n_c, n_f = int(cnt[shown].sum()), int(fail_cnt[shown].sum())
            days = (pd.Period(shown[-1], "M").end_time.date() - pd.Period(shown[0], "M").start_time.date()).days + 1
            avail = 1 - float(down[shown].sum()) / (n_dev * days * 24)
            with slot["cards"].container():
                c = st.columns(3)
                c[0].metric("Planned maintenance", n0(n_c))
                c[1].metric("Simulated failures", n0(n_f))
                c[2].metric("Availability", f"{avail * 100:.2f} %")
                c = st.columns(2)
                c[0].metric("Man-hours", n0(float(hrs[shown].sum())))
                c[1].metric("Cost (TL)", n0(float(cost[shown].sum())))
            mask = pd.Series([m in shown for m in pm_months], index=pm_months)
            with slot["charts"].container():
                st.markdown("##### Maintenance events per month, by tier")
                st.bar_chart(tiers.loc[pm_months].where(mask, 0), color=TIER_COLORS, height=220)
                st.markdown("##### Simulated failures per month")
                st.bar_chart(fail_cnt[pm_months].where(mask, 0).rename("Failures"), color="#222222", height=180)
            if final:
                with slot["grid"].container():
                    st.markdown("##### Device by month (tier letters, x = failure)")
                    st.dataframe(grid_for(pm_months, kind), hide_index=True, use_container_width=True,
                                 height=min(38 * (n_dev + 1), 520))
            ep = e_all[e_all["ay"].isin(shown)]
            out = ep.assign(tarih=ep["tarih"].apply(dstr))[["tarih", "kod", "model", "merkez", "kademe", "mek_saat",
                                                          "elek_saat", "maliyet_tl"]].copy()
            out["merkez"] = out["merkez"].map(center_label)
            out.columns = ["Date", "Device", "Model", "Center", "Tier", "Mech. man-hours", "Elec. man-hours", "Cost (TL)"]
            with slot["events"].container():
                st.markdown("##### Maintenance events up to " + shown[-1])
                show(out, height=300)

    if play:
        for i in range(len(months)):
            draw(i)
            time.sleep(delay)
        draw(len(months) - 1, final=True)
    else:
        draw(mi, final=True)

    st.caption(f'Across {ar_mc["n"]} random runs (whole fleet, next 2 years): mean {ar_mc["ort"]:.1f} failures, '
               f'90 % of runs between {ar_mc["p5"]:.0f} and {ar_mc["p95"]:.0f}.')

    if not case:
        with st.expander("Scenario comparison"):
            cmp_ = sim.senaryo_karsilastir(v)
            show(pd.DataFrame({"Scenario": cmp_["senaryo"].map(lambda k: SCENARIOS.get(k, k)),
                               "Maintenance events (2027-2028)": cmp_["bakim_sayisi"], "Cost (TL)": cmp_["maliyet_tl"]}))
    with st.expander("Simulated failure events"):
        fe = ar.assign(tarih=ar["tarih"].apply(dstr))[["tarih", "kod", "model", "merkez", "maliyet_tl", "adam_saat", "durus_saat"]].copy()
        fe["merkez"] = fe["merkez"].map(center_label)
        fe.columns = ["Date", "Device", "Model", "Center", "Cost (TL)", "Man-hours", "Downtime (h)"]
        show(fe)
    sheets = {"Monthly": pd.DataFrame({"Month": months, "Maintenance events": cnt.values, "Failures": fail_cnt.values,
                                       "Man-hours": hrs.values, "Cost (TL)": cost.values}),
              "Maintenance events": ev[["tarih", "kod", "model", "merkez", "kademe", "mek_saat", "elek_saat", "maliyet_tl"]]
              .assign(tarih=ev["tarih"].dt.date).rename(columns={
                  "tarih": "Date", "kod": "Device", "model": "Model", "merkez": "Center", "kademe": "Tier",
                  "mek_saat": "Mech. man-hours", "elek_saat": "Elec. man-hours", "maliyet_tl": "Cost (TL)"}),
              "Failures": fe}
    st.download_button("Download simulation as Excel", excel_bytes(sheets), "maintenance_simulation.xlsx", EXCEL_MIME)


# ------------------------------------------------------------------ Gülhane: hospital-specific views
def en_cell(x):
    s = str(x)
    if s in ("nan", "None", "<NA>"):
        return "-"
    return s.replace("bilinmiyor", "unknown").replace("sonraki", "next")


def view_device_list():
    v = get_veri(True)
    page_header("Real Device List", "The 22 dialysis devices of the unit, with the program's synthetic hour counters", True)
    gd = gv.yukle()
    oz = gv.ozet(gd)
    c = st.columns(4)
    c[0].metric("Devices", oz["cihaz"])
    c[1].metric("Average age (2026)", f'{oz["ortalama_yas"]:.1f}')
    c[2].metric("Older than 8 years", oz["yas_8_ustu"])
    c[3].metric("Annual in-house maintenance", "December")
    left, right = st.columns(2)
    left.markdown("##### Devices by estimated arrival year")
    left.bar_chart(pd.Series(oz["yil_dagilimi"]).rename("Devices"), height=260)
    right.markdown("##### Devices by model")
    right.bar_chart(pd.Series({str(k).replace("model doğrulanmadı", "model not verified"): n
                               for k, n in oz["model_dagilimi"].items()}).rename("Devices"), height=260)
    t = gz.cihaz_tablosu(v)
    d = pd.DataFrame({
        "No.": t["sira"].astype(int), "Program code": t["kod"], "Serial number": t["seri_no"].map(en_cell),
        "Registry number": t["kunye_no"].map(en_cell),
        "Model": t["marka_model"].map(lambda x: str(x).replace("model doğrulanmadı", "model not verified")),
        "Estimated arrival year": t["gelis_yili_tahmin"], "Age (2026)": t["yas_2026"],
        "Estimate confidence": t["tahmin_guveni"].map(lambda x: CONFIDENCE.get(x, "-")),
        "Hand-noted maintenance date": t["elle_bakim_notu"].map(en_cell),
        "Calibration label": t["kalibrasyon_etiketi"].map(en_cell),
        "Hour counter (synthetic)": [v.cihaz.loc[k, "saat_sayaci"] for k in t["kod"]]})
    show(d)


def view_manufacturer_vs_hospital():
    v = get_veri(True)
    page_header("Manufacturer Rule vs Hospital Practice",
                "Man-hours per year of the manufacturer's tiered rule compared with one in-house maintenance a year", True)
    gd = gv.yukle()
    with st.sidebar:
        st.markdown("**Inputs**")
        hours = st.number_input("In-house maintenance (hours/device)", min_value=1.0, max_value=16.0, value=4.5, step=0.5)
        days = st.number_input("In-house interval (days)", min_value=90, max_value=1095, value=365, step=30)
    kk = gv.kural_karsilastir(v, gd, hours, int(days))
    c1, c2 = st.columns(2)
    c1.metric("Manufacturer rule, man-hours/year", n0(kk["uretici_adam_saat_yil"].sum()))
    c2.metric("Hospital practice, man-hours/year", n0(kk["hastane_adam_saat_yil"].sum()))
    show(kk.rename(columns={"profil": "Profile", "cihaz": "Devices", "uretici_kademe": "Manufacturer tiers",
                            "uretici_aralik_gun": "Longest interval (days)", "uretici_bakim_yil": "Manufacturer events/year",
                            "uretici_adam_saat_yil": "Manufacturer man-hours/year", "hastane_aralik_gun": "Hospital interval (days)",
                            "hastane_bakim_yil": "Hospital events/year", "hastane_adam_saat_yil": "Hospital man-hours/year"}))


def view_patient_routing():
    page_header("Patient Routing", "Where the day's patients move when devices go into maintenance", True)
    with st.sidebar:
        st.markdown("**Inputs**")
        n_pat = st.slider("Patients per day", 23, 40, 36)
        devices = st.multiselect("Devices in maintenance", list(range(1, 23)), default=[3, 8])
        block = st.selectbox("Maintenance block", ["First shift", "Second shift", "Full day"])
        hours = st.number_input("Maintenance duration (hours)", min_value=1.0, max_value=12.0, value=4.5, step=0.5)
        use_standby = st.checkbox("Standby device available", value=True)
    start = {"First shift": hy.VARDIYA_BAS[0], "Second shift": hy.VARDIYA_BAS[1], "Full day": hy.VARDIYA_BAS[0]}[block]
    dur = hours if block != "Full day" else max(hours, 12.0)
    try:
        r = hy.yerlestir(n_pat, {int(d): (start, dur) for d in devices}, yedek_no=hy.YEDEK_NO if use_standby else None)
    except ValueError:
        st.error("Too many patients for the active devices. Reduce the patient count or add the standby device.")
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


def view_active_failure():
    page_header("Active Failure", "A device stops during the day: where the patients go and what the repair costs", True)
    with st.sidebar:
        st.markdown("**Inputs**")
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
    except ValueError:
        st.error("Too many patients for the active devices. Reduce the patient count or add the standby device.")
        return
    c1, c2, c3 = st.columns(3)
    c1.metric("Patients rerouted", len(r["yonlendirme"]))
    c2.metric("Repair cost (TL)", n0(cost))
    c3.metric("Downtime (h)", f"{down:.0f}")
    st.image(hy.ciz(r, f"Active failure: device {dev}, {hy._sa(hour)}"), use_container_width=True)


def view_cycles():
    page_header("Hospital Cycles", "Routine, hospital and manufacturer-tier tasks in one schedule", True)
    rows = pd.DataFrame(tk.DONGU)
    rows["gorev"] = rows["gorev"].map(lambda x: CYCLE.get(x, x))
    for col in ["katman", "periyot", "ay", "yapan"]:
        rows[col] = rows[col].map(lambda x: CYCLE_VALUES.get(x, x))
    rows = rows.rename(columns={"gorev": "Task", "katman": "Layer", "periyot": "Period", "ay": "Month",
                                "sure_saat": "Duration (h/device)", "yapan": "Performed by"}).drop(columns=["dayanak"], errors="ignore")
    sy = tk.seans_yuku(22)
    c1, c2, c3 = st.columns(3)
    c1.metric("Sessions per device per month", f'{sy["seans_cihaz_ay"]:.0f}')
    c2.metric("Disinfection (h/device/month)", f'{sy["dez_saat_cihaz_ay"]:.0f}')
    c3.metric("Disinfection, whole unit (h/month)", f'{sy["dez_saat_unite_ay"]:.0f}')
    show(rows)
    cyc = tk.dongu_takvimi(22)
    cyc["ay"] = cyc["ay"].map(lambda x: MONTHS.get(x, x))
    st.markdown("##### Hospital in-house maintenance load (man-hours per month)")
    st.bar_chart(cyc.set_index("ay")["hastane_adam_saat"].rename("Man-hours"), height=280)


CASE_PAGES = {"Registered device lookup": lambda: page_lookup(True), "Due-date calculator": lambda: page_calculator(True),
              "Maintenance tracking": lambda: page_tracking(True),
              "Replacement analysis": lambda: page_replacement(True), "Simulation 2025-2028": lambda: page_simulation(True),
              "Patient routing": view_patient_routing, "Active failure": view_active_failure}

PAGES = {"Registered device lookup": lambda: page_lookup(False), "Due-date calculator": page_calculator,
         "Maintenance tracking": lambda: page_tracking(False), "Replacement analysis": lambda: page_replacement(False),
         "Simulation 2025-2028": lambda: page_simulation(False), "Gülhane case study": lambda: CASE_PAGES[case_view]()}

PAGES[section]()

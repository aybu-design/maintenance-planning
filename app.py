# -*- coding: utf-8 -*-
"""Hemodialysis device maintenance planner: Streamlit interface.

Run:
    pip install -r requirements.txt
    streamlit run app.py

All calculations live in bakim_planlayici.py and the modules next to it; this file only builds the screen.
Layout: section selector and inputs in the left sidebar, results (metric cards, charts, tables) on the right.
The "Gülhane case study" section runs the same screens on the real device list of the hospital
(gulhane_veri.py builds that fleet; past maintenance records and failures are synthetic).
Two page groups: the Gülhane hospital (22 real devices) and the 70-device example fleet.
"""
import re
import time
from datetime import date
from datetime import timedelta
from io import BytesIO

import pandas as pd
import streamlit as st

try:
    import plotly.graph_objects as go
except ImportError:      # the page then falls back to a plain picture
    go = None

import ariza_sim as ariza
import bakim_planlayici as bp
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
FIRST = {"takvim": "calendar", "saat": "hours", "eşzamanlı": "both at once"}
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



# ------------------------------------------------------------------ sidebar: two page groups
NAV_GZ = ["Device lookup", "Simulation", "Maintenance tracking", "Patient routing"]
NAV_EX = ["Device lookup", "Simulation", "Maintenance tracking", "Due-date calculator"]

st.session_state.setdefault("nav_gz", NAV_GZ[0])
st.session_state.setdefault("nav_ex", None)


def _pick(group):
    """Only one page is selected across the two groups: choosing in one group clears the other."""
    st.session_state["nav_ex" if group == "gz" else "nav_gz"] = None


st.sidebar.markdown("### GÜLHANE Maintenance Planner")
st.sidebar.caption("Sağlık Bilimleri Hospital · 22 real devices")
sel_gz = st.sidebar.radio("Gülhane pages", NAV_GZ, index=None, key="nav_gz", on_change=_pick, args=("gz",),
                          label_visibility="collapsed")
st.sidebar.markdown("---")
st.sidebar.markdown("### Maintenance Planner")
st.sidebar.caption("Example fleet · 70 devices")
sel_ex = st.sidebar.radio("Example fleet pages", NAV_EX, index=None, key="nav_ex", on_change=_pick, args=("ex",),
                          label_visibility="collapsed")
st.sidebar.markdown("---")

CASE = sel_gz is not None or sel_ex is None
PAGE = sel_gz if sel_gz is not None else (sel_ex or NAV_GZ[0])


# ------------------------------------------------------------------ shared pieces
def get_tracker(case):
    key = "tracker_gz" if case else "tracker_ex"
    if key not in st.session_state:
        st.session_state[key] = tk.Takip(get_veri(case))
    return st.session_state[key]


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


def form_completed(v, tp, key, code=None):
    """Mark maintenance completed. The entry changes the device's next due date."""
    if code is None:
        code = st.selectbox("Device", list(tp.durum), key=f"{key}_done_dev")
    with st.form(f"{key}_done"):
        row = tp.liste(pencere=30).set_index("kod").loc[code]
        tiers = list(v.kad[tp.durum[code].tip])
        c1, c2 = st.columns(2)
        tier = c1.selectbox("Tier performed", tiers, index=tiers.index(row["kademe"]), key=f"{key}_done_tier")
        when = c2.date_input("Date performed", value=max(v.referans, tp.durum[code].now),
                             min_value=tp.durum[code].now, key=f"{key}_done_date")
        counter = st.number_input("Hour counter (0 = calculated)", min_value=0.0, value=0.0, step=100.0,
                                  key=f"{key}_done_cnt")
        st.caption(f'Planned: tier {row["kademe"]} on {dstr(pd.to_datetime(row["tarih"]))} ({int(row["kalan_gun"])} days)')
        go_ = st.form_submit_button("Mark as completed", type="primary")
    if go_:
        try:
            r = tp.tamamla(code, tier, when, saat_sayaci=(counter or None))
            st.success(f'{code}: tier {r["kademe"]} recorded on {dstr(r["tarih"])} '
                       f'(planned {dstr(r["planli_tarih"])}, difference {r["gecikme_gun"]:+d} days). '
                       f'Next: tier {r["yeni_kademe"]} on {dstr(r["yeni_tarih"])}.')
        except Exception as err:
            st.error(en_msg(err))


def form_failure(v, tp, key, code=None):
    """Report a failure: repair cost from the spare-part list and the link to the next planned tier."""
    plist = pm.parca_listesi()
    if code is None:
        code = st.selectbox("Failed device", list(tp.durum), key=f"{key}_fail_dev")
    with st.form(f"{key}_fail"):
        options = ["Part unknown (use price band)"] + [f"{r.kod}: {r.ad} ({r.fiyat_eur:.2f} €)" for r in plist.itertuples()]
        part = st.selectbox("Replaced part", options, key=f"{key}_fail_part")
        c1, c2 = st.columns(2)
        band = c1.selectbox("Price band (if part unknown)", list(range(4)), format_func=lambda b: BANDS[b],
                            key=f"{key}_fail_band")
        fx = c2.number_input("Exchange rate (TL/EUR)", min_value=1.0, value=float(pm.KUR), step=0.5, key=f"{key}_fail_fx")
        when = st.date_input("Failure date", value=max(v.referans, tp.durum[code].now),
                             min_value=tp.durum[code].now, key=f"{key}_fail_date")
        go_ = st.form_submit_button("Record failure", type="primary")
    if go_:
        try:
            k = tp.ariza_bildir(code, when, parca_kod=None if part == options[0] else part.split(":")[0], kur=fx, bant=band)
            m1, m2, m3 = st.columns(3)
            m1.metric("Repair cost (TL)", n0(k["maliyet_tl"]))
            m2.metric("Man-hours / downtime (h)", f'{k["adam_saat"]:.1f} / {k["durus_saat"]:.0f}')
            m3.metric("Next planned tier", f'{k["siradaki_kademe"]} in {k["siradaki_kalan_gun"]} days')
        except Exception as err:
            st.error(en_msg(err))


def recorded_tables(tp, code=None):
    """Entries made in this session (same list on the lookup page and on the tracking page)."""
    if tp.tamamlanan:
        C = pd.DataFrame(tp.tamamlanan)
        if code:
            C = C[C["kod"] == code]
        if len(C):
            st.markdown("##### Completed in this session")
            for c in ("tarih", "planli_tarih", "yeni_tarih"):
                C[c] = pd.to_datetime(C[c]).apply(dstr)
            show(C.rename(columns={"kod": "Device", "kademe": "Tier performed", "tarih": "Date performed",
                                   "planli_kademe": "Planned tier", "planli_tarih": "Planned date",
                                   "gecikme_gun": "Difference (days)", "yeni_kademe": "Next tier", "yeni_tarih": "Next date"}))
    if tp.arizalar:
        F = pd.DataFrame(tp.arizalar)
        if code:
            F = F[F["kod"] == code]
        if len(F):
            st.markdown("##### Failures recorded in this session")
            keep = ["tarih", "kod", "maliyet_tl", "adam_saat", "durus_saat", "siradaki_kademe", "siradaki_tarih"]
            F = F[[c for c in keep if c in F]].copy()
            for c in ("tarih", "siradaki_tarih"):
                if c in F:
                    F[c] = pd.to_datetime(F[c]).apply(dstr)
            show(F.rename(columns={"tarih": "Date", "kod": "Device", "maliyet_tl": "Cost (TL)", "adam_saat": "Man-hours",
                                   "durus_saat": "Downtime (h)", "siradaki_kademe": "Next tier", "siradaki_tarih": "Next date"}))


# ------------------------------------------------------------------ Device lookup
def page_lookup(case=False):
    v = get_veri(case)
    page_header("Device Lookup",
                f"Pick one of the {len(v.cihaz)} devices: next maintenance, the A to D schedule, two years of records and two years of plan",
                case)
    with st.sidebar:
        st.markdown("**Device**")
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
    tiers = v.kad[profile]
    tier = tiers[nxt["kademe"]]
    st.markdown(f'##### Tasks due: tier {nxt["kademe"]}')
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

    st.markdown("##### Maintenance schedule of this device (tiers A to D)")
    by_tier = {a_["kademe"]: a_ for a_ in s["tum"]}
    rows = []
    for k, t in tiers.items():
        rows.append({"Tier": k, "Calendar interval (days)": t["takvim"],
                     "Hour interval (h)": n0(t["saat"]) if t["saat"] else "none",
                     "Next due": dstr(by_tier[k]["tarih"]), "Limit reached first": FIRST.get(by_tier[k]["ilk"], by_tier[k]["ilk"]),
                     "Mech. man-hours": t["mek"], "Elec. man-hours": t["elek"], "Duration (h)": t["sure"],
                     "Cost (TL)": n0(t["maliyet"]), "Checklist": "; ".join(en_task_list(t["gorev"]))})
    show(pd.DataFrame(rows))

    ev_all = run_sim(case, scenario)["olaylar"]
    ev_d = ev_all[ev_all["kod"] == code].copy()
    ev_d["Period"] = ev_d["donem"].map(lambda x: "Record" if str(x).startswith("Geç") else "Plan")
    ev_d["Label"] = ev_d["kademe"] + (ev_d.groupby("kademe").cumcount() + 1).astype(str)
    ev_d["Date"] = ev_d["tarih"].apply(dstr)
    ev_d = ev_d.rename(columns={"kademe": "Tier", "mek_saat": "Mech. man-hours", "elek_saat": "Elec. man-hours",
                                "maliyet_tl": "Cost (TL)"})
    left, right = st.columns(2)
    for col, label, per in ((left, "Records (past 2 years, 2025-2026)", "Record"),
                            (right, "Plan (next 2 years, 2027-2028)", "Plan")):
        d = ev_d[ev_d["Period"] == per]
        with col:
            st.markdown(f"##### {label}")
            k1, k2, k3 = st.columns(3)
            k1.metric("Events", len(d))
            k2.metric("Man-hours", n0((d["Mech. man-hours"] + d["Elec. man-hours"]).sum()))
            k3.metric("Cost (TL)", n0(d["Cost (TL)"].sum()))
            show(d[["Date", "Label", "Tier", "Mech. man-hours", "Elec. man-hours", "Cost (TL)"]], height=260)

    tp = get_tracker(case)
    st.markdown("##### Record an entry for this device")
    b1, b2 = st.columns(2)
    with b1:
        with st.expander("Mark maintenance completed"):
            form_completed(v, tp, "lk", code=code if code in tp.durum else None)
    with b2:
        with st.expander("Report a failure"):
            form_failure(v, tp, "lk", code=code if code in tp.durum else None)
    recorded_tables(tp, code)

    hist = ev_d[["Date", "Period", "Label", "Tier", "Mech. man-hours", "Elec. man-hours", "Cost (TL)"]]
    st.download_button("Download maintenance history as Excel", excel_bytes({"History": hist}),
                       f"maintenance_history_{code}.xlsx", EXCEL_MIME)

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



# ------------------------------------------------------------------ Maintenance tracking (one page)
def block_replacement(v):
    st.caption("Keep maintaining (E) compared with replacing (Y), per device and year")
    rows = [x for x in (bp.yenileme_degerlendir(d, v.referans, v.par) for d in v.durumlar()) if x]
    y = pd.DataFrame(rows, columns=["kod", "model", "tip", "yas", "saat", "d_sayac", "tetik", "m", "o", "z", "E", "Y", "karar"])
    f1, f2 = st.columns([1, 2])
    only = f1.checkbox("Only devices where replacement is recommended", value=False, key="rep_only")
    models = f2.multiselect("Model", sorted(y["model"].astype(str).unique()), key="rep_models")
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
    show(y.drop(columns=["tip"]).rename(columns={
        "kod": "Device", "model": "Model", "yas": "Age (years)", "saat": "Hours", "d_sayac": "D counter",
        "tetik": "Triggered by", "m": "Planned maintenance (TL)", "o": "Repairs (TL)", "z": "Downtime (TL)",
        "E": "Keep, TL/year (E)", "Y": "Replace, TL/year (Y)", "karar": "Decision"}), height=300)


def block_active_failure():
    st.caption("A device stops during the day: where the patients go and what the repair costs")
    c = st.columns(5)
    n_pat = c[0].slider("Patients per day", 23, 40, 36, key="af_pat")
    dev = c[1].selectbox("Failed device (no.)", list(range(1, 23)), key="af_dev")
    hour = c[2].slider("Failure time (hour)", 7.5, 17.0, 9.0, 0.5, key="af_hour")
    band = c[3].selectbox("Part price band", list(range(4)), format_func=lambda b: BANDS[b], key="af_band")
    use_standby = c[4].checkbox("Standby device available", value=True, key="af_standby")
    pl = pm.parca_listesi()
    eur = float(pl[pl["bant"] == band]["fiyat_eur"].mean())
    cost, man, down = pm.arizada_maliyet(eur, band)
    try:
        r = hy.yerlestir(n_pat, {dev: (hour, max(down, 4.0))}, yedek_no=hy.YEDEK_NO if use_standby else None)
    except ValueError:
        st.error("Too many patients for the active devices. Reduce the patient count or add the standby device.")
        return
    m1, m2, m3 = st.columns(3)
    m1.metric("Patients rerouted", len(r["yonlendirme"]))
    m2.metric("Repair cost (TL)", n0(cost))
    m3.metric("Downtime (h)", f"{down:.0f}")
    st.image(hy.ciz(r, f"Active failure: device {dev}, {hy._sa(hour)}"), use_container_width=True)


def page_tracking(case=False):
    v = get_veri(case)
    page_header("Maintenance Tracking",
                "Follow-up list, completion and failure entries, replacement analysis"
                + (" and active failure" if case else ""), case)
    tp = get_tracker(case)

    st.subheader("Follow-up list")
    f1, f2 = st.columns([1, 2])
    window = f1.slider("Upcoming window (days)", 7, 90, 30, key="trk_window")
    wanted = f2.multiselect("Status", ["Overdue", "This week", "Upcoming", "Planned"],
                            default=["Overdue", "This week", "Upcoming"], key="trk_status")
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
    st.dataframe(style_status(G, "Status"), hide_index=True, use_container_width=True, height=320)
    st.download_button("Download list as Excel", excel_bytes({"Follow-up": G}), "maintenance_follow_up.xlsx", EXCEL_MIME)

    st.subheader("Mark maintenance completed and report failures")
    left, right = st.columns(2)
    with left:
        st.markdown("##### Mark maintenance completed")
        form_completed(v, tp, "trk")
    with right:
        st.markdown("##### Report a failure")
        form_failure(v, tp, "trk")
    recorded_tables(tp)

    st.subheader("Replacement analysis")
    block_replacement(v)

    if case:
        st.subheader("Active failure")
        block_active_failure()



# ------------------------------------------------------------------ Simulation
def timeline_figure(ev, f, codes, start, ref, end, cut=None):
    """One timeline for the whole period: a row per device, a marker per maintenance (A1, B2 ...), x = failure."""
    n = len(codes)
    msize = 19 if n <= 30 else 15
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=[start] * n, y=codes, mode="markers", marker=dict(opacity=0), hoverinfo="skip",
                             showlegend=False))
    for k, col in zip("ABCD", TIER_COLORS):
        d = ev[ev["kademe"] == k]
        if d.empty:
            continue
        info = pd.DataFrame({"d": d["tarih"].dt.strftime("%d %b %Y"), "k": d["kademe"],
                             "h": d["hours"].round(1).astype(str), "c": d["maliyet_tl"].map(n0)})
        fig.add_trace(go.Scatter(
            x=d["tarih"], y=d["kod"], mode="markers+text", text=d["etiket"], textposition="middle center",
            textfont=dict(size=8 if n > 30 else 9, color="#123F78" if k == "A" else "#FFFFFF"),
            marker=dict(size=msize, color=col, line=dict(width=1, color="#FFFFFF")), name=f"Tier {k}",
            customdata=info.values.tolist(),
            hovertemplate="<b>%{y}</b><br>%{customdata[0]}<br>Tier %{customdata[1]} (%{text})<br>"
                          "Man-hours: %{customdata[2]}<br>Cost: %{customdata[3]} TL<extra></extra>"))
    if len(f):
        info = pd.DataFrame({"d": f["tarih"].dt.strftime("%d %b %Y"), "h": f["hours"].round(1).astype(str),
                             "c": f["maliyet_tl"].map(n0), "dw": f["durus_saat"].round(0).astype(int).astype(str)})
        fig.add_trace(go.Scatter(
            x=f["tarih"], y=f["kod"], mode="markers", name="Failure", customdata=info.values.tolist(),
            marker=dict(symbol="x", size=msize - 4, color="#111111", line=dict(width=2, color="#111111")),
            hovertemplate="<b>%{y}</b><br>%{customdata[0]}<br>Failure<br>Man-hours: %{customdata[1]}<br>"
                          "Cost: %{customdata[2]} TL<br>Downtime: %{customdata[3]} h<extra></extra>"))
    shapes = [
        dict(type="rect", xref="x", yref="paper", x0=start, x1=ref, y0=0, y1=1, fillcolor="rgba(120,120,120,0.16)",
             line=dict(width=0), layer="below"),
        dict(type="rect", xref="x", yref="paper", x0=ref, x1=end, y0=0, y1=1, fillcolor="rgba(90,150,230,0.10)",
             line=dict(width=0), layer="below"),
        dict(type="line", xref="x", yref="paper", x0=ref, x1=ref, y0=0, y1=1, line=dict(color="#123F78", width=2, dash="dash"))]
    if cut is not None and cut < end:
        shapes.append(dict(type="line", xref="x", yref="paper", x0=cut, x1=cut, y0=0, y1=1,
                           line=dict(color="#E8590C", width=2)))
    mid = lambda a, b: a + (b - a) / 2
    notes = [dict(x=mid(start, ref), y=1, yref="paper", xref="x", text="Records", showarrow=False, yanchor="bottom",
                  font=dict(color="#555555")),
             dict(x=mid(ref, end), y=1, yref="paper", xref="x", text="Plan", showarrow=False, yanchor="bottom",
                  font=dict(color="#257DE0")),
             dict(x=ref, y=1.06, yref="paper", xref="x", text=f"{ref:%d %b %Y}", showarrow=False, yanchor="bottom",
                  font=dict(color="#123F78", size=11))]
    fig.update_layout(
        height=int(max(420, 26 * n + 150)), margin=dict(l=10, r=10, t=60, b=10), plot_bgcolor="white", shapes=shapes,
        annotations=notes, hovermode="closest", legend=dict(orientation="h", y=-0.04 if n < 30 else -0.015, x=0),
        xaxis=dict(range=[start, end], type="date", dtick="M3", tickformat="%b<br>%Y", gridcolor="#E5E9F0", side="bottom"),
        yaxis=dict(categoryorder="array", categoryarray=list(reversed(codes)), gridcolor="#EEF1F6", automargin=True,
                   title=None))
    return fig


def timeline_picture(ev, f, codes, start, ref, end, cut=None):
    """Plain matplotlib version of the same picture (used only when plotly is not installed)."""
    import matplotlib
    import matplotlib.pyplot as plt
    matplotlib.use("Agg")
    n = len(codes)
    pos = {c: i for i, c in enumerate(codes)}
    fig, ax = plt.subplots(figsize=(13, max(3.5, 0.28 * n + 1.5)))
    ax.axvspan(start, ref, color="#888888", alpha=0.16, lw=0)
    ax.axvspan(ref, end, color="#5A96E6", alpha=0.10, lw=0)
    ax.axvline(ref, color="#123F78", ls="--", lw=1.6)
    if cut is not None and cut < end:
        ax.axvline(cut, color="#E8590C", lw=1.6)
    for k, col in zip("ABCD", TIER_COLORS):
        d = ev[ev["kademe"] == k]
        ax.scatter(d["tarih"], d["kod"].map(pos), s=240 if n <= 30 else 120, color=col, edgecolor="white", zorder=3)
        for t, c, lab in zip(d["tarih"], d["kod"], d["etiket"]):
            ax.text(t, pos[c], lab, ha="center", va="center", fontsize=6, zorder=4, color="#123F78" if k == "A" else "white")
    if len(f):
        ax.scatter(f["tarih"], f["kod"].map(pos), marker="x", s=40, color="black", zorder=5)
    ax.set_yticks(range(n))
    ax.set_yticklabels(codes, fontsize=7)
    ax.invert_yaxis()
    ax.set_xlim(start, end)
    ax.set_ylim(n - 0.5, -0.5)
    ax.grid(color="#E5E9F0", lw=0.6)
    return fig


def single_machine(v, scenario, code):
    """One device day by day (weekly steps) from the reference date: the hour counter advances with usage and a
    maintenance happens as soon as the first limit (calendar or hours) of the next tier is reached."""
    d = next(x for x in v.durumlar() if x.kod == code).kopya()
    ku = v.kullanim(v.senaryolar[scenario], d.merkez)
    tiers = v.kad[d.tip]
    day, end = max(d.now, v.referans), date(2028, 12, 31)
    steps, events = [], []
    while day <= end:
        if day > d.now:
            d.c += ku.saat(d.now, day)
            d.now = day
        s = bp.siradaki(d, tiers, ku)
        while s["tarih"] <= day:
            t = max(s["tarih"], d.now)
            bp.uygula(d, s["kademe"], t, ku, tiers)
            events.append({"Date": dstr(t), "Tier": s["kademe"], "Hour counter": round(d.c),
                           "Triggered by": FIRST.get(s["ilk"], s["ilk"]),
                           "Man-hours": tiers[s["kademe"]]["mek"] + tiers[s["kademe"]]["elek"],
                           "Cost (TL)": tiers[s["kademe"]]["maliyet"], "when": pd.Timestamp(t)})
            s = bp.siradaki(d, tiers, ku)
        steps.append({"day": pd.Timestamp(day), "counter": round(d.c), "tier": s["kademe"], "due": s["tarih"],
                      "first": FIRST.get(s["ilk"], s["ilk"]), "done": len(events)})
        day += pd.Timedelta(days=7).to_pytimedelta()
    return pd.DataFrame(steps), pd.DataFrame(events)


def page_simulation(case=False):
    v = get_veri(case)
    page_header("Simulation", "One timeline: the records of the past two years and the plan of the next two years, "
                              "with simulated failures", case)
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
        st.markdown("**Play**")
        speed = st.select_slider("Play speed", options=["Slow", "Normal", "Fast"], value="Normal")
        play = st.button("▶ Play from the start", type="primary")
    delay = {"Slow": 0.5, "Normal": 0.25, "Fast": 0.08}[speed]

    s = run_sim(case, scn)
    ar_all, ar_mc = run_failures(case, beta, eta, sev, int(seed), bool(parts), float(fx))
    months = list(s["aylik"]["ay"])
    sel = (lambda df: df) if dev_type == "All" else (lambda df: df[df["model"] == dev_type])
    ev = plan_durations(v, sel(s["olaylar"]))
    ar = sel(ar_all)
    if case:        # no failures before a device arrived
        arrival = pd.to_datetime(v.cihaz["devreye_alis"])
        ar = ar[ar["tarih"] >= ar["kod"].map(arrival)]
    codes = list(v.cihaz.index if dev_type == "All" else v.cihaz.index[v.cihaz["model"] == dev_type])
    ev = ev.assign(hours=ev["mek_saat"] + ev["elek_saat"]).sort_values(["tarih", "kod"])
    ev["etiket"] = ev["kademe"] + (ev.groupby(["kod", "kademe"]).cumcount() + 1).astype(str)
    ar = ar.assign(hours=ar["adam_saat"])

    start, ref = pd.Timestamp(months[0] + "-01"), pd.Timestamp(v.referans)
    end = pd.Timestamp(months[-1] + "-01") + pd.offsets.MonthEnd(0)
    ref_month = ref.strftime("%Y-%m")

    def monthly(df, col=None):
        g = df.groupby("ay").size() if col is None else df.groupby("ay")[col].sum()
        return g.reindex(months, fill_value=0)

    plan_h, fail_h = monthly(ev, "hours"), monthly(ar, "hours")
    cost_m = monthly(ev, "maliyet_tl") + monthly(ar, "maliyet_tl")

    cards, tline, charts = st.empty(), st.empty(), st.empty()

    def draw(cut, final=False):
        e, f = ev[ev["tarih"] <= cut], ar[ar["tarih"] <= cut]
        shown = [m for m in months if m <= cut.strftime("%Y-%m")]
        with cards.container():
            c = st.columns(5)
            c[0].metric("Planned maintenance, records", n0((e["tarih"] <= ref).sum()))
            c[1].metric("Planned maintenance, plan", n0((e["tarih"] > ref).sum()))
            c[2].metric("Simulated failures", n0(len(f)),
                        f'{int((f["tarih"] <= ref).sum())} past, {int((f["tarih"] > ref).sum())} future', delta_color="off")
            c[3].metric("Man-hours", n0(float(e["hours"].sum() + f["hours"].sum())))
            c[4].metric("Cost (TL)", n0(float(e["maliyet_tl"].sum() + f["maliyet_tl"].sum())))
        with tline.container():
            if go is not None:
                st.plotly_chart(timeline_figure(e, f, codes, start, ref, end, None if final else cut),
                                use_container_width=True, key=f"timeline_{cut:%Y%m%d}_{final}")
            else:
                pic = timeline_picture(e, f, codes, start, ref, end, None if final else cut)
                st.pyplot(pic)
                import matplotlib.pyplot as plt
                plt.close(pic)
                st.caption("Install plotly (see requirements.txt) for the interactive version with hover details.")
        with charts.container():
            a, b = st.columns(2)
            mask = pd.Series([m in shown for m in months], index=months)
            hrs = pd.DataFrame({"Planned maintenance": plan_h.where(mask, 0), "Failures": fail_h.where(mask, 0)})
            a.markdown("##### Man-hours per month")
            a.bar_chart(hrs, color=["#257DE0", "#222222"], height=240)
            b.markdown("##### Cumulative cost (TL)")
            b.line_chart(cost_m.cumsum().where(mask).rename("Cumulative cost (TL)"), color="#123F78", height=240)

    if play:
        for m in months:
            draw(pd.Timestamp(m + "-01") + pd.offsets.MonthEnd(0))
            time.sleep(delay)
    draw(end, final=True)

    st.caption(f'Across {ar_mc["n"]} random runs (whole fleet, next 2 years): mean {ar_mc["ort"]:.1f} failures, '
               f'90 % of runs between {ar_mc["p5"]:.0f} and {ar_mc["p95"]:.0f}. '
               "Label = tier letter and how many times this device has had that tier (B2 = its second B).")

    # ---------------------------------------------------------------- single machine
    st.subheader("Single machine simulation")
    st.caption("One device from the reference date. The hour counter advances with its daily use, and a maintenance is "
               "done when the first limit of the next tier (calendar or hours) is reached.")
    sc1, sc2 = st.columns([2, 3])
    one = sc1.selectbox("Device", codes, key="single_dev")
    run_one = sc1.button("▶ Run single machine", key="single_run")
    steps, one_ev = single_machine(v, scn, one)
    ph_cards, ph_chart = sc2.empty(), sc2.empty()

    def draw_one(i):
        r = steps.iloc[i]
        with ph_cards.container():
            k = st.columns(4)
            k[0].metric("Date", dstr(r["day"]))
            k[1].metric("Hour counter", n0(r["counter"]))
            k[2].metric("Next tier", f'{r["tier"]} on {dstr(pd.Timestamp(r["due"]))}')
            k[3].metric("Limit reached first", str(r["first"]).capitalize())
        with ph_chart.container():
            st.line_chart(steps.iloc[: i + 1].set_index("day")["counter"].rename("Hour counter"), color="#123F78", height=200)

    if run_one:
        for i in range(0, len(steps), 2):
            draw_one(i)
            time.sleep(0.04)
    draw_one(len(steps) - 1)
    if len(one_ev):
        show(one_ev.drop(columns=["when"]), height=260)
    else:
        st.info("No maintenance falls in the next two years for this device.")

    # ---------------------------------------------------------------- event lists
    def event_table(df):
        out = df.assign(Date=df["tarih"].apply(dstr))[["Date", "kod", "etiket", "kademe", "model", "merkez", "mek_saat",
                                                       "elek_saat", "maliyet_tl"]].copy()
        out["merkez"] = out["merkez"].map(center_label)
        out.columns = ["Date", "Device", "Label", "Tier", "Model", "Center", "Mech. man-hours", "Elec. man-hours", "Cost (TL)"]
        return out

    t_past, t_all = event_table(ev[ev["ay"] <= ref_month]), event_table(ev)
    st.subheader("Maintenance events")
    l, r = st.columns(2)
    with l:
        st.markdown(f"##### Maintenance events up to {ref_month}")
        show(t_past, height=320)
        st.download_button("Download as Excel", excel_bytes({"Events": t_past}), f"maintenance_events_up_to_{ref_month}.xlsx",
                           EXCEL_MIME, key="dl_past")
    with r:
        st.markdown(f"##### Maintenance events up to {months[-1]}")
        show(t_all, height=320)
        st.download_button("Download as Excel", excel_bytes({"Events": t_all}), f"maintenance_events_up_to_{months[-1]}.xlsx",
                           EXCEL_MIME, key="dl_all")

    if not case:
        with st.expander("Scenario comparison"):
            cmp_ = sim.senaryo_karsilastir(v)
            show(pd.DataFrame({"Scenario": cmp_["senaryo"].map(lambda k: SCENARIOS.get(k, k)),
                               "Maintenance events (2027-2028)": cmp_["bakim_sayisi"], "Cost (TL)": cmp_["maliyet_tl"]}))
    fe = ar.assign(tarih=ar["tarih"].apply(dstr))[["tarih", "kod", "model", "merkez", "maliyet_tl", "adam_saat", "durus_saat"]].copy()
    fe["merkez"] = fe["merkez"].map(center_label)
    fe.columns = ["Date", "Device", "Model", "Center", "Cost (TL)", "Man-hours", "Downtime (h)"]
    with st.expander("Simulated failure events"):
        show(fe)
    sheets = {"Monthly": pd.DataFrame({"Month": months, "Maintenance events": monthly(ev).values,
                                       "Failures": monthly(ar).values, "Man-hours": (plan_h + fail_h).values,
                                       "Cost (TL)": cost_m.values}),
              "Maintenance events": t_all, "Failures": fe}
    st.download_button("Download whole simulation as Excel", excel_bytes(sheets), "maintenance_simulation.xlsx", EXCEL_MIME)



# ------------------------------------------------------------------ Gülhane: patient routing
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




# ------------------------------------------------------------------ routing
if PAGE == "Device lookup":
    page_lookup(CASE)
elif PAGE == "Simulation":
    page_simulation(CASE)
elif PAGE == "Maintenance tracking":
    page_tracking(CASE)
elif PAGE == "Patient routing":
    view_patient_routing()
else:
    page_calculator(False)

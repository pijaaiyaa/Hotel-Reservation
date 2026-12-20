"""StayInsight | One workbook, eight views. Start with streamlit run app.py.

Notebook sections are cited in comments for results absent from the export.
Cached resources are treated as read-only across sessions.
"""

from pathlib import Path
from html import escape
import logging
import calendar
import re
import base64
from itertools import combinations

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

ROOT = Path(__file__).resolve().parent
FILES = ("Hotel_Reservations_Bersih.xlsx", "2_FP DMV K_Clean Dataset & Output.xlsx")
BOOK = next(
    (folder / name for folder in (ROOT, ROOT / "data") for name in FILES if (folder / name).is_file()),
    None,
)
VERSION = (str(BOOK), BOOK.stat().st_mtime_ns, BOOK.stat().st_size) if BOOK else None
LOG = logging.getLogger("stayinsight")
NAVY, INK, BLUE, SKY = "#091b38", "#193451", "#006dda", "#0b8af7"
TEAL, MINT, CORAL, ORANGE, GOLD = "#078255", "#32bf83", "#f36378", "#ff9f25", "#ffbd32"
MUTED, LINE = "#455e77", "#dcecf9"
COLORS = [BLUE, TEAL, "#8464e7", "#e04661", "#d47304", "#148cc2"]
PASTELS = ["#d9ecff", "#daf8e7", "#eee6ff", "#ffe3ed", "#fff2cf", "#d8f6ff"]
ID, Y, K, VALUE, NIGHTS, PART = (
    "Booking_ID",
    "status_batal",
    "klaster",
    "nilai_reservasi",
    "total_malam",
    "bagian_data",
)
A, C, WE, WD, L, PC, PK, PRICE, REQ = NUM = [
    "no_of_adults",
    "no_of_children",
    "no_of_weekend_nights",
    "no_of_week_nights",
    "lead_time",
    "no_of_previous_cancellations",
    "no_of_previous_bookings_not_canceled",
    "avg_price_per_room",
    "no_of_special_requests",
]
MEAL, ROOM, SEG, PARK, REP = CAT = [
    "type_of_meal_plan",
    "room_type_reserved",
    "market_segment_type",
    "required_car_parking_space",
    "repeated_guest",
]
FEATURES = NUM + CAT
CN, CC = [L, PRICE, NIGHTS, A, C, REQ], [SEG, MEAL, ROOM, PARK, REP]
YEAR, MONTH, DAY, GROUP, VALID, USED, DUP, STATUS = (
    "arrival_year",
    "arrival_month",
    "arrival_date",
    "kelompok_lead",
    "tanggal_valid",
    "dipakai_pemodelan",
    "duplikat_dibuang_pemodelan",
    "booking_status",
)
FIELDS = {
    ID: "Booking ID",
    A: "Adults",
    C: "Children",
    WE: "Weekend nights",
    WD: "Weekday nights",
    L: "Lead time (days)",
    PC: "Previous cancellations",
    PK: "Previous kept bookings",
    PRICE: "Nightly price (€)",
    REQ: "Special requests",
    MEAL: "Meal plan",
    ROOM: "Room type",
    SEG: "Market segment",
    PARK: "Parking required",
    REP: "Repeat guest",
    Y: "Canceled flag",
    K: "Cluster",
    VALUE: "Booking value (€)",
    NIGHTS: "Total nights",
    PART: "Data split",
    YEAR: "Arrival year",
    MONTH: "Arrival month",
    DAY: "Arrival day",
    GROUP: "Lead time group",
    VALID: "Valid arrival date",
    USED: "Used in modeling",
    DUP: "Excluded duplicate",
    STATUS: "Booking status",
    "arrival": "Arrival date",
    "requests": "Request status",
    "prob": "Cancellation probability",
    "score": "Priority score (€)",
}
LEADS = ["0-7", "8-30", "31-90", "91-180", ">180"]
OUTCOME = ["Not Canceled", "Canceled"]
PROFILES = [
    "Frequent Requests",
    "Long Stays",
    "One Adult on Average",
    "Minimal Requests",
    "Early Bookers",
    "Family Bookings",
]
PROFILE_NOTES = [
    (
        "More requests than other profiles, usually booked online.",
        "Check that the team can meet the guest’s preferences.",
    ),
    (
        "The longest average stay across the six groups.",
        "Check the departure date as well as the arrival date. A change can release several nights.",
    ),
    (
        "Smaller parties and the largest corporate share.",
        "Check who manages changes before contacting a corporate traveler.",
    ),
    (
        "Very few requests across a large group of stays.",
        "Use a short confirmation message that lets guests update their preferences.",
    ),
    (
        "The longest interval between booking and arrival.",
        "Schedule a check-in ahead of arrival so staff have time to offer released rooms again.",
    ),
    (
        "More children and the highest average nightly price.",
        "Confirm sleeping arrangements and family requirements before arrival.",
    ),
]
STRATEGIES = {"Booking value": VALUE, "Probability": "prob", "Combined score": "score"}
WAYS = {
    "Termahal saja": "Booking value",
    "Peluang saja": "Probability",
    "Skor prioritas": "Combined score",
}
SPLITS = {"Split acak": "Random", "Urutan waktu": "Chronological"}
SCOL = [ORANGE, BLUE, TEAL]
PAGES = [
    "Home",
    "Explore Data",
    "Booking Profiles",
    "Risk Insights",
    "Prediction Lab",
    "Priority Simulator",
    "Model Performance",
    "About",
]
SLUGS = ["home", "explore", "profiles", "risk", "predict", "priority", "performance", "about"]
SHORT = [
    "Home",
    "Explore",
    "Profiles",
    "Risk Insights",
    "Prediction Lab",
    "Priorities",
    "Performance",
    "About",
]
SMALL = [
    "Data_Dictionary",
    "DQ_Log",
    "Ringkasan_Segmen",
    "Ringkasan_Lead",
    "Peringkat_Faktor",
    "Profil_Klaster",
    "Aturan_Apriori",
    "Metrik_Model",
    "Uji_Ketahanan",
    "Prioritas_Cara",
    "Prioritas_Bootstrap",
    "Prioritas_Skenario",
    "Daftar_Prioritas",
]


def esc(value):
    return escape(str(value), quote=True)


def en(v):
    return {
        "Lainnya": "Other",
        "Not_Canceled": "Not Canceled",
        "Ya": "Yes",
        "Tidak": "No",
        "latih": "Training",
        "uji": "Test",
        ">180": "Over 180",
    }.get(str(v), str(v).replace("Room_Type", "Room type"))


def display_value(field, v):
    if field in (REP, PARK, USED, DUP, VALID):
        return "Yes" if int(v) else "No"
    if field == MONTH:
        return calendar.month_name[int(v)]
    if field == GROUP:
        return en(v).replace("-", "–") + " days"
    if field == K:
        return f"{v} · {PROFILES[int(v)]}"
    return en(v)


def pct(v, d=1):
    return f"{v:.{d}%}" if pd.notna(v) else "—"


def eur(v, d=0):
    return f"€{v:,.{d}f}" if pd.notna(v) else "—"


def ratio(a, b):
    return a / b if b else np.nan


def require(ok):
    if not ok:
        raise ValueError("Workbook validation failed")


@st.cache_data(show_spinner=False, max_entries=2)
def summaries(version):
    # Small, precomputed outputs only. Never use the ranked excerpt as a population.
    with pd.ExcelFile(version[0], engine="openpyxl") as book:
        return {s: book.parse(s) for s in SMALL if s in book.sheet_names}


def sheet(name):
    if name not in TABLES:
        raise KeyError(name)
    return TABLES[name].copy()


def read_rows(path, names):
    try:
        return pd.read_excel(path, sheet_name=names, engine="calamine")
    except ImportError:
        return pd.read_excel(path, sheet_name=names, engine="openpyxl")


@st.cache_data(show_spinner=False, max_entries=2)
def population(version):
    df = read_rows(version[0], "Data_Lengkap_Penanda")
    require(df[ID].is_unique and df[Y].isin([0, 1]).all() and not df[FEATURES + [Y]].isna().any().any())
    require(
        np.array_equal(df[WE] + df[WD], df[NIGHTS]) and np.allclose(df[PRICE] * df[NIGHTS], df[VALUE])
    )
    require((df[STATUS].eq("Canceled").astype(int) == df[Y]).all())
    df["arrival"] = pd.to_datetime(dict(year=df[YEAR], month=df[MONTH], day=df[DAY]), errors="coerce")
    require(df["arrival"].notna().eq(df[VALID]).all())
    bands = pd.cut(df[L], [-1, 7, 30, 90, 180, 999], labels=LEADS)
    require((bands.astype(str) == df[GROUP]).all())
    df[GROUP] = bands
    df["requests"] = np.where(df[REQ].gt(0), "With requests", "No requests")
    return df


@st.cache_data(show_spinner=False, max_entries=2)
def model_rows(version):
    from sklearn.model_selection import train_test_split

    raw = read_rows(version[0], ["Data_Bersih", "Data_Pemodelan"])
    b, m = raw["Data_Bersih"], raw["Data_Pemodelan"]
    # There is no ID in Data_Pemodelan. Check every feature and the outcome before aligning IDs.
    keep = FEATURES + [Y]
    require(b[ID].is_unique and b[keep].equals(m[keep]) and not m.duplicated(keep).any())
    require(m[PART].isin(["latih", "uji"]).all() and not m.isna().any().any())
    require(np.allclose(b[PRICE] * (b[WE] + b[WD]), b[VALUE]))
    b[PART] = m[PART]
    # Restoring order matters for both bootstrap draws in RF and tied priority scores.
    tr, te = train_test_split(np.arange(len(m)), test_size=0.2, random_state=42, stratify=m[Y])
    require(m.iloc[tr][PART].eq("latih").all() and m.iloc[te][PART].eq("uji").all())
    return b, tr, te


def positive(model, x):
    idx = list(model.classes_).index(1)
    return model.predict_proba(x[FEATURES])[:, idx]


def cutoff():
    return float(sheet("Metrik_Model").set_index("Model").loc["Random Forest", "Threshold"])


def scores(t, threshold):
    y = t[Y].to_numpy() == 1
    pred = t.prob.to_numpy() >= threshold
    tn, fp, fn, tp = np.bincount(2 * y.astype(int) + pred.astype(int), minlength=4).tolist()
    return dict(
        TN=tn,
        FP=fp,
        FN=fn,
        TP=tp,
        Accuracy=ratio(tn + tp, len(y)),
        Precision=ratio(tp, tp + fp),
        Recall=ratio(tp, tp + fn),
        F1=ratio(2 * tp, 2 * tp + fp + fn),
    )


@st.cache_resource(
    show_spinner="Preparing the 200-tree forest and checking the test split…", max_entries=1
)
def forest(version):
    from sklearn.compose import ColumnTransformer
    from sklearn.ensemble import RandomForestClassifier
    from sklearn.preprocessing import StandardScaler, OneHotEncoder
    from sklearn.pipeline import Pipeline
    from sklearn.metrics import average_precision_score, brier_score_loss, roc_auc_score

    b, tr, te = model_rows(version)
    prep = ColumnTransformer(
        [
            ("num", StandardScaler(), NUM),
            ("cat", OneHotEncoder(drop="first", handle_unknown="ignore"), CAT),
        ]
    )
    # Notebook 7.1–7.5. No sampler, no class weights and no isotonic transform.
    rf = RandomForestClassifier(
        random_state=42, n_jobs=1, class_weight=None, n_estimators=200, max_depth=20, min_samples_leaf=3
    )
    pipeline = Pipeline([("preprocessing", prep), ("model", rf)])
    train = b.iloc[tr]
    pipeline.fit(train[FEATURES], train[Y])
    t = b.iloc[te].copy().reset_index(drop=True)
    t["prob"] = positive(pipeline, t)
    t[VALUE] = t[PRICE] * t[NIGHTS]
    t["score"] = t.prob * t[VALUE]
    require(t.prob.between(0, 1).all() and t[ID].is_unique)
    metrics = scores(t, cutoff())
    metrics.update(
        {
            "ROC-AUC": roc_auc_score(t[Y], t.prob),
            "PR-AUC": average_precision_score(t[Y], t.prob),
            "Brier": brier_score_loss(t[Y], t.prob),
        }
    )
    ref = sheet("Metrik_Model").set_index("Model").loc["Random Forest"]
    checks = {"Test metrics": all(abs(metrics[k] - ref[k]) <= 0.000051 for k in metrics if k in ref)}
    if "Uji_Ketahanan" in TABLES:
        ref = sheet("Uji_Ketahanan").iloc[0]
        checks["Confusion counts"] = all(metrics[k] == ref[k] for k in ["TP", "FP", "TN", "FN"])
    if "Daftar_Prioritas" in TABLES:
        r = sheet("Daftar_Prioritas").sort_values("peringkat").reset_index(drop=True)
        g = t.sort_values("score", ascending=False, kind="stable").head(len(r)).reset_index(drop=True)
        checks["Ranked excerpt"] = (
            g[ID].equals(r[ID])
            and np.allclose(g.prob, r.peluang_batal, rtol=0, atol=0.000051)
            and np.allclose(g.score, r.skor_prioritas, rtol=0, atol=0.000051)
        )
    if "Prioritas_Cara" in TABLES:
        ref = sheet("Prioritas_Cara")
        tests = []
        for _, row in ref[ref.Skenario == "Split acak"].iterrows():
            n = int(len(t) * (float(row.Kapasitas.rstrip("%")) / 100))
            calc = compare_strategies(t, n, 0)[0].loc[WAYS[row.Cara]]
            tests.append(
                n == row.Dihubungi
                and abs(calc["Case coverage"] * 100 - row["Batal tertangkap (%)"]) < 0.051
                and abs(calc["Value coverage"] * 100 - row["Nilai batal terjangkau (%)"]) < 0.051
            )
        checks["Priority coverage"] = bool(tests) and all(tests)
    return pipeline, t, metrics, checks


def get_model():
    try:
        bundle = forest(VERSION)
    except Exception:
        LOG.exception("Unable to reproduce classifier")
        st.warning(
            "Live predictions are unavailable. Check the two modeling sheets, their original row order, the model results sheet and the pinned dependencies. The research summaries remain separate."
        )
        return None
    failed = [k for k, v in bundle[3].items() if not v]
    if failed:
        st.warning(
            "The rebuilt forest differs from the export on these checks — "
            + ", ".join(failed)
            + ". Interactive results use the rebuild. Check the workbook and installed versions before use."
        )
    return bundle


def profile_distances(df, parameters):
    scaler, centers, modes, gamma = parameters
    z = scaler.transform(df[CN])
    cat = df[CC].astype(str).to_numpy()
    return np.column_stack(
        [
            ((z - mu) ** 2).sum(axis=1) + gamma * (cat != mode).sum(axis=1)
            for mu, mode in zip(centers, modes)
        ]
    )


@st.cache_resource(show_spinner=False, max_entries=1)
def recover_profiles(version):
    """Recover the converged K-Prototypes solution from full, unrounded memberships.
    Nearest prototype uses the exact mixed distance from notebook 5.1, in original ID order.
    """
    from sklearn.preprocessing import StandardScaler

    df = population(version)
    require(sorted(df[K].unique()) == list(range(6)))
    scaler = StandardScaler().fit(df[CN])
    z = scaler.transform(df[CN])
    centers = pd.DataFrame(z).groupby(df[K], sort=True).mean().to_numpy()
    modes = df[CC].astype(str).groupby(df[K], sort=True).agg(lambda x: x.mode().iat[0]).to_numpy()
    params = scaler, centers, modes, 0.5 * z.std(axis=0).mean()
    dist = profile_distances(df, params)
    require(
        np.array_equal(dist.argmin(axis=1), df[K]) and round(float(dist.min(axis=1).sum()), 1) == 118590.6
    )
    if "Profil_Klaster" in TABLES:
        require(np.array_equal(np.bincount(df[K]), sheet("Profil_Klaster").sort_values(K).Jumlah))
    return params


def compare_strategies(t, n, retention):
    totals = t[Y].sum(), (t[Y] * t[VALUE]).sum()
    rows, orders = [], {}
    for strategy, key in STRATEGIES.items():
        order = t.sort_values(key, ascending=False, kind="stable")
        orders[strategy] = order
        h = order.head(n)
        count = int(h[Y].sum())
        reached = float((h[Y] * h[VALUE]).sum())
        rows.append(
            {
                "Strategy": strategy,
                "Contacts": len(h),
                "Cancellations": count,
                "Case coverage": ratio(count, totals[0]),
                "Value coverage": ratio(reached, totals[1]),
                "Observed (€)": reached,
                "Expected (€)": h.score.sum(),
                "Hypothetical (€)": reached * retention,
            }
        )
    return pd.DataFrame(rows).set_index("Strategy"), orders


def transactions(df):
    # The first two EDA bands are intentionally combined in notebook 6.1.
    return pd.DataFrame(
        {
            "Channel": df[SEG],
            "Meal plan": df[MEAL].map(en),
            "Room": df[ROOM].map(en),
            "Parking": np.where(df[PARK] == 1, "Parking", "No parking"),
            "Requests": np.where(df[REQ] > 0, "With requests", "No requests"),
            "Lead time": pd.cut(
                df[L],
                [-1, 30, 90, 180, 999],
                labels=["0–30 days", "31–90 days", "91–180 days", "Over 180 days"],
            ),
            "Children": np.where(df[C] > 0, "With children", "No children"),
            "Weekend": np.where(df[WE] > 0, "Weekend stay", "No weekend stay"),
            "Outcome": df[STATUS].map(en),
        }
    )


@st.cache_data(show_spinner="Checking booking combinations…", max_entries=1)
def mine_rules(version):
    """Level-wise Apriori with bit-set intersections instead of a large dense candidate tensor."""
    df = population(version)
    tx = transactions(df)
    labels, groups, masks = [], [], []
    for col in tx:
        for val in sorted(tx[col].unique()):
            groups.append(col)
            labels.append(str(val) if val != "Other" else f"Other {col.lower()}")
            masks.append(int.from_bytes(np.packbits((tx[col] == val).to_numpy()).tobytes(), "little"))
    target = labels.index("Canceled")
    n = len(tx)
    min_count = int(np.ceil(n * 0.01))
    freq = {(i,): m for i, m in enumerate(masks) if m.bit_count() >= min_count}
    total = len(freq)
    rows = []
    for length in (2, 3, 4):
        nxt = {}
        for items, bits in freq.items():
            for j in range(items[-1] + 1, len(masks)):
                if any(groups[i] == groups[j] for i in items):
                    continue
                cand = items + (j,)
                if not all(sub in freq for sub in combinations(cand, length - 1)):
                    continue
                joint = bits & masks[j]
                k = joint.bit_count()
                if k < min_count:
                    continue
                nxt[cand] = joint
                if j == target:
                    confidence = k / bits.bit_count()
                    lift = confidence / df[Y].mean()
                    if confidence >= 0.5 and lift > 1:
                        rows.append(
                            (
                                " + ".join(labels[i] for i in items),
                                k / n,
                                confidence,
                                lift,
                                bits.bit_count(),
                                k,
                            )
                        )
        total += len(nxt)
        freq = nxt
    data = pd.DataFrame(
        rows, columns=["Conditions", "Support", "Confidence", "Lift", "Matches", "Canceled"]
    )
    data = data.sort_values(["Lift", "Support"], ascending=False).reset_index(drop=True)
    # Match the export's shortlist by conditions, not rounded numerical order.
    lookup = {
        "lead": {
            "0-30": "0–30 days",
            "31-90": "31–90 days",
            "91-180": "91–180 days",
            ">180": "Over 180 days",
        },
        "request": {"ada": "With requests", "nol": "No requests"},
        "akhirpekan": {"ya": "Weekend stay", "tidak": "No weekend stay"},
        "anak": {"ada": "With children", "tidak": "No children"},
        "parkir": {"ya": "Parking", "tidak": "No parking"},
    }
    data["Shortlist"] = 0
    if "Aturan_Apriori" in TABLES:
        for r in sheet("Aturan_Apriori").itertuples():
            cond = set()
            for token in r.kombinasi_kondisi.split(" + "):
                key, val = token.split("=", 1)
                cond.add(lookup.get(key, {}).get(val, en(val)))
            ix = data.Conditions.map(lambda s, conditions=cond: set(s.split(" + ")) == conditions)
            if ix.sum() == 1 and np.allclose(
                data.loc[ix, ["Support", "Confidence", "Lift"]].iloc[0],
                [r.support, r.confidence, r.lift],
                rtol=0,
                atol=0.000051,
            ):
                data.loc[ix, "Shortlist"] = int(r.peringkat)
    return total, data


# Visual system. All graphics are inline. Only native Streamlit links and controls handle input.
CSS = """
<style>
:root{--navy:#091b38;--blue:#006dda;--ink:#0c1b36;--secondary:#455e77;--edge:#dcecf9;--paper:#fff;--canvas:#f1f8ff;--mist:#e2f2ff;--sea:#078255;--shadow:0 5px 20px #3582bb0b;--face:Inter,"Source Sans 3","Segoe UI",Arial,sans-serif}
.stApp,[data-testid="stHeader"]{background:var(--canvas);color:var(--ink)}
[data-testid="stMainBlockContainer"]{max-width:1510px;padding:3.8rem clamp(1rem,4vw,4rem) 2rem;margin:auto}
[data-testid="stMain"] :is(h1,h2,h3,h4,p,label,li){font-family:var(--face)}
[data-testid="stMain"] :is(h1,h2,h3,h4){letter-spacing:-.033em;line-height:1.15;color:var(--ink);font-weight:750}
[data-testid="stMain"] h1{font-size:clamp(29px,3vw,38px);margin:.2em 0;padding:0}
[data-testid="stMain"] h2{font-size:clamp(22px,2vw,27px);margin:10px 0 0;padding:.25em 0}
[data-testid="stMain"] h3{font-size:19px;padding:.15em 0}
[data-testid="stMain"] p{line-height:1.55}
[data-testid="stCaptionContainer"] p{color:var(--secondary);font-size:14px}
[data-testid="stMain"] [data-testid="stHtml"]{width:100%;font-family:var(--face)}
[data-testid="stMain"] [data-testid="stHtml"] *{box-sizing:border-box}
[data-testid="stMain"] [data-testid="stHtml"] a{color:var(--blue)}
[data-testid="stMain"] [data-testid="stForm"],[data-testid="stMain"] [data-testid="stExpander"] details,
div[class*="st-key-tile_"],.st-key-navigation,div[class*="st-key-pane_"]{background:var(--paper);border:1px solid var(--edge);border-radius:20px;box-shadow:var(--shadow)}
[data-testid="stMain"] [data-testid="stForm"],div[class*="st-key-pane_"]{padding:clamp(14px,1.7vw,25px)}
[data-testid="stExpander"] summary{font-weight:600;padding:.8em}
[data-testid="stMain"] [data-testid="stBaseButton-primary"],[data-testid="stMain"] [data-testid="stBaseButton-primaryFormSubmit"]{background:#006dda;color:white;border-color:#006dda}
[data-testid="stMain"] button:not([role="tab"]){border-radius:11px}
[data-testid="stMain"] button p{font-weight:600;line-height:1.25}
.st-key-navigation{padding:11px 17px;align-items:center!important;justify-content:space-between!important;gap:8px!important}
.brand{display:flex;align-items:center;gap:10px;font-size:24px;font-weight:820;letter-spacing:-1px;line-height:1.05;white-space:nowrap;color:var(--ink)}
.brand b{color:var(--blue)}.brand small{display:block;letter-spacing:.02em;font-size:12px;color:var(--secondary);font-weight:520;margin-top:3px}
.st-key-desktopNav{gap:3px!important;align-items:center!important}
.st-key-mobileNav{display:none!important}
[data-testid="stMain"] [data-testid="stPageLink"] a{font-family:var(--face);border-radius:11px;min-height:40px;transition:background .18s ease,color .18s ease;display:flex;align-items:center;padding:8px 12px;text-decoration:none;color:var(--ink)}
[data-testid="stMain"] [data-testid="stPageLink"] p{font-weight:650;font-size:15px;line-height:1.3}
[data-testid="stMain"] .st-key-desktopNav a{white-space:nowrap;padding:9px clamp(7px,.86vw,15px)}
[data-testid="stMain"] [data-testid="stPageLink"] a:hover{background:var(--mist);color:var(--blue)}
[data-testid="stMain"] .st-key-now a{background:#006dda;color:white;box-shadow:0 3px 8px #007eee28}
.st-key-hero{position:relative;isolation:isolate;overflow:hidden;border-radius:27px;background:radial-gradient(ellipse at 86% 67%,#e9fbff 0%,#a3e1ff 26%,transparent 55%),linear-gradient(117deg,#d6efff 2%,#96d6ff 51%,#69c1fc 100%);padding:clamp(26px,3.25vw,54px);box-shadow:0 12px 35px #429bce1a;gap:20px!important;justify-content:center;min-height:clamp(360px,29vw,435px)}
.heroArt{position:absolute;bottom:0;right:0;height:100%;width:57%;z-index:-1;pointer-events:none;display:flex;align-items:end;justify-content:flex-end}
.heroArt img{display:block;width:100%;height:100%}
.st-key-hero [data-testid="stHtml"],.st-key-hero [data-testid="stElementContainer"]:has(.heroCopy){position:static!important}
.heroCopy{width:48%;max-width:655px;color:#091b38}
.heroCopy .badge{display:inline-flex;align-items:center;gap:8px;border-radius:30px;padding:7px 13px;background:#ffffffaa;border:1px solid #ffffffd9;font-size:14px;font-weight:600;letter-spacing:.01em;color:#14487b}
[data-testid="stMain"] .heroCopy h1{font-size:clamp(40px,3.96vw,57px);line-height:1.055;font-weight:800;letter-spacing:-.045em;color:#091b38;text-wrap:balance;margin:18px 0 14px}
.heroCopy em{color:#005bbe;font-style:normal}
[data-testid="stMain"] .heroCopy p{font-size:clamp(16px,1.21vw,18px);color:#1a3956;line-height:1.5;max-width:485px;margin:0;text-wrap:pretty}
.st-key-actions{gap:9px!important;max-width:52%}
[data-testid="stMain"] .st-key-actions [data-testid="stPageLink"] a{padding:12px 17px;border:1px solid #ffffffd4;color:#044b8e;background:#ffffffbf;border-radius:12px}
[data-testid="stMain"] .st-key-actions [data-testid="stElementContainer"]:first-child a{background:#006dda;color:#ffffff;border-color:transparent}
[data-testid="stMain"] .st-key-actions [data-testid="stPageLink"] a:hover{background:white;color:#0053b6}
.kpis{display:grid;gap:14px;grid-template-columns:repeat(var(--n),minmax(0,1fr))}
.kpi{padding:clamp(16px,1.5vw,23px);background:var(--paper);border:1px solid var(--edge);border-radius:20px;box-shadow:var(--shadow);position:relative;overflow:hidden;min-width:0}
.khead{display:flex;gap:10px;align-items:center;font-size:15px;font-weight:620;line-height:1.18;color:var(--ink)}
.glyph{border-radius:13px;display:grid;place-items:center;flex:0 0 39px;width:39px;height:39px}
.kvalue{font-size:clamp(26px,2.57vw,38px);font-weight:780;letter-spacing:-.04em;line-height:1.12;margin:13px 0 6px;font-variant-numeric:tabular-nums;color:var(--ink);overflow-wrap:anywhere}
.kfoot{font-size:14px;line-height:1.35;color:var(--secondary)}
.eyebrow{font-size:12px;font-weight:780;letter-spacing:.095em;color:var(--blue);text-transform:uppercase;display:flex;gap:8px;align-items:center}
.eyebrow:before{content:"";display:inline-block;height:8px;width:8px;border-radius:50%;background:#32bf83}
.heading{margin:15px 0 6px}.heading div:last-child{font-size:16px;color:var(--secondary);line-height:1.55;max-width:860px}
div[class*="st-key-tile_"]{padding:0 0 11px;overflow:hidden;transition:transform .2s,box-shadow .2s;gap:6px}
div[class*="st-key-tile_"]:hover{transform:translateY(-3px);box-shadow:0 12px 28px #007eee14}
div[class*="st-key-tile_"] [data-testid="stPageLink"]{padding:0 10px}
[data-testid="stMain"] div[class*="st-key-tile_"] [data-testid="stPageLink"] a{color:var(--blue);justify-content:space-between}
.mini{object-fit:cover;width:100%;height:135px;display:block}
.tilebody{padding:18px 22px 0;color:var(--secondary);font-size:15px;line-height:1.5;min-height:125px}
.tilebody strong{display:block;color:var(--ink);font-size:20px;line-height:1.17;margin-bottom:7px;letter-spacing:-.032em}
.note{border-radius:14px;background:var(--mist);padding:16px 19px;color:var(--ink);font-size:16px;line-height:1.55;border-left:4px solid var(--blue)}
.note b{color:var(--blue)}.note.teal{border-color:#32bf83}.note.teal b{color:var(--sea)}
.journey{display:grid;grid-template-columns:repeat(var(--n),minmax(0,1fr));gap:8px;counter-reset:steps}
.journey div{padding:14px;background:var(--mist);border-radius:14px;display:flex;align-items:center;gap:9px;font-weight:650;font-size:15px;line-height:1.25}
.journey div:before{counter-increment:steps;content:counter(steps,decimal-leading-zero);color:var(--blue);font-size:14px;font-weight:800}
.focus{border-radius:22px;background:linear-gradient(110deg,#e5f5ff,#c8ebff);color:#193451;padding:clamp(21px,2.5vw,36px);font-size:16px;line-height:1.52}
.focus strong{font-size:clamp(23px,2.3vw,34px);line-height:1.16;letter-spacing:-.035em;display:block;margin:10px 0;color:#091b38}
.focus small{font-size:13px;letter-spacing:.08em;color:#07538e;font-weight:750;text-transform:uppercase}
.focus b{color:#0054af}
.details{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;margin-top:16px}
.details div{line-height:1.3;color:var(--secondary);font-size:14px}.details b{display:block;font-size:20px;letter-spacing:-.02em;color:var(--ink)}
.meter{position:relative;height:12px;border-radius:15px;background:var(--edge);margin:14px 0}
.meter i{display:block;background:var(--blue);height:100%;border-radius:15px;animation:grow .65s ease-out;transform-origin:left}
.meter span{position:absolute;top:-5px;height:22px;border-left:3px solid var(--ink)}
.foot{margin:16px 0;border-top:1px solid var(--edge);padding:20px 0;color:var(--secondary);font-size:14px;line-height:1.55}
.fly{animation:glide 9s ease-in-out infinite alternate}.drift{animation:drift 16s ease-in-out infinite alternate}
.bob{animation:bob 5s ease-in-out infinite}.glow{animation:light 7s ease-in-out infinite alternate}
@keyframes glide{from{transform:translate(-10px,6px) rotate(1deg)}to{transform:translate(30px,-11px) rotate(3deg)}}
@keyframes drift{to{transform:translateX(21px)}}@keyframes bob{50%{transform:translateY(-7px)}}
@keyframes light{0%,25%{opacity:.05}100%{opacity:1}}@keyframes grow{from{transform:scaleX(.1)}}
@media(prefers-reduced-motion:reduce){.stApp *{animation:none!important;transition:none!important}div[class*="st-key-tile_"]:hover{transform:none}}
@media(max-width:1180px){.st-key-desktopNav{display:none!important}.st-key-mobileNav{display:flex!important;width:min(230px,45%)!important}.heroCopy{width:51%}.heroArt{width:53%}.tilebody{min-height:142px}.khead{font-size:14px}.kpis{gap:10px}.st-key-actions{max-width:59%}}
@media(max-width:960px){.kpis{grid-template-columns:repeat(2,minmax(0,1fr))}.journey{grid-template-columns:repeat(2,minmax(0,1fr))}.st-key-hero{padding:26px}.heroArt{width:50%}.heroCopy{width:53%}.tilebody{padding:14px 14px 0;min-height:155px}.mini{height:110px}.heroCopy h1{font-size:37px!important}.st-key-actions{max-width:56%}}
@media(max-width:780px){[data-testid="stMainBlockContainer"]{padding:3.65rem 14px 1rem}.st-key-hero{padding:25px 22px 0;gap:14px!important}.heroCopy{width:100%;max-width:none}.heroArt{position:relative;width:calc(100% + 44px);height:auto;margin:0 -22px;z-index:0}.heroArt img{height:auto;max-height:285px}.st-key-hero [data-testid="stElementContainer"]:has(.heroArt){order:5;width:100%}.st-key-actions{max-width:100%}.tilebody{min-height:0}.mini{height:134px}.brand{font-size:20px;gap:6px}.brand small{display:none}.brand img{width:31px}.st-key-navigation{padding:7px 10px;border-radius:15px}.st-key-mobileNav{width:46%!important}.kpi{padding:14px}.kvalue{font-size:clamp(21px,5.9vw,28px)}.kfoot{font-size:13px}.khead{font-size:14px;flex-wrap:wrap;gap:7px}.glyph{width:31px;height:31px;flex-basis:31px;border-radius:10px}.glyph img{width:19px}.journey div{font-size:14px;padding:10px}.st-key-actions [data-testid="stPageLink"] a{padding:10px 12px!important}.st-key-actions [data-testid="stPageLink"] p{font-size:14px!important}}
@media(max-width:460px){.khead{display:grid;grid-template-rows:31px minmax(34px,auto)}.kvalue{margin-top:8px}.brand{font-size:18px}.heroCopy h1{font-size:34px!important}.kpis{gap:8px}.kpi{padding:12px}.st-key-hero{padding-top:21px}.st-key-actions{gap:6px!important}}
@media(max-width:350px){.kpis,.journey{grid-template-columns:1fr}.brand img{display:none}}
[data-testid="stMain"] .st-key-now a p{color:#fff}
[data-testid="stMain"] [data-testid="stPageLink"] a p{color:inherit}
[data-testid="stMain"] .st-key-now a:hover p{color:var(--blue)}
.st-key-desktopNav{margin-left:auto}
.st-key-navigation:has(.st-key-desktopNav)>div:has(>.st-key-mobileNav){display:none!important}
@media(max-width:1180px){
.st-key-navigation:has(.st-key-desktopNav)>div:has(>.st-key-mobileNav){display:flex!important}
.st-key-navigation>div:has(>.st-key-desktopNav){display:none!important}
.st-key-mobileNav{width:100%!important}
}
@media(max-width:780px){.st-key-navigation{flex-wrap:nowrap!important}.st-key-navigation>div:has(>.st-key-mobileNav){max-width:53%}.st-key-actions{row-gap:9px!important}}
[data-testid="stMain"] :is(.st-key-now,.st-key-actions) [data-testid="stPageLink"] a *{color:inherit!important}
[data-testid="stMain"] [data-testid="stCaptionContainer"] *{color:var(--secondary)!important}
@media(min-width:781px){
.st-key-hero [data-testid="stElementContainer"]:has(.heroArt){position:absolute!important;inset:0;pointer-events:none;z-index:-1}
.st-key-hero .heroArt{z-index:0}
}
@media(max-width:570px){.st-key-actions div[data-testid="stElementContainer"]:last-child{display:none}}
[data-testid="stMain"] [data-testid="stCaptionContainer"]{opacity:1!important}
[data-testid="stMain"] button[data-variant="segmented_control"]{background:var(--paper);color:var(--ink);border-color:var(--edge);padding:7px 15px}
[data-testid="stMain"] button[data-variant="segmented_control"][aria-checked="true"]{background:#006dda!important;color:white!important;border-color:#006dda!important}
[data-testid="stMain"] button[data-variant="segmented_control"] *{color:inherit!important}
[data-testid="stMain"] [data-testid="stSliderThumbValue"] p{color:var(--blue)!important}
[data-testid="stSlider"] [data-orientation="horizontal"]>[data-rac][data-orientation="horizontal"]>div:first-child{background:var(--edge)}
[data-testid="stSlider"] [data-rac]:has(>[data-testid="stSliderThumbValue"]){background:#006dda!important;border-color:#006dda!important}
[data-testid="stRadioOption"][data-selected="true"]>div>div:first-child{background:#006dda!important;border-color:#006dda!important}
[data-testid="stRadioOption"][data-selected="true"]>div>div:first-child>div{background:#fff!important}
[data-testid="stMain"] [data-testid="stPlotlyChart"]{min-width:0}
@media(min-width:781px){
div[class*="st-key-pane_profile"] [data-testid="stCaptionContainer"]{min-height:46px}
div[class*="st-key-pane_finding"] [data-testid="stMarkdownContainer"]>p{min-height:80px}
div[class*="st-key-pane_finding"] [data-testid="stPageLink"] p{min-height:0}
div[class*="st-key-pane_profile"] [data-testid="stHeading"]{min-height:35px}
div[class*="st-key-pane_profile"] [data-testid="stExpander"]{margin-top:auto}
}
@media(min-width:781px) and (max-width:1050px){.tilebody{min-height:174px}.tilebody strong{font-size:18px}.st-key-actions{max-width:51%}.st-key-actions [data-testid="stPageLink"] a{padding:10px 13px!important}}
@media(max-width:460px){[data-testid="stMain"] button[data-variant="segmented_control"]{padding:8px 11px}}
</style>
"""
DARK = """<style>:root{--canvas:#0d2034;--paper:#142e47;--ink:#f2faff;--secondary:#c8e2f4;--edge:#345773;--mist:#1a3b59;--blue:#7dccff;--sea:#85e9b5}</style>"""


def art(html, width="stretch"):
    # Encapsulate SVGs as data URIs so their gradients, transforms and keyframes
    # survive HTML sanitation without scripts or requests to other servers.
    def embed(match):
        src = match.group()
        size = re.search(r'width="(\d+)" height="(\d+)"', src.split(">")[0])
        attrs = f'width="{size[1]}" height="{size[2]}"' if size else ""
        if 'class="mini"' in src:
            attrs += ' class="mini"'
        label = re.search(r'aria-label="([^"]*)"', src)
        desc = esc(label[1]) if label else ""
        motion = (
            CSS[CSS.index(".fly{") : CSS.index("@media(prefers")]
            + """@media(prefers-reduced-motion:reduce){*{animation:none!important}}"""
        )
        src = src.replace("<svg ", '<svg xmlns="http://www.w3.org/2000/svg" ', 1)
        if 'class="fly"' in src:
            src = src.replace("</svg>", "<style>" + motion + "</style></svg>")
        raw = base64.b64encode(src.encode()).decode()
        return f'<img {attrs} alt="{desc}" src="data:image/svg+xml;base64,{raw}">'

    st.html(re.sub(r"<svg\b.*?</svg>", embed, html, flags=re.S), width=width)


def icon(name, color="currentColor", size=22):
    paths = {
        "calendar": '<rect x="3" y="5" width="18" height="16" rx="3"/><path d="M7 3v5m10-5v5M3 11h18M8 15h2m4 0h2m-8 3h2"/>',
        "cancel": '<circle cx="12" cy="12" r="9"/><path d="m9 9 6 6m0-6-6 6"/>',
        "rate": '<path d="M5 19 19 5"/><circle cx="7" cy="7" r="2.7"/><circle cx="17" cy="17" r="2.7"/>',
        "money": '<path d="M19 6a7.5 9 0 1 0 0 12M4 10h12m-12 4h10"/>',
        "night": '<path d="M21 14A9.2 9.2 0 0 1 10 3 9 9 0 1 0 21 14ZM17 2v6m-3-3h6"/>',
        "clock": '<circle cx="12" cy="12" r="9"/><path d="M12 6v6l4 2"/>',
        "bell": '<path d="M2 19h20M3 16a9 9 0 0 1 18 0ZM10 4h4m-2 0v3"/>',
        "people": '<circle cx="9" cy="8" r="4"/><path d="M2 20v-2a7 6 0 0 1 14 0v2M16 4a4 4 0 0 1 0 8m3 2q4 2 3 6"/>',
        "key": '<circle cx="7" cy="15" r="5"/><path d="M11 12 20 3l2 2m-6 2 2 2"/>',
        "list": '<rect x="4" y="3" width="16" height="18" rx="3"/><path d="M8 8h8m-8 4h8m-8 4h4"/>',
        "check": '<circle cx="12" cy="12" r="9"/><path d="m7 12 3 3 7-7"/>',
        "bed": '<path d="M2 5v15m0-4h20v4m0-4v-4a3 3 0 0 0-3-3h-8v7M3 13h8"/><circle cx="7" cy="10" r="2"/>',
        "bars": '<path d="M3 20h18M6 16v-5m6 5V3m6 13V7"/>',
    }
    return f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{paths.get(name, paths["bars"])}</svg>'


LOGO = """<div class="brand"><svg viewBox="0 0 44 44" width="42" height="42" aria-hidden="true"><rect width="44" height="44" rx="13" fill="#006dda"/><path d="M8 34V16l11-6v24M22 34V6l13 6v22" fill="#fff"/><path d="M12 19h3m-3 5h3m11-9h4m-4 5h4" stroke="#006dda" stroke-width="2.5"/><circle cx="30" cy="31" r="9" fill="#32bf83" stroke="#006dda" stroke-width="2"/><path d="m26 31 3 3 5-6" fill="none" stroke="white" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/></svg><div>Stay<b>Insight</b><small>Reservation analytics</small></div></div>"""


def palm(x, y, s, flip=1):
    leaves = ""
    for i, (a, k) in enumerate(
        [(-72, 0.85), (-39, 0.97), (6, 1), (43, 0.97), (82, 0.85), (113, 0.64), (-109, 0.68)]
    ):
        shade = ["#32bf83", "#4ddda0", "#89E7BB", "#42cf8e", "#079A8D", "#078255", "#148369"][i]
        leaves += f'<path transform="rotate({a}) scale({k})" d="M0 0 Q-19-43 2-69 Q0-55 8-51 L6-47 L12-48 L13-41 L9-39 L15-38 Q21-19 0 0" fill="{shade}"/>'
    return f'<g transform="translate({x} {y}) scale({s * flip} {s})"><path d="M-7 0Q7-62-9-120L-4-120Q14-64 7 0" fill="#09325A"/><g transform="translate(-6 -115)">{leaves}<circle r="6" fill="#238a69"/></g></g>'


def suitcase(x, y, s, angle=0):
    return f"""<g transform="translate({x} {y}) scale({s}) rotate({angle})">
    <path d="M-14-24v-43q0-4 5-4H9q5 0 5 4v43" stroke="#16315b" stroke-width="5" fill="none"/>
    <path d="M-10-71H10" stroke="#ffde8a" stroke-width="6" stroke-linecap="round"/>
    <path d="M-21 33v10m43-10v10" stroke="#102348" stroke-width="9" stroke-linecap="round"/>
    <rect x="-33" y="-40" width="70" height="79" rx="13" fill="#c94237"/>
    <rect x="-35" y="-40" width="62" height="77" rx="12" fill="#ff9140"/>
    <rect x="-32" y="-37" width="55" height="68" rx="10" fill="#ffb442"/>
    <path d="M-21-26v46M-5-26v46M11-26v46" stroke="#f68530" stroke-width="5" stroke-linecap="round"/>
    <g transform="translate(19 -25) rotate(23)"><rect x="-9" y="-12" width="18" height="24" rx="4" fill="#faffff"/><circle cy="-6" r="2" fill="#173867"/><path d="M-5 1H5M-5 5H2" stroke="#389ae3" stroke-width="2"/></g></g>"""


def hero_scene():
    # A stepped modernist facade with a glass lobby, projecting balconies and rooftop sign.
    skyline = "".join(
        f'<rect x="{x}" y="{340 - h}" width="{w}" height="{h}" rx="4"/>'
        for x, h, w in [
            (24, 41, 48),
            (74, 72, 25),
            (99, 49, 24),
            (121, 119, 24),
            (146, 89, 26),
            (166, 62, 44),
            (588, 94, 35),
            (623, 55, 41),
            (663, 135, 29),
            (691, 110, 48),
            (737, 74, 30),
        ]
    )
    blocks = ""
    for bx, by, cols, rows in [(186, 196, 3, 3), (446, 164, 4, 4), (294, 108, 4, 5)]:
        w = cols * 40 + 20
        blocks += f'<g transform="translate({bx} {by})"><path d="M{w} 0l28 14v{354 - by - 14}h-28" fill="#83bfeb"/><rect width="{w}" height="{354 - by}" rx="3" fill="url(#ivory)"/><path d="M-5 0H{w + 4}" stroke="#fff" stroke-width="10"/>'
        for row in range(rows):
            top = row * 35 + 15
            for col in range(cols):
                left = col * 40 + 16
                blocks += f'<rect x="{left}" y="{top}" width="28" height="26" rx="2" fill="url(#glass)"/>'
                if (row + col * 2 + cols) % 4 == 0 or (col == 2 and row == 2):
                    blocks += f'<rect class="glow" style="animation-delay:-{row + col}s" x="{left}" y="{top}" width="28" height="26" fill="#ffcd69"/>'
                blocks += f'<path d="M{left + 14} {top}v26" stroke="#e9f8ff" stroke-width="2"/>'
            blocks += f'<path d="M4 {top + 26}h{w - 8}" stroke="#b2daf5" stroke-width="5"/><path d="M3 {top + 23}h{w - 6}" stroke="white" stroke-width="5"/>'
        blocks += "</g>"
    reflected = "".join(
        f'<path d="M{x} {y}h{w}" stroke="{c}" opacity=".6" stroke-width="3" stroke-linecap="round"/>'
        for x, y, w, c in [
            (50, 374, 51, "#52E8F5"),
            (135, 397, 69, "#c3faff"),
            (202, 412, 111, "#29bde5"),
            (104, 417, 18, "#fff"),
            (289, 385, 168, "#8be9ff"),
            (388, 395, 116, "#ffda8e"),
            (320, 402, 49, "#fff"),
            (490, 415, 80, "#5bd8fd"),
            (697, 411, 46, "#fff"),
        ]
    )
    return f"""<div class="heroArt"><svg viewBox="0 0 760 426" preserveAspectRatio="xMaxYMax meet" role="img" aria-label="An illuminated hotel by the water, with palms, a rolling suitcase and a floating booking confirmation">
    <defs>
    <linearGradient id="ivory" x2=".6" y2="1"><stop stop-color="#fffdf2"/><stop offset=".55" stop-color="#fff6df"/><stop offset="1" stop-color="#ffcc84"/></linearGradient>
    <linearGradient id="glass" x1="0" x2="1" y2="1"><stop stop-color="#125587"/><stop offset="1" stop-color="#54b8f3"/></linearGradient>
    <linearGradient id="sun" x2="0" y2="1"><stop stop-color="#fffad9"/><stop offset="1" stop-color="#ffbd55"/></linearGradient>
    <linearGradient id="sea"><stop stop-color="#75c9fa" stop-opacity="0"/><stop offset=".42" stop-color="#58c9fb"/><stop offset="1" stop-color="#76e6fa"/></linearGradient>
    <linearGradient id="rock"><stop stop-color="#49a8e3" stop-opacity="0"/><stop offset=".26" stop-color="#1b99cc"/><stop offset="1" stop-color="#2577ac"/></linearGradient>
    </defs>
    <circle cx="551" cy="192" r="168" fill="#fff" opacity=".05"/><circle cx="551" cy="192" r="139" fill="#fff" opacity=".09"/><circle cx="551" cy="192" r="111" fill="url(#sun)"/>
    <g fill="#fff" opacity=".65" class="drift"><path d="M92 159q0-14 24-13q20-36 54-8q23-8 31 8q18 0 20 13Z"/><path d="M541 114q5-11 25-9q13-25 41-8q25-3 35 17Z"/><path d="M647 64q4-11 19-9q20-26 38 0q19-4 25 9Z"/></g>
    <path d="M35 112Q133 5 279 75T510 35" fill="none" stroke="#368dd1" stroke-width="2.6" stroke-linecap="round" stroke-dasharray="3 10"/>
    <circle cx="35" cy="112" r="5" fill="#ffda70"/><g class="fly"><g transform="translate(498 43) rotate(-29)"><path d="M-32-3l-8-17 7-1 15 12 16-1-19-26 9-1L16-12Q43-14 44-6Q41 0 16 0L-11 24-20 23-3 0-21 1-34 7-41 6Z" fill="#ffffff"/><path d="M-20 23-3 0 11 0-11 24Z" fill="#459bdb"/></g></g>
    <g fill="#379bd9" opacity=".33">{skyline}</g>
    <path d="M0 332Q163 313 295 334T760 330V426H0Z" fill="url(#sea)"/>
    <path d="M0 369Q156 329 312 345L760 334V380Q375 359 0 389Z" fill="url(#rock)"/>
    <path d="M139 355H704L742 363H107Z" fill="#ffe0a0"/>
    {blocks}
    <path d="M311 100v-31h143v31" fill="#0c4479"/><text x="385" y="93" fill="#ffda79" font-family="Arial,sans-serif" font-size="24" font-weight="900" text-anchor="middle" letter-spacing="6">HOTEL</text>
    <path d="M192 308h416v46H192z" fill="#236496"/><path d="M204 330h393" stroke="#ffc66f" stroke-width="37" stroke-dasharray="21 8"/>
    <path d="M310 305h148v51H310Z" fill="url(#glass)"/><path d="M330 351v-33m20 33v-33m34 33v-33m34 33v-33m20 33v-33" stroke="#f5dcab" stroke-width="4"/>
    <path d="M294 285h181l23 26H269Z" fill="#006dda"/><path d="M271 311H498" stroke="#ffb541" stroke-width="9"/>
    <path d="M294 317v39m181-39v39" stroke="#fff5d6" stroke-width="10"/><path d="M318 354h132l20 11H298Z" fill="#fff7df"/>
    <g fill="#078255"><path d="M97 354q2-28 34-22q38-44 61 0q61-42 84 22ZM498 355q1-20 21-20q24-42 66-9q40-58 79-8q45-36 96 9v29Z"/></g>
    {palm(173, 353, 1.04)}{palm(592, 354, 0.85, -1)}{palm(697, 369, 1.35, -1)}{reflected}
    <g class="bob"><g transform="translate(635 144) rotate(9)"><rect x="-53" y="-42" width="110" height="92" rx="17" fill="#0a3770" opacity=".22"/><rect x="-55" y="-49" width="110" height="92" rx="17" fill="white"/>
    <rect x="-42" y="-34" width="84" height="62" rx="10" fill="#e1edff"/><path d="M-42-12v-12q0-10 10-10h64q10 0 10 10v12Z" fill="#f36378"/><path d="M-24-40v12m48-12v12" stroke="#0c345f" stroke-width="6" stroke-linecap="round"/><path d="M-31 1h57m-57 14h39" stroke="#598cd9" stroke-width="6" stroke-dasharray="9 9"/>
    <circle cx="40" cy="26" r="25" fill="#13b879" stroke="white" stroke-width="5"/><path d="m29 25 8 8 14-16" fill="none" stroke="white" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/></g></g>
    <g transform="translate(219 139) rotate(-12)"><rect x="-49" y="-30" width="98" height="65" rx="10" fill="#0a3770" opacity=".18"/><rect x="-49" y="-35" width="98" height="65" rx="10" fill="#ffca5a"/><path d="M-49-16h98" stroke="#092d5b" stroke-width="11"/><circle cx="-23" cy="9" r="7" fill="none" stroke="#0b3565" stroke-width="4"/><path d="M-16 9H7M1 9v6m6-6v6" stroke="#0b3565" stroke-width="4"/></g>
    <path d="M525 426Q635 359 760 350V426" fill="#68b8d9"/><ellipse cx="639" cy="408" rx="70" ry="8" fill="#2577ac"/>{suitcase(635, 352, 1.25, -8)}
    <g fill="white"><path d="M272 171l3 10 10 3-10 3-3 10-3-10-10-3 10-3Z"/><path d="M573 52l2 8 8 2-8 2-2 8-2-8-8-2 8-2Z"/></g></svg></div>"""


def mini_scene(i):
    art = [
        '<rect x="-54" y="-47" width="102" height="92" rx="13" fill="#fff"/><path d="M-54-22v-12q0-13 13-13h76q13 0 13 13v12" fill="#006dda"/><path d="M-32-53v15M25-53v15" stroke="#0d315d" stroke-width="6" stroke-linecap="round"/><path d="M-37-5H29M-37 12H29M-37 29H29" stroke="#94c2ff" stroke-width="9" stroke-dasharray="10 9"/><circle cx="29" cy="8" r="26" fill="#89e4ff" fill-opacity=".8" stroke="#193451" stroke-width="7"/><path d="M48 27 70 48" stroke="#193451" stroke-width="13" stroke-linecap="round"/>',
        suitcase(-28, 6, 0.83, -9)
        + suitcase(26, 16, 0.68, 12)
        + '<path d="M17 1h40v32H17z" fill="#008e84"/><path d="M22 21h30m-15-9v18" stroke="white" stroke-width="4"/>',
        '<g transform="rotate(-7)"><path d="M0-54 57-34Q57 25 0 56Q-57 25-57-34Z" fill="#7756ce"/><path d="M0-44 46-27Q46 21 0 45Z" fill="#a38aff"/><path d="M0-21v29" stroke="white" stroke-width="11" stroke-linecap="round"/><circle cy="26" r="6" fill="#ffca5a"/></g>',
        '<path d="M0-35v-10m-9 0H9M-65 35H65" stroke="#193451" stroke-width="10" stroke-linecap="round"/><path d="M-54 24a54 54 0 0 1 108 0" fill="#ff962c"/><path d="M-49 23q4-56 62-50Q-10-18-6 23" fill="#ffcc53"/><path d="M-32 3q5-13 16-16" stroke="white" stroke-width="6" fill="none" stroke-linecap="round"/><path d="M-58 23H58" stroke="#cc5238" stroke-width="8"/>',
        '<rect x="-61" y="-24" width="122" height="68" rx="10" fill="#f27e38"/><path d="M-61-15 0-52 61-15 0 24Z" fill="#ca4c38"/><rect x="-42" y="-41" width="84" height="66" rx="6" fill="white"/><path d="M-61-15 0 21 61-15V35Q61 44 50 44H-50Q-61 44-61 35Z" fill="#ffb73f"/><path d="M-52 40-13 12M52 40 13 12" stroke="#ff942d" stroke-width="5"/><circle cx="27" cy="-23" r="23" fill="#119a71"/><path d="M16-23l8 8 14-16" fill="none" stroke="white" stroke-width="5" stroke-linecap="round"/>',
        '<rect x="-65" y="-45" width="130" height="86" rx="10" fill="#193451"/><rect x="-57" y="-37" width="114" height="69" rx="5" fill="#fff"/><path d="M-34 22V7M-12 22v-37M10 22V-3M32 22v-48" stroke="#32bf83" stroke-width="13"/><path d="M-77 41H77L65 51H-65Z" fill="#2861cf"/><path d="M-53-8-14-31 10-19 43-46" fill="none" stroke="#ff9636" stroke-width="5" stroke-linecap="round"/>',
    ]
    return f"""<svg class="mini" viewBox="0 0 380 150" preserveAspectRatio="xMidYMid slice" aria-hidden="true" style="background:{PASTELS[i]}">
    <circle cx="190" cy="104" r="99" fill="white" opacity=".45"/><circle cx="296" cy="32" r="15" fill="#fff" opacity=".65"/>
    <path d="M0 90Q90 69 163 111T380 81V150H0Z" fill="{COLORS[i]}" opacity=".12"/>
    <path d="M0 138Q235 76 380 131V150H0Z" fill="{COLORS[i]}" opacity=".17"/>
    <path d="M90 40l4 11 11 4-11 4-4 11-4-11-11-4 11-4ZM277 75l3 8 8 3-8 3-3 8-3-8-8-3 8-3Z" fill="{COLORS[i]}" opacity=".65"/>
    <ellipse cx="193" cy="129" rx="78" ry="9" fill="#0b375d" opacity=".12"/>
    <g transform="translate(190 77) scale(.86)">{art[i]}</g></svg>"""


def heading(tag, title, body):
    st.html(
        f'<div class="heading"><div class="eyebrow">{esc(tag)}</div><h1>{esc(title)}</h1><div>{esc(body)}</div></div>'
    )


def note(text, teal=False):
    # Callers supply fixed markup and escape dataset labels first.
    st.html(f'<div class="note {"teal" if teal else ""}">{text}</div>')


def focus(tag, title, body):
    st.html(f'<div class="focus"><small>{esc(tag)}</small><strong>{esc(title)}</strong>{body}</div>')


def kpis(*items):
    html = f'<div class="kpis" style="--n:{len(items)}">'
    for label, value, caption, symbol, idx in items:
        html += f"""<div class="kpi"><div class="khead"><span class="glyph" style="background:{PASTELS[idx]}">{icon(symbol, COLORS[idx])}</span>{esc(label)}</div>
        <div class="kvalue">{esc(value)}</div><div class="kfoot">{esc(caption)}</div></div>"""
    art(html + "</div>")


def journey(steps, n=4):
    st.html(
        f'<div class="journey" style="--n:{n}">'
        + "".join(f"<div>{esc(step)}</div>" for step in steps)
        + "</div>"
    )


def details(pairs):
    st.html(
        '<div class="details">'
        + "".join(f"<div>{esc(k)}<b>{esc(v)}</b></div>" for k, v in pairs)
        + "</div>"
    )


def pane(key):
    return st.container(key=f"pane_{key}")


def link(i, label=None):
    st.page_link(
        ROUTES[i],
        label=label or PAGES[i],
        icon=":material/arrow_forward:",
        icon_position="right",
        width="content",
    )


def action_row(*targets):
    with st.container(horizontal=True):
        for page in targets:
            link(page)


def table(df, rows=10, key=None):
    st.dataframe(
        df, hide_index=True, width="stretch", height=min(rows, max(len(df), 1)) * 35 + 40, key=key
    )


def download(frame, label, name):
    st.download_button(
        label,
        frame.to_csv(index=False).encode("utf-8-sig"),
        f"stayinsight_{name}.csv",
        "text/csv",
        key=f"download_{name}",
        on_click="ignore",
        icon=":material/download:",
    )


def plot(fig, key, h=320, x="", y="", percent="", legend=False):
    dark = st.context.theme.type == "dark"
    txt = "#d6e4ff" if dark else INK
    grid = "#345773" if dark else "#e1eef8"
    fig.update_layout(
        template="none",
        height=h,
        margin=dict(l=10, r=14, t=16, b=8, autoexpand=True),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        colorway=COLORS,
        font=dict(family="Inter, Segoe UI, Arial, sans-serif", color=txt, size=13),
        hoverlabel=dict(bgcolor=NAVY, font_color="white", font_size=14, bordercolor=NAVY),
        showlegend=legend,
        legend=dict(orientation="h", x=0, y=-0.24, yanchor="top", font_size=12),
        bargap=0.28,
        hovermode="closest",
    )
    horizontal = bool(fig.data) and all(t.type == "bar" and t.orientation == "h" for t in fig.data)
    for axis, title, axis_key in [(fig.update_xaxes, x, "x"), (fig.update_yaxes, y, "y")]:
        kw = dict(
            automargin=True,
            zeroline=False,
            gridcolor=grid,
            showgrid=axis_key == ("x" if horizontal else "y"),
            tickfont_size=12,
            title_text=title,
            title_font_size=13,
            title_standoff=9,
        )
        if axis_key in percent:
            kw.update(tickformat=".0%", range=[0, 1])
        axis(**kw)
    st.plotly_chart(
        fig,
        theme=None,
        key=key,
        width="stretch",
        config=dict(
            displaylogo=False,
            responsive=True,
            scrollZoom=False,
            modeBarButtonsToRemove=["lasso2d", "select2d"],
        ),
        alt=key.replace("_", " ").title(),
    )


def hbars(labels, values, key, colors=BLUE, title="", fmt=".1%", unit=False, height=None):
    v = np.asarray(values)
    fig = go.Figure(
        go.Bar(
            x=v,
            y=list(labels),
            orientation="h",
            marker_color=colors,
            texttemplate="%{x:" + fmt + "}",
            textposition="outside",
            cliponaxis=False,
            hovertemplate="%{y}<br>%{x:" + fmt + "}<extra></extra>",
        )
    )
    fig.update_yaxes(autorange="reversed", type="category", showgrid=False)
    top = float(np.nanmax(v)) if len(v) else 1
    fig.update_xaxes(
        range=[0, max(1 if unit else 0.0001, top * 1.40)], tickformat=fmt if "%" in fmt else None
    )
    plot(fig, key, height or max(220, len(v) * 40 + 50), x=title)


def home():
    d = population(VERSION)
    n = len(d)
    canc = d[Y].sum()
    begin, end = d.arrival.min(), d.arrival.max()
    with st.container(key="hero"):
        art(f"""<div class="heroCopy"><div class="badge">{icon("calendar", "#14487b", 17)} Arrivals · {begin:%b %Y} – {end:%b %Y}</div>
        <h1>Which hotel bookings need your <em>attention first?</em></h1>
        <p>Explore what canceled stays have in common. Estimate risk for a booking and decide who to contact when time is short.</p></div>""")
        with st.container(key="actions", horizontal=True):
            link(1, "Explore bookings")
            st.page_link(ROUTES[4], label="Predict risk", width="content")
            st.page_link(ROUTES[5], label="Set priorities", width="content")
        art(hero_scene())
    kpis(
        ("Total reservations", f"{n:,}", "All recorded bookings", "calendar", 0),
        ("Canceled reservations", f"{canc:,}", f"{n - canc:,} bookings kept", "cancel", 3),
        ("Cancellation rate", pct(canc / n), "Share of all bookings", "rate", 1),
        (
            "Canceled booking value",
            eur(d.loc[d[Y] == 1, VALUE].sum()),
            "Value of canceled stays",
            "money",
            4,
        ),
    )
    st.caption(
        "Booking value equals nightly room price × total nights. A hotel may resell the room after a cancellation, so this figure does not measure losses."
    )
    st.header("What would you like to explore?")
    features = [
        (
            "Explore booking patterns",
            "Compare dates, prices and channels across the full reservation history.",
            "Explore data",
        ),
        (
            "Discover booking profiles",
            "Meet six groups of stays and see how much each contributes to cancellations.",
            "View profiles",
        ),
        (
            "Understand cancellation risk",
            "Find recurring combinations of booking details and check the evidence.",
            "Explore risk",
        ),
        (
            "Predict a booking",
            "Estimate the chance of cancellation and compare two stay scenarios.",
            "Open prediction lab",
        ),
        (
            "Prioritize follow-ups",
            "Set a contact limit and compare the cases and booking value you reach.",
            "Run simulator",
        ),
        (
            "Review model performance",
            "See how often alerts are right and which cancellations slip through.",
            "Check performance",
        ),
    ]
    for start in (0, 3):
        for i, col in enumerate(st.columns(3), start):
            title, desc, cta = features[i]
            with col, st.container(key=f"tile_{i}"):
                art(mini_scene(i) + f'<div class="tilebody"><strong>{title}</strong>{desc}</div>')
                link(i + 1, cta)
    st.header("Three findings worth knowing")
    # Compare full-population totals to both published summaries before showing the findings.
    for field, name in [(GROUP, "Ringkasan_Lead"), (SEG, "Ringkasan_Segmen")]:
        if name in TABLES:
            ref = sheet(name).set_index(field)
            observed = d.groupby(field, observed=True)[Y].agg(["size", "sum"]).reindex(ref.index)
            if not np.array_equal(
                observed.to_numpy(), ref[["jumlah_reservasi", "jumlah_batal"]].to_numpy()
            ):
                st.warning(
                    "The published group counts differ from these reservations. The figures here use the full booking records."
                )
                break
    lead = d.groupby(GROUP, observed=True)[Y].mean()
    joint = d.loc[d[K].isin([3, 4]), Y].sum() / canc
    findings = [
        (
            "Advance bookings",
            f"{pct(lead.iloc[-1])} of stays booked over 180 days ahead were canceled, compared with {pct(lead.iloc[0])} within a week.",
            1,
        ),
        (
            "Two profiles",
            f"Early Bookers and Minimal Requests together accounted for {pct(joint)} of all cancellations.",
            2,
        ),
    ]
    if "Prioritas_Cara" in TABLES:
        z = sheet("Prioritas_Cara")
        v = z[(z.Skenario == "Split acak") & (z.Kapasitas == "10%")].set_index("Cara")[
            "Nilai batal terjangkau (%)"
        ]
        findings.append(
            (
                "Limited staff time",
                f"At 10% capacity, the combined score reached {v['Skor prioritas']:.1f}% of canceled value versus {v['Peluang saja']:.1f}% with probability alone in the random test.",
                5,
            )
        )
    else:
        findings.append(
            (
                "Online bookings",
                f"Online reservations accounted for {pct(d.loc[d[SEG] == 'Online', Y].sum() / canc)} of all cancellations.",
                3,
            )
        )
    for i, (col, (title, desc, target)) in enumerate(zip(st.columns(3), findings)):
        with col, pane("finding" + str(i)):
            st.html(f'<div class="eyebrow">{esc(title)}</div>')
            st.write(desc)
            link(target, "See the evidence")
    st.header("How it works")
    journey(
        [
            "Explore reservations",
            "Discover patterns",
            "Predict cancellation risk",
            "Prioritize follow-ups",
        ]
    )


# Explore Data
def clear_filters():
    st.session_state["filters"] = {}
    st.session_state["filter_rev"] = st.session_state.get("filter_rev", 0) + 1
    st.session_state.pop("id_search", None)


def filters(d):
    state = st.session_state
    applied = state.setdefault("filters", {})
    rev = str(state.get("filter_rev", 0))
    all_dates = (d.arrival.min().date(), d.arrival.max().date())
    categorical = [YEAR, MONTH, SEG, STATUS, ROOM, MEAL, REP, PARK]
    ranges = [L, PRICE, NIGHTS, A, C, REQ]
    limits = {f: tuple(map(float if f == PRICE else int, (d[f].min(), d[f].max()))) for f in ranges}
    new = {}
    with st.expander("Filter reservations", icon=":material/tune:"):
        st.caption(
            "A blank selection includes every category. Clear a field to select all again. Changes take effect when you apply filters."
        )
        with st.form("explore_filters" + rev, border=False):
            st.subheader("Arrivals and booking details")
            cols = st.columns(3)
            dates = cols[0].date_input(
                "Arrival dates",
                value=applied.get("dates", all_dates),
                min_value=all_dates[0],
                max_value=all_dates[1],
                format="DD/MM/YYYY",
                key="dates" + rev,
            )
            for j, f in enumerate(categorical):
                opts = sorted(d[f].unique().tolist())
                v = cols[(j + 1) % 3].multiselect(
                    FIELDS[f],
                    opts,
                    default=applied.get(f, []),
                    format_func=lambda v, field=f: display_value(field, v),
                    placeholder="All",
                    key=f"filter_{rev}_{f}",
                )
                if v and len(v) < len(opts):
                    new[f] = v
            st.subheader("Price, stay and party size")
            cols = st.columns(3)
            for j, f in enumerate(ranges):
                lo, hi = limits[f]
                v = cols[j % 3].slider(
                    FIELDS[f],
                    lo,
                    hi,
                    value=applied.get(f, (lo, hi)),
                    step=0.01 if f == PRICE else 1,
                    key=f"filter_{rev}_{f}",
                )
                if v != (lo, hi):
                    new[f] = v
            c1, c2 = st.columns(2)
            apply = c1.form_submit_button("Apply Filters", type="primary", width="stretch")
            c2.form_submit_button("Reset Filters", on_click=clear_filters, width="stretch")
            if apply:
                if len(dates) == 1:
                    st.warning("Choose an end date too. Your last applied selection is still shown.")
                else:
                    if dates and tuple(dates) != all_dates:
                        new["dates"] = tuple(dates)
                    state.filters = applied = new
        st.caption(
            "A narrowed date range uses valid calendar dates only. The full range keeps flagged dates and their recorded month and year."
        )
    mask = pd.Series(True, index=d.index)
    labels = []
    for f, v in applied.items():
        if f == "dates":
            mask &= d.arrival.between(*map(pd.Timestamp, v))
            labels.append(f"{v[0]:%d %b %Y} – {v[1]:%d %b %Y}")
        elif f in categorical:
            mask &= d[f].isin(v)
            labels.append(FIELDS[f] + " · " + ", ".join(display_value(f, u) for u in v))
        else:
            mask &= d[f].between(*v)
            labels.append(f"{FIELDS[f]} · {v[0]}–{v[1]}")
    if labels:
        st.caption("Applied filters — " + "   /   ".join(labels))
        st.button("Clear all filters", key="reset_outside", on_click=clear_filters)
    return d.loc[mask] if applied else d, STATUS in applied


def sample_warning(n):
    if n < 100:
        st.warning(f"Only {n:,} bookings here. A few outcomes can move the percentage considerably.")


def rates(d, col, key, one=False):
    g = d.groupby(col, observed=True)[Y].agg(["size", "sum", "mean"])
    if col not in [GROUP, REQ]:
        g = g.sort_values("mean", ascending=False)
    labels = [display_value(col, x) for x in g.index]
    rates = g["mean"].to_numpy()
    fig = go.Figure(
        go.Bar(
            x=rates,
            y=labels,
            orientation="h",
            marker_color=[CORAL if x == max(rates) else BLUE for x in rates],
            customdata=g[["sum", "size"]].to_numpy(),
            texttemplate="%{x:.1%}",
            textposition="outside",
            cliponaxis=False,
            hovertemplate="%{y}<br>%{customdata[0]:,} of %{customdata[1]:,} canceled<br>Rate %{x:.1%}<extra></extra>",
        )
    )
    fig.update_yaxes(type="category", autorange="reversed")
    fig.update_xaxes(tickformat=".0%", range=[0, max(0.15, min(1.0, max(rates) * 1.38))])
    # Reserve space within the bars for values at 100% on small screens.
    fig.update_traces(
        textposition=["inside" if x > 0.7 else "outside" for x in rates],
        insidetextfont_color=[NAVY if x == max(rates) else "white" for x in rates],
    )
    plot(fig, key, max(205, len(g) * 40 + 60), x="Share canceled")
    i, j = np.argmax(rates), np.argmin(rates)
    if one or np.isclose(rates[i], rates[j]):
        st.caption(
            f"All visible groups have a cancellation share of {pct(rates[i])}. This selection cannot distinguish their rates."
        )
    else:
        st.caption(
            f"{labels[i]} has the highest rate at {pct(rates[i])} ({int(g.iloc[i]['sum']):,} of {int(g.iloc[i]['size']):,}). The lowest is {labels[j]} at {pct(rates[j])}."
        )
    if (g["size"] < 100).any():
        st.caption("Small groups with fewer than 100 bookings can be unstable. Check counts on hover.")


def distributions(d):
    left, right = st.columns(2)
    counts = d[Y].value_counts().reindex([0, 1], fill_value=0)
    with left, pane("outcomes"):
        st.subheader("Which bookings were kept?")
        fig = go.Figure(
            go.Pie(
                labels=OUTCOME,
                values=counts.to_list(),
                hole=0.70,
                sort=False,
                marker=dict(colors=[MINT, CORAL]),
                textinfo="none",
                hovertemplate="%{label}<br>%{value:,} · %{percent:.1%}<extra></extra>",
            )
        )
        fig.add_annotation(
            text=f"<b>{len(d):,}</b><br>bookings", x=0.5, y=0.5, font_size=18, showarrow=False
        )
        plot(fig, "booking_status", 247)
        st.caption(
            "  ·  ".join(f"{s} {counts[i]:,} ({pct(counts[i] / len(d))})" for i, s in enumerate(OUTCOME))
        )
    with right, pane("histogram"):
        st.subheader("When did guests book?")
        fig = go.Figure()
        for i, s in enumerate(OUTCOME):
            f = d.loc[d[Y] == i, L]
            if len(f):
                fig.add_histogram(
                    x=f,
                    xbins=dict(start=0, end=d[L].max() + 12, size=11),
                    name=s,
                    marker_color=[MINT, CORAL][i],
                    hovertemplate=s + "<br>%{x} days · %{y:,} bookings<extra></extra>",
                )
        fig.update_layout(barmode="stack", bargap=0.06)
        plot(fig, "booking_volume", 247, "Lead time (days)", "Bookings", legend=True)
        st.caption(
            f"{pct((d[L] <= 30).mean())} booked within 30 days. Taller bars mean more bookings. Compare rates below to assess risk."
        )
    for col, field, head in zip(
        st.columns(2), [L, PRICE], ["Lead time by outcome", "Nightly price by outcome"]
    ):
        with col, pane(field):
            st.subheader(head)
            f = go.Figure()
            meds = []
            for i, s in enumerate(OUTCOME):
                v = d.loc[d[Y] == i, field]
                if v.empty:
                    continue
                q1, med, q3 = v.quantile([0.25, 0.5, 0.75])
                iqr = q3 - q1
                f.add_box(
                    name=s,
                    x=[s],
                    q1=[q1],
                    median=[med],
                    q3=[q3],
                    lowerfence=[v[v >= q1 - 1.5 * iqr].min()],
                    upperfence=[v[v <= q3 + 1.5 * iqr].max()],
                    boxpoints=False,
                    marker_color=[TEAL, CORAL][i],
                )
                meds.append(s + " " + (eur(med, 2) if field == PRICE else f"{med:g} days"))
            plot(f, "box_" + field, 238, y=FIELDS[field])
            st.caption(
                "Median · "
                + " vs. ".join(meds)
                + ". Boxes span the middle half. Extreme points are hidden but included in calculations."
            )


def trends(d, one):
    for pair in [(GROUP, SEG), (ROOM, MEAL), (REQ, REP)]:
        for col, f in zip(st.columns(2), pair):
            with col, pane("rate_" + f):
                st.subheader("Cancellation rate by " + FIELDS[f].lower())
                rates(d, f, "rate_" + f, one)
    with pane("trend"):
        st.subheader("How did cancellations change by arrival month?")
        g = d.groupby([YEAR, MONTH])[Y].agg(["size", "mean"])
        fig = go.Figure()
        for i, year in enumerate(g.index.levels[0]):
            sub = g.loc[year].reindex(range(1, 13))
            fig.add_scatter(
                x=list(calendar.month_abbr)[1:],
                y=sub["mean"],
                customdata=sub["size"],
                name=str(year),
                line=dict(color=[TEAL, BLUE][i % 2], width=3),
                marker_size=8,
                mode="lines+markers",
                connectgaps=False,
                hovertemplate=str(year)
                + " · %{x}<br>%{y:.1%} of %{customdata:,.0f} bookings<extra></extra>",
            )
        plot(fig, "monthly_rates", 310, y="Cancellation rate", percent="y", legend=True)
        yr, mm = g["mean"].idxmax()
        if not one and g["mean"].nunique() > 1:
            st.write(
                f"The highest observed rate was **{pct(g['mean'].max())}** in {calendar.month_name[mm]} {yr}, among {g.loc[(yr, mm), 'size']:,} bookings."
            )
        st.caption(
            "2017 starts in July. Gaps indicate unavailable months or months outside your filters. Compare matching months before making seasonal plans."
        )


def relationships(d):
    st.subheader("Which characteristics move together?")
    cols = [A, C, NIGHTS, L, PRICE, REQ, REP, PC, Y]
    names = [
        "Adults",
        "Children",
        "Nights",
        "Lead days",
        "Price",
        "Requests",
        "Repeat",
        "Past canc.",
        "Canceled",
    ]
    corr = d[cols].corr()
    if corr.notna().any().any():
        fig = go.Figure(
            go.Heatmap(
                x=names,
                y=names,
                z=corr.to_numpy(),
                zmin=-1,
                zmax=1,
                zmid=0,
                colorscale=[[0, TEAL], [0.5, "#f6fbff"], [1, CORAL]],
                showscale=False,
                xgap=2,
                ygap=2,
                hovertemplate="%{x} × %{y}<br>Correlation %{z:.3f}<extra></extra>",
            )
        )
        fig.update_yaxes(autorange="reversed")
        fig.update_xaxes(tickangle=-50)
        plot(fig, "correlations", 445)
        q = corr[Y].drop(Y).dropna()
        if not q.empty:
            f = q.abs().idxmax()
            note(
                f"<b>{esc(FIELDS[f])}</b> has the strongest linear association with cancellation here ({q[f]:+.3f}). Positive values mean higher measurements tend to coincide with more cancellations. Negative values mean fewer."
            )
        st.caption(
            "Pearson correlation runs from −1 (teal) through 0 to +1 (coral). Blank cells indicate too little variation. Hover for exact values. Correlation alone cannot establish a cause."
        )
    else:
        st.info("More observations with different values are needed for a correlation matrix.")
    st.subheader("Which stays share a similar price and lead time?")
    sample = d.sample(3000, random_state=42) if len(d) > 3000 else d
    fig = go.Figure()
    for i, s in enumerate(OUTCOME):
        t = sample[sample[Y] == i]
        if len(t):
            fig.add_scatter(
                x=t[L],
                y=t[PRICE],
                name=s,
                mode="markers",
                customdata=t[[ID, REQ, SEG, NIGHTS]].values,
                marker=dict(
                    color=[TEAL, CORAL][i],
                    size=6 + t[REQ] * 3,
                    opacity=0.58,
                    symbol=["circle", "diamond"][i],
                ),
                hovertemplate="%{customdata[0]} · "
                + s
                + "<br>%{customdata[2]} · %{customdata[3]} nights<br>%{x} days · €%{y:.2f}<br>Requests %{customdata[1]}<extra></extra>",
            )
    plot(fig, "booking_scatter", 400, "Lead time (days)", "Nightly price (€)", legend=True)
    st.caption(
        (
            "Fixed random sample of 3,000 matching bookings (seed 42)."
            if len(d) > 3000
            else f"All {len(d):,} matches."
        )
        + " Larger markers mean more special requests. Zoom in to inspect stays that share a lead time and price but have different outcomes."
    )
    st.write(
        f"Among all matches, **{pct(d[REQ].gt(0).mean())}** include a request. Compare groups to check how outcomes vary with this detail."
    )


def compare_groups(d, one):
    st.subheader("Compare Two Booking Groups")
    choices = [f for f in [SEG, GROUP, "requests", REP, ROOM, MEAL, PARK, REQ] if d[f].nunique() >= 2]
    if not choices:
        st.info("Widen your filters to include at least two different groups.")
        return
    f = st.selectbox("Compare by", choices, format_func=FIELDS.get, key="compare_dimension")
    opts = sorted(
        d[f].unique().tolist(), key=LEADS.index if f == GROUP else lambda v: -int((d[f] == v).sum())
    )
    a, b = st.columns(2)
    show = lambda v: display_value(f, v)
    first = a.selectbox("Group A", opts, format_func=show, key="left_" + f)
    second = b.selectbox(
        "Group B", [v for v in opts if v != first], format_func=show, key="right_" + f + "_" + str(first)
    )

    def vector(g):
        return np.array(
            [
                len(g),
                g[Y].mean() * 100,
                g[L].median(),
                g[PRICE].mean(),
                g[NIGHTS].mean(),
                g.loc[g[Y] == 1, VALUE].sum(),
            ]
        )

    va, vb = (vector(d[d[f] == v]) for v in (first, second))

    def fmt(x, diff=False):
        units = ["", " pp" if diff else "%", " days", "", "", ""]
        return [
            ("+" if diff and v > 0 else "")
            + ("€" if i in [3, 5] else "")
            + f"{v:,.{[0, 1, 1, 2, 2, 2][i]}f}"
            + units[i]
            for i, v in enumerate(x)
        ]

    table(
        pd.DataFrame(
            {
                "Measure": [
                    "Reservations",
                    "Cancellation rate",
                    "Median lead time",
                    "Average nightly price",
                    "Average nights",
                    "Canceled booking value",
                ],
                "A · " + show(first): fmt(va),
                "B · " + show(second): fmt(vb),
                "B minus A": fmt(vb - va, True),
            }
        )
    )
    delta = vb[1] - va[1]
    if one:
        st.caption(
            "The status filter fixes both rates. Compare counts and value, or clear the filter to compare risk."
        )
    elif abs(delta) < 0.05:
        st.write("These groups have nearly equal cancellation rates at the displayed precision.")
    else:
        note(
            f"<b>{esc(show(second))}</b> has a {abs(delta):.1f} percentage point {'higher' if delta > 0 else 'lower'} cancellation rate than {esc(show(first))}. Check how many bookings the team would need to review before prioritizing a group."
        )
    sample_warning(int(min(va[0], vb[0])))


def explore():
    heading(
        "Full population · Historical outcomes",
        "Explore booking patterns",
        "Lead time is the number of days between booking and arrival. Filter the reservations to see where booking volume and cancellation rates differ.",
    )
    all_data = population(VERSION)
    d, one = filters(all_data)
    if d.empty:
        st.info(
            "No reservations match the selected filters. Try expanding the date range or resetting your filters."
        )
        return
    n = len(d)
    if one:
        st.info(
            "You selected one booking status. Cancellation rates are fixed at 0% or 100% by that choice. Clear this filter before comparing risk."
        )
    sample_warning(n)
    kpis(
        ("Matching bookings", f"{n:,}", f"{pct(n / len(all_data))} of all reservations", "calendar", 0),
        ("Cancellation rate", pct(d[Y].mean()), f"{d[Y].sum():,} of {n:,} matches", "rate", 3),
        ("Nightly price", eur(d[PRICE].mean(), 2), "Mean per booking", "money", 4),
        ("Median lead time", f"{d[L].median():g} days", "Across matched stays", "clock", 1),
    )
    details_text = f"Average stay **{d[NIGHTS].mean():.2f} nights**　 ·　 Total booking value **{eur(d[VALUE].sum(), 2)}**　 ·　 Canceled value **{eur(d.loc[d[Y] == 1, VALUE].sum(), 2)}**"
    st.markdown(details_text)
    st.caption(
        f"These figures use the {n:,} matching reservations. Booking value = nightly price × nights. {int((d[VALID] == 0).sum()):,} flagged calendar dates are included."
    )
    view = st.segmented_control(
        "Explore a view",
        ["Overview", "Group rates", "Relationships", "Compare", "Booking records"],
        default="Overview",
        required=True,
        key="eda_view",
        persist_state="session",
        label_visibility="collapsed",
    )
    if view == "Overview":
        distributions(d)
        st.subheader("How far ahead did guests book?")
        rates(d, GROUP, "overview_lead", one)
        st.caption(
            "Use the Group rates view to compare channels, room types, requests and arrival months."
        )
    elif view == "Group rates":
        trends(d, one)
    elif view == "Relationships":
        relationships(d)
    elif view == "Compare":
        compare_groups(d, one)
    else:
        st.subheader("Booking records")
        search = st.text_input("Search by booking ID", key="id_search").strip()
        selected = d[d[ID].str.contains(search, case=False, regex=False)] if search else d
        st.caption(
            f"{len(selected):,} matching IDs. Click a column heading to sort. The date fields preserve the original values, including flagged dates."
        )
        if len(selected):
            table(english_records(selected), rows=12)
        else:
            st.info("No booking IDs match this search.")
        if search and len(selected):
            download(english_records(selected), "Download Search Results", "search")
    # Prepare the large export on demand instead of rebuilding a CSV on every chart interaction.
    st.download_button(
        "Download Filtered Data as CSV",
        lambda: english_records(d).to_csv(index=False).encode("utf-8-sig"),
        "stayinsight_bookings.csv",
        "text/csv",
        key="download_bookings",
        on_click="ignore",
        icon=":material/download:",
    )
    action_row(2, 3)


def english_records(d):
    frame = d[
        [
            ID,
            STATUS,
            SEG,
            GROUP,
            L,
            PRICE,
            NIGHTS,
            VALUE,
            REQ,
            A,
            C,
            ROOM,
            MEAL,
            REP,
            PARK,
            WE,
            WD,
            PC,
            PK,
            YEAR,
            MONTH,
            DAY,
            VALID,
            K,
            USED,
            DUP,
        ]
    ].copy()
    for f in [STATUS, ROOM, MEAL, GROUP, REP, PARK, VALID, USED, DUP]:
        frame[f] = frame[f].map(lambda v, column=f: display_value(column, v))
    return frame.rename(columns=FIELDS)


# Booking profiles
def profiles():
    d = population(VERSION)
    g = d.groupby(K, sort=True)
    p = g[CN].mean()
    p["Bookings"] = g.size()
    p["Cases"] = g[Y].sum()
    p["Rate"] = g[Y].mean()
    p["Share"] = p.Bookings / len(d)
    p["Contribution"] = p.Cases / d[Y].sum()
    joint = p.loc[[3, 4], "Contribution"].sum()
    heading(
        "T1 · Full dataset",
        "Six booking profiles",
        "K-Prototypes groups similar reservations using both numbers, such as nights, and categories, such as room type. The groups were formed without seeing cancellation outcomes.",
    )
    if "Profil_Klaster" in TABLES:
        ref = sheet("Profil_Klaster").set_index(K).sort_index()
        if not (
            ref.Jumlah.equals(p.Bookings)
            and ref.Jumlah_batal.equals(p.Cases)
            and np.allclose(ref["% batal"], p.Rate * 100, atol=0.051)
        ):
            st.warning(
                "Cluster summaries differ from the full records. Verify the workbook before using these labels."
            )
    focus(
        "Where cancellations concentrate",
        f"Two groups account for {pct(joint)} of cancellations.",
        f"Early Bookers and Minimal Requests represent <b>{pct(p.loc[[3, 4], 'Share'].sum())}</b> of reservations. Their size and cancellation rates both matter when planning follow-ups.",
    )
    st.caption(
        "Each name describes a group tendency. Individual stays within a profile can look quite different."
    )
    for start in (0, 3):
        for i, col in enumerate(st.columns(3), start):
            row = p.loc[i]
            with col, pane("profile" + str(i)):
                art(
                    f"""<div class="khead"><span class="glyph" style="background:{PASTELS[i]}">{icon(["bell", "night", "key", "list", "clock", "people"][i], COLORS[i])}</span>Cluster {i}</div>"""
                )
                st.subheader(PROFILES[i])
                details(
                    [
                        ("Bookings", f"{row.Bookings:,.0f}"),
                        ("Booking share", pct(row.Share)),
                        ("Canceled", pct(row.Rate)),
                        ("Of all cancellations", pct(row.Contribution)),
                    ]
                )
                st.caption(PROFILE_NOTES[i][0])
                with st.expander("View profile"):
                    st.write(
                        f"**{row.Cases:,.0f}** cancellations. On average, guests booked **{row[L]:.1f} days** ahead for **{row[NIGHTS]:.1f} nights** at **{eur(row[PRICE], 2)}** per night."
                    )
                    st.write(
                        f"The average party included {row[A]:.1f} adults and {row[C]:.1f} children. Bookings had {row[REQ]:.2f} requests on average."
                    )
                    note(esc(PROFILE_NOTES[i][1]), True)
    st.header("Compare profiles")
    selected = st.multiselect(
        "Choose at least two profiles",
        list(p.index),
        default=list(p.index),
        format_func=lambda v: display_value(K, v),
        key="profile_selection",
        persist_state="session",
    )
    if len(selected) < 2:
        st.info(
            "Choose one more profile to compare groups."
            if selected
            else "Select two or more profiles to start."
        )
    else:
        q = p.loc[selected]
        ids = ["C" + str(i) for i in selected]
        colors = [COLORS[i] for i in selected]
        with pane("p_compare"):
            a, b = st.columns(2)
            with a:
                st.subheader("How many bookings?")
                hbars(ids, q.Bookings, "profile_size", colors, "Bookings", ",.0f")
                st.caption(f"Cluster {q.Bookings.idxmax()} is the largest selected group.")
            with b:
                st.subheader("How often did they cancel?")
                hbars(ids, q.Rate, "profile_rate", colors, "Cancellation rate", unit=True)
                st.caption(
                    f"Cluster {q.Rate.idxmax()} has the highest cancellation rate ({pct(q.Rate.max())})."
                )
            st.subheader("Share of bookings vs. share of cancellations")
            fig = go.Figure()
            for label, v, c in [
                ("All bookings", q.Share, BLUE),
                ("All cancellations", q.Contribution, CORAL),
            ]:
                fig.add_bar(
                    x=ids,
                    y=v,
                    name=label,
                    marker_color=c,
                    hovertemplate=label + " · %{x} · %{y:.2%}<extra></extra>",
                )
            fig.update_yaxes(tickformat=".0%", rangemode="tozero")
            plot(
                fig,
                "profile_contribution",
                310,
                y="Share of full population or all cancellations",
                legend=True,
            )
            top = q.Cases.idxmax()
            note(
                f"<b>Cluster {top}</b> contributes the most cases in your selection ({q.Cases.max():,.0f}). Its cancellation rate divides cases by bookings within the group. Its contribution divides those same cases by all {d[Y].sum():,} cancellations."
            )
        with pane("p_features"):
            st.subheader("What makes these stays different?")
            scaled = (p[CN] - p[CN].min()) / (p[CN].max() - p[CN].min()).replace(0, np.nan)
            labels = ["Lead time", "Price", "Nights", "Adults", "Children", "Requests"]
            fig = go.Figure(
                go.Heatmap(
                    x=ids,
                    y=labels,
                    z=scaled.loc[selected].to_numpy().T,
                    customdata=q[CN].to_numpy().T,
                    colorscale=[[0, "#eaf4ff"], [0.5, "#62c4f4"], [1, "#0069ce"]],
                    zmin=0,
                    zmax=1,
                    xgap=3,
                    ygap=3,
                    showscale=False,
                    hovertemplate="%{x} · %{y}<br>Mean %{customdata:.2f}<br>Relative position %{z:.2f}<extra></extra>",
                )
            )
            fig.update_yaxes(autorange="reversed")
            plot(fig, "normalized_profile_means", 285)
            st.caption(
                "Each row spans the lowest (pale) to highest (deep blue) mean across all six profiles. Hover for original means. This scale describes characteristics, not risk."
            )
            a, b = q[L].idxmax(), q[PRICE].idxmax()
            st.write(
                f"**{PROFILES[a]}** book furthest ahead ({q.loc[a, L]:.1f} days). **{PROFILES[b]}** have the highest nightly price ({eur(q.loc[b, PRICE], 2)}) among these profiles."
            )
            output = q.reset_index().rename(columns=FIELDS)
            output.insert(1, "Profile", [PROFILES[k] for k in selected])
            table(output.round(4))
            download(output, "Download Profile Comparison", "profiles")
        with pane("mix"):
            st.subheader("Where do bookings come from?")
            mix = pd.crosstab(d[K], d[SEG], normalize="index").loc[selected]
            fig = go.Figure()
            for i, f in enumerate(mix):
                fig.add_bar(
                    name=f,
                    y=ids,
                    x=mix[f],
                    marker_color=COLORS[i],
                    orientation="h",
                    hovertemplate="%{y} · " + esc(f) + " · %{x:.1%}<extra></extra>",
                )
            fig.update_layout(barmode="stack")
            plot(fig, "segment_mix", max(345, len(ids) * 48 + 125), percent="x", legend=True)
            st.caption(
                "Most common channel by profile — "
                + ", ".join(f"C{k} {s} ({pct(mix.at[k, s])})" for k, s in mix.idxmax(axis=1).items())
                + ". Route confirmations through the appropriate channel."
            )
    with st.expander("Why six profiles? Explore separation, stability and limitations"):
        # Notebook 5.1 and 5.3, printed sample diagnostics unavailable in Excel.
        for col, values, label in zip(
            st.columns(2),
            [[16036, 13938, 11869, 10517, 9598, 8890], [0.321, 0.285, 0.315, 0.332, 0.342, 0.333]],
            ["Cost", "Silhouette score"],
        ):
            with col:
                st.subheader(label)
                f = go.Figure(
                    go.Scatter(
                        x=list(range(2, 8)),
                        y=values,
                        mode="lines+markers",
                        line_color=BLUE,
                        marker=dict(size=[8, 8, 8, 8, 14, 8], color=[BLUE] * 4 + [CORAL, BLUE]),
                        hovertemplate="K = %{x}<br>%{y}<extra></extra>",
                    )
                )
                f.update_yaxes(rangemode="tozero")
                f.update_xaxes(dtick=1)
                plot(f, label.replace(" ", "_"), 260, "Number of profiles", label)
        st.write(
            "The notebook tested 2–7 groups on a fixed 3,000-booking sample. Cost measures differences inside groups and kept falling. The silhouette score compares similarity within and across groups. Its peak of **0.342 at six** indicates the clearest separation tested, with some overlap."
        )
        table(
            pd.DataFrame(
                {
                    "Original seed": [0] * 3,
                    "Alternative seed": [1, 2, 3],
                    "Adjusted Rand Index": [0.686] * 3,
                }
            )
        )
        st.write(
            "An Adjusted Rand Index of 1 means identical groupings after allowing for label swaps. Each alternative seed gave **0.686**, so some bookings move between profiles. The final run used Huang initialization, five starts and seed 0."
        )
        st.write(
            "In the full data, six equal-frequency lead-time bands explained **20.0%** of variation in cancellation status, compared with **15.1%** for these profiles. The bands in this check differ from the five bands in Explore. Use profiles to describe stays and the forest to assess individual risk."
        )
    action_row(3, 4)


# Risk Insights
@st.cache_data(show_spinner=False, max_entries=1)
def rank_tests(version):
    from scipy.stats import kruskal

    b, tr, _ = model_rows(version)
    x = b.iloc[tr]
    result = []
    for f in NUM + [MONTH, DAY]:
        h, p = kruskal(x.loc[x[Y] == 1, f], x.loc[x[Y] == 0, f])
        result.append([FIELDS[f], round(h, 4), "<0.0001" if p < 0.0001 else f"{p:.4f}"])
    return pd.DataFrame(result, columns=["Feature", "Kruskal–Wallis H", "Rank test p"]).sort_values(
        "Kruskal–Wallis H", ascending=False
    )


def factors():
    if "Peringkat_Faktor" not in TABLES:
        st.info("The training feature ranking is missing from this workbook.")
        return
    g = sheet("Peringkat_Faktor").sort_values("peringkat")
    st.subheader("Which booking details tell us the most?")
    st.caption(
        "Training data only. Mutual information measures how much knowing one detail reduces uncertainty about cancellation. Higher scores indicate stronger associations."
    )
    top = st.radio(
        "Show features",
        ["Leading five", "All 16"],
        horizontal=True,
        key="rank_count",
        persist_state="session",
    )
    z = g.head(5) if top == "Leading five" else g
    labels = (
        z.Fitur.map(FIELDS)
        .str.replace("Previous kept bookings", "Prior kept stays")
        .str.replace("Previous cancellations", "Prior cancellations")
    )
    hbars(
        labels,
        z["Mutual Information"],
        "mutual_information",
        np.where(z["Mutual Information"] >= 0.01, BLUE, "#96bfdc").tolist(),
        "Mutual information",
        ".4f",
    )
    note(
        f"<b>{esc(FIELDS[g.Fitur.iat[0]])}</b> ranks first at {g['Mutual Information'].iat[0]:.4f}. Arrival month also crosses the study’s 0.01 screening mark, yet using calendar details weakened prediction for later arrivals. The team retained 14 features after testing how they worked together."
    )
    with st.expander("Statistical tests and effect sizes"):
        st.write(
            "ANOVA compares numerical means. Its effect size here is the absolute mean difference divided by the overall training standard deviation. Chi-square checks category frequencies, with Cramér’s V measuring association strength. A small p-value indicates evidence of a difference, without telling us its practical importance."
        )
        a = g[
            [
                "Fitur",
                "Uji",
                "Statistik",
                "p-value",
                "Ukuran efek",
                "Mutual Information",
                "dipakai_model_final",
            ]
        ].copy()
        a.columns = [
            "Feature",
            "Test",
            "Statistic",
            "p-value",
            "Effect size",
            "Mutual information",
            "Model input",
        ]
        a["Feature"] = a["Feature"].map(FIELDS)
        a["Model input"] = a["Model input"].map(en)
        a["p-value"] = a["p-value"].astype(str)
        table(a, 16)
        download(a, "Download Statistical Tests", "tests")
        try:
            kw = rank_tests(VERSION)
            st.write(
                "Kruskal–Wallis compares ranks. For arrival month it finds a distribution difference even though ANOVA finds little evidence of a mean difference (p = 0.0985). Month is cyclical, so its numerical mean needs care."
            )
            table(kw, 11)
        except Exception:
            st.info("The two aligned modeling sheets are needed for rank tests.")


def rule_explorer(all_rules):
    st.header("Association rule explorer")
    st.write(
        "Apriori finds combinations that occur often enough to study. Each rule here ends with a cancellation. These rules can overlap, so their booking counts cannot be added."
    )
    st.caption(
        "Support is the share of all bookings matching the conditions and canceling. Confidence is the share canceled among matches. Lift compares that rate with the full cancellation rate. A lift of 2 means twice the overall rate."
    )
    scope = st.radio(
        "Rule collection",
        ["All qualifying rules", "Workbook shortlist"],
        horizontal=True,
        key="rule_scope",
        persist_state="session",
    )
    df = all_rules if scope.startswith("All") else all_rules[all_rules.Shortlist > 0]
    cols = st.columns(3)
    conf = (
        cols[0].slider("Minimum confidence (%)", 50, 100, 50, key="conf", persist_state="session") / 100
    )
    support = (
        cols[1].slider(
            "Minimum support (%)",
            1.0,
            max(2.0, float(np.ceil(all_rules.Support.max() * 100))),
            1.0,
            0.1,
            key="support",
            persist_state="session",
        )
        / 100
    )
    lift = cols[2].slider(
        "Minimum lift",
        1.0,
        float(np.ceil(all_rules.Lift.max())),
        1.0,
        0.01,
        key="lift",
        persist_state="session",
    )
    a, b, c = st.columns([2, 1, 1])
    search = a.text_input(
        "Search conditions",
        placeholder="Online, requests, 180…",
        key="search_rule",
        persist_state="session",
    ).strip()
    order = b.selectbox(
        "Sort by", ["Confidence", "Support", "Lift"], key="rule_sort", persist_state="session"
    )
    limit = c.selectbox(
        "Display up to", [10, 20, 50, len(all_rules)], index=3, key="rule_limit", persist_state="session"
    )
    filtered = df[(df.Confidence >= conf) & (df.Support >= support) & (df.Lift >= lift)]
    for token in search.replace(",", " ").split():
        filtered = filtered[filtered.Conditions.str.contains(token, case=False, regex=False)]
    shown = filtered.sort_values(order, ascending=False, kind="stable").head(limit).copy()
    if shown.empty:
        st.info("No rules meet these conditions. Lower a minimum or clear the search.")
        return
    st.caption(f"Showing {len(shown)} of {len(filtered)} matching rules. Darker blue means higher lift.")
    fig = go.Figure(
        go.Scatter(
            x=shown.Support,
            y=shown.Confidence,
            mode="markers",
            text=shown.Conditions.str.replace(" + ", "<br>", regex=False),
            customdata=shown.Lift,
            marker=dict(
                size=12,
                color=shown.Lift,
                colorscale=[[0, "#7edeb4"], [1, "#0764ca"]],
                showscale=False,
                opacity=0.85,
                line=dict(width=1, color="white"),
            ),
            hovertemplate="%{text}<br>Support %{x:.2%}<br>Confidence %{y:.2%}<br>Lift %{customdata:.3f}<extra></extra>",
        )
    )
    fig.update_xaxes(tickformat=".0%", rangemode="tozero")
    fig.update_yaxes(tickformat=".0%", range=[0.47, 1])
    plot(fig, "apriori_rules", 335, "Support", "Confidence")
    st.caption(
        "Higher points flag groups with frequent cancellations. Points farther right account for more of the full dataset. A strong rule can still apply to relatively few stays."
    )
    chosen = st.selectbox("Inspect a rule", shown.Conditions.tolist(), key="inspect_rule")
    r = shown[shown.Conditions == chosen].iloc[0]
    note(
        f"Among <b>{int(r.Matches):,}</b> matching bookings, <b>{int(r.Canceled):,}</b> were canceled ({pct(r.Confidence)}). That is {r.Lift:.3f}× the overall rate. These cancellations represent {pct(r.Support, 2)} of all bookings.",
        True,
    )
    view = shown.drop(columns="Shortlist").copy()
    for f in ("Support", "Confidence"):
        view[f] = view[f].map(lambda x: pct(x, 2))
    table(view.round(3))
    download(shown.drop(columns="Shortlist"), "Download Displayed Rules", "rules")


def builder(d):
    st.header("Build your own booking group")
    st.caption(
        "Historical outcomes from all records. The first lead-time band spans 0–30 days, following Apriori. Leave a field on All to include every category."
    )
    tx = transactions(d)
    mask = pd.Series(True, index=d.index)
    cols = st.columns(4)
    for i, f in enumerate(tx.columns[:-1]):
        vals = tx[f].cat.categories.tolist() if f == "Lead time" else sorted(tx[f].unique())
        selected = cols[i % 4].selectbox(f, ["All"] + vals, key="builder_" + f, persist_state="session")
        if selected != "All":
            mask &= tx[f].eq(selected)
    x = d.loc[mask, Y]
    if not len(x):
        st.info("No bookings match this combination. Remove one condition to broaden the group.")
        return
    kpis(
        ("Matches", f"{len(x):,}", pct(len(x) / len(d), 2) + " of all bookings", "calendar", 0),
        ("Canceled", f"{x.sum():,}", "Within this group", "cancel", 3),
        ("Historical rate", pct(x.mean()), "Among matching bookings", "rate", 1),
        (
            "Lift",
            f"{x.mean() / d[Y].mean():.3f}×" if d[Y].mean() else "—",
            "Relative to all bookings",
            "bars",
            2,
        ),
    )
    sample_warning(len(x))
    delta = (x.mean() - d[Y].mean()) * 100
    st.write(
        f"The historical rate differs from the full dataset by **{delta:+.1f} percentage points**. Use this as context for the group. Individual bookings need a separate prediction."
    )


def risk():
    heading(
        "T2 · Associations",
        "Which conditions go together?",
        "Start with individual characteristics, then combine them to see how often similar reservations were canceled. An association alone cannot explain why someone canceled.",
    )
    d = population(VERSION)
    total, rules = mine_rules(VERSION)
    if rules.empty:
        st.info("No qualifying rules were found.")
        builder(d)
        return
    if total != 2936 or len(rules) != 121 or rules.Shortlist.gt(0).sum() != 10:
        st.warning(
            "The reconstructed rules differ from the original study or the exported shortlist is incomplete. The results below use the available records."
        )
    r = rules.iloc[0]
    focus(
        "Highest confidence · Full dataset",
        r.Conditions,
        f"<b>{pct(r.Confidence)} canceled</b> — {int(r.Canceled):,} of {int(r.Matches):,} matching stays. These canceled stays make up <b>{pct(r.Support)}</b> of all reservations. The group’s rate is <b>{r.Lift:.3f}×</b> the overall rate.",
    )
    section = st.segmented_control(
        "Investigate",
        ["Key characteristics", "Association rules", "Build a group"],
        default="Key characteristics",
        required=True,
        key="risk_view",
        persist_state="session",
        label_visibility="collapsed",
    )
    if section == "Key characteristics":
        with pane("factors"):
            factors()
    elif section == "Association rules":
        kpis(
            ("Frequent itemsets", f"{total:,}", "At most 4 items each", "list", 0),
            ("Cancellation rules", str(len(rules)), "Lift above 1", "bars", 1),
            ("Minimum support", "1%", "Of all reservations", "calendar", 2),
            ("Minimum confidence", "50%", "Of matching stays", "rate", 4),
        )
        rule_explorer(rules)
    else:
        builder(d)
    action_row(4, 6)


# Prediction lab
def reset_lab():
    ss = st.session_state
    ss.lab_rev = ss.get("lab_rev", 0) + 1
    for key in ["baseline", "alternate", "lab_draft", "alt_draft"]:
        ss.pop(key, None)


def form_defaults(d):
    return {
        **{f: (float(d[f].median()) if f == PRICE else int(d[f].median())) for f in NUM},
        **{f: d[f].mode().iat[0] for f in CAT},
    }


def inputs(d, fields, seed, prefix):
    cols = st.columns(min(len(fields), 3))
    values = {}
    for i, f in enumerate(fields):
        owner = cols[i % len(cols)]
        key = prefix + f
        if f in CAT:
            opts = sorted(d[f].unique().tolist(), key=lambda s: (en(s) == "Other", str(s)))
            values[f] = owner.selectbox(
                FIELDS[f],
                opts,
                index=opts.index(seed[f]),
                format_func=lambda v, field=f: display_value(field, v),
                key=key,
            )
        else:
            cast = float if f == PRICE else int
            hints = {
                L: "Days between the reservation and arrival.",
                PRICE: "Mean room price per night in euros.",
                REQ: "Use requests known at the time of prediction.",
                PK: "Earlier reservations that were not canceled.",
            }
            values[f] = owner.number_input(
                FIELDS[f],
                cast(d[f].min()),
                cast(d[f].max()),
                cast(seed[f]),
                step=0.01 if f == PRICE else 1,
                key=key,
                help=hints.get(f),
            )
    return values


def validate_stay(v):
    if v[A] + v[C] == 0:
        return "The booking needs at least one guest."
    if v[WE] + v[WD] == 0:
        return "Enter at least one night to assess a new stay. Historical zero-night records remain in the data."
    if bool(v[REP]) != bool(v[PC] + v[PK]):
        return "Check guest history. In these records a repeat guest has at least one previous booking, and a first-time guest has none."
    return ""


def predict_stay(model, v):
    x = pd.DataFrame([v], columns=FEATURES)
    p = float(positive(model, x)[0])
    x[NIGHTS] = x[WE] + x[WD]
    nights = int(x[NIGHTS].iat[0])
    value = float(nights * v[PRICE])
    try:
        k = int(profile_distances(x, recover_profiles(VERSION)).argmin())
        profile = display_value(K, k)
    except Exception:
        LOG.exception("The profile reconstruction failed validation")
        profile = "Unavailable"
    return dict(
        prob=p,
        status=OUTCOME[int(p >= cutoff())],
        profile=profile,
        nights=nights,
        value=value,
        score=value * p,
    )


def prediction_panel(result, name):
    threshold = cutoff()
    p = result["prob"]
    flagged = p >= threshold
    st.html(f"""<div class="eyebrow">{esc(name)} · Cancellation probability</div>
        <div class="kvalue">{pct(p, 2)}</div><div class="meter" role="img" aria-label="Probability {pct(p, 2)}, threshold {threshold:.2f}">
        <i style="width:{p * 100:.5f}%;background:{CORAL if flagged else TEAL}"></i><span style="left:{threshold * 100}%"></span></div>
        <div class="kfoot">Classification threshold {threshold:.2f} · {"Alert" if flagged else "Below alert level"}</div>""")
    details(
        [
            ("Predicted status", result["status"]),
            ("Total nights", result["nights"]),
            ("Booking value", eur(result["value"], 2)),
            ("Priority score", eur(result["score"], 2)),
        ]
    )
    st.write(f"**Booking profile**  \n{result['profile']}")
    if result["profile"] == "Unavailable":
        st.warning(
            "The reconstructed profiles could not be verified against the original workbook. Profile assignment is disabled."
        )
    if flagged:
        note(
            "The estimate reaches the study cutoff. Consider a friendly reconfirmation of dates and guest preferences. The guest may still keep the booking."
        )
    else:
        note(
            "The estimate falls below the study cutoff. Keep routine reminders in place. A cancellation is still possible.",
            True,
        )


def importance(model, key):
    weights = pd.Series(
        model.named_steps["model"].feature_importances_,
        index=model.named_steps["preprocessing"].get_feature_names_out(),
    ).nlargest(12)

    def readable(v):
        name = v.split("__", 1)[-1]
        if name in FIELDS:
            return FIELDS[name]
        for f in CAT:
            if name.startswith(f + "_"):
                val = name[len(f) + 1 :]
                return (
                    display_value(f, val)
                    if f in (ROOM, SEG, MEAL)
                    else FIELDS[f] + " · " + display_value(f, val)
                )
        return en(name)

    labels = [readable(v) for v in weights.index]
    hbars(labels, weights.values, key, [BLUE] * 3 + ["#6cb9ef"] * 9, "Importance", ".3f", height=460)
    st.caption(
        "The forest ranks features by their contribution to splitting training records into more uniform groups. Encoded categories are separate. Correlated details can share importance, and continuous features have more possible split points."
    )
    st.write(
        "The three largest global weights are "
        + ", ".join(f"**{f}** ({v:.3f})" for f, v in zip(labels[:3], weights.iloc[:3]))
        + ". These weights describe the whole model and do not explain one guest’s decision."
    )


def lab():
    heading(
        "T3 · Individual estimate",
        "Prediction Lab",
        "Enter one reservation to estimate cancellation risk. The forest uses 14 details available in the study. Defaults follow the full dataset’s numerical medians and most common categories.",
    )
    d = population(VERSION)
    ss = st.session_state
    rev = ss.get("lab_rev", 0)
    default = ss.get("lab_draft", form_defaults(d))
    with st.form("lab_form" + str(rev)):
        v = {}
        for label, fields in [
            ("01  Guest information", [A, C, REP, PC, PK]),
            ("02  Stay information", [WE, WD, ROOM, MEAL, PARK]),
            ("03  Booking information", [L, PRICE, SEG, REQ]),
        ]:
            st.subheader(label)
            v.update(inputs(d, fields, default, f"a_{rev}_"))
        x, y = st.columns([2, 1])
        submit = x.form_submit_button("Predict Cancellation Risk", type="primary", width="stretch")
        y.form_submit_button("Reset Form", on_click=reset_lab, width="stretch")
    if submit:
        ss.lab_draft = v.copy()
        ss.pop("alternate", None)
        ss.pop("alt_draft", None)
        ss.pop("baseline", None)
        err = validate_stay(v)
        if err:
            st.warning(err)
            return
        ss.baseline = v.copy()
        ss.alt_rev = ss.get("alt_rev", 0) + 1
    if "baseline" not in ss:
        st.caption(
            "The forest is trained on the original training split on first use. It is then cached. Keep personal identifiers out of the form."
        )
        link(6, "How the forest was evaluated")
        return
    bundle = get_model()
    if not bundle:
        return
    model = bundle[0]
    base = ss.baseline
    result = predict_stay(model, base)
    st.header("Your last submitted booking")
    if base[PRICE] == 0:
        st.info(
            "Zero nightly price gives zero booking value and priority score, even if the probability is high."
        )
    if base[A] == 0:
        st.info(
            "The workbook contains stays with no recorded adults. Verify the party details before using this estimate."
        )
    col1, col2 = st.columns(2)
    with col1, pane("result"):
        prediction_panel(result, "Booking A")
    with col2, pane("context"):
        st.subheader("How to read this estimate")
        st.write(
            f"The model labels a booking **Canceled** at or above **{cutoff():.2f}**. That decision rule was selected on training data. The probability itself is an estimate, never a guarantee."
        )
        st.write(
            "Nightly price × nights gives booking value. Multiplying this value by cancellation probability gives the priority score. The score estimates exposure in euros."
        )
        similar = d[
            (d[SEG] == base[SEG])
            & (d[REQ].gt(0) == (base[REQ] > 0))
            & (d[GROUP] == pd.cut(pd.Series([base[L]]), [-1, 7, 30, 90, 180, 999], labels=LEADS).iat[0])
        ]
        if len(similar):
            note(
                f"Of <b>{len(similar):,}</b> historical reservations in the same market segment, lead-time band and request group (any or none), <b>{pct(similar[Y].mean())}</b> were canceled. This descriptive comparison uses only three details.",
                True,
            )
            sample_warning(len(similar))
        st.caption(
            "Profiles use standardized numerical means and category modes recovered from the original memberships. Assignment is enabled only after all historical labels and the reported cost are reproduced."
        )
    st.header("What happens if the booking changes?")
    st.caption(
        "Booking B starts from your last submission. Change any of the six fields. All other details stay the same."
    )
    fields = [L, PRICE, REQ, WE, WD, SEG]
    with st.form("what_if" + str(ss.alt_rev)):
        patch = inputs(d, fields, ss.get("alt_draft", base), f"b_{ss.alt_rev}_")
        if st.form_submit_button("Compare Scenarios", type="primary"):
            candidate = {**base, **patch}
            ss.alt_draft = candidate
            ss.pop("alternate", None)
            if validate_stay(candidate):
                st.warning(validate_stay(candidate))
            else:
                ss.alternate = candidate
    results = [("A", base, result)]
    if "alternate" in ss:
        alt = ss.alternate
        other = predict_stay(model, alt)
        results.append(("B", alt, other))
        delta = (other["prob"] - result["prob"]) * 100
        note(
            f"Booking B minus A · <b>{delta:+.2f} percentage points</b>. This difference describes two model outputs. It cannot establish that changing a booking detail would change guest behavior."
        )
        for col, (name, _, r) in zip(st.columns(2), results):
            with col, pane("case" + name):
                prediction_panel(r, "Booking " + name)
        with st.expander("Compare submitted inputs"):
            table(
                pd.DataFrame(
                    {
                        "Detail": [FIELDS[k] for k in FEATURES],
                        **{
                            name: [display_value(f, inputs_[f]) for f in FEATURES]
                            for name, inputs_, _ in results
                        },
                    }
                ),
                14,
            )
    export = []
    for name, values, r in results:
        export.append(
            {
                "Scenario": name,
                **{FIELDS[f]: display_value(f, values[f]) for f in FEATURES},
                "Cancellation probability": r["prob"],
                "Cutoff": cutoff(),
                "Predicted status": r["status"],
                "Profile": r["profile"],
                "Nights": r["nights"],
                "Booking value (€)": r["value"],
                "Priority score (€)": r["score"],
                "Probability difference vs A (pp)": (r["prob"] - result["prob"]) * 100,
            }
        )
    download(pd.DataFrame(export), "Download Prediction Summary", "predictions")
    with st.expander("Global feature importance · All training bookings"):
        importance(model, "lab_importance")
    action_row(5, 6)


# Follow-up allocation. Outcomes are joined to the retrospective measures only.
def priority_references():
    st.subheader("Original research results")
    st.caption(
        "These tables use the full study splits and fixed capacities. They remain unchanged when you adjust the simulator."
    )
    if "Prioritas_Cara" in TABLES:
        df = sheet("Prioritas_Cara")
        df.Skenario = df.Skenario.map(SPLITS)
        df.Cara = df.Cara.map(WAYS)
        df.columns = [
            "Split",
            "Capacity",
            "Ranking",
            "Contacts",
            "Case coverage (%)",
            "Value coverage (%)",
        ]
        table(df, 12)
        download(df, "Download Original Strategy Results", "strategy_study")
    if "Prioritas_Skenario" in TABLES:
        st.write("**Hypothetical retention at 10% contact capacity** · Random test, rounded euros")
        df = sheet("Prioritas_Skenario")
        df.Cara = df.Cara.map(WAYS)
        df.columns = [
            "Strategy",
            "Contacts",
            "Reached (€)",
            "10% retained (€)",
            "20% retained (€)",
            "30% retained (€)",
            "Coverage (%)",
            "Extra vs. probability at 20% (€)",
        ]
        table(df)
    if "Prioritas_Bootstrap" in TABLES:
        st.write(
            "**How uncertain are the differences?** The study resampled the test set with replacement 1,000 times per split and capacity. These 95% percentile intervals describe coverage differences in percentage points. A negative difference favors the comparison strategy."
        )
        df = sheet("Prioritas_Bootstrap")
        df.Skenario = df.Skenario.map(SPLITS)
        df.columns = [
            "Split",
            "Capacity",
            "Combined minus alternative",
            "Mean (pp)",
            "Lower 95%",
            "Upper 95%",
        ]
        df.iloc[:, 2] = df.iloc[:, 2].map(
            {
                "Nilai: skor - peluang": "Value vs. probability",
                "Nilai: skor - termahal": "Value vs. booking value",
                "Jumlah: skor - peluang": "Cases vs. probability",
                "Jumlah: skor - termahal": "Cases vs. booking value",
            }
        )
        table(df, 16)
        download(df, "Download Bootstrap Intervals", "bootstrap")
    # Notebook 9.2 printed results. Separate from dynamic random-split calculations.
    st.write("**Expected vs. observed canceled value** · Combined score, original notebook section 9.2")
    table(
        pd.DataFrame(
            {
                "Split": ["Random"] * 3 + ["Chronological"] * 3,
                "Capacity": ["5%", "10%", "20%"] * 2,
                "Expected (€)": [164833.3, 260080.7, 382194.0, 164764.7, 254613.8, 367611.1],
                "Observed (€)": [177482.8, 275426.4, 411407.3, 156959.5, 242123.0, 358743.7],
                "Relative error (%)": [-7.1, -5.6, -7.1, 5.0, 5.2, 2.5],
            }
        )
    )
    st.caption(
        "Relative error is (expected − observed) / observed. The score underestimated canceled value on the random split and overestimated it on later arrivals. Validate on a recent period before planning contacts."
    )


def update_capacity(p):
    st.session_state["capacity"] = p


def gains(orders, cap, metric):
    fig = go.Figure()
    for (name, df), color in zip(orders.items(), SCOL):
        v = df[Y] if metric == "Case coverage" else df[Y] * df[VALUE]
        if v.sum() == 0:
            continue
        cum = np.r_[0.0, v.cumsum().to_numpy()] / v.sum()
        xx = np.arange(101) / 100
        take = (xx * len(v)).astype(int)
        fig.add_scatter(
            x=xx,
            y=cum[take],
            customdata=take,
            name=name,
            line=dict(color=color, width=3),
            mode="lines",
            hovertemplate=name
            + "<br>%{x:.0%} · %{customdata} contacts<br>Coverage %{y:.2%}<extra></extra>",
        )
    if len(fig.data):
        fig.add_vline(x=cap / 100, line_dash="dot", line_color="#8497b1")
        plot(fig, "capacity_gains", 345, "Contact capacity", metric, percent="xy", legend=True)
        st.caption(
            f"Each point ranks the same eligible bookings at a different contact limit. The dotted line marks {cap}%. Steeper sections reach more of the selected outcome for each additional contact."
        )
    else:
        st.info("Coverage is undefined because the eligible total is zero.")


def prioritize_list(order, n, strategy):
    st.header("Who would the team contact?")
    st.caption(
        f"Ranked by {strategy.lower()} across all eligible bookings. Ties retain the test order. Actual status is excluded from this staff view."
    )
    show = st.radio(
        "List scope",
        ["Selected only", "All eligible"],
        horizontal=True,
        key="list_scope",
        persist_state="session",
    )
    out = order[[ID, SEG, "prob", VALUE, "score", L, NIGHTS, REQ]].copy()
    out.insert(0, "Priority rank", np.arange(1, len(out) + 1))
    selected = out["Priority rank"] <= n
    out.insert(6, "Selected", np.where(selected, "Yes", "No"))
    out.insert(7, "Suggested action", np.where(selected, "Reconfirm stay and dates", "Routine reminder"))
    if show == "Selected only":
        out = out.head(n)
    out = out.rename(columns=FIELDS)
    if out.empty:
        st.info(
            "The rounded capacity allows no contacts. Increase capacity or view all eligible bookings."
        )
        return
    data = out.copy()
    data["Cancellation probability"] = out["Cancellation probability"].map(lambda v: pct(v, 2))
    table(data.round(2), 10)
    download(out, "Download Priority List", "priority_list")


def priority():
    heading(
        "T3 · Random test set",
        "Priority Simulator",
        "If your team could contact only a small share of guests, who should hear from you first?",
    )
    bundle = get_model()
    if bundle is None:
        priority_references()
        return
    test = bundle[1]
    with pane("desk"):
        a, b = st.columns([1.1, 1])
        with a:
            st.subheader("Set your contact limit")
            with st.container(horizontal=True):
                for v in [5, 10, 20]:
                    st.button(f"{v}%", on_click=update_capacity, args=(v,), key=f"quick_{v}")
            if "capacity" not in st.session_state:
                st.session_state.capacity = 10
            cap = st.slider("Contact capacity (%)", 1, 100, key="capacity", persist_state="session")
            segments = st.multiselect(
                "Eligible market segments",
                sorted(test[SEG].unique()),
                placeholder="All segments",
                key="eligible",
                persist_state="session",
            )
        with b:
            st.subheader("Choose the objective")
            goal = st.selectbox(
                "Optimize for", ["Value coverage", "Case coverage"], key="goal", persist_state="session"
            )
            strat = st.selectbox(
                "Rank the contact list by",
                list(STRATEGIES),
                index=2,
                key="ranking",
                persist_state="session",
            )
            retained = st.slider(
                "Assumed retention (%)",
                0,
                100,
                20,
                key="retention",
                persist_state="session",
                help="Hypothetical share of reached canceled booking value retained through follow-up.",
            )
        st.caption(
            "Booking value = nightly price × nights. Probability uses the forest estimate. Combined score = probability × booking value. Every eligible booking enters the ranking, including those below the alert threshold."
        )
    t = test[test[SEG].isin(segments)] if segments else test
    n = int(len(t) * (cap / 100))
    if t.empty:
        st.info("No eligible bookings. Clear the market filter.")
        return
    comp, orders = compare_strategies(t, n, retained / 100)
    total = (t[VALUE] * t[Y]).sum()
    row = comp.loc[strat]
    st.caption(
        f"Eligible pool · {len(t):,} reservations out of {len(test):,} test records. {int(t[Y].sum()):,} actual cancellations worth {eur(total, 2)}. Capacity rounds down to {n:,} contacts."
    )
    sample_warning(len(t))
    if n == 0:
        st.warning(
            "This capacity rounds down to zero bookings. Increase the percentage or include more segments."
        )
    if not total or not t[Y].sum():
        st.info("A dash indicates an undefined coverage rate because the eligible total is zero.")
    if n and comp[goal].notna().any():
        best = comp[goal].max()
        winners = comp.index[np.isclose(comp[goal], best, rtol=0, atol=1e-12)].tolist()
        title = " and ".join(winners) + (" tie" if len(winners) > 1 else " leads") + f" at {pct(best)}"
        other = "Case coverage" if goal == "Value coverage" else "Value coverage"
        extra = f"Your list uses <b>{esc(strat.lower())}</b>. It reaches {pct(row[goal])} of the target. Its {other.lower()} is {pct(row[other])}."
        focus("Best observed " + goal.lower() + " · " + str(cap) + "% capacity", title, extra)
    st.header("Your contact list · " + strat)
    kpis(
        ("Bookings to contact", f"{n:,}", f"{cap}% capacity", "people", 0),
        (
            "Cancellations reached",
            f"{int(row.Cancellations):,}",
            pct(row["Case coverage"]) + " of actual cases",
            "cancel",
            3,
        ),
        (
            "Canceled value reached",
            eur(row["Observed (€)"]),
            pct(row["Value coverage"]) + " of canceled value",
            "money",
            4,
        ),
        (
            "Hypothetical retention",
            eur(row["Hypothetical (€)"]),
            f"Assuming {retained}% retention",
            "check",
            1,
        ),
    )
    st.caption(
        "Historical outcomes enter evaluation only after ranking. Reaching a booking means it appears on the contact list. Contact success was never recorded."
    )
    with pane("strategies"):
        st.subheader("Which trade-off fits your objective?")
        fig = go.Figure()
        for f, color in [("Case coverage", BLUE), ("Value coverage", TEAL)]:
            if comp[f].notna().any():
                fig.add_bar(
                    name=f,
                    x=comp[f],
                    y=comp.index,
                    orientation="h",
                    marker_color=color,
                    hovertemplate="%{y} · " + f + " %{x:.2%}<extra></extra>",
                )
        fig.update_yaxes(autorange="reversed")
        if fig.data:
            fig.update_xaxes(
                tickformat=".0%",
                range=[0, min(1, max(0.1, comp[["Case coverage", "Value coverage"]].max().max() * 1.18))],
            )
            plot(fig, "strategy_coverage", 284, "Share reached", legend=True)
        st.caption(
            "Case coverage divides reached cancellations by all eligible cancellations. Value coverage uses the corresponding euro amounts."
        )
        display = comp.reset_index().round(2)
        for f in ["Case coverage", "Value coverage"]:
            display[f] = comp[f].map(pct).values
        table(display)
        other = comp.drop(index=strat)
        diffs = pd.DataFrame(
            {
                "Compared with": other.index,
                "Cases (pp)": 100 * (row["Case coverage"] - other["Case coverage"]),
                "Value (pp)": 100 * (row["Value coverage"] - other["Value coverage"]),
                "Reached (€)": row["Observed (€)"] - other["Observed (€)"],
                "Hypothetical (€)": row["Hypothetical (€)"] - other["Hypothetical (€)"],
            }
        )
        st.caption(
            "Selected ranking minus each alternative. Coverage differences are in percentage points (pp)."
        )
        table(diffs.reset_index(drop=True).round(2))
        download(comp.reset_index(), "Download Strategy Comparison", "strategies")
        st.subheader("What would more capacity buy?")
        which = st.radio(
            "Show cumulative coverage",
            ["Match objective", "Case coverage", "Value coverage"],
            horizontal=True,
            key="gain_type",
            persist_state="session",
        )
        gains(orders, cap, goal if which == "Match objective" else which)
    with pane("finances"):
        st.subheader("What might follow-up retain?")
        st.write(
            "**Expected canceled value** adds the priority scores for the list. **Observed canceled value** adds the booking values of actual cancellations. Only the observed amount is multiplied by the assumed retention rate in this simulation."
        )
        fig = go.Figure()
        for label, c in zip(["Expected (€)", "Observed (€)", "Hypothetical (€)"], [BLUE, ORANGE, TEAL]):
            fig.add_bar(
                x=comp.index,
                y=comp[label],
                name=label,
                marker_color=c,
                hovertemplate="%{x}<br>" + label + " %{y:,.2f}<extra></extra>",
            )
        fig.update_yaxes(tickprefix="€", rangemode="tozero")
        plot(fig, "financial_scenarios", 350, y="Booking value", legend=True)
        scenarios = pd.DataFrame(
            {
                f"Retain {rate}% (€)": comp["Observed (€)"] * rate / 100
                for rate in sorted({10, 20, 30, retained})
            }
        )
        table(scenarios.reset_index().round(2))
        diff = comp.at["Combined score", "Hypothetical (€)"] - comp.at["Probability", "Hypothetical (€)"]
        comparison = f"the combined list implies <b>{eur(abs(diff), 2 if abs(diff) < 1 else 0)} {'more' if diff > 0 else 'less'}</b> retained value than probability alone"
        if abs(diff) < 0.005:
            comparison = "the combined and probability-only lists imply the same retained value"
        note(
            f"At {retained}% assumed retention, {comparison}. This is a hypothetical comparison. Actual contact effectiveness, fees, resale and operating costs were not measured."
        )
    prioritize_list(orders[strat], n, strat)
    with st.expander("Original random and chronological results · Bootstrap intervals"):
        priority_references()
    action_row(4, 6)


# Performance, reliability and sensitivity
def model_comparison():
    g = sheet("Metrik_Model").drop(columns="Model final")
    g["Model"] = g["Model"].replace(
        {
            "Baseline (semua tidak batal)": "Always predict kept",
            "Random Forest (threshold 0.5, pembanding)": "Random Forest · default cutoff",
        }
    )
    g = g.rename(columns={"PR-AUC": "Average precision", "PR-AUC CV": "CV average precision"})
    with pane("models"):
        st.subheader("How do the three models compare?")
        key = st.selectbox(
            "Compare on",
            [
                "F1",
                "Recall",
                "Precision",
                "Accuracy",
                "ROC-AUC",
                "Average precision",
                "Brier",
                "CV average precision",
            ],
            key="metric_choice",
            persist_state="session",
        )
        data = g.iloc[1:4].sort_values(key, ascending=key == "Brier")
        hbars(
            data.Model,
            data[key],
            "benchmark",
            [TEAL if v == "Random Forest" else BLUE for v in data.Model],
            key,
            ".4f",
            unit=True,
        )
        desc = {
            "F1": "F1 balances precision and recall using their harmonic mean.",
            "Recall": "Recall measures the share of actual cancellations caught by the model.",
            "Precision": "Precision measures the share of alerts that turned out to be cancellations.",
            "Accuracy": "Accuracy counts correct predictions for both kept and canceled stays. Always predicting kept already gets many right.",
            "ROC-AUC": "ROC-AUC measures how often a random canceled stay ranks above a kept stay, with half credit for ties.",
            "Average precision": "Average precision summarizes precision as more actual cancellations are retrieved.",
            "Brier": "Brier is the mean squared distance between predicted probabilities and outcomes. Lower is better.",
            "CV average precision": "Five-fold training cross-validation estimates average precision on held-out training folds.",
        }
        st.write(
            f"{desc[key]} **{data.Model.iat[0]}** has the {'lowest' if key == 'Brier' else 'highest'} result ({data[key].iat[0]:.4f})."
        )
        table(g)
        st.caption(
            "Original workbook results. CV uses training folds. Other performance measures use the random test set. The notebook column PR-AUC uses average_precision_score, so this dashboard reports Average Precision (AP)."
        )
        download(g, "Download Model Metrics", "model_metrics")
    with st.expander("Why Random Forest? Model settings and search"):
        st.write(
            "Five stratified folds kept similar class proportions. The study chose the configuration with the highest mean average precision, then optimized each classifier’s threshold on out-of-fold predictions. The test set was held aside."
        )
        table(
            pd.DataFrame(
                {
                    "Model": ["Logistic Regression", "Decision Tree", "Random Forest"],
                    "Chosen parameters": [
                        "C = 100",
                        "Depth 12, minimum leaf size 20",
                        "200 trees, depth 20, minimum leaf size 3",
                    ],
                }
            )
        )
        st.caption(
            "Logistic regression reached the grid’s upper limit for C. The final forest uses seed 42. The application reuses these settings without repeating the grid search."
        )


def change_threshold(v):
    st.session_state["decision_threshold"] = float(v)


def threshold_view(t):
    base = cutoff()
    st.subheader("How many alerts would you act on?")
    st.write(
        "A lower cutoff generally catches more cancellations but also flags more bookings that guests keep. These exploratory choices use the test set. The original cutoff was chosen using training folds only."
    )
    with st.container(horizontal=True):
        st.button(f"Study cutoff · {base:.2f}", key="study_cut", on_click=change_threshold, args=(base,))
        st.button("Standard · 0.50", key="default_cut", on_click=change_threshold, args=(0.50,))
    if "decision_threshold" not in st.session_state:
        change_threshold(base)
    threshold = st.slider(
        "Classification threshold", 0.0, 1.0, step=0.01, key="decision_threshold", persist_state="session"
    )
    m = scores(t, threshold)
    kpis(
        ("Precision", pct(m["Precision"], 2), "Correct among alerts", "check", 1),
        ("Recall", pct(m["Recall"], 2), "Caught among cancellations", "cancel", 3),
        ("Accuracy", pct(m["Accuracy"], 2), "Correct among all stays", "bars", 0),
        ("F1", f"{m['F1']:.4f}", "Balance of precision and recall", "rate", 2),
    )
    if pd.isna(m["Precision"]):
        st.caption("Precision is undefined because this cutoff produced no alerts.")
    a, b = st.columns(2)
    with a, pane("matrix"):
        st.subheader("What did each alert mean?")
        fig = go.Figure(
            go.Heatmap(
                z=[[m["TN"], m["FP"]], [m["FN"], m["TP"]]],
                x=["Kept", "Canceled"],
                y=["Kept", "Canceled"],
                colorscale=[[0, "#d8fbe8"], [1, "#77c4fc"]],
                zmin=0,
                showscale=False,
                xgap=6,
                ygap=6,
                text=[["True negative", "False positive"], ["False negative", "True positive"]],
                texttemplate="%{text}<br><b>%{z:,}</b>",
                textfont=dict(color=NAVY, size=12),
                hovertemplate="Actual %{y}<br>Predicted %{x}<br>%{z:,} bookings<extra></extra>",
            )
        )
        fig.update_yaxes(autorange="reversed")
        plot(fig, "confusion_matrix", 270, "Predicted outcome", "Actual outcome")
        st.caption(
            f"{m['TP']:,} correctly flagged cancellations and {m['TN']:,} correctly identified kept bookings. Staff would receive {m['FP']:,} false alerts and miss {m['FN']:,} cancellations."
        )
    with b, pane("threshold_curve"):
        st.subheader("How does F1 change?")
        values = np.arange(101) / 100
        y = [scores(t, tau)["F1"] for tau in values]
        fig = go.Figure(
            go.Scatter(
                x=values,
                y=y,
                line=dict(color=BLUE, width=3),
                hovertemplate="Cutoff %{x:.2f}<br>F1 %{y:.4f}<extra></extra>",
            )
        )
        fig.add_vline(x=base, line_color=TEAL, line_dash="dash")
        fig.add_scatter(
            x=[threshold],
            y=[m["F1"]],
            mode="markers",
            marker=dict(color=CORAL, size=12),
            hovertemplate="Current F1 %{y:.4f}<extra></extra>",
        )
        fig.update_xaxes(range=[0, 1])
        fig.update_yaxes(range=[0, 1])
        plot(fig, "test_f1", 270, "Cutoff", "Test F1")
        st.caption(
            "The teal line marks the study cutoff. The coral point shows this test scenario. Neither changes the production form or contact ranking."
        )
    report = pd.DataFrame(
        [
            {"Setting": label, "Threshold": val, **scores(t, val)}
            for label, val in [("Selected", threshold), ("Study", base), ("Standard", 0.5)]
        ]
    )
    table(report.round(4))
    download(report, "Download Threshold Comparison", "thresholds")


def reliability(t):
    from sklearn.metrics import roc_curve, precision_recall_curve

    st.subheader("Can the model rank bookings by risk?")
    a, b = st.columns(2)
    with a, pane("roc"):
        st.subheader("ROC curve")
        x, y, _ = roc_curve(t[Y], t.prob)
        f = go.Figure(
            go.Scatter(
                x=x,
                y=y,
                line=dict(color=BLUE, width=3),
                hovertemplate="False alert rate %{x:.1%}<br>Recall %{y:.1%}<extra></extra>",
            )
        )
        f.add_scatter(
            x=[0, 1], y=[0, 1], line=dict(dash="dot", color="#8497b1"), mode="lines", hoverinfo="skip"
        )
        plot(f, "roc", 300, "False positive rate", "Recall", "xy")
        st.caption(
            "The curve above the chance diagonal shows that canceled bookings tend to rank higher. The horizontal axis counts false alerts as a share of kept stays."
        )
    with b, pane("pr"):
        st.subheader("Precision and recall")
        prec, rec, _ = precision_recall_curve(t[Y], t.prob)
        f = go.Figure(
            go.Scatter(
                x=rec,
                y=prec,
                line=dict(color=TEAL, width=3),
                hovertemplate="Recall %{x:.1%}<br>Precision %{y:.1%}<extra></extra>",
            )
        )
        f.add_hline(y=t[Y].mean(), line_color="#8497b1", line_dash="dot")
        plot(f, "precision_recall", 300, "Recall", "Precision", "xy")
        st.caption(
            f"The dashed baseline is the test cancellation rate ({pct(t[Y].mean())}). Catching almost every cancellation requires accepting many more false alerts."
        )
    with pane("reliability"):
        st.subheader("Do the probabilities match actual rates?")
        bins = pd.cut(
            t.prob,
            [0, 0.2, 0.4, 0.6, 0.8, 1],
            include_lowest=True,
            labels=["0–20%", "20–40%", "40–60%", "60–80%", "80–100%"],
        )
        rel = (
            t.groupby(bins, observed=True)
            .agg(Bookings=(Y, "size"), Predicted=("prob", "mean"), Observed=(Y, "mean"))
            .rename_axis("Probability band")
            .reset_index()
        )
        fig = go.Figure(
            go.Scatter(
                x=[0, 1], y=[0, 1], mode="lines", line=dict(dash="dot", color="#8497b1"), hoverinfo="skip"
            )
        )
        fig.add_scatter(
            x=rel.Predicted,
            y=rel.Observed,
            customdata=rel.Bookings,
            mode="lines+markers",
            line_color=BLUE,
            marker_size=11,
            hovertemplate="%{customdata:,} bookings<br>Predicted %{x:.1%}<br>Observed %{y:.1%}<extra></extra>",
        )
        plot(fig, "calibration", 320, "Mean probability", "Observed cancellations", "xy")
        last = rel.iloc[-1]
        note(
            f"Overall mean estimate <b>{pct(t.prob.mean(), 2)}</b> versus <b>{pct(t[Y].mean(), 2)}</b> observed. In the highest band, {int(last.Bookings):,} bookings averaged {pct(last.Predicted)} predicted and {pct(last.Observed)} observed. Points above the diagonal indicate underestimated risk."
        )
        table(rel.round(4))
        st.caption(
            "Bins include the upper endpoint. Values are proportions. The first band also includes zero."
        )
        st.write(
            "The study tested isotonic calibration, a way to adjust probabilities. On out-of-fold training predictions, Brier error fell from **0.1147 to 0.1139**. The improvement of 0.0008 fell short of the study’s 0.002 rule. The final forest keeps its original probabilities."
        )
    st.caption(
        "Curves use the rebuilt Random Forest. Only summary metrics are shown for the other classifiers because their complete probability vectors were not exported."
    )


def errors(t):
    st.subheader("Which cancellations went undetected?")
    rows = []
    for name, x in t.groupby(SEG):
        m = scores(x, cutoff())
        rows.append(
            {
                "Segment": name,
                "Bookings": len(x),
                "Canceled": x[Y].sum(),
                "Alerts": m["TP"] + m["FP"],
                **{k: m[k] for k in ["Precision", "Recall", "F1"]},
            }
        )
    comp = pd.DataFrame(rows)
    chart = comp[comp.Canceled > 0]
    f = go.Figure()
    for field, c in zip(["Precision", "Recall"], [BLUE, TEAL]):
        f.add_bar(
            x=chart[field],
            y=chart.Segment,
            orientation="h",
            name=field,
            marker_color=c,
            hovertemplate="%{y} · " + field + " %{x:.2%}<extra></extra>",
        )
    plot(f, "segment_recall_precision", 330, percent="x", legend=True)
    table(comp.round(4))
    st.caption(
        "Only segments with actual cancellations enter the plot. Blank precision means no alerts, and blank recall means no actual cancellations. The notebook displayed zero for undefined precision."
    )
    online = comp.set_index("Segment").Recall
    st.write(
        f"At the original threshold, recall was **{pct(online.get('Online'))} online** and **{pct(online.get('Offline'))} offline**. Training mix and reservation characteristics vary by channel. Check offline and corporate bookings manually before relying on alerts."
    )
    aviation = t[t[SEG] == "Aviation"]
    st.warning(
        f"Aviation has only {len(aviation):,} test bookings and {int(aviation[Y].sum())} cancellation. It is too small for a dependable channel comparison."
    )
    canceled = t.loc[t[Y] == 1]
    group = np.where(canceled.prob >= cutoff(), "Detected", "Missed")
    data = canceled.groupby(group)[[L, PRICE, REQ, PC]].mean().rename(columns=FIELDS)
    st.subheader("What did missed bookings look like?")
    table(data.rename_axis("Cancellation").reset_index().round(2))
    if len(data) == 2:
        note(
            f"Missed cancellations averaged <b>{data.loc['Missed', FIELDS[L]]:.2f} days</b> of lead time versus <b>{data.loc['Detected', FIELDS[L]]:.2f}</b> for detected cases. A short booking window can still end in cancellation."
        )
    download(comp, "Download Segment Diagnostics", "segments")


def method():
    journey(
        [
            "Collect data",
            "Check quality",
            "Prepare features",
            "Remove duplicates",
            "Split train and test",
            "Select features",
            "Compare models",
            "Tune cutoff",
            "Evaluate",
            "Prioritize",
        ],
        5,
    )
    d = population(VERSION)
    b, tr, te = model_rows(VERSION)
    kpis(
        ("Source bookings", f"{len(d):,}", pct(d[Y].mean()) + " canceled", "calendar", 0),
        ("Modeling records", f"{len(b):,}", pct(b[Y].mean()) + " canceled", "list", 1),
        ("Training split", f"{len(tr):,}", pct(b.iloc[tr][Y].mean()) + " canceled", "bars", 2),
        ("Test split", f"{len(te):,}", pct(b.iloc[te][Y].mean()) + " canceled", "check", 4),
    )
    st.write(
        f"All IDs are distinct. For modeling, the notebook kept the first record per combination of the 14 final inputs and outcome. The {len(d) - len(b):,} removed records contained proportionally more cancellations. This explains the lower cancellation rate after deduplication. The full population remains available for descriptive work."
    )
    with st.expander("Feature selection · 16 candidates or 14 predictors?", expanded=True):
        table(
            pd.DataFrame(
                {
                    "Inputs": ["All 16", "14 without calendar"],
                    "Random CV F1": [0.7362, 0.7162],
                    "Random CV recall": [0.7664, 0.7544],
                    "Random CV ROC-AUC": [0.9079, 0.8927],
                    "Chronological F1": [0.6028, 0.6658],
                }
            )
        )
        st.write(
            "The original screening forest used 100 trees, class weighting and at least three samples per leaf. Month and day helped in random folds but hurt when validating on later arrivals within the training set. The final classifier excludes those fields, year, ID, outcome, profile and booking value."
        )
        st.caption(
            "Nine numerical features are standardized. Five categorical features use one-hot encoding with the first level dropped. Both transformations are fitted on training records only."
        )
    with st.expander("Class imbalance · Compare training strategies"):
        # Executed out-of-fold results, notebook 7.2, preliminary model settings.
        results = [
            ("Original", "Logistic Regression", 0.8584, 0.7200, 0.1334, 0.6332, 0.6679, 0.33),
            ("Original", "Decision Tree", 0.8797, 0.7788, 0.1186, 0.7015, 0.7081, 0.35),
            ("Original", "Random Forest", 0.8913, 0.8020, 0.1150, 0.7030, 0.7189, 0.39),
            ("Class weights", "Logistic Regression", 0.8587, 0.7180, 0.1542, 0.6673, 0.6700, 0.54),
            ("Class weights", "Decision Tree", 0.8791, 0.7776, 0.1380, 0.6948, 0.7083, 0.64),
            ("Class weights", "Random Forest", 0.8925, 0.7977, 0.1285, 0.7162, 0.7194, 0.55),
            ("SMOTE", "Logistic Regression", 0.8585, 0.7182, 0.1537, 0.6665, 0.6708, 0.55),
            ("SMOTE", "Decision Tree", 0.8789, 0.7747, 0.1358, 0.7049, 0.7115, 0.60),
            ("SMOTE", "Random Forest", 0.8903, 0.7914, 0.1260, 0.7145, 0.7166, 0.54),
        ]
        st.write(
            "Class weighting penalizes errors on the smaller class more strongly. SMOTE generates additional minority examples during training. These alternatives were compared in the notebook only."
        )
        table(
            pd.DataFrame(
                results,
                columns=["Balance", "Model", "ROC-AUC", "AP", "Brier", "F1 at 0.50", "Best F1", "Cutoff"],
            )
        )
        st.caption(
            "Mean tuned F1 was 0.6983 with original proportions, 0.6993 with class weights and 0.6996 with SMOTE. The best gain of 0.0013 was below the study’s 0.01 decision rule."
        )
    st.subheader("What holds up under changed conditions?")
    r = sheet("Uji_Ketahanan").rename(
        columns={"uji": "Evaluation", "n_uji": "Test rows", "Penurunan F1": "F1 drop", "PR-AUC": "AP"}
    )
    r["Evaluation"] = r.Evaluation.map(
        {
            "Split acak, data unik": "Random · deduplicated",
            "Split acak, dengan duplikat": "Random · repeats kept",
            "Urutan waktu, data unik": "Later arrivals",
            "Tanpa special request": "No requests feature",
        }
    )
    hbars(
        ["Random", "Repeats kept", "Later arrivals", "No requests field"],
        r.F1,
        "sensitivity",
        [BLUE, TEAL, ORANGE, CORAL],
        "F1",
        ".4f",
        True,
    )
    table(r)
    st.write(
        "Retaining repeated observations may make random testing look too favorable. The chronological test uses the last fifth by arrival date. Its lower F1 suggests the model can weaken as booking patterns change."
    )
    st.write(
        "The biggest drop follows removing requests. Their timestamps are unknown. If some were added after booking, the field may reveal information unavailable at scoring time. Check the timing before using this model in a hotel."
    )
    download(r, "Download Robustness Tests", "robustness")


def performance():
    heading(
        "T3 · Evaluation",
        "Model performance",
        "How well does a cancellation alert work? Start with the original test results, then explore the rebuilt model’s decisions on the same reservations.",
    )
    ref = sheet("Metrik_Model").set_index("Model").loc["Random Forest"]
    kpis(
        ("F1 score", f"{ref.F1:.4f}", "Precision–recall balance", "bars", 0),
        ("Precision", pct(ref.Precision, 2), "Alerts that were correct", "check", 1),
        ("Recall", pct(ref.Recall, 2), "Cancellations detected", "cancel", 3),
        ("Average precision", f"{ref['PR-AUC']:.4f}", "Ranking across cutoffs", "list", 2),
    )
    st.caption(
        f"Original Random Forest · threshold {ref.Threshold:.2f} · accuracy {pct(ref.Accuracy, 2)} · ROC-AUC {ref['ROC-AUC']:.4f} · Brier error {ref.Brier:.4f}."
    )
    view = st.segmented_control(
        "Evaluation view",
        ["Compare models", "Threshold lab", "Reliability", "Errors", "Importance", "Study design"],
        default="Compare models",
        required=True,
        key="performance_view",
        persist_state="session",
        label_visibility="collapsed",
    )
    if view == "Compare models":
        model_comparison()
    elif view == "Study design":
        method()
    else:
        bundle = get_model()
        if not bundle:
            return
        model, t, m, checks = bundle
        st.caption(
            f"Rebuilt model · {len(t):,} random test bookings · {sum(bool(v) for v in checks.values())} of {len(checks)} available validation checks passed."
        )
        if view == "Threshold lab":
            threshold_view(t)
        elif view == "Reliability":
            reliability(t)
        elif view == "Errors":
            errors(t)
        else:
            st.subheader("Which inputs did the forest use most?")
            importance(model, "global_importance")
        with st.expander("Reproduction checks"):
            table(
                pd.DataFrame(
                    {
                        "Compared with workbook": list(checks),
                        "Result": ["Match" if v else "Review" for v in checks.values()],
                    }
                )
            )
            table(pd.DataFrame([m]).round(4))
            st.caption(
                "The app checks split membership before fitting. Comparisons allow for workbook rounding. The ranked excerpt is checked against predictions, never used to train or rank the test set."
            )
    with st.expander("Limitations before operational use"):
        st.write(
            "Repeated records, a short arrival period, changing demand and uncertain request timestamps limit generalization. Recheck calibration and missed cancellations for future periods and other hotels. Prediction alone cannot establish whether contacting a guest prevents cancellation."
        )
    action_row(4, 5, 7)


# About
DICTIONARY = {
    ID: (
        "Text",
        "Unique reservation reference. A guest could have several bookings.",
        "Joins and audit checks",
    ),
    A: ("Integer", "Adults recorded on the stay.", "Party composition"),
    C: ("Integer", "Children recorded on the stay.", "Party composition"),
    WE: ("Integer", "Nights on Saturday or Sunday.", "Weekend part of the stay"),
    WD: ("Integer", "Nights from Monday to Friday.", "Weekday part of the stay"),
    NIGHTS: ("Integer", "Weekday plus weekend nights.", "Stay length and booking value"),
    MEAL: (
        "Category",
        "Meal package selected by the guest. The rare third plan is grouped as Other.",
        "Package comparison",
    ),
    PARK: ("Binary", "Whether a car parking space is needed.", "Guest requirements"),
    ROOM: ("Category", "Reserved room code. Room type 3 is grouped as Other.", "Room mix"),
    L: ("Integer", "Days from making a reservation to arrival.", "Advance booking window"),
    GROUP: ("Category", "0–7, 8–30, 31–90, 91–180 or over 180 days.", "Descriptive lead-time comparison"),
    YEAR: ("Integer", "Recorded arrival year.", "Period coverage and chronological testing"),
    MONTH: ("Integer", "Recorded month from 1 to 12.", "Monthly trends, excluded from final prediction"),
    DAY: (
        "Integer",
        "Day of month as recorded, from 1 to 31.",
        "Calendar checks, excluded from final prediction",
    ),
    VALID: (
        "Binary",
        "Whether the three arrival fields form a valid date.",
        "Makes invalid dates traceable",
    ),
    SEG: (
        "Category",
        "Reservation market segment, including online and offline channels.",
        "Distribution channel mix",
    ),
    REP: ("Binary", "Whether the guest has a prior booking.", "Guest history"),
    PC: ("Integer", "Number of earlier bookings canceled by this guest.", "Past cancellations"),
    PK: ("Integer", "Number of earlier bookings this guest kept.", "Past completed bookings"),
    PRICE: ("Decimal", "Average room price per night in euros.", "Nightly rate and value calculation"),
    VALUE: (
        "Decimal",
        "Average nightly rate multiplied by total nights.",
        "Exposure for priority ranking",
    ),
    REQ: (
        "Integer",
        "Number of special requests. Recording time is unknown.",
        "Service preferences and risk indicator",
    ),
    STATUS: (
        "Category",
        "Original recorded outcome, either canceled or kept.",
        "Outcome used for descriptive comparisons",
    ),
    Y: (
        "Binary",
        "1 for a cancellation and 0 for a kept booking.",
        "Model target and retrospective evaluation",
    ),
    DUP: (
        "Binary",
        "Later occurrence of identical final predictors and outcome.",
        "Excluded from modeling only",
    ),
    USED: (
        "Binary",
        "Record retained for the modeling population.",
        "Separates modeling and descriptive rows",
    ),
    K: (
        "Integer label",
        "K-Prototypes membership from 0 through 5.",
        "Descriptive profile, excluded from classifier",
    ),
    PART: (
        "Category",
        "Random training or test membership.",
        "Checks that the original split is preserved",
    ),
}


def dictionary():
    st.header("Variable dictionary")
    query = (
        st.text_input(
            "Search by name or meaning",
            placeholder="Try lead time, price or profile",
            key="dictionary_search",
        )
        .strip()
        .casefold()
    )
    both = st.toggle(
        "Show original workbook identifiers",
        key="identifiers",
        help="Technical source column names are preserved verbatim for reproducibility.",
    )
    original = (
        sheet("Data_Dictionary").kolom.tolist() if "Data_Dictionary" in TABLES else list(DICTIONARY)
    )
    keys = [
        f
        for f in original
        if f in DICTIONARY and query in " ".join([f, FIELDS[f], *DICTIONARY[f]]).casefold()
    ]
    if not keys:
        st.info("No variable matches this search.")
        return
    selected = st.selectbox("Variable", keys, format_func=FIELDS.get, key="dictionary_field")
    typ, meaning, role = DICTIONARY[selected]
    with pane("variable"):
        st.subheader(FIELDS[selected])
        st.write(f"**{typ}** · {meaning}")
        st.write(f"**Analytical use** · {role}.")
        st.caption(
            "Included in the 14 final predictors."
            if selected in FEATURES
            else "Excluded from the 14 final predictors."
        )
        if both:
            st.code(selected, language=None)
    rows = pd.DataFrame(
        [[FIELDS[v], v, *DICTIONARY[v]] for v in keys],
        columns=["Variable", "Original identifier", "Type", "Definition", "Analytical use"],
    )
    if not both:
        rows = rows.drop(columns="Original identifier")
    table(rows)
    download(rows, "Download Dictionary", "dictionary")


def about():
    heading(
        "About StayInsight",
        "Hotel Reservation Cancellations",
        "Booking Profiles, Risk Prediction, and Value-Based Follow-Up Prioritization",
    )
    focus(
        "Research question",
        "Which reservations deserve a second look?",
        "A canceled stay can leave a room empty, and staff time is limited. This project examines which bookings tend to cancel and compares two follow-up goals, reaching more cases and reaching more booking value.",
    )
    for i, (col, title, desc) in enumerate(
        zip(
            st.columns(3),
            ["Booking segmentation", "Cancellation patterns", "Prediction and priorities"],
            [
                "Describe similar reservations with mixed numerical and categorical data.",
                "Test associations and find recurring combinations of booking conditions.",
                "Evaluate a classifier and simulate limited contact capacity.",
            ],
        )
    ):
        with col, pane("goal" + str(i)):
            st.html(f'<div class="eyebrow">Objective T{i + 1}</div>')
            st.subheader(title)
            st.write(desc)
            link(i + 2 if i < 2 else 5)
    d = population(VERSION)
    st.header("About the reservations")
    st.write(
        f"The workbook contains **{len(d):,} bookings**. Valid arrival dates run from **{d.arrival.min():%d %B %Y} to {d.arrival.max():%d %B %Y}**. Each row is one reservation. Booking IDs do not identify unique guests. The original source does not specify the hotel’s name, location or data collection dates."
    )
    st.markdown(
        "The study credits [Hotel Reservations Dataset](https://www.kaggle.com/datasets/ahsan81/hotel-reservations-classification-dataset) on Kaggle, uploaded by **Ahsan Raza** under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). Prices are in euros. The project grouped rare categories, derived fields and added quality flags, model splits and profile labels."
    )
    with st.expander("Data quality and cleaning decisions"):
        st.write(
            "The original file had 19 columns, unique booking IDs and no missing fields. The study retained implausible dates, zero prices, zero nights, zero adults and statistical outliers. Exact date filters exclude invalid dates when a shorter period is requested."
        )
        if "DQ_Log" in TABLES:
            dq = sheet("DQ_Log")
            names = [
                "Original reservations",
                "Original columns",
                "Missing cells",
                "Repeated IDs",
                "Invalid arrival dates",
                "Zero price",
                "Zero nights",
                "Zero adults",
                "Meal plan 3 grouped as Other",
                "Room type 3 grouped as Other",
                "Lead-time outliers",
                "Price outliers",
                "Repeated rows ignoring ID",
                "Repeats removed for modeling",
                "Groups with conflicting outcomes",
                "Modeling rows",
                "Full cancellation rate (%)",
                "Model cancellation rate (%)",
            ]
            if len(dq) == len(names):
                table(pd.DataFrame({"Quality check": names, "Study result": dq.jumlah}), 18)
        st.write(
            "The 37 invalid dates are recorded as 29 February 2018. Year and month remain available. Matching reservations could represent different guests. Deduplication applies only to modeling and training-set statistical tests."
        )
    dictionary()
    st.header("From the workbook to a follow-up decision")
    journey(
        [
            "Review arrival records",
            "Group similar bookings",
            "Find cancellation patterns",
            "Fit the classifier",
            "Rank the contact list",
        ],
        5,
    )
    st.write(
        "K-Prototypes describes six profiles. Statistical tests and mutual information identify individual associations. Apriori finds combinations. The app trains the selected 200-tree Random Forest once per cache and applies its original threshold. Ranking compares value, probability and their product."
    )
    with st.expander("Reproducibility and responsible use"):
        st.write(
            "The initial analysis and research results come from the executed project notebook and its 16-sheet export. The app checks the shuffled training and test membership against the workbook. It recovers numerical centroids and categorical modes from historical memberships instead of searching for a new grouping."
        )
        st.write(
            "Compare cases and value separately. Consider reconfirming advance bookings while giving guests a chance to update details. Keep staff review for uncertain alerts. Check when requests become available and reassess results on a recent period before transferring this approach to another hotel."
        )
        st.write(
            "The historical data contain no contact experiment. Measure incremental retained stays and staff time in a pilot. Account for resale, fees and costs before estimating any financial benefit."
        )
    with pane("credits"):
        st.subheader("Project team")
        st.write("**Final Project — Data Mining and Visualization K**")
        st.write("Institut Teknologi Sepuluh Nopember")
        st.markdown("**Lecturer**  \nLecturer Name")
        st.markdown("**Team members**  \nMember Name 1  \nMember Name 2  \nMember Name 3")
    action_row(0, 1, 6)


def main():
    global TABLES, ROUTES
    st.set_page_config(
        page_title="StayInsight · Reservation analytics",
        page_icon="🏨",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    st.html(CSS + (DARK if st.context.theme.type == "dark" else ""))
    functions = [home, explore, profiles, risk, lab, priority, performance, about]
    ROUTES = [
        st.Page(f, title=PAGES[i], url_path=SLUGS[i], default=i == 0) for i, f in enumerate(functions)
    ]
    page = st.navigation(ROUTES, position="hidden")
    i = PAGES.index(page.title)
    with st.container(
        key="navigation", horizontal=True, vertical_alignment="center", horizontal_alignment="distribute"
    ):
        art(LOGO, width="content")
        with st.container(key="desktopNav", horizontal=True, width="content"):
            for j, target in enumerate(ROUTES):
                with st.container(key="now" if i == j else "nav" + str(j), width="content"):
                    st.page_link(target, label=SHORT[j], width="content")
        with st.container(key="mobileNav", width=220):
            sel = st.selectbox(
                "Navigate to", PAGES, index=i, key="select_page_" + str(i), label_visibility="collapsed"
            )
            if sel != PAGES[i]:
                st.switch_page(ROUTES[PAGES.index(sel)])
    if not VERSION:
        st.error(
            "Workbook missing. Put Hotel_Reservations_Bersih.xlsx beside app.py in the repository and reload."
        )
        return
    try:
        TABLES = summaries(VERSION)
        if len(TABLES) < len(SMALL):
            st.warning(
                "Some research sheets are missing. Restore the original 16-sheet workbook to enable all views."
            )
        page.run()
    except Exception:
        LOG.exception("Cannot render %s", page.title)
        st.error(
            "This view could not be loaded. Check that the original workbook has all 16 sheets and the app uses the pinned package versions. You can still open other sections."
        )
    st.html(
        '<div class="foot"><b>StayInsight</b> &nbsp; · &nbsp; Understand bookings. Anticipate cancellations. Prioritize smarter.<br>Final Project — Data Mining and Visualization K &nbsp; · &nbsp; Institut Teknologi Sepuluh Nopember</div>'
    )


if __name__ == "__main__":
    main()

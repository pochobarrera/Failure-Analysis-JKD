"""
RCM Toolkit — Unified Streamlit App
Two tools in one:
  1. Failure Mode Extraction  (Pulse CMMS  → AI-powered failure mode tagging)
  2. Failure Analysis         (MinVu CMMS  → MTTR / RCM classification chart)
"""

import io, time, warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
warnings.filterwarnings("ignore")

# ══════════════════════════════════════════════════════════════════════════════
#  PAGE CONFIG & GLOBAL CSS
# ══════════════════════════════════════════════════════════════════════════════

st.set_page_config(
    page_title="RCM Toolkit",
    page_icon="⚙️",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600;700&family=IBM+Plex+Sans:wght@300;400;500;600&display=swap');

html, body, [class*="css"] { font-family: 'IBM Plex Sans', sans-serif; }
.stApp { background: #080c14; }

section[data-testid="stSidebar"] {
    background: #0d1220 !important;
    border-right: 1px solid #1c2340;
}
section[data-testid="stSidebar"] * { color: #a0aec0; }

div[data-testid="metric-container"] {
    background: #0d1220; border: 1px solid #1c2340;
    border-radius: 10px; padding: 16px !important;
}
div[data-testid="metric-container"] label {
    color: #4a6fa5 !important;
    font-family: 'IBM Plex Mono', monospace !important;
    font-size: 10px !important; letter-spacing: 0.1em; text-transform: uppercase;
}
div[data-testid="metric-container"] [data-testid="metric-value"] {
    color: #e2e8f0 !important;
    font-family: 'IBM Plex Mono', monospace !important; font-size: 1.7rem !important;
}

h1 { font-family: 'IBM Plex Mono', monospace !important; color: #e2e8f0 !important; letter-spacing: -0.02em; }
h2, h3 { font-family: 'IBM Plex Mono', monospace !important; color: #90cdf4 !important; font-weight: 600 !important; }

[data-baseweb="tab-list"] {
    background: #0d1220; border-radius: 10px; padding: 4px; border: 1px solid #1c2340;
}
[data-baseweb="tab"] {
    color: #4a6fa5 !important; border-radius: 8px !important;
    font-family: 'IBM Plex Mono', monospace !important; font-size: 13px !important;
}
[aria-selected="true"] { background: #1a3a6b !important; color: #90cdf4 !important; }

[data-testid="stFileUploader"] {
    background: #0d1220; border: 2px dashed #1a3a6b; border-radius: 12px; padding: 8px;
}

.stButton > button {
    background: linear-gradient(135deg, #1a3a6b, #2b6cb0) !important;
    color: #e2e8f0 !important; border: none !important; border-radius: 8px !important;
    font-family: 'IBM Plex Mono', monospace !important; font-size: 13px !important;
    padding: 10px 28px !important; letter-spacing: 0.04em;
}
.stButton > button:hover { opacity: 0.85; }

[data-testid="stDownloadButton"] > button {
    background: linear-gradient(135deg, #1a5f4a, #276749) !important;
    color: #e2e8f0 !important; border: none !important; border-radius: 8px !important;
    font-family: 'IBM Plex Mono', monospace !important; font-size: 13px !important;
    padding: 10px 28px !important; width: 100%;
}

[data-testid="stTextInput"] input {
    background: #0d1220 !important; border: 1px solid #1c2340 !important;
    color: #e2e8f0 !important; border-radius: 8px !important;
    font-family: 'IBM Plex Mono', monospace !important;
}

.stAlert { border-radius: 10px !important; }
[data-testid="stDataFrame"] { border-radius: 10px; overflow: hidden; }
hr { border-color: #1c2340 !important; }
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
#  SHARED EXCEL STYLE HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _side(s="thin", c="000000"): return Side(style=s, color=c)
BORDER   = Border(left=_side(), right=_side(), top=_side(), bottom=_side())
BORDER_M = Border(left=_side("medium"), right=_side("medium"),
                  top=_side("medium"),  bottom=_side("medium"))
def _fill(h): return PatternFill("solid", fgColor=h)

HDR_FILL  = _fill("1F4E79"); ALT_FILL = _fill("D6E4F0"); TOTAL_FILL = _fill("D9E1F2")
NEW_FILL  = _fill("E2EFDA"); ERR_FILL = _fill("FCE4D6")
HDR_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
BODY_FONT = Font(name="Arial", size=10)
BOLD_FONT = Font(bold=True, name="Arial", size=10)
NEW_FONT  = Font(name="Arial", size=10, color="375623")

def _hdr(ws, row, c1, c2):
    for c in range(c1, c2+1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL; cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

def _dcell(ws, row, col, alt=False, bold=False, align="center",
           fmt=None, new_col=False, error=False):
    cell = ws.cell(row=row, column=col)
    if error:      cell.fill = ERR_FILL
    elif new_col:  cell.fill = NEW_FILL
    elif alt:      cell.fill = ALT_FILL
    else:          cell.fill = _fill("FFFFFF")
    cell.font = NEW_FONT if new_col else (BOLD_FONT if bold else BODY_FONT)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = BORDER
    if fmt: cell.number_format = fmt


# ══════════════════════════════════════════════════════════════════════════════
#  UI HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def section_header(emoji, title, subtitle=""):
    st.markdown(f"""
    <div style='background:linear-gradient(90deg,#0d1220,#080c14);
                border-left:3px solid #2b6cb0;padding:14px 20px;
                border-radius:0 10px 10px 0;margin:28px 0 14px;'>
      <div style='font-family:"IBM Plex Mono",monospace;color:#90cdf4;
                  font-size:16px;font-weight:600;'>{emoji} {title}</div>
      {"" if not subtitle else f"<div style='color:#4a6fa5;font-size:12px;margin-top:4px;'>{subtitle}</div>"}
    </div>""", unsafe_allow_html=True)

def cards_row(cards):
    html = "<div style='display:flex;gap:10px;flex-wrap:wrap;margin:12px 0 20px;'>"
    for label, value, unit, color in cards:
        html += f"""
        <div style='background:#0d1220;border:1px solid {color};border-radius:10px;
                    padding:14px 18px;flex:1;min-width:130px;'>
          <div style='color:#4a6fa5;font-size:10px;text-transform:uppercase;
                      letter-spacing:.1em;font-family:"IBM Plex Mono",monospace;
                      margin-bottom:5px;'>{label}</div>
          <div style='color:#e2e8f0;font-size:20px;font-weight:700;
                      font-family:"IBM Plex Mono",monospace;'>{value}</div>
          {"" if not unit else f"<div style='color:#4a6fa5;font-size:11px;margin-top:3px;'>{unit}</div>"}
        </div>"""
    st.markdown(html + "</div>", unsafe_allow_html=True)

def limit_badges(rl, ml, al):
    html = "<div style='display:flex;gap:10px;flex-wrap:wrap;margin:12px 0 20px;'>"
    for label, value, unit, color in [
        ("🔴 Reliability Limit",     f"{rl:.3f}", "events / system",       "#c53030"),
        ("🔵 Maintainability Limit", f"{ml:.3f}", "hrs",                   "#2b6cb0"),
        ("🟣 Availability Limit",    f"{al:.3f}", "hrs · events / system", "#6b46c1"),
    ]:
        html += f"""
        <div style='background:#0d1220;border:1px solid {color};border-radius:10px;
                    padding:14px 20px;flex:1;min-width:180px;'>
          <div style='color:#4a6fa5;font-size:10px;text-transform:uppercase;
                      letter-spacing:.1em;font-family:"IBM Plex Mono",monospace;
                      margin-bottom:5px;'>{label}</div>
          <div style='color:#e2e8f0;font-size:22px;font-weight:700;
                      font-family:"IBM Plex Mono",monospace;'>{value}</div>
          <div style='color:#4a6fa5;font-size:11px;margin-top:3px;'>{unit}</div>
        </div>"""
    st.markdown(html + "</div>", unsafe_allow_html=True)

def success_box(title, body):
    st.markdown(f"""
    <div style='background:#0d1220;border:1px solid #276749;border-radius:10px;
                padding:16px 22px;margin-top:12px;'>
      <div style='color:#68d391;font-family:"IBM Plex Mono",monospace;
                  font-size:13px;font-weight:700;'>✅ {title}</div>
      <div style='color:#a0aec0;font-size:13px;margin-top:6px;
                  line-height:1.7;'>{body}</div>
    </div>""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
#  TOOL 1 — FAILURE MODE EXTRACTION  (Pulse CMMS)
# ══════════════════════════════════════════════════════════════════════════════

BREAKDOWN_FILTER = "BREAKDOWN MAINTENANCE"
FM_MODEL         = "claude-sonnet-4-6"

SYSTEM_PROMPT = """\
You are a maintenance reliability engineer specialising in failure mode extraction
for heavy mining equipment (draglines, shovels, trucks, excavators).

Your task is to extract a single, concise failure mode from a work order.

RULES:
1. Format: <Part> <Mode> due to <Cause>
   - Part: generalised physical component — no position numbers, no LHS/RHS,
     no #1/#2/#3. E.g. "Lip Shroud" not "Position #3 Lip Shroud".
   - Mode: what happened (failed, damaged, overheated, seized, cracked,
     leaking, binding, lost, tripped, sparking, not rotating, missing).
   - Cause: root cause found (lubrication loss, contamination, wear, fatigue,
     electrical fault, incorrect setting, blockage, unknown).
2. Maximum 10 words total.
3. No position numbers, side indicators, or specific system letters
   (System B → Lube System; Generator 1 → Generator).
4. If cause unknown write "Unknown Cause".
5. Return ONLY the failure mode string — no explanation, no punctuation at end.

EXAMPLES:
  Quicktip failed due to Wear
  Lip Shroud failed due to Wear
  Hoist Sheave binding due to Lubrication Loss
  PCR Room overheated due to Air Conditioning Fault
  Drag Rope damaged due to Fatigue
  Lube Pump failed due to Mechanical Failure
  Hoist Generator overtemperature due to Unknown Cause
  Bucket cracked due to Fatigue
"""

def _extract_one(client, wo_title, job_desc, work_done) -> str:
    prompt = (f"Work Order Title: {wo_title}\n"
              f"Job Description: {job_desc}\n"
              f"Work Done: {work_done}\n\nExtract the failure mode:")
    for attempt in range(3):
        try:
            msg = client.messages.create(
                model=FM_MODEL, max_tokens=120, system=SYSTEM_PROMPT,
                messages=[{"role": "user", "content": prompt}],
            )
            return msg.content[0].text.strip()
        except Exception as e:
            if attempt < 2: time.sleep(2 * (attempt + 1))
    return "EXTRACTION FAILED"

def _build_fm_excel(df) -> bytes:
    cols     = list(df.columns)
    fm_col_i = cols.index("Failure Mode") + 1
    wb = Workbook(); ws = wb.active; ws.title = "Failure Analysis"
    ws.append(cols); _hdr(ws, 1, 1, len(cols)); ws.row_dimensions[1].height = 30
    mask_bd = df["Work Order Type Description"].str.upper().str.strip() == BREAKDOWN_FILTER
    for r_idx, (i, row) in enumerate(df.iterrows(), start=2):
        alt   = (r_idx % 2 == 0)
        is_bd = mask_bd.loc[i]
        has_fm = bool(str(row["Failure Mode"]).strip())
        err   = is_bd and not has_fm
        for c_idx, col in enumerate(cols, start=1):
            val = row[col]
            if hasattr(val, "strftime"): val = val.strftime("%Y-%m-%d %H:%M") if pd.notna(val) else ""
            elif pd.isna(val): val = ""
            ws.cell(row=r_idx, column=c_idx, value=val)
            is_new = (c_idx == fm_col_i)
            _dcell(ws, r_idx, c_idx,
                   alt=alt and not is_new and not err,
                   new_col=is_new and is_bd,
                   error=err and is_new, align="left")
        ws.row_dimensions[r_idx].height = 40 if is_bd else 18
    widths = {
        "Work Order Number":18,"Plant Unit Number":16,"Plant Unit Description":24,
        "Unit Short Description":18,"Shift":8,"Work Order Title":35,
        "Work Order Type":14,"Work Order Type Description":22,"Raised Date":16,
        "Raised Reading":14,"Finished Date":16,"Finished Reading":14,
        "Closed Date":16,"Closed Reading":14,"Sub-Assembly Description":24,
        "Job Description":40,"Work Done":40,"Failure Mode":42,
    }
    for c_idx, col in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = widths.get(col, 18)
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    buf = io.BytesIO(); wb.save(buf); buf.seek(0); return buf.read()

def render_tool1():
    section_header("🔑", "API Key", "Required to call Claude AI — get yours free at console.anthropic.com")
    api_key = st.text_input("Anthropic API Key", type="password",
                             placeholder="sk-ant-...",
                             help="Free key at console.anthropic.com · Your 69 rows cost ~$0.10")

    section_header("📁", "Upload Pulse Export", "Excel file exported from Pulse CMMS")
    uploaded = st.file_uploader("Drop your Pulse export here", type=["xlsx"], key="tool1_upload")

    if not uploaded:
        st.info("Upload your Pulse CMMS export to get started.")
        return

    df   = pd.read_excel(uploaded, engine="openpyxl")
    mask = df["Work Order Type Description"].str.upper().str.strip() == BREAKDOWN_FILTER
    bd_df = df[mask]

    section_header("📋", "File Preview")
    cards_row([
        ("Total Rows",     f"{len(df):,}",      "",               "#2b6cb0"),
        ("Breakdown Rows", f"{len(bd_df):,}",   "to process",     "#c53030"),
        ("Other WO Types", f"{(~mask).sum():,}", "preserved",      "#276749"),
        ("Columns",        f"{len(df.columns)}","",               "#6b46c1"),
    ])

    tab_bd, tab_all = st.tabs(["🔧 Breakdown Work Orders", "📄 All Data"])
    with tab_bd:
        avail = [c for c in ["Work Order Number","Work Order Title",
                              "Work Order Type Description","Job Description","Work Done"]
                 if c in df.columns]
        st.dataframe(bd_df[avail].reset_index(drop=True), use_container_width=True, hide_index=True)
    with tab_all:
        st.dataframe(df, use_container_width=True, hide_index=True)

    section_header("🤖", "AI Extraction",
                   "Claude analyses each breakdown WO and returns: Part – Mode due to Cause")

    if not api_key:
        st.warning("Enter your Anthropic API key above before running.")
        return

    if st.button("▶ Run Failure Mode Extraction", key="run_fm"):
        import anthropic
        try:
            client = anthropic.Anthropic(api_key=api_key)
        except Exception as e:
            st.error(f"Could not initialise API client: {e}"); return

        df_out  = df.copy()
        df_out["Failure Mode"] = ""
        bd_idx  = df_out[mask].index.tolist()
        progress = st.progress(0)
        status   = st.empty()
        log_box  = st.empty()
        log_rows = []

        for i, idx in enumerate(bd_idx, start=1):
            row = df_out.loc[idx]
            wo  = str(row.get("Work Order Title", ""))
            jd  = str(row.get("Job Description",  ""))
            wd  = str(row.get("Work Done",        ""))
            status.markdown(
                f"<div style='font-family:IBM Plex Mono,monospace;color:#90cdf4;"
                f"font-size:12px;'>Processing {i}/{len(bd_idx)} — {wo[:65]}</div>",
                unsafe_allow_html=True)
            fm = _extract_one(client, wo, jd, wd)
            df_out.at[idx, "Failure Mode"] = fm
            log_rows.append({"#": i, "Work Order Title": wo[:55], "Failure Mode": fm})
            progress.progress(i / len(bd_idx))
            log_box.dataframe(pd.DataFrame(log_rows), use_container_width=True, hide_index=True)
            time.sleep(0.25)

        status.empty()
        ok  = sum(1 for r in log_rows if r["Failure Mode"] not in ("", "EXTRACTION FAILED"))
        err = len(log_rows) - ok
        cards_row([
            ("Processed",       f"{len(bd_idx)}", "",             "#2b6cb0"),
            ("Modes Extracted", f"{ok}",          "green cells",  "#276749"),
            ("Review Needed",   f"{err}",          "orange cells", "#c53030"),
        ])
        excel_bytes = _build_fm_excel(df_out)
        fname = uploaded.name.rsplit(".", 1)[0] + "_failure_modes.xlsx"
        st.download_button("⬇️ Download Excel Report", data=excel_bytes, file_name=fname,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        success_box("Extraction complete", f"File ready: <b>{fname}</b>")


# ══════════════════════════════════════════════════════════════════════════════
#  TOOL 2 — FAILURE ANALYSIS  (MinVu CMMS)
# ══════════════════════════════════════════════════════════════════════════════

def _load_minvu(f):
    df = pd.read_excel(f, engine="openpyxl")
    df.columns = [c.strip() for c in df.columns]
    rename = {}
    for col in df.columns:
        low = col.lower()
        if "reason"    in low:                rename[col] = "Reason"
        elif "duration" in low:               rename[col] = "Duration (hrs)"
        elif "equipment" in low:              rename[col] = "Equipment ID"
        elif "start"   in low:               rename[col] = "Start Timestamp"
        elif "end"     in low:               rename[col] = "End Timestamp"
        elif "time"    in low and "cat" in low: rename[col] = "Time Category"
    df.rename(columns=rename, inplace=True)
    if "Duration (hrs)" not in df.columns:
        raise ValueError("Cannot find a Duration column. Check your MinVu export.")
    df["Duration (hrs)"] = pd.to_numeric(df["Duration (hrs)"], errors="coerce").fillna(0)
    return df

def _pivots(df):
    eq = df.groupby("Equipment ID").size().reset_index(name="Event Count").sort_values("Event Count", ascending=False)
    rc = df.groupby("Reason").size().reset_index(name="Count of Events").sort_values("Count of Events", ascending=False)
    rs = df.groupby("Reason")["Duration (hrs)"].sum().reset_index(name="Sum of Duration (hrs)").sort_values("Sum of Duration (hrs)", ascending=False)
    return eq, rc, rs

def _mttr(rc, rs):
    m = rc.merge(rs, on="Reason", how="outer").fillna(0)
    m = m.sort_values("Count of Events", ascending=False).reset_index(drop=True)
    m.insert(0, "#", range(1, len(m)+1))
    m.rename(columns={"Reason":"Row Labels","Count of Events":"Event Count"}, inplace=True)
    m["MTTR"] = m.apply(lambda r: r["Sum of Duration (hrs)"]/r["Event Count"] if r["Event Count"]>0 else 0, axis=1)
    return m[["#","Row Labels","Sum of Duration (hrs)","Event Count","MTTR"]]

def _limits(mt):
    td = mt["Sum of Duration (hrs)"].sum()
    te = mt["Event Count"].sum()
    ns = len(mt)
    rl = te/ns if ns>0 else 0
    ml = td/te if te>0 else 0
    return td, te, ns, rl, ml, rl*ml

def _make_chart(mt, rl, ml, al, figsize=(13, 8)):
    max_x = mt["Event Count"].max()
    max_y = mt["MTTR"].max()
    x_curve = np.linspace(0.5, max_x*1.5, 400)
    y_curve = al / x_curve
    x_min, x_max = 0.5, max_x*2.5
    y_min, y_max = 0.05, max_y*3.0

    fig, ax = plt.subplots(figsize=figsize, facecolor="#080c14")
    ax.set_facecolor("#0d1220")

    ax.fill_between([x_min,rl], y_min,ml,  color="#1a3a2a", alpha=0.7)
    ax.fill_between([rl,x_max], y_min,ml,  color="#3a1a0a", alpha=0.5)
    ax.fill_between([x_min,rl], ml,y_max,  color="#0a1a3a", alpha=0.6)
    ax.fill_between([rl,x_max], ml,y_max,  color="#2a0a1a", alpha=0.5)

    ax.plot(x_curve, y_curve, color="#9f7aea", lw=2, ls="--",
            label=f"Availability Limit = {al:.2f}", zorder=3)
    ax.axvline(rl, color="#fc8181", lw=1.8, ls="-.",
               label=f"Reliability Limit = {rl:.2f}", zorder=3)
    ax.axhline(ml, color="#63b3ed", lw=1.8, ls="-.",
               label=f"Maintainability Limit = {ml:.2f} hrs", zorder=3)

    pt = {"no_issue":"#68d391","chronic":"#f6ad55","acute":"#63b3ed","both":"#fc8181"}
    for _, row in mt.iterrows():
        x, y = row["Event Count"], row["MTTR"]
        if y==0 or x==0: continue
        c = (pt["no_issue"] if x<=rl and y<=ml else
             pt["chronic"]  if x>rl  and y<=ml else
             pt["acute"]    if x<=rl and y>ml  else pt["both"])
        ax.scatter(x, y, color=c, s=110, zorder=5, edgecolors="#080c14", lw=1)
        ax.annotate(row["Row Labels"], (x, y), textcoords="offset points", xytext=(7,4),
                    fontsize=8, color="#e2e8f0",
                    bbox=dict(boxstyle="round,pad=0.25", fc="#0d1220", alpha=0.85, ec="none"))

    def ql(txt, x, y, col):
        ax.text(x, y, txt, fontsize=9, color=col, fontweight="bold",
                ha="center", va="center", alpha=0.4)

    if all(v>0 for v in [x_min, rl, y_min, ml]):
        ql("✔ No Issues",     np.exp((np.log(x_min)+np.log(rl))/2), np.exp((np.log(y_min)+np.log(ml))/2), "#68d391")
        ql("⚠ Chronic",       np.exp((np.log(rl)+np.log(x_max))/2), np.exp((np.log(y_min)+np.log(ml))/2), "#f6ad55")
        ql("⚠ Acute",         np.exp((np.log(x_min)+np.log(rl))/2), np.exp((np.log(ml)+np.log(y_max))/2), "#63b3ed")
        ql("✖ Acute+Chronic", np.exp((np.log(rl)+np.log(x_max))/2), np.exp((np.log(ml)+np.log(y_max))/2), "#fc8181")

    ax.set_xscale("log"); ax.set_yscale("log")
    ax.set_xlim(x_min, x_max); ax.set_ylim(y_min, y_max)
    ax.xaxis.set_major_formatter(ticker.ScalarFormatter())
    ax.yaxis.set_major_formatter(ticker.ScalarFormatter())
    ax.set_xlabel("Number of Failures (Event Count)", fontsize=11, labelpad=8, color="#a0aec0")
    ax.set_ylabel("MTTR – Mean Time To Repair (hrs)", fontsize=11, labelpad=8, color="#a0aec0")
    ax.set_title("Failure Mode Classification – RCM Analysis\n"
                 "(Log-Log Scale · Reliability / Maintainability / Availability Limits)",
                 fontsize=13, fontweight="bold", pad=14, color="#e2e8f0", fontfamily="monospace")
    ax.tick_params(colors="#4a6fa5")
    for sp in ax.spines.values(): sp.set_edgecolor("#1c2340")
    ax.grid(True, which="both", ls="--", lw=0.4, alpha=0.3, color="#4a6fa5")
    ax.legend(loc="upper right", fontsize=9, framealpha=0.9, fancybox=True,
              labelcolor="#e2e8f0", facecolor="#0d1220", edgecolor="#1a3a6b")
    plt.tight_layout()
    return fig

def _build_fa_excel(df, eq, rc, rs, mt, td, te, ns, rl, ml, al, curve_df, chart_png):
    wb = Workbook(); wb.remove(wb.active)

    ws = wb.create_sheet("Raw Data")
    hdrs = list(df.columns); ws.append(hdrs); _hdr(ws,1,1,len(hdrs))
    for ri, row in enumerate(df.itertuples(index=False), 2):
        alt = ri%2==0
        for ci,val in enumerate(row,1):
            ws.cell(row=ri,column=ci,value=val); _dcell(ws,ri,ci,alt=alt,align="left")
    for cc in ws.columns:
        mx=max((len(str(c.value)) if c.value else 0) for c in cc)
        ws.column_dimensions[get_column_letter(cc[0].column)].width=min(mx+3,35)
    ws.freeze_panes="A2"

    ws2=wb.create_sheet("Pivot Analysis")
    def wblock(ws,title,dataframe,sr,sc):
        ws.cell(row=sr,column=sc,value=title).font=Font(bold=True,name="Arial",size=11,color="1F4E79")
        ws.cell(row=sr,column=sc).fill=_fill("D6E4F0")
        ws.merge_cells(start_row=sr,start_column=sc,end_row=sr,end_column=sc+len(dataframe.columns)-1)
        ws.cell(row=sr,column=sc).alignment=Alignment(horizontal="center")
        hr=sr+1
        for ci,col in enumerate(dataframe.columns,sc): ws.cell(row=hr,column=ci,value=col)
        _hdr(ws,hr,sc,sc+len(dataframe.columns)-1)
        for ri,row in enumerate(dataframe.itertuples(index=False),hr+1):
            alt=ri%2==0
            for ci,val in enumerate(row,sc):
                ws.cell(row=ri,column=ci,value=val)
                _dcell(ws,ri,ci,alt=alt,fmt="#,##0.00" if isinstance(val,float) else None)
    wblock(ws2,"Equipment ID – Event Count",eq,1,1)
    wblock(ws2,"Reason – Count of Events",rc,1,4)
    wblock(ws2,"Reason – Sum of Duration (hrs)",rs,1,7)
    for cc in ws2.columns:
        mx=max((len(str(c.value)) if c.value else 0) for c in cc)
        ws2.column_dimensions[get_column_letter(cc[0].column)].width=min(mx+3,40)
    ws2.freeze_panes="A2"

    ws3=wb.create_sheet("MTTR Summary")
    ws3["A1"]="MTTR & Failure Classification Summary"
    ws3["A1"].font=Font(bold=True,color="FFFFFF",name="Arial",size=13)
    ws3["A1"].fill=_fill("1F4E79")
    ws3["A1"].alignment=Alignment(horizontal="center",vertical="center")
    ws3.merge_cells("A1:E1"); ws3.row_dimensions[1].height=24
    for ci,h in enumerate(["#","Row Labels (System)","Sum of Duration (hrs)","Event Count","MTTR (hrs)"],1):
        ws3.cell(row=2,column=ci,value=h)
    _hdr(ws3,2,1,5)
    for ri,row in enumerate(mt.itertuples(index=False),3):
        alt=ri%2==0
        for ci,val in enumerate(row,1):
            ws3.cell(row=ri,column=ci,value=val)
            nf="#,##0.00" if ci in(3,5) else ("#,##0" if ci==4 else None)
            _dcell(ws3,ri,ci,alt=alt,fmt=nf,align="left" if ci==2 else "center")
    nr=3+len(mt)
    ws3.cell(row=nr,column=2,value="TOTALS"); ws3.cell(row=nr,column=3,value=td); ws3.cell(row=nr,column=4,value=te)
    for c in range(1,6):
        cell=ws3.cell(row=nr,column=c); cell.fill=TOTAL_FILL; cell.font=BOLD_FONT
        cell.alignment=Alignment(horizontal="center",vertical="center"); cell.border=BORDER_M
    ws3.cell(row=nr,column=3).number_format="#,##0.00"; ws3.cell(row=nr,column=4).number_format="#,##0"
    def lrow(row,label,val,col,fhex,fmt="#,##0.00"):
        ws3.cell(row=row,column=2,value=label); ws3.cell(row=row,column=col,value=val)
        for c in range(1,6):
            cell=ws3.cell(row=row,column=c); cell.fill=_fill(fhex); cell.font=BOLD_FONT
            cell.alignment=Alignment(horizontal="center",vertical="center"); cell.border=BORDER
        ws3.cell(row=row,column=col).number_format=fmt
    lrow(nr+1,"Reliability Limit  (Total Events / # Systems)",rl,4,"FCE4D6")
    lrow(nr+2,"Maintainability Limit  (Total Duration / Total Events)",ml,5,"E2EFDA")
    lrow(nr+3,"Availability Limit  (Rel. Limit × Main. Limit)",al,3,"FFF2CC")
    ws3.column_dimensions["A"].width=6; ws3.column_dimensions["B"].width=45
    ws3.column_dimensions["C"].width=22; ws3.column_dimensions["D"].width=14
    ws3.column_dimensions["E"].width=14; ws3.freeze_panes="A3"
    csc,csr=7,2
    ws3.cell(row=csr,column=csc,value="Availability Curve Data").font=Font(bold=True,name="Arial",size=11,color="1F4E79")
    ws3.cell(row=csr,column=csc).fill=_fill("D6E4F0")
    ws3.merge_cells(start_row=csr,start_column=csc,end_row=csr,end_column=csc+1)
    ws3.cell(row=csr+1,column=csc,value="# Failures (X)"); ws3.cell(row=csr+1,column=csc+1,value="MTTR Curve (Y)")
    _hdr(ws3,csr+1,csc,csc+1)
    for ri,row in enumerate(curve_df.itertuples(index=False),csr+2):
        alt=ri%2==0
        ws3.cell(row=ri,column=csc,value=row[0]); ws3.cell(row=ri,column=csc+1,value=row[1])
        _dcell(ws3,ri,csc,alt=alt,fmt="#,##0"); _dcell(ws3,ri,csc+1,alt=alt,fmt="#,##0.00")
    ws3.column_dimensions[get_column_letter(csc)].width=18
    ws3.column_dimensions[get_column_letter(csc+1)].width=18
    img=XLImage(io.BytesIO(chart_png)); img.width=900; img.height=560
    ws3.add_image(img,f"A{nr+6}")
    buf=io.BytesIO(); wb.save(buf); buf.seek(0); return buf.read()

def render_tool2():
    section_header("📁", "Upload MinVu Export", "Excel file exported from MinVu CMMS")
    uploaded = st.file_uploader("Drop your MinVu export here", type=["xlsx"], key="tool2_upload")
    if not uploaded:
        st.info("Upload your MinVu CMMS export to get started.")
        return

    try:
        df = _load_minvu(uploaded)
    except Exception as e:
        st.error(f"❌ Could not load file: {e}"); return

    eq, rc, rs          = _pivots(df)
    mt                  = _mttr(rc, rs)
    td, te, ns, rl, ml, al = _limits(mt)
    x_c                 = np.arange(1, int(mt["Event Count"].max())+1, dtype=float)
    curve_df            = pd.DataFrame({"# Failures (X)": x_c, "MTTR Curve (Y)": al/x_c})

    section_header("📊", "Key Metrics")
    cards_row([
        ("Total Records",  f"{len(df):,}",                   "", "#2b6cb0"),
        ("Systems",        f"{ns}",                           "", "#276749"),
        ("Equipment IDs",  f"{df['Equipment ID'].nunique()}", "", "#6b46c1"),
        ("Total Duration", f"{td:,.1f}",                      "hrs", "#c05621"),
        ("Total Events",   f"{int(te):,}",                    "", "#c53030"),
    ])

    section_header("📐", "Analysis Limits")
    limit_badges(rl, ml, al)

    tab1, tab2, tab3, tab4 = st.tabs(
        ["📈 Classification Chart","📋 MTTR Table","🔄 Pivot Analysis","📄 Raw Data"])

    with tab1:
        fig = _make_chart(mt, rl, ml, al)
        st.pyplot(fig, use_container_width=True); plt.close(fig)

    with tab2:
        disp = mt.copy()
        disp["Sum of Duration (hrs)"] = disp["Sum of Duration (hrs)"].round(2)
        disp["MTTR"] = disp["MTTR"].round(2)
        st.dataframe(disp, use_container_width=True, hide_index=True)
        st.markdown("**Totals & Limits**")
        st.dataframe(pd.DataFrame([
            {"Label":"TOTALS",                "Duration (hrs)":round(td,2),"Events":int(te),"Value":""},
            {"Label":"Reliability Limit",     "Duration (hrs)":"",         "Events":round(rl,3),"Value":"events/system"},
            {"Label":"Maintainability Limit", "Duration (hrs)":"",         "Events":"",    "Value":f"{round(ml,3)} hrs"},
            {"Label":"Availability Limit",    "Duration (hrs)":round(al,3),"Events":"",    "Value":"hrs·events/system"},
        ]), use_container_width=True, hide_index=True)

    with tab3:
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown("**Equipment ID – Event Count**")
            st.dataframe(eq, use_container_width=True, hide_index=True)
        with c2:
            st.markdown("**Reason – Count of Events**")
            st.dataframe(rc, use_container_width=True, hide_index=True)
        with c3:
            st.markdown("**Reason – Sum of Duration (hrs)**")
            rs2 = rs.copy(); rs2["Sum of Duration (hrs)"] = rs2["Sum of Duration (hrs)"].round(2)
            st.dataframe(rs2, use_container_width=True, hide_index=True)

    with tab4:
        st.dataframe(df, use_container_width=True, hide_index=True)

    section_header("💾", "Export Excel Report")
    with st.spinner("Building Excel report…"):
        buf2 = io.BytesIO()
        fig_e = _make_chart(mt, rl, ml, al, figsize=(13,8))
        fig_e.savefig(buf2, format="png", dpi=150, bbox_inches="tight", facecolor="#080c14")
        plt.close(fig_e)
        excel = _build_fa_excel(df, eq, rc, rs, mt, td, te, ns, rl, ml, al, curve_df, buf2.getvalue())

    fname = uploaded.name.rsplit(".",1)[0] + "_failure_analysis.xlsx"
    dl_col, _, _ = st.columns([1,2,2])
    with dl_col:
        st.download_button("⬇️ Download Excel Report", data=excel, file_name=fname,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ══════════════════════════════════════════════════════════════════════════════
#  SIDEBAR & ROUTING
# ══════════════════════════════════════════════════════════════════════════════

with st.sidebar:
    st.markdown("""
    <div style='padding:8px 0 24px;'>
      <div style='font-family:"IBM Plex Mono",monospace;color:#4a6fa5;
                  font-size:10px;letter-spacing:.15em;text-transform:uppercase;
                  margin-bottom:6px;'>Reliability Engineering</div>
      <div style='font-family:"IBM Plex Mono",monospace;color:#e2e8f0;
                  font-size:22px;font-weight:700;line-height:1.2;'>RCM<br>Toolkit</div>
    </div>""", unsafe_allow_html=True)

    st.markdown("### 🛠 Select Tool")
    tool = st.radio("", [
        "🔍 Failure Mode Extraction  (Pulse)",
        "📊 Failure Analysis  (MinVu)",
    ], label_visibility="collapsed")

    st.markdown("---")
    st.markdown("""
    <div style='font-family:"IBM Plex Mono",monospace;color:#4a6fa5;font-size:10px;line-height:2;'>
    <b style='color:#718096;'>TOOL 1 — Pulse CMMS</b><br>
    · Upload Pulse export<br>
    · AI extracts failure modes<br>
    · Download tagged Excel<br><br>
    <b style='color:#718096;'>TOOL 2 — MinVu CMMS</b><br>
    · Upload MinVu export<br>
    · MTTR · RCM chart<br>
    · Reliability limits<br>
    · Download full report
    </div>""", unsafe_allow_html=True)

    st.markdown("---")
    st.markdown("<div style='font-family:IBM Plex Mono,monospace;color:#2d3748;font-size:10px;'>RCM Toolkit v2.0</div>",
                unsafe_allow_html=True)

if "Extraction" in tool:
    st.markdown("""
    <h1 style='font-size:1.9rem;margin-bottom:2px;'>🔍 Failure Mode Extraction</h1>
    <p style='color:#4a6fa5;margin-top:0;font-size:14px;'>
    Pulse CMMS · AI-powered · Format: <code>Part – Mode due to Cause</code></p>""",
    unsafe_allow_html=True)
    render_tool1()
else:
    st.markdown("""
    <h1 style='font-size:1.9rem;margin-bottom:2px;'>📊 Failure Analysis</h1>
    <p style='color:#4a6fa5;margin-top:0;font-size:14px;'>
    MinVu CMMS · MTTR · RCM Classification · Reliability / Maintainability / Availability</p>""",
    unsafe_allow_html=True)
    render_tool2()

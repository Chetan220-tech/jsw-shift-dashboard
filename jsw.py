"""
Shift-wise Temperature & Humidity Dashboard  (v2)
-------------------------------------------------
Run:  streamlit run app.py

Shifts: A = 07:00 AM-03:00 PM | B = 03:00 PM-11:00 PM | C = 11:00 PM-07:00 AM (next day)
Input : Excel (.xlsx/.xls/.xlsm) or CSV - upload it in the sidebar.
Output: Dashboard for ONE selected shift date + export to Excel, PDF, Web page, PowerPoint.
"""
import io
import datetime as dt
from string import Template

import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

SHIFT_INFO = {"A": ("1st shift", 0), "B": ("2nd shift", 8), "C": ("3rd shift", 16)}   # name, hours after 07:00
COLORS = {"A": "#2E86DE", "B": "#F39C12", "C": "#8E44AD"}
METRICS = [("Temperature", "Temp", "°C", "🌡️"), ("Humidity", "Humidity", "%RH", "💧")]

THEMES = {
    "Light": dict(bg="#F4F6FA", card="#FFFFFF", text="#1F2937", muted="#64748B", border="#E2E8F0", grid="#EEF1F5",
                  accent="#2563EB", sidebar="#FFFFFF", input="#FFFFFF", soft="#F1F5F9", thbg="#1E293B",
                  h1="#1E3A8A", h2="#2563EB", max="#DC2626", min="#2563EB", shade=0.07, scheme="light"),
    "Dark": dict(bg="#0B1220", card="#172033", text="#E5E7EB", muted="#94A3B8", border="#2B3A55", grid="#26324A",
                 accent="#60A5FA", sidebar="#0F172A", input="#0B1220", soft="#0F172A", thbg="#334155",
                 h1="#0F172A", h2="#1D4ED8", max="#F87171", min="#60A5FA", shade=0.14, scheme="dark"),
}

# Plotly toolbar: zoom, pan, zoom in/out, autoscale, reset axes, download PNG - always visible
PLOT_CFG = {"displayModeBar": True, "displaylogo": False, "scrollZoom": True, "responsive": True,
            "doubleClick": "reset+autosize", "toImageButtonOptions": {"format": "png", "scale": 2}}


def fmt_dt(x):      # 07-Dec-2026 07:00 AM
    return x.strftime("%Y-%m-%d %H:%M:%S")


def fmt_t(x):       # 10:32 AM, 07-Dec
    return x.strftime("%Y-%m-%d %H:%M:%S")


# ----------------------------------------------------------------------------
# 1. LOAD + CLEAN
# ----------------------------------------------------------------------------
def _is_header(text: str) -> bool:
    t = text.lower()
    return "time" in t and "temp" in t and "humid" in t


def load_data(src, name=None) -> pd.DataFrame:
    name = (name or str(src)).lower()
    if name.endswith((".csv", ".txt")):
        raw = src.read() if hasattr(src, "read") else open(src, "rb").read()
        lines = raw.decode("utf-8-sig", errors="ignore").splitlines()
        idx = next((i for i, l in enumerate(lines) if _is_header(l)), None)
        if idx is None:
            raise ValueError("Could not find a header row with Time / Temperature / Humidity.")
        df = pd.read_csv(io.StringIO("\n".join(lines[idx:])))
    else:
        df = None
        for _, raw in pd.read_excel(src, sheet_name=None, header=None).items():
            for i in range(min(len(raw), 200)):
                if _is_header(" ".join(map(str, raw.iloc[i].tolist()))):
                    df = raw.iloc[i + 1:].copy()
                    df.columns = [str(c) for c in raw.iloc[i]]
                    break
            if df is not None:
                break
        if df is None:
            raise ValueError("Could not find a header row with Time / Temperature / Humidity.")
    cols = {}
    for c in df.columns:
        lc = str(c).lower()
        if "time" in lc and "Time" not in cols:
            cols["Time"] = c
        elif "temp" in lc and "Temperature" not in cols:
            cols["Temperature"] = c
        elif "humid" in lc and "Humidity" not in cols:
            cols["Humidity"] = c
    df = df[[cols["Time"], cols["Temperature"], cols["Humidity"]]].copy()
    df.columns = ["Time", "Temperature", "Humidity"]
    df["Time"] = pd.to_datetime(df["Time"], errors="coerce")
    df["Temperature"] = pd.to_numeric(df["Temperature"], errors="coerce")
    df["Humidity"] = pd.to_numeric(df["Humidity"], errors="coerce")
    df = df.dropna().sort_values("Time").reset_index(drop=True)
    if df.empty:
        raise ValueError("No valid data rows found.")
    return df


# ----------------------------------------------------------------------------
# 2. SHIFT LOGIC + STATISTICS
# ----------------------------------------------------------------------------
def add_shift(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    h = df["Time"].dt.hour
    df["Shift"] = np.select([(h >= 7) & (h < 15), (h >= 15) & (h < 23)], ["A", "B"], "C")
    df["Shift Date"] = (df["Time"] - pd.Timedelta(hours=7)).dt.date   # 00:00-06:59 -> previous day's shift C
    return df


def shift_window(d, s):
    start = dt.datetime.combine(d, dt.time(7)) + dt.timedelta(hours=SHIFT_INFO[s][1])
    return start, start + dt.timedelta(hours=8)


def summarize_day(df, d, interval) -> pd.DataFrame:
    rows = []
    tol = interval * 1.5
    for s in "ABC":
        g = df[df["Shift"] == s]
        if g.empty:
            continue
        a, b = shift_window(d, s)
        r = {"Shift": s, "Shift Start": a, "Shift End": b, "First Reading": g["Time"].min(),
             "Last Reading": g["Time"].max(), "Readings": len(g)}
        r["Status"] = "Complete" if (r["First Reading"] - a <= tol and b - r["Last Reading"] <= tol) else "Partial data"
        for col, lab, _, _ in METRICS:
            for kind, v in (("Max", g[col].max()), ("Min", g[col].min())):
                ts = g.loc[g[col] == v, "Time"]
                r[f"{lab} {kind}"] = v
                r[f"{lab} {kind} At"] = ts.iloc[0]
                r[f"{lab} {kind} More"] = len(ts) - 1
                r[f"{lab} {kind} All"] = ", ".join(fmt_t(x) for x in ts)
        rows.append(r)
    return pd.DataFrame(rows)


def rows_for(summ, lab):
    head = ["Shift", "Shift start", "Shift end", "Max", "Max at", "Min", "Min at"]
    rows = []
    for _, r in summ.iterrows():
        def at(k):
            n = r[f"{lab} {k} More"]
            return fmt_t(r[f"{lab} {k} At"]) + (f" (+{n} more)" if n else "")
        rows.append([f"Shift {r['Shift']}", fmt_dt(r["Shift Start"]), fmt_dt(r["Shift End"]),
                     r[f"{lab} Max"], at("Max"), r[f"{lab} Min"], at("Min")])
    return head, rows


# ----------------------------------------------------------------------------
# 3. STYLE (CSS, cards, tables)
# ----------------------------------------------------------------------------
CONTENT_CSS = Template("""
.hdr{background:linear-gradient(135deg,$h1,$h2);padding:18px 24px;border-radius:14px;margin-bottom:18px}
.hdr .ht{margin:0;font-size:24px;font-weight:700;color:#fff !important}
.hdr .hs{margin:4px 0 0;font-size:14px;color:#E0E7FF !important}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(290px,1fr));gap:16px;margin-bottom:18px}
.card{background:$card;border:1px solid $border;border-top:5px solid var(--c);border-radius:14px;padding:16px 18px;box-shadow:0 2px 10px rgba(0,0,0,.08)}
.ch{display:flex;align-items:center;gap:10px;margin-bottom:12px}
.badge{width:40px;height:40px;border-radius:10px;background:var(--c);color:#fff !important;font-weight:800;font-size:20px;display:flex;align-items:center;justify-content:center}
.ct{font-weight:700;font-size:17px;color:$text !important}
.cs{font-size:12px;color:$muted !important}
.tag{margin-left:auto;font-size:11px;font-weight:600;padding:3px 9px;border-radius:99px;border:1px solid}
.ok{color:#16A34A !important;border-color:#16A34A}
.warn{color:#D97706 !important;border-color:#D97706}
.win{display:grid;grid-template-columns:1fr 1fr;gap:10px;background:$soft;border-radius:10px;padding:10px 12px;margin-bottom:10px}
.lbl{font-size:10px;letter-spacing:.08em;color:$muted !important;text-transform:uppercase;font-weight:600}
.val{font-weight:600;font-size:13px;color:$text !important}
.mt{font-size:12px;font-weight:700;margin:12px 0 6px;color:$muted !important;text-transform:uppercase;letter-spacing:.05em}
.mm{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.box{border-radius:10px;padding:10px 12px;border:1px solid $border;background:$card}
.box.mx{border-left:5px solid $max}
.box.mn{border-left:5px solid $min}
.big{font-size:26px;font-weight:800;line-height:1.15;color:$text !important}
.big small{font-size:13px;font-weight:600;color:$muted !important}
.sub{font-size:12px;color:$muted !important;margin-top:2px}
.more{text-decoration:underline dotted;cursor:help}
.foot{font-size:11px;color:$muted !important;margin-top:12px;border-top:1px solid $border;padding-top:8px}
.dinfo{background:$soft;border:1px solid $border;border-radius:10px;padding:10px 12px;margin-bottom:8px}
.dinfo .val{margin-bottom:6px}
.dlsub{text-align:center;font-size:12px;margin-top:6px;color:$muted !important}
.rng{background:$soft;border:1px solid $border;border-radius:10px;padding:10px 12px;font-size:13px;line-height:1.7}
.rng b{color:$text !important}
.sec{font-size:18px;font-weight:700;margin:14px 0 8px;color:$text !important}
.tw{overflow:auto;max-height:520px;border:1px solid $border;border-radius:10px;margin-bottom:14px}
table.t{border-collapse:collapse;width:100%;font-size:13px;background:$card}
table.t th{position:sticky;top:0;background:$thbg;color:#fff !important;padding:9px 10px;text-align:center;white-space:nowrap}
table.t td{padding:7px 10px;border-bottom:1px solid $border;text-align:center;white-space:nowrap;color:$text !important}
table.t tr:nth-child(even) td{background:$soft}
""")

APP_CSS = Template("""
:root{color-scheme:$scheme}
html,body,.stApp,[data-testid="stApp"],[data-testid="stAppViewContainer"],[data-testid="stMain"],
[data-testid="stMainBlockContainer"],[data-testid="stBottom"],[data-testid="stBottomBlockContainer"]{background:$bg !important}
[data-testid="stHeader"],[data-testid="stToolbar"],[data-testid="stDecoration"],[data-testid="stStatusWidget"]{background:$bg !important}
[data-testid="stHeader"] *,[data-testid="stToolbar"] *{color:$text !important}
.block-container{padding-top:2.5rem;max-width:1400px}
[data-testid="stSidebar"],[data-testid="stSidebarContent"],[data-testid="stSidebarHeader"],
[data-testid="stSidebarUserContent"]{background:$sidebar !important}
[data-testid="stSidebar"]{border-right:1px solid $border}
section[data-testid="stSidebar"]{min-width:330px}
[data-testid="stSidebar"] *{color:$text}
.stApp p,.stApp label,.stApp li,.stApp h1,.stApp h2,.stApp h3,.stApp [data-testid="stCaptionContainer"]{color:$text}
[data-testid="stCaptionContainer"] *{color:$muted !important}
input{background:$input !important;color:$text !important}
div[data-baseweb="input"],div[data-baseweb="input"]>div{background:$input !important}
[data-testid="stSelectbox"] div{background-color:$input !important;color:$text !important}
[data-testid="stSelectbox"] [data-baseweb="select"]>div{border:1px solid $border !important;border-radius:8px}
[data-testid="stSelectbox"] svg{fill:$text !important}
[data-testid="stSelectbox"] input{-webkit-text-fill-color:$text !important}
[data-testid="stSelectboxVirtualDropdown"]{background:$card !important;border:1px solid $border;border-radius:10px;box-shadow:0 8px 24px rgba(0,0,0,.35)}
[data-testid="stSelectboxVirtualDropdown"] [role="option"],[data-testid="stSelectboxVirtualDropdown"] [role="option"] *{color:$text !important;background:transparent !important}
[data-testid="stSelectboxVirtualDropdown"] [role="option"]:hover,[data-testid="stSelectboxVirtualDropdown"] [role="option"][aria-selected="true"],
[data-testid="stSelectboxVirtualDropdown"] [role="option"][data-focused="true"]{background:$soft !important}
div[data-baseweb="popover"],div[data-baseweb="popover"]>div,div[data-baseweb="menu"],ul[role="listbox"]{background:$card !important;color:$text !important}
li[role="option"]{background:$card !important;color:$text !important}
li[role="option"]:hover,li[role="option"][aria-selected="true"]{background:$soft !important}
[data-testid="stFileUploaderDropzone"]{background:$input !important;border:1px dashed $border}
[data-testid="stFileUploaderDropzone"] *{color:$text !important}
[data-testid="stFileUploaderDropzone"] button{background:$card !important;border:1px solid $border}
[data-testid="stFileChip"],[data-testid="stFileChip"] *{background:$card !important;color:$text !important}
[data-testid="stFileUploader"] small,[data-testid="stFileUploaderFile"] *{color:$muted !important}
div[data-baseweb="tab-list"]{background:transparent !important;gap:6px}
div[data-baseweb="tab-border"]{background:$border !important}
button[data-baseweb="tab"]{background:transparent !important}
button[data-baseweb="tab"] p{color:$muted !important;font-weight:600}
button[data-baseweb="tab"][aria-selected="true"] p{color:$accent !important}
[data-testid="stPlotlyChart"]{background:$card !important;border:1px solid $border;border-radius:12px;overflow:hidden}
[data-testid="stAlert"]{background:$soft;border:1px solid $border}
[data-testid="stAlert"] *{color:$text !important}
.st-key-dl_x,.st-key-dl_p,.st-key-dl_h,.st-key-dl_o,[data-testid="stDownloadButton"],.stDownloadButton{width:100% !important;max-width:100% !important}
.stDownloadButton button{width:100%;height:58px;border:0 !important;border-radius:12px;color:#fff;
 box-shadow:0 3px 10px rgba(0,0,0,.20);transition:transform .15s,box-shadow .15s,filter .15s}
.stDownloadButton button:hover{transform:translateY(-2px);box-shadow:0 8px 18px rgba(0,0,0,.30);filter:brightness(1.1)}
.stDownloadButton button *{color:#fff !important;font-size:15px !important;font-weight:700 !important}
.st-key-dl_x button{background:linear-gradient(135deg,#166534,#22C55E) !important}
.st-key-dl_p button{background:linear-gradient(135deg,#991B1B,#EF4444) !important}
.st-key-dl_h button{background:linear-gradient(135deg,#1E40AF,#3B82F6) !important}
.st-key-dl_o button{background:linear-gradient(135deg,#9A3412,#F97316) !important}
""")




def css_for(theme, with_app=True):
    th = THEMES[theme]
    return (APP_CSS.substitute(th) if with_app else "") + CONTENT_CSS.substitute(th)


def html_table(head, rows):
    h = "".join(f"<th>{c}</th>" for c in head)
    b = "".join("<tr>" + "".join(f"<td>{v}</td>" for v in r) + "</tr>" for r in rows)
    return f'<div class="tw"><table class="t"><thead><tr>{h}</tr></thead><tbody>{b}</tbody></table></div>'


def header_html(d, name, n, rng=""):
    return (f'<div class="hdr"><div class="ht">🌡️ Shift-wise Temperature &amp; Humidity Report</div>'
            f'<div class="hs">Shift date: <b>{d.strftime("%A, %Y-%m-%d")}</b> &nbsp;•&nbsp; File: {name} '
            f'&nbsp;•&nbsp; {n} readings{rng}</div></div>')


def _box(r, lab, kind, unit):
    n = r[f"{lab} {kind} More"]
    more = f' <span class="more" title="{r[f"{lab} {kind} All"]}">+{n} more</span>' if n else ""
    return (f'<div class="box {"mx" if kind == "Max" else "mn"}"><div class="lbl">{kind.upper()}IMUM</div>'
            f'<div class="big">{r[f"{lab} {kind}"]:g}<small> {unit}</small></div>'
            f'<div class="sub">⏱ {fmt_t(r[f"{lab} {kind} At"])}{more}</div></div>')


def cards_html(summ):
    out = []
    for _, r in summ.iterrows():
        s = r["Shift"]
        cls = "ok" if r["Status"] == "Complete" else "warn"
        blocks = "".join(f'<div class="mt">{ic} {col} ({unit})</div><div class="mm">{_box(r, lab, "Max", unit)}'
                         f'{_box(r, lab, "Min", unit)}</div>' for col, lab, unit, ic in METRICS)
        out.append(
            f'<div class="card" style="--c:{COLORS[s]}"><div class="ch"><div class="badge">{s}</div>'
            f'<div><div class="ct">Shift {s}</div><div class="cs">{SHIFT_INFO[s][0]}</div></div>'
            f'<span class="tag {cls}">{r["Status"]}</span></div>'
            f'<div class="win"><div><div class="lbl">Shift start</div><div class="val">{fmt_dt(r["Shift Start"])}</div></div>'
            f'<div><div class="lbl">Shift end</div><div class="val">{fmt_dt(r["Shift End"])}</div></div></div>'
            f'{blocks}<div class="foot">{r["Readings"]} readings &nbsp;•&nbsp; first {fmt_t(r["First Reading"])} '
            f'&nbsp;•&nbsp; last {fmt_t(r["Last Reading"])}</div></div>')
    return '<div class="grid">' + "".join(out) + "</div>"


# ----------------------------------------------------------------------------
# 4. CHARTS
# ----------------------------------------------------------------------------
def _style(fig, th, title, height=400):
    fig.update_layout(
        title=dict(text=title, x=0.01, font=dict(size=16)), height=height, dragmode="zoom", hovermode="closest",
        paper_bgcolor=th["card"], plot_bgcolor=th["card"], font=dict(color=th["text"], family="Segoe UI, Arial"),
        margin=dict(l=55, r=20, t=75, b=45), legend=dict(orientation="h", y=1.14, x=0.0),
        modebar=dict(bgcolor="rgba(0,0,0,0)", color=th["muted"], activecolor=th["accent"]))
    fig.update_xaxes(gridcolor=th["grid"], zeroline=False)
    fig.update_yaxes(gridcolor=th["grid"], zeroline=False)
    return fig


def fig_trend(df, summ, col, lab, unit, theme):
    th = THEMES[theme]
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df["Time"], y=df[col], mode="lines", line=dict(color=th["muted"], width=1),
                             opacity=0.6, showlegend=False, hoverinfo="skip"))
    for _, r in summ.iterrows():
        s = r["Shift"]
        fig.add_shape(type="rect", xref="x", yref="paper", x0=r["Shift Start"], x1=r["Shift End"], y0=0, y1=1,
                      fillcolor=COLORS[s], opacity=th["shade"], line_width=0, layer="below")
        fig.add_annotation(x=r["Shift Start"] + dt.timedelta(hours=4), y=1, yref="paper", text=f"<b>Shift {s}</b>",
                           showarrow=False, yanchor="bottom", font=dict(color=COLORS[s], size=12))
        d = df[df["Shift"] == s]
        fig.add_trace(go.Scatter(x=d["Time"], y=d[col], mode="markers", name=f"Shift {s}",
                                 marker=dict(color=COLORS[s], size=5),
                                 hovertemplate=f"%{{y}} {unit}<br>%{{x|%Y-%m-%d %H:%M:%S}}<extra>Shift {s}</extra>"))
    for kind, sym, colr in (("Max", "triangle-up", th["max"]), ("Min", "triangle-down", th["min"])):
        fig.add_trace(go.Scatter(
            x=summ[f"{lab} {kind} At"], y=summ[f"{lab} {kind}"], mode="markers+text", name=kind,
            text=[f"{kind} {v:g}" for v in summ[f"{lab} {kind}"]],
            textposition="top center" if kind == "Max" else "bottom center",
            marker=dict(symbol=sym, size=13, color=colr, line=dict(color="#FFFFFF", width=1)),
            hovertemplate=f"{kind}: %{{y}} {unit}<br>%{{x|%Y-%m-%d %H:%M:%S}}<extra></extra>"))
    _style(fig, th, f"{col} trend ({unit})")
    fig.update_xaxes(range=[summ["Shift Start"].min(), summ["Shift End"].max()], tickformat="%H:%M:%S<br>%Y-%m-%d")
    fig.update_yaxes(title=unit)
    return fig


def fig_bars(summ, col, lab, unit, theme):
    th = THEMES[theme]
    x = [f"Shift {s}" for s in summ["Shift"]]
    fig = go.Figure()
    fig.add_bar(x=x, y=summ[f"{lab} Max"], name="Max", marker_color=th["max"], text=summ[f"{lab} Max"],
                textposition="outside", hovertemplate=f"Max: %{{y}} {unit}<extra></extra>")
    fig.add_bar(x=x, y=summ[f"{lab} Min"], name="Min", marker_color=th["min"], text=summ[f"{lab} Min"],
                textposition="outside", hovertemplate=f"Min: %{{y}} {unit}<extra></extra>")
    _style(fig, th, f"Max vs Min ({unit})")
    fig.update_layout(barmode="group", hovermode="x")
    fig.update_yaxes(title=unit, rangemode="tozero")
    return fig


def mpl_images(df, summ):
    """PNG charts (always light) for PDF / PowerPoint."""
    out = {}
    fig, axes = plt.subplots(2, 1, figsize=(11, 6), sharex=True)
    for ax, (col, lab, unit, _) in zip(axes, METRICS):
        ax.plot(df["Time"], df[col], color="#BBBBBB", lw=0.8)
        for _, r in summ.iterrows():
            s = r["Shift"]
            ax.axvspan(r["Shift Start"], r["Shift End"], color=COLORS[s], alpha=0.08)
            d = df[df["Shift"] == s]
            ax.scatter(d["Time"], d[col], s=7, color=COLORS[s], label=f"Shift {s}")
            ax.annotate(f"max {r[f'{lab} Max']:g}", (r[f"{lab} Max At"], r[f"{lab} Max"]), fontsize=8,
                        color="#DC2626", xytext=(0, 6), textcoords="offset points", ha="center")
            ax.annotate(f"min {r[f'{lab} Min']:g}", (r[f"{lab} Min At"], r[f"{lab} Min"]), fontsize=8,
                        color="#2563EB", xytext=(0, -12), textcoords="offset points", ha="center")
        ax.set_ylabel(f"{col} ({unit})")
        ax.grid(alpha=.3)
    axes[0].legend(ncol=3, loc="upper right")
    axes[1].set_xlim(summ["Shift Start"].min(), summ["Shift End"].max())
    fig.autofmt_xdate(); fig.tight_layout()
    b = io.BytesIO(); fig.savefig(b, format="png", dpi=150); plt.close(fig)
    out["trend"] = b.getvalue()

    fig, axes = plt.subplots(1, 2, figsize=(11, 4))
    x = np.arange(len(summ))
    for ax, (col, lab, unit, _) in zip(axes, METRICS):
        ax.bar(x - .2, summ[f"{lab} Max"], .4, color="#DC2626", label="Max")
        ax.bar(x + .2, summ[f"{lab} Min"], .4, color="#2563EB", label="Min")
        for i, (mx, mn) in enumerate(zip(summ[f"{lab} Max"], summ[f"{lab} Min"])):
            ax.text(i - .2, mx, f"{mx:g}", ha="center", va="bottom", fontsize=8)
            ax.text(i + .2, mn, f"{mn:g}", ha="center", va="bottom", fontsize=8)
        ax.set_xticks(x); ax.set_xticklabels([f"Shift {s}" for s in summ["Shift"]])
        ax.set_title(f"{col} ({unit})"); ax.legend(); ax.grid(axis="y", alpha=.3)
    fig.tight_layout()
    b = io.BytesIO(); fig.savefig(b, format="png", dpi=150); plt.close(fig)
    out["bars"] = b.getvalue()
    return out


# ----------------------------------------------------------------------------
# 5. EXPORTS
# ----------------------------------------------------------------------------
def export_excel(df, summ, d) -> bytes:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    out = pd.DataFrame({"Shift": summ["Shift"], "Shift Start": summ["Shift Start"].map(fmt_dt),
                        "Shift End": summ["Shift End"].map(fmt_dt), "Status": summ["Status"],
                        "Readings": summ["Readings"], "First Reading": summ["First Reading"].map(fmt_dt),
                        "Last Reading": summ["Last Reading"].map(fmt_dt)})
    for col, lab, unit, _ in METRICS:
        out[f"{col} MAX ({unit})"] = summ[f"{lab} Max"]
        out[f"{col} MAX time(s)"] = summ[f"{lab} Max All"]
        out[f"{col} MIN ({unit})"] = summ[f"{lab} Min"]
        out[f"{col} MIN time(s)"] = summ[f"{lab} Min All"]
    data = df[["Time", "Shift", "Temperature", "Humidity"]].rename(
        columns={"Temperature": "Temperature °C", "Humidity": "Humidity %RH"})
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as xw:
        out.to_excel(xw, sheet_name="Shift Summary", index=False)
        data.to_excel(xw, sheet_name="Data", index=False)
        thin = Side(style="thin", color="BBBBBB")
        for ws in xw.book.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1E293B")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    c.alignment = Alignment(horizontal="center")
                    c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            for colx in ws.columns:
                ws.column_dimensions[colx[0].column_letter].width = min(
                    60, max(len(str(c.value or "")) for c in colx) + 3)
            ws.freeze_panes = "A2"
        for row in xw.book["Data"].iter_rows(min_row=2, max_col=1):
            row[0].number_format = "yyyy-mm-dd hh:mm:ss"
    return b.getvalue()


def export_html(df, summ, d, theme, name) -> str:
    th = THEMES[theme]
    parts = [header_html(d, name, len(df)), cards_html(summ)]
    first = True
    for col, lab, unit, ic in METRICS:
        parts.append(f'<div class="sec">{ic} {col} ({unit})</div>' + html_table(*rows_for(summ, lab)))
        for fig in (fig_trend(df, summ, col, lab, unit, theme), fig_bars(summ, col, lab, unit, theme)):
            parts.append('<div style="margin-bottom:14px">' + fig.to_html(
                full_html=False, include_plotlyjs=True if first else False, config=PLOT_CFG) + "</div>")
            first = False
    body_css = (f"body{{background:{th['bg']};font-family:'Segoe UI',Arial,sans-serif;color:{th['text']};"
                f"margin:0 auto;padding:24px;max-width:1300px}}")
    return (f"<!DOCTYPE html><html><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,"
            f"initial-scale=1'><title>Shift Report {d}</title><style>{body_css}{css_for(theme, False)}</style></head>"
            f"<body>{''.join(parts)}</body></html>")


def export_pdf(df, summ, d, name) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak

    sty = getSampleStyleSheet()
    imgs = mpl_images(df, summ)
    b = io.BytesIO()
    doc = SimpleDocTemplate(b, pagesize=landscape(A4), leftMargin=12*mm, rightMargin=12*mm,
                            topMargin=12*mm, bottomMargin=12*mm)

    def table(data):
        t = Table(data, repeatRows=1)
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1E293B")),
                               ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                               ("GRID", (0, 0), (-1, -1), .4, colors.grey), ("FONTSIZE", (0, 0), (-1, -1), 8),
                               ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                               ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F5F9")])]))
        return t

    story = [Paragraph("Shift-wise Temperature &amp; Humidity Report", sty["Title"]),
             Paragraph(f"Shift date: <b>{d.strftime('%A, %Y-%m-%d')}</b> &nbsp; | &nbsp; File: {name}", sty["Normal"]),
             Spacer(1, 10)]
    for col, lab, unit, _ in METRICS:
        head, rows = rows_for(summ, lab)
        head = [h + (f" ({unit})" if h in ("Max", "Min") else "") for h in head]
        story += [Paragraph(f"{col} ({unit})", sty["Heading2"]), table([head] + rows), Spacer(1, 10)]
    story += [PageBreak(), Image(io.BytesIO(imgs["bars"]), width=230*mm, height=230*mm*4/11), PageBreak(),
              Image(io.BytesIO(imgs["trend"]), width=250*mm, height=250*mm*6/11)]
    doc.build(story)
    return b.getvalue()


def export_pptx(df, summ, d, name) -> bytes:
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.33), Inches(7.5)
    title_only = prs.slide_layouts[5]
    imgs = mpl_images(df, summ)
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Shift-wise Temperature & Humidity Report"
    s.placeholders[1].text = f"Shift date: {d.strftime('%A, %Y-%m-%d')}\nFile: {name}"
    for col, lab, unit, _ in METRICS:
        s = prs.slides.add_slide(title_only)
        s.shapes.title.text = f"{col} ({unit}) - Max / Min by shift"
        head, rows = rows_for(summ, lab)
        head = [h + (f" ({unit})" if h in ("Max", "Min") else "") for h in head]
        data = [head] + rows
        tbl = s.shapes.add_table(len(data), len(head), Inches(.4), Inches(1.8), Inches(12.5),
                                 Inches(.7) * len(data)).table
        for i, row in enumerate(data):
            for j, v in enumerate(row):
                tbl.cell(i, j).text = str(v)
                tbl.cell(i, j).text_frame.paragraphs[0].font.size = Pt(12)
    for key, ttl in (("bars", "Max vs Min by shift"), ("trend", "Trend over the shift day")):
        s = prs.slides.add_slide(title_only)
        s.shapes.title.text = ttl
        if key == "bars":
            pic = s.shapes.add_picture(io.BytesIO(imgs[key]), Inches(.4), Inches(1.7), width=Inches(12.5))
        else:
            pic = s.shapes.add_picture(io.BytesIO(imgs[key]), Inches(.4), Inches(1.5), height=Inches(5.7))
            pic.left = int((prs.slide_width - pic.width) / 2)
    b = io.BytesIO(); prs.save(b)
    return b.getvalue()


@st.cache_data(show_spinner="Preparing reports...")
def build_exports(df, summ, d, theme, name):
    return {"xlsx": export_excel(df, summ, d), "pdf": export_pdf(df, summ, d, name),
            "html": export_html(df, summ, d, theme, name), "pptx": export_pptx(df, summ, d, name)}


# ----------------------------------------------------------------------------
# 6. STREAMLIT UI
# ----------------------------------------------------------------------------
@st.cache_data(show_spinner="Reading file...")
def load_bytes(name, data):
    return load_data(io.BytesIO(data), name)


def render(raw, name, theme):
    df = add_shift(raw)
    interval = raw["Time"].diff().median()
    interval = interval if pd.notna(interval) else pd.Timedelta(minutes=10)

    counts = df.groupby("Shift Date").size()
    shifts_on = df.groupby("Shift Date")["Shift"].agg(lambda x: "/".join(sorted(set(x))))
    dates = sorted(counts.index)
    t0, t1 = raw["Time"].min(), raw["Time"].max()
    mins = int(round(interval.total_seconds() / 60))
    st.sidebar.markdown("### 📂 Data in your file")
    st.sidebar.markdown(
        f'<div class="rng"><b>From:</b> {fmt_dt(t0)}<br><b>To:</b> {fmt_dt(t1)}<br>'
        f'<b>{len(dates)}</b> shift date(s) &nbsp;•&nbsp; <b>{len(raw)}</b> readings &nbsp;•&nbsp; every {mins} min</div>',
        unsafe_allow_html=True)
    st.sidebar.markdown("### 📅 Shift date")
    labels = {x: f"{x.strftime('%Y-%m-%d (%a)')}  •  {counts[x]} readings" for x in dates}
    d = st.sidebar.selectbox("Only dates found in your file", dates, index=dates.index(counts.idxmax()),
                             format_func=labels.get, key=f"date_{name}")
    st.sidebar.caption(f"Shifts with data on this date: {shifts_on[d].replace('/', ', ')}. "
                       "Shift C starts at 23:00 on the selected date and ends 07:00 next day.")
    st.sidebar.markdown("### 🔀 Shifts")
    picked = [s for s in "ABC" if st.sidebar.checkbox(
        f"Shift A  (07:00 - 15:00)" if s == "A" else
        f"Shift B  (15:00 - 23:00)" if s == "B" else "Shift C  (23:00 - 07:00)", True, key=f"sh_{s}")]

    day = df[(df["Shift Date"] == d) & (df["Shift"].isin(picked))].reset_index(drop=True)
    filtered = False
    if len(day) > 1:
        st.sidebar.markdown("### ⏱️ Time range")
        stamps = list(day["Time"].dt.to_pydatetime())
        lo, hi = st.sidebar.select_slider(
            "Times found in your file", options=stamps, value=(stamps[0], stamps[-1]),
            format_func=lambda x: x.strftime("%Y-%m-%d %H:%M:%S"), key=f"time_{name}_{d}_{''.join(picked)}")
        st.sidebar.caption("Drag the handles to analyse only part of the day. "
                           "Default = the full shift day.")
        filtered = (lo, hi) != (stamps[0], stamps[-1])
        day = day[(day["Time"] >= lo) & (day["Time"] <= hi)].reset_index(drop=True)
    if day.empty:
        st.warning(f"No readings found for {d.strftime('%Y-%m-%d')} in the selected shifts. Pick another date or shift.")
        return
    summ = summarize_day(day, d, interval)
    if filtered:
        summ["Status"] = "Time-filtered"

    st.markdown(header_html(d, name, len(day), f"<br>Data in file: {fmt_dt(t0)} &nbsp;→&nbsp; {fmt_dt(t1)}"
                + (f"<br>Selected time window: {fmt_dt(day['Time'].min())} &nbsp;→&nbsp; {fmt_dt(day['Time'].max())}"
                   if filtered else "")),
                unsafe_allow_html=True)
    st.markdown(cards_html(summ), unsafe_allow_html=True)

    t1, t2, t3 = st.tabs(["📊 Charts", "📋 Summary tables", "🗂️ Raw data"])
    with t1:
        st.caption("Chart tools (top-right of each chart): zoom, pan, zoom in/out, autoscale, reset axes. "
                   "Double-click a chart to reset it. Mouse wheel also zooms.")
        for col, lab, unit, ic in METRICS:
            st.markdown(f'<div class="sec">{ic} {col} ({unit})</div>', unsafe_allow_html=True)
            a, b = st.columns([2, 1])
            a.plotly_chart(fig_trend(day, summ, col, lab, unit, theme), theme=None, config=PLOT_CFG, key=f"tr_{lab}")
            b.plotly_chart(fig_bars(summ, col, lab, unit, theme), theme=None, config=PLOT_CFG, key=f"br_{lab}")
    with t2:
        for col, lab, unit, ic in METRICS:
            head, rows = rows_for(summ, lab)
            head = [h + (f" ({unit})" if h in ("Max", "Min") else "") for h in head]
            st.markdown(f'<div class="sec">{ic} {col}</div>' + html_table(head, rows), unsafe_allow_html=True)
    with t3:
        rows = [[fmt_dt(r.Time), f"Shift {r.Shift}", f"{r.Temperature:g}", f"{r.Humidity:g}"]
                for r in day.itertuples()]
        st.markdown(html_table(["Time", "Shift", "Temperature (°C)", "Humidity (%RH)"], rows), unsafe_allow_html=True)

    st.markdown('<div class="sec">⬇️ Download report</div>', unsafe_allow_html=True)
    st.caption(f"Reports are created for the selected shift date: {d.strftime('%Y-%m-%d')}")
    ex = build_exports(day, summ, d, theme, name)
    tag = d.strftime("%Y%m%d")
    c1, c2, c3, c4 = st.columns(4)
    c1.download_button("📗  Download Excel", ex["xlsx"], f"shift_report_{tag}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_x")
    c2.download_button("📕  Download PDF", ex["pdf"], f"shift_report_{tag}.pdf", "application/pdf", key="dl_p")
    c3.download_button("🌐  Download Web page", ex["html"], f"shift_report_{tag}.html", "text/html", key="dl_h")
    c4.download_button("📙  Download PowerPoint", ex["pptx"], f"shift_report_{tag}.pptx",
                       "application/vnd.openxmlformats-officedocument.presentationml.presentation", key="dl_o")
    for c, t in zip((c1, c2, c3, c4), ("Summary + data sheets", "Printable report", "Interactive, opens in browser",
                                       "Slides with tables and charts")):
        c.markdown(f'<div class="dlsub">{t}</div>', unsafe_allow_html=True)


def main():
    st.set_page_config(page_title="Shift Dashboard", page_icon="🌡️", layout="wide")
    st.sidebar.markdown("### 🎨 Theme")
    theme = st.sidebar.radio("Theme", ["Light", "Dark"], horizontal=True, label_visibility="collapsed")
    st.markdown(f"<style>{css_for(theme)}</style>", unsafe_allow_html=True)
    st.sidebar.markdown("### 📁 Data file")
    f = st.sidebar.file_uploader("Upload Excel or CSV", type=["xlsx", "xls", "xlsm", "csv"])
    if f is None:
        st.markdown('<div class="hdr"><div class="ht">🌡️ Shift-wise Temperature &amp; Humidity Dashboard</div>'
                    '<div class="hs">Upload your Excel / CSV file in the sidebar to begin.</div></div>',
                    unsafe_allow_html=True)
        return
    try:
        raw = load_bytes(f.name, f.getvalue())
    except Exception as e:
        st.error(f"Could not read file: {e}")
        return
    render(raw, f.name, theme)


if __name__ == "__main__":
    main()
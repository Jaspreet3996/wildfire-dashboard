import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from dash import Dash, dcc, html, Input, Output, callback, clientside_callback, State
import webbrowser, threading
import warnings
warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
#  LOAD & PARSE DATA
# ─────────────────────────────────────────────
import os, sys
# Auto-find the Excel file in common locations
_candidates = [
    "NFDB_point_stats.xlsx",
    os.path.join(os.path.dirname(__file__), "NFDB_point_stats.xlsx"),
    os.path.join(os.path.expanduser("~"), "Downloads", "NFDB_point_stats.xlsx"),
    os.path.join(os.path.expanduser("~"), "Desktop", "NFDB_point_stats.xlsx"),
]
EXCEL_PATH = next((p for p in _candidates if os.path.exists(p)), None)
if EXCEL_PATH is None:
    print("❌ ERROR: Cannot find NFDB_point_stats.xlsx")
    print("   Please place the file in the same folder as this script.")
    sys.exit(1)
xl = pd.ExcelFile(EXCEL_PATH)

# 1. Summary stats (Canada-wide, 1959–2025)
df_s = pd.read_excel(xl, sheet_name="NFDB_Summary_Stats", header=4, nrows=80)
df_s.columns = ["YEAR","FIRES","TOTAL_HA","MAX_SIZE_HA","LARGE_FIRES","LARGE_HA","NBAC_HA"]
df_s = df_s[pd.to_numeric(df_s["YEAR"], errors="coerce").notna()]
df_s["YEAR"] = df_s["YEAR"].astype(int)
df_s = df_s[df_s["YEAR"] > 1900].sort_values("YEAR").reset_index(drop=True)
for col in ["FIRES","TOTAL_HA","MAX_SIZE_HA","LARGE_FIRES","LARGE_HA","NBAC_HA"]:
    df_s[col] = pd.to_numeric(df_s[col], errors="coerce")
df_s["SMALL_HA"] = df_s["TOTAL_HA"] - df_s["LARGE_HA"]
df_s["SMALL_FIRES"] = df_s["FIRES"] - df_s["LARGE_FIRES"]
df_s["HA_PER_FIRE"] = df_s["TOTAL_HA"] / df_s["FIRES"]
df_s["DECADE"] = (df_s["YEAR"] // 10 * 10).astype(str) + "s"

# 2. Cause stats (1970–2025)
df_c = pd.read_excel(xl, sheet_name="NFDB_Cause_Stats", header=3, nrows=80)
df_c.columns = ["YEAR","HUMAN_FIRES","HUMAN_PCT_FIRES","HUMAN_HA","HUMAN_PCT_HA",
                "NATURE_FIRES","NATURE_PCT_FIRES","NATURE_HA","NATURE_PCT_HA",
                "UNDET_FIRES","UNDET_PCT_FIRES","UNDET_HA","UNDET_PCT_HA",
                "TOTAL_FIRES","TOTAL_HA"]
df_c = df_c[pd.to_numeric(df_c["YEAR"], errors="coerce").notna()]
df_c["YEAR"] = df_c["YEAR"].astype(int)
df_c = df_c[df_c["YEAR"] > 1900].sort_values("YEAR").reset_index(drop=True)
for col in df_c.columns[1:]:
    df_c[col] = pd.to_numeric(df_c[col], errors="coerce")

# 3. Province stats
df_a_raw = pd.read_excel(xl, sheet_name="NFDB_Summary_Stats_By_Agency", header=None)
PROVINCES = ['AB','BC','MB','NB','NL','NS','NT','ON','QC','SK','YT']
PROVINCE_NAMES = {
    'AB':'Alberta','BC':'British Columbia','MB':'Manitoba',
    'NB':'New Brunswick','NL':'Newfoundland','NS':'Nova Scotia',
    'NT':'Northwest Territories','ON':'Ontario',
    'QC':'Quebec','SK':'Saskatchewan','YT':'Yukon'
}
prov_cols = {}
for i, val in enumerate(df_a_raw.iloc[2, :]):
    if val in PROVINCES:
        prov_cols[val] = i

df_data = df_a_raw.iloc[5:, :].copy().reset_index(drop=True)
df_data = df_data[pd.to_numeric(df_data[0], errors='coerce').notna()].copy()
df_data[0] = df_data[0].astype(int)
df_data = df_data[df_data[0] > 1900].reset_index(drop=True)
ncols = df_data.shape[1]

records = []
for _, row in df_data.iterrows():
    year = row[0]
    for prov, col in prov_cols.items():
        fires = pd.to_numeric(row[col], errors='coerce') if col < ncols else np.nan
        ha = pd.to_numeric(row[col+1], errors='coerce') if col+1 < ncols else np.nan
        records.append({'YEAR': year, 'PROVINCE': prov,
                        'PROVINCE_NAME': PROVINCE_NAMES[prov],
                        'FIRES': fires, 'TOTAL_HA': ha})

df_prov = pd.DataFrame(records)
df_prov['FIRES'] = pd.to_numeric(df_prov['FIRES'], errors='coerce')
df_prov['TOTAL_HA'] = pd.to_numeric(df_prov['TOTAL_HA'], errors='coerce')

# Province lat/lon for map
PROV_COORDS = {
    'AB': (53.9333, -116.5765), 'BC': (53.7267, -127.6476),
    'MB': (53.7609, -98.8139),  'NB': (46.5653, -66.4619),
    'NL': (53.1355, -57.6604),  'NS': (44.6820, -63.7443),
    'NT': (64.2823, -119.1449), 'ON': (51.2538, -85.3232),
    'QC': (52.9399, -73.5491),  'SK': (52.9399, -106.4509),
    'YT': (64.2823, -135.0000)
}
df_prov['LAT'] = df_prov['PROVINCE'].map(lambda x: PROV_COORDS.get(x, (0,0))[0])
df_prov['LON'] = df_prov['PROVINCE'].map(lambda x: PROV_COORDS.get(x, (0,0))[1])

YEAR_MIN = int(df_s["YEAR"].min())
YEAR_MAX = int(df_s["YEAR"].max())

# ─────────────────────────────────────────────
#  COLOUR PALETTE
# ─────────────────────────────────────────────
FIRE_ORANGE  = "#FF6B35"
FIRE_RED     = "#D62828"
FIRE_YELLOW  = "#F7B731"
NATURE_GREEN = "#2ECC71"
BG_DARK      = "#0F1923"
CARD_BG      = "#1A2535"
TEXT_WHITE   = "#F0F4F8"
TEXT_MUTED   = "#8FA3B1"
ACCENT_BLUE  = "#4ECDC4"

def card(children, style=None):
    base = {
        "background": CARD_BG,
        "borderRadius": "12px",
        "padding": "20px",
        "boxShadow": "0 4px 20px rgba(0,0,0,0.4)",
        "border": f"1px solid #2A3A4A",
    }
    if style:
        base.update(style)
    return html.Div(children, style=base)

def stat_card(value, label, color=FIRE_ORANGE):
    return card([
        html.Div(value, style={"fontSize": "2.2rem", "fontWeight": "800",
                               "color": color, "lineHeight": "1"}),
        html.Div(label, style={"fontSize": "0.78rem", "color": TEXT_MUTED,
                               "marginTop": "6px", "textTransform": "uppercase",
                               "letterSpacing": "1px"}),
    ], style={"textAlign": "center", "flex": "1", "minWidth": "140px",
              "background": CARD_BG, "borderRadius": "12px",
              "padding": "20px", "border": f"1px solid #2A3A4A"})

# ─────────────────────────────────────────────
#  APP
# ─────────────────────────────────────────────
app = Dash(__name__, title="🔥 Canada Wildfire Dashboard")
server = app.server  # exposed for gunicorn / hosting platforms
app.layout = html.Div([

    # ── HEADER ──
    html.Div([
        html.Div("🔥", style={"fontSize": "2.5rem"}),
        html.Div([
            html.H1("Canada Wildfire Dashboard",
                    style={"margin": "0", "fontSize": "1.8rem",
                           "fontWeight": "800", "color": TEXT_WHITE}),
            html.P("Canadian National Fire Database (CNFDB) · 1959 – 2025",
                   style={"margin": "2px 0 0", "color": TEXT_MUTED,
                          "fontSize": "0.85rem"}),
        ]),
        html.Div([
            html.Span("Data: NFDB 2026-05-27",
                      style={"color": TEXT_MUTED, "fontSize": "0.8rem"}),
        ], style={"marginLeft": "auto"}),
    ], style={
        "display": "flex", "alignItems": "center", "gap": "16px",
        "background": CARD_BG, "padding": "18px 28px",
        "borderBottom": f"2px solid {FIRE_ORANGE}",
        "marginBottom": "20px",
    }),

    # ── CONTROLS ──
    html.Div([
        card([
            html.Div([
                html.Div([
                    html.Label("Year Range", style={"color": TEXT_MUTED,
                               "fontSize": "0.78rem", "textTransform": "uppercase",
                               "letterSpacing": "1px", "marginBottom": "10px"}),
                    dcc.RangeSlider(
                        id="year-slider",
                        min=YEAR_MIN, max=YEAR_MAX,
                        value=[1990, YEAR_MAX],
                        marks={y: {"label": str(y),
                                   "style": {"color": TEXT_MUTED, "fontSize": "0.7rem"}}
                               for y in range(YEAR_MIN, YEAR_MAX+1, 10)},
                        tooltip={"placement": "bottom", "always_visible": False},
                        step=1,
                    ),
                ], style={"flex": "2"}),
                html.Div([
                    html.Label("Province Filter", style={"color": TEXT_MUTED,
                               "fontSize": "0.78rem", "textTransform": "uppercase",
                               "letterSpacing": "1px", "marginBottom": "8px"}),
                    dcc.Dropdown(
                        id="province-dropdown",
                        options=[{"label": f"{PROVINCE_NAMES[p]} ({p})", "value": p}
                                 for p in sorted(PROVINCE_NAMES)],
                        value=None,
                        placeholder="All provinces",
                        multi=False,
                        style={"background": "#0F1923", "color": "#000"},
                    ),
                ], style={"flex": "1", "minWidth": "200px"}),
                html.Div([
                    html.Label("Metric", style={"color": TEXT_MUTED,
                               "fontSize": "0.78rem", "textTransform": "uppercase",
                               "letterSpacing": "1px", "marginBottom": "8px"}),
                    dcc.RadioItems(
                        id="metric-radio",
                        options=[
                            {"label": " Hectares Burned", "value": "TOTAL_HA"},
                            {"label": " Number of Fires", "value": "FIRES"},
                        ],
                        value="TOTAL_HA",
                        labelStyle={"display": "flex", "alignItems": "center",
                                    "gap": "6px", "color": TEXT_WHITE,
                                    "marginBottom": "4px", "cursor": "pointer"},
                        inputStyle={"accentColor": FIRE_ORANGE},
                    ),
                ], style={"flex": "1", "minWidth": "160px"}),
            ], style={"display": "flex", "gap": "32px", "alignItems": "flex-end",
                      "flexWrap": "wrap"}),
        ]),
    ], style={"padding": "0 20px 16px"}),

    # ── KPI ROW ──
    html.Div(id="kpi-row", style={"display": "flex", "gap": "12px",
                                   "padding": "0 20px 16px", "flexWrap": "wrap"}),

    # ── ROW 1: Bubble + Map ──
    html.Div([
        html.Div([
            card([
                html.Div([
                    html.H3("Fire Intensity Bubble Chart",
                            style={"color": TEXT_WHITE, "margin": "0",
                                   "fontSize": "1rem", "flex": "1"}),
                    html.Button("⛶  Expand", id="zoom-btn-bubble-chart",
                        n_clicks=0, style={
                        "background": "rgba(255,107,53,0.15)",
                        "border": "1px solid #FF6B35",
                        "color": "#FF6B35",
                        "borderRadius": "6px",
                        "padding": "3px 12px",
                        "fontSize": "0.72rem",
                        "cursor": "pointer",
                        "fontWeight": "600",
                        "whiteSpace": "nowrap",
                    }),
                ], style={"display": "flex", "alignItems": "center",
                           "marginBottom": "4px"}),
                html.P("Each bubble = 1 year · Size = Hectares Burned · Color = Fire Count",
                       style={"color": TEXT_MUTED, "fontSize": "0.75rem",
                              "margin": "0 0 12px"}),
                dcc.Graph(id="bubble-chart", style={"height": "370px"},
                          config={"displayModeBar": False}),
            ]),
        ], style={"flex": "1", "minWidth": "380px"}),
        html.Div([
            card([
                html.Div([
                    html.H3("Province Skyline (3D)",
                            style={"color": TEXT_WHITE, "margin": "0",
                                   "fontSize": "1rem", "flex": "1"}),
                    html.Button("⛶  Expand", id="zoom-btn-map-chart",
                        n_clicks=0, style={
                        "background": "rgba(255,107,53,0.15)",
                        "border": "1px solid #FF6B35",
                        "color": "#FF6B35",
                        "borderRadius": "6px",
                        "padding": "3px 12px",
                        "fontSize": "0.72rem",
                        "cursor": "pointer",
                        "fontWeight": "600",
                        "whiteSpace": "nowrap",
                    }),
                ], style={"display": "flex", "alignItems": "center",
                           "marginBottom": "4px"}),
                html.P("Drag to rotate · bar height & color = selected metric per province",
                       style={"color": TEXT_MUTED, "fontSize": "0.75rem",
                              "margin": "0 0 12px"}),
                dcc.Graph(id="map-chart", style={"height": "370px"},
                          config={"displayModeBar": False}),
            ]),
        ], style={"flex": "1", "minWidth": "380px"}),
    ], style={"display": "flex", "gap": "16px", "padding": "0 20px 16px",
              "flexWrap": "wrap"}),

    # ── ROW 2: Treemap + Lollipop ──
    html.Div([
        html.Div([
            card([
                html.Div([
                    html.H3("Provinces Ranked",
                            style={"color": TEXT_WHITE, "margin": "0",
                                   "fontSize": "1rem", "flex": "1"}),
                    html.Button("⛶  Expand", id="zoom-btn-treemap-chart",
                        n_clicks=0, style={
                        "background": "rgba(255,107,53,0.15)",
                        "border": "1px solid #FF6B35",
                        "color": "#FF6B35",
                        "borderRadius": "6px",
                        "padding": "3px 12px",
                        "fontSize": "0.72rem",
                        "cursor": "pointer",
                        "fontWeight": "600",
                        "whiteSpace": "nowrap",
                    }),
                ], style={"display": "flex", "alignItems": "center",
                           "marginBottom": "4px"}),
                html.P("Provinces sorted by selected metric, highest at top",
                       style={"color": TEXT_MUTED, "fontSize": "0.75rem",
                              "margin": "0 0 12px"}),
                dcc.Graph(id="treemap-chart", style={"height": "340px"},
                          config={"displayModeBar": False}),
            ]),
        ], style={"flex": "1", "minWidth": "380px"}),
        html.Div([
            card([
                html.Div([
                    html.H3("Cause Breakdown — Fires vs Hectares",
                            style={"color": TEXT_WHITE, "margin": "0",
                                   "fontSize": "1rem", "flex": "1"}),
                    html.Button("⛶  Expand", id="zoom-btn-sunburst-chart",
                        n_clicks=0, style={
                        "background": "rgba(255,107,53,0.15)",
                        "border": "1px solid #FF6B35",
                        "color": "#FF6B35",
                        "borderRadius": "6px",
                        "padding": "3px 12px",
                        "fontSize": "0.72rem",
                        "cursor": "pointer",
                        "fontWeight": "600",
                        "whiteSpace": "nowrap",
                    }),
                ], style={"display": "flex", "alignItems": "center",
                           "marginBottom": "4px"}),
                html.P("Human / Nature / Unknown — fire count vs area burned",
                       style={"color": TEXT_MUTED, "fontSize": "0.75rem",
                              "margin": "0 0 12px"}),
                dcc.Graph(id="sunburst-chart", style={"height": "340px"},
                          config={"displayModeBar": False}),
            ]),
        ], style={"flex": "1", "minWidth": "380px"}),
    ], style={"display": "flex", "gap": "16px", "padding": "0 20px 16px",
              "flexWrap": "wrap"}),

    # ── ROW 3: Decade Trends ──
    html.Div([
        card([
            html.Div([
                html.H3("Province Trends by Decade",
                        style={"color": TEXT_WHITE, "margin": "0",
                               "fontSize": "1rem", "flex": "1"}),
                html.Button("⛶  Expand", id="zoom-btn-heatmap-chart",
                    n_clicks=0, style={
                        "background": "rgba(255,107,53,0.15)",
                        "border": "1px solid #FF6B35",
                        "color": "#FF6B35",
                        "borderRadius": "6px",
                        "padding": "3px 12px",
                        "fontSize": "0.72rem",
                        "cursor": "pointer",
                        "fontWeight": "600",
                    }),
            ], style={"display": "flex", "alignItems": "center",
                       "marginBottom": "4px"}),
            html.P("One line per province · shows how each province's average has shifted decade to decade",
                   style={"color": TEXT_MUTED, "fontSize": "0.75rem",
                          "margin": "0 0 12px"}),
            dcc.Graph(id="heatmap-chart", style={"height": "360px"},
                      config={"displayModeBar": False}),
        ]),
    ], style={"padding": "0 20px 20px"}),

    # ── FOOTER ──
    html.Div("Source: Canadian National Fire Database (CNFDB) · NFDB_point_20260527 · Built with Python Plotly Dash",
             style={"textAlign": "center", "color": TEXT_MUTED,
                    "fontSize": "0.72rem", "padding": "12px 0 20px"}),

    # ── ZOOM MODAL ──
    html.Div([
        html.Div([
            html.Div([
                html.Span(id="modal-title",
                          style={"color": TEXT_WHITE, "fontSize": "1.1rem",
                                 "fontWeight": "700"}),
                html.Button("✕  Close", id="modal-close-btn", n_clicks=0,
                    style={
                        "marginLeft": "auto",
                        "background": "rgba(255,107,53,0.2)",
                        "border": "1px solid #FF6B35",
                        "color": "#FF6B35",
                        "borderRadius": "6px",
                        "padding": "5px 14px",
                        "cursor": "pointer",
                        "fontSize": "0.8rem",
                        "fontWeight": "600",
                    }),
            ], style={"display": "flex", "alignItems": "center",
                      "marginBottom": "12px"}),
            dcc.Graph(id="modal-graph",
                      style={"height": "75vh"},
                      config={"displayModeBar": False}),
        ], style={
            "background": "#1A2535",
            "borderRadius": "16px",
            "padding": "24px",
            "width": "90vw",
            "maxWidth": "1200px",
            "border": "1px solid #FF6B35",
            "boxShadow": "0 8px 40px rgba(0,0,0,0.7)",
        }),
    ], id="zoom-modal",
       style={
           "display": "none",
           "position": "fixed",
           "top": "0", "left": "0",
           "width": "100vw", "height": "100vh",
           "background": "rgba(0,0,0,0.75)",
           "zIndex": "9999",
           "alignItems": "center",
           "justifyContent": "center",
       }),

    dcc.Store(id="zoomed-chart-id", data=None),

], style={"background": BG_DARK, "minHeight": "100vh",
          "fontFamily": "'Inter', 'Segoe UI', sans-serif"})

# ─────────────────────────────────────────────
#  CALLBACKS
# ─────────────────────────────────────────────

def filter_summary(y1, y2):
    return df_s[(df_s.YEAR >= y1) & (df_s.YEAR <= y2)].copy()

def filter_cause(y1, y2):
    return df_c[(df_c.YEAR >= y1) & (df_c.YEAR <= y2)].copy()

def filter_prov(y1, y2, prov=None):
    d = df_prov[(df_prov.YEAR >= y1) & (df_prov.YEAR <= y2)].copy()
    if prov:
        d = d[d.PROVINCE == prov]
    return d

def chart_layout(fig, height=None):
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=TEXT_WHITE, family="Inter, Segoe UI, sans-serif"),
        margin=dict(l=10, r=10, t=10, b=10),
        legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(size=11)),
    )
    fig.update_xaxes(gridcolor="#1E2D3D", zerolinecolor="#1E2D3D")
    fig.update_yaxes(gridcolor="#1E2D3D", zerolinecolor="#1E2D3D")
    return fig


@callback(
    Output("kpi-row", "children"),
    Output("bubble-chart", "figure"),
    Output("map-chart", "figure"),
    Output("treemap-chart", "figure"),
    Output("sunburst-chart", "figure"),
    Output("heatmap-chart", "figure"),
    Input("year-slider", "value"),
    Input("province-dropdown", "value"),
    Input("metric-radio", "value"),
)
def update_all(year_range, province, metric):
    y1, y2 = year_range
    metric_label = "Hectares Burned" if metric == "TOTAL_HA" else "Number of Fires"

    # ── Filter data ──
    # Summary: Canada-wide (df_s has no province col — use df_prov when province selected)
    ds_full = filter_summary(y1, y2)          # always Canada-wide for reference
    dc      = filter_cause(y1, y2)             # cause data (Canada-wide only)
    dp_all  = filter_prov(y1, y2)             # all provinces in year range
    dp      = filter_prov(y1, y2, province)   # filtered by province if selected

    # ── KPIs — use province data when province is selected ──
    if province:
        prov_yr = dp.groupby("YEAR")[["FIRES","TOTAL_HA"]].sum().reset_index()
        total_ha  = dp["TOTAL_HA"].sum()
        total_f   = dp["FIRES"].sum()
        worst_yr  = (prov_yr.loc[prov_yr["TOTAL_HA"].idxmax(), "YEAR"]
                     if not prov_yr.empty else "–")
        avg_ha    = prov_yr["TOTAL_HA"].mean() if not prov_yr.empty else 0
        large_pct_label = "N/A (province)"
        kpis = [
            stat_card(f"{total_ha/1e6:.2f}M ha",
                      f"Total Ha — {province}", FIRE_ORANGE),
            stat_card(f"{int(total_f):,}",
                      f"Total Fires — {province}", FIRE_RED),
            stat_card(str(worst_yr), "Worst Year", FIRE_YELLOW),
            stat_card(f"{avg_ha/1e6:.3f}M ha", "Avg/Year", ACCENT_BLUE),
            stat_card(PROVINCE_NAMES.get(province, province),
                      "Selected Province", NATURE_GREEN),
        ]
    else:
        total_ha  = ds_full["TOTAL_HA"].sum()
        total_f   = ds_full["FIRES"].sum()
        worst_yr  = (ds_full.loc[ds_full["TOTAL_HA"].idxmax(), "YEAR"]
                     if not ds_full.empty else "–")
        avg_ha    = ds_full["TOTAL_HA"].mean()
        large_pct = ((ds_full["LARGE_HA"].sum() / ds_full["TOTAL_HA"].sum() * 100)
                     if ds_full["TOTAL_HA"].sum() > 0 else 0)
        kpis = [
            stat_card(f"{total_ha/1e6:.1f}M ha", "Total Hectares Burned", FIRE_ORANGE),
            stat_card(f"{int(total_f):,}", "Total Fires", FIRE_RED),
            stat_card(str(worst_yr), "Worst Year", FIRE_YELLOW),
            stat_card(f"{avg_ha/1e6:.2f}M ha", "Avg/Year", ACCENT_BLUE),
            stat_card(f"{large_pct:.0f}%", "Area from Large Fires", NATURE_GREEN),
        ]

    # ── BUBBLE CHART — use province yearly data if province selected ──
    bubble_fig = go.Figure()
    if province:
        bdf = dp.groupby("YEAR")[["FIRES","TOTAL_HA"]].sum().reset_index()
        bdf = bdf[bdf["FIRES"] > 0]
        x_col, y_col = "YEAR", metric
        title_y = metric_label
    else:
        bdf = ds_full.copy()
        x_col, y_col = "YEAR", "FIRES"
        title_y = "Number of Fires"

    if not bdf.empty:
        color_col = "TOTAL_HA" if "TOTAL_HA" in bdf.columns else metric
        ha_vals = bdf[color_col].fillna(0)
        size_norm = ((ha_vals - ha_vals.min()) /
                     (ha_vals.max() - ha_vals.min() + 1)) * 55 + 8
        bubble_fig.add_trace(go.Scatter(
            x=bdf["YEAR"],
            y=bdf[metric] if province else bdf["FIRES"],
            mode="markers",
            marker=dict(
                size=size_norm,
                color=ha_vals,
                colorscale=[[0,"#0D1B2A"],[0.25,"#7A2E00"],[0.55,FIRE_RED],
                            [0.8,FIRE_ORANGE],[1.0,"#FFE08A"]],
                showscale=True,
                colorbar=dict(title="Ha Burned", thickness=12,
                              tickfont=dict(color=TEXT_MUTED, size=10)),
                line=dict(color="rgba(255,255,255,0.55)", width=1.4),
                opacity=0.92,
                gradient=dict(type="radial", color="rgba(255,255,255,0.9)"),
            ),
            text=[f"<b>{int(r.YEAR)}</b><br>"
                  f"Fires: {int(r.FIRES):,}<br>"
                  f"Hectares: {r.TOTAL_HA/1e6:.2f}M ha"
                  for _, r in bdf.iterrows()],
            hoverinfo="text", name="",
        ))
        worst_row = bdf.loc[bdf["TOTAL_HA"].idxmax()]
        bubble_fig.add_annotation(
            x=worst_row["YEAR"],
            y=worst_row[metric] if province else worst_row["FIRES"],
            text=f"  ← {int(worst_row['YEAR'])}<br>  {worst_row['TOTAL_HA']/1e6:.1f}M ha",
            showarrow=False, font=dict(color=FIRE_YELLOW, size=11), xanchor="left",
        )

    bubble_fig.update_layout(
        xaxis_title="Year",
        yaxis_title=metric_label if province else "Number of Fires",
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=TEXT_WHITE), margin=dict(l=50, r=20, t=10, b=40),
    )
    bubble_fig.update_xaxes(gridcolor="#1E2D3D")
    bubble_fig.update_yaxes(gridcolor="#1E2D3D")

    # ── 3D PROVINCE SKYLINE — real Plotly 3D bars, always show all provinces ──
    dp_agg = dp_all.groupby(["PROVINCE","PROVINCE_NAME","LAT","LON"])[
        ["FIRES","TOTAL_HA"]].sum().reset_index()
    dp_agg = dp_agg[dp_agg[metric] > 0].sort_values(metric, ascending=False).reset_index(drop=True)

    map_fig = go.Figure()
    if not dp_agg.empty:
        vals = dp_agg[metric]
        max_val = vals.max()
        norm = (vals / max_val).clip(0, 1)

        def _bar_color(t):
            # Interpolate along the fire palette: navy -> yellow -> orange -> red
            stops = [(0.0, (26, 37, 53)), (0.4, (247, 183, 49)),
                     (0.75, (255, 107, 53)), (1.0, (214, 40, 40))]
            for (t0, c0), (t1, c1) in zip(stops, stops[1:]):
                if t0 <= t <= t1:
                    f = 0 if t1 == t0 else (t - t0) / (t1 - t0)
                    r = int(c0[0] + f * (c1[0] - c0[0]))
                    g = int(c0[1] + f * (c1[1] - c0[1]))
                    b = int(c0[2] + f * (c1[2] - c0[2]))
                    return f"rgb({r},{g},{b})"
            return "rgb(214,40,40)"

        # One filled "column" bar per province, drawn as a 3D box mesh
        for i, row in dp_agg.iterrows():
            v = row[metric]
            t = norm.iloc[i]
            color = _bar_color(t)
            opacity = 1.0 if (province is None or row.PROVINCE == province) else 0.35
            hw = 0.32  # half-width of each bar
            map_fig.add_trace(go.Mesh3d(
                x=[i-hw, i+hw, i+hw, i-hw, i-hw, i+hw, i+hw, i-hw],
                y=[-hw, -hw, hw, hw, -hw, -hw, hw, hw],
                z=[0, 0, 0, 0, v, v, v, v],
                i=[0, 0, 4, 4, 0, 0, 3, 3, 1, 1, 2, 2],
                j=[1, 2, 5, 6, 1, 5, 2, 6, 2, 5, 3, 7],
                k=[2, 3, 6, 7, 5, 4, 6, 7, 5, 6, 7, 6],
                color=color, opacity=opacity, flatshading=True,
                lighting=dict(ambient=0.55, diffuse=0.6, specular=0.4, roughness=0.5),
                hoverinfo="text",
                text=(f"<b>{row.PROVINCE_NAME}</b><br>Fires: {row.FIRES:,.0f}"
                      f"<br>Hectares: {row.TOTAL_HA:,.0f}"),
                showlegend=False,
            ))

        # Invisible scatter trace just to drive the colorbar legend
        map_fig.add_trace(go.Scatter3d(
            x=list(range(len(dp_agg))), y=[0]*len(dp_agg), z=vals,
            mode="markers",
            marker=dict(
                size=0.001, color=vals,
                colorscale=[[0,"#1A2535"],[0.4,FIRE_YELLOW],
                            [0.75,FIRE_ORANGE],[1.0,FIRE_RED]],
                showscale=True,
                colorbar=dict(title=metric_label[:10], thickness=12,
                              tickfont=dict(color=TEXT_MUTED, size=10)),
            ),
            hoverinfo="skip", showlegend=False,
        ))

    map_fig.update_layout(
        scene=dict(
            xaxis=dict(
                title="Province",
                tickvals=list(range(len(dp_agg))),
                ticktext=dp_agg["PROVINCE"].tolist(),
                backgroundcolor="rgba(0,0,0,0)", gridcolor="#1E2D3D",
                color=TEXT_WHITE, showspikes=False,
            ),
            yaxis=dict(visible=False, showspikes=False),
            zaxis=dict(
                title=metric_label, backgroundcolor="rgba(0,0,0,0)",
                gridcolor="#1E2D3D", color=TEXT_WHITE, showspikes=False,
            ),
            bgcolor="rgba(0,0,0,0)",
            camera=dict(eye=dict(x=1.6, y=-1.7, z=0.9)),
            aspectmode="manual",
            aspectratio=dict(x=1.6, y=0.5, z=0.9),
        ),
        paper_bgcolor="rgba(0,0,0,0)",
        font=dict(color=TEXT_WHITE),
        margin=dict(l=0, r=0, t=0, b=0),
    )

    # ── RANKED BAR CHART — provinces sorted by selected metric ──
    dp_tree = dp.groupby(["PROVINCE","PROVINCE_NAME"])[["FIRES","TOTAL_HA"]]               .sum().reset_index()
    dp_tree = dp_tree[dp_tree[metric] > 0].sort_values(metric, ascending=True)

    if not dp_tree.empty:
        vals = dp_tree[metric]
        norm = (vals - vals.min()) / (vals.max() - vals.min() + 1)

        def _bevel_fill(t):
            stops = [(0.0, (13, 27, 42)), (0.35, (122, 46, 0)),
                     (0.65, (255, 107, 53)), (1.0, (255, 224, 138))]
            for (t0, c0), (t1, c1) in zip(stops, stops[1:]):
                if t0 <= t <= t1:
                    f = 0 if t1 == t0 else (t - t0) / (t1 - t0)
                    r = int(c0[0] + f * (c1[0]-c0[0]))
                    g = int(c0[1] + f * (c1[1]-c0[1]))
                    b = int(c0[2] + f * (c1[2]-c0[2]))
                    return f"rgb({r},{g},{b})"
            return "rgb(255,224,138)"

        def _bevel_edge(t):
            # darker rim to fake a lit top-edge / shadowed bottom-edge
            r, g, b = 0, 0, 0
            fill = _bevel_fill(t).strip("rgb()").split(",")
            r, g, b = [int(c) for c in fill]
            return f"rgba({max(r-60,0)},{max(g-60,0)},{max(b-60,0)},0.9)"

        bar_colors = [_bevel_fill(t) for t in norm]
        edge_colors = [_bevel_edge(t) for t in norm]
        tree_fig = go.Figure(go.Bar(
            x=dp_tree[metric],
            y=dp_tree["PROVINCE_NAME"],
            orientation="h",
            marker=dict(color=bar_colors, line=dict(color=edge_colors, width=1.6)),
            customdata=dp_tree[["FIRES","TOTAL_HA","PROVINCE"]].values,
            hovertemplate=(
                "<b>%{y}</b><br>"
                "Ha Burned: %{customdata[1]:,.0f}<br>"
                "Fires: %{customdata[0]:,.0f}<extra></extra>"
            ),
            text=[f"{v/1e6:.2f}M" if metric == "TOTAL_HA" else f"{v:,.0f}" for v in dp_tree[metric]],
            textposition="outside",
            textfont=dict(color=TEXT_WHITE, size=11),
        ))
    else:
        tree_fig = go.Figure()

    tree_fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=10, r=30, t=10, b=30),
        font=dict(color=TEXT_WHITE),
        xaxis=dict(title=metric_label, gridcolor="#1E2D3D",
                   tickfont=dict(color=TEXT_MUTED, size=10)),
        yaxis=dict(tickfont=dict(color=TEXT_WHITE, size=11)),
        showlegend=False,
    )


    # ── LOLLIPOP — Cause: Fires vs Hectares (Canada-wide, year filtered) ──
    total_h_fires = float(dc["HUMAN_FIRES"].sum())
    total_n_fires = float(dc["NATURE_FIRES"].sum())
    total_u_fires = float(dc["UNDET_FIRES"].sum())
    total_h_ha    = float(dc["HUMAN_HA"].sum())
    total_n_ha    = float(dc["NATURE_HA"].sum())
    total_u_ha    = float(dc["UNDET_HA"].sum())
    all_fires     = max(total_h_fires + total_n_fires + total_u_fires, 1)
    all_ha        = max(total_h_ha + total_n_ha + total_u_ha, 1)

    causes    = ["Human", "Nature", "Unknown"]
    fires_pct = [total_h_fires/all_fires*100, total_n_fires/all_fires*100, total_u_fires/all_fires*100]
    ha_pct    = [total_h_ha/all_ha*100, total_n_ha/all_ha*100, total_u_ha/all_ha*100]
    colors_c  = [FIRE_ORANGE, NATURE_GREEN, ACCENT_BLUE]
    y_fires   = [0.2, 2.2, 4.2]
    y_ha      = [-0.2, 1.8, 3.8]

    sun_fig = go.Figure()
    for i, (fp, hp) in enumerate(zip(fires_pct, ha_pct)):
        sun_fig.add_shape(type="line", x0=0, x1=fp,
            y0=y_fires[i], y1=y_fires[i],
            line=dict(color=colors_c[i], width=2.5))
        sun_fig.add_shape(type="line", x0=0, x1=hp,
            y0=y_ha[i], y1=y_ha[i],
            line=dict(color=colors_c[i], width=2, dash="dot"))

    sun_fig.add_trace(go.Scatter(
        x=fires_pct, y=y_fires, mode="markers",
        marker=dict(size=18, color=colors_c,
                    gradient=dict(type="radial", color="rgba(255,255,255,0.85)"),
                    line=dict(color="rgba(255,255,255,0.9)", width=2)),
        name="% of Fires",
        text=[f"<b>{c}</b><br>Fires: {p:.1f}%<br>({f:,.0f} fires)"
              for c, p, f in zip(causes, fires_pct,
                                 [total_h_fires, total_n_fires, total_u_fires])],
        hoverinfo="text",
    ))
    sun_fig.add_trace(go.Scatter(
        x=ha_pct, y=y_ha, mode="markers",
        marker=dict(size=18, color=colors_c, symbol="diamond",
                    gradient=dict(type="radial", color="rgba(255,255,255,0.85)"),
                    line=dict(color="rgba(255,255,255,0.9)", width=2)),
        name="% of Hectares",
        text=[f"<b>{c}</b><br>Hectares: {p:.1f}%<br>({h/1e6:.1f}M ha)"
              for c, p, h in zip(causes, ha_pct,
                                 [total_h_ha, total_n_ha, total_u_ha])],
        hoverinfo="text",
    ))
    sun_fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=TEXT_WHITE, family="Inter, Segoe UI, sans-serif"),
        margin=dict(l=80, r=20, t=20, b=50),
        xaxis=dict(title="Percentage (%)", range=[0, 100],
                   gridcolor="#1E2D3D", tickfont=dict(color=TEXT_MUTED, size=11),
                   title_font=dict(color=TEXT_MUTED)),
        yaxis=dict(tickvals=[0, 2, 4],
                   ticktext=["<b>Human</b>", "<b>Nature</b>", "<b>Unknown</b>"],
                   tickfont=dict(color=TEXT_WHITE, size=13),
                   gridcolor="#1E2D3D", range=[-0.8, 4.8]),
        legend=dict(orientation="h", x=0, y=-0.18,
                    font=dict(color=TEXT_MUTED, size=11), bgcolor="rgba(0,0,0,0)"),
    )

    # ── DECADE TREND LINES — one line per province, respect province filter ──
    dp_heat = dp.copy()
    dp_heat["DECADE"] = (dp_heat["YEAR"] // 10 * 10).astype(str) + "s"
    heat_agg = dp_heat.groupby(["DECADE","PROVINCE_NAME"])[metric]               .mean().reset_index()
    if not heat_agg.empty and heat_agg["PROVINCE_NAME"].nunique() > 0:
        heat_pivot = heat_agg.pivot(index="PROVINCE_NAME", columns="DECADE",
                                    values=metric).fillna(0)
        decades = heat_pivot.columns.tolist()
        z_label = "M ha" if metric == "TOTAL_HA" else "fires"
        z_div   = 1e6 if metric == "TOTAL_HA" else 1

        # Order provinces by total (so legend + line prominence follow magnitude)
        prov_order = heat_pivot.sum(axis=1).sort_values(ascending=False).index.tolist()
        palette = ["#FF3B3B", "#FF8C2B", "#FFD23F", "#4CE0B3", "#3FA7FF",
                   "#B15EFF", "#FF6FA5", "#6FE0FF", "#C9D6E3", "#E0A96D", "#7CF29C"]

        heat_fig = go.Figure()
        for i, prov_name in enumerate(prov_order):
            y_vals = heat_pivot.loc[prov_name] / z_div
            is_selected = (province is None or PROVINCE_NAMES.get(province) == prov_name)
            heat_fig.add_trace(go.Scatter(
                x=decades, y=y_vals,
                mode="lines+markers",
                name=prov_name,
                line=dict(color=palette[i % len(palette)],
                           width=3.4 if is_selected else 1.3,
                           shape="spline"),
                marker=dict(size=7 if is_selected else 4,
                            line=dict(color="rgba(255,255,255,0.6)",
                                      width=1.2 if is_selected else 0.4)),
                opacity=1.0 if is_selected else 0.35,
                hovertemplate=f"<b>{prov_name}</b><br>%{{x}}<br><b>%{{y:.2f}}</b> {z_label}<extra></extra>",
            ))

        heat_fig.update_layout(
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            font=dict(color=TEXT_WHITE),
            xaxis=dict(title="Decade", gridcolor="#1E2D3D", tickfont=dict(size=10)),
            yaxis=dict(title=f"Avg {z_label} / year", gridcolor="#1E2D3D", tickfont=dict(size=10)),
            legend=dict(orientation="h", x=0, y=-0.22, font=dict(size=10),
                        bgcolor="rgba(0,0,0,0)"),
            margin=dict(l=60, r=20, t=10, b=70),
        )
    else:
        heat_fig = go.Figure()
        heat_fig.update_layout(paper_bgcolor="rgba(0,0,0,0)",
                               font=dict(color=TEXT_MUTED))

    return kpis, bubble_fig, map_fig, tree_fig, sun_fig, heat_fig



# ─────────────────────────────────────────────
# ─────────────────────────────────────────────
#  ZOOM MODAL CALLBACKS
# ─────────────────────────────────────────────

CHART_TITLES = {
    "bubble-chart":   "Fire Intensity Bubble Chart",
    "map-chart":      "Province Skyline (3D)",
    "treemap-chart":  "Provinces Ranked",
    "sunburst-chart": "Cause Breakdown — Fires vs Hectares",
    "heatmap-chart":  "Province Trends by Decade",
}

@callback(
    Output("zoomed-chart-id", "data"),
    [Input(f"zoom-btn-{gid}", "n_clicks") for gid in CHART_TITLES] +
    [Input("modal-close-btn", "n_clicks")],
    prevent_initial_call=True,
)
def set_zoomed_chart(*args):
    from dash import ctx
    triggered = ctx.triggered_id
    if triggered == "modal-close-btn":
        return None
    for gid in CHART_TITLES:
        if triggered == f"zoom-btn-{gid}":
            return gid
    return None

@callback(
    Output("zoom-modal", "style"),
    Output("modal-title", "children"),
    Output("modal-graph", "figure"),
    Input("zoomed-chart-id", "data"),
    State("bubble-chart", "figure"),
    State("map-chart", "figure"),
    State("treemap-chart", "figure"),
    State("sunburst-chart", "figure"),
    State("heatmap-chart", "figure"),
)
def update_modal(zoomed_id, fig_bubble, fig_map, fig_tree, fig_sun, fig_heat):
    import plotly.graph_objects as go
    HIDDEN = {
        "display": "none", "position": "fixed",
        "top": "0", "left": "0",
        "width": "100vw", "height": "100vh",
        "background": "rgba(0,0,0,0.75)",
        "zIndex": "9999",
        "alignItems": "center",
        "justifyContent": "center",
    }
    VISIBLE = dict(HIDDEN)
    VISIBLE["display"] = "flex"

    figs = {
        "bubble-chart":   fig_bubble,
        "map-chart":      fig_map,
        "treemap-chart":  fig_tree,
        "sunburst-chart": fig_sun,
        "heatmap-chart":  fig_heat,
    }

    if not zoomed_id:
        return HIDDEN, "", go.Figure()

    fig = figs.get(zoomed_id) or go.Figure()
    title = CHART_TITLES.get(zoomed_id, "")
    return VISIBLE, title, fig



if __name__ == "__main__":
    print("\n🔥 Canada Wildfire Dashboard")
    print("=" * 40)
    print("✅ Data loaded successfully")
    print(f"   Summary: {df_s.shape[0]} years ({df_s.YEAR.min()}–{df_s.YEAR.max()})")
    print(f"   Cause:   {df_c.shape[0]} years")
    print(f"   Province:{df_prov.shape[0]} rows, {df_prov.PROVINCE.nunique()} provinces")
    port = int(os.environ.get("PORT", 8050))
    is_local = os.environ.get("PORT") is None
    if is_local:
        print(f"\n🌐 Opening browser at: http://127.0.0.1:{port}")
        print("   Press Ctrl+C to stop\n")
        def open_browser():
            import time
            time.sleep(1.2)
            webbrowser.open(f"http://127.0.0.1:{port}")
        threading.Thread(target=open_browser, daemon=True).start()
    app.run(debug=False, host="0.0.0.0", port=port)

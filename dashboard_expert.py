import sys
import subprocess

if __name__ == "__main__" and "streamlit" not in sys.modules:
    subprocess.run([sys.executable, "-m", "streamlit", "run", __file__])
    sys.exit()

import streamlit as st
import pandas as pd
import plotly.graph_objects as go

st.set_page_config(
    page_title="Dashboard KPI Commandes Expert",
    layout="wide"
)

# ── CSS dark theme ────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .stApp, .main, [data-testid="stAppViewContainer"] { background-color: #0f1117 !important; }
    [data-testid="stHeader"] { background-color: #0f1117 !important; }
    div[data-testid="stSidebar"] { background: #1a1d27 !important; border-right: 1px solid #2d3148; }
    div[data-testid="stSidebar"] label { color: #94a3b8 !important; }
    div[data-testid="stSidebar"] .stMarkdown p,
    div[data-testid="stSidebar"] .stMarkdown h2 { color: #e2e8f0 !important; }
    .kpi-card {
        background: #1a1d27;
        border-radius: 12px;
        padding: 20px 24px;
        box-shadow: 0 2px 16px rgba(0,0,0,0.4);
        text-align: center;
        border-top: 4px solid var(--accent);
    }
    .kpi-label { font-size: 12px; color: #64748b; font-weight: 700; text-transform: uppercase; letter-spacing: 0.8px; margin-bottom: 8px; }
    .kpi-value { font-size: 32px; font-weight: 800; color: #f1f5f9; line-height: 1; }
    .kpi-sub   { font-size: 12px; color: #475569; margin-top: 6px; }
    .section-title { font-size: 17px; font-weight: 700; color: #cbd5e1; margin: 24px 0 10px 0; }
    h1, h2, h3 { color: #e2e8f0 !important; }
    hr { border-color: #2d3148 !important; }
    .stSelectbox label { font-weight: 600; color: #94a3b8 !important; }
</style>
""", unsafe_allow_html=True)

CARD  = "#1a1d27"
GRID  = "#2d3148"
TEXT  = "#94a3b8"
COLORS = {"violet":"#6366f1","green":"#10b981","amber":"#f59e0b","pink":"#ec4899","blue":"#3b82f6","teal":"#06b6d4"}

def dark_layout(fig, height=320):
    fig.update_layout(
        paper_bgcolor=CARD, plot_bgcolor=CARD,
        height=height, margin=dict(l=10, r=10, t=20, b=10),
        font=dict(color=TEXT), showlegend=False,
        xaxis=dict(showgrid=False, tickfont=dict(size=10, color=TEXT), linecolor=GRID, zeroline=False),
        yaxis=dict(showgrid=True, gridcolor=GRID, tickfont=dict(size=10, color=TEXT), zeroline=False),
    )

MOIS_FR = {
    "January":"Janvier","February":"Février","March":"Mars","April":"Avril",
    "May":"Mai","June":"Juin","July":"Juillet","August":"Août",
    "September":"Septembre","October":"Octobre","November":"Novembre","December":"Décembre"
}
def to_fr(label):
    for en, fr in MOIS_FR.items():
        label = label.replace(en, fr)
    return label

# ── Chargement ────────────────────────────────────────────────────────────────
@st.cache_data
def load_data():
    df = pd.read_excel("commande_expert.xlsx", sheet_name="commandes (4)", header=0)
    df.columns = ["Magasin","Type_Client","Date","Montant_TTC","Montant_HT","Frais_HT","Code_Promo","Remise"]
    df["Date"]        = pd.to_datetime(df["Date"].astype(str).str.extract(r"(\d{2}/\d{2}/\d{4})")[0], format="%d/%m/%Y", errors="coerce")
    df["Montant_TTC"] = pd.to_numeric(df["Montant_TTC"], errors="coerce").fillna(0)
    df["Code_Promo"]  = df["Code_Promo"].fillna("").astype(str).str.strip()
    df["A_Promo"]     = df["Code_Promo"] != ""
    df["Mois_Period"] = df["Date"].dt.to_period("M")
    return df

df = load_data()

ZOOM_CUTOFF = pd.Period("2025-09", freq="M")

mois_periods = sorted(df["Mois_Period"].unique())
mois_order   = {to_fr(p.to_timestamp().strftime("%B %Y")): str(p) for p in mois_periods}
date_min = df["Date"].min().strftime("%d/%m/%Y")
date_max = df["Date"].max().strftime("%d/%m/%Y")

# ── Sidebar ────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("##Filtres")
    st.markdown("---")
    zoom = st.toggle("🔍 Zoom sept. 2025 → aujourd'hui", value=False)
    st.markdown("---")
    sel_mois    = st.selectbox("📅 Mois",    ["Tous les mois"] + list(mois_order.keys()))
    sel_magasin = st.selectbox("🏪 Magasin", ["Tous les magasins"] + sorted(df["Magasin"].dropna().unique()))
    st.markdown("---")
    st.markdown("**📁 Source :** commande_expert.xlsx")
    st.markdown(f"**📦 Commandes :** {len(df):,}")
    st.markdown(f"**🏪 Magasins actifs :** {df['Magasin'].nunique()}")
    st.markdown(f"**📅 Période :** {date_min} → {date_max}")

# ── Filtrage ────────────────────────────────────────────────────────────────────────────
dff = df.copy()
if zoom:
    dff = dff[dff["Mois_Period"] >= ZOOM_CUTOFF]
if sel_mois    != "Tous les mois":     dff = dff[dff["Mois_Period"] == pd.Period(mois_order[sel_mois], freq="M")]
if sel_magasin != "Tous les magasins": dff = dff[dff["Magasin"] == sel_magasin]

context = [s for s in [
    "Zoom sept. 2025 →" if zoom else "",
    sel_mois if sel_mois != "Tous les mois" else "",
    sel_magasin if sel_magasin != "Tous les magasins" else ""
] if s]
subtitle = " · ".join(context) if context else f"Vue globale — {date_min} → {date_max}"

st.markdown("# Dashboard KPI Commandes Expert")
st.markdown(f"<span style='color:#475569;font-size:14px'>{subtitle}</span>", unsafe_allow_html=True)
st.markdown("---")

# ── KPI ───────────────────────────────────────────────────────────────────────
nb_commandes = len(dff)
ca_ttc       = dff["Montant_TTC"].sum()
nb_promo     = dff["A_Promo"].sum()
pct_promo    = nb_promo / nb_commandes * 100 if nb_commandes else 0
nb_part      = dff["Type_Client"].isin(["Particulier comptant","Particulier en compte"]).sum()
nb_pro       = (dff["Type_Client"] == "Professionnel").sum()
pct_part     = nb_part / nb_commandes * 100 if nb_commandes else 0
pct_pro      = nb_pro  / nb_commandes * 100 if nb_commandes else 0

ca_moyen = ca_ttc / nb_commandes if nb_commandes else 0

c1, c2, c3, c4, c5 = st.columns(5)
with c1: st.markdown(f"""<div class="kpi-card" style="--accent:#6366f1"><div class="kpi-label">Nombre de commandes</div><div class="kpi-value">{nb_commandes:,}</div><div class="kpi-sub">commandes enregistrées</div></div>""", unsafe_allow_html=True)
with c2: st.markdown(f"""<div class="kpi-card" style="--accent:#10b981"><div class="kpi-label">Chiffre d'affaires TTC</div><div class="kpi-value">{ca_ttc:,.0f} €</div><div class="kpi-sub">montant total TTC</div></div>""", unsafe_allow_html=True)
with c3: st.markdown(f"""<div class="kpi-card" style="--accent:#06b6d4"><div class="kpi-label">CA moyen / commande</div><div class="kpi-value">{ca_moyen:,.0f} €</div><div class="kpi-sub">panier moyen TTC</div></div>""", unsafe_allow_html=True)
with c4: st.markdown(f"""<div class="kpi-card" style="--accent:#f59e0b"><div class="kpi-label">Commandes avec promo</div><div class="kpi-value">{pct_promo:.1f}%</div><div class="kpi-sub">{nb_promo:,} commandes sur {nb_commandes:,}</div></div>""", unsafe_allow_html=True)
with c5: st.markdown(f"""<div class="kpi-card" style="--accent:#ec4899"><div class="kpi-label">Particuliers / Professionnels</div><div class="kpi-value">{pct_part:.0f}% / {pct_pro:.0f}%</div><div class="kpi-sub">{nb_part:,} particuliers · {nb_pro:,} pros</div></div>""", unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)

# ── Agrégation mensuelle ──────────────────────────────────────────────────────
src = (df[df["Mois_Period"] >= ZOOM_CUTOFF] if zoom else df) if sel_magasin == "Tous les magasins" else dff
monthly = (
    src.assign(Mois_Str=src["Mois_Period"].astype(str))
    .groupby("Mois_Str")
    .agg(Nb_Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"))
    .reset_index().sort_values("Mois_Str")
)
monthly["Pct_Promo"]  = monthly["Nb_Promo"] / monthly["Nb_Commandes"] * 100
monthly["Mois_Label"] = monthly["Mois_Str"].apply(
    lambda s: to_fr(pd.Period(s, freq="M").to_timestamp().strftime("%b %Y"))
)

r1l, r1r = st.columns(2)

with r1l:
    st.markdown('<div class="section-title">📈 CA TTC par mois</div>', unsafe_allow_html=True)
    fig = go.Figure(go.Bar(
        x=monthly["Mois_Label"], y=monthly["CA_TTC"],
        marker_color=COLORS["green"], marker_line_width=0,
        text=[f"{v:,.0f} €" for v in monthly["CA_TTC"]],
        textposition="outside", textfont=dict(size=9, color=TEXT),
    ))
    dark_layout(fig)
    fig.update_yaxes(ticksuffix=" €")
    fig.update_xaxes(tickangle=-45)
    st.plotly_chart(fig, use_container_width=True)

with r1r:
    st.markdown('<div class="section-title">📦 Nombre de commandes par mois</div>', unsafe_allow_html=True)
    fig = go.Figure(go.Scatter(
        x=monthly["Mois_Label"], y=monthly["Nb_Commandes"],
        mode="lines+markers",
        line=dict(color=COLORS["violet"], width=2),
        marker=dict(size=5, color=COLORS["violet"]),
    ))
    dark_layout(fig)
    fig.update_xaxes(tickangle=-45)
    st.plotly_chart(fig, use_container_width=True)

r2l, r2r = st.columns(2)

with r2l:
    st.markdown('<div class="section-title">🏷️ % Commandes avec promotion par mois</div>', unsafe_allow_html=True)
    fig = go.Figure(go.Bar(
        x=monthly["Mois_Label"], y=monthly["Pct_Promo"],
        marker_color=COLORS["amber"], marker_line_width=0,
        text=[f"{v:.1f}%" for v in monthly["Pct_Promo"]],
        textposition="outside", textfont=dict(size=9, color=TEXT),
    ))
    dark_layout(fig)
    fig.update_yaxes(ticksuffix="%", range=[0, max(monthly["Pct_Promo"].max() * 1.3, 5)])
    fig.update_xaxes(tickangle=-45)
    st.plotly_chart(fig, use_container_width=True)

with r2r:
    st.markdown('<div class="section-title">👥 Répartition Particuliers / Professionnels</div>', unsafe_allow_html=True)
    tc = dff["Type_Client"].value_counts().reset_index()
    tc.columns = ["Type", "Nb"]
    fig = go.Figure(go.Pie(
        labels=tc["Type"], values=tc["Nb"], hole=0.55,
        marker=dict(colors=[COLORS["pink"], COLORS["blue"], COLORS["teal"]], line=dict(color=CARD, width=3)),
        textinfo="label+percent", textfont=dict(size=12, color="#f1f5f9"),
    ))
    fig.update_layout(
        paper_bgcolor=CARD, height=320, margin=dict(l=10, r=10, t=20, b=10),
        font=dict(color=TEXT), showlegend=True,
        legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5, font=dict(color=TEXT)),
        annotations=[dict(
            text=f"<b style='color:#f1f5f9'>{nb_commandes:,}</b><br><span style='color:{TEXT}'>commandes</span>",
            x=0.5, y=0.5, font_size=13, showarrow=False
        )],
    )
    st.plotly_chart(fig, use_container_width=True)

# ── Tableau récap par magasin (avec magasins à 0 commande) ────────────────────
st.markdown('<div class="section-title">🏪 Récapitulatif par magasin</div>', unsafe_allow_html=True)

recap = (
    dff.groupby("Magasin")
    .agg(
        Nb_Commandes   = ("Montant_TTC", "count"),
        CA_TTC         = ("Montant_TTC", "sum"),
        Nb_Promo       = ("A_Promo", "sum"),
        Nb_Particulier = ("Type_Client", lambda x: x.isin(["Particulier comptant","Particulier en compte"]).sum()),
        Nb_Pro         = ("Type_Client", lambda x: (x == "Professionnel").sum()),
    )
    .reset_index()
    .sort_values("CA_TTC", ascending=False)
)

all_active = sorted(df["Magasin"].dropna().unique())
missing    = [s for s in all_active if s not in recap["Magasin"].values]
if missing:
    recap = pd.concat([recap, pd.DataFrame({
        "Magasin": missing, "Nb_Commandes": 0, "CA_TTC": 0.0,
        "Nb_Promo": 0, "Nb_Particulier": 0, "Nb_Pro": 0
    })], ignore_index=True).sort_values("CA_TTC", ascending=False)

recap["% Promo"] = recap.apply(lambda r: f"{r['Nb_Promo']/r['Nb_Commandes']*100:.1f}%" if r["Nb_Commandes"] > 0 else "—", axis=1)
recap["CA TTC"]  = recap["CA_TTC"].apply(lambda x: f"{x:,.2f} €" if x > 0 else "—")

display_df = recap[["Magasin","Nb_Commandes","CA TTC","% Promo","Nb_Particulier","Nb_Pro"]].rename(columns={
    "Nb_Commandes": "Commandes", "Nb_Particulier": "Particuliers", "Nb_Pro": "Pros"
})

st.dataframe(display_df, use_container_width=True, hide_index=True,
             height=min(650, 42 + len(display_df) * 35))

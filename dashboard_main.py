import sys
import subprocess

if __name__ == "__main__" and "streamlit" not in sys.modules:
    subprocess.run([sys.executable, "-m", "streamlit", "run", __file__])
    sys.exit()

import streamlit as st
import pandas as pd
import plotly.graph_objects as go

st.set_page_config(
    page_title="Dashboard KPI Commandes",
    page_icon="📊",
    layout="wide"
)

# ── CSS dark theme ────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .stApp, .main, [data-testid="stAppViewContainer"] { background-color: #0f1117 !important; }
    [data-testid="stHeader"] { background-color: #0f1117 !important; }

    /* Masquer la sidebar entièrement */
    [data-testid="stSidebar"] { display: none !important; }
    [data-testid="collapsedControl"] { display: none !important; }

    /* KPI cards */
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
    .section-title { font-size: 17px; font-weight: 700; color: #cbd5e1; margin: 20px 0 10px 0; }
    h1, h2, h3 { color: #e2e8f0 !important; }
    hr { border-color: #2d3148 !important; }
    .stSelectbox label { font-weight: 600; color: #94a3b8 !important; }

    /* Grands onglets principaux */
    .stTabs [data-baseweb="tab-list"] {
        background-color: #1a1d27;
        border-radius: 14px;
        padding: 6px;
        gap: 6px;
        margin-bottom: 8px;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: transparent;
        color: #64748b;
        border-radius: 10px;
        font-weight: 700;
        font-size: 18px;
        padding: 14px 48px;
        transition: all 0.2s;
    }
    .stTabs [aria-selected="true"] {
        background-color: #2d3148 !important;
        color: #f1f5f9 !important;
    }
    .stTabs [data-baseweb="tab-border"] { display: none; }
    .stTabs [data-baseweb="tab-panel"] { padding-top: 24px; }

    /* Barre de filtres inline */
    .filter-bar {
        background: #1a1d27;
        border-radius: 12px;
        padding: 16px 20px;
        margin-bottom: 20px;
        display: flex;
        align-items: center;
        gap: 12px;
        border: 1px solid #2d3148;
    }
</style>
""", unsafe_allow_html=True)

CARD  = "#1a1d27"
GRID  = "#2d3148"
TEXT  = "#94a3b8"
COLORS = {"violet":"#6366f1","green":"#10b981","amber":"#f59e0b","pink":"#ec4899","blue":"#3b82f6","teal":"#06b6d4"}

def dark_layout(fig, height=320, small_ticks=False):
    size = 9 if small_ticks else 11
    fig.update_layout(
        paper_bgcolor=CARD, plot_bgcolor=CARD,
        height=height, margin=dict(l=10, r=10, t=20, b=10),
        font=dict(color=TEXT), showlegend=False,
        xaxis=dict(showgrid=False, tickfont=dict(size=size, color=TEXT), linecolor=GRID, zeroline=False),
        yaxis=dict(showgrid=True, gridcolor=GRID, tickfont=dict(size=size, color=TEXT), zeroline=False),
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

# ── Chargements ───────────────────────────────────────────────────────────────
@st.cache_data
def load_expert():
    df = pd.read_excel("commande_expert.xlsx", sheet_name="commandes (4)", header=0)
    df.columns = ["Magasin","Type_Client","Date","Montant_TTC","Montant_HT","Frais_HT","Code_Promo","Remise"]
    df["Date"]        = pd.to_datetime(df["Date"].astype(str).str.extract(r"(\d{2}/\d{2}/\d{4})")[0], format="%d/%m/%Y", errors="coerce")
    df["Montant_TTC"] = pd.to_numeric(df["Montant_TTC"], errors="coerce").fillna(0)
    df["Code_Promo"]  = df["Code_Promo"].fillna("").astype(str).str.strip()
    df["A_Promo"]     = df["Code_Promo"] != ""
    df["Mois_Period"] = df["Date"].dt.to_period("M")
    return df

@st.cache_data
def load_catalogue():
    df = pd.read_excel("commandes_catalogue.xlsx", sheet_name="commandes", header=0)
    df.columns = ["Magasin","ID_Magasin","Type_Client","Date","Livraison","Montant_TTC","Montant_HT","Frais_HT","Code_Promo","Remise"]
    df["Date"]        = pd.to_datetime(df["Date"].astype(str).str.extract(r"(\d{2}/\d{2}/\d{4})")[0], format="%d/%m/%Y", errors="coerce")
    df["Montant_TTC"] = pd.to_numeric(df["Montant_TTC"], errors="coerce").fillna(0)
    df["Code_Promo"]  = df["Code_Promo"].fillna("").astype(str).str.strip()
    df["A_Promo"]     = df["Code_Promo"] != ""
    df["Mois_Period"] = df["Date"].dt.to_period("M")
    return df

@st.cache_data
def load_catalogue_stores():
    df = pd.read_excel("commandes_catalogue.xlsx", sheet_name="Feuil5", header=0)
    df.columns = ["Magasin","ID_Magasin"]
    return sorted(df["Magasin"].dropna().unique().tolist())

df_e         = load_expert()
df_c         = load_catalogue()
all_stores_c = load_catalogue_stores()

ZOOM_CUTOFF  = pd.Period("2025-09", freq="M")
mois_periods = sorted(df_e["Mois_Period"].unique())
mois_order_e = {to_fr(p.to_timestamp().strftime("%B %Y")): str(p) for p in mois_periods}
date_min_e   = df_e["Date"].min().strftime("%d/%m/%Y")
date_max_e   = df_e["Date"].max().strftime("%d/%m/%Y")

MOIS_CAT = {
    "Septembre 2025":"2025-09","Octobre 2025":"2025-10","Novembre 2025":"2025-11",
    "Décembre 2025":"2025-12","Janvier 2026":"2026-01","Février 2026":"2026-02","Mars 2026":"2026-03",
}

# ── Onglets principaux ────────────────────────────────────────────────────────
tab_e, tab_c = st.tabs(["🏭  Expert", "📋  Catalogue"])


# ══════════════════════════════════════════════════════════════════════════════
# ONGLET EXPERT
# ══════════════════════════════════════════════════════════════════════════════
with tab_e:

    # Filtres inline
    f1, f2, f3, f4 = st.columns([1, 2, 2, 1])
    with f1:
        zoom_e = st.toggle("🔍 Zoom sept. 2025+", value=False, key="zoom_e")
    with f2:
        sel_mois_e = st.selectbox("📅 Mois", ["Tous les mois"] + list(mois_order_e.keys()), key="mois_e")
    with f3:
        sel_mag_e  = st.selectbox("🏪 Magasin", ["Tous les magasins"] + sorted(df_e["Magasin"].dropna().unique()), key="mag_e")
    with f4:
        st.markdown(f"<div style='padding-top:28px;color:#475569;font-size:12px'>📦 {len(df_e):,} commandes<br>📅 {date_min_e} → {date_max_e}</div>", unsafe_allow_html=True)

    st.markdown("<hr style='margin:12px 0 20px 0'>", unsafe_allow_html=True)

    # Filtrage
    dff_e = df_e.copy()
    if zoom_e:     dff_e = dff_e[dff_e["Mois_Period"] >= ZOOM_CUTOFF]
    if sel_mois_e != "Tous les mois":     dff_e = dff_e[dff_e["Mois_Period"] == pd.Period(mois_order_e[sel_mois_e], freq="M")]
    if sel_mag_e  != "Tous les magasins": dff_e = dff_e[dff_e["Magasin"] == sel_mag_e]

    # KPI
    nb_e = len(dff_e);  ca_e = dff_e["Montant_TTC"].sum();  pr_e = dff_e["A_Promo"].sum()
    pct_pr_e   = pr_e / nb_e * 100 if nb_e else 0
    nb_part_e  = dff_e["Type_Client"].isin(["Particulier comptant","Particulier en compte"]).sum()
    nb_pro_e   = (dff_e["Type_Client"] == "Professionnel").sum()
    pct_part_e = nb_part_e / nb_e * 100 if nb_e else 0
    pct_pro_e  = nb_pro_e  / nb_e * 100 if nb_e else 0
    ca_moy_e   = ca_e / nb_e if nb_e else 0

    c1,c2,c3,c4,c5 = st.columns(5)
    with c1: st.markdown(f"""<div class="kpi-card" style="--accent:#6366f1"><div class="kpi-label">Nombre de commandes</div><div class="kpi-value">{nb_e:,}</div><div class="kpi-sub">commandes enregistrées</div></div>""", unsafe_allow_html=True)
    with c2: st.markdown(f"""<div class="kpi-card" style="--accent:#10b981"><div class="kpi-label">Chiffre d'affaires TTC</div><div class="kpi-value">{ca_e:,.0f} €</div><div class="kpi-sub">montant total TTC</div></div>""", unsafe_allow_html=True)
    with c3: st.markdown(f"""<div class="kpi-card" style="--accent:#06b6d4"><div class="kpi-label">CA moyen / commande</div><div class="kpi-value">{ca_moy_e:,.0f} €</div><div class="kpi-sub">panier moyen TTC</div></div>""", unsafe_allow_html=True)
    with c4: st.markdown(f"""<div class="kpi-card" style="--accent:#f59e0b"><div class="kpi-label">Commandes avec promo</div><div class="kpi-value">{pct_pr_e:.1f}%</div><div class="kpi-sub">{pr_e:,} commandes sur {nb_e:,}</div></div>""", unsafe_allow_html=True)
    with c5: st.markdown(f"""<div class="kpi-card" style="--accent:#ec4899"><div class="kpi-label">Particuliers / Professionnels</div><div class="kpi-value">{pct_part_e:.0f}% / {pct_pro_e:.0f}%</div><div class="kpi-sub">{nb_part_e:,} particuliers · {nb_pro_e:,} pros</div></div>""", unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Graphiques
    src_e = (df_e[df_e["Mois_Period"] >= ZOOM_CUTOFF] if zoom_e else df_e) if sel_mag_e == "Tous les magasins" else dff_e
    monthly_e = (src_e.assign(Mois_Str=src_e["Mois_Period"].astype(str))
        .groupby("Mois_Str").agg(Nb_Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"))
        .reset_index().sort_values("Mois_Str"))
    monthly_e["Pct_Promo"]  = monthly_e["Nb_Promo"] / monthly_e["Nb_Commandes"] * 100
    monthly_e["Mois_Label"] = monthly_e["Mois_Str"].apply(lambda s: to_fr(pd.Period(s, freq="M").to_timestamp().strftime("%b %Y")))

    r1l, r1r = st.columns(2)
    with r1l:
        st.markdown('<div class="section-title">📈 CA TTC par mois</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Bar(x=monthly_e["Mois_Label"], y=monthly_e["CA_TTC"], marker_color=COLORS["green"], marker_line_width=0,
            text=[f"{v:,.0f} €" for v in monthly_e["CA_TTC"]], textposition="outside", textfont=dict(size=9, color=TEXT)))
        dark_layout(fig, small_ticks=True); fig.update_yaxes(ticksuffix=" €"); fig.update_xaxes(tickangle=-45)
        st.plotly_chart(fig, use_container_width=True)
    with r1r:
        st.markdown('<div class="section-title">📦 Nombre de commandes par mois</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Scatter(x=monthly_e["Mois_Label"], y=monthly_e["Nb_Commandes"], mode="lines+markers",
            line=dict(color=COLORS["violet"], width=2), marker=dict(size=5, color=COLORS["violet"])))
        dark_layout(fig, small_ticks=True); fig.update_xaxes(tickangle=-45)
        st.plotly_chart(fig, use_container_width=True)

    r2l, r2r = st.columns(2)
    with r2l:
        st.markdown('<div class="section-title">🏷️ % Commandes avec promotion par mois</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Bar(x=monthly_e["Mois_Label"], y=monthly_e["Pct_Promo"], marker_color=COLORS["amber"], marker_line_width=0,
            text=[f"{v:.1f}%" for v in monthly_e["Pct_Promo"]], textposition="outside", textfont=dict(size=9, color=TEXT)))
        dark_layout(fig, small_ticks=True)
        fig.update_yaxes(ticksuffix="%", range=[0, max(monthly_e["Pct_Promo"].max() * 1.3, 5)]); fig.update_xaxes(tickangle=-45)
        st.plotly_chart(fig, use_container_width=True)
    with r2r:
        st.markdown('<div class="section-title">👥 Répartition Particuliers / Professionnels</div>', unsafe_allow_html=True)
        tc = dff_e["Type_Client"].value_counts().reset_index(); tc.columns = ["Type","Nb"]
        fig = go.Figure(go.Pie(labels=tc["Type"], values=tc["Nb"], hole=0.55,
            marker=dict(colors=[COLORS["pink"],COLORS["blue"],COLORS["teal"]], line=dict(color=CARD, width=3)),
            textinfo="label+percent", textfont=dict(size=12, color="#f1f5f9")))
        fig.update_layout(paper_bgcolor=CARD, height=320, margin=dict(l=10,r=10,t=20,b=10), font=dict(color=TEXT), showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5, font=dict(color=TEXT)),
            annotations=[dict(text=f"<b style='color:#f1f5f9'>{nb_e:,}</b><br><span style='color:{TEXT}'>commandes</span>", x=0.5, y=0.5, font_size=13, showarrow=False)])
        st.plotly_chart(fig, use_container_width=True)

    # Tableau
    st.markdown('<div class="section-title">🏪 Récapitulatif par magasin</div>', unsafe_allow_html=True)
    recap_e = (dff_e.groupby("Magasin").agg(Nb_Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"),
        Nb_Particulier=("Type_Client", lambda x: x.isin(["Particulier comptant","Particulier en compte"]).sum()),
        Nb_Pro=("Type_Client", lambda x: (x=="Professionnel").sum())).reset_index().sort_values("CA_TTC", ascending=False))
    missing_e = [s for s in sorted(df_e["Magasin"].dropna().unique()) if s not in recap_e["Magasin"].values]
    if missing_e:
        recap_e = pd.concat([recap_e, pd.DataFrame({"Magasin":missing_e,"Nb_Commandes":0,"CA_TTC":0.0,"Nb_Promo":0,"Nb_Particulier":0,"Nb_Pro":0})], ignore_index=True).sort_values("CA_TTC", ascending=False)
    recap_e["% Promo"] = recap_e.apply(lambda r: f"{r['Nb_Promo']/r['Nb_Commandes']*100:.1f}%" if r["Nb_Commandes"]>0 else "—", axis=1)
    recap_e["CA TTC"]  = recap_e["CA_TTC"].apply(lambda x: f"{x:,.2f} €" if x>0 else "—")
    st.dataframe(recap_e[["Magasin","Nb_Commandes","CA TTC","% Promo","Nb_Particulier","Nb_Pro"]].rename(columns={"Nb_Commandes":"Commandes","Nb_Particulier":"Particuliers","Nb_Pro":"Pros"}),
        use_container_width=True, hide_index=True, height=min(650, 42 + len(recap_e) * 35))


# ══════════════════════════════════════════════════════════════════════════════
# ONGLET CATALOGUE
# ══════════════════════════════════════════════════════════════════════════════
with tab_c:

    # Filtres inline
    f1, f2, f3 = st.columns([2, 2, 1])
    with f1:
        sel_mois_c = st.selectbox("📅 Mois", ["Tous les mois"] + list(MOIS_CAT.keys()), key="mois_c")
    with f2:
        sel_mag_c  = st.selectbox("🏪 Magasin", ["Tous les magasins"] + sorted(df_c["Magasin"].dropna().unique()), key="mag_c")
    with f3:
        st.markdown(f"<div style='padding-top:28px;color:#475569;font-size:12px'>📦 {len(df_c)} commandes<br>🏪 {len(all_stores_c)} magasins référencés</div>", unsafe_allow_html=True)

    st.markdown("<hr style='margin:12px 0 20px 0'>", unsafe_allow_html=True)

    # Filtrage
    dff_c = df_c.copy()
    if sel_mois_c != "Tous les mois":     dff_c = dff_c[dff_c["Mois_Period"] == pd.Period(MOIS_CAT[sel_mois_c], freq="M")]
    if sel_mag_c  != "Tous les magasins": dff_c = dff_c[dff_c["Magasin"] == sel_mag_c]

    # KPI
    nb_c = len(dff_c);  ca_c = dff_c["Montant_TTC"].sum();  pr_c = dff_c["A_Promo"].sum()
    pct_pr_c   = pr_c / nb_c * 100 if nb_c else 0
    nb_part_c  = (dff_c["Type_Client"] == "Particulier comptant").sum()
    nb_pro_c   = (dff_c["Type_Client"] == "Professionnel").sum()
    pct_part_c = nb_part_c / nb_c * 100 if nb_c else 0
    pct_pro_c  = nb_pro_c  / nb_c * 100 if nb_c else 0
    ca_moy_c   = ca_c / nb_c if nb_c else 0

    c1,c2,c3,c4,c5 = st.columns(5)
    with c1: st.markdown(f"""<div class="kpi-card" style="--accent:#6366f1"><div class="kpi-label">Nombre de commandes</div><div class="kpi-value">{nb_c}</div><div class="kpi-sub">commandes enregistrées</div></div>""", unsafe_allow_html=True)
    with c2: st.markdown(f"""<div class="kpi-card" style="--accent:#10b981"><div class="kpi-label">Chiffre d'affaires TTC</div><div class="kpi-value">{ca_c:,.0f} €</div><div class="kpi-sub">montant total TTC</div></div>""", unsafe_allow_html=True)
    with c3: st.markdown(f"""<div class="kpi-card" style="--accent:#06b6d4"><div class="kpi-label">CA moyen / commande</div><div class="kpi-value">{ca_moy_c:,.0f} €</div><div class="kpi-sub">panier moyen TTC</div></div>""", unsafe_allow_html=True)
    with c4: st.markdown(f"""<div class="kpi-card" style="--accent:#f59e0b"><div class="kpi-label">Commandes avec promo</div><div class="kpi-value">{pct_pr_c:.1f}%</div><div class="kpi-sub">{pr_c} commandes sur {nb_c}</div></div>""", unsafe_allow_html=True)
    with c5: st.markdown(f"""<div class="kpi-card" style="--accent:#ec4899"><div class="kpi-label">Particuliers / Professionnels</div><div class="kpi-value">{pct_part_c:.0f}% / {pct_pro_c:.0f}%</div><div class="kpi-sub">{nb_part_c} particuliers · {nb_pro_c} pros</div></div>""", unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Graphiques
    src_c = df_c if sel_mag_c == "Tous les magasins" else dff_c
    monthly_c = (src_c.assign(Mois_Str=src_c["Mois_Period"].astype(str))
        .groupby("Mois_Str").agg(Nb_Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"))
        .reset_index().sort_values("Mois_Str"))
    monthly_c["Pct_Promo"]  = monthly_c["Nb_Promo"] / monthly_c["Nb_Commandes"] * 100
    monthly_c["Mois_Label"] = pd.to_datetime(monthly_c["Mois_Str"]).dt.strftime("%b %Y")

    r1l, r1r = st.columns(2)
    with r1l:
        st.markdown('<div class="section-title">📈 CA TTC par mois</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Bar(x=monthly_c["Mois_Label"], y=monthly_c["CA_TTC"], marker_color=COLORS["green"], marker_line_width=0,
            text=[f"{v:,.0f} €" for v in monthly_c["CA_TTC"]], textposition="outside", textfont=dict(size=11, color=TEXT)))
        dark_layout(fig); fig.update_yaxes(ticksuffix=" €")
        st.plotly_chart(fig, use_container_width=True)
    with r1r:
        st.markdown('<div class="section-title">📦 Nombre de commandes par mois</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Scatter(x=monthly_c["Mois_Label"], y=monthly_c["Nb_Commandes"],
            mode="lines+markers+text", line=dict(color=COLORS["violet"], width=3),
            marker=dict(size=8, color=COLORS["violet"]), text=monthly_c["Nb_Commandes"],
            textposition="top center", textfont=dict(size=12, color=COLORS["violet"])))
        dark_layout(fig)
        st.plotly_chart(fig, use_container_width=True)

    r2l, r2r = st.columns(2)
    with r2l:
        st.markdown('<div class="section-title">🏷️ % Commandes avec promotion par mois</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Bar(x=monthly_c["Mois_Label"], y=monthly_c["Pct_Promo"], marker_color=COLORS["amber"], marker_line_width=0,
            text=[f"{v:.1f}%" for v in monthly_c["Pct_Promo"]], textposition="outside", textfont=dict(size=11, color=TEXT)))
        dark_layout(fig); fig.update_yaxes(ticksuffix="%", range=[0,100])
        st.plotly_chart(fig, use_container_width=True)
    with r2r:
        st.markdown('<div class="section-title">👥 Répartition Particuliers / Professionnels</div>', unsafe_allow_html=True)
        tc = dff_c["Type_Client"].value_counts().reset_index(); tc.columns = ["Type","Nb"]
        tc["Label"] = tc["Type"].map({"Particulier comptant":"Particulier","Professionnel":"Professionnel"}).fillna(tc["Type"])
        fig = go.Figure(go.Pie(labels=tc["Label"], values=tc["Nb"], hole=0.55,
            marker=dict(colors=[COLORS["pink"],COLORS["blue"]], line=dict(color=CARD, width=3)),
            textinfo="label+percent", textfont=dict(size=13, color="#f1f5f9")))
        fig.update_layout(paper_bgcolor=CARD, height=320, margin=dict(l=10,r=10,t=20,b=10), font=dict(color=TEXT), showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.1, xanchor="center", x=0.5, font=dict(color=TEXT)),
            annotations=[dict(text=f"<b style='color:#f1f5f9'>{nb_c}</b><br><span style='color:{TEXT}'>commandes</span>", x=0.5, y=0.5, font_size=14, showarrow=False)])
        st.plotly_chart(fig, use_container_width=True)

    # Tableau
    st.markdown('<div class="section-title">🏪 Récapitulatif par magasin</div>', unsafe_allow_html=True)
    recap_c = (dff_c.groupby("Magasin").agg(Nb_Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"),
        Nb_Particulier=("Type_Client", lambda x: (x=="Particulier comptant").sum()),
        Nb_Pro=("Type_Client", lambda x: (x=="Professionnel").sum())).reset_index())
    missing_c = [s for s in all_stores_c if s not in recap_c["Magasin"].values]
    if missing_c:
        recap_c = pd.concat([recap_c, pd.DataFrame({"Magasin":missing_c,"Nb_Commandes":0,"CA_TTC":0.0,"Nb_Promo":0,"Nb_Particulier":0,"Nb_Pro":0})], ignore_index=True)
    recap_c = recap_c.sort_values("CA_TTC", ascending=False)
    recap_c["% Promo"] = recap_c.apply(lambda r: f"{r['Nb_Promo']/r['Nb_Commandes']*100:.1f}%" if r["Nb_Commandes"]>0 else "—", axis=1)
    recap_c["CA TTC"]  = recap_c["CA_TTC"].apply(lambda x: f"{x:,.2f} €" if x>0 else "—")
    st.dataframe(recap_c[["Magasin","Nb_Commandes","CA TTC","% Promo","Nb_Particulier","Nb_Pro"]].rename(columns={"Nb_Commandes":"Commandes","Nb_Particulier":"Particuliers","Nb_Pro":"Pros"}),
        use_container_width=True, hide_index=True, height=min(620, 42 + len(recap_c) * 35))

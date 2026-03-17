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

st.markdown("""
<style>
    .stApp, .main, [data-testid="stAppViewContainer"] { background-color: #0f1117 !important; }
    [data-testid="stHeader"] { background-color: #0f1117 !important; }
    [data-testid="stSidebar"] { display: none !important; }
    [data-testid="collapsedControl"] { display: none !important; }
    .kpi-card {
        background: #1a1d27; border-radius: 12px; padding: 20px 24px;
        box-shadow: 0 2px 16px rgba(0,0,0,0.4); text-align: center;
        border-top: 4px solid var(--accent);
    }
    .kpi-label { font-size: 12px; color: #64748b; font-weight: 700; text-transform: uppercase; letter-spacing: 0.8px; margin-bottom: 8px; }
    .kpi-value { font-size: 32px; font-weight: 800; color: #f1f5f9; line-height: 1; }
    .kpi-sub   { font-size: 12px; color: #475569; margin-top: 6px; }
    .section-title { font-size: 17px; font-weight: 700; color: #cbd5e1; margin: 20px 0 10px 0; }
    h1, h2, h3 { color: #e2e8f0 !important; }
    hr { border-color: #2d3148 !important; }
    .stSelectbox label, .stMultiSelect label { font-weight: 600; color: #94a3b8 !important; }
    .stTabs [data-baseweb="tab-list"] { background-color: #1a1d27; border-radius: 14px; padding: 6px; gap: 6px; margin-bottom: 8px; }
    .stTabs [data-baseweb="tab"] { background-color: transparent; color: #64748b; border-radius: 10px; font-weight: 700; font-size: 18px; padding: 14px 48px; transition: all 0.2s; }
    .stTabs [aria-selected="true"] { background-color: #2d3148 !important; color: #f1f5f9 !important; }
    .stTabs [data-baseweb="tab-border"] { display: none; }
    .stTabs [data-baseweb="tab-panel"] { padding-top: 24px; }
    /* Style radio comme boutons */
    div[data-testid="stHorizontalBlock"] .stRadio > div { flex-direction: row; gap: 8px; }
    .stRadio label { background: #1a1d27; border: 1px solid #2d3148; border-radius: 8px; padding: 6px 16px; color: #94a3b8; cursor: pointer; }
    .stRadio label:has(input:checked) { background: #2d3148; color: #f1f5f9; border-color: #6366f1; }
</style>
""", unsafe_allow_html=True)

CARD  = "#1a1d27"
GRID  = "#2d3148"
TEXT  = "#94a3b8"
COLORS = {"violet":"#6366f1","green":"#10b981","amber":"#f59e0b","pink":"#ec4899","blue":"#3b82f6","teal":"#06b6d4"}

def dark_layout(fig, height=320, small_ticks=False):
    size = 9 if small_ticks else 11
    fig.update_layout(
        paper_bgcolor=CARD, plot_bgcolor=CARD, height=height,
        margin=dict(l=10, r=10, t=20, b=10), font=dict(color=TEXT), showlegend=False,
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
    df["Annee"]       = df["Date"].dt.year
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
    df["Annee"]       = df["Date"].dt.year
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

mois_periods_c = sorted(df_c["Mois_Period"].unique())
mois_order_c   = {to_fr(p.to_timestamp().strftime("%B %Y")): str(p) for p in mois_periods_c}

# ── Helper : render KPIs + graphiques + tableau ───────────────────────────────
def render_kpis(dff, nb_suffix=""):
    nb   = len(dff);  ca = dff["Montant_TTC"].sum();  pr = dff["A_Promo"].sum()
    pct_pr   = pr / nb * 100 if nb else 0
    nb_part  = dff["Type_Client"].isin(["Particulier comptant","Particulier en compte"]).sum()
    nb_pro   = (dff["Type_Client"] == "Professionnel").sum()
    pct_part = nb_part / nb * 100 if nb else 0
    pct_pro  = nb_pro  / nb * 100 if nb else 0
    ca_moy   = ca / nb if nb else 0
    c1,c2,c3,c4,c5 = st.columns(5)
    with c1: st.markdown(f"""<div class="kpi-card" style="--accent:#6366f1"><div class="kpi-label">Nombre de commandes</div><div class="kpi-value">{nb:,}</div><div class="kpi-sub">commandes enregistrées</div></div>""", unsafe_allow_html=True)
    with c2: st.markdown(f"""<div class="kpi-card" style="--accent:#10b981"><div class="kpi-label">Chiffre d'affaires TTC</div><div class="kpi-value">{ca:,.0f} €</div><div class="kpi-sub">montant total TTC</div></div>""", unsafe_allow_html=True)
    with c3: st.markdown(f"""<div class="kpi-card" style="--accent:#06b6d4"><div class="kpi-label">CA moyen / commande</div><div class="kpi-value">{ca_moy:,.0f} €</div><div class="kpi-sub">panier moyen TTC</div></div>""", unsafe_allow_html=True)
    with c4: st.markdown(f"""<div class="kpi-card" style="--accent:#f59e0b"><div class="kpi-label">Commandes avec promo</div><div class="kpi-value">{pct_pr:.1f}%</div><div class="kpi-sub">{pr:,} commandes sur {nb:,}</div></div>""", unsafe_allow_html=True)
    with c5: st.markdown(f"""<div class="kpi-card" style="--accent:#ec4899"><div class="kpi-label">Particuliers / Professionnels</div><div class="kpi-value">{pct_part:.0f}% / {pct_pro:.0f}%</div><div class="kpi-sub">{nb_part:,} particuliers · {nb_pro:,} pros</div></div>""", unsafe_allow_html=True)
    return nb

def render_graphs(src, view_mode, label_fn, small=False, pie_types=None, nb_total=0):
    # Agrégation selon vue mensuelle ou année
    if view_mode == "année":
        agg = (src.assign(Periode=src["Annee"].astype(str))
            .groupby("Periode").agg(Nb_Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"))
            .reset_index().sort_values("Periode"))
        agg["Pct_Promo"]  = agg["Nb_Promo"] / agg["Nb_Commandes"] * 100
        agg["Label"]      = agg["Periode"]
    else:
        agg = (src.assign(Periode=src["Mois_Period"].astype(str))
            .groupby("Periode").agg(Nb_Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"))
            .reset_index().sort_values("Periode"))
        agg["Pct_Promo"]  = agg["Nb_Promo"] / agg["Nb_Commandes"] * 100
        agg["Label"]      = agg["Periode"].apply(label_fn)

    r1l, r1r = st.columns(2)
    with r1l:
        st.markdown(f'<div class="section-title">📈 CA TTC par {view_mode.lower().replace("elle","")}</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Bar(x=agg["Label"], y=agg["CA_TTC"], marker_color=COLORS["green"], marker_line_width=0,
            text=[f"{v:,.0f} €" for v in agg["CA_TTC"]], textposition="outside", textfont=dict(size=9 if small else 11, color=TEXT)))
        dark_layout(fig, small_ticks=small); fig.update_yaxes(ticksuffix=" €")
        if small: fig.update_xaxes(tickangle=-45)
        st.plotly_chart(fig, use_container_width=True)
    with r1r:
        st.markdown(f'<div class="section-title">📦 Commandes par {view_mode.lower().replace("elle","")}</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Scatter(x=agg["Label"], y=agg["Nb_Commandes"], mode="lines+markers",
            line=dict(color=COLORS["violet"], width=2), marker=dict(size=5, color=COLORS["violet"])))
        dark_layout(fig, small_ticks=small)
        if small: fig.update_xaxes(tickangle=-45)
        st.plotly_chart(fig, use_container_width=True)

    r2l, r2r = st.columns(2)
    with r2l:
        st.markdown(f'<div class="section-title">🏷️ % Promo par {view_mode.lower().replace("elle","")}</div>', unsafe_allow_html=True)
        fig = go.Figure(go.Bar(x=agg["Label"], y=agg["Pct_Promo"], marker_color=COLORS["amber"], marker_line_width=0,
            text=[f"{v:.1f}%" for v in agg["Pct_Promo"]], textposition="outside", textfont=dict(size=9 if small else 11, color=TEXT)))
        dark_layout(fig, small_ticks=small)
        fig.update_yaxes(ticksuffix="%", range=[0, max(agg["Pct_Promo"].max() * 1.3, 5)])
        if small: fig.update_xaxes(tickangle=-45)
        st.plotly_chart(fig, use_container_width=True)
    with r2r:
        st.markdown('<div class="section-title">👥 Répartition Particuliers / Professionnels</div>', unsafe_allow_html=True)
        tc = src["Type_Client"].value_counts().reset_index(); tc.columns = ["Type","Nb"]
        colors_pie = [COLORS["pink"],COLORS["blue"],COLORS["teal"]]
        if pie_types:
            tc["Label"] = tc["Type"].map(pie_types).fillna(tc["Type"])
        else:
            tc["Label"] = tc["Type"]
        fig = go.Figure(go.Pie(labels=tc["Label"], values=tc["Nb"], hole=0.55,
            marker=dict(colors=colors_pie, line=dict(color=CARD, width=3)),
            textinfo="label+percent", textfont=dict(size=12, color="#f1f5f9")))
        fig.update_layout(paper_bgcolor=CARD, height=320, margin=dict(l=10,r=10,t=20,b=10), font=dict(color=TEXT), showlegend=True,
            legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5, font=dict(color=TEXT)),
            annotations=[dict(text=f"<b style='color:#f1f5f9'>{nb_total:,}</b><br><span style='color:{TEXT}'>commandes</span>", x=0.5, y=0.5, font_size=13, showarrow=False)])
        st.plotly_chart(fig, use_container_width=True)

def render_tableau_expert(dff, df_full):
    st.markdown('<div class="section-title">🏪 Récapitulatif par magasin</div>', unsafe_allow_html=True)
    recap = (dff.groupby("Magasin").agg(
        Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"),
        Particuliers=("Type_Client", lambda x: x.isin(["Particulier comptant","Particulier en compte"]).sum()),
        Pros=("Type_Client", lambda x: (x=="Professionnel").sum())).reset_index().sort_values("CA_TTC", ascending=False))
    missing = [s for s in sorted(df_full["Magasin"].dropna().unique()) if s not in recap["Magasin"].values]
    if missing:
        recap = pd.concat([recap, pd.DataFrame({"Magasin":missing,"Commandes":0,"CA_TTC":0.0,"Nb_Promo":0,"Particuliers":0,"Pros":0})], ignore_index=True).sort_values("CA_TTC", ascending=False)
    # Colonnes numériques pour tri correct — formatage via column_config
    recap["% Promo"] = recap.apply(lambda r: round(r["Nb_Promo"]/r["Commandes"]*100, 1) if r["Commandes"]>0 else 0.0, axis=1)
    display = recap[["Magasin","Commandes","CA_TTC","% Promo","Particuliers","Pros"]].rename(columns={"CA_TTC":"CA TTC (€)"})
    st.dataframe(display, use_container_width=True, hide_index=True,
        height=min(650, 42 + len(display) * 35),
        column_config={
            "CA TTC (€)": st.column_config.NumberColumn(format="%.2f €"),
            "% Promo":    st.column_config.NumberColumn(format="%.1f %%"),
        })

def render_tableau_catalogue(dff, all_stores):
    st.markdown('<div class="section-title">🏪 Récapitulatif par magasin</div>', unsafe_allow_html=True)
    recap = (dff.groupby("Magasin").agg(
        Commandes=("Montant_TTC","count"), CA_TTC=("Montant_TTC","sum"), Nb_Promo=("A_Promo","sum"),
        Particuliers=("Type_Client", lambda x: (x=="Particulier comptant").sum()),
        Pros=("Type_Client", lambda x: (x=="Professionnel").sum())).reset_index())
    missing = [s for s in all_stores if s not in recap["Magasin"].values]
    if missing:
        recap = pd.concat([recap, pd.DataFrame({"Magasin":missing,"Commandes":0,"CA_TTC":0.0,"Nb_Promo":0,"Particuliers":0,"Pros":0})], ignore_index=True)
    recap = recap.sort_values("CA_TTC", ascending=False)
    recap["% Promo"] = recap.apply(lambda r: round(r["Nb_Promo"]/r["Commandes"]*100, 1) if r["Commandes"]>0 else 0.0, axis=1)
    display = recap[["Magasin","Commandes","CA_TTC","% Promo","Particuliers","Pros"]].rename(columns={"CA_TTC":"CA TTC (€)"})
    st.dataframe(display, use_container_width=True, hide_index=True,
        height=min(620, 42 + len(display) * 35),
        column_config={
            "CA TTC (€)": st.column_config.NumberColumn(format="%.2f €"),
            "% Promo":    st.column_config.NumberColumn(format="%.1f %%"),
        })

# ── Onglets ───────────────────────────────────────────────────────────────────
tab_e, tab_c = st.tabs(["🏭  Expert", "📋  Catalogue"])


# ══════════════════════════════════════════════════════════════════════════════
# ONGLET EXPERT
# ══════════════════════════════════════════════════════════════════════════════
with tab_e:

    # Filtres
    f1, f2, f3, f4, f5 = st.columns([1, 1, 3, 2, 1])
    with f1:
        zoom_e    = st.toggle("Zoom sept. 2025+ (période catalogue)", value=False, key="zoom_e")
    with f2:
        view_e    = st.radio("Périodicité choisie", ["mois","année"], horizontal=True)
    with f3:
        all_mois_e = list(mois_order_e.keys())
        sel_mois_e = st.multiselect("📅 Mois (multi-sélection)", all_mois_e, key="mois_e",
                                    placeholder="Tous les mois")
    with f4:
        sel_mag_e  = st.selectbox("🏪 Magasin", ["Tous les magasins"] + sorted(df_e["Magasin"].dropna().unique()), key="mag_e")
    with f5:
        st.markdown(f"<div style='padding-top:28px;color:#475569;font-size:12px'>📦 {len(df_e):,} cmd<br>📅 {date_min_e}→{date_max_e}</div>", unsafe_allow_html=True)

    st.markdown("<hr style='margin:12px 0 20px 0'>", unsafe_allow_html=True)

    # Filtrage
    dff_e = df_e.copy()
    if zoom_e: dff_e = dff_e[dff_e["Mois_Period"] >= ZOOM_CUTOFF]
    if sel_mois_e:
        periods_sel = [pd.Period(mois_order_e[m], freq="M") for m in sel_mois_e]
        dff_e = dff_e[dff_e["Mois_Period"].isin(periods_sel)]
    if sel_mag_e != "Tous les magasins": dff_e = dff_e[dff_e["Magasin"] == sel_mag_e]

    nb_e = render_kpis(dff_e)
    st.markdown("<br>", unsafe_allow_html=True)

    src_e = (df_e[df_e["Mois_Period"] >= ZOOM_CUTOFF] if zoom_e else df_e) if sel_mag_e == "Tous les magasins" else dff_e
    if sel_mois_e and sel_mag_e == "Tous les magasins":
        periods_sel = [pd.Period(mois_order_e[m], freq="M") for m in sel_mois_e]
        src_e = src_e[src_e["Mois_Period"].isin(periods_sel)]

    render_graphs(src_e, view_e,
        label_fn=lambda s: to_fr(pd.Period(s, freq="M").to_timestamp().strftime("%b %Y")),
        small=True, nb_total=nb_e)

    render_tableau_expert(dff_e, df_e)


# ══════════════════════════════════════════════════════════════════════════════
# ONGLET CATALOGUE
# ══════════════════════════════════════════════════════════════════════════════
with tab_c:

    # Filtres
    f1, f2, f3, f4 = st.columns([1, 3, 2, 1])
    with f1:
        view_c    = st.radio("Périodicité choisie", ["mois","année"], key="view_c", horizontal=True)
    with f2:
        all_mois_c = list(mois_order_c.keys())
        sel_mois_c = st.multiselect("📅 Mois (multi-sélection)", all_mois_c, key="mois_c",
                                    placeholder="Tous les mois")
    with f3:
        sel_mag_c  = st.selectbox("🏪 Magasin", ["Tous les magasins"] + sorted(df_c["Magasin"].dropna().unique()), key="mag_c")
    with f4:
        st.markdown(f"<div style='padding-top:28px;color:#475569;font-size:12px'>📦 {len(df_c)} cmd<br>🏪 {len(all_stores_c)} magasins</div>", unsafe_allow_html=True)

    st.markdown("<hr style='margin:12px 0 20px 0'>", unsafe_allow_html=True)

    # Filtrage
    dff_c = df_c.copy()
    if sel_mois_c:
        periods_sel_c = [pd.Period(mois_order_c[m], freq="M") for m in sel_mois_c]
        dff_c = dff_c[dff_c["Mois_Period"].isin(periods_sel_c)]
    if sel_mag_c != "Tous les magasins": dff_c = dff_c[dff_c["Magasin"] == sel_mag_c]

    nb_c = render_kpis(dff_c)
    st.markdown("<br>", unsafe_allow_html=True)

    src_c = df_c if sel_mag_c == "Tous les magasins" else dff_c
    if sel_mois_c and sel_mag_c == "Tous les magasins":
        periods_sel_c = [pd.Period(mois_order_c[m], freq="M") for m in sel_mois_c]
        src_c = src_c[src_c["Mois_Period"].isin(periods_sel_c)]

    render_graphs(src_c, view_c,
        label_fn=lambda s: to_fr(pd.Period(s, freq="M").to_timestamp().strftime("%b %Y")),
        small=False,
        pie_types={"Particulier comptant":"Particulier","Professionnel":"Professionnel"},
        nb_total=nb_c)

    render_tableau_catalogue(dff_c, all_stores_c)

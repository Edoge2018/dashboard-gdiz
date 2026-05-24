import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import base64
import os

# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Analyse Doublons GDIZ — ANPE Bénin",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─────────────────────────────────────────────
# COULEURS
# ─────────────────────────────────────────────
C_BLUE  = "#1F4E79"
C_MBLU  = "#2E75B6"
C_LBLU  = "#DEEAF1"
C_RED   = "#C00000"
C_GREEN = "#375623"
C_LGRN  = "#E2EFDA"
C_YELL  = "#FFF2CC"

# ─────────────────────────────────────────────
# CSS
# ─────────────────────────────────────────────
st.markdown(f"""
<style>
    .main {{ background-color: #FAFAFA; }}
    .block-container {{ padding-top: 3rem; padding-bottom: 1rem; }}
    .kpi-card {{
        background: white; border-radius: 10px; padding: 1.2rem;
        text-align: center; border-left: 5px solid {C_BLUE};
        box-shadow: 0 2px 8px rgba(0,0,0,0.08); margin-bottom: 0.5rem;
    }}
    .kpi-val  {{ font-size: 2.2rem; font-weight: 800; color: {C_BLUE}; margin: 0; line-height: 1.1; }}
    .kpi-red  {{ color: {C_RED}; }}
    .kpi-grn  {{ color: {C_GREEN}; }}
    .kpi-lab  {{ font-size: 0.82rem; color: #555; margin-top: 4px; font-weight: 500; }}
    .insight  {{ background:{C_LBLU}; border-left:5px solid {C_MBLU}; border-radius:6px; padding:0.9rem 1.1rem; margin:0.6rem 0; font-size:0.9rem; color:{C_BLUE}; }}
    .warn     {{ background:{C_YELL}; border-left:5px solid #F0A000; border-radius:6px; padding:0.9rem 1.1rem; margin:0.6rem 0; font-size:0.9rem; color:#5a3e00; }}
    .success  {{ background:{C_LGRN}; border-left:5px solid {C_GREEN}; border-radius:6px; padding:0.9rem 1.1rem; margin:0.6rem 0; font-size:0.9rem; color:{C_GREEN}; }}
    .decision {{ background:#FFF0F0; border-left:5px solid {C_RED}; border-radius:6px; padding:1rem 1.2rem; margin:0.8rem 0; font-size:0.88rem; color:#3a0000; }}
    .section-title {{ background:{C_BLUE}; color:white; padding:0.5rem 1rem; border-radius:6px; font-weight:700; font-size:1rem; margin:1rem 0 0.5rem 0; }}
    footer {{ visibility: hidden; }}
    div[data-testid="stSidebarContent"] {{ background:{C_BLUE}; }}
    div[data-testid="stSidebarContent"] label,
    div[data-testid="stSidebarContent"] .stRadio label,
    div[data-testid="stSidebarContent"] .stSelectbox label,
    div[data-testid="stSidebarContent"] h1,
    div[data-testid="stSidebarContent"] h2,
    div[data-testid="stSidebarContent"] h3,
    div[data-testid="stSidebarContent"] p {{ color: white !important; }}
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# 🔐 MOT DE PASSE
# ─────────────────────────────────────────────
def check_password():
    """Vérifie le mot de passe avant d'accéder au dashboard."""
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False

    if st.session_state.authenticated:
        return True

    # Écran de connexion
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown("<br><br>", unsafe_allow_html=True)
        if os.path.exists("LOGO_ANPE.png"):
            st.image("LOGO_ANPE.png", width=200)
        st.markdown(f"""
        <div style="text-align:center;margin-bottom:1.5rem;">
            <h2 style="color:{C_BLUE};font-weight:800;">Analyse Doublons GDIZ</h2>
            <p style="color:#555;">ANPE Bénin — Accès sécurisé</p>
        </div>
        """, unsafe_allow_html=True)

        pwd = st.text_input("🔑 Mot de passe", type="password", placeholder="Entrez le mot de passe")

        if st.button("Accéder au dashboard", use_container_width=True, type="primary"):
            correct_pwd = st.secrets.get("PASSWORD", "gdiz2026")
            if pwd == correct_pwd:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("❌ Mot de passe incorrect. Veuillez réessayer.")

        st.markdown(f"""
        <div style="text-align:center;margin-top:2rem;color:#AAA;font-size:0.78rem;">
        Usage interne et confidentiel — ANPE Bénin
        </div>
        """, unsafe_allow_html=True)
    return False

if not check_password():
    st.stop()

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────
def kpi(val, label, color="blue"):
    cls = "kpi-red" if color=="red" else ("kpi-grn" if color=="green" else "")
    return f'<div class="kpi-card"><p class="kpi-val {cls}">{val}</p><p class="kpi-lab">{label}</p></div>'

def box(text, typ="insight"):
    icons = {"insight":"🔑","warn":"⚠️","success":"📈","decision":"💡"}
    return f'<div class="{typ}">{icons.get(typ,"ℹ️")} {text}</div>'

def dhm(d):
    if pd.isna(d) or float(d) <= 0: return "—"
    d = float(d)
    y=int(d//365); r=d%365; mo=int(r//30); dy=int(r%30)
    p=[]
    if y:  p.append(f"{y} an{'s' if y>1 else ''}")
    if mo: p.append(f"{mo} mois")
    if dy: p.append(f"{dy} jours")
    return " ".join(p) or "—"

def to_excel(df):
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as w:
        df.to_excel(w, index=False, sheet_name="Données")
    return buf.getvalue()

def dl_btn(df, filename, label):
    b64 = base64.b64encode(to_excel(df)).decode()
    return f'<a href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}" download="{filename}" style="background:{C_BLUE};color:white;padding:0.4rem 1rem;border-radius:5px;text-decoration:none;font-size:0.85rem;display:inline-block;margin:4px 0;">📥 {label}</a>'

# ─────────────────────────────────────────────
# DONNÉES NPI IDENTIQUES (44 personnes)
# ─────────────────────────────────────────────
NPI_IDENT = [
    [246020260,"1671","Female","90012079","AFANOU JESUGNON SYLVIE JOIE","06/12/2024","07/04/2025","ATLANTIQUE I","ALLADA","GTC",""],
    [246020260,"10","M","62268348","AYEKAME ONIODJE ALEXANDRE","16/01/2024","15/07/2024","COLLINES","DASSA-ZOUME","UNICARTON","Doublon"],
    [294191438,"1548","Female","153725959","HOUNDEVE PRISCILLE","06/12/2024","07/04/2025","ATLANTIQUE II","ABOMEY-CALAVI","GTC",""],
    [294191438,"1367","F","61684467","ZINSE Jeanne","01/03/2024","29/10/2024","MONO","HOUEYOGBE","AKAJU","Doublon"],
    [685871787,"231","M","53473207","TOSSOU TAMKPINOU ABDO CESAIR","04/07/2024","03/07/2025","ZOU","ZAGNANADO","BTC",""],
    [685871787,"361","M","66077608","ADOKO TADAGBE RODRIGUE","04/07/2024","03/07/2025","ZOU","ZAGNANADO","BTC","Doublon"],
    [923616418,"1524","Male","157347578","DIDOHOU YENANDO HERMANN","06/12/2024","06/04/2025","ATLANTIQUE I","ALLADA","GTC",""],
    [923616418,"609","F","66795204","AKPATA OLOUWAFOUMI ESTELLE","15/09/2023","15/05/2024","ATLANTIQUE","ZE","AKAJU","Doublon"],
    [1067730705,"1534","Male","157725373","HOUNSA AGOSSOU IRENE","06/12/2024","06/04/2025","ATLANTIQUE 2","ZE","GTC",""],
    [1067730705,"420","F","64764424","LOKONON MAHOULE AMEN","16/08/2023","15/04/2024","ATLANTIQUE","ZE","AKAJU","Doublon"],
    [1233380117,"1546","Female","167779340","LASSISSI LABILATH","06/12/2024","06/04/2025","ATLANTIQUE II","ABOMEY-CALAVI","GTC",""],
    [1233380117,"1325","F","62752555","HOUNDEVE ARIELLE ELIIDADE BEREKIA","01/03/2024","29/10/2024","ATLANTIQUE","ZE","AKAJU","Doublon"],
    [1326082908,"1452","M","97273290","DOSSOUWOUI DEGLA DEO GRATIAS","04/07/2024","04/07/2025","ATLANTIQUE","ABOMEY-CALAVI","BTEX",""],
    [1326082908,"1635","Male","60247943","GOHOUN ROLICE","06/12/2024","07/04/2025","ATLANTIQUE II","ABOMEY-CALAVI","GTC","Doublon"],
    [1528087861,"1672","Male","62268348","AYEKAME ONIODJE ALEXANDRE","06/12/2024","07/04/2025","ATLANTIQUE II","ABOMEY-CALAVI","GTC",""],
    [1528087861,"3","F","69660220","YAMONHOUN NOUBIHIN CHRISTELLE","16/01/2024","15/07/2024","ATLANTIQUE","ABOMEY-CALAVI","UNICARTON","Doublon"],
    [1706284301,"1653","Female","63004242","HOUNMENOU SESSI IRAHMEELLE","06/12/2024","07/04/2025","ATLANTIQUE I","ALLADA","GTC",""],
    [1706284301,"1384","F","52253281","DOSSOU MAHU LONOU Alexandrine","01/03/2024","30/10/2024","ATLANTIQUE","ZE","AKAJU","Doublon"],
    [2118394406,"898","M","54048505","SEVALOU JOSUE","13/05/2024","14/05/2025","ATLANTIQUE","ABOMEY-CALAVI","BTEX",""],
    [2118394406,"1556","Male","151125246","TCHANSI SOUNBIANGA","06/12/2024","07/04/2025","ATLANTIQUE II","ABOMEY-CALAVI","GTC","Doublon"],
    [2743931697,"258","F","53443856","MENSAH CATHERINE","08/12/2023","07/08/2024","MONO","ATHIEME","BTEX",""],
    [2743931697,"335","M","69241867","MADJI BENJAMIN","08/12/2023","07/08/2024","COUFFO","KLOUEKANME","BTEX","Doublon"],
    [3035239476,"254","F","63129728","DANSI JUSTINE","16/08/2023","15/04/2024","ATLANTIQUE","ABOMEY-CALAVI","AKAJU",""],
    [3035239476,"618","F","56049590","GBASSI BIDOSSESSI CHARMELLE","15/09/2023","15/05/2024","ATLANTIQUE","ABOMEY-CALAVI","AKAJU","Doublon"],
    [3052853375,"3769","M","51760175","ELEGBEDE FELICIEN","05/05/2025","04/05/2026","PLATEAU","ADJA-OUERE","BTEX",""],
    [3052853375,"4123","M","191330374","LATIFOU SOUROU CLEMENT","02/06/2025","04/06/2026","PLATEAU","ADJA-OUERE","BTEX","Doublon"],
    [3779150772,"1549","Female","161684467","ZINSE JEANNE","06/12/2024","07/04/2025","ATLANTIQUE II","ABOMEY-CALAVI","GTC",""],
    [3779150772,"1361","F","46735139","HOUNDIN DORCAS MIELER","01/03/2024","30/10/2024","ATLANTIQUE","ABOMEY CALAVI","AKAJU","Doublon"],
    [4248429392,"5809","M","160628897","DEGUI MONTCHO CHIMENE","02/04/2026","01/04/2027","MONO","HOUEYOGBE","BTC",""],
    [4248429392,"6406","F","148218145","DEKOU DAVY BERNICE CONFORTE","02/04/2026","01/04/2027","MONO","HOUEYOGBE","BTC","Doublon"],
    [4307427829,"1644","Female","97754546","EZIN MARIETTE DOSSI","06/12/2024","07/04/2025","PLATEAU","POBE","GTC",""],
    [4307427829,"4","F","91859716","KOUTHON DAHOUDEKON GLORIA","16/01/2024","15/07/2024","ATLANTIQUE","ALLADA","UNICARTON","Doublon"],
    [4599819700,"2614","M","159102938","KUYO NAHOUN ROLAND DUVAL","06/02/2025","08/02/2026","ATLANTIQUE","ABOMEY-CALAVI","BTEX",""],
    [4599819700,"2616","M","168980083","AGBIDINOUKOUN OLYMPE","06/02/2025","08/02/2026","ZOU","AGBANGNIZOUN","BTEX","Doublon"],
    [4814877736,"4858","M","153815347","AKIBODE SALAM LAKOUNLE","09/03/2026","08/03/2027","PLATEAU","IFANGNI","BTC",""],
    [4814877736,"5872","M","153815347","FAGBITE ALAMOU OLABISSI ELIE","02/04/2026","01/04/2027","PLATEAU","KETOU","BTC","Doublon"],
    [5466991824,"1398","MALE","45753544","MAMA FAOZIA","06/11/2024","03/03/2025","","TANGUIETA","GTC",""],
    [5466991824,"458","M","161615653","MAHANDI N'TCHA OLIVIER","03/02/2025","02/02/2026","ATACORA","TANGUIETA","BTC","Doublon"],
    [5641009700,"1758","M","146677799","KAKPO ROMAIN","02/01/2025","03/05/2025","MONO","LOKOSSA","GTC",""],
    [5641009700,"1879","M","190247304","KOUDOTO FELIX","02/01/2025","04/05/2025","MONO","LOKOSSA","GTC","Doublon"],
    [7126524035,"1623","Male","52567149","YAKPAZAN F. EDOUARD","06/12/2024","07/04/2025","ATLANTIQUE 2","ZE","GTC",""],
    [7126524035,"4749","M","169920449","ZANNOU SEVERINE","02/03/2026","01/03/2027","ATLANTIQUE II","ZE","BTC","Doublon"],
    [7504602804,"1612","Female","56853306","HEKPAZO HOUEFA FLORA","06/12/2024","07/04/2025","ATLANTIQUE 2","ZE","GTC",""],
    [7504602804,"1410","F","68277421","HINNONHOU MEGNISSE ESPERANCE","01/03/2024","29/10/2024","ATLANTIQUE","ZE","AKAJU","Doublon"],
]
df_npi_ident = pd.DataFrame(NPI_IDENT, columns=[
    "NPI","N°","SEXE","TÉLÉPHONE","NOM & PRÉNOMS",
    "DATE PRISE SERVICE","DATE FIN SERVICE","DÉPARTEMENT","COMMUNE","ENTREPRISE","Occurrence"
])

# ─────────────────────────────────────────────
# CHARGEMENT BASE — depuis Secrets Streamlit Cloud
# ou fichier local si disponible
# ─────────────────────────────────────────────
@st.cache_data
def load_data():
    # Priorité 1 : Streamlit Cloud Secrets (fichier encodé en base64)
    if "EXCEL_DATA" in st.secrets:
        raw = base64.b64decode(st.secrets["EXCEL_DATA"])
        df = pd.read_excel(BytesIO(raw), sheet_name="base bon",
                           dtype={"NPI": str, "NPI converti": str})
    # Priorité 2 : fichier local (développement)
    elif os.path.exists("base_gdiz.xlsx"):
        df = pd.read_excel("base_gdiz.xlsx", sheet_name="base bon",
                           dtype={"NPI": str, "NPI converti": str})
    else:
        st.error("❌ Fichier de données introuvable. Configurez EXCEL_DATA dans les Secrets Streamlit.")
        st.stop()

    df["DATE DE PRISE DE SERVICE"] = pd.to_datetime(df["DATE DE PRISE DE SERVICE"], errors="coerce")
    df["DATE DE FIN DE SERVICE"]   = pd.to_datetime(df["DATE DE FIN DE SERVICE"],   errors="coerce")
    df["duree"] = (df["DATE DE FIN DE SERVICE"] - df["DATE DE PRISE DE SERVICE"]).dt.days
    df["AN"]    = df["DATE DE PRISE DE SERVICE"].dt.year

    def ns(s):
        s = str(s).strip().upper()
        if s in ["F","FEMALE","FÉMININ","FEMININ","FEMININE"]: return "Féminin"
        if s in ["M","MALE","MASCULIN"]: return "Masculin"
        return "Autre"
    df["SEXE_N"] = df["SEXE"].apply(ns)

    def nd(d):
        d = str(d).strip().upper()
        if "ATLANTIQUE" in d or "ALTANTIQUE" in d:
            return "ATLANTIQUE II" if ("II" in d or "2" in d or "I " in d) else "ATLANTIQUE"
        for dept in ["MONO","ZOU","COLLINE","PLATEAU","COUFFO","ATACORA","ALIBORI","BORGOU","DONGA","LITTORAL","OUEME"]:
            if dept in d: return dept if dept != "COLLINE" else "COLLINES"
        return d
    df["DEPT_N"] = df["DEPARTEMENT"].apply(nd)

    def classify(g): return "intra" if g["ENTREPRISE"].nunique() == 1 else "inter"
    npi_cls = df.groupby("NPI converti").apply(classify).reset_index()
    npi_cls.columns = ["NPI converti","type"]
    df = df.merge(npi_cls, on="NPI converti", how="left")

    df_s = df.sort_values(["NPI converti","DATE DE PRISE DE SERVICE"])
    df_s["rang"] = df_s.groupby("NPI converti").cumcount() + 1
    df = df.merge(df_s[["NPI converti","N°","rang"]], on=["NPI converti","N°"], how="left")

    npi_akaju = set(df[df["ENTREPRISE"]=="AKAJU"]["NPI converti"])
    df["is_akaju"] = df["NPI converti"].isin(npi_akaju)
    return df, npi_akaju

df_all, npi_akaju = load_data()

# ─────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────
with st.sidebar:
    if os.path.exists("LOGO_ANPE.png"):
        st.image("LOGO_ANPE.png", width=180)
    elif "LOGO" in st.secrets:
        logo_bytes = base64.b64decode(st.secrets["LOGO"])
        st.image(BytesIO(logo_bytes), width=180)

    st.markdown("---")
    st.markdown("### 🔍 Périmètre d'analyse")
    perimetre = st.radio("", ["📊 Données globales", "✅ Hors AKAJU (doublons réels)"])

    st.markdown("---")
    st.markdown("### 📑 Navigation")
    page = st.selectbox("Aller à la section :", [
        "🏠 Vue d'ensemble",
        "🏭 Analyse par entreprise",
        "🔄 Intra / Inter entreprises",
        "📊 Flux de mobilité",
        "⏱️ Durées de placement",
        "👥 Profil démographique",
        "📅 Évolution temporelle",
        "🗺️ Répartition géographique",
        "⚠️ Anomalies de la base",
        "📥 Téléchargements",
        "💡 Décisions & Recommandations",
    ])

    st.markdown("---")
    if st.button("🔒 Se déconnecter"):
        st.session_state.authenticated = False
        st.rerun()

    st.markdown(f"""
    <div style="color:#AACCEE;font-size:0.75rem;text-align:center;margin-top:1rem;">
    ANPE Bénin — GDIZ<br>
    Données au 31 mars 2026<br>
    18 806 placements analysés
    </div>""", unsafe_allow_html=True)

# ─────────────────────────────────────────────
# DONNÉES FILTRÉES
# ─────────────────────────────────────────────
is_hors = "Hors AKAJU" in perimetre
df = df_all[~df_all["is_akaju"]] if is_hors else df_all
TP = 17225 if is_hors else 18806

N      = len(df)
NPI_u  = df["NPI converti"].nunique()
taux   = N / TP * 100
npi_sz = df.groupby("NPI converti").size()
nb2    = int((npi_sz == 2).sum())
nb3    = int((npi_sz == 3).sum())

TOTAUX = {"ACS":283,"BTC":6408,"BTEX":4967,"GTC":5285,"NOVAREA":222,"SOBECO":48,"UNICARTON":12}
if not is_hors: TOTAUX["AKAJU"] = 1581

AN_TP  = {2022:859, 2023:1614, 2024:3714, 2025:8310, 2026:4309}

# ─────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────
badge = ("✅ Doublons réels — Hors AKAJU" if is_hors else "📊 Données globales")
badge_color = C_GREEN if is_hors else C_RED

st.markdown(f"""
<div style="background:{C_BLUE};color:white;padding:0.8rem 1.2rem;border-radius:8px;
     margin-bottom:1rem;display:flex;justify-content:space-between;align-items:center;">
  <div>
    <span style="font-size:1.3rem;font-weight:800;">📊 Analyse des Doublons de Placement — GDIZ</span><br>
    <span style="font-size:0.82rem;opacity:0.85;">ANPE Bénin &nbsp;|&nbsp; 2022 – Mars 2026 &nbsp;|&nbsp; 18 806 placements analysés</span>
  </div>
  <div style="background:{badge_color};padding:0.3rem 0.8rem;border-radius:20px;font-size:0.8rem;font-weight:700;">
    {badge}
  </div>
</div>""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# PAGE VUE D'ENSEMBLE
# ═══════════════════════════════════════════════════════
if "Vue" in page:
    st.markdown('<div class="section-title">1. Vue d\'ensemble</div>', unsafe_allow_html=True)

    c1,c2,c3,c4,c5 = st.columns(5)
    c1.markdown(kpi(f"{TP:,}","Total placements"),          unsafe_allow_html=True)
    c2.markdown(kpi(f"{N:,}","Placements en doublon","red"),unsafe_allow_html=True)
    c3.markdown(kpi(f"{NPI_u:,}","Bénéficiaires uniques"),  unsafe_allow_html=True)
    c4.markdown(kpi(f"{taux:.1f} %","Taux global","red"),   unsafe_allow_html=True)
    c5.markdown(kpi(f"{nb3}","Triplons","red"),              unsafe_allow_html=True)

    st.markdown(box(
        f"Sur <b>{TP:,} placements</b> réalisés à la GDIZ entre 2022 et mars 2026, "
        f"<b>{N:,} placements en doublon</b> ont été identifiés, impliquant "
        f"<b>{NPI_u:,} bénéficiaires uniques</b> — taux : <b>{taux:.1f} %</b>. "
        + ("Périmètre corrigé : AKAJU exclu (mobilité autorisée)." if is_hors else
           "Périmètre global incluant AKAJU dont la mobilité est officiellement autorisée.")
    ), unsafe_allow_html=True)

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**Distribution doublons / triplons**")
        dist = pd.DataFrame({
            "Catégorie":["2 placements","3 placements"],
            "Nb NPI":[nb2,nb3],
            "Personnes concernées":[nb2*2,nb3*3],
            "Proportion":[f"{nb2/NPI_u*100:.1f}%",f"{nb3/NPI_u*100:.1f}%"]
        })
        st.dataframe(dist, use_container_width=True, hide_index=True)
        st.markdown(box(
            f"<b>{nb2*2} personnes</b> concernées par les doublons et <b>{nb3*3}</b> par les triplons."
        ), unsafe_allow_html=True)
    with col2:
        fig = px.pie([nb2,nb3],names=["2 placements","3 placements"],
                     color_discrete_sequence=[C_BLUE,C_RED],hole=0.45,
                     title="Doublons vs Triplons")
        fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=260)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("**Évolution annuelle**")
    ev = df.groupby("AN").size().reset_index(name="Doublons")
    ev = ev[ev["AN"]>=2022]
    ev["Placements"] = ev["AN"].map(AN_TP)
    ev["Taux(%)"]    = (ev["Doublons"]/ev["Placements"]*100).round(1)
    fig2 = go.Figure()
    fig2.add_bar(x=ev["AN"].astype(str),y=ev["Doublons"],name="Doublons",
                 marker_color=C_MBLU,text=ev["Doublons"],textposition="outside")
    fig2.add_scatter(x=ev["AN"].astype(str),y=ev["Taux(%)"],name="Taux(%)",
                     yaxis="y2",line=dict(color=C_RED,width=2.5),mode="lines+markers")
    fig2.update_layout(yaxis=dict(title="Nb doublons"),
                       yaxis2=dict(title="Taux(%)",overlaying="y",side="right",showgrid=False),
                       margin=dict(t=30,b=10,l=10,r=10),height=300,
                       legend=dict(orientation="h",y=1.1))
    st.plotly_chart(fig2, use_container_width=True)
    st.markdown(box("📉 Taux en <b>baisse continue depuis 2023</b> (5,9 % → 2,0 %) : signal positif d'amélioration des contrôles.","success"), unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# PAGE PAR ENTREPRISE
# ═══════════════════════════════════════════════════════
elif "entreprise" in page.lower():
    st.markdown('<div class="section-title">2. Analyse par entreprise</div>', unsafe_allow_html=True)

    dn  = df.groupby("ENTREPRISE").size().reset_index(name="Doublons")
    nu  = df.groupby("ENTREPRISE")["NPI converti"].nunique().reset_index(name="NPI uniques")
    tab = dn.merge(nu,on="ENTREPRISE")
    tab["Total placements"] = tab["ENTREPRISE"].map(TOTAUX).fillna(0).astype(int)
    tab["Taux(%)"]  = (tab["Doublons"]/tab["Total placements"]*100).round(1)
    tab["Part(%)"]  = (tab["Doublons"]/N*100).round(2)
    tab = tab.sort_values("Doublons",ascending=False)

    col1,col2 = st.columns([3,2])
    with col1:
        st.markdown("**Tableau — Bilan des doublons par entreprise**")
        st.dataframe(tab[["ENTREPRISE","Total placements","Doublons","NPI uniques","Taux(%)","Part(%)"]],
                     use_container_width=True, hide_index=True)
        top3 = tab.head(3)
        st.markdown(box(
            f"<b>{', '.join(top3['ENTREPRISE'].tolist())}</b> concentrent "
            f"<b>{top3['Doublons'].sum()/N*100:.1f}%</b> des doublons. "
            f"ACS présente le taux le plus élevé rapporté à son effectif (<b>7,1%</b>).",
            "warn"
        ), unsafe_allow_html=True)
    with col2:
        fig = px.bar(tab,x="Doublons",y="ENTREPRISE",orientation="h",
                     color="Taux(%)",color_continuous_scale=[[0,C_LBLU],[1,C_RED]],
                     text="Doublons",title="Doublons par entreprise")
        fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=360,
                          yaxis=dict(categoryorder="total ascending"))
        fig.update_traces(textposition="outside")
        st.plotly_chart(fig, use_container_width=True)

    fig2 = px.pie(tab[tab["Doublons"]>0],values="Doublons",names="ENTREPRISE",
                  hole=0.4,title="Répartition des doublons par entreprise",
                  color_discrete_sequence=px.colors.qualitative.Set2)
    fig2.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=320)
    st.plotly_chart(fig2, use_container_width=True)

# ═══════════════════════════════════════════════════════
# PAGE INTRA / INTER
# ═══════════════════════════════════════════════════════
elif "Intra" in page:
    st.markdown('<div class="section-title">3. Intra vs Inter-entreprises</div>', unsafe_allow_html=True)
    st.markdown(box(
        "Distinction entre réinscriptions dans la <b>même entreprise</b> (intra) "
        "et mobilités entre <b>entreprises distinctes</b> (inter)."
    ), unsafe_allow_html=True)

    intra_e = df[df["type"]=="intra"].groupby("ENTREPRISE").size().to_dict()
    inter_e = df[df["type"]=="inter"].groupby("ENTREPRISE").size().to_dict()
    rows = []
    for e in sorted(df["ENTREPRISE"].unique()):
        ia=intra_e.get(e,0); ie=inter_e.get(e,0); tot=ia+ie
        if tot==0: continue
        rows.append({"Entreprise":e,"Intra":ia,"Inter":ie,"Total":tot,
                     "% Intra":f"{ia/tot*100:.1f}%","% Inter":f"{ie/tot*100:.1f}%",
                     "% du total":f"{tot/N*100:.2f}%"})
    df_ii = pd.DataFrame(rows)
    ti = df[df["type"]=="intra"].shape[0]
    te = df[df["type"]=="inter"].shape[0]

    col1,col2 = st.columns([3,2])
    with col1:
        st.dataframe(df_ii, use_container_width=True, hide_index=True)
        st.markdown(f"""<div style="background:{C_BLUE};color:white;padding:0.5rem 1rem;border-radius:6px;text-align:center;">
        <b>Intra : {ti} ({ti/N*100:.1f}%)</b> &nbsp;|&nbsp; <b>Inter : {te} ({te/N*100:.1f}%)</b>
        </div>""", unsafe_allow_html=True)
    with col2:
        fig = px.bar(df_ii.melt(id_vars="Entreprise",value_vars=["Intra","Inter"]),
                     x="value",y="Entreprise",color="variable",orientation="h",barmode="stack",
                     color_discrete_map={"Intra":C_MBLU,"Inter":C_RED},title="Intra vs Inter")
        fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=350,
                          yaxis=dict(categoryorder="total ascending"))
        st.plotly_chart(fig, use_container_width=True)

    st.markdown(box(
        f"<b>{te/N*100:.1f}%</b> des doublons sont inter-entreprises — mobilité structurée, pas une anomalie. "
        f"BTC présente le taux intra le plus élevé (<b>~50%</b>), suggérant des renouvellements internes.",
        "warn"
    ), unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# PAGE FLUX
# ═══════════════════════════════════════════════════════
elif "Flux" in page:
    st.markdown('<div class="section-title">4. Flux de mobilité inter-entreprises</div>', unsafe_allow_html=True)

    inter_df2 = df[df["type"]=="inter"].copy()
    flux=[]
    for npi,grp in inter_df2.groupby("NPI converti"):
        grp=grp.sort_values("DATE DE PRISE DE SERVICE").reset_index(drop=True)
        for i in range(len(grp)-1):
            if grp.iloc[i]["ENTREPRISE"]==grp.iloc[i+1]["ENTREPRISE"]: continue
            gap=None
            if pd.notna(grp.iloc[i]["DATE DE FIN DE SERVICE"]) and pd.notna(grp.iloc[i+1]["DATE DE PRISE DE SERVICE"]):
                gap=(grp.iloc[i+1]["DATE DE PRISE DE SERVICE"]-grp.iloc[i]["DATE DE FIN DE SERVICE"]).days
            flux.append({"NPI":npi,"e1":grp.iloc[i]["ENTREPRISE"],"e2":grp.iloc[i+1]["ENTREPRISE"],
                         "gap":gap if gap and gap>0 else np.nan})
    fd=pd.DataFrame(flux)
    if not fd.empty:
        fg=fd.groupby(["e1","e2"]).agg(nb=("NPI","nunique"),moy=("gap","mean"),
            med=("gap","median"),mn=("gap","min"),mx=("gap","max")).reset_index().sort_values("nb",ascending=False)
        fg["%"]=  (fg["nb"]/fg["nb"].sum()*100).round(1)
        fg["Durée moy."]=fg["moy"].apply(dhm)
        fg["Durée méd."]=fg["med"].apply(dhm)
        fg["Flux"]=fg["e1"]+" → "+fg["e2"]
        fg=fg.reset_index(drop=True); fg.index+=1; fg["Rang"]=fg.index

        col1,col2=st.columns([3,2])
        with col1:
            st.markdown("**Tableau — Top des flux inter-entreprises**")
            st.dataframe(fg[["Rang","e1","e2","nb","%","Durée moy.","Durée méd."]].rename(
                columns={"e1":"Départ","e2":"Arrivée","nb":"Nb NPI"}),
                use_container_width=True, hide_index=True)
        with col2:
            fig=px.bar(fg.head(8),x="nb",y="Flux",orientation="h",color="nb",
                       color_continuous_scale=[[0,C_LBLU],[1,C_BLUE]],
                       text="nb",title="Top flux inter-entreprises")
            fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=380,
                              yaxis=dict(categoryorder="total ascending"),coloraxis_showscale=False)
            fig.update_traces(textposition="outside")
            st.plotly_chart(fig, use_container_width=True)

        top=fg.iloc[0]
        st.markdown(box(
            f"Flux dominant : <b>{top['e1']} → {top['e2']}</b> ({int(top['nb'])} NPI, {top['%']:.1f}%). "
            f"GTC joue un rôle de <b>tremplin</b> (durée courte) vers BTC et BTEX.",
            "insight"
        ), unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# PAGE DURÉES
# ═══════════════════════════════════════════════════════
elif "Durée" in page:
    st.markdown('<div class="section-title">5. Durée des placements par rang</div>', unsafe_allow_html=True)

    df_v=df[df["duree"]>0]
    rows=[]
    for rang in [1,2,3]:
        sub=df_v[df_v["rang"]==rang]["duree"]
        if len(sub)==0: continue
        rows.append({"Rang":f"{rang}{'er' if rang==1 else 'ème'} placement",
                     "Nb NPI":len(sub),"Moy.(j)":round(sub.mean()),"Méd.(j)":round(sub.median()),
                     "Durée moy.":dhm(sub.mean()),"Durée méd.":dhm(sub.median()),
                     "Min / Max":f"{dhm(sub.min())} / {dhm(sub.max())}"})
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    st.markdown(box(
        "La durée progresse du <b>1er au 2ème placement (+22 j en moyenne)</b>. "
        "<b>BTC = destination de consolidation</b> (12 mois). <b>GTC = tremplin</b> (4 mois).",
        "success"
    ), unsafe_allow_html=True)

    rang_sel=st.selectbox("Détail par entreprise pour le rang :",["1er placement","2ème placement","3ème placement"])
    rang_num={"1er placement":1,"2ème placement":2,"3ème placement":3}[rang_sel]
    sub_r=df_v[df_v["rang"]==rang_num]
    if len(sub_r)>0:
        de=sub_r.groupby("ENTREPRISE")["duree"].agg(Nb="count",Moy="mean",Med="median",Min="min",Max="max").reset_index().sort_values("Moy",ascending=False)
        de["Durée moy."]=de["Moy"].apply(dhm); de["Durée méd."]=de["Med"].apply(dhm)
        de["Min/Max"]=de.apply(lambda r:f"{dhm(r['Min'])} / {dhm(r['Max'])}",axis=1)
        st.dataframe(de[["ENTREPRISE","Nb","Durée moy.","Durée méd.","Min/Max"]], use_container_width=True, hide_index=True)
        fig=px.bar(de,x="ENTREPRISE",y="Moy",color="Moy",
                   color_continuous_scale=[[0,C_LGRN],[1,C_BLUE]],
                   text=de["Moy"].apply(lambda x:f"{int(x)}j"),title=f"Durée moy. — {rang_sel}")
        fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=300,
                          yaxis_title="Jours",coloraxis_showscale=False)
        fig.update_traces(textposition="outside")
        st.plotly_chart(fig, use_container_width=True)

# ═══════════════════════════════════════════════════════
# PAGE PROFIL
# ═══════════════════════════════════════════════════════
elif "Profil" in page:
    st.markdown('<div class="section-title">6. Profil démographique</div>', unsafe_allow_html=True)

    col1,col2=st.columns(2)
    with col1:
        sx=df["SEXE_N"].value_counts().reset_index(); sx.columns=["Genre","Nb"]
        sx["Part(%)"]=( sx["Nb"]/N*100).round(1)
        st.markdown("**Répartition par genre**"); st.dataframe(sx,use_container_width=True,hide_index=True)
        fig=px.pie(sx,values="Nb",names="Genre",hole=0.45,
                   color_discrete_map={"Masculin":C_BLUE,"Féminin":C_RED},title="Genre")
        fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=280)
        st.plotly_chart(fig,use_container_width=True)
        if is_hors:
            st.markdown(box("Profil <b>inversé hors AKAJU</b> : 78,3% masculins. AKAJU employait majoritairement des femmes.","warn"),unsafe_allow_html=True)
    with col2:
        comm=df["COMMUNE DE PROVENANCE"].str.strip().str.upper().value_counts().head(10).reset_index()
        comm.columns=["Commune","Nb"]; comm["Part(%)"]=( comm["Nb"]/N*100).round(1)
        st.markdown("**Top 10 communes**"); st.dataframe(comm,use_container_width=True,hide_index=True)
        fig2=px.bar(comm,x="Nb",y="Commune",orientation="h",color="Nb",
                    color_continuous_scale=[[0,C_LBLU],[1,C_BLUE]],text="Nb",title="Top communes")
        fig2.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=320,
                           yaxis=dict(categoryorder="total ascending"),coloraxis_showscale=False)
        fig2.update_traces(textposition="outside")
        st.plotly_chart(fig2,use_container_width=True)

# ═══════════════════════════════════════════════════════
# PAGE ÉVOLUTION
# ═══════════════════════════════════════════════════════
elif "volution" in page:
    st.markdown('<div class="section-title">7. Évolution temporelle</div>', unsafe_allow_html=True)

    ev=df.groupby("AN").size().reset_index(name="Doublons")
    ev=ev[ev["AN"]>=2022]; ev["Placements"]=ev["AN"].map(AN_TP)
    ev["Taux(%)"]=( ev["Doublons"]/ev["Placements"]*100).round(1)
    prev=ev["Doublons"].shift(1)
    ev["Évolution"]=((ev["Doublons"]-prev)/prev*100).round(1).apply(lambda x:f"{x:+.1f}%" if pd.notna(x) else "—")
    st.dataframe(ev.rename(columns={"AN":"Année"}), use_container_width=True, hide_index=True)

    fig=go.Figure()
    fig.add_bar(x=ev["AN"].astype(str),y=ev["Doublons"],name="Doublons",
                marker_color=C_MBLU,text=ev["Doublons"],textposition="outside")
    fig.add_scatter(x=ev["AN"].astype(str),y=ev["Taux(%)"],name="Taux(%)",yaxis="y2",
                    line=dict(color=C_RED,width=2.5),mode="lines+markers+text",
                    text=ev["Taux(%)"].apply(lambda x:f"{x}%"),textposition="top center",marker=dict(size=8))
    fig.update_layout(yaxis=dict(title="Nb doublons"),
                      yaxis2=dict(title="Taux(%)",overlaying="y",side="right",showgrid=False),
                      margin=dict(t=40,b=10,l=10,r=10),height=350,
                      legend=dict(orientation="h",y=1.1),xaxis_title="Année")
    st.plotly_chart(fig, use_container_width=True)
    st.markdown(box("Taux en <b>baisse continue depuis 2023</b>. Tendance à confirmer en fin 2026.","success"),unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# PAGE GÉOGRAPHIE
# ═══════════════════════════════════════════════════════
elif "ographi" in page:
    st.markdown('<div class="section-title">8. Répartition géographique</div>', unsafe_allow_html=True)

    col1,col2=st.columns(2)
    with col1:
        dept=df["DEPT_N"].value_counts().reset_index(); dept.columns=["Département","Nb"]
        dept["Part(%)"]=( dept["Nb"]/N*100).round(1)
        st.markdown("**Par département**"); st.dataframe(dept,use_container_width=True,hide_index=True)
        fig=px.bar(dept.head(10),x="Nb",y="Département",orientation="h",color="Nb",
                   color_continuous_scale=[[0,C_LBLU],[1,C_BLUE]],text="Nb",title="Par département")
        fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=350,
                          yaxis=dict(categoryorder="total ascending"),coloraxis_showscale=False)
        fig.update_traces(textposition="outside")
        st.plotly_chart(fig,use_container_width=True)
    with col2:
        comm=df["COMMUNE DE PROVENANCE"].str.strip().str.upper().value_counts().head(12).reset_index()
        comm.columns=["Commune","Nb"]; comm["Part(%)"]=( comm["Nb"]/N*100).round(1)
        st.markdown("**Top communes**"); st.dataframe(comm,use_container_width=True,hide_index=True)
        fig2=px.treemap(comm,path=["Commune"],values="Nb",color="Nb",
                        color_continuous_scale=[[0,C_LBLU],[1,C_BLUE]],title="Treemap communes")
        fig2.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=350)
        st.plotly_chart(fig2,use_container_width=True)

    atl=dept[dept["Département"].str.contains("ATL",na=False)]["Nb"].sum()
    st.markdown(box(f"L'<b>Atlantique</b> concentre <b>{atl} doublons ({atl/N*100:.1f}%)</b>. Zè + Abomey-Calavi = <b>31,5%</b> des cas."),unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# PAGE ANOMALIES
# ═══════════════════════════════════════════════════════
elif "nomali" in page:
    st.markdown('<div class="section-title">⚠️ Anomalies de la base de données</div>', unsafe_allow_html=True)
    st.markdown(box("Anomalies détectées qui compromettent la fiabilité des statistiques et nécessitent correction urgente.","warn"),unsafe_allow_html=True)

    anom=pd.DataFrame({
        "Anomalie":["Doublons réels (hors AKAJU)","NPI inexploitables","Saisies hors SICA",
                    "Libellés département non standardisés","Libellés communes non uniformes",
                    "Dates incohérentes / manquantes","Chevauchements de stages",
                    "Absence d'ID unique inter-entreprises","Personnes différentes / même NPI"],
        "Volume":["179 NPI","74 enreg.","Non quantifié","12+ variantes","Ex: ZE, ZÈ, Zè",
                  "Présentes","Présents","Systémique","44 pers. / 22 NPI"],
        "Impact":["Fiabilité des stats","Exclusion analyse","Contrôle impossible",
                  "Agrégation géo biaisée","Doublons artificiels","Durées faussées",
                  "Parcours incohérents","Suivi impossible","Identité bénéficiaires"],
        "Priorité":["🔴","🔴","🔴","🟠","🟠","🟠","🟠","🔴","🔴"],
    })
    st.dataframe(anom,use_container_width=True,hide_index=True)

    st.markdown("---")
    st.markdown("### 👥 Personnes différentes avec le même NPI (44 personnes / 22 NPI)")
    st.markdown(box(
        "Anomalie critique : 44 personnes différentes partagent le même NPI. "
        "Possible <b>erreur de saisie</b> ou <b>usurpation d'identité</b>. Chaque cas doit être investigué.",
        "warn"
    ), unsafe_allow_html=True)

    col1,col2=st.columns(2)
    with col1:
        ents=st.multiselect("Filtrer par entreprise :",df_npi_ident["ENTREPRISE"].unique().tolist())
    with col2:
        search=st.text_input("Rechercher un nom :","")

    df_show=df_npi_ident.copy()
    if ents: df_show=df_show[df_show["ENTREPRISE"].isin(ents)]
    if search: df_show=df_show[df_show["NOM & PRÉNOMS"].str.upper().str.contains(search.upper(),na=False)]
    st.dataframe(df_show,use_container_width=True,hide_index=True,height=400)
    st.markdown(f"**{len(df_show)} enregistrements** affichés sur 44")

    c1,c2,c3=st.columns(3)
    c1.markdown(kpi("22","NPI partagés","red"),unsafe_allow_html=True)
    c2.markdown(kpi("44","Personnes concernées","red"),unsafe_allow_html=True)
    c3.markdown(kpi(str(df_npi_ident["ENTREPRISE"].nunique()),"Entreprises impliquées"),unsafe_allow_html=True)

    ent_a=df_npi_ident.groupby("ENTREPRISE").size().reset_index(name="Nb cas")
    fig=px.bar(ent_a,x="ENTREPRISE",y="Nb cas",color="Nb cas",
               color_continuous_scale=[[0,C_YELL],[1,C_RED]],text="Nb cas",
               title="NPI identiques par entreprise")
    fig.update_layout(margin=dict(t=40,b=10,l=10,r=10),height=280,coloraxis_showscale=False)
    fig.update_traces(textposition="outside")
    st.plotly_chart(fig,use_container_width=True)

# ═══════════════════════════════════════════════════════
# PAGE TÉLÉCHARGEMENTS
# ═══════════════════════════════════════════════════════
elif "chargement" in page:
    st.markdown('<div class="section-title">📥 Téléchargements</div>', unsafe_allow_html=True)
    st.markdown(box("Téléchargez les listes de bénéficiaires par catégorie pour investigation."),unsafe_allow_html=True)

    col1,col2=st.columns(2)
    with col1:
        st.markdown("#### 🔴 Cas prioritaires")

        npi_sz2=df_all.groupby("NPI converti").size()
        tri_npi=npi_sz2[npi_sz2>=3].index
        df_tri=df_all[df_all["NPI converti"].isin(tri_npi)].sort_values(["NPI converti","DATE DE PRISE DE SERVICE"])
        st.markdown(f"**Triplons** — {len(tri_npi)} NPI / {len(df_tri)} lignes")
        st.markdown(dl_btn(df_tri,"triplons_gdiz.xlsx","Télécharger les triplons"),unsafe_allow_html=True)
        st.dataframe(df_tri[["NPI converti","NOM & PRENOMS","ENTREPRISE","DATE DE PRISE DE SERVICE"]].head(8),
                     use_container_width=True,hide_index=True)
        st.markdown("---")
        st.markdown(f"**Personnes différentes / même NPI** — 44 personnes")
        st.markdown(dl_btn(df_npi_ident,"npi_identiques.xlsx","Télécharger NPI identiques"),unsafe_allow_html=True)

    with col2:
        st.markdown("#### 🟠 Cas à investiguer")

        df_ib=df_all[(df_all["type"]=="intra")&(df_all["ENTREPRISE"]=="BTC")]
        ib_npi=df_ib["NPI converti"].unique()
        df_ib_f=df_all[df_all["NPI converti"].isin(ib_npi)].sort_values(["NPI converti","DATE DE PRISE DE SERVICE"])
        st.markdown(f"**Réinscriptions internes BTC** — {len(ib_npi)} NPI")
        st.markdown(dl_btn(df_ib_f,"reinscriptions_BTC.xlsx","Télécharger BTC intra"),unsafe_allow_html=True)
        st.markdown("---")

        inter_df3=df_all[df_all["type"]=="inter"].copy()
        flux2=[]
        for npi,grp in inter_df3.groupby("NPI converti"):
            grp=grp.sort_values("DATE DE PRISE DE SERVICE").reset_index(drop=True)
            for i in range(len(grp)-1):
                if grp.iloc[i]["ENTREPRISE"]=="GTC" and grp.iloc[i+1]["ENTREPRISE"]=="BTC":
                    flux2.append(npi)
        gb_npi=list(set(flux2))
        df_gb=df_all[df_all["NPI converti"].isin(gb_npi)].sort_values(["NPI converti","DATE DE PRISE DE SERVICE"])
        st.markdown(f"**Flux GTC → BTC** — {len(gb_npi)} NPI")
        st.markdown(dl_btn(df_gb,"flux_GTC_BTC.xlsx","Télécharger GTC→BTC"),unsafe_allow_html=True)
        st.markdown("---")

        df_reels=df_all[~df_all["is_akaju"]].sort_values(["NPI converti","DATE DE PRISE DE SERVICE"])
        st.markdown(f"**Doublons réels hors AKAJU** — {df_reels['NPI converti'].nunique()} NPI")
        st.markdown(dl_btn(df_reels,"doublons_reels.xlsx","Télécharger doublons réels"),unsafe_allow_html=True)

    st.markdown("---")
    st.markdown("#### 📋 Base complète filtrée")
    st.markdown(dl_btn(df,f"base_{'hors_akaju' if is_hors else 'globale'}.xlsx",
                       f"Télécharger base {'hors AKAJU' if is_hors else 'globale'} ({N} lignes)"),unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════
# PAGE DÉCISIONS
# ═══════════════════════════════════════════════════════
elif "cision" in page:
    st.markdown('<div class="section-title">💡 Décisions & Recommandations</div>', unsafe_allow_html=True)

    st.markdown(f"""
    <div class="decision">
    <b style="font-size:1rem;color:{C_RED};">💡 MESSAGE CLÉ POUR LA DÉCISION</b><br><br>
    Le programme n'est pas en crise : <b>97,9 % des placements hors AKAJU sont conformes</b>.
    Mais les <b>2,1 % de doublons réels</b>, concentrés chez BTC-GTC-BTEX,
    révèlent des failles systémiques corrigeables rapidement.<br><br>
    <b>Six actions concrètes suffisent :</b><br><br>
    <b>➤</b> Faire les mises en relation <b>systématiquement sur SICA</b>, conformément aux règles de gestion ;<br><br>
    <b>➤</b> <b>Ne plus jamais travailler hors SICA</b> ni recevoir de fichiers Excel des antennes —
    aucune régularisation ne sera faite ultérieurement ;<br><br>
    <b>➤</b> Définir un <b>délai standard de traitement des offres d'emploi</b> de la GDIZ
    afin de réduire les pressions exercées par les entreprises ;<br><br>
    <b>➤</b> Créer un <b>Identifiant Unique (ID) par bénéficiaire GDIZ</b>
    pour retracer l'intégralité de son parcours ;<br><br>
    <b>➤</b> <b>Renforcer les mécanismes de contrôle</b> en bloquant les doublons sur la plateforme
    et en interdisant tout nouveau stage en cas d'abandon non justifié,
    sous réserve d'exceptions clairement définies ;<br><br>
    <b>➤</b> <b>Encadrer les réinscriptions</b> des anciens stagiaires en concertation avec les entreprises,
    afin de privilégier leur recrutement direct sans repasser par l'AnpE,
    tout en valorisant l'expérience acquise.
    </div>""", unsafe_allow_html=True)

    st.markdown("---")
    st.markdown("### Plan d'action")
    recos=pd.DataFrame([
        ["🔴","Bloquer doublons sur SICA","Validation technique à la saisie","DESOP/DSI","Immédiat"],
        ["🔴","Travail exclusivement sur SICA","Interdiction formelle des fichiers Excel","Direction","Immédiat"],
        ["🔴","Investiguer 44 personnes / 22 NPI partagés","Erreur ou usurpation d'identité","Contrôle interne","Immédiat"],
        ["🟠","Délai traitement offres GDIZ","Réduire pression des entreprises","Direction prog.","Court terme"],
        ["🟠","ID unique bénéficiaire GDIZ","Traçabilité inter-entreprises","DESOP","Moyen terme"],
        ["🟠","Investiguer BTC intra + GTC→BTC","29 + 30 NPI à examiner","Contrôle interne","Court terme"],
        ["🟡","Encadrer réinscriptions anciens stagiaires","Recrutement direct + valorisation expérience","Direction/Entreprises","Moyen terme"],
        ["🟡","Confirmer tendance 2026","Valider baisse du taux en fin 2026","Suivi & Éval.","Fin 2026"],
    ],columns=["Priorité","Action","Détail","Responsable","Délai"])
    st.dataframe(recos,use_container_width=True,hide_index=True)

    st.markdown("---")
    st.markdown("### Synthèse comparative Partie I vs Partie II")
    comp=pd.DataFrame({
        "Indicateur":["Total placements","Doublons","NPI uniques","Taux global",
                      "2 placements","3 placements","Part intra","Part inter",
                      "Genre dominant","Pic 2025"],
        "Partie I — Avec AKAJU":["18 806","642","316","3,4%","306 NPI / 612 pers.",
                                  "10 NPI / 30 pers.","17,8%","82,2%","Féminin (51,7%)","275 doublons"],
        "Partie II — Sans AKAJU":["17 225","364","179","2,1%","173 NPI / 346 pers.",
                                   "6 NPI / 18 pers.","29,1%","70,9%","Masculin (78,3%)","176 doublons"],
    })
    st.dataframe(comp,use_container_width=True,hide_index=True)
    st.markdown(box(
        "L'exclusion d'AKAJU réduit les doublons de <b>642 → 364</b> et les NPI de <b>316 → 179</b>. "
        "<b>43,3%</b> des doublons apparents étaient des mobilités encadrées. "
        "Le vrai taux est de <b>2,1%</b> — gérable avec les 6 actions proposées.",
        "success"
    ),unsafe_allow_html=True)

# ─────────────────────────────────────────────
# FOOTER
# ─────────────────────────────────────────────
st.markdown("---")
st.markdown(f"""
<div style="text-align:center;color:#888;font-size:0.78rem;padding:0.5rem;">
ANPE Bénin — Analyse des doublons GDIZ &nbsp;|&nbsp; Données au 31 mars 2026 &nbsp;|&nbsp; 18 806 placements analysés<br>
<i>Usage interne et confidentiel.</i>
</div>""", unsafe_allow_html=True)

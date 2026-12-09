import html
import re
import unicodedata
from pathlib import Path

import circlify
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ================= Identidade visual =================
AZUL = "#01366c"      # principal
LILAS = "#f1eaff"
AZUL2 = "#078bcd"     # secundária
PRETO = "#000000"
SEQ = [AZUL, AZUL2, "#0563a8", "#3aa6dc", "#024a8f", "#7cc3e8", "#5c6f89", "#b5dcf2", "#2d3e55", "#9aa9bd"]
FONTE = "Poppins, Arial, sans-serif"

st.set_page_config(page_title="field LAB | Field Projects", layout="wide")

BASE = Path(__file__).parent
XLSX = BASE / "Field LAB - ODS - Cris.xlsx"

# ================= ODS: nomes completos e cores oficiais =================
ODS_NOMES = {
    1: "Erradicação da Pobreza", 2: "Fome Zero e Agricultura Sustentável", 3: "Saúde e Bem-Estar",
    4: "Educação de Qualidade", 5: "Igualdade de Gênero", 6: "Água Potável e Saneamento",
    7: "Energia Limpa e Acessível", 8: "Trabalho Decente e Crescimento Econômico",
    9: "Indústria, Inovação e Infraestrutura", 10: "Redução das Desigualdades",
    11: "Cidades e Comunidades Sustentáveis", 12: "Consumo e Produção Responsáveis",
    13: "Ação Contra a Mudança Global do Clima", 14: "Vida na Água", 15: "Vida Terrestre",
    16: "Paz, Justiça e Instituições Eficazes", 17: "Parcerias e Meios de Implementação",
}
ODS_COR = {
    1: "#E5243B", 2: "#DDA63A", 3: "#4C9F38", 4: "#C5192D", 5: "#FF3A21", 6: "#26BDE2",
    7: "#FCC30B", 8: "#A21942", 9: "#FD6925", 10: "#DD1367", 11: "#FD9D24", 12: "#BF8B2E",
    13: "#3F7E44", 14: "#0A97D9", 15: "#56C02B", 16: "#00689D", 17: "#19486A",
}
COR_ODS18 = "#8D5524"  # usada apenas na seção da proposta do ODS 18
ODS_TXT_ESCURO = {7}   # fundo claro -> texto escuro
COR_LABEL = {f"ODS {k}": v for k, v in ODS_COR.items()}
ORDEM_ODS = [f"ODS {k}" for k in ODS_COR]
ROTULO_RACIAL = "temática de discriminação racial"

# ================= CSS =================
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700;800&display=swap');
html, body, [class*="css"], .stMarkdown, p, label, span, div {{ font-family: {FONTE}; }}
h1, h2, h3, h4 {{ font-family: 'Poppins', Arial, sans-serif !important; color: {AZUL}; font-weight: 700; }}
.stApp {{ background: linear-gradient(180deg, #ffffff 0%, {LILAS} 100%); }}
section[data-testid="stSidebar"] {{ background: {AZUL}; }}
section[data-testid="stSidebar"] * {{ color: #ffffff !important; }}
section[data-testid="stSidebar"] [data-baseweb="select"] * {{ color: {PRETO} !important; }}
section[data-testid="stSidebar"] [data-baseweb="tag"] {{ background: {AZUL2} !important; }}
section[data-testid="stSidebar"] [data-baseweb="tag"] * {{ color: #fff !important; }}

.hero {{ display:flex; align-items:center; gap:26px; padding:20px 30px; background:#fff;
        border-radius:22px; box-shadow:0 10px 30px rgba(1,54,108,.10); margin-bottom:18px; }}
.hero .sep {{ width:1px; height:96px; background:{AZUL}; }}
.hero .tag {{ color:{AZUL}; font-family:'Poppins'; letter-spacing:2.5px; font-size:13px; line-height:1.45; }}
.hero .tt {{ margin-left:auto; text-align:right; max-width:360px; }}
.hero .tt h1 {{ margin:0; font-size:18px; font-weight:600; line-height:1.35; }}

.secao {{ background:{AZUL}; color:#fff; padding:14px 24px; border-radius:16px; margin:26px 0 14px;
         font-family:'Poppins'; font-size:21px; font-weight:700; box-shadow:0 8px 20px rgba(1,54,108,.18); }}
.secao small {{ display:block; font-weight:400; font-size:13px; opacity:.85; }}
.secao.ods {{ background:linear-gradient(90deg,{AZUL} 0%,{AZUL2} 100%); }}

.kpi {{ background:#fff; border-radius:18px; padding:18px 20px; border-left:6px solid {AZUL2};
       box-shadow:0 6px 18px rgba(1,54,108,.08); }}
.kpi .v {{ font-size:30px; font-weight:800; color:{AZUL}; font-family:'Poppins'; }}
.kpi .l {{ font-size:12px; color:#444; text-transform:uppercase; letter-spacing:1px; }}

/* Cartões clicáveis */
.st-key-cards button {{ background:#fff; border:none; border-left:6px solid {AZUL2}; border-radius:18px;
   min-height:112px; width:100%; box-shadow:0 6px 18px rgba(1,54,108,.08); justify-content:flex-start;
   text-align:left; padding:16px 20px; transition:transform .2s, box-shadow .2s; }}
.st-key-cards button:hover {{ transform:translateY(-4px); box-shadow:0 12px 26px rgba(1,54,108,.16);
   border-left-color:{AZUL}; color:inherit; }}
.st-key-cards button p {{ font-size:12px; color:#444; text-transform:uppercase; letter-spacing:1px; text-align:left; }}
.st-key-cards button strong {{ display:block; font-size:32px; color:{AZUL}; font-family:'Poppins';
   font-weight:800; letter-spacing:0; text-transform:none; }}
.st-key-cards button[kind="primary"] {{ background:{LILAS}; border-left-color:{AZUL}; }}
.cards-hint {{ font-size:12px; color:#555; margin:-4px 0 8px 2px; }}

.painel {{ background:#fff; border-radius:18px; padding:6px 22px 18px; border-top:5px solid {AZUL};
          box-shadow:0 8px 24px rgba(1,54,108,.10); margin-top:10px; }}
.faixa {{ padding:12px 20px; border-radius:14px; color:#fff; font-family:'Poppins'; font-weight:700; font-size:18px; margin:10px 0; }}

.badge {{ display:inline-block; padding:6px 16px; border-radius:30px; font-weight:600; color:#fff; font-family:'Poppins'; }}
.b-proj {{ background:{AZUL}; }} .b-prod {{ background:{AZUL2}; }}

.legenda {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(250px,1fr)); gap:8px;
           background:#fff; padding:16px; border-radius:18px; box-shadow:0 6px 18px rgba(1,54,108,.08); }}
.leg {{ display:flex; align-items:center; gap:10px; font-size:13px; color:{PRETO}; }}
.leg .c {{ min-width:46px; height:30px; border-radius:8px; color:#fff; font-weight:700; font-family:'Poppins';
          display:flex; align-items:center; justify-content:center; font-size:13px; }}

/* Catálogo de Projetos e Produtos */
.fl-card {{
  background: #ffffff;
  border: 1px solid rgba(1, 54, 108, 0.12);
  border-top: 5px solid {AZUL};
  border-radius: 18px;
  padding: 18px 20px;
  height: 100%;
  box-shadow: 0 6px 18px rgba(1, 54, 108, 0.08);
  margin-bottom: 14px;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
}}
.fl-card.prod {{ border-top-color: {AZUL2}; }}
.fl-meta {{ color: #5c6f89; font-size: 12px; font-weight: 600; margin-bottom: 6px; letter-spacing: .3px; }}
.fl-title {{ font-size: 15.5px; font-weight: 700; color: {AZUL}; line-height: 1.35; margin-bottom: 6px; }}
.fl-sub {{ color: #333; font-size: 12.5px; margin-bottom: 10px; line-height: 1.4; }}
.fl-chip {{
  display: inline-block; background: {LILAS}; color: {AZUL}; font-weight: 600;
  border-radius: 8px; padding: 3px 9px; font-size: 11.5px; margin: 0 5px 5px 0;
}}
.fl-chip.alt {{ background: #e3f4fc; color: #0563a8; }}
.fl-ods {{
  display: inline-block; border-radius: 6px; padding: 2px 7px; font-size: 11px;
  font-weight: 700; margin: 2px 4px 0 0;
}}

.fl-hist-box {{
  background: #ffffff;
  border-radius: 18px;
  padding: 18px 22px;
  box-shadow: 0 6px 18px rgba(1, 54, 108, 0.08);
  margin-bottom: 14px;
}}

.stTabs [data-baseweb="tab"] {{ font-family:'Poppins'; font-weight:600; color:{AZUL}; }}
.stTabs [aria-selected="true"] {{ border-bottom-color:{AZUL2} !important; color:{AZUL2} !important; }}
</style>
""", unsafe_allow_html=True)


# ================= Dados =================
def _norm(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().upper()
    return re.sub(r"\s+", " ", s).strip()


def _ler_aba(xls, chave):
    nome = next(n for n in xls.sheet_names if chave in _norm(n))
    raw = pd.read_excel(xls, sheet_name=nome, header=None)
    h = raw.index[raw.iloc[:, 0].astype(str).str.strip().str.upper() == "ANO"][0]
    df = raw.iloc[h + 1:].copy()
    df.columns = [str(c).strip() for c in raw.iloc[h]]
    df = df.dropna(how="all")
    df = df.rename(columns={c: "PÚBLICO-ALVO" for c in df.columns if "LICO" in _norm(c) and "ALVO" in _norm(c)})
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].astype(str).str.strip().replace({"nan": None, "": None})
    df["ANO"] = pd.to_numeric(df["ANO"], errors="coerce").astype("Int64")
    df["SEMESTRE"] = pd.to_numeric(df["SEMESTRE"], errors="coerce").astype("Int64")
    df = df.dropna(subset=["ANO"])
    df["PERÍODO"] = df["ANO"].astype(str) + "." + df["SEMESTRE"].astype(str)
    df["ODS_LISTA"] = df["ODS"].apply(
        lambda s: [] if pd.isna(s) else [int(x) for x in re.findall(r"\d+", str(s)) if 1 <= int(x) <= 17])
    return df


@st.cache_data
def carregar():
    xls = pd.ExcelFile(XLSX)
    return {"Projetos": _ler_aba(xls, "PROJETOS"), "Produtos": _ler_aba(xls, "PRODUTOS")}


bases = carregar()


# ================= Helpers =================
def estilo(fig, h=420):
    fig.update_layout(
        font=dict(family=FONTE, color=PRETO, size=13), height=h,
        title_font=dict(family="Poppins", size=17, color=AZUL),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=10, r=10, t=60, b=10),
        hoverlabel=dict(bgcolor="#fff", font_family=FONTE, bordercolor=AZUL2),
        legend=dict(orientation="h", y=-0.18),
    )
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(gridcolor="rgba(1,54,108,.08)")
    return fig


def explode_ods(df):
    e = df.explode("ODS_LISTA").dropna(subset=["ODS_LISTA"]).copy()
    e["ODS_LISTA"] = e["ODS_LISTA"].astype(int)
    e["ODS"] = "ODS " + e["ODS_LISTA"].astype(str)
    e["NOME ODS"] = e["ODS_LISTA"].map(ODS_NOMES)
    return e


def ods_contagem(df):
    c = explode_ods(df).groupby("ODS_LISTA").size().reset_index(name="n")
    c["rotulo"] = "ODS " + c["ODS_LISTA"].astype(str)
    c["desc"] = c["ODS_LISTA"].map(ODS_NOMES)
    c["cor"] = c["ODS_LISTA"].map(ODS_COR)
    return c


def bolhas(cont, titulo, h=620):
    """Bolhas empacotadas (estilo infográfico). Clicáveis: customdata = rótulo/ODS."""
    cont = cont.sort_values("n", ascending=False).reset_index(drop=True)
    total = cont["n"].sum()
    dados = [{"id": i, "datum": int(n)} for i, n in enumerate(cont["n"])]
    circ = circlify.circlify(dados, show_enclosure=False, target_enclosure=circlify.Circle(x=0, y=0, r=1))
    por_id = {c.ex["id"]: c for c in circ}
    paleta = ["#ffffff", "#c9ecfb", "#a8e0f7", AZUL2, "#2b63b7", "#1f4f9c", AZUL, "#0b2a4f", "#3b5a80"]
    fig = go.Figure()
    xs, ys, sizes, cds, hovers = [], [], [], [], []
    for i, row in enumerate(cont.itertuples()):
        c = por_id[i]
        if "cor" in cont:
            cor = row.cor
            txt = PRETO if row.ODS_LISTA in ODS_TXT_ESCURO else "#ffffff"
            cd = int(row.ODS_LISTA)
        else:
            cor = paleta[i % len(paleta)]
            txt = AZUL if cor in ("#ffffff", "#c9ecfb", "#a8e0f7") else "#ffffff"
            cd = row.rotulo
        pct = row.n / total * 100
        fig.add_shape(type="circle", x0=c.x - c.r, y0=c.y - c.r, x1=c.x + c.r, y1=c.y + c.r,
                      fillcolor=cor, line=dict(color="rgba(255,255,255,.95)", width=3), layer="below")
        tam = max(9, int(c.r * 120))
        fig.add_annotation(x=c.x, y=c.y + c.r * .12, text=f"<b>{pct:.0f}%</b>", showarrow=False,
                           font=dict(family="Poppins", size=tam, color=txt))
        fig.add_annotation(x=c.x, y=c.y - c.r * .32, text=row.rotulo, showarrow=False,
                           font=dict(family="Poppins", size=max(8, int(tam * .42)), color=txt))
        xs.append(c.x); ys.append(c.y); sizes.append(max(c.r * 520, 12)); cds.append(cd)
        hovers.append(f"<b>{row.rotulo}</b><br>{row.desc}<br>{row.n} itens · {pct:.1f}%")
    fig.add_trace(go.Scatter(x=xs, y=ys, mode="markers", customdata=cds, text=hovers,
                             marker=dict(size=sizes, color="rgba(255,255,255,0.01)", line=dict(width=0)),
                             hovertemplate="%{text}<extra></extra>",
                             selected=dict(marker=dict(color="rgba(255,255,255,0.18)")),
                             unselected=dict(marker=dict(opacity=1))))
    fig.update_xaxes(visible=False, range=[-1.05, 1.05], scaleanchor="y")
    fig.update_yaxes(visible=False, range=[-1.05, 1.05])
    fig.update_layout(showlegend=False, title=titulo, dragmode=False, clickmode="event+select")
    return estilo(fig, h)


def legenda_ods():
    itens = "".join(
        f"<div class='leg'><div class='c' style='background:{ODS_COR[k]};"
        f"color:{PRETO if k in ODS_TXT_ESCURO else '#fff'}'>{k}</div>{ODS_NOMES[k]}</div>" for k in ODS_NOMES)
    st.markdown(f"<div class='legenda'>{itens}</div>", unsafe_allow_html=True)


def secao(titulo, sub, cls="", estilo_extra=""):
    st.markdown(f"<div class='secao {cls}' style='{estilo_extra}'>{titulo}<small>{sub}</small></div>",
                unsafe_allow_html=True)


def kpis(itens, cor=AZUL2):
    cols = st.columns(len(itens))
    for col, (l, v) in zip(cols, itens):
        col.markdown(f"<div class='kpi' style='border-left-color:{cor}'><div class='v'>{v}</div>"
                     f"<div class='l'>{l}</div></div>", unsafe_allow_html=True)
    st.write("")


def barra_h(df, col, titulo, cor=AZUL, top=None):
    v = df[col].dropna().value_counts()
    if top:
        v = v.head(top)
    v = v.reset_index()
    v.columns = [col, "n"]
    fig = px.bar(v, y=col, x="n", orientation="h", text="n", title=titulo)
    fig.update_traces(marker_color=cor, marker_line_width=0)
    fig.update_layout(yaxis={"categoryorder": "total ascending", "title": None}, xaxis_title=None)
    return estilo(fig, max(300, 32 * len(v) + 90))


def barras_ods(df, titulo, x="ANO"):
    e = explode_ods(df)
    e[x] = e[x].astype(str)
    g = e.groupby([x, "ODS", "NOME ODS"]).size().reset_index(name="n")
    fig = px.bar(g, x=x, y="n", color="ODS", color_discrete_map=COR_LABEL, category_orders={"ODS": ORDEM_ODS},
                 hover_data={"NOME ODS": True}, title=titulo)
    fig.update_layout(xaxis_title=None, yaxis_title=None, legend_title=None)
    return estilo(fig, 440)


def sankey_fluxo(df, cols, titulo, h=520):
    """Diagrama de Sankey adaptável às colunas disponíveis na base selecionada."""
    valid_cols = [c for c in cols if c in df.columns]
    sub = df[valid_cols].dropna().astype(str)
    if len(valid_cols) < 2 or sub.empty:
        return None

    labels = [f"{c}|{v}" for c in valid_cols for v in sorted(sub[c].unique())]
    idx = {l: i for i, l in enumerate(labels)}
    src, tgt, val = [], [], []

    for c1, c2 in zip(valid_cols[:-1], valid_cols[1:]):
        g = sub.groupby([c1, c2]).size().reset_index(name="n")
        for _, r in g.iterrows():
            src.append(idx[f"{c1}|{r[c1]}"])
            tgt.append(idx[f"{c2}|{r[c2]}"])
            val.append(int(r["n"]))

    stage_colors = [AZUL, AZUL2, "#2b63b7", "#5c6f89"]
    node_colors = [stage_colors[valid_cols.index(l.split("|")[0]) % len(stage_colors)] for l in labels]

    fig = go.Figure(go.Sankey(
        arrangement="snap",
        node=dict(
            label=[l.split("|")[1] for l in labels],
            color=node_colors,
            pad=16,
            thickness=16,
            line=dict(color="#ffffff", width=1.5),
        ),
        link=dict(
            source=src,
            target=tgt,
            value=val,
            color="rgba(7, 139, 205, 0.22)",
        ),
    ))
    fig.update_layout(title=titulo)
    return estilo(fig, h)


def separa_nomes(s):
    if not s:
        return []
    partes = re.split(r"\s+E\s+|,|;|/", str(s))
    return [p.strip().upper() for p in partes if len(p.strip()) > 2]


# ================= Header =================
LOGO_SVG = f"""
<svg width="210" height="112" viewBox="0 0 210 112" xmlns="http://www.w3.org/2000/svg">
  <text x="0" y="50" font-family="Arial, Helvetica, sans-serif" font-weight="700" font-size="60"
        textLength="122" lengthAdjust="spacingAndGlyphs" fill="{PRETO}">field</text>
  <rect x="127" y="34" width="16" height="16" fill="{AZUL}"/>
  <polyline points="143,38 178,38 178,90" fill="none" stroke="{AZUL}" stroke-width="1"/>
  <text x="0" y="106" font-family="Arial, Helvetica, sans-serif" font-weight="700" font-size="66"
        textLength="160" lengthAdjust="spacingAndGlyphs" fill="{PRETO}">LAB</text>
  <rect x="170" y="90" width="16" height="16" fill="{AZUL}"/>
</svg>"""
TITULO = "Visualização gráfica dos Field Projects da FGV Direito Rio"
logo_png = next((p for p in [BASE / "logo.png", BASE / "logo_fieldlab.png"] if p.exists()), None)
if logo_png:
    c1, c2 = st.columns([2, 1])
    c1.image(str(logo_png), width=420)
    c2.markdown(f"<div class='hero'><div class='tt'><h1>{TITULO}</h1></div></div>", unsafe_allow_html=True)
else:
    st.markdown(f"""
    <div class="hero">
      {LOGO_SVG}
      <div class="sep"></div>
      <div class="tag">LABORATÓRIO<br>DE INOVAÇÃO,<br>COMUNICAÇÃO<br>E EXTENSÃO<br>JURÍDICA</div>
      <div class="tt"><h1>{TITULO}</h1></div>
    </div>""", unsafe_allow_html=True)

# ================= Sidebar / filtros =================
st.sidebar.markdown("## Filtros")
st.sidebar.caption("Os filtros valem para todas as seções.")
base_nome = st.sidebar.radio("Base de dados", ["Projetos", "Produtos"], horizontal=True)
df_base = bases[base_nome]

anos = sorted(df_base["ANO"].dropna().unique().tolist())
faixa = st.sidebar.select_slider("Período (ano)", options=anos, value=(anos[0], anos[-1]))

excluir = {"ANO", "SEMESTRE", "ODS", "ODS_LISTA", "PERÍODO", "FP", "AUTORIA", "SUPERVISÃO",
           "FORMA COMPLETA", "Nº TEMA", "N° TEMA"}
categoricas = [c for c in df_base.columns if c not in excluir and df_base[c].nunique() < 60]
vars_filtro = st.sidebar.multiselect("Quais variáveis deseja filtrar?", categoricas + ["ODS"])
filtros = {}
for v in vars_filtro:
    if v == "ODS":
        filtros[v] = st.sidebar.multiselect("ODS", list(ODS_NOMES),
                                            format_func=lambda i: f"ODS {i} – {ODS_NOMES[i]}")
    else:
        filtros[v] = st.sidebar.multiselect(v.title(), sorted(df_base[v].dropna().unique()))


def aplicar(df):
    d = df[(df["ANO"] >= faixa[0]) & (df["ANO"] <= faixa[1])]
    for v, sel in filtros.items():
        if not sel:
            continue
        if v == "ODS":
            d = d[d["ODS_LISTA"].apply(lambda l: any(o in l for o in sel))]
        elif v in d.columns:
            d = d[d[v].isin(sel)]
    return d


d = aplicar(df_base)
dproj, dprod = aplicar(bases["Projetos"]), aplicar(bases["Produtos"])
cls = "b-proj" if base_nome == "Projetos" else "b-prod"

if d.empty:
    st.warning("Nenhum registro com os filtros selecionados.")
    st.stop()

# ================= Aba extra: História =================
tab_hist, tab_painel = st.tabs(["História", "Painel"])

with tab_hist:
    st.markdown("<div class='fl-hist-box'>", unsafe_allow_html=True)
    st.subheader("Ciclo de 8 anos do Field Project (2019–2026)")
    st.markdown(
        "Entre **2019 e 2026**, o programa **Field Project** desenvolveu a extensão na FGV Direito Rio "
        "a partir de questões complexas para formar habilidades críticas e autonomia na relação entre o "
        "Direito e a sociedade, com apresentação semestral de resultados (exposição física até **2026.1**)."
    )

    anos_8 = list(range(2019, 2027))
    proj_ano = bases["Projetos"].groupby("ANO")["FP"].nunique().reindex(anos_8, fill_value=0).reset_index()
    proj_ano.columns = ["ANO", "Projetos"]
    proj_ano["ANO_STR"] = proj_ano["ANO"].astype(str)

    fig_hist = px.bar(
        proj_ano,
        x="ANO_STR",
        y="Projetos",
        text="Projetos",
        title="Projetos por ano no ciclo de 8 anos do Field Project (2019–2026)",
    )
    fig_hist.update_traces(marker_color=AZUL, marker_line_width=0)
    fig_hist.update_layout(xaxis_title="Ano", yaxis_title="Projetos")
    st.plotly_chart(estilo(fig_hist, 320), width="stretch")
    st.markdown("</div>", unsafe_allow_html=True)

    st.divider()

    st.markdown("<div class='fl-hist-box'>", unsafe_allow_html=True)
    st.subheader("Atividades atuais — Field LAB (novo ciclo a partir de 2027)")
    st.markdown(
        "A partir de **2027**, o **Field LAB** inaugura um novo ciclo estruturado em **6 eixos** "
        "(com a *Mostra de Impacto Jurídico e Social* bienal e o *Programa de Residência em Extensão "
        "no Direito* a partir do 2º ano do Field LAB):"
    )
    st.markdown(
        """
        * **1. Apresentação de resultados:** Divulgação semestral (no semestre posterior ao projeto) em formato digital, com votação de destaques pela comunidade acadêmica.
        * **2. Circuito de inovação social:** Formato híbrido e anual para soluções em duplas/trios ligadas aos ODS (1, 2, 6, 7, 11, 13, 14 e 15), com webinars, mentoria, banca e implementação no semestre seguinte.
        * **3. Diálogo com o espaço do Direito:** Rodas de conversa e webinars semestrais com setores público, privado, 3º setor e sociedade civil sobre demandas de formação e perfil profissional.
        * **4. Observatório de questões sociais:** Pesquisa permanente (por edital de fomento) sobre fenômenos sociojurídicos, mapeamento de demandas e biblioteca de estudos de caso.
        * **5. Mostra de impacto jurídico e social:** Evento presencial a cada 2 anos para apresentar os resultados dos 2 primeiros anos do Field LAB e refletir sobre limites e potencialidades da atuação jurídica.
        * **6. Programa de residência em extensão no Direito:** Imersão presencial de 4 meses para membros externos a partir do 2º ano do Field LAB, voltada a referenciar práticas extensionistas.
        """
    )
    st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("<div class='fl-hist-box'>", unsafe_allow_html=True)
    st.subheader("Dados, gráficos e navegação")
    with st.expander("Como navegar"):
        st.markdown(
            "Use a aba **História** para o contexto histórico e as atividades atuais, e a aba **Painel** "
            "para explorar os cartões de visão geral, o **Catálogo**, a **Evolução**, as **Categorias**, "
            "o **Fluxo (Sankey)** e **Monte seu gráfico**, aplicando os filtros na barra lateral."
        )
    with st.expander("O que os gráficos significam"):
        st.markdown(
            "* **Ciclo de 8 anos (2019–2026):** Mostra a evolução anual do número de projetos ao longo do ciclo do Field Project.\n"
            "* **Gráficos do Painel:** Exibem volumes por período/semestre, categorias (trilhas, temas, formatos, público-alvo, impacto social), ODS e fluxos entre variáveis."
        )
    with st.expander("Definição das colunas"):
        st.markdown(
            "* **ANO / SEMESTRE / PERÍODO:** Ano e semestre de referência do registro.\n"
            "* **FP:** Identificação ou título do Field Project.\n"
            "* **SUPERVISÃO / AUTORIA:** Responsável pela supervisão do projeto ou autoria do produto.\n"
            "* **TRILHAS / TEMA (NOME):** Trilha formativa e temática do projeto.\n"
            "* **FORMA SIMPLIFICADA / FORMA COMPLETA:** Tipo e descrição detalhada do produto gerado.\n"
            "* **PÚBLICO-ALVO / IMPACTO SOCIAL:** Público beneficiado e dimensão de impacto social.\n"
            "* **ODS:** Objetivos de Desenvolvimento Sustentável (1 a 17) associados ao registro."
        )
    st.markdown("</div>", unsafe_allow_html=True)

with tab_painel:
    # ============================================================
    # SEÇÃO 1 — FIELD PROJECTS (GERAL)
    # ============================================================
    secao("Field Projects — visão geral", f"Base selecionada: {base_nome} · filtros da barra lateral aplicados")

    if "painel" not in st.session_state:
        st.session_state.painel = None

    supervisores = sorted({n for s in dproj["SUPERVISÃO"].dropna() for n in [s.strip().upper()]})
    cards = [("projetos", dproj["FP"].nunique(), "Projetos"),
             ("produtos", len(dprod), "Produtos"),
             ("anos", pd.concat([dproj["ANO"], dprod["ANO"]]).nunique(), "Anos analisados"),
             ("supervisores", len(supervisores), "Supervisores")]
    with st.container(key="cards"):
        cc = st.columns(4)
        for col, (chave, v, l) in zip(cc, cards):
            ativo = st.session_state.painel == chave
            if col.button(f"**{v}** {l}", key=f"card_{chave}", type="primary" if ativo else "secondary",
                          width="stretch"):
                st.session_state.painel = None if ativo else chave
                st.rerun()
    st.markdown("<div class='cards-hint'>Clique em um cartão para explorar o tópico em detalhe.</div>",
                unsafe_allow_html=True)

    painel = st.session_state.painel
    if painel:
        with st.container(border=True):
            topo1, topo2 = st.columns([6, 1])
            topo1.markdown(f"### Explorar: {dict((c[0], c[2]) for c in cards)[painel]}")
            if topo2.button("Fechar", key="fechar_painel", width="stretch"):
                st.session_state.painel = None
                st.rerun()

            if painel == "projetos":
                p = dproj
                t1, t2, t3, t4, t5, t6 = st.tabs(["Por trilha", "Por tema", "Por público-alvo",
                                                  "Por impacto social", "Por ODS", "Tabela de projetos"])
                with t1:
                    st.plotly_chart(barra_h(p, "TRILHAS", "Projetos por trilha"), width="stretch")
                    g = p.assign(ANO=p["ANO"].astype(str)).groupby(["ANO", "TRILHAS"]).size().reset_index(name="n")
                    st.plotly_chart(estilo(px.bar(g, x="ANO", y="n", color="TRILHAS", color_discrete_sequence=SEQ,
                                                  title="Trilhas por ano").update_layout(legend_title=None, yaxis_title=None)),
                                    width="stretch")
                with t2:
                    st.plotly_chart(barra_h(p, "TEMA (NOME)", "Projetos por tema", AZUL2), width="stretch")
                with t3:
                    st.plotly_chart(barra_h(p, "PÚBLICO-ALVO", "Projetos por público-alvo"), width="stretch")
                with t4:
                    st.plotly_chart(barra_h(p, "IMPACTO SOCIAL", "Projetos por impacto social", AZUL2), width="stretch")
                with t5:
                    st.plotly_chart(barras_ods(p, "ODS dos projetos por ano"), width="stretch")
                with t6:
                    busca = st.text_input("Buscar projeto", key="b_proj")
                    tt = p[p["FP"].str.contains(busca, case=False, na=False)] if busca else p
                    st.dataframe(tt.drop(columns=["ODS_LISTA", "PERÍODO"]), width="stretch", hide_index=True)

            elif painel == "produtos":
                p = dprod
                t1, t2, t3, t4, t5, t6 = st.tabs(["Por formato", "Por público-alvo", "Por impacto social",
                                                  "Projetos com mais produtos", "Por ODS", "Tabela de produtos"])
                with t1:
                    if "FORMA SIMPLIFICADA" in p:
                        st.plotly_chart(barra_h(p, "FORMA SIMPLIFICADA", "Produtos por formato"), width="stretch")
                        g = p.assign(ANO=p["ANO"].astype(str)).groupby(["ANO", "FORMA SIMPLIFICADA"]).size().reset_index(name="n")
                        st.plotly_chart(estilo(px.bar(g, x="ANO", y="n", color="FORMA SIMPLIFICADA",
                                                      color_discrete_sequence=SEQ, title="Formatos por ano")
                                               .update_layout(legend_title=None, yaxis_title=None), 480), width="stretch")
                with t2:
                    st.plotly_chart(barra_h(p, "PÚBLICO-ALVO", "Produtos por público-alvo", AZUL2), width="stretch")
                with t3:
                    st.plotly_chart(barra_h(p, "IMPACTO SOCIAL", "Produtos por impacto social"), width="stretch")
                with t4:
                    n_top = st.slider("Quantos projetos exibir", 5, 40, 15, key="s_prod")
                    st.plotly_chart(barra_h(p, "FP", f"Top {n_top} projetos por número de produtos", AZUL2, n_top),
                                    width="stretch")
                with t5:
                    st.plotly_chart(barras_ods(p, "ODS dos produtos por ano"), width="stretch")
                with t6:
                    busca = st.text_input("Buscar produto ou projeto", key="b_prod")
                    mask = p["FP"].str.contains(busca, case=False, na=False)
                    if busca and "FORMA COMPLETA" in p:
                        mask |= p["FORMA COMPLETA"].str.contains(busca, case=False, na=False)
                    tt = p[mask] if busca else p
                    st.dataframe(tt.drop(columns=["ODS_LISTA", "PERÍODO"]), width="stretch", hide_index=True)

            elif painel == "anos":
                t1, t2, t3, t4 = st.tabs(["Volume por ano", "Volume por semestre", "ODS por ano", "Tabela por ano"])
                vol = pd.concat([dproj.groupby("ANO")["FP"].nunique().rename("Projetos"),
                                 dprod.groupby("ANO").size().rename("Produtos")], axis=1).fillna(0).astype(int).reset_index()
                vol["ANO"] = vol["ANO"].astype(str)
                with t1:
                    fig = px.bar(vol, x="ANO", y=["Projetos", "Produtos"], barmode="group", text_auto=True,
                                 color_discrete_map={"Projetos": AZUL, "Produtos": AZUL2}, title="Projetos e produtos por ano")
                    st.plotly_chart(estilo(fig.update_layout(legend_title=None, yaxis_title=None)), width="stretch")
                with t2:
                    sem = pd.concat([dproj.groupby("PERÍODO")["FP"].nunique().rename("Projetos"),
                                     dprod.groupby("PERÍODO").size().rename("Produtos")], axis=1).fillna(0).reset_index()
                    fig = px.line(sem, x="PERÍODO", y=["Projetos", "Produtos"], markers=True, line_shape="spline",
                                  color_discrete_map={"Projetos": AZUL, "Produtos": AZUL2}, title="Volume por semestre")
                    fig.update_traces(line_width=4, marker_size=10)
                    st.plotly_chart(estilo(fig.update_layout(legend_title=None, yaxis_title=None)), width="stretch")
                with t3:
                    c1, c2 = st.columns(2)
                    c1.plotly_chart(barras_ods(dproj, "ODS por ano — Projetos"), width="stretch")
                    c2.plotly_chart(barras_ods(dprod, "ODS por ano — Produtos"), width="stretch")
                with t4:
                    vol["Supervisores"] = vol["ANO"].map(
                        dproj.assign(ANO=dproj["ANO"].astype(str)).groupby("ANO")["SUPERVISÃO"].nunique()).fillna(0).astype(int)
                    st.dataframe(vol, width="stretch", hide_index=True)

            elif painel == "supervisores":
                p = dproj.dropna(subset=["SUPERVISÃO"]).copy()
                p["SUP"] = p["SUPERVISÃO"].str.strip().str.upper()
                t1, t2, t3, t4 = st.tabs(["Ranking", "Supervisores por ano", "Por trilha", "Tabela de supervisores"])
                with t1:
                    n_top = st.slider("Quantos supervisores exibir", 5, 50, 20, key="s_sup")
                    st.plotly_chart(barra_h(p, "SUP", f"Top {n_top} supervisores por número de projetos", AZUL, n_top),
                                    width="stretch")
                with t2:
                    g = p.groupby("ANO")["SUP"].nunique().reset_index(name="Supervisores")
                    g["ANO"] = g["ANO"].astype(str)
                    fig = px.bar(g, x="ANO", y="Supervisores", text="Supervisores", title="Supervisores distintos por ano")
                    fig.update_traces(marker_color=AZUL2)
                    st.plotly_chart(estilo(fig), width="stretch")
                with t3:
                    g = p.groupby("TRILHAS")["SUP"].nunique().reset_index(name="Supervisores")
                    fig = px.pie(g, names="TRILHAS", values="Supervisores", hole=.55, color_discrete_sequence=SEQ,
                                 title="Supervisores por trilha")
                    st.plotly_chart(estilo(fig), width="stretch")
                with t4:
                    busca = st.text_input("Buscar supervisor", key="b_sup")
                    tab = (p.groupby("SUP").agg(Projetos=("FP", "nunique"), Primeiro_ano=("ANO", "min"),
                                                Ultimo_ano=("ANO", "max"),
                                                Trilhas=("TRILHAS", lambda s: "; ".join(sorted(s.dropna().unique()))))
                           .reset_index().rename(columns={"SUP": "Supervisor", "Primeiro_ano": "Primeiro ano",
                                                          "Ultimo_ano": "Último ano"})
                           .sort_values("Projetos", ascending=False))
                    if busca:
                        tab = tab[tab["Supervisor"].str.contains(busca, case=False, na=False)]
                    st.dataframe(tab, width="stretch", hide_index=True)

    g_cat, g1, g2, g_sankey, g3 = st.tabs([
        f"Catálogo ({base_nome})",
        "Evolução",
        "Categorias",
        "Fluxo (Sankey)",
        "Monte seu gráfico",
    ])

    with g_cat:
        c_busca, c_ord, c_pag = st.columns([3, 1.5, 1])
        q_cat = c_busca.text_input(
            "Buscar no catálogo",
            placeholder="Título do FP, tema, formato, supervisor ou autoria...",
            key="cat_busca",
        )
        opcoes_ord = ["Período (mais recente)", "Projeto / FP (A–Z)"]
        if base_nome == "Projetos" and "TRILHAS" in d.columns:
            opcoes_ord.append("Trilha")
        elif "FORMA SIMPLIFICADA" in d.columns:
            opcoes_ord.append("Formato")
        sort_cat = c_ord.selectbox("Ordenar por", opcoes_ord, key="cat_ord")

        cat_df = d.copy()
        if q_cat:
            cols_busca = [c for c in ["FP", "TRILHAS", "TEMA (NOME)", "FORMA SIMPLIFICADA",
                                      "FORMA COMPLETA", "SUPERVISÃO", "AUTORIA", "PÚBLICO-ALVO"] if c in cat_df]
            blob = cat_df[cols_busca].fillna("").astype(str).agg(" ".join, axis=1).str.lower()
            cat_df = cat_df[blob.str.contains(q_cat.lower(), regex=False)]

        if sort_cat.startswith("Período"):
            cat_df = cat_df.sort_values(["ANO", "SEMESTRE"], ascending=False)
        elif sort_cat.startswith("Projeto"):
            cat_df = cat_df.sort_values("FP", na_position="last")
        elif sort_cat == "Trilha":
            cat_df = cat_df.sort_values("TRILHAS", na_position="last")
        elif sort_cat == "Formato":
            cat_df = cat_df.sort_values("FORMA SIMPLIFICADA", na_position="last")

        por_pagina = 18
        total_itens = len(cat_df)
        total_pags = max(1, (total_itens + por_pagina - 1) // por_pagina)
        pag = c_pag.number_input(f"Página (1–{total_pags})", min_value=1, max_value=total_pags, value=1, key="cat_pag")
        st.caption(f"Exibindo {min(por_pagina, max(0, total_itens - (pag - 1) * por_pagina))} de {total_itens} registros ({base_nome.lower()}).")

        fatia = cat_df.iloc[(pag - 1) * por_pagina : pag * por_pagina]
        if fatia.empty:
            st.info("Nenhum item encontrado para essa busca no catálogo.")
        else:
            for i in range(0, len(fatia), 3):
                cols = st.columns(3)
                for col, (_, r) in zip(cols, fatia.iloc[i : i + 3].iterrows()):
                    periodo = html.escape(str(r.get("PERÍODO", "")))
                    fp_titulo = html.escape(str(r.get("FP") or "Sem título"))

                    if base_nome == "Projetos":
                        trilha = str(r.get("TRILHAS") or "")
                        tema = str(r.get("TEMA (NOME)") or "")
                        sup = str(r.get("SUPERVISÃO") or "Não informada")
                        meta_txt = f"PROJETO · {periodo}" + (f" · {html.escape(trilha)}" if trilha else "")
                        titulo_card = fp_titulo
                        sub_card = f"<b>Supervisão:</b> {html.escape(sup)}"
                        chip1 = html.escape(tema) if tema else ""
                        card_cls = ""
                    else:
                        f_simp = str(r.get("FORMA SIMPLIFICADA") or "Produto")
                        f_comp = str(r.get("FORMA COMPLETA") or "")
                        autoria = str(r.get("AUTORIA") or "")
                        meta_txt = f"{html.escape(f_simp.upper())} · {periodo}"
                        titulo_card = html.escape(f_comp) if f_comp else fp_titulo
                        sub_card = f"<b>FP:</b> {fp_titulo}" + (f"<br><b>Autoria:</b> {html.escape(autoria)}" if autoria else "")
                        chip1 = html.escape(f_simp)
                        card_cls = "prod"

                    pub = html.escape(str(r.get("PÚBLICO-ALVO") or ""))
                    imp = html.escape(str(r.get("IMPACTO SOCIAL") or ""))
                    ods_badges = "".join(
                        f"<span class='fl-ods' style='background:{ODS_COR[o]};"
                        f"color:{PRETO if o in ODS_TXT_ESCURO else '#fff'}'>ODS {o}</span>"
                        for o in (r.get("ODS_LISTA") or [])
                    )

                    chips_html = ""
                    if chip1:
                        chips_html += f"<span class='fl-chip'>{chip1}</span>"
                    if pub:
                        chips_html += f"<span class='fl-chip alt'>{pub}</span>"
                    if imp:
                        chips_html += f"<span class='fl-chip alt'>{imp}</span>"

                    col.markdown(
                        f"""
                        <div class="fl-card {card_cls}">
                          <div>
                            <div class="fl-meta">{meta_txt}</div>
                            <div class="fl-title">{titulo_card}</div>
                            <div class="fl-sub">{sub_card}</div>
                            <div>{chips_html}</div>
                          </div>
                          <div>{ods_badges}</div>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

    with g1:
        g_vol = d.assign(ANO=d["ANO"].astype(str)).groupby("ANO").size().reset_index(name="n")
        st.plotly_chart(
            estilo(px.bar(g_vol, x="ANO", y="n", text="n", title=f"{base_nome} por ano").update_traces(marker_color=AZUL)),
            width="stretch",
        )
        g_sem = d.groupby("PERÍODO").size().reset_index(name="n")
        fig_sem = px.line(g_sem, x="PERÍODO", y="n", markers=True, line_shape="spline", title=f"{base_nome} por semestre")
        fig_sem.update_traces(line_color=AZUL2, line_width=4, marker_size=10)
        st.plotly_chart(estilo(fig_sem), width="stretch")

    with g2:
        cats = [c for c in ["TRILHAS", "TEMA (NOME)", "FORMA SIMPLIFICADA", "PÚBLICO-ALVO", "IMPACTO SOCIAL"] if c in d.columns]
        if cats:
            sel_cat = st.selectbox("Categoria", cats, key="g2_cat")
            st.plotly_chart(barra_h(d, sel_cat, f"{base_nome} por {sel_cat.lower()}", AZUL), width="stretch")

    with g_sankey:
        op_sankey = [c for c in ["ANO", "TRILHAS", "TEMA (NOME)", "FORMA SIMPLIFICADA", "PÚBLICO-ALVO", "IMPACTO SOCIAL"] if c in d.columns]
        cols_sk = st.multiselect("Etapas do fluxo (em ordem)", op_sankey, default=op_sankey[:3], key="sk_cols")
        fig_sk = sankey_fluxo(d, cols_sk, f"Fluxo de {base_nome.lower()}")
        if fig_sk:
            st.plotly_chart(fig_sk, width="stretch")
        else:
            st.info("Selecione ao menos duas colunas com dados para gerar o Sankey.")

    with g3:
        cols_disp = [c for c in d.columns if c not in {"ODS_LISTA"}]
        c_x, c_tipo = st.columns(2)
        x_col = c_x.selectbox("Eixo / Categoria", cols_disp, index=0, key="cg_x")
        tipo_g = c_tipo.selectbox("Tipo de gráfico", ["Barras verticais", "Barras horizontais", "Pizza"], key="cg_tipo")
        cg_df = d[x_col].dropna().astype(str).value_counts().reset_index()
        cg_df.columns = [x_col, "n"]
        if tipo_g == "Barras verticais":
            fig_cg = px.bar(cg_df, x=x_col, y="n", text="n", title=f"{base_nome} por {x_col}")
            fig_cg.update_traces(marker_color=AZUL)
        elif tipo_g == "Barras horizontais":
            fig_cg = px.bar(cg_df, y=x_col, x="n", orientation="h", text="n", title=f"{base_nome} por {x_col}")
            fig_cg.update_traces(marker_color=AZUL2)
            fig_cg.update_layout(yaxis={"categoryorder": "total ascending"})
        else:
            fig_cg = px.pie(cg_df, names=x_col, values="n", hole=0.45, color_discrete_sequence=SEQ,
                            title=f"{base_nome} por {x_col}")
        st.plotly_chart(estilo(fig_cg), width="stretch")

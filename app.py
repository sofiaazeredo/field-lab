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
.stTabs [data-baseweb="tab"] {{ font-family:'Poppins'; font-weight:600; color:{AZUL}; }}
.stTabs [aria-selected="true"] {{ border-bottom-color:{AZUL2} !important; color:{AZUL2} !important; }}
/* Catálogo de produtos */
.pgrid {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(300px,1fr)); gap:16px; margin:8px 0 14px; }}
.pcard {{ background:#fff; border-radius:18px; padding:16px 20px 14px; border-left:6px solid {AZUL2};
         box-shadow:0 6px 18px rgba(1,54,108,.08); display:flex; flex-direction:column; transition:transform .2s, box-shadow .2s; }}
.pcard:hover {{ transform:translateY(-3px); box-shadow:0 12px 26px rgba(1,54,108,.16); border-left-color:{AZUL}; }}
.pcard .meta {{ font-size:12px; color:#444; text-transform:uppercase; letter-spacing:1px; margin-bottom:8px; }}
.pcard .tit {{ font-family:'Poppins'; font-size:15.5px; font-weight:600; color:{AZUL}; line-height:1.35; margin-bottom:6px;
              display:-webkit-box; -webkit-line-clamp:4; -webkit-box-orient:vertical; overflow:hidden; }}
.pcard .sub {{ font-size:13px; color:#333; margin-bottom:3px; }}
.pcard .sub b {{ color:{AZUL}; font-weight:600; }}
.pcard .chips {{ margin-top:auto; padding-top:10px; }}
.chip {{ display:inline-block; background:#d9ecf8; color:{AZUL}; border-radius:8px; padding:2px 10px; font-size:12px;
        margin:0 6px 6px 0; font-weight:500; }}
.chip.alt {{ background:{LILAS}; color:{AZUL}; }}
.chip.ods {{ color:#fff; font-weight:700; }}
.pcard a {{ color:{AZUL2}; font-size:13px; font-weight:600; text-decoration:none; }}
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


def separa_nomes(s):
    if not s:
        return []
    partes = re.split(r"\s+E\s+|,|;|/", str(s))
    return [p.strip().upper() for p in partes if len(p.strip()) > 2]


# ================= Catálogo de produtos e fluxo Sankey =================
SEM_INFO = "Não informado"
ICONES_FORMA = [("PODCAST", "🎙️"), ("AUDIO", "🎙️"), ("VIDEO", "🎞️"), ("DOCUMENTARIO", "🎞️"), ("AUDIOVISUAL", "🎞️"),
                ("ARTIGO", "📄"), ("CARTILHA", "📖"), ("GUIA", "📖"), ("MANUAL", "📖"), ("LIVRO", "📖"),
                ("RELATORIO", "🗂️"), ("PESQUISA", "🗂️"), ("NOTA", "🗂️"), ("PARECER", "🗂️"), ("MINUTA", "🗂️"),
                ("INFOGRAF", "📊"), ("DASHBOARD", "📊"), ("PLATAFORMA", "💻"), ("SITE", "💻"), ("APLICATIVO", "💻"),
                ("EVENTO", "🎤"), ("OFICINA", "🎤"), ("WEBINAR", "💻"), ("CURSO", "🎓"), ("CAMPANHA", "📣")]


def icone_forma(txt):
    n = _norm(txt or "")
    return next((i for k, i in ICONES_FORMA if k in n), "📁")


def enriquecer_produtos(prod, proj):
    """Traz do cadastro de projetos (pelo FP) as colunas que a aba de produtos não tem (trilha, supervisão, tema)."""
    out = prod.copy()
    extra = [c for c in ("TRILHAS", "SUPERVISÃO", "TEMA (NOME)") if c in proj.columns and c not in out.columns]
    if not extra:
        return out
    ref = proj.assign(_K=proj["FP"].fillna("").map(_norm)).drop_duplicates("_K").set_index("_K")[extra]
    out["_K"] = out["FP"].fillna("").map(_norm)
    return out.merge(ref, left_on="_K", right_index=True, how="left").drop(columns="_K")


def _esc(x):
    return html.escape(str(x)) if x is not None and not pd.isna(x) else ""


def catalogo(df):
    """Cartões dos produtos, com busca, ordenação e paginação."""
    c1, c2, c3 = st.columns([3, 2, 1.4])
    busca = c1.text_input("Buscar no catálogo", placeholder="Projeto, produto, tema, supervisor...", key="cat_busca")
    ordem = c2.selectbox("Ordenar por", ["Mais recentes", "Mais antigos", "Projeto (A–Z)", "Formato"], key="cat_ordem")
    por_pag = c3.selectbox("Cartões por página", [12, 24, 48], key="cat_pp")

    cat = df.copy()
    if busca:
        blob = cat.drop(columns=["ODS_LISTA"]).astype(str).agg(" ".join, axis=1).map(_norm)
        cat = cat[blob.str.contains(_norm(busca), regex=False)]
    if cat.empty:
        st.info("Nenhum produto encontrado com essa busca.")
        return
    if ordem == "Mais recentes":
        cat = cat.sort_values(["ANO", "SEMESTRE"], ascending=False)
    elif ordem == "Mais antigos":
        cat = cat.sort_values(["ANO", "SEMESTRE"])
    elif ordem == "Projeto (A–Z)":
        cat = cat.sort_values("FP")
    elif "FORMA SIMPLIFICADA" in cat:
        cat = cat.sort_values(["FORMA SIMPLIFICADA", "FP"])

    n_pag = max(1, -(-len(cat) // por_pag))
    st.session_state["cat_pag"] = min(max(1, st.session_state.get("cat_pag", 1)), n_pag)
    b1, b2 = st.columns([1, 4])
    pag = b1.number_input("Página", 1, n_pag, key="cat_pag")
    b2.markdown(f"<div style='padding-top:32px;font-size:13px;color:#555'>{len(cat)} produto(s) · página {pag} de {n_pag}</div>",
                unsafe_allow_html=True)
    cat = cat.iloc[(pag - 1) * por_pag: pag * por_pag]

    col_link = next((c for c in cat.columns if _norm(c) in ("LINK", "URL", "PRODUTO", "PRODUTOS", "LINK DO PRODUTO")
                     and cat[c].astype(str).str.startswith("http").any()), None)
    cards = []
    for r in cat.to_dict("records"):
        forma = r.get("FORMA SIMPLIFICADA")
        titulo = r.get("FORMA COMPLETA") or r.get("FP")
        meta = f"{icone_forma(forma or titulo)} {_esc(forma) or 'Produto'} · {_esc(r.get('PERÍODO'))}"
        subs = []
        if r.get("FORMA COMPLETA") and r.get("FP"):
            subs.append(f"<div class='sub'><b>Projeto:</b> {_esc(r['FP'])}</div>")
        if r.get("SUPERVISÃO"):
            subs.append(f"<div class='sub'><b>Supervisão:</b> {_esc(r['SUPERVISÃO'])}</div>")
        if r.get("PÚBLICO-ALVO"):
            subs.append(f"<div class='sub'><b>Público-alvo:</b> {_esc(r['PÚBLICO-ALVO'])}</div>")
        chips = ""
        if r.get("TRILHAS"):
            chips += f"<span class='chip'>{_esc(str(r['TRILHAS']).title())}</span>"
        if r.get("IMPACTO SOCIAL"):
            chips += f"<span class='chip alt'>{_esc(r['IMPACTO SOCIAL'])}</span>"
        for o in r.get("ODS_LISTA", []):
            txt = PRETO if o in ODS_TXT_ESCURO else "#fff"
            chips += (f"<span class='chip ods' title='{_esc(ODS_NOMES[o])}' "
                      f"style='background:{ODS_COR[o]};color:{txt}'>ODS {o}</span>")
        link = ""
        if col_link and str(r.get(col_link, "")).startswith("http"):
            link = f"<div><a href='{_esc(r[col_link])}' target='_blank'>Ver produto ↗</a></div>"
        cards.append(f"<div class='pcard'><div class='meta'>{meta}</div><div class='tit'>{_esc(titulo)}</div>"
                     f"{''.join(subs)}<div class='chips'>{chips}</div>{link}</div>")
    st.markdown(f"<div class='pgrid'>{''.join(cards)}</div>", unsafe_allow_html=True)


def _rgba(hexcor, a):
    h = hexcor.lstrip("#")
    return f"rgba({int(h[0:2], 16)},{int(h[2:4], 16)},{int(h[4:6], 16)},{a})"


def sankey(df, etapas, top_n, titulo, h=None):
    """Fluxo entre categorias: cada etapa é uma coluna; a espessura do fluxo é o nº de registros."""
    d_ = df[etapas].copy()
    for c in etapas:
        s_ = d_[c].fillna(SEM_INFO).astype(str)
        mantem = s_.value_counts().head(top_n).index
        d_[c] = s_.where(s_.isin(mantem), "Outros")
    nos, idx = [], {}
    for i, c in enumerate(etapas):
        for v in sorted(d_[c].unique()):
            idx[(i, v)] = len(nos)
            nos.append((i, v))
    src, tgt, val = [], [], []
    for i in range(len(etapas) - 1):
        g = d_.groupby([etapas[i], etapas[i + 1]]).size().reset_index(name="n")
        for r in g.itertuples(index=False):
            src.append(idx[(i, r[0])]); tgt.append(idx[(i + 1, r[1])]); val.append(r[2])
    pal = [AZUL, AZUL2, "#5c6f89", "#3aa6dc", "#024a8f", "#7cc3e8"]
    cor_no = [pal[i % len(pal)] for i, _ in nos]
    rot = [v if len(v) <= 38 else v[:36] + "…" for _, v in nos]
    fig = go.Figure(go.Sankey(
        arrangement="snap",
        node=dict(label=rot, color=cor_no, pad=14, thickness=16, line=dict(color="#fff", width=1),
                  customdata=[f"{etapas[i].title()}: {v}" for i, v in nos],
                  hovertemplate="%{customdata}<br>%{value} registro(s)<extra></extra>"),
        link=dict(source=src, target=tgt, value=val, color=[_rgba(cor_no[s_], .28) for s_ in src],
                  hovertemplate="%{source.customdata}<br>→ %{target.customdata}<br>%{value} registro(s)<extra></extra>"),
        textfont=dict(family="Poppins", size=12, color=PRETO)))
    # cabeçalho de cada coluna do fluxo
    n = len(etapas)
    for i, c in enumerate(etapas):
        fig.add_annotation(x=i / (n - 1) if n > 1 else 0, y=1.08, xref="paper", yref="paper", showarrow=False,
                           text=f"<b>{c.title()}</b>", font=dict(family="Poppins", size=13, color=AZUL),
                           xanchor="left" if i == 0 else ("right" if i == n - 1 else "center"))
    fig.update_layout(title=titulo)
    maior = max(sum(1 for t in nos if t[0] == i) for i in range(n))
    return estilo(fig, h or max(480, 34 * maior + 140))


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

g1, g2, g3, g4, g5 = st.tabs(["Evolução", "Categorias", "Monte seu gráfico", "Catálogo de produtos",
                              "Fluxo (Sankey)"])

with g1:
    tot = pd.concat([dproj.groupby("PERÍODO")["FP"].nunique().rename("Projetos"),
                     dprod.groupby("PERÍODO").size().rename("Produtos")], axis=1).fillna(0).reset_index()
    fig = px.line(tot, x="PERÍODO", y=["Projetos", "Produtos"], markers=True, line_shape="spline",
                  color_discrete_map={"Projetos": AZUL, "Produtos": AZUL2}, title="Volume por semestre")
    fig.update_traces(line_width=4, marker_size=10)
    fig.update_layout(legend_title=None, yaxis_title=None)
    st.plotly_chart(estilo(fig, 420), width="stretch")

with g2:
    cols = st.columns(2)
    for i, col in enumerate(categoricas):
        cols[i % 2].plotly_chart(barra_h(d, col, col.title(), AZUL if i % 2 == 0 else AZUL2), width="stretch")

with g3:
    c1, c2, c3 = st.columns(3)
    opc = categoricas + ["ANO", "PERÍODO"]
    x = c1.selectbox("Categoria", opc, key="gx")
    cor = c2.selectbox("Quebra por cor", ["(nenhuma)"] + [o for o in opc if o != x], key="gc")
    tipo = c3.selectbox("Tipo de gráfico", ["Barras", "Bolhas", "Rosca", "Treemap", "Sunburst", "Mapa de calor"], key="gt")
    dd = d.copy()
    grp = [x] + ([cor] if cor != "(nenhuma)" else [])
    for gcol in grp:
        dd[gcol] = dd[gcol].astype(str)
    g = dd.groupby(grp).size().reset_index(name="n")
    esc = [LILAS, AZUL2, AZUL]
    fig = None
    if tipo == "Barras":
        fig = px.bar(g, x=x, y="n", color=cor if cor != "(nenhuma)" else None, text_auto=True,
                     color_discrete_sequence=SEQ)
        if cor == "(nenhuma)":
            fig.update_traces(marker_color=AZUL)
    elif tipo == "Bolhas":
        gg = g.groupby(x)["n"].sum().reset_index()
        gg["rotulo"], gg["desc"] = gg[x].str.slice(0, 22), gg[x]
        fig = bolhas(gg.drop(columns=[x]), x.title())
    elif tipo == "Rosca":
        fig = px.pie(g, names=x, values="n", hole=.55, color_discrete_sequence=SEQ)
    elif tipo == "Treemap":
        fig = px.treemap(g, path=grp, values="n", color="n", color_continuous_scale=esc)
    elif tipo == "Sunburst":
        fig = px.sunburst(g, path=grp, values="n", color="n", color_continuous_scale=esc)
    elif cor == "(nenhuma)":
        st.info("Escolha uma variável de cor para o mapa de calor.")
    else:
        fig = px.density_heatmap(g, x=x, y=cor, z="n", color_continuous_scale=esc, text_auto=True)
    if fig is not None:
        if tipo != "Bolhas":
            fig.update_layout(title=x.title() + (f" × {cor.title()}" if cor != "(nenhuma)" else ""))
            estilo(fig, 540)
        st.plotly_chart(fig, width="stretch")

with g4:
    st.caption("Cada cartão é um produto dos Field Projects. Os filtros da barra lateral também valem aqui.")
    catalogo(enriquecer_produtos(dprod, bases["Projetos"]))

with g5:
    st.caption("Como os registros se distribuem entre as categorias: a espessura de cada fluxo é o número de "
               "projetos/produtos. Escolha a base e as etapas (na ordem em que devem aparecer).")
    f1, f2, f3 = st.columns([1.2, 3, 1.4])
    base_fluxo = f1.radio("Base do fluxo", ["Produtos", "Projetos"], index=0 if base_nome == "Produtos" else 1,
                          key="sk_base")
    df_fluxo = enriquecer_produtos(dprod, bases["Projetos"]) if base_fluxo == "Produtos" else dproj
    candidatas = ["PÚBLICO-ALVO", "TRILHAS", "FORMA SIMPLIFICADA", "IMPACTO SOCIAL", "TEMA (NOME)", "SUPERVISÃO"]
    disponiveis = [c for c in candidatas if c in df_fluxo.columns and df_fluxo[c].notna().any()]
    padrao = [c for c in (["PÚBLICO-ALVO", "TRILHAS", "FORMA SIMPLIFICADA"] if base_fluxo == "Produtos"
                          else ["PÚBLICO-ALVO", "TRILHAS", "IMPACTO SOCIAL"]) if c in disponiveis]
    etapas = f2.multiselect("Etapas do fluxo", disponiveis, default=padrao, key=f"sk_etapas_{base_fluxo}")
    top_n = f3.slider("Itens por etapa", 3, 20, 8, key="sk_top",
                      help="As categorias menos frequentes de cada etapa são agrupadas em 'Outros'.")
    if len(etapas) < 2:
        st.info("Escolha pelo menos duas etapas para desenhar o fluxo.")
    else:
        st.plotly_chart(sankey(df_fluxo, etapas, top_n,
                               f"{base_fluxo}: " + " → ".join(e.title() for e in etapas)), width="stretch")

# ============================================================
# SEÇÃO 2 — ODS
# ============================================================
secao("Objetivos de Desenvolvimento Sustentável (ODS)",
      "Mesmos filtros, agora com base nos ODS · cores oficiais de cada ODS", "ods")

with st.expander("Legenda dos ODS — cor e nome completo", expanded=True):
    legenda_ods()

o1, o2, o3, o4, o5 = st.tabs(["ODS em bolhas", "Projetos × Produtos", "Evolução dos ODS",
                              "ODS × variáveis", "Tabela de dados"])


def panorama_ods(ods, base_lbl, df):
    sub = df[df["ODS_LISTA"].apply(lambda l: ods in l)]
    txt = PRETO if ods in ODS_TXT_ESCURO else "#fff"
    st.markdown(f"<div class='faixa' style='background:{ODS_COR[ods]};color:{txt}'>"
                f"ODS {ods} — {ODS_NOMES[ods]} · {base_lbl}</div>", unsafe_allow_html=True)
    if sub.empty:
        st.info("Sem registros para este ODS no recorte atual.")
        return
    n = sub["FP"].nunique() if base_lbl == "Projetos" else len(sub)
    tot = df["FP"].nunique() if base_lbl == "Projetos" else len(df)
    kpis([(base_lbl, n), (f"% do total de {base_lbl.lower()}", f"{n / tot * 100:.1f}%"),
          ("Anos com registros", sub["ANO"].nunique()),
          ("Público-alvo mais frequente" if False else "Públicos-alvo distintos", sub["PÚBLICO-ALVO"].nunique())],
         ODS_COR[ods])
    cor = ODS_COR[ods]
    a, b, c_, d_ = st.tabs(["Por ano", "Perfil", "Público e impacto", f"Lista de {base_lbl.lower()}"])
    with a:
        g = (sub.groupby("ANO")["FP"].nunique() if base_lbl == "Projetos" else sub.groupby("ANO").size()).reset_index(name="n")
        g["ANO"] = g["ANO"].astype(str)
        fig = px.bar(g, x="ANO", y="n", text="n", title=f"{base_lbl} no ODS {ods} por ano")
        fig.update_traces(marker_color=cor)
        st.plotly_chart(estilo(fig.update_layout(xaxis_title=None, yaxis_title=None)), width="stretch")
    with b:
        c1, c2 = st.columns(2)
        if base_lbl == "Projetos":
            c1.plotly_chart(barra_h(sub, "TRILHAS", "Trilhas", cor), width="stretch")
            c2.plotly_chart(barra_h(sub, "TEMA (NOME)", "Temas", cor), width="stretch")
        else:
            if "FORMA SIMPLIFICADA" in sub:
                c1.plotly_chart(barra_h(sub, "FORMA SIMPLIFICADA", "Formatos", cor), width="stretch")
            c2.plotly_chart(barra_h(sub, "FP", "Projetos de origem (top 15)", cor, 15), width="stretch")
    with c_:
        c1, c2 = st.columns(2)
        c1.plotly_chart(barra_h(sub, "PÚBLICO-ALVO", "Público-alvo", cor), width="stretch")
        c2.plotly_chart(barra_h(sub, "IMPACTO SOCIAL", "Impacto social", cor), width="stretch")
    with d_:
        st.dataframe(sub.drop(columns=["ODS_LISTA", "PERÍODO"]), width="stretch", hide_index=True)


with o1:
    st.caption("Clique em uma bolha para abrir o panorama completo daquele ODS.")
    c1, c2 = st.columns(2)
    escolha = None
    with c1:
        st.markdown("<span class='badge b-proj'>PROJETOS</span>", unsafe_allow_html=True)
        cp = ods_contagem(dproj)
        if not cp.empty:
            ev = st.plotly_chart(bolhas(cp, "ODS nos Projetos"), width="stretch", key="bolha_proj",
                                 on_select="rerun", selection_mode="points")
            pts = (ev or {}).get("selection", {}).get("points", []) if ev else []
            if pts:
                escolha = ("Projetos", int(pts[0]["customdata"] if not isinstance(pts[0]["customdata"], list)
                                           else pts[0]["customdata"][0]))
    with c2:
        st.markdown("<span class='badge b-prod'>PRODUTOS</span>", unsafe_allow_html=True)
        cq = ods_contagem(dprod)
        if not cq.empty:
            ev = st.plotly_chart(bolhas(cq, "ODS nos Produtos"), width="stretch", key="bolha_prod",
                                 on_select="rerun", selection_mode="points")
            pts = (ev or {}).get("selection", {}).get("points", []) if ev else []
            if pts:
                escolha = ("Produtos", int(pts[0]["customdata"] if not isinstance(pts[0]["customdata"], list)
                                           else pts[0]["customdata"][0]))
    if escolha:
        st.session_state.ods_sel = escolha
    with st.expander("Ou selecione manualmente", expanded=False):
        m1, m2 = st.columns(2)
        mb = m1.radio("Base", ["Projetos", "Produtos"], horizontal=True, key="m_base")
        mo = m2.selectbox("ODS", [None] + list(ODS_NOMES), key="m_ods",
                          format_func=lambda i: "—" if i is None else f"ODS {i} – {ODS_NOMES[i]}")
        if mo:
            st.session_state.ods_sel = (mb, mo)
    sel = st.session_state.get("ods_sel")
    if sel:
        with st.container(border=True):
            h1, h2 = st.columns([6, 1])
            h1.markdown(f"### Panorama do ODS {sel[1]} — {sel[0]}")
            if h2.button("Fechar", key="fechar_ods", width="stretch"):
                st.session_state.ods_sel = None
                st.rerun()
            panorama_ods(sel[1], sel[0], dproj if sel[0] == "Projetos" else dprod)

with o2:
    a, b = ods_contagem(dproj), ods_contagem(dprod)
    a["Base"], b["Base"] = "Projetos", "Produtos"
    for t in (a, b):
        t["%"] = t["n"] / t["n"].sum() * 100 if len(t) else 0
    comp = pd.concat([a, b]).sort_values("ODS_LISTA")
    modo = st.segmented_control("Métrica", ["%", "n"], default="%",
                                format_func=lambda m: "Percentual" if m == "%" else "Quantidade") or "%"
    fig = px.bar(comp, x="rotulo", y=modo, color="rotulo", pattern_shape="Base", barmode="group",
                 color_discrete_map=COR_LABEL, pattern_shape_map={"Projetos": "", "Produtos": "/"},
                 category_orders={"rotulo": ORDEM_ODS, "Base": ["Projetos", "Produtos"]},
                 hover_data={"desc": True, "n": True, "%": ":.1f", "rotulo": False},
                 title="Distribuição de ODS — Projetos (sólido) × Produtos (listrado)")
    fig.update_traces(marker_line_color="#fff", marker_line_width=1)
    fig.update_layout(xaxis_title=None, yaxis_title="Percentual (%)" if modo == "%" else "Quantidade", showlegend=False)
    st.plotly_chart(estilo(fig, 460), width="stretch")

    piv = comp.pivot_table(index=["ODS_LISTA", "rotulo", "desc"], columns="Base", values="%",
                           fill_value=0).reset_index().sort_values("ODS_LISTA", ascending=False)
    for b_ in ("Projetos", "Produtos"):
        if b_ not in piv:
            piv[b_] = 0
    fig2 = go.Figure()
    for _, r in piv.iterrows():
        fig2.add_trace(go.Scatter(x=[r["Projetos"], r["Produtos"]], y=[r["rotulo"]] * 2, mode="lines",
                                  line=dict(color=ODS_COR[r["ODS_LISTA"]], width=5), opacity=.45,
                                  showlegend=False, hoverinfo="skip"))
    cores = piv["ODS_LISTA"].map(ODS_COR)
    fig2.add_trace(go.Scatter(x=piv["Projetos"], y=piv["rotulo"], mode="markers", name="Projetos (●)",
                              marker=dict(size=18, color=cores, symbol="circle", line=dict(color="#fff", width=2)),
                              customdata=piv["desc"], hovertemplate="%{customdata}<br>Projetos: %{x:.1f}%<extra></extra>"))
    fig2.add_trace(go.Scatter(x=piv["Produtos"], y=piv["rotulo"], mode="markers", name="Produtos (◆)",
                              marker=dict(size=18, color=cores, symbol="diamond", line=dict(color="#fff", width=2)),
                              customdata=piv["desc"], hovertemplate="%{customdata}<br>Produtos: %{x:.1f}%<extra></extra>"))
    fig2.update_layout(title="Peso de cada ODS: ● Projetos  ◆ Produtos", xaxis_title="%")
    st.plotly_chart(estilo(fig2, 600), width="stretch")

with o3:
    e = explode_ods(d)
    ev = e.groupby(["PERÍODO", "ODS"]).size().reset_index(name="n").sort_values("PERÍODO")
    fig = px.area(ev, x="PERÍODO", y="n", color="ODS", line_shape="spline", color_discrete_map=COR_LABEL,
                  category_orders={"ODS": ORDEM_ODS}, title=f"ODS por semestre — {base_nome}")
    fig.update_layout(yaxis_title=None, legend_title=None)
    st.plotly_chart(estilo(fig, 480), width="stretch")
    ev2 = e.groupby(["ANO", "ODS"]).size().reset_index(name="n")
    ev2["%"] = ev2["n"] / ev2.groupby("ANO")["n"].transform("sum") * 100
    fig = px.bar(ev2, x="ANO", y="%", color="ODS", color_discrete_map=COR_LABEL,
                 category_orders={"ODS": ORDEM_ODS}, title="Composição percentual dos ODS por ano")
    fig.update_layout(yaxis_title="%", legend_title=None)
    st.plotly_chart(estilo(fig, 460), width="stretch")

with o4:
    c1, c2 = st.columns(2)
    var = c1.selectbox("Cruzar ODS com", categoricas + ["ANO", "PERÍODO"], key="ov")
    tipo = c2.selectbox("Tipo de gráfico", ["Barras empilhadas", "Barras 100%", "Treemap", "Sunburst"], key="ot")
    e = explode_ods(d)
    e[var] = e[var].astype(str)
    g = e.groupby([var, "ODS", "NOME ODS"]).size().reset_index(name="n")
    if tipo.startswith("Barras"):
        if tipo == "Barras 100%":
            g["n"] = g["n"] / g.groupby(var)["n"].transform("sum") * 100
        fig = px.bar(g, y=var, x="n", color="ODS", orientation="h", color_discrete_map=COR_LABEL,
                     category_orders={"ODS": ORDEM_ODS}, hover_data={"NOME ODS": True})
        fig.update_layout(xaxis_title="%" if tipo == "Barras 100%" else "Quantidade", yaxis_title=None, legend_title=None)
    else:
        f = px.treemap if tipo == "Treemap" else px.sunburst
        fig = f(g, path=[var, "ODS"], values="n", color="ODS", color_discrete_map={**COR_LABEL, "(?)": LILAS},
                hover_data={"NOME ODS": True})
    fig.update_layout(title=f"ODS × {var.title()}")
    st.plotly_chart(estilo(fig, max(480, 40 * g[var].nunique() + 120)), width="stretch")

with o5:
    st.markdown(f"<span class='badge {cls}'>{base_nome.upper()}</span>", unsafe_allow_html=True)
    busca = st.text_input("Buscar por título do projeto")
    t = d[d["FP"].str.contains(busca, case=False, na=False)] if busca else d
    t = t.assign(**{"NOME ODS": t["ODS_LISTA"].apply(lambda l: "; ".join(ODS_NOMES[o] for o in l))})
    cols = [c for c in t.columns if c not in ("ODS_LISTA", "PERÍODO")]
    st.dataframe(t[cols], width="stretch", hide_index=True)
    st.download_button("Baixar dados filtrados", t[cols].to_csv(index=False).encode("utf-8-sig"),
                       f"{base_nome.lower()}_filtrados.csv", "text/csv")

# ------------------------------------------------------------
# SUBSEÇÃO — PROPOSTA DO ODS 18 (IGUALDADE ÉTNICO-RACIAL)
# ------------------------------------------------------------
secao("Proposta do ODS 18 — Igualdade Étnico-Racial",
      f"Projetos e produtos com {ROTULO_RACIAL}", estilo_extra=f"background:linear-gradient(90deg,{COR_ODS18} 0%,{AZUL} 100%);margin-top:40px")
st.markdown(f"""
<div style='background:#fff;border-left:6px solid {COR_ODS18};border-radius:16px;padding:18px 22px;
 box-shadow:0 6px 18px rgba(1,54,108,.08);font-size:15px;line-height:1.6'>
O <b>ODS 18 (Igualdade Étnico-Racial)</b> é uma iniciativa proposta pelo <b>Brasil à ONU em setembro de 2023</b>
para combater o racismo, a discriminação e as desigualdades que afetam populações negras, indígenas e
comunidades tradicionais. O <b>Field Project</b> investiga como estão os <b>projetos</b> e <b>produtos</b>
com {ROTULO_RACIAL}.
</div>""", unsafe_allow_html=True)
st.write("")

PADRAO_RACIAL = re.compile(
    r"\b(?:ANTI-?R?)?RACIS\w*|\bRACIA\w*|\bRACAS?\b|\bNEGR[OA]S?\b|\bNEGRITUDE|\bPRET[OA]S\b|\bINDIGEN\w*"
    r"|\bQUILOMB\w*|\bETNIC\w*|\bAFRO\w*|\bESCRAVI\w*|POVOS TRADICIONAIS|COMUNIDADES TRADICIONAIS"
    r"|POVOS ORIGINARIOS|\bCIGAN\w*|MARIELLE")


def termos_raciais(row, cols_txt):
    txt = " ".join(_norm(row[c]) for c in cols_txt if c in row and pd.notna(row[c]))
    return sorted({m.group(0).strip() for m in PADRAO_RACIAL.finditer(txt)})


def filtra_racial(df, cols_txt):
    if df.empty:
        return df.assign(TERMOS=[])
    t = df.apply(lambda r: termos_raciais(r, cols_txt), axis=1)
    out = df.assign(TERMOS=t.apply(lambda l: ", ".join(l)))
    return out[t.apply(len) > 0]


rproj = filtra_racial(dproj, ["FP", "TEMA (NOME)"])
rprod = filtra_racial(dprod, ["FP", "FORMA COMPLETA"])
n_proj_tot, n_prod_tot = dproj["FP"].nunique(), len(dprod)
n_rp, n_rq = rproj["FP"].nunique(), len(rprod)
pct_p = n_rp / n_proj_tot * 100 if n_proj_tot else 0
pct_q = n_rq / n_prod_tot * 100 if n_prod_tot else 0

kpis([(f"Projetos com {ROTULO_RACIAL}", n_rp), ("% do total de projetos", f"{pct_p:.1f}%"),
      (f"Produtos com {ROTULO_RACIAL}", n_rq), ("% do total de produtos", f"{pct_q:.1f}%")], COR_ODS18)

if rproj.empty and rprod.empty:
    st.info(f"Nenhum projeto ou produto com {ROTULO_RACIAL} nos filtros atuais.")
else:
    ods_r = pd.concat([explode_ods(rproj).assign(Base="Projetos"), explode_ods(rprod).assign(Base="Produtos")])
    r1, r2, r3, r4 = st.tabs(["ODS associados", "Evolução", "Perfil", "Tabela de projetos e produtos"])
    with r1:
        g = ods_r.groupby(["ODS", "NOME ODS", "Base"]).size().reset_index(name="n")
        fig = px.bar(g, x="ODS", y="n", color="ODS", pattern_shape="Base", barmode="group",
                     color_discrete_map=COR_LABEL, pattern_shape_map={"Projetos": "", "Produtos": "/"},
                     category_orders={"ODS": ORDEM_ODS, "Base": ["Projetos", "Produtos"]},
                     hover_data={"NOME ODS": True}, text="n",
                     title=f"ODS oficiais dos trabalhos com {ROTULO_RACIAL} — Projetos (sólido) × Produtos (listrado)")
        fig.update_layout(showlegend=False, xaxis_title=None, yaxis_title=None)
        st.plotly_chart(estilo(fig, 440), width="stretch")
        c1, c2 = st.columns(2)
        for box, df_, nome in [(c1, rproj, "Projetos"), (c2, rprod, "Produtos")]:
            cc_ = ods_contagem(df_)
            if not cc_.empty:
                box.plotly_chart(bolhas(cc_, f"ODS — {nome}", 480), width="stretch", key=f"bolha_r_{nome}")
    with r2:
        ev = pd.concat([rproj.groupby("ANO")["FP"].nunique().rename("Projetos"),
                        rprod.groupby("ANO").size().rename("Produtos")], axis=1).fillna(0).reset_index()
        ev["ANO"] = ev["ANO"].astype(str)
        fig = px.bar(ev, x="ANO", y=["Projetos", "Produtos"], barmode="group", text_auto=True,
                     color_discrete_map={"Projetos": AZUL, "Produtos": COR_ODS18},
                     title=f"Projetos e produtos com {ROTULO_RACIAL} por ano")
        fig.update_layout(legend_title=None, yaxis_title=None, xaxis_title=None)
        st.plotly_chart(estilo(fig, 420), width="stretch")
        tp = dproj.groupby("ANO")["FP"].nunique()
        share = (rproj.groupby("ANO")["FP"].nunique() / tp * 100).fillna(0).reindex(tp.index, fill_value=0).reset_index()
        share.columns = ["ANO", "%"]
        share["ANO"] = share["ANO"].astype(str)
        fig = px.line(share, x="ANO", y="%", markers=True, line_shape="spline",
                      title=f"Participação (%) dos projetos com {ROTULO_RACIAL} no total do ano")
        fig.update_traces(line_color=COR_ODS18, line_width=4, marker_size=11)
        st.plotly_chart(estilo(fig, 380), width="stretch")
    with r3:
        c1, c2 = st.columns(2)
        perf = [(rproj, "TRILHAS", "Trilhas (projetos)"), (rproj, "TEMA (NOME)", "Temas (projetos)"),
                (rproj, "PÚBLICO-ALVO", "Público-alvo (projetos)"), (rprod, "FORMA SIMPLIFICADA", "Formato (produtos)"),
                (rproj, "IMPACTO SOCIAL", "Impacto social (projetos)"), (rprod, "PÚBLICO-ALVO", "Público-alvo (produtos)")]
        i = 0
        for df_, col, tit in perf:
            if col not in df_ or df_.empty:
                continue
            (c1 if i % 2 == 0 else c2).plotly_chart(barra_h(df_, col, tit, COR_ODS18 if i % 2 else AZUL),
                                                    width="stretch")
            i += 1
        termos = pd.concat([rproj["TERMOS"], rprod["TERMOS"]]).str.split(", ").explode().value_counts().reset_index()
        termos.columns = ["Termo", "n"]
        fig = px.bar(termos, x="Termo", y="n", text="n", title="Termos encontrados nos títulos e descrições")
        fig.update_traces(marker_color=COR_ODS18)
        st.plotly_chart(estilo(fig, 360), width="stretch")
    with r4:
        st.markdown("<span class='badge b-proj'>PROJETOS</span>", unsafe_allow_html=True)
        cp_ = [c for c in ["ANO", "SEMESTRE", "FP", "ODS", "TRILHAS", "TEMA (NOME)", "PÚBLICO-ALVO",
                           "SUPERVISÃO", "TERMOS"] if c in rproj]
        st.dataframe(rproj[cp_], width="stretch", hide_index=True)
        st.markdown("<span class='badge b-prod'>PRODUTOS</span>", unsafe_allow_html=True)
        cq_ = [c for c in ["ANO", "SEMESTRE", "FP", "ODS", "FORMA SIMPLIFICADA", "FORMA COMPLETA",
                           "PÚBLICO-ALVO", "TERMOS"] if c in rprod]
        st.dataframe(rprod[cq_], width="stretch", hide_index=True)
        st.caption("Seleção por palavras-chave: racismo, racial, raça, negro/a, preto/a, indígena, quilombola, "
                   "étnico, afro, escravidão, povos/comunidades tradicionais, cigano.")
        st.download_button(f"Baixar seleção (projetos + produtos)",
                           pd.concat([rproj[cp_].assign(BASE="Projeto"), rprod[cq_].assign(BASE="Produto")])
                           .to_csv(index=False).encode("utf-8-sig"), "ods18_discriminacao_racial.csv", "text/csv")

import html
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Produtos Jurídicos", page_icon="⚖️", layout="wide")

DATA_FILE = Path(__file__).parent / "mock_produtos_juridicos.xlsx"

# Short column names used throughout the app
RENAME = {
    "ANO": "Ano",
    "SEMESTRE": "Semestre",
    "SUPERVISÃO": "Supervisão",
    "PÚBLICO-ALVO (Segmento)": "Segmento",
    "PÚBLICO ALVO (Interesse)": "Interesse",
    "PÚBLICO ALVO (Área)": "Área",
    "TRILHAS": "Trilha",
    "TEMA (NOME)": "Tema",
    "IMPACTO SOCIAL": "Impacto",
    "FORMATO": "Formato",
    "PRODUTOS": "Link",
}
IMPACT_ORDER = ["Local", "Regional", "Nacional", "Global / Internacional"]
FORMAT_ICON = {
    "Artigo Acadêmico": "📄",
    "Documentário": "🎞️",
    "E-book / Guia prático": "📖",
    "Infográfico Interativo": "📊",
    "Podcast": "🎙️",
    "Relatório de Pesquisa": "🗂️",
    "Webinar / Live": "💻",
}
# One calm blue family, plus a neutral, so the charts match the card chips
BLUE = "#1f5fae"
SEQ = ["#e8f1fc", "#b9d5f5", "#7fb0ea", "#3f84d6", "#1f5fae", "#12407a"]
CAT = ["#1f5fae", "#4f9bd9", "#8fc1ea", "#2a7f78", "#7ab8a7", "#c58a2b", "#e1b96b", "#8a8fa3", "#b9bdc9", "#5b4fa3"]

st.markdown(
    """
    <style>
      html, body, [class*="css"] { font-family: 'Inter', 'Segoe UI', system-ui, sans-serif; }
      .block-container { padding-top: 2rem; max-width: 1200px; }
      .stat-label { color:#5c6370; font-size:.9rem; margin-bottom:.1rem; }
      .stat-value { font-size:2.1rem; font-weight:600; line-height:1.1; color:#14181f; }
      .card { border:1px solid #dfe3ea; border-radius:14px; padding:16px 18px; height:100%;
              background:#fff; margin-bottom:14px; }
      .card-meta { color:#4a5160; font-size:.85rem; margin-bottom:8px; }
      .card-title { font-size:1.08rem; font-weight:600; color:#14181f; line-height:1.3; margin-bottom:4px; }
      .card-sub { color:#5c6370; font-size:.9rem; margin-bottom:10px; }
      .chip { display:inline-block; background:#d6e6fa; color:#174a8b; border-radius:7px;
              padding:2px 10px; font-size:.8rem; margin:0 6px 6px 0; }
      .chip.alt { background:#e3f1ee; color:#1d5f58; }
      .card a { color:#1f3fbf; font-size:.92rem; }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data
def load(path_or_buffer) -> pd.DataFrame:
    df = pd.read_excel(path_or_buffer).rename(columns=RENAME)
    for c in ["Ano", "Semestre"]:
        df[c] = df[c].astype(int)
    df["Período"] = df["Ano"].astype(str) + "." + df["Semestre"].astype(str)
    return df


if DATA_FILE.exists():
    df = load(DATA_FILE)
else:
    up = st.file_uploader("Envie a planilha de produtos jurídicos (.xlsx)", type="xlsx")
    if not up:
        st.stop()
    df = load(up)

# ---------------------------------------------------------------- filters
with st.sidebar:
    st.header("Filtros")
    q = st.text_input("Busca", placeholder="Tema, supervisão ou palavra-chave")
    f_trilha = st.multiselect("Trilha", sorted(df["Trilha"].unique()))
    f_formato = st.multiselect("Formato", sorted(df["Formato"].unique()))
    f_ano = st.multiselect("Ano", sorted(df["Ano"].unique()))
    f_seg = st.multiselect("Segmento", sorted(df["Segmento"].unique()))
    f_imp = st.multiselect("Impacto social", [i for i in IMPACT_ORDER if i in set(df["Impacto"])])

view = df.copy()
if q:
    blob = view.drop(columns=["Link"]).astype(str).agg(" ".join, axis=1).str.lower()
    view = view[blob.str.contains(q.lower(), regex=False)]
for col, sel in [("Trilha", f_trilha), ("Formato", f_formato), ("Ano", f_ano), ("Segmento", f_seg), ("Impacto", f_imp)]:
    if sel:
        view = view[view[col].isin(sel)]

# ---------------------------------------------------------------- header stats
st.title("Produtos Jurídicos")
c = st.columns(4)
stats = [
    ("Total de produtos", len(view)),
    ("Trilhas", view["Trilha"].nunique()),
    ("Formatos", view["Formato"].nunique()),
    ("Anos cobertos", view["Ano"].nunique()),
]
for col, (label, value) in zip(c, stats):
    col.markdown(f'<div class="stat-label">{label}</div><div class="stat-value">{value}</div>', unsafe_allow_html=True)

st.write("")
if view.empty:
    st.info("Nenhum produto encontrado com esses filtros. Remova algum filtro para ver resultados.")
    st.stop()

tab_cat, tab_quant, tab_qual = st.tabs(["Catálogo", "Visão quantitativa", "Visão qualitativa"])

# ---------------------------------------------------------------- catalog
with tab_cat:
    sort_by = st.selectbox("Ordenar por", ["Ano (mais recente)", "Tema (A–Z)", "Trilha"], label_visibility="collapsed")
    cat = view.copy()
    if sort_by.startswith("Ano"):
        cat = cat.sort_values(["Ano", "Semestre"], ascending=False)
    elif sort_by.startswith("Tema"):
        cat = cat.sort_values("Tema")
    else:
        cat = cat.sort_values("Trilha")

    per_row = 3
    rows = [cat.iloc[i : i + per_row] for i in range(0, len(cat), per_row)]
    for chunk in rows:
        cols = st.columns(per_row)
        for col, (_, r) in zip(cols, chunk.iterrows()):
            icon = FORMAT_ICON.get(r["Formato"], "📁")
            col.markdown(
                f"""
                <div class="card">
                  <div class="card-meta">{icon} {html.escape(r['Formato'])} · {r['Período']}</div>
                  <div class="card-title">{html.escape(r['Tema'])}</div>
                  <div class="card-sub">Sup. {html.escape(r['Supervisão'])}</div>
                  <span class="chip">{html.escape(r['Trilha'].title())}</span>
                  <span class="chip alt">{html.escape(r['Impacto'])}</span><br>
                  <a href="{html.escape(r['Link'])}" target="_blank">Ver produto ↗</a>
                </div>
                """,
                unsafe_allow_html=True,
            )


def style(fig, h=380):
    fig.update_layout(
        height=h, margin=dict(l=10, r=10, t=40, b=10),
        font=dict(family="Inter, Segoe UI, sans-serif", size=13),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        legend_title_text="",
    )
    return fig


def count_bar(frame, col, title, order=None, horizontal=True):
    s = frame[col].value_counts()
    if order:
        s = s.reindex([o for o in order if o in s.index])
    else:
        s = s.sort_values()
    d = s.reset_index()
    d.columns = [col, "Produtos"]
    fig = px.bar(d, x="Produtos" if horizontal else col, y=col if horizontal else "Produtos",
                 orientation="h" if horizontal else "v", text="Produtos", title=title)
    fig.update_traces(marker_color=BLUE, textposition="outside", cliponaxis=False)
    fig.update_yaxes(title=None) if horizontal else fig.update_xaxes(title=None)
    return style(fig)


# ---------------------------------------------------------------- quantitative
with tab_quant:
    a, b = st.columns(2)
    per = view.groupby(["Período", "Formato"]).size().reset_index(name="Produtos")
    fig = px.bar(per, x="Período", y="Produtos", color="Formato", title="Produtos por semestre e formato",
                 color_discrete_sequence=CAT)
    a.plotly_chart(style(fig), width="stretch")
    b.plotly_chart(count_bar(view, "Trilha", "Produtos por trilha"), width="stretch")

    a, b = st.columns(2)
    a.plotly_chart(count_bar(view, "Supervisão", "Produtos por supervisão"), width="stretch")
    imp = view["Impacto"].value_counts().reindex([i for i in IMPACT_ORDER if i in set(view["Impacto"])]).reset_index()
    imp.columns = ["Impacto", "Produtos"]
    fig = px.pie(imp, names="Impacto", values="Produtos", hole=0.55, title="Alcance do impacto social",
                 color_discrete_sequence=SEQ[2:] + [SEQ[1]])
    fig.update_traces(textinfo="label+percent", sort=False)
    fig.update_layout(showlegend=False)
    b.plotly_chart(style(fig), width="stretch")

    a, b = st.columns(2)
    a.plotly_chart(count_bar(view, "Formato", "Produtos por formato"), width="stretch")
    a2 = view["Segmento"].value_counts().sort_values().reset_index()
    a2.columns = ["Segmento", "Produtos"]
    fig = px.bar(a2, x="Produtos", y="Segmento", orientation="h", text="Produtos", title="Produtos por segmento de público")
    fig.update_traces(marker_color="#2a7f78", textposition="outside", cliponaxis=False)
    fig.update_yaxes(title=None)
    b.plotly_chart(style(fig), width="stretch")

# ---------------------------------------------------------------- qualitative
with tab_qual:
    st.caption("Como os produtos se combinam: quem eles atendem, em que formato e com qual abordagem.")

    # Sankey: Segmento -> Trilha -> Formato
    st.subheader("Do público ao formato")
    path = ["Segmento", "Trilha", "Formato"]
    labels = [f"{p}|{v}" for p in path for v in sorted(view[p].unique())]
    idx = {l: i for i, l in enumerate(labels)}
    src, tgt, val = [], [], []
    for p1, p2 in zip(path[:-1], path[1:]):
        g = view.groupby([p1, p2]).size().reset_index(name="n")
        for _, r in g.iterrows():
            src.append(idx[f"{p1}|{r[p1]}"]); tgt.append(idx[f"{p2}|{r[p2]}"]); val.append(r["n"])
    node_colors = [CAT[["Segmento", "Trilha", "Formato"].index(l.split("|")[0]) * 3 % len(CAT)] for l in labels]
    fig = go.Figure(go.Sankey(
        node=dict(label=[l.split("|")[1] for l in labels], color=node_colors, pad=14, thickness=14),
        link=dict(source=src, target=tgt, value=val, color="rgba(31,95,174,.18)"),
    ))
    st.plotly_chart(style(fig, 520), width="stretch")

    a, b = st.columns(2)
    # Heatmap Trilha x Formato
    ct = pd.crosstab(view["Trilha"], view["Formato"])
    fig = px.imshow(ct, text_auto=True, aspect="auto", color_continuous_scale=SEQ,
                    title="Que formato cada trilha usa")
    fig.update_layout(coloraxis_showscale=False); fig.update_xaxes(title=None, tickangle=-35); fig.update_yaxes(title=None)
    a.plotly_chart(style(fig, 420), width="stretch")

    # Heatmap Segmento x Interesse
    ct2 = pd.crosstab(view["Segmento"], view["Interesse"])
    fig = px.imshow(ct2, text_auto=True, aspect="auto", color_continuous_scale=SEQ,
                    title="Segmento atendido × interesse temático")
    fig.update_layout(coloraxis_showscale=False); fig.update_xaxes(title=None, tickangle=-35); fig.update_yaxes(title=None)
    b.plotly_chart(style(fig, 420), width="stretch")

    # Treemap Trilha > Tema
    st.subheader("Temas dentro de cada trilha")
    fig = px.treemap(view, path=[px.Constant("Todas as trilhas"), "Trilha", "Tema"], color="Trilha",
                     color_discrete_sequence=CAT)
    fig.update_traces(root_color="rgba(0,0,0,0)")
    st.plotly_chart(style(fig, 460), width="stretch")

    a, b = st.columns(2)
    # Impacto x Área do público
    ct3 = pd.crosstab(view["Área"], view["Impacto"]).reindex(columns=[i for i in IMPACT_ORDER if i in set(view["Impacto"])])
    fig = px.bar(ct3.reset_index().melt(id_vars="Área", var_name="Impacto", value_name="Produtos"),
                 x="Produtos", y="Área", color="Impacto", orientation="h", title="Alcance do impacto por área de atuação",
                 color_discrete_sequence=SEQ[2:] + [SEQ[1]])
    fig.update_yaxes(title=None)
    a.plotly_chart(style(fig, 400), width="stretch")

    # Sunburst Supervisão > Trilha
    fig = px.sunburst(view, path=["Supervisão", "Trilha"], title="Onde cada supervisão atua",
                      color_discrete_sequence=CAT)
    b.plotly_chart(style(fig, 400), width="stretch")

    # Automatic readout
    st.subheader("Leituras rápidas")
    top_pair = view.groupby(["Trilha", "Formato"]).size().sort_values(ascending=False).head(1)
    top_seg = view.groupby(["Segmento", "Interesse"]).size().sort_values(ascending=False).head(1)
    top_theme = view["Tema"].value_counts().head(1)
    (t, f), n1 = next(iter(top_pair.items()))
    (s, i), n2 = next(iter(top_seg.items()))
    st.markdown(
        f"- **Combinação mais comum de trilha e formato:** {t.title()} em {f} ({n1} produtos).\n"
        f"- **Pareamento mais frequente de público e interesse:** {s} com {i} ({n2} produtos).\n"
        f"- **Tema mais recorrente:** {top_theme.index[0]} ({top_theme.iloc[0]} produtos).\n"
        f"- **Trilha com maior variedade de formatos:** "
        f"{view.groupby('Trilha')['Formato'].nunique().idxmax().title()} "
        f"({view.groupby('Trilha')['Formato'].nunique().max()} formatos diferentes)."
    )

    with st.expander("Ver tabela de dados"):
        st.dataframe(view.drop(columns=["Período"]), width="stretch", hide_index=True,
                     column_config={"Link": st.column_config.LinkColumn("Produto", display_text="Abrir")})

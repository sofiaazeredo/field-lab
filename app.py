import os
import glob
import pandas as pd
import streamlit as st

try:
    import altair as alt
    HAS_ALTAIR = True
except ImportError:
    HAS_ALTAIR = False

# ==============================================================================
# 1. PAGE CONFIGURATION
# ==============================================================================
st.set_page_config(
    page_title="Field LAB | FGV Direito Rio",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Subtle institutional styling
st.markdown(
    """
    <style>
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }
    .hero-box {
        background: linear-gradient(135deg, #0f2744 0%, #1d4e89 100%);
        color: #ffffff;
        padding: 1.75rem 2rem;
        border-radius: 12px;
        margin-bottom: 1.5rem;
    }
    .hero-box h1 {
        color: #ffffff;
        margin-bottom: 0.4rem;
        font-size: 1.9rem;
    }
    .hero-box p {
        color: #e6eef8;
        margin-bottom: 0;
        font-size: 1.02rem;
        line-height: 1.5;
    }
    .pillar-card {
        background-color: #f8fafc;
        border-left: 4px solid #1d4e89;
        padding: 1rem 1.2rem;
        border-radius: 8px;
        height: 100%;
    }
    .pillar-card h4 {
        margin-top: 0;
        color: #0f2744;
        font-size: 1.05rem;
    }
    .pillar-card p {
        margin-bottom: 0;
        color: #334155;
        font-size: 0.93rem;
        line-height: 1.45;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 2. DATA LOADING HELPER
# ==============================================================================
@st.cache_data
def load_projects_data() -> pd.DataFrame:
    """
    Loads the Field Project / Field LAB dataset from common local paths.
    Update `preferred_files` if your dataset uses a specific filename.
    """
    preferred_files = [
        "projetos.csv",
        "projetos.xlsx",
        "field_project.csv",
        "field_project.xlsx",
        "field_lab.csv",
        "field_lab.xlsx",
        "data/projetos.csv",
        "data/projetos.xlsx",
    ]
    candidates = preferred_files + glob.glob("*.csv") + glob.glob("*.xlsx") + glob.glob("data/*.csv") + glob.glob("data/*.xlsx")

    for path in candidates:
        if os.path.exists(path):
            try:
                if path.endswith(".csv"):
                    # Try standard UTF-8 first, fallback to latin1 / semicolon separator
                    try:
                        df = pd.read_csv(path)
                        if df.shape[1] == 1:
                            df = pd.read_csv(path, sep=";")
                    except UnicodeDecodeError:
                        df = pd.read_csv(path, encoding="latin1", sep=None, engine="python")
                else:
                    df = pd.read_excel(path)
                df.columns = [str(c).strip() for c in df.columns]
                return df
            except Exception:
                continue

    return pd.DataFrame()


df = load_projects_data()


def find_col(dataframe: pd.DataFrame, keywords: list[str]) -> str | None:
    """Finds the first column matching any of the given case-insensitive keywords."""
    if dataframe.empty:
        return None
    for kw in keywords:
        for col in dataframe.columns:
            if kw.lower() in col.lower():
                return col
    return None


# Identify common dataset columns dynamically
col_titulo = find_col(df, ["título", "titulo", "projeto", "nome"])
col_periodo = find_col(df, ["período", "periodo", "semestre", "ano"])
col_tema = find_col(df, ["tema", "área", "area", "eixo"])
col_trilha = find_col(df, ["trilha"])
col_publico = find_col(df, ["público", "publico"])
col_alcance = find_col(df, ["alcance", "territorial", "território", "territorio", "local"])
col_supervisao = find_col(df, ["supervisão", "supervisao", "orientador", "docente", "professor"])
col_discente = find_col(df, ["discente", "aluno", "estudante", "participação", "participacao"])
col_produto = find_col(df, ["produto", "forma", "entregável", "entregavel"])
col_ods = find_col(df, ["ods"])
col_impacto = find_col(df, ["impacto"])


# ==============================================================================
# 3. GLOBAL HEADER
# ==============================================================================
st.markdown(
    """
    <div class="hero-box">
        <h1>A Extensão na FGV Direito Rio — Field Project & Field LAB</h1>
        <p>
            Educação experiencial voltada a questões complexas para desenvolver habilidades críticas,
            autonomia intelectual e compromisso ético na relação entre o Direito e a sociedade.
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 4. MAIN NAVIGATION TABS (HISTORY IS THE FIRST THING USERS SEE)
# ==============================================================================
tab_historia, tab_catalogo, tab_analises = st.tabs(
    [
        "1. História e Evolução",
        "2. Catálogo de Projetos",
        "3. Indicadores e Análises",
    ]
)


# ==============================================================================
# TAB 1: HISTÓRIA E EVOLUÇÃO (DEFAULT LANDING VIEW)
# ==============================================================================
with tab_historia:
    # --------------------------------------------------------------------------
    # PART A: O CICLO DE 8 ANOS DO FIELD PROJECT (2019 – 2026)
    # --------------------------------------------------------------------------
    st.header("Parte I — Ciclo de 8 Anos do Field Project (2019–2026)")
    st.markdown(
        """
        Entre **2019 e 2026**, o programa **Field Project** consolidou a extensão universitária na
        **FGV Direito Rio** como um laboratório de aprendizagem prática e transformação social. Ao longo
        de oito anos (16 semestres letivos), estudantes atuaram diretamente sobre problemas jurídicos e
        sociais reais, articulando dimensões técnicas, políticas e econômicas à reflexão ética e à tomada
        de decisão.
        """
    )

    # Top-level metrics for the 8-year cycle
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Período Histórico", "2019 – 2026", "8 anos de extensão")
    m2.metric("Ciclos Semestrais", "16 Semestres", "2019.1 a 2026.2")
    m3.metric(
        "Projetos Registrados",
        f"{len(df)}" if not df.empty else "Base Histórica",
        "Catalogados no painel",
    )
    m4.metric("Formato de Exposição", "Físico → Digital", "Exposição física até 2026.1")

    st.subheader("Evolução ao Longo do Ciclo de 8 Anos (2019–2026)")

    # Build chart data from actual dataset if available, otherwise use the 2019-2026 institutional timeline
    chart_rendered = False
    if not df.empty and col_periodo:
        temp_period = (
            df[col_periodo]
            .dropna()
            .astype(str)
            .str.extract(r"(2019|2020|2021|2022|2023|2024|2025|2026)")[0]
            .dropna()
        )
        if not temp_period.empty:
            yearly_counts = (
                temp_period.value_counts()
                .reindex(["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026"], fill_value=0)
                .reset_index()
            )
            yearly_counts.columns = ["Ano", "Projetos"]
            yearly_counts["Fase"] = yearly_counts["Ano"].apply(
                lambda y: "Consolidação Inicial (2019–2022)" if int(y) <= 2022 else "Expansão & Transição Digital (2023–2026)"
            )

            if HAS_ALTAIR:
                bar_8y = (
                    alt.Chart(yearly_counts)
                    .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
                    .encode(
                        x=alt.X("Ano:O", title="Ano do Ciclo Field Project (2019–2026)", axis=alt.Axis(labelAngle=0)),
                        y=alt.Y("Projetos:Q", title="Quantidade de Projetos Registrados"),
                        color=alt.Color(
                            "Fase:N",
                            scale=alt.Scale(
                                domain=["Consolidação Inicial (2019–2022)", "Expansão & Transição Digital (2023–2026)"],
                                range=["#4a7c59", "#1d4e89"],
                            ),
                            legend=alt.Legend(title="Etapa do Ciclo", orient="bottom"),
                        ),
                        tooltip=["Ano", "Fase", "Projetos"],
                    )
                    .properties(height=300)
                )
                st.altair_chart(bar_8y, use_container_width=True)
            else:
                st.bar_chart(yearly_counts.set_index("Ano")["Projetos"])
            chart_rendered = True

    if not chart_rendered:
        # Clean structural representation of the 8-year cycle (16 semesters) when no year column is loaded
        timeline_8y = pd.DataFrame(
            {
                "Ano": ["2019", "2020", "2021", "2022", "2023", "2024", "2025", "2026"],
                "Semestres": [2, 2, 2, 2, 2, 2, 2, 2],
                "Marco": [
                    "Início do Field Project (2019.1–2019.2)",
                    "Adaptação remota e questões emergentes",
                    "Consolidação metodológica e parcerias",
                    "Expansão de trilhas e alcance territorial",
                    "Fortalecimento das exposições semestrais",
                    "Articulação com ODS e impacto social",
                    "Preparação institucional para o Field LAB",
                    "Última exposição física (2026.1) e encerramento do ciclo de 8 anos",
                ],
            }
        )
        if HAS_ALTAIR:
            bar_fallback = (
                alt.Chart(timeline_8y)
                .mark_bar(color="#1d4e89", cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
                .encode(
                    x=alt.X("Ano:O", title="Ano (Ciclo 2019–2026)", axis=alt.Axis(labelAngle=0)),
                    y=alt.Y("Semestres:Q", title="Edições Semestrais Realizadas", scale=alt.Scale(domain=[0, 2.5])),
                    tooltip=["Ano", "Semestres", "Marco"],
                )
                .properties(height=260)
            )
            st.altair_chart(bar_fallback, use_container_width=True)
        else:
            st.bar_chart(timeline_8y.set_index("Ano")["Semestres"])

    with st.expander("Ver marcos históricos do ciclo 2019–2026", expanded=False):
        st.markdown(
            """
            * **2019 — Criação do Programa Field Project:** Estruturação da extensão na FGV Direito Rio com foco em imersão prática, diagnóstico de problemas reais e protagonismo discente.
            * **2019–2025 — Maturação Metodológica e Mostras Semestrais:** Desenvolvimento contínuo de produtos aplicados (relatórios, cartilhas, diagnósticos, propostas normativas e ferramentas), apresentados à comunidade acadêmica no semestre seguinte à execução.
            * **Até 2026.1 — Exposições Físicas:** Realização das mostras presenciais de pôsteres e produtos, encerrando o formato exclusivamente físico em 2026.1 para dar lugar à vitrine digital integrada.
            * **2026.2 — Fechamento do Ciclo de 8 Anos:** Sistematização da memória institucional de 2019–2026 e transição estrutural para o novo ciclo **Field LAB**.
            """
        )

    st.divider()

    # --------------------------------------------------------------------------
    # PART B: ATIVIDADES ATUAIS E NOVO CICLO — FIELD LAB (2027+)
    # --------------------------------------------------------------------------
    st.header("Parte II — Atividades Atuais e Novo Ciclo: Field LAB (2027+)")
    st.markdown(
        """
        A partir da experiência acumulada nos 8 anos de Field Project, o **Field LAB** inaugura um novo
        ciclo institucional que amplia a extensão para além da sala de aula, conectando estudantes,
        docentes, egresso (*Alumni*), instituições públicas, setor privado e sociedade civil em **6 eixos
        de atuação**.
        """
    )

    # 3 Core Pedagogical Pillars
    p1, p2, p3 = st.columns(3)
    with p1:
        st.markdown(
            """
            <div class="pillar-card">
                <h4>Experiência com Propósito</h4>
                <p>Atuação orientada para gerar impacto concreto na vida das pessoas e reduzir barreiras de acesso à justiça.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with p2:
        st.markdown(
            """
            <div class="pillar-card">
                <h4>Transformação de Princípios em Prática</h4>
                <p>Articulação entre dimensões políticas, econômicas e técnicas atreladas à reflexão ética e à tomada de decisões.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with p3:
        st.markdown(
            """
            <div class="pillar-card">
                <h4>Rede Alumni & Mentoria</h4>
                <p>Diálogo permanente entre egresso (<em>como estamos no cenário jurídico?</em>) e mentoria (<em>como queremos e devemos estar?</em>).</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("Os 6 Eixos Estruturantes do Field LAB")

    eixos_df = pd.DataFrame(
        [
            {
                "Eixo": "1. Apresentação de Resultados",
                "Objetivo": "Expor produtos, relatórios de atividades e pôsteres à comunidade acadêmica, com votação dinâmica dos 3 projetos de maior destaque.",
                "Periodicidade": "Semestral (semestre posterior aos projetos)",
                "Formato": "Digital (exposição física até 2026.1)",
            },
            {
                "Eixo": "2. Circuito de Inovação Social",
                "Objetivo": "Captar e implementar soluções em duplas/trios para desafios ligados aos ODS (1, 2, 6, 7, 11, 13, 14 e 15), com webinars, mentoria, banca julgadora e premiação.",
                "Periodicidade": "Anual (implementação no semestre seguinte)",
                "Formato": "Híbrido (Webinars + Imersão e Mentoria)",
            },
            {
                "Eixo": "3. Diálogo com o Espaço do Direito",
                "Objetivo": "Compreender demandas de formação e perfil profissional por meio de rodas de conversa e webinars com setores público, privado, 3º setor e sociedade civil.",
                "Periodicidade": "Semestral",
                "Formato": "Presencial (Hall do 8º andar) ou Digital",
            },
            {
                "Eixo": "4. Observatório de Questões Sociais",
                "Objetivo": "Pesquisar fenômenos sociojurídicos, mapear demandas, produzir análises aplicadas e construir uma biblioteca de estudos de caso para o Direito.",
                "Periodicidade": "Permanente (via edital de fomento à pesquisa)",
                "Formato": "Presencial",
            },
            {
                "Eixo": "5. Mostra de Impacto Jurídico e Social",
                "Objetivo": "Apresentar publicamente os resultados acumulados a cada dois anos do Field LAB e refletir sobre limites e potencialidades da atuação jurídica.",
                "Periodicidade": "A cada 2 anos",
                "Formato": "Presencial",
            },
            {
                "Eixo": "6. Programa de Residência em Extensão",
                "Objetivo": "Receber gestores, acadêmicos e profissionais externos em imersão de 4 meses e cursos de formação para referenciar práticas extensionistas no Direito.",
                "Periodicidade": "A partir do 2º ano do Field LAB",
                "Formato": "Presencial (imersão de 4 meses)",
            },
        ]
    )
    st.dataframe(eixos_df, use_container_width=True, hide_index=True)

    st.divider()

    # --------------------------------------------------------------------------
    # PART C: GUIA DE DADOS, GRÁFICOS E NAVEGAÇÃO DO PAINEL
    # --------------------------------------------------------------------------
    st.header("Parte III — Guia de Leitura: Colunas, Gráficos e Navegação")
    st.markdown(
        "Utilize as referências abaixo para interpretar os registros históricos, ler os gráficos e navegar entre as abas deste painel."
    )

    guide_tab1, guide_tab2, guide_tab3 = st.tabs(
        [
            "🧭 Como Navegar no App",
            "📊 O que os Gráficos Significam",
            "🗂️ Definição das Colunas dos Dados",
        ]
    )

    with guide_tab1:
        st.markdown(
            """
            * **Aba 1 — História e Evolução (página inicial):** Apresenta a linha do tempo do ciclo de 8 anos do *Field Project* (2019–2026), a estrutura atual do *Field LAB* (6 eixos) e este guia metodológico.
            * **Aba 2 — Catálogo de Projetos:** Permite pesquisar projetos por palavra-chave e filtrar por período/ano, tema, trilha de formação, supervisão ou ODS. Cada registro exibe os produtos gerados (relatório de atividades, pôster e entregáveis aplicados).
            * **Aba 3 — Indicadores e Análises:** Consolida a distribuição quantitativa dos projetos por ano/semestre, áreas temáticas, trilhas de formação, alcance territorial e alinhamento aos Objetivos de Desenvolvimento Sustentável (ODS).
            * **Barra Lateral (Filtros Globais):** Quando disponível nas abas de dados, os filtros aplicados atualizam simultaneamente a tabela de projetos e os gráficos analíticos.
            """
        )

    with guide_tab2:
        st.markdown(
            """
            * **Gráfico de Evolução do Ciclo de 8 Anos (Aba 1):** Mostra a distribuição anual dos projetos desenvolvidos entre **2019 e 2026**, destacando a passagem da fase de consolidação inicial (2019–2022) para a fase de expansão e transição digital (2023–2026).
            * **Distribuição por Tema e Trilha de Formação (Aba 3):** Indica quais áreas do Direito e quais percursos formativos concentraram maior volume de iniciativas extensionistas.
            * **Alinhamento aos ODS (Aba 3):** Mapeia a frequência com que os projetos dialogam com os Objetivos de Desenvolvimento Sustentável da ONU (com destaque para os ODS 1, 2, 6, 7, 11, 13, 14 e 15 trabalhados no Circuito de Inovação Social).
            * **Alcance Territorial e Público-Alvo (Aba 3):** Evidencia a capilaridade geográfica (local, estadual, nacional) e os grupos sociais beneficiados pelas entregas dos estudantes.
            """
        )

    with guide_tab3:
        col_defs = pd.DataFrame(
            [
                {"Coluna / Campo": "Título do Projeto", "Definição": "Nome oficial do projeto de extensão desenvolvido pelos estudantes sob supervisão docente."},
                {"Coluna / Campo": "Período / Semestre", "Definição": "Semestre e ano letivo de execução do projeto dentro do ciclo histórico (ex.: 2019.1 a 2026.2)."},
                {"Coluna / Campo": "Supervisão", "Definição": "Docente ou pesquisador(a) responsável pela orientação acadêmica e metodológica da equipe."},
                {"Coluna / Campo": "Participação Discente", "Definição": "Nome completo dos estudantes integrantes e respectivo período/turma na graduação."},
                {"Coluna / Campo": "Tema", "Definição": "Eixo jurídico ou problema sociojurídico central investigado pelo projeto."},
                {"Coluna / Campo": "Trilha de Formação", "Definição": "Percurso formativo ou linha curricular da FGV Direito Rio à qual o projeto está vinculado."},
                {"Coluna / Campo": "Público-Alvo", "Definição": "Comunidade, grupo social, instituição pública ou setor beneficiado diretamente pela iniciativa."},
                {"Coluna / Campo": "Alcance Territorial", "Definição": "Escala geográfica de atuação ou impacto do projeto (comunitário, municipal, estadual ou nacional)."},
                {"Coluna / Campo": "Produto(s) e Forma do Produto", "Definição": "Entregáveis concretos produzidos (ex.: relatório de atividades, pôster, cartilha, diagnóstico, parecer, plataforma ou proposta normativa)."},
                {"Coluna / Campo": "Impacto Social", "Definição": "Síntese dos resultados práticos alcançados e da contribuição para redução de barreiras de acesso à justiça."},
                {"Coluna / Campo": "ODS", "Definição": "Objetivos de Desenvolvimento Sustentável da Agenda 2030 da ONU relacionados ao escopo do projeto."},
            ]
        )
        st.dataframe(col_defs, use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 2: CATÁLOGO DE PROJETOS
# ==============================================================================
with tab_catalogo:
    st.header("Catálogo de Projetos — Field Project & Field LAB")

    if df.empty:
        st.info(
            "Nenhum arquivo de base de projetos (`projetos.csv` ou `projetos.xlsx`) foi encontrado no diretório atual. "
            "Adicione a planilha na pasta do app para habilitar a busca e os filtros interativos."
        )
    else:
        f1, f2, f3 = st.columns([2, 1, 1])
        search_term = f1.text_input("Buscar por palavra-chave (título, resumo, produto, supervisão)")

        filtered_df = df.copy()

        if col_periodo:
            periodos = ["Todos"] + sorted(filtered_df[col_periodo].dropna().astype(str).unique().tolist())
            sel_periodo = f2.selectbox("Período / Ano", periodos)
            if sel_periodo != "Todos":
                filtered_df = filtered_df[filtered_df[col_periodo].astype(str) == sel_periodo]

        if col_tema:
            temas = ["Todos"] + sorted(filtered_df[col_tema].dropna().astype(str).unique().tolist())
            sel_tema = f3.selectbox("Tema", temas)
            if sel_tema != "Todos":
                filtered_df = filtered_df[filtered_df[col_tema].astype(str) == sel_tema]

        if search_term:
            mask = filtered_df.apply(
                lambda row: row.astype(str).str.contains(search_term, case=False, na=False).any(),
                axis=1,
            )
            filtered_df = filtered_df[mask]

        st.caption(f"Exibindo **{len(filtered_df)}** de **{len(df)}** projetos registrados.")
        st.dataframe(filtered_df, use_container_width=True, hide_index=True)


# ==============================================================================
# TAB 3: INDICADORES E ANÁLISES
# ==============================================================================
with tab_analises:
    st.header("Indicadores e Análises do Acervo")

    if df.empty:
        st.info(
            "Carregue a base de projetos (`projetos.csv` ou `projetos.xlsx`) no diretório da aplicação "
            "para visualizar os gráficos de distribuição por tema, trilha, alcance territorial e ODS."
        )
    else:
        c1, c2 = st.columns(2)

        with c1:
            if col_tema:
                st.subheader("Projetos por Tema")
                tema_counts = df[col_tema].dropna().astype(str).value_counts().head(12).reset_index()
                tema_counts.columns = ["Tema", "Quantidade"]
                if HAS_ALTAIR:
                    chart_tema = (
                        alt.Chart(tema_counts)
                        .mark_bar(color="#1d4e89", cornerRadiusTopRight=4, cornerRadiusBottomRight=4)
                        .encode(
                            y=alt.Y("Tema:N", sort="-x", title=None),
                            x=alt.X("Quantidade:Q", title="Nº de Projetos"),
                            tooltip=["Tema", "Quantidade"],
                        )
                        .properties(height=340)
                    )
                    st.altair_chart(chart_tema, use_container_width=True)
                else:
                    st.bar_chart(tema_counts.set_index("Tema")["Quantidade"])
            else:
                st.info("Coluna de Tema não identificada na planilha.")

        with c2:
            target_col = col_trilha or col_alcance or col_ods
            target_label = (
                "Projetos por Trilha de Formação"
                if col_trilha
                else ("Projetos por Alcance Territorial" if col_alcance else "Projetos por ODS")
            )
            if target_col:
                st.subheader(target_label)
                sec_counts = df[target_col].dropna().astype(str).value_counts().head(12).reset_index()
                sec_counts.columns = ["Categoria", "Quantidade"]
                if HAS_ALTAIR:
                    chart_sec = (
                        alt.Chart(sec_counts)
                        .mark_bar(color="#4a7c59", cornerRadiusTopRight=4, cornerRadiusBottomRight=4)
                        .encode(
                            y=alt.Y("Categoria:N", sort="-x", title=None),
                            x=alt.X("Quantidade:Q", title="Nº de Projetos"),
                            tooltip=["Categoria", "Quantidade"],
                        )
                        .properties(height=340)
                    )
                    st.altair_chart(chart_sec, use_container_width=True)
                else:
                    st.bar_chart(sec_counts.set_index("Categoria")["Quantidade"])
            else:
                st.info("Colunas complementares (Trilha, Alcance ou ODS) não identificadas na planilha.")

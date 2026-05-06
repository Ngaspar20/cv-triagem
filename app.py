# =============================================================================
# Ferramenta de Triagem de CVs - MVP
# Desenvolvido com Streamlit | Pontuação por palavras-chave | Interface para RH
# =============================================================================
# Executar com:  python -m streamlit run app.py
# =============================================================================

import io
import re
import streamlit as st
import pandas as pd
import pdfplumber
import docx
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ── Configuração da página ────────────────────────────────────────────────────
st.set_page_config(
    page_title="Triagem de CVs",
    page_icon="📋",
    layout="wide",
)

# =============================================================================
# FUNÇÕES AUXILIARES
# =============================================================================

def extract_text_from_pdf(file) -> str:
    """Extrai todo o texto de um ficheiro PDF carregado usando pdfplumber."""
    text = ""
    try:
        with pdfplumber.open(file) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception as e:
        st.warning(f"Não foi possível ler o PDF: {e}")
    return text


def extract_text_from_docx(file) -> str:
    """Extrai todo o texto de um ficheiro Word (.docx) usando python-docx."""
    text = ""
    try:
        doc = docx.Document(file)
        for paragraph in doc.paragraphs:
            text += paragraph.text + "\n"
        # Extrai também o texto de tabelas dentro do documento Word
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    text += cell.text + " "
            text += "\n"
    except Exception as e:
        st.warning(f"Não foi possível ler o ficheiro Word: {e}")
    return text


def extract_text(uploaded_file) -> str:
    """Encaminha o ficheiro para o extractor correcto com base na extensão."""
    name = uploaded_file.name.lower()
    if name.endswith(".pdf"):
        return extract_text_from_pdf(uploaded_file)
    elif name.endswith(".docx"):
        return extract_text_from_docx(uploaded_file)
    else:
        st.warning(f"Tipo de ficheiro não suportado: {uploaded_file.name}")
        return ""


# =============================================================================
# EXTRACÇÃO AUTOMÁTICA DE CRITÉRIOS A PARTIR DO ToR
# =============================================================================

# Vocabulário de palavras-chave que a ferramenta procura no texto do ToR.
# Organizado por categoria para facilitar a manutenção.
KEYWORD_VOCABULARY = {
    "Educação": [
        "licenciatura", "bachelor", "mestrado", "master", "doutoramento", "phd",
        "bacharelato", "pós-graduação", "diploma", "degree",
    ],
    "Experiência": [
        r"\d+\s*\+?\s*anos?\s+de\s+experi[eê]ncia",   # "5 anos de experiência"
        r"\d+\s*\+?\s*years?\s+(?:of\s+)?experience",  # "5 years experience"
        r"m[ií]nimo\s+de\s+\d+\s+anos?",               # "mínimo de 3 anos"
        r"at\s+least\s+\d+\s+years?",                  # "at least 3 years"
    ],
    "Competências técnicas": [
        "microsoft excel", "excel", "word", "powerpoint", "python", "r ", "sql",
        "spss", "stata", "power bi", "tableau", "kobo", "kobotoolbox", "odk",
        "commcare", "arcgis", "qgis", "autocad", "sap", "salesforce",
        "análise de dados", "data analysis", "visualização de dados",
        "base de dados", "database", "programação", "programming",
        "machine learning", "inteligência artificial",
    ],
    "Gestão": [
        "gestão de projectos", "project management", "gestão orçamental",
        "budget management", "gestão de equipa", "team management",
        "liderança", "leadership", "planeamento", "planning",
        "monitorização e avaliação", "monitoring and evaluation",
        "m&e", "log frame", "results framework", "teoria da mudança",
        "gestão de partes interessadas", "stakeholder management",
        "redação de relatórios", "report writing", "relatório",
        "proposta", "proposal",
    ],
    "Idiomas": [
        "inglês", "english", "francês", "french", "português", "portuguese",
        "espanhol", "spanish", "árabe", "arabic", "swahili", "mandarim",
        "alemão", "german", "italiano", "italian",
    ],
    "Sector": [
        "humanitário", "humanitarian", "desenvolvimento", "development",
        "ong", "ngo", "onu", "un ", "unicef", "oms", "who", "pnud", "undp",
        "usaid", "echo", "dfid", "banco mundial", "world bank",
        "saúde", "health", "nutrição", "nutrition", "wash", "educação",
        "protecção", "protection", "meios de vida", "livelihood",
        "refugiados", "refugees", "deslocados", "displaced",
    ],
    "Certificações": [
        "pmp", "prince2", "capm", "agile", "scrum", "iso", "cpa", "acca",
        "certificação", "certification", "certificado", "certificate",
    ],
}


def extract_criteria_from_tor(tor_text: str) -> list[str]:
    """
    Extrai automaticamente critérios de triagem a partir do texto do ToR.

    Estratégia (sem IA):
      1. Procura no texto padrões de experiência (ex: "5 anos de experiência").
      2. Varre o vocabulário de palavras-chave por categoria.
      3. Extrai linhas de marcadores que pareçam requisitos.
      4. Remove duplicados e devolve uma lista limpa.
    """
    tor_lower = tor_text.lower()
    found = []

    for category, keywords in KEYWORD_VOCABULARY.items():
        for kw in keywords:
            # As entradas que começam com \d são expressões regulares (padrões de experiência)
            if kw.startswith(r"\d") or kw.startswith(r"m") and "\\" in kw or kw.startswith(r"at"):
                # Tratar como regex
                matches = re.findall(kw, tor_lower)
                for m in matches:
                    cleaned = m.strip()
                    if cleaned and cleaned not in found:
                        found.append(cleaned)
            else:
                # Correspondência simples de substring
                if kw.lower() in tor_lower:
                    # Guardar na forma original (sem minúsculas forçadas para legibilidade)
                    display = kw.strip()
                    if display and display not in found:
                        found.append(display)

    # Extrair também linhas de marcadores do ToR que possam ser requisitos
    bullet_lines = re.findall(
        r"^[\s]*[-•\*·>]\s+(.{10,120})$",
        tor_text,
        flags=re.MULTILINE,
    )
    for line in bullet_lines:
        cleaned = line.strip()
        # Incluir apenas linhas que contenham palavras-chave relevantes
        relevance_words = [
            "experiência", "experience", "conhecimento", "knowledge",
            "competência", "skill", "licenciatura", "mestrado", "degree",
            "fluente", "fluent", "certificação", "certification",
            "anos", "years", "gestão", "management", "análise", "analysis",
        ]
        if any(w in cleaned.lower() for w in relevance_words):
            if cleaned not in found:
                found.append(cleaned)

    # Se não encontrar nada, devolver os critérios predefinidos
    if not found:
        return DEFAULT_CRITERIA.strip().split("\n")

    return found


# =============================================================================
# CRITÉRIOS PREDEFINIDOS (usados antes de qualquer ToR ser carregado)
# =============================================================================

DEFAULT_CRITERIA = """\
Licenciatura
Mestrado
gestão de projectos
análise de dados
Microsoft Excel
Python
SQL
Inglês
Francês
5 anos de experiência
gestão de partes interessadas
monitorização e avaliação
redação de relatórios
gestão orçamental
humanitário
ONG
ONU
certificação
PMP
PRINCE2
"""

# =============================================================================
# PONTUAÇÃO
# =============================================================================

def parse_criteria(criteria_text: str) -> list[str]:
    """
    Converte um bloco de texto com critérios numa lista de palavras-chave/frases.
    Cada linha não vazia torna-se um critério.
    Traços, marcadores ou asteriscos no início da linha são removidos.
    """
    lines = criteria_text.strip().split("\n")
    keywords = []
    for line in lines:
        clean = re.sub(r"^[\-\*\•\·\>\s]+", "", line).strip()
        if clean:
            keywords.append(clean.lower())
    return keywords


def score_cv(cv_text: str, keywords: list[str]) -> dict:
    """
    Pontua um CV em relação à lista de palavras-chave usando correspondência simples
    sem distinção entre maiúsculas e minúsculas.
    """
    cv_lower = cv_text.lower()
    matched = []
    missing = []

    for kw in keywords:
        if kw in cv_lower:
            matched.append(kw)
        else:
            missing.append(kw)

    total = len(keywords)
    score = (len(matched) / total * 100) if total > 0 else 0

    if score >= 70:
        recommendation = "✅ Forte correspondência"
    elif score >= 40:
        recommendation = "🟡 Correspondência moderada"
    else:
        recommendation = "❌ Fraca correspondência"

    return {
        "score": round(score, 1),
        "matched": matched,
        "missing": missing,
        "recommendation": recommendation,
    }


def build_results_dataframe(results: list[dict]) -> pd.DataFrame:
    """Converte a lista de resultados por CV num DataFrame pandas organizado."""
    rows = []
    for r in results:
        rows.append({
            "Ficheiro do Candidato": r["filename"],
            "Pontuação (%)": r["score"],
            "Palavras-chave Encontradas": ", ".join(r["matched"]) if r["matched"] else "—",
            "Palavras-chave em Falta": ", ".join(r["missing"]) if r["missing"] else "—",
            "Recomendação": r["recommendation"],
        })
    df = pd.DataFrame(rows)
    df = df.sort_values("Pontuação (%)", ascending=False).reset_index(drop=True)
    df.index += 1
    df.index.name = "Classificação"
    return df


def export_to_excel(df: pd.DataFrame) -> bytes:
    """
    Exporta o DataFrame de resultados para um ficheiro Excel formatado.
    Devolve o conteúdo do ficheiro em bytes para o Streamlit disponibilizar como download.
    """
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resultados da Triagem"

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    headers = ["Classificação"] + list(df.columns)
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align

    fill_light = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    for row_idx, (rank, row) in enumerate(df.iterrows(), start=2):
        fill = fill_light if row_idx % 2 == 0 else fill_white
        ws.cell(row=row_idx, column=1, value=rank).fill = fill
        for col_idx, value in enumerate(row, start=2):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.fill = fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    col_widths = [8, 30, 18, 40, 40, 20]
    for i, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[1].height = 30

    wb.save(output)
    return output.getvalue()


# =============================================================================
# SESSION STATE — inicializar antes de qualquer widget
# =============================================================================

if "criteria_text" not in st.session_state:
    st.session_state["criteria_text"] = DEFAULT_CRITERIA

if "last_tor_name" not in st.session_state:
    st.session_state["last_tor_name"] = None

if "tor_text" not in st.session_state:
    st.session_state["tor_text"] = ""

if "criteria_auto_filled" not in st.session_state:
    st.session_state["criteria_auto_filled"] = False

# =============================================================================
# LAYOUT DA APLICAÇÃO
# =============================================================================

st.title("📋 Ferramenta de Triagem de CVs")
st.caption("Carregue um Termos de Referência e vários CVs — obtenha uma lista classificada instantaneamente.")
st.divider()

# ── Separadores principais ────────────────────────────────────────────────────
tab_main, tab_how = st.tabs(["🔍 Triagem de CVs", "📖 Como funciona o Scoring"])

# ── Barra lateral: Critérios de Triagem ───────────────────────────────────────
with st.sidebar:
    st.header("⚙️ Critérios de Triagem")

    if st.session_state["criteria_auto_filled"]:
        st.success("✅ Critérios extraídos automaticamente do ToR. Pode editar abaixo.")
    else:
        st.markdown(
            "Edite as palavras-chave abaixo — uma por linha. "
            "Ou carregue um ToR para preencher automaticamente."
        )

    # O text_area usa session_state como fonte de verdade.
    # Qualquer edição manual é guardada automaticamente na session_state["criteria_text"].
    criteria_input = st.text_area(
        label="Palavras-chave / Critérios",
        value=st.session_state["criteria_text"],
        height=420,
        help="Uma palavra-chave ou frase por linha. Sem distinção entre maiúsculas e minúsculas.",
        key="criteria_widget",
    )

    # Botão para repor os critérios predefinidos
    if st.button("🔄 Repor critérios predefinidos", use_container_width=True):
        st.session_state["criteria_text"] = DEFAULT_CRITERIA
        st.session_state["criteria_auto_filled"] = False
        st.rerun()

    st.divider()
    st.markdown("**Limiares de pontuação**")
    st.markdown("- ✅ **Forte correspondência** ≥ 70 %")
    st.markdown("- 🟡 **Correspondência moderada** ≥ 40 %")
    st.markdown("- ❌ **Fraca correspondência** < 40 %")

# =============================================================================
# SEPARADOR 1 — FERRAMENTA DE TRIAGEM
# =============================================================================
with tab_main:

    # ── Zona de carregamento: duas colunas ────────────────────────────────────
    col_tor, col_cvs = st.columns([1, 1], gap="large")

    with col_tor:
        st.subheader("1️⃣  Termos de Referência / Descrição de Funções")
        tor_file = st.file_uploader(
            "Carregar ToR ou DF (PDF ou Word)",
            type=["pdf", "docx"],
            key="tor",
            help="Assim que o ficheiro for carregado, os critérios de triagem são preenchidos automaticamente.",
        )

        if tor_file:
            # Detectar se é um ficheiro novo (nome diferente do último carregado)
            if tor_file.name != st.session_state["last_tor_name"]:
                with st.spinner("A extrair critérios do ToR…"):
                    tor_text = extract_text(tor_file)

                if tor_text:
                    extracted = extract_criteria_from_tor(tor_text)
                    st.session_state["criteria_text"] = "\n".join(extracted)
                    st.session_state["last_tor_name"] = tor_file.name
                    st.session_state["tor_text"] = tor_text
                    st.session_state["criteria_auto_filled"] = True
                    st.rerun()
                else:
                    st.error("Não foi possível extrair texto deste ficheiro.")

            st.success(
                f"✅ Carregado: **{tor_file.name}** "
                f"({len(st.session_state['tor_text']):,} caracteres)"
            )
            with st.expander("Pré-visualizar texto extraído"):
                preview = st.session_state["tor_text"]
                st.text(preview[:2000] + ("…" if len(preview) > 2000 else ""))

    with col_cvs:
        st.subheader("2️⃣  CVs dos Candidatos")
        cv_files = st.file_uploader(
            "Carregar um ou mais CVs (PDF ou Word)",
            type=["pdf", "docx"],
            accept_multiple_files=True,
            key="cvs",
        )
        if cv_files:
            st.info(f"📄 {len(cv_files)} CV(s) prontos para triagem.")

    st.divider()

    # ── Botão principal ───────────────────────────────────────────────────────
    run_button = st.button(
        "🚀 Iniciar Triagem",
        type="primary",
        disabled=(len(cv_files) == 0) if cv_files else True,
        use_container_width=True,
    )

    if run_button and cv_files:

        active_criteria = criteria_input if criteria_input else st.session_state["criteria_text"]
        keywords = parse_criteria(active_criteria)

        if not keywords:
            st.error("Nenhum critério de triagem encontrado. Adicione pelo menos uma palavra-chave na barra lateral.")
            st.stop()

        st.info(f"A triar {len(cv_files)} CV(s) com base em **{len(keywords)} critérios**…")

        results = []
        progress_bar = st.progress(0)

        for i, cv_file in enumerate(cv_files):
            cv_text = extract_text(cv_file)
            if cv_text:
                result = score_cv(cv_text, keywords)
                result["filename"] = cv_file.name
                results.append(result)
            progress_bar.progress((i + 1) / len(cv_files))

        progress_bar.empty()

        if not results:
            st.error("Não foi possível extrair texto de nenhum dos CVs carregados.")
            st.stop()

        df = build_results_dataframe(results)

        # ── Painel de resumo ──────────────────────────────────────────────────
        st.subheader("📊 Painel de Resumo")
        dash_col1, dash_col2, dash_col3 = st.columns(3)

        avg_score = df["Pontuação (%)"].mean()
        strong   = (df["Recomendação"].str.contains("Forte")).sum()
        moderate = (df["Recomendação"].str.contains("moderada")).sum()
        weak     = (df["Recomendação"].str.contains("Fraca")).sum()

        dash_col1.metric("CVs Analisados", len(results))
        dash_col2.metric("Pontuação Média", f"{avg_score:.1f} %")
        dash_col3.metric("Forte / Moderada / Fraca", f"{strong} / {moderate} / {weak}")

        st.markdown("**🏆 Top 5 Candidatos**")
        top5 = df.head(5)[["Ficheiro do Candidato", "Pontuação (%)", "Recomendação"]]
        st.dataframe(top5, use_container_width=True)

        st.divider()

        st.subheader("📋 Resultados Completos Classificados")
        st.dataframe(df, use_container_width=True)

        st.divider()
        excel_bytes = export_to_excel(df)
        st.download_button(
            label="⬇️  Descarregar Resultados em Excel",
            data=excel_bytes,
            file_name="resultados_triagem_cvs.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    elif not cv_files:
        st.markdown(
            """
            ### Como utilizar esta ferramenta

            1. **Carregar o ToR** — Os critérios de triagem são preenchidos automaticamente na barra lateral.
            2. **Rever os critérios** — Edite na barra lateral se necessário.
            3. **Carregar os CVs** — PDF ou Word, vários ficheiros ao mesmo tempo.
            4. Clicar em **Iniciar Triagem** — obtenha uma tabela classificada e descarregue em Excel.
            """
        )

# =============================================================================
# SEPARADOR 2 — COMO FUNCIONA O SCORING
# =============================================================================
with tab_how:

    st.subheader("📖 Como funciona o Scoring")
    st.markdown(
        "Esta ferramenta utiliza um sistema de pontuação baseado em **correspondência de palavras-chave** — "
        "simples, transparente e auditável. Não utiliza inteligência artificial nem necessita de ligação à internet."
    )

    st.divider()

    # ── 1. Visão geral do processo ────────────────────────────────────────────
    st.markdown("### 1. Visão geral do processo")
    st.markdown(
        """
        Quando clica em **Iniciar Triagem**, a ferramenta executa os seguintes passos para cada CV:

        1. **Extracção de texto** — O texto completo é extraído do ficheiro PDF ou Word.
        2. **Normalização** — Todo o texto (CV e critérios) é convertido para minúsculas, eliminando diferenças de capitalização.
        3. **Correspondência** — Para cada palavra-chave ou frase da lista de critérios, a ferramenta verifica se aparece em algum ponto do texto do CV.
        4. **Cálculo da pontuação** — A percentagem de critérios encontrados determina a pontuação final.
        5. **Classificação** — Os candidatos são ordenados do mais pontuado para o menos pontuado.
        """
    )

    st.divider()

    # ── 2. Fórmula de pontuação ───────────────────────────────────────────────
    st.markdown("### 2. Fórmula de pontuação")

    col_formula, col_example = st.columns([1, 1], gap="large")

    with col_formula:
        st.markdown("**Fórmula:**")
        st.code(
            "Pontuação (%) = (Critérios encontrados / Total de critérios) × 100",
            language=None,
        )
        st.markdown(
            """
            Cada critério da lista tem **o mesmo peso** — não existem critérios obrigatórios
            ou opcionais nesta versão. Todos contribuem igualmente para a pontuação final.
            """
        )

    with col_example:
        st.markdown("**Exemplo prático:**")
        example_data = {
            "Critério": [
                "Mestrado", "Python", "5 anos de experiência",
                "Francês", "PMP", "gestão orçamental",
            ],
            "Encontrado no CV?": ["✅ Sim", "✅ Sim", "✅ Sim", "❌ Não", "❌ Não", "✅ Sim"],
        }
        st.dataframe(pd.DataFrame(example_data), use_container_width=True, hide_index=True)
        st.markdown("**4 de 6 critérios encontrados → Pontuação: 66.7 %**")

    st.divider()

    # ── 3. Limiares de recomendação ───────────────────────────────────────────
    st.markdown("### 3. Limiares de recomendação")

    threshold_data = {
        "Recomendação": [
            "✅ Forte correspondência",
            "🟡 Correspondência moderada",
            "❌ Fraca correspondência",
        ],
        "Pontuação mínima": ["70 %", "40 %", "Abaixo de 40 %"],
        "Interpretação": [
            "Candidato alinhado com a maioria dos requisitos. Prioritário para entrevista.",
            "Candidato com correspondência parcial. Requer análise adicional pelo RH.",
            "Candidato com poucos requisitos identificados. Provavelmente fora do perfil.",
        ],
    }
    st.dataframe(
        pd.DataFrame(threshold_data),
        use_container_width=True,
        hide_index=True,
    )
    st.info(
        "💡 Os limiares são fixos nesta versão MVP. Em versões futuras poderão ser configuráveis pelo RH."
    )

    st.divider()

    # ── 4. O que a ferramenta detecta (e o que não detecta) ──────────────────
    st.markdown("### 4. O que a ferramenta detecta — e o que não detecta")

    col_sim, col_nao = st.columns(2, gap="large")

    with col_sim:
        st.markdown("**✅ Detecta:**")
        st.markdown(
            """
            - Palavras ou frases presentes literalmente no CV (ex: `"gestão de projectos"`)
            - Variações de capitalização (`Python`, `PYTHON`, `python` → todos correspondem)
            - Ocorrências em qualquer parte do documento: cabeçalho, texto corrido, tabelas
            - Frases de experiência extraídas do ToR (ex: `"5 anos de experiência"`)
            """
        )

    with col_nao:
        st.markdown("**❌ Não detecta:**")
        st.markdown(
            """
            - **Sinónimos** — `"liderou"` não corresponde a `"liderança"` se as palavras forem diferentes
            - **Variações morfológicas** — `"gestão"` não corresponde a `"gerir"` ou `"gerido"`
            - **Contexto negativo** — `"sem experiência em Python"` conta como correspondência de `"Python"`
            - **Peso relativo** — uma certificação tem o mesmo peso que um idioma
            - **Imagens ou texto em tabelas complexas** nos PDFs (pode não ser extraído)
            """
        )

    st.divider()

    # ── 5. Como melhorar os resultados ───────────────────────────────────────
    st.markdown("### 5. Como obter melhores resultados")
    st.markdown(
        """
        A qualidade da triagem depende directamente da qualidade dos critérios definidos. Algumas boas práticas:

        - **Use termos que os candidatos provavelmente usarão no CV**, não apenas os termos formais do ToR.
          Por exemplo, em vez de `"experiência comprovada em análise de dados"`, use simplesmente `"análise de dados"`.
        - **Inclua variantes** se relevante: tanto `"ONG"` como `"organização não governamental"`.
        - **Remova critérios genéricos** que quase todos os candidatos terão (ex: `"Microsoft Word"`)
          — não diferenciam os candidatos.
        - **Após a triagem automática, reveja sempre a lista** de palavras-chave em falta nos candidatos
          com boa pontuação — pode haver critérios mal formulados.
        - **Esta ferramenta é um auxiliar de decisão**, não um substituto da análise humana.
          Use-a para reduzir a pilha inicial de CVs, não para tomar decisões finais de contratação.
        """
    )

    st.divider()

    # ── 6. Melhorias futuras ──────────────────────────────────────────────────
    st.markdown("### 6. Melhorias futuras previstas")

    future_data = {
        "Fase": ["2", "2", "3", "3", "4", "4"],
        "Melhoria": [
            "Correspondência aproximada (fuzzy matching)",
            "Expansão de sinónimos e variações morfológicas",
            "Pontuação semântica com IA local (sem dados na cloud)",
            "Resumo automático de cada candidato",
            "Verificação de vieses nos critérios de selecção",
            "Modo de anonimização (remove nome e foto antes da triagem)",
        ],
        "Benefício": [
            "Detecta variações como 'gerir' / 'gestão' / 'gerido'",
            "Equipara termos equivalentes automaticamente",
            "Compreende o significado, não apenas palavras literais",
            "Gera um parágrafo de perfil por candidato",
            "Identifica critérios potencialmente discriminatórios",
            "Reduz viés inconsciente na triagem inicial",
        ],
    }
    st.dataframe(
        pd.DataFrame(future_data),
        use_container_width=True,
        hide_index=True,
    )

    st.caption(
        "Ferramenta desenvolvida como MVP para piloto interno de RH. "
        "Sugestões de melhoria podem ser enviadas à equipa de IT."
    )

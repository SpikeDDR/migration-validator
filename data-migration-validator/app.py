"""
Validador de Migração de Dados
================================
Streamlit application — entry point.
Run with:  streamlit run app.py
"""

import io
import time
from datetime import datetime

import pandas as pd
import streamlit as st

from services.exporter import ExcelExporter, _filter_divergences
from services.file_reader import FileReader
from services.validator import DataValidator
from utils.logger import setup_logger

logger = setup_logger(__name__)

# pandas >= 2.1 renamed Styler.applymap → Styler.map
_STYLE_MAP = (
    "map"
    if tuple(int(x) for x in pd.__version__.split(".")[:2]) >= (2, 1)
    else "applymap"
)

# Limite de segurança: acima disso não tentamos mais colorir a tabela na tela
# (o navegador travaria), mas os dados continuam sendo exibidos e exportados
# normalmente — só perdem a cor verde/vermelha na visualização em tela.
_STYLER_HARD_CAP = 5_000_000

# Limite de linhas de uma planilha Excel (regra do próprio formato .xlsx)
_EXCEL_MAX_ROWS = 1_048_576


def _friendly_error(exc: Exception, contexto: str = "") -> tuple[str, str]:
    """
    Traduz uma exceção técnica em (título, mensagem) compreensíveis.
    Sempre loga o erro técnico completo para investigação, mesmo quando
    a mensagem mostrada ao usuário é simplificada.
    """
    logger.exception("Erro capturado%s", f" ({contexto})" if contexto else "")

    texto = str(exc)

    if isinstance(exc, MemoryError) or "memory" in texto.lower():
        return (
            "🧠 Planilha grande demais para a memória disponível",
            "O servidor ficou sem memória ao processar esse volume de dados. "
            "Tente dividir a planilha em partes menores, ou remova colunas que "
            "não precisam ser comparadas antes de subir o arquivo.",
        )

    if "styler" in texto.lower() and "max_elements" in texto.lower():
        return (
            "🎨 Tabela grande demais para colorir na tela",
            "Os dados foram processados normalmente, mas essa tabela tem células "
            "demais para o navegador conseguir colorir linha por linha. "
            "Use os filtros (Divergências/Válidos) para reduzir o que aparece na "
            "tela, ou baixe o Excel — lá todas as linhas aparecem sem esse limite.",
        )

    if isinstance(exc, KeyError):
        return (
            "🔑 Coluna não encontrada",
            f"Uma coluna esperada não foi encontrada nos dados ({texto}). "
            "Confira se o nome da coluna-chave escolhida existe igual nas duas planilhas.",
        )

    if isinstance(exc, ValueError):
        return ("⚠️ Não foi possível processar", texto)

    return (
        "❌ Ocorreu um erro inesperado",
        f"{texto}\n\nSe o problema persistir, tente novamente com uma amostra "
        "menor da planilha para identificar se é um dado específico causando o erro.",
    )


def _render_friendly_error(exc: Exception, contexto: str = "") -> None:
    titulo, mensagem = _friendly_error(exc, contexto)
    st.error(f"**{titulo}**\n\n{mensagem}")
    with st.expander("🔧 Detalhes técnicos (para suporte)"):
        st.code(f"{type(exc).__name__}: {exc}", language="text")

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Validador de Migração | DataOps",
    page_icon="🔍",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={
        "Get Help": "https://github.com/SpikeDDR/data-migration-validator",
        "Report a bug": "https://github.com/SpikeDDR/data-migration-validator/issues",
        "About": "Sistema profissional de validação de migração de dados — v1.0",
    },
)

st.markdown(
    """
    <style>
    .stApp { background-color: #1e1e2e; }
    [data-testid="stSidebar"] { background-color: #181825; border-right: 1px solid #313244; }

    .info-card {
        background: #313244; border-radius: 10px;
        padding: 1.4rem 1.6rem; margin-bottom: 0.8rem;
        border-left: 4px solid #89b4fa;
    }
    .feature-grid { display: flex; gap: 0.8rem; flex-wrap: wrap; margin-top: 1rem; }
    .feature-item {
        background: #181825; border: 1px solid #313244;
        border-radius: 8px; padding: 0.8rem 1rem; flex: 1; min-width: 160px;
    }

    [data-testid="stMetricLabel"] { color: #a6adc8; font-size: 0.82rem; }
    [data-testid="stMetricValue"] { color: #cdd6f4; font-weight: 700; }
    [data-testid="stMetricDelta"] { font-size: 0.82rem; }

    .stProgress > div > div { background-color: #89b4fa; border-radius: 4px; }
    .stButton > button { border-radius: 8px; font-weight: 600; transition: 0.2s; }
    div[data-testid="stDownloadButton"] > button { border-radius: 8px; font-weight: 600; }

    .stAlert { border-radius: 8px; }
    h1, h2, h3 { color: #cdd6f4; }
    </style>
    """,
    unsafe_allow_html=True,
)

_SESSION_RESULT  = "validation_result"
_SESSION_EXPORTS = "export_cache"


# ── Entry point ───────────────────────────────────────────────────────────────

def main():
    _render_header()

    with st.sidebar:
        _render_sidebar()

    origem_file  = st.session_state.get("origem_file")
    sistema_file = st.session_state.get("sistema_file")

    if not origem_file or not sistema_file:
        _render_welcome()
        return

    try:
        df_origem  = _load_dataframe(origem_file)
        df_sistema = _load_dataframe(sistema_file)
    except Exception as exc:
        _render_friendly_error(exc, contexto="leitura de arquivo")
        return

    _render_file_summary(df_origem, df_sistema)

    common_cols, only_origem, only_sistema = _analyse_columns(df_origem, df_sistema)
    _render_column_warnings(only_origem, only_sistema, common_cols)

    if not common_cols:
        st.error("❌ As planilhas não possuem nenhuma coluna em comum. Verifique os cabeçalhos.")
        return

    st.subheader("🔑 Chave Única (ID)")
    col_key = st.selectbox(
        "Selecione a coluna identificadora:",
        options=sorted(common_cols),
        help="Usada para correlacionar cada linha entre as duas planilhas.",
    )

    _render_id_alerts(df_origem, df_sistema, col_key, origem_file, sistema_file)

    st.divider()
    if st.button("🚀 Validar Migração", type="primary", width="stretch"):
        _run_validation(df_origem, df_sistema, col_key, common_cols)

    if _SESSION_RESULT in st.session_state:
        result_df, stats, elapsed = st.session_state[_SESSION_RESULT]
        _render_dashboard(stats, elapsed)
        _render_column_stats(result_df)
        _render_results_table(result_df)
        _render_download_section(result_df, stats)


# ── Header ────────────────────────────────────────────────────────────────────

def _render_header():
    col_title, col_badge = st.columns([4, 1])
    with col_title:
        st.title("🔍 Validador de Migração de Dados")
        st.caption("Validação automática, coluna por coluna, com relatório Excel profissional")
    with col_badge:
        st.markdown(
            "<div style='text-align:right;padding-top:1rem;color:#a6adc8;font-size:0.8rem'>v1.0 • DataOps</div>",
            unsafe_allow_html=True,
        )


# ── Sidebar ───────────────────────────────────────────────────────────────────

def _render_sidebar():
    st.markdown("## ⚙️ Configurações")

    # ── Uploads ──────────────────────────────────────────────────────────────
    st.markdown("### 📁 Planilhas")
    st.session_state["origem_file"] = st.file_uploader(
        "Planilha Origem",
        type=["xlsx", "xls", "csv"],
        help="Arquivo original utilizado na migração.",
        key="upload_origem",
    )
    st.session_state["sistema_file"] = st.file_uploader(
        "Planilha Sistema (pós-migração)",
        type=["xlsx", "xls", "csv"],
        help="Arquivo extraído do sistema após a migração.",
        key="upload_sistema",
    )

    # ── Normalisation ─────────────────────────────────────────────────────────
    st.markdown("### 🔧 Normalização de Texto")
    st.session_state["ignore_case"]    = st.checkbox("Ignorar maiúsculas/minúsculas", value=True)
    st.session_state["ignore_accents"] = st.checkbox("Ignorar acentos  (João = Joao)", value=True)
    st.session_state["ignore_spaces"]  = st.checkbox("Ignorar espaços extras",         value=True)

    # ── Tolerances ────────────────────────────────────────────────────────────
    st.markdown("### 🎚️ Tolerâncias")
    st.session_state["decimal_tolerance"] = st.number_input(
        "Casas decimais", min_value=0, max_value=10, value=2,
        help="Números são arredondados antes de comparar.",
    )
    st.session_state["time_tolerance"] = st.number_input(
        "Tolerância de horário (segundos)", min_value=0, max_value=3600, value=0,
        help="Diferença máxima aceitável em segundos para datetime.",
    )

    # ── Footer ────────────────────────────────────────────────────────────────
    st.divider()
    st.markdown(
        "<div style='color:#585b70;font-size:0.75rem;text-align:center'>"
        "🔍 Validador de Migração v1.0<br>"
        "Suporte: <a href='https://github.com/SpikeDDR/data-migration-validator/issues' "
        "style='color:#89b4fa'>Abrir Issue</a></div>",
        unsafe_allow_html=True,
    )


# ── File loading (cached so re-renders don't re-parse Excel) ──────────────────

def _load_dataframe(uploaded_file) -> pd.DataFrame:
    cache_key = f"_df_{uploaded_file.name}_{uploaded_file.size}"
    if cache_key not in st.session_state:
        with st.spinner(f"📖 Lendo {uploaded_file.name}..."):
            st.session_state[cache_key] = FileReader().read_file(uploaded_file)
    return st.session_state[cache_key]


# ── Welcome screen ────────────────────────────────────────────────────────────

def _render_welcome():
    st.markdown(
        """
        <div class="info-card">
        <h3 style="color:#cdd6f4;margin-top:0">👋 Como usar</h3>
        <p style="color:#a6adc8">
        Faça o upload das duas planilhas no menu lateral e clique em <strong style="color:#89b4fa">Validar Migração</strong>.
        </p>
        <ol style="color:#a6adc8;margin-bottom:0">
          <li style="margin-bottom:0.4rem">
            <strong style="color:#cdd6f4">Planilha Origem</strong> — arquivo utilizado para migrar os dados.
          </li>
          <li>
            <strong style="color:#cdd6f4">Planilha Sistema</strong> — arquivo extraído do sistema após a migração.
          </li>
        </ol>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2, c3, c4 = st.columns(4)
    with c1: st.info("**🔑 Chave Única**\nSelecione o campo ID para correlacionar as linhas")
    with c2: st.success("**🔄 Comparação Inteligente**\nDatas, números e textos normalizados automaticamente")
    with c3: st.warning("**📊 Dashboard**\nMétricas por registro e por coluna em tempo real")
    with c4: st.info("**📥 Export Excel**\nRelatório com 3 abas, filtros e cores profissionais")

    st.divider()
    st.markdown("#### 📂 Arquivos de Teste")
    st.caption("Baixe planilhas de exemplo para testar o sistema antes de usar dados reais.")
    col1, col2 = st.columns(2)
    with col1:
        orig_bytes, _ = _get_sample_bytes()
        st.download_button(
            "⬇️ Planilha Origem (exemplo)",
            data=orig_bytes,
            file_name="exemplo_origem.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    with col2:
        _, sist_bytes = _get_sample_bytes()
        st.download_button(
            "⬇️ Planilha Sistema (exemplo)",
            data=sist_bytes,
            file_name="exemplo_sistema.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    st.caption("💡 Dica: os arquivos de exemplo já têm divergências propositais para você explorar o sistema.")


@st.cache_data(show_spinner=False)
def _get_sample_bytes():
    """Generate sample Excel files (cached across reruns)."""
    import random
    from datetime import timedelta

    random.seed(42)
    n = 60

    nomes = [
        "Ana Lima", "Bruno Costa", "Carla Souza", "Diego Ramos", "Elena Ferreira",
        "Fabio Alves", "Gisele Moura", "Hugo Pereira", "Isabela Santos", "João Silva",
        "Karen Rocha", "Lucas Mendes", "Mariana Oliveira", "Nelson Cardoso", "Olivia Nunes",
    ]
    status_opts = ["Ativo", "Inativo", "Pendente", "Bloqueado"]
    base_date = datetime(2020, 1, 1)

    def rand_name():
        return random.choice(nomes)
    def rand_date():
        return (base_date + timedelta(days=random.randint(0, 1800))).strftime("%d/%m/%Y")
    def rand_valor():
        return round(random.uniform(100, 9999), 2)
    def rand_status():
        return random.choice(status_opts)

    ids    = list(range(1001, 1001 + n))
    nomes_ = [rand_name()  for _ in range(n)]
    datas  = [rand_date()  for _ in range(n)]
    vals   = [rand_valor() for _ in range(n)]
    stats_ = [rand_status() for _ in range(n)]
    emails = [f"user{i}@empresa.com.br" for i in ids]

    df_orig = pd.DataFrame({
        "ID":     ids,
        "Nome":   nomes_,
        "Email":  emails,
        "Valor":  vals,
        "Data":   datas,
        "Status": stats_,
    })

    df_sist = df_orig.copy()

    # Divergence 1: 5 names with case change
    for i in random.sample(range(n), 5):
        df_sist.at[i, "Nome"] = df_sist.at[i, "Nome"].upper()

    # Divergence 2: 4 values slightly off
    for i in random.sample(range(n), 4):
        df_sist.at[i, "Valor"] = round(df_sist.at[i, "Valor"] + random.uniform(0.5, 5), 2)

    # Divergence 3: 3 dates in different format (yyyy-mm-dd)
    for i in random.sample(range(n), 3):
        raw = datetime.strptime(df_sist.at[i, "Data"], "%d/%m/%Y")
        df_sist.at[i, "Data"] = raw.strftime("%Y-%m-%d")

    # Divergence 4: 3 status changes
    for i in random.sample(range(n), 3):
        opts = [s for s in status_opts if s != df_sist.at[i, "Status"]]
        df_sist.at[i, "Status"] = random.choice(opts)

    def _to_excel(df: pd.DataFrame) -> bytes:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as w:
            df.to_excel(w, index=False, sheet_name="Dados")
        return buf.getvalue()

    return _to_excel(df_orig), _to_excel(df_sist)


# ── File summary ──────────────────────────────────────────────────────────────

def _render_file_summary(df_origem: pd.DataFrame, df_sistema: pd.DataFrame):
    c1, c2 = st.columns(2)
    with c1:
        st.info(f"📄 **Origem** — {len(df_origem):,} registros · {len(df_origem.columns)} colunas")
    with c2:
        st.info(f"📄 **Sistema** — {len(df_sistema):,} registros · {len(df_sistema.columns)} colunas")


# ── Column analysis ───────────────────────────────────────────────────────────

def _analyse_columns(df_origem: pd.DataFrame, df_sistema: pd.DataFrame):
    cols_o = set(df_origem.columns)
    cols_s = set(df_sistema.columns)
    return cols_o & cols_s, cols_o - cols_s, cols_s - cols_o


def _render_column_warnings(only_origem: set, only_sistema: set, common: set):
    if only_origem:
        st.warning(f"⚠️ **Colunas apenas na Origem** (ignoradas): {', '.join(sorted(only_origem))}")
    if only_sistema:
        st.warning(f"⚠️ **Colunas apenas no Sistema** (ignoradas): {', '.join(sorted(only_sistema))}")
    st.success(f"✅ **{len(common)} colunas em comum** detectadas e prontas para comparação.")


# ── ID validation (cached per file+key) ───────────────────────────────────────

def _render_id_alerts(df_origem, df_sistema, col_key, orig_file, sist_file):
    if not col_key:
        return

    cache_key = f"_id_{orig_file.name}_{orig_file.size}_{sist_file.name}_{sist_file.size}_{col_key}"
    if cache_key not in st.session_state:
        ids_o = set(df_origem[col_key].astype(str).str.strip())
        ids_s = set(df_sistema[col_key].astype(str).str.strip())
        st.session_state[cache_key] = {
            "dup_o":  int(df_origem[col_key].duplicated().sum()),
            "dup_s":  int(df_sistema[col_key].duplicated().sum()),
            "miss_s": len(ids_o - ids_s),
            "miss_o": len(ids_s - ids_o),
        }

    d = st.session_state[cache_key]
    if d["dup_o"]:
        st.error(f"❌ **{d['dup_o']} ID(s) duplicado(s)** na Planilha Origem!")
    if d["dup_s"]:
        st.error(f"❌ **{d['dup_s']} ID(s) duplicado(s)** na Planilha Sistema!")
    if d["miss_s"]:
        st.warning(f"⚠️ **{d['miss_s']} ID(s)** presentes na Origem mas ausentes no Sistema (ignorados no merge).")
    if d["miss_o"]:
        st.warning(f"⚠️ **{d['miss_o']} ID(s)** presentes no Sistema mas ausentes na Origem (ignorados no merge).")


# ── Validation orchestration ──────────────────────────────────────────────────

def _run_validation(df_origem, df_sistema, col_key, common_cols):
    progress_bar = st.progress(0, text="⏳ Iniciando validação...")
    start = time.perf_counter()

    config = {
        "ignore_case":       st.session_state.get("ignore_case", True),
        "ignore_accents":    st.session_state.get("ignore_accents", True),
        "ignore_spaces":     st.session_state.get("ignore_spaces", True),
        "decimal_tolerance": st.session_state.get("decimal_tolerance", 2),
        "time_tolerance":    st.session_state.get("time_tolerance", 0),
    }

    try:
        result_df, stats = DataValidator(config).validate(
            df_origem, df_sistema, col_key, common_cols,
            progress_callback=lambda p, msg: progress_bar.progress(p, text=f"⏳ {msg}"),
        )

        elapsed = time.perf_counter() - start
        progress_bar.progress(100, text="✅ Validação concluída!")
        time.sleep(0.5)
        progress_bar.empty()

        if result_df.empty:
            st.error("❌ Nenhum registro encontrado após o merge. Verifique a coluna ID selecionada.")
            return

        st.session_state[_SESSION_RESULT]  = (result_df, stats, elapsed)
        st.session_state.pop(_SESSION_EXPORTS, None)
        logger.info(
            "Validação concluída em %.2fs — %d registros, %.1f%% sucesso",
            elapsed, stats["total_records"], stats["success_pct"],
        )

        if stats["success_pct"] == 100.0:
            st.balloons()

    except Exception as exc:
        progress_bar.empty()
        _render_friendly_error(exc, contexto="validação")


# ── Dashboard ─────────────────────────────────────────────────────────────────

def _render_dashboard(stats: dict, elapsed: float):
    st.divider()
    st.subheader("📊 Dashboard")

    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("📋 Total",       f"{stats['total_records']:,}")
    c2.metric("✅ Válidos",     f"{stats['valid_records']:,}")
    c3.metric("❌ Divergentes", f"{stats['invalid_records']:,}")
    c4.metric("📈 Sucesso",     f"{stats['success_pct']:.1f}%")
    c5.metric("🔍 Colunas",     stats["columns_compared"])
    c6.metric("⏱️ Tempo",       f"{elapsed:.2f}s")

    color = "#a6e3a1" if stats["success_pct"] == 100 else ("#f9e2af" if stats["success_pct"] >= 90 else "#f38ba8")
    st.markdown(
        f"<div style='color:{color};font-weight:700;margin-bottom:4px'>"
        f"Taxa de sucesso: {stats['success_pct']:.2f}%</div>",
        unsafe_allow_html=True,
    )
    st.progress(stats["success_pct"] / 100)


# ── Column-level stats ────────────────────────────────────────────────────────

def _render_column_stats(result_df: pd.DataFrame):
    check_cols = [c for c in result_df.columns if c.startswith("Check_")]
    if not check_cols:
        return

    with st.expander("📋 Análise por Coluna", expanded=False):
        rows = []
        for col in check_cols:
            col_name = col.replace("Check_", "")
            total  = len(result_df)
            valid  = int(result_df[col].sum())
            rows.append({
                "Coluna":       col_name,
                "Total":        total,
                "✅ Válidos":   valid,
                "❌ Divergências": total - valid,
                "% Sucesso":    f"{(valid / total * 100):.1f}%" if total else "—",
            })

        col_df = pd.DataFrame(rows)

        def _style_pct(val):
            if "%" not in str(val):
                return ""
            pct = float(str(val).replace("%", ""))
            if pct == 100:
                return "background-color:#a6e3a1;color:#1e1e2e;font-weight:bold"
            if pct >= 90:
                return "background-color:#f9e2af;color:#1e1e2e"
            return "background-color:#f38ba8;color:#1e1e2e"

        try:
            styled = col_df.style.map(_style_pct, subset=["% Sucesso"])
        except AttributeError:
            styled = col_df.style.applymap(_style_pct, subset=["% Sucesso"])

        st.dataframe(styled, hide_index=True, width="stretch")


# ── Results table ─────────────────────────────────────────────────────────────

def _render_results_table(result_df: pd.DataFrame):
    st.divider()
    st.subheader("📋 Resultados")

    check_cols = [c for c in result_df.columns if c.startswith("Check_")]

    filter_opt = st.radio(
        "Filtrar:",
        ["Todos os registros", "Apenas Divergências", "Apenas Válidos"],
        horizontal=True,
    )

    if filter_opt == "Apenas Divergências":
        display_df = result_df[~result_df[check_cols].all(axis=1)].reset_index(drop=True)
    elif filter_opt == "Apenas Válidos":
        display_df = result_df[result_df[check_cols].all(axis=1)].reset_index(drop=True)
    else:
        display_df = result_df

    st.caption(f"Exibindo {len(display_df):,} de {len(result_df):,} registros")

    display_styled = display_df.copy()
    for col in check_cols:
        display_styled[col] = display_styled[col].map({True: "TRUE", False: "FALSE", None: "—"})

    def _color_check(val):
        if val == "TRUE":
            return "background-color:#a6e3a1;color:#1e1e2e;font-weight:bold"
        if val == "FALSE":
            return "background-color:#f38ba8;color:#1e1e2e;font-weight:bold"
        return ""

    # Pandas Styler tem um limite de células para evitar travar o navegador em
    # tabelas gigantes. Planilhas reais de migração costumam ultrapassar o
    # padrão (262.144), então ajustamos o limite dinamicamente ao tamanho real,
    # aceitando o máximo possível — só desistimos de colorir (não de mostrar
    # os dados) acima de um teto de segurança para não travar o navegador.
    n_cells = display_styled.shape[0] * display_styled.shape[1]

    if n_cells > _STYLER_HARD_CAP:
        st.info(
            f"ℹ️ Essa tabela tem {n_cells:,} células — grande demais para colorir "
            "linha por linha na tela sem travar o navegador. Os dados abaixo estão "
            "completos e corretos, só sem o destaque verde/vermelho. No Excel "
            "exportado a coloração aparece normalmente."
        )
        st.dataframe(display_styled, width="stretch", height=440)
        return

    current_limit = pd.get_option("styler.render.max_elements")
    if n_cells > current_limit:
        pd.set_option("styler.render.max_elements", n_cells + 1)

    try:
        styled = getattr(display_styled.style, _STYLE_MAP)(_color_check, subset=check_cols)
        st.dataframe(styled, width="stretch", height=440)
    except Exception as exc:
        _render_friendly_error(exc, contexto="exibição da tabela")
        st.dataframe(display_styled, width="stretch", height=440)


# ── Download section (exports cached until next validation run) ───────────────

def _render_download_section(result_df: pd.DataFrame, stats: dict):
    st.divider()
    st.subheader("📥 Exportar Resultados")

    if len(result_df) > _EXCEL_MAX_ROWS:
        st.error(
            f"**📄 Resultado grande demais para o formato Excel**\n\n"
            f"Essa validação tem {len(result_df):,} linhas, e o formato .xlsx "
            f"aceita no máximo {_EXCEL_MAX_ROWS:,} linhas por aba — é um limite "
            "do próprio formato Excel, não do validador. Filtre para exportar "
            "só as divergências, ou divida a planilha original em partes menores."
        )
        return

    if _SESSION_EXPORTS not in st.session_state:
        try:
            exporter = ExcelExporter()
            div_df   = _filter_divergences(result_df)
            with st.spinner("📊 Gerando relatórios Excel..."):
                st.session_state[_SESSION_EXPORTS] = {
                    "full":    exporter.export_full(result_df, stats),
                    "div":     exporter.export_divergences(div_df, stats) if len(div_df) > 0 else None,
                    "has_div": len(div_df) > 0,
                }
        except Exception as exc:
            _render_friendly_error(exc, contexto="geração do Excel")
            return

    cache = st.session_state[_SESSION_EXPORTS]
    ts    = _timestamp()
    c1, c2 = st.columns(2)

    with c1:
        st.download_button(
            label="⬇️ Validação Completa (.xlsx)",
            data=cache["full"],
            file_name=f"validacao_completa_{ts}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            type="primary",
        )
        st.caption("Contém 3 abas: Resumo, Validação Completa e Divergências.")

    with c2:
        if cache["has_div"]:
            st.download_button(
                label="⬇️ Somente Divergências (.xlsx)",
                data=cache["div"],
                file_name=f"divergencias_{ts}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )
            st.caption("Contém apenas as linhas com ao menos um campo divergente.")
        else:
            st.success("🎉 **Migração 100% válida!** Nenhuma divergência encontrada.")


def _timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        _render_friendly_error(exc, contexto="execução geral do app")

import io
import os
import re
import zipfile
from xml.sax.saxutils import escape

import pandas as pd
import pydeck as pdk
import streamlit as st

# ==============================================================================
# 1. CONFIGURAÇÃO DA PÁGINA E ESTADO
# ==============================================================================
st.set_page_config(
    page_title="Infraexperte | Portal do Cliente",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed",
)

if "menu_aberto" not in st.session_state:
    st.session_state.menu_aberto = True
if "pagina_atual" not in st.session_state:
    st.session_state.pagina_atual = "Mapa & Projetos"

# ==============================================================================
# 2. CSS CUSTOMIZADO (MODO CLARO - IDENTIDADE INFRAEXPERTE ROXO & LARANJA)
# ==============================================================================
st.markdown(
    """
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

        html, body, [class*="css"] {
            font-family: 'Plus Jakarta Sans', sans-serif !important;
        }

        #MainMenu, footer, header[data-testid="stHeader"],
        section[data-testid="stSidebar"],
        [data-testid="stAppDeployButton"],
        [data-testid="stToolbar"] {
            display: none !important;
        }

        .stApp {
            background: radial-gradient(circle at 10% 0%, rgba(124, 58, 237, 0.07) 0%, #F5F6FA 38%, #F5F6FA 100%) !important;
            color: #1E1B4B !important;
        }

        .block-container {
            padding: 1rem 1.5rem 2rem 1.2rem !important;
            max-width: 100% !important;
        }

        /* Rótulos dos filtros e toggles */
        label, .stMultiSelect label p, .stToggle label p,
        div[data-testid="stWidgetLabel"] p {
            color: #4B5563 !important;
            font-weight: 600 !important;
            font-size: 0.84rem !important;
        }

        /* Barra lateral isolada */
        div[data-testid="stColumn"]:has(.nav-rail-anchor),
        div[data-testid="column"]:has(.nav-rail-anchor) {
            background: #FFFFFF;
            border: 1px solid rgba(124, 58, 237, 0.15);
            border-radius: 18px;
            padding: 16px 12px !important;
            box-shadow: 0 6px 20px rgba(30, 27, 75, 0.06);
            align-self: flex-start;
        }

        @media (min-width: 769px) {
            div[data-testid="stColumn"]:has(.nav-rail-anchor),
            div[data-testid="column"]:has(.nav-rail-anchor) {
                min-height: calc(100vh - 2.2rem);
                position: sticky;
                top: 1rem;
            }
        }

        @media (max-width: 768px) {
            div[data-testid="stColumn"]:has(.nav-rail-anchor),
            div[data-testid="column"]:has(.nav-rail-anchor) {
                min-height: auto;
                position: static;
                margin-bottom: 12px;
            }
            .topbar {
                flex-direction: column;
                align-items: flex-start !important;
                gap: 10px;
            }
            .doc-card {
                flex-direction: column;
                align-items: flex-start !important;
            }
        }

        div[data-testid="stElementContainer"]:has(.nav-rail-anchor) {
            display: none !important;
        }

        /* Botões da Navegação */
        button[kind="primary"] {
            background: linear-gradient(135deg, rgba(255, 107, 0, 0.12) 0%, rgba(124, 58, 237, 0.12) 100%) !important;
            border: 1px solid rgba(255, 107, 0, 0.65) !important;
            color: #1E1B4B !important;
            border-radius: 11px !important;
            font-weight: 700 !important;
            padding: 0.55rem 0.8rem !important;
            box-shadow: 0 4px 14px rgba(255, 107, 0, 0.12) !important;
            transition: all 0.2s ease !important;
        }
        button[kind="primary"]:hover {
            border-color: #FF6B00 !important;
            transform: translateY(-1px);
        }

        button[kind="secondary"] {
            background: transparent !important;
            border: 1px solid transparent !important;
            color: #4B5563 !important;
            border-radius: 11px !important;
            font-weight: 600 !important;
            padding: 0.55rem 0.8rem !important;
            transition: all 0.2s ease !important;
        }
        button[kind="secondary"]:hover {
            background: rgba(124, 58, 237, 0.08) !important;
            border-color: rgba(124, 58, 237, 0.15) !important;
            color: #1E1B4B !important;
        }

        /* Etiquetas dos filtros (roxo da marca) */
        span[data-baseweb="tag"] {
            background-color: rgba(124, 58, 237, 0.12) !important;
            border: 1px solid rgba(124, 58, 237, 0.30) !important;
            color: #4C1D95 !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
        }
        span[data-baseweb="tag"] svg {
            fill: #6D28D9 !important;
        }

        /* Caixas de seleção e dropdowns */
        div[data-baseweb="select"] > div {
            background-color: #FFFFFF !important;
            border: 1px solid rgba(124, 58, 237, 0.18) !important;
            border-radius: 11px !important;
            color: #1E1B4B !important;
        }
        div[data-baseweb="select"] input,
        div[data-baseweb="select"] span {
            color: #1E1B4B !important;
        }
        div[data-baseweb="select"] > div:hover {
            border-color: rgba(255, 107, 0, 0.65) !important;
        }
        div[data-baseweb="popover"],
        div[data-baseweb="popover"] ul {
            background-color: #FFFFFF !important;
            color: #1E1B4B !important;
            border: 1px solid rgba(124, 58, 237, 0.18) !important;
            border-radius: 11px !important;
        }
        div[data-baseweb="popover"] li:hover {
            background-color: rgba(124, 58, 237, 0.08) !important;
        }

        /* Botões de download (Excel / KMZ) */
        div[data-testid="stDownloadButton"] > button {
            background: #FFFFFF !important;
            border: 1px solid rgba(255, 107, 0, 0.55) !important;
            color: #1E1B4B !important;
            font-weight: 600 !important;
            border-radius: 11px !important;
            padding: 0.48rem 0.9rem !important;
            box-shadow: 0 4px 12px rgba(30, 27, 75, 0.05) !important;
            transition: all 0.2s ease !important;
            width: 100%;
        }
        div[data-testid="stDownloadButton"] > button:hover {
            background: linear-gradient(135deg, #FF6B00 0%, #E55A00 100%) !important;
            border-color: #FF6B00 !important;
            color: #FFFFFF !important;
            box-shadow: 0 6px 18px rgba(255, 107, 0, 0.3) !important;
            transform: translateY(-1px);
        }

        /* Cabeçalho Superior (PORTAL DO CLIENTE) */
        .topbar {
            display: flex;
            justify-content: space-between;
            align-items: center;
            background: linear-gradient(135deg, #FFFFFF 0%, #F9F7FF 100%);
            border: 1px solid rgba(124, 58, 237, 0.15);
            border-radius: 15px;
            padding: 15px 26px;
            margin-bottom: 14px;
            box-shadow: 0 6px 20px rgba(30, 27, 75, 0.06);
        }
        .topbar-kicker {
            font-size: 0.7rem;
            font-weight: 800;
            letter-spacing: 1.8px;
            text-transform: uppercase;
            color: #FF6B00;
            margin: 0 0 2px 0;
        }
        .topbar-title {
            font-size: 1.38rem;
            font-weight: 800;
            color: #1E1B4B;
            margin: 0;
            letter-spacing: -0.4px;
        }
        .client-pill {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            background: rgba(255, 107, 0, 0.10);
            border: 1px solid rgba(255, 107, 0, 0.42);
            color: #EA580C;
            padding: 7px 15px;
            border-radius: 999px;
            font-weight: 700;
            font-size: 0.8rem;
            letter-spacing: 0.5px;
            text-transform: uppercase;
        }
        .status-dot {
            width: 8px; height: 8px; border-radius: 50%;
            background: #22C55E;
            box-shadow: 0 0 8px rgba(34, 197, 94, 0.7);
        }

        /* Cards de KPI */
        .kpi-card {
            background: linear-gradient(180deg, #FFFFFF 0%, #FCFCFF 100%);
            border: 1px solid rgba(124, 58, 237, 0.15);
            border-radius: 14px;
            padding: 15px 18px;
            position: relative;
            overflow: hidden;
            box-shadow: 0 6px 20px rgba(30, 27, 75, 0.06);
            transition: transform 0.2s ease, border-color 0.2s ease;
            min-height: 108px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
        }
        .kpi-card:hover {
            border-color: rgba(255, 107, 0, 0.65);
            transform: translateY(-2px);
        }
        .kpi-accent-orange {
            position: absolute; top: 0; left: 0; width: 100%; height: 3px;
            background: linear-gradient(90deg, #FF6B00, #FFA347);
        }
        .kpi-accent-purple {
            position: absolute; top: 0; left: 0; width: 100%; height: 3px;
            background: linear-gradient(90deg, #7C3AED, #A78BFA);
        }
        .kpi-label {
            font-size: 0.72rem; font-weight: 700; color: #4B5563;
            text-transform: uppercase; letter-spacing: 0.8px; margin-bottom: 6px;
        }
        .kpi-value {
            font-size: 1.75rem; font-weight: 800; color: #1E1B4B;
            line-height: 1.1; margin-bottom: 4px;
        }
        .kpi-value-orange { color: #FF6B00; }
        .kpi-sub { font-size: 0.76rem; color: #6B7280; }

        /* Moldura arredondada do mapa */
        div[data-testid="stDeckGlJsonChart"] {
            border-radius: 16px;
            overflow: hidden;
            border: 1px solid rgba(124, 58, 237, 0.18);
            box-shadow: 0 8px 24px rgba(30, 27, 75, 0.08);
        }

        /* Caixa de estado vazio do mapa */
        .empty-map-box {
            background: radial-gradient(circle at top right, rgba(124, 58, 237, 0.07), #FFFFFF 70%);
            border: 1px dashed rgba(124, 58, 237, 0.35);
            border-radius: 16px;
            padding: 58px 24px;
            text-align: center;
            margin-top: 6px;
            box-shadow: 0 6px 20px rgba(30, 27, 75, 0.05);
        }
        .empty-map-box h3 { color: #1E1B4B; font-weight: 700; margin-bottom: 8px; }
        .empty-map-box p { color: #4B5563; font-size: 0.92rem; max-width: 520px; margin: 0 auto; }

        /* Títulos de seção */
        .section-label {
            font-size: 0.92rem; font-weight: 700; color: #1E1B4B;
            margin: 10px 0 8px 0; display: flex; align-items: center; gap: 8px;
        }
        .dot-orange {
            width: 8px; height: 8px; border-radius: 50%;
            background-color: #FF6B00; display: inline-block;
        }

        /* Cards de Pastas (Documentos) */
        .doc-card {
            background: #FFFFFF;
            border: 1px solid rgba(124, 58, 237, 0.15);
            border-radius: 15px;
            padding: 18px 22px;
            margin-bottom: 12px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 20px;
            box-shadow: 0 6px 20px rgba(30, 27, 75, 0.06);
            transition: border-color 0.2s ease, transform 0.2s ease;
        }
        .doc-card:hover {
            border-color: rgba(255, 107, 0, 0.65);
            transform: translateY(-2px);
        }
        .doc-meta { display: flex; align-items: center; gap: 10px; margin-bottom: 6px; flex-wrap: wrap; }
        .badge-year {
            background: rgba(124, 58, 237, 0.12); border: 1px solid rgba(124, 58, 237, 0.30);
            color: #5B21B6; padding: 3px 10px; border-radius: 6px; font-size: 0.74rem; font-weight: 700;
        }
        .badge-nota {
            background: rgba(255, 107, 0, 0.12); border: 1px solid rgba(255, 107, 0, 0.32);
            color: #C2410C; padding: 3px 10px; border-radius: 6px; font-size: 0.74rem; font-weight: 600;
        }
        .badge-status { color: #4B5563; font-size: 0.74rem; font-weight: 600; }
        .doc-title { font-size: 1.04rem; font-weight: 700; color: #1E1B4B; margin: 0 0 5px 0; }
        .doc-contents { font-size: 0.83rem; color: #4B5563; margin: 0; }
        .drive-btn {
            background: linear-gradient(135deg, #FF6B00 0%, #E55A00 100%);
            color: #FFFFFF !important; text-decoration: none !important;
            padding: 10px 18px; border-radius: 10px; font-weight: 700; font-size: 0.83rem;
            white-space: nowrap; box-shadow: 0 4px 14px rgba(255, 107, 0, 0.28);
            transition: opacity 0.2s ease, transform 0.2s ease;
        }
        .drive-btn:hover { opacity: 0.92; transform: translateY(-1px); }

        /* Elementos internos da Barra Lateral */
        .sidebar-client-card {
            background: #F8F7FF;
            border: 1px solid rgba(124, 58, 237, 0.16);
            border-radius: 12px;
            padding: 13px;
            margin-top: 20px;
        }
        .logo-expanded {
            font-size: 1.18rem; font-weight: 800; letter-spacing: -0.4px;
            padding: 4px 2px; line-height: 1; white-space: nowrap;
        }
        .logo-collapsed {
            width: 36px; height: 36px; border-radius: 10px;
            background: linear-gradient(135deg, #FF6B00 0%, #7C3AED 100%);
            color: #FFFFFF; font-weight: 800; font-size: 0.88rem;
            display: flex; align-items: center; justify-content: center;
            margin: 0 auto 12px auto;
            box-shadow: 0 4px 12px rgba(124, 58, 237, 0.30);
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# 3. FUNÇÕES AUXILIARES (LIMPEZA DE COORDENADAS E EXPORTAÇÃO EXCEL / KMZ)
# ==============================================================================
def limpar_coordenada(valor, tipo="lat"):
    if pd.isna(valor):
        return None
    texto = str(valor).strip()
    texto = re.sub(r"[^0-9,\.\-\+eE]", "", texto)
    if not texto or texto in ("-", "+"):
        return None

    if "," in texto and "." in texto:
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif "," in texto:
        texto = texto.replace(",", ".")

    if texto.count(".") > 1 and "e" not in texto.lower():
        partes = texto.split(".")
        texto = partes[0] + "." + "".join(partes[1:])

    try:
        num = float(texto)
    except ValueError:
        return None

    limite = 35.0 if tipo == "lat" else 75.0
    while abs(num) > limite:
        num /= 10.0

    return num


def gerar_excel_bytes(df_pontos: pd.DataFrame, df_resumo: pd.DataFrame) -> bytes:
    colunas_export = ["poste_num", "ano", "municipio", "projeto", "nota", "latitude", "longitude", "status"]
    df_export = df_pontos[colunas_export].rename(columns={"poste_num": "poste"})

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_export.to_excel(writer, index=False, sheet_name="Postes Filtrados")
        df_resumo.to_excel(writer, index=False, sheet_name="Resumo por Projeto")
    return buffer.getvalue()


def gerar_kmz_bytes(df_pontos: pd.DataFrame) -> bytes:
    kml_partes = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<kml xmlns="http://www.opengis.net/kml/2.2">',
        "<Document>",
        "<name>Infraexperte - GM Solucoes (Postes Filtrados)</name>",
        """
        <Style id="posteInfra">
            <IconStyle>
                <color>ff006bff</color>
                <scale>1.0</scale>
                <Icon>
                    <href>http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href>
                </Icon>
            </IconStyle>
            <LabelStyle>
                <scale>0.75</scale>
            </LabelStyle>
        </Style>
        """,
    ]

    for (municipio, projeto), grupo in df_pontos.groupby(["municipio", "projeto"], sort=False):
        nome_pasta = escape(f"{municipio} - {projeto}")
        kml_partes.append(f"<Folder><name>{nome_pasta}</name>")
        for _, row in grupo.iterrows():
            num_poste = escape(str(row["poste_num"]))
            nota = escape(str(row["nota"]))
            ano = escape(str(row["ano"]))
            status = escape(str(row["status"]))
            lat = row["latitude"]
            lon = row["longitude"]

            descricao = (
                f"<![CDATA["
                f"<b>Poste:</b> {num_poste}<br/>"
                f"<b>Município:</b> {escape(str(municipio))}<br/>"
                f"<b>Projeto:</b> {escape(str(projeto))}<br/>"
                f"<b>Ano:</b> {ano}<br/>"
                f"<b>Nota:</b> {nota}<br/>"
                f"<b>Status:</b> {status}"
                f"]]>"
            )

            kml_partes.append(
                f"<Placemark>"
                f"<name>{num_poste}</name>"
                f"<description>{descricao}</description>"
                f"<styleUrl>#posteInfra</styleUrl>"
                f"<Point><coordinates>{lon},{lat},0</coordinates></Point>"
                f"</Placemark>"
            )
        kml_partes.append("</Folder>")

    kml_partes.append("</Document></kml>")
    kml_conteudo = "\n".join(kml_partes).encode("utf-8")

    kmz_buffer = io.BytesIO()
    with zipfile.ZipFile(kmz_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("doc.kml", kml_conteudo)
    return kmz_buffer.getvalue()


# ==============================================================================
# 4. CARREGAMENTO DE DADOS
# ==============================================================================
ARQUIVOS_POSSIVEIS = [
    "relatorio_gm solucoes.xlsx",
    "relatorio_gm_solucoes.xlsx",
]


def localizar_arquivo_excel():
    for nome in ARQUIVOS_POSSIVEIS:
        if os.path.exists(nome):
            return nome
    return None


@st.cache_data
def carregar_dados():
    caminho_excel = localizar_arquivo_excel()

    if caminho_excel:
        xls = pd.ExcelFile(caminho_excel)
        abas_map = {aba.strip().lower(): aba for aba in xls.sheet_names}

        aba_postes = abas_map.get("postes", xls.sheet_names[0])
        df_postes = pd.read_excel(caminho_excel, sheet_name=aba_postes, dtype=str)
        df_postes.columns = df_postes.columns.str.strip().str.lower()

        if "nota_92" in df_postes.columns and "nota" not in df_postes.columns:
            df_postes = df_postes.rename(columns={"nota_92": "nota"})

        df_postes = df_postes.dropna(subset=["latitude", "longitude"]).copy()

        for col in ["ano", "municipio", "projeto", "nota", "status"]:
            if col in df_postes.columns:
                df_postes[col] = df_postes[col].replace("", pd.NA).ffill().astype(str).str.strip()
            else:
                df_postes[col] = "—"

        df_postes["latitude"] = df_postes["latitude"].apply(lambda x: limpar_coordenada(x, "lat"))
        df_postes["longitude"] = df_postes["longitude"].apply(lambda x: limpar_coordenada(x, "lon"))

        total_antes = len(df_postes)
        mask_valida = (
            df_postes["latitude"].between(-35, 6)
            & df_postes["longitude"].between(-75, -30)
        )
        df_postes = df_postes[mask_valida].copy()
        qtd_invalidos = total_antes - len(df_postes)

        df_postes["ano"] = pd.to_numeric(df_postes["ano"], errors="coerce").fillna(0).astype(int)

        if "documentos" in abas_map:
            df_docs = pd.read_excel(caminho_excel, sheet_name=abas_map["documentos"], dtype=str)
            df_docs.columns = df_docs.columns.str.strip().str.lower()
            if "nota_92" in df_docs.columns and "nota" not in df_docs.columns:
                df_docs = df_docs.rename(columns={"nota_92": "nota"})
            if not df_docs.empty and "ano" in df_docs.columns:
                df_docs["ano"] = pd.to_numeric(df_docs["ano"], errors="coerce").fillna(0).astype(int)
        else:
            df_docs = pd.DataFrame(
                columns=["ano", "municipio", "projeto", "nota", "conteudo_pasta", "status", "link_pasta_drive"]
            )

        return df_postes, df_docs, False, qtd_invalidos

    dados_postes = [
        {"ano": 2018, "municipio": "PAUDALHO", "projeto": "ROTA PAUDALHO", "nota": "455/2018", "latitude": -8.117016, "longitude": -34.900720, "status": "APROVADO"},
        {"ano": 2024, "municipio": "CARPINA", "projeto": "CARPINA", "nota": "9201460540", "latitude": -7.843190, "longitude": -35.224700, "status": "APROVADO"},
    ]
    dados_docs = [
        {
            "ano": 2024,
            "municipio": "CARPINA",
            "projeto": "CARPINA",
            "nota": "9201460540",
            "conteudo_pasta": "Comunicado do Projeto • KMZ • Memorial Descritivo • Planilha Total de Pontos",
            "status": "APROVADO",
            "link_pasta_drive": "https://drive.google.com/",
        }
    ]
    return pd.DataFrame(dados_postes), pd.DataFrame(dados_docs), True, 0


df_postes, df_docs, modo_demo, qtd_invalidos = carregar_dados()

# ==============================================================================
# 5. LAYOUT PRINCIPAL (BARRA LATERAL RETRÁTIL + CONTEÚDO)
# ==============================================================================
proporcao = [1.85, 10.15] if st.session_state.menu_aberto else [0.55, 11.45]
col_nav, col_main = st.columns(proporcao, gap="medium")

# --- BARRA LATERAL ---
with col_nav:
    st.markdown('<span class="nav-rail-anchor"></span>', unsafe_allow_html=True)

    if st.session_state.menu_aberto:
        c_logo, c_btn = st.columns([4.2, 1.3], vertical_alignment="center")
        with c_logo:
            st.markdown(
                '<div class="logo-expanded"><span style="color:#1E1B4B;">INFRA</span><span style="color:#FF6B00;">EXPERTE</span></div>',
                unsafe_allow_html=True,
            )
        with c_btn:
            if st.button("", icon=":material/chevron_left:", help="Recolher menu", use_container_width=True, key="btn_recolher"):
                st.session_state.menu_aberto = False
                st.rerun()

        st.markdown("<div style='height: 14px;'></div>", unsafe_allow_html=True)

        if st.button(
            "Mapa & Projetos",
            icon=":material/map:",
            type="primary" if st.session_state.pagina_atual == "Mapa & Projetos" else "secondary",
            use_container_width=True,
            key="nav_mapa_exp",
        ):
            st.session_state.pagina_atual = "Mapa & Projetos"
            st.rerun()

        if st.button(
            "Documentos",
            icon=":material/folder_open:",
            type="primary" if st.session_state.pagina_atual == "Documentos" else "secondary",
            use_container_width=True,
            key="nav_docs_exp",
        ):
            st.session_state.pagina_atual = "Documentos"
            st.rerun()

        st.markdown(
            """
            <div class="sidebar-client-card">
                <div style="font-size: 0.7rem; color: #4B5563; text-transform: uppercase; letter-spacing: 0.8px;">Cliente Ativo</div>
                <div style="font-size: 0.96rem; font-weight: 700; color: #1E1B4B; margin-top: 4px;">GM Soluções</div>
                <div style="font-size: 0.75rem; color: #6D28D9; margin-top: 2px;">Pernambuco • Uso Mútuo</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if modo_demo:
            st.caption("Modo demo ativo.")
        if qtd_invalidos > 0:
            st.caption(f"⚠️ {qtd_invalidos} ponto(s) fora do padrão ignorados.")

    else:
        st.markdown('<div class="logo-collapsed">IE</div>', unsafe_allow_html=True)

        if st.button("", icon=":material/chevron_right:", help="Expandir menu", use_container_width=True, key="btn_expandir"):
            st.session_state.menu_aberto = True
            st.rerun()

        st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)

        if st.button(
            "",
            icon=":material/map:",
            help="Mapa & Projetos",
            type="primary" if st.session_state.pagina_atual == "Mapa & Projetos" else "secondary",
            use_container_width=True,
            key="nav_mapa_min",
        ):
            st.session_state.pagina_atual = "Mapa & Projetos"
            st.rerun()

        if st.button(
            "",
            icon=":material/folder_open:",
            help="Documentos",
            type="primary" if st.session_state.pagina_atual == "Documentos" else "secondary",
            use_container_width=True,
            key="nav_docs_min",
        ):
            st.session_state.pagina_atual = "Documentos"
            st.rerun()

# --- CONTEÚDO PRINCIPAL ---
with col_main:
    st.markdown(
        """
        <div class="topbar">
            <div>
                <p class="topbar-kicker">INFRAEXPERTE</p>
                <p class="topbar-title">PORTAL DO CLIENTE</p>
            </div>
            <div class="client-pill">
                <span class="status-dot"></span>
                GM Soluções
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    pagina = st.session_state.pagina_atual

    # ==========================================================================
    # ABA 1: MAPA & PROJETOS
    # ==========================================================================
    if pagina == "Mapa & Projetos":
        municipios_disponiveis = sorted(df_postes["municipio"].unique().tolist())

        col_f1, col_f2, col_f3, col_f4 = st.columns([3.2, 1.5, 2.3, 1.3], vertical_alignment="bottom")

        with col_f4:
            selecionar_todos = st.toggle("Todos os municípios", value=False)

        with col_f1:
            default_mun = municipios_disponiveis if selecionar_todos else []
            municipios_sel = st.multiselect(
                "Municípios",
                options=municipios_disponiveis,
                default=default_mun,
                placeholder="Selecione um ou mais municípios...",
            )

        # Filtro em cascata: só exibe os anos que existem nos municípios selecionados
        df_mun = df_postes[df_postes["municipio"].isin(municipios_sel)]
        anos_disponiveis = sorted(df_mun["ano"].unique().tolist(), reverse=True)

        with col_f2:
            anos_sel = st.multiselect(
                "Ano do Projeto",
                options=anos_disponiveis,
                default=[],
                placeholder="Todos os anos" if municipios_sel else "Selecione um município",
                disabled=not bool(municipios_sel),
            )

        anos_ativos = anos_sel if anos_sel else anos_disponiveis
        df_temp = df_mun[df_mun["ano"].isin(anos_ativos)]
        projetos_disponiveis = sorted(df_temp["projeto"].unique().tolist())

        with col_f3:
            projetos_sel = st.multiselect(
                "Projeto Específico (opcional)",
                options=projetos_disponiveis,
                default=[],
                placeholder="Todos os projetos do filtro" if municipios_sel else "Selecione um município",
                disabled=not bool(municipios_sel),
            )

        df_filtrado = df_temp.copy()
        if projetos_sel:
            df_filtrado = df_filtrado[df_filtrado["projeto"].isin(projetos_sel)]

        df_filtrado = df_filtrado.reset_index(drop=True)
        df_filtrado["poste_num"] = range(1, len(df_filtrado) + 1)

        # --- CARDS DE KPI ---
        total_geral = len(df_postes)
        total_filtrado = len(df_filtrado)
        notas_unicas = df_filtrado["nota"].dropna().unique().tolist()
        qtd_projetos = df_filtrado["projeto"].nunique()
        anos_texto = ", ".join(map(str, sorted(anos_ativos))) if anos_ativos else "—"

        if len(notas_unicas) == 0:
            nota_display = "—"
            nota_sub = "Selecione um município"
        elif len(notas_unicas) == 1:
            nota_display = str(notas_unicas[0])
            nota_sub = f"Projeto: {df_filtrado['projeto'].iloc[0]}"
        else:
            nota_display = f"{len(notas_unicas)} Notas"
            nota_sub = "Detalhadas na tabela abaixo"

        st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)
        k1, k2, k3, k4 = st.columns(4)

        with k1:
            st.markdown(
                f"""
                <div class="kpi-card">
                    <div class="kpi-accent-purple"></div>
                    <div class="kpi-label">Total Geral da Base</div>
                    <div class="kpi-value">{total_geral:,}</div>
                    <div class="kpi-sub">Postes cadastrados ({len(municipios_disponiveis)} municípios)</div>
                </div>
                """.replace(",", "."),
                unsafe_allow_html=True,
            )

        with k2:
            st.markdown(
                f"""
                <div class="kpi-card">
                    <div class="kpi-accent-orange"></div>
                    <div class="kpi-label">Postes no Mapa</div>
                    <div class="kpi-value kpi-value-orange">{total_filtrado:,}</div>
                    <div class="kpi-sub">{len(municipios_sel)} de {len(municipios_disponiveis)} municípios ativos</div>
                </div>
                """.replace(",", "."),
                unsafe_allow_html=True,
            )

        with k3:
            st.markdown(
                f"""
                <div class="kpi-card">
                    <div class="kpi-accent-purple"></div>
                    <div class="kpi-label">Projetos Selecionados</div>
                    <div class="kpi-value">{qtd_projetos}</div>
                    <div class="kpi-sub">Anos: {anos_texto}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        with k4:
            st.markdown(
                f"""
                <div class="kpi-card">
                    <div class="kpi-accent-orange"></div>
                    <div class="kpi-label">Nota / Nota 92</div>
                    <div class="kpi-value" style="font-size: 1.45rem; padding-top: 2px;">{nota_display}</div>
                    <div class="kpi-sub">{nota_sub}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        # --- MAPA CLARO + EXPORTAÇÃO ---
        if df_filtrado.empty:
            st.markdown('<div class="section-label"><span class="dot-orange"></span> Visualização Geográfica de Postes</div>', unsafe_allow_html=True)
            st.markdown(
                """
                <div class="empty-map-box">
                    <h3>Nenhum município selecionado</h3>
                    <p>Escolha um ou mais municípios nos filtros acima — ou ative a opção <strong>"Todos os municípios"</strong> — para carregar os postes no mapa e liberar a exportação em Excel e KMZ.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            resumo = (
                df_filtrado.groupby(["municipio", "projeto", "ano", "nota", "status"], as_index=False)
                .size()
                .rename(columns={"size": "qtd_postes"})
                .sort_values(by=["ano", "municipio"], ascending=[False, True])
            )

            st.markdown("<div style='height: 4px;'></div>", unsafe_allow_html=True)
            col_titulo, col_dl_xlsx, col_dl_kmz = st.columns([4.6, 1.5, 1.5], vertical_alignment="center")
            with col_titulo:
                st.markdown('<div class="section-label"><span class="dot-orange"></span> Visualização Geográfica de Postes</div>', unsafe_allow_html=True)
            with col_dl_xlsx:
                st.download_button(
                    label="Baixar Excel (.xlsx)",
                    icon=":material/table_view:",
                    data=gerar_excel_bytes(df_filtrado, resumo),
                    file_name="GM_Solucoes_Postes_Filtrados.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            with col_dl_kmz:
                st.download_button(
                    label="Baixar Mapa (.kmz)",
                    icon=":material/public:",
                    data=gerar_kmz_bytes(df_filtrado),
                    file_name="GM_Solucoes_Postes_Filtrados.kmz",
                    mime="application/vnd.google-earth.kmz",
                )

            lat_centro = df_filtrado["latitude"].mean()
            lon_centro = df_filtrado["longitude"].mean()
            span = max(
                df_filtrado["latitude"].max() - df_filtrado["latitude"].min(),
                df_filtrado["longitude"].max() - df_filtrado["longitude"].min(),
            )
            zoom_auto = 14 if span < 0.02 else (12.5 if span < 0.1 else (10.5 if span < 0.4 else 8.8))

            layer = pdk.Layer(
                "ScatterplotLayer",
                data=df_filtrado,
                get_position="[longitude, latitude]",
                get_fill_color="[255, 107, 0, 235]",
                get_line_color="[76, 29, 149, 255]",
                line_width_min_pixels=1.6,
                stroked=True,
                get_radius=32,
                radius_min_pixels=5.5,
                radius_max_pixels=12,
                pickable=True,
            )

            view_state = pdk.ViewState(
                latitude=lat_centro,
                longitude=lon_centro,
                zoom=zoom_auto,
                pitch=0,
            )

            tooltip = {
                "html": """
                <div style="font-family: 'Plus Jakarta Sans', sans-serif; padding: 6px 8px;">
                    <div style="color: #FF8533; font-weight: 800; font-size: 13px; margin-bottom: 4px;">Poste #{poste_num}</div>
                    <div style="font-size: 12px; color: #F3F4F6;"><b>Município:</b> {municipio} ({ano})</div>
                    <div style="font-size: 12px; color: #F3F4F6;"><b>Projeto:</b> {projeto}</div>
                    <div style="font-size: 12px; color: #C4B5FD;"><b>Nota:</b> {nota}</div>
                    <div style="font-size: 11px; color: #9CA3AF; margin-top: 4px;">Status: {status}</div>
                </div>
                """,
                "style": {
                    "backgroundColor": "#141422",
                    "border": "1px solid #7C3AED",
                    "borderRadius": "10px",
                    "boxShadow": "0 8px 20px rgba(0,0,0,0.45)",
                },
            }

            deck = pdk.Deck(
                map_style="https://basemaps.cartocdn.com/gl/voyager-gl-style/style.json",
                initial_view_state=view_state,
                layers=[layer],
                tooltip=tooltip,
            )
            st.pydeck_chart(deck, use_container_width=True, height=460)

            st.markdown('<div class="section-label"><span class="dot-orange"></span> Detalhamento por Município e Nota</div>', unsafe_allow_html=True)
            st.dataframe(
                resumo,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "municipio": st.column_config.TextColumn("Município"),
                    "projeto": st.column_config.TextColumn("Projeto"),
                    "ano": st.column_config.NumberColumn("Ano", format="%d"),
                    "nota": st.column_config.TextColumn("Nota / Nota 92"),
                    "status": st.column_config.TextColumn("Status"),
                    "qtd_postes": st.column_config.NumberColumn("Qtd. Postes", format="%d"),
                },
            )

    # ==========================================================================
    # ABA 2: DOCUMENTOS
    # ==========================================================================
    elif pagina == "Documentos":
        st.markdown('<div class="section-label"><span class="dot-orange"></span> Pastas de Documentação Técnica (Google Drive)</div>', unsafe_allow_html=True)

        if df_docs.empty:
            st.info("Nenhuma pasta cadastrada ainda na aba 'Documentos' da planilha.")
        else:
            c1, c2 = st.columns([2, 1])
            with c1:
                mun_doc = st.multiselect(
                    "Filtrar por município",
                    options=sorted(df_docs["municipio"].dropna().unique().tolist()),
                    default=[],
                    placeholder="Mostrando todos os municípios...",
                )

            df_docs_mun = df_docs[df_docs["municipio"].isin(mun_doc)] if mun_doc else df_docs

            with c2:
                ano_doc = st.multiselect(
                    "Filtrar por ano",
                    options=sorted(df_docs_mun["ano"].dropna().unique().tolist(), reverse=True),
                    default=[],
                    placeholder="Todos os anos",
                )

            df_docs_view = df_docs_mun.sort_values(by=["ano", "municipio"], ascending=[False, True]).copy()
            if ano_doc:
                df_docs_view = df_docs_view[df_docs_view["ano"].isin(ano_doc)]

            st.markdown("<div style='height: 6px;'></div>", unsafe_allow_html=True)

            if df_docs_view.empty:
                st.info("Nenhuma pasta encontrada para os filtros selecionados.")
            else:
                for _, row in df_docs_view.iterrows():
                    st.markdown(
                        f"""
                        <div class="doc-card">
                            <div>
                                <div class="doc-meta">
                                    <span class="badge-year">{row['ano']}</span>
                                    <span class="badge-nota">Nota: {row['nota']}</span>
                                    <span class="badge-status">• {row['municipio']} • {row['status']}</span>
                                </div>
                                <div class="doc-title">📁 {row['projeto']}</div>
                                <div class="doc-contents">Conteúdo da pasta: {row['conteudo_pasta']}</div>
                            </div>
                            <a class="drive-btn" href="{row['link_pasta_drive']}" target="_blank">
                                Abrir Pasta no Drive ↗
                            </a>
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )

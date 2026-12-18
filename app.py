import difflib
import io
import json
import math
import re
import time
import traceback
import unicodedata
from docx import Document
from google import genai
from google.genai import types
import gspread
import pandas as pd
from pypdf import PdfReader
import streamlit as st

st.set_page_config(
    page_title="Téo • Triagem e Endereços Oficiais",
    page_icon="🤖",
    layout="wide",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header[data-testid="stHeader"] {
        display: none;
    }

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    .stApp {
        background-color: #f8fafc;
    }

    .block-container {
        padding-top: 1.2rem;
        padding-bottom: 2.5rem;
        max-width: 1320px;
    }

    /* Hero Banner */
    .teo-hero {
        background: linear-gradient(135deg, #0b1528 0%, #162d59 52%, #1d4ed8 100%);
        color: #ffffff;
        padding: 26px 30px;
        border-radius: 18px;
        border: 1px solid rgba(147, 197, 253, 0.25);
        box-shadow: 0 14px 32px rgba(15, 23, 42, 0.16);
        margin-bottom: 20px;
        position: relative;
        overflow: hidden;
    }
    .teo-hero-top {
        display: flex;
        flex-wrap: wrap;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        margin-bottom: 10px;
    }
    .teo-hero-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(255, 255, 255, 0.14);
        border: 1px solid rgba(255, 255, 255, 0.24);
        color: #e0f2fe;
        font-size: 0.74rem;
        font-weight: 700;
        padding: 4px 12px;
        border-radius: 999px;
        letter-spacing: 0.6px;
        text-transform: uppercase;
    }
    .teo-status-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(34, 197, 94, 0.18);
        border: 1px solid rgba(134, 239, 172, 0.4);
        color: #bbf7d0;
        font-size: 0.75rem;
        font-weight: 600;
        padding: 4px 12px;
        border-radius: 999px;
    }
    .teo-hero h1 {
        margin: 0 0 6px 0;
        color: #ffffff;
        font-size: 1.75rem;
        font-weight: 800;
        letter-spacing: -0.3px;
    }
    .teo-hero p {
        margin: 0;
        color: #dbeafe;
        font-size: 0.96rem;
        font-weight: 400;
    }

    /* Ajuste tela cheia no celular (sem borda branca e sem cortar o topo) */
    @media (max-width: 768px) {
        .block-container {
            padding-top: 0 !important;
            padding-left: 1rem !important;
            padding-right: 1rem !important;
        }
        .teo-hero {
            margin: 0 -1rem 18px -1rem !important;
            padding: 20px 18px 22px 18px !important;
            border-radius: 0 0 18px 18px !important;
            border: none !important;
        }
        .teo-hero h1 {
            font-size: 1.38rem !important;
            line-height: 1.25 !important;
        }
        .teo-hero p {
            font-size: 0.88rem !important;
        }
    }

    /* KPI Cards */
    .teo-kpi-grid {
        display: grid;
        grid-template-columns: repeat(4, minmax(0, 1fr));
        gap: 14px;
        margin: 14px 0 18px 0;
    }
    @media (max-width: 768px) {
        .teo-kpi-grid {
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }
    }
    .teo-kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 14px;
        padding: 16px 18px;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .teo-kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 8px 18px rgba(15, 23, 42, 0.08);
    }
    .teo-kpi-label {
        font-size: 0.8rem;
        font-weight: 600;
        color: #64748b;
        margin-bottom: 6px;
    }
    .teo-kpi-value {
        font-size: 1.65rem;
        font-weight: 800;
        color: #0f172a;
        line-height: 1.1;
    }
    .kpi-accent-blue { border-top: 4px solid #2563eb; }
    .kpi-accent-amber { border-top: 4px solid #f59e0b; }
    .kpi-accent-green { border-top: 4px solid #16a34a; }
    .kpi-accent-purple { border-top: 4px solid #7c3aed; }

    /* Contact Card */
    .teo-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 16px;
        padding: 18px 20px 14px 20px;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.05);
        margin-bottom: 8px;
        transition: border-color 0.18s ease, box-shadow 0.18s ease;
    }
    .teo-card:hover {
        border-color: #93c5fd;
        box-shadow: 0 10px 24px rgba(37, 99, 235, 0.09);
    }
    .teo-card-top {
        display: flex;
        flex-wrap: wrap;
        align-items: flex-start;
        justify-content: space-between;
        gap: 8px;
        padding-bottom: 10px;
        margin-bottom: 10px;
        border-bottom: 1px solid #f1f5f9;
    }
    .teo-card-title {
        font-size: 1.1rem;
        font-weight: 800;
        color: #0f172a;
        line-height: 1.3;
    }
    .teo-badges {
        display: flex;
        flex-wrap: wrap;
        gap: 5px;
    }
    .teo-badge {
        font-size: 0.72rem;
        font-weight: 700;
        padding: 3px 9px;
        border-radius: 999px;
        white-space: nowrap;
    }
    .b-cargo { background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; }
    .b-tel { background: #f0fdf4; color: #15803d; border: 1px solid #bbf7d0; }
    .b-mail { background: #fefce8; color: #a16207; border: 1px solid #fde047; }
    .b-local { background: #faf5ff; color: #7e22ce; border: 1px solid #e9d5ff; }

    .teo-info-row {
        font-size: 0.91rem;
        color: #334155;
        margin: 5px 0;
        line-height: 1.45;
    }
    .teo-info-row strong {
        color: #0f172a;
        font-weight: 700;
    }

    .teo-actions {
        display: flex;
        flex-wrap: wrap;
        gap: 8px;
        margin-top: 12px;
        margin-bottom: 4px;
    }
    .teo-btn-wa {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: #16a34a;
        color: #ffffff !important;
        text-decoration: none !important;
        font-size: 0.82rem;
        font-weight: 700;
        padding: 6px 13px;
        border-radius: 9px;
        box-shadow: 0 2px 6px rgba(22, 163, 74, 0.25);
    }
    .teo-btn-wa:hover {
        background: #15803d;
    }
    .teo-btn-mail {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: #2563eb;
        color: #ffffff !important;
        text-decoration: none !important;
        font-size: 0.82rem;
        font-weight: 700;
        padding: 6px 13px;
        border-radius: 9px;
        box-shadow: 0 2px 6px rgba(37, 99, 235, 0.25);
    }
    .teo-btn-mail:hover {
        background: #1d4ed8;
    }

    .teo-obs {
        background: #f1f5f9;
        border-left: 4px solid #0284c7;
        border-radius: 8px;
        padding: 9px 12px;
        margin-top: 10px;
        color: #1e293b;
        font-size: 0.86rem;
        line-height: 1.4;
    }

    /* Tabs styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        background: #ffffff;
        padding: 6px;
        border-radius: 12px;
        border: 1px solid #e2e8f0;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 8px 16px;
        font-weight: 600;
        color: #475569;
    }
    .stTabs [aria-selected="true"] {
        background-color: #eff6ff !important;
        color: #1d4ed8 !important;
    }

    .teo-footer {
        margin-top: 36px;
        padding-top: 16px;
        border-top: 1px solid #cbd5e1;
        text-align: center;
        color: #475569;
        font-size: 0.88rem;
        font-weight: 600;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="teo-hero">
        <div class="teo-hero-top">
            <div class="teo-hero-pill">🏛️ Diretório &amp; Triagem Oficial</div>
            <div class="teo-status-pill">● Base Online</div>
        </div>
        <h1>🤖 Téo — Triagem e Endereços Oficiais</h1>
        <p>Consulta instantânea de órgãos, autoridades e contatos • Triagem automática de listas, PDF, Word e Imagens</p>
    </div>
    """,
    unsafe_allow_html=True,
)

SHEET_ID = "1PWxjWALBtB_SNNHIwPErRu5mVn5PEkZv3B8MEP79Hfg"
SHEET_URL = (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv"
)
HEADER_ROW_INDEX = 5
ITENS_POR_PAGINA = 20

COLUNAS_OFICIAIS = [
    "Órgão / Instituição",
    "Cargo / Função",
    "Nome da Autoridade",
    "Telefone / WhatsApp",
    "E-mail Institucional",
    "Endereço / Local",
    "Observações",
]


def obter_pin_admin() -> str:
  try:
    if "admin_pin" in st.secrets:
      return str(st.secrets["admin_pin"]).strip()
  except Exception:
    pass
  return "1234"


def verificar_acesso_admin(chave_prefixo: str) -> bool:
  if st.session_state.get("teo_admin_autenticado", False):
    col_info, col_sair = st.columns([5, 1])
    with col_info:
      st.caption("🔓 Modo administrador ativo nesta sessão.")
    with col_sair:
      if st.button("🔒 Bloquear", key=f"btn_sair_{chave_prefixo}"):
        st.session_state["teo_admin_autenticado"] = False
        st.rerun()
    return True

  st.info(
      "🔒 Área restrita à manutenção da base. A consulta continua livre para"
      " todos."
  )
  pin_digitado = st.text_input(
      "Digite o PIN de administrador para liberar:",
      type="password",
      key=f"input_pin_{chave_prefixo}",
  )
  if st.button("🔓 Desbloquear", key=f"btn_entrar_{chave_prefixo}"):
    if pin_digitado.strip() == obter_pin_admin():
      st.session_state["teo_admin_autenticado"] = True
      st.rerun()
    else:
      st.error("PIN incorreto.")
  return False


def limpar_valor(val) -> str:
  if val is None:
    return ""
  try:
    if pd.isna(val):
      return ""
  except Exception:
    pass
  s = str(val).strip()
  return "" if s.lower() == "nan" else s


def tem_telefone_valido(tel_texto: str) -> bool:
  digitos = re.sub(r"\D", "", limpar_valor(tel_texto))
  return len(digitos) >= 4


def tem_email_valido(mail_texto: str) -> bool:
  m = limpar_valor(mail_texto)
  return bool(re.search(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", m))


def tem_contato_valido(linha_vals: list[str]) -> bool:
  """Aceita apenas registros que possuem telefone/ramal válido OU e-mail válido."""
  if len(linha_vals) < 5:
    return False
  return tem_telefone_valido(linha_vals[3]) or tem_email_valido(linha_vals[4])


def garantir_orgao_preenchido(linha_vals: list[str]) -> list[str]:
  """Garante que a coluna A (Órgão / Instituição) nunca fique vazia ao salvar."""
  vals = [limpar_valor(v) for v in linha_vals]
  if not vals[0]:
    for candidato in (vals[2], vals[1], vals[3], vals[4], vals[5]):
      if candidato:
        vals[0] = candidato
        break
  return vals


def escapar_html(texto: str) -> str:
  if not texto:
    return ""
  return (
      str(texto)
      .replace("&", "&amp;")
      .replace("<", "&lt;")
      .replace(">", "&gt;")
      .replace('"', "&quot;")
  )


def normalizar_busca(texto: str) -> str:
  if not texto:
    return ""
  texto = str(texto).lower()
  texto = texto.replace("ª", "a").replace("º", "o").replace("°", "o")
  texto = unicodedata.normalize("NFKD", texto)
  texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
  texto = re.sub(r"[^a-z0-9@.\s]", " ", texto)
  texto = re.sub(r"\s+", " ", texto).strip()
  return texto


def extrair_telefones_normalizados(tel_texto: str) -> set[str]:
  """Retorna conjunto de chaves numéricas de telefone (últimos 8 dígitos ou ramal >= 4)."""
  texto = limpar_valor(tel_texto)
  if not texto:
    return set()
  partes = re.split(r"[/;,|\n]+", texto)
  chaves = set()
  for p in partes:
    dig = re.sub(r"\D", "", p)
    if len(dig) >= 8:
      chaves.add(dig[-8:])
    elif len(dig) >= 4:
      chaves.add(dig)
  return chaves


def extrair_emails_normalizados(mail_texto: str) -> set[str]:
  texto = limpar_valor(mail_texto).lower()
  if not texto:
    return set()
  encontrados = re.findall(
      r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", texto
  )
  return set(encontrados)


def pontuacao_completude(row: pd.Series) -> tuple:
  """Quanto maior a pontuação, mais completo é o registro (prioridade para manter)."""
  tels = extrair_telefones_normalizados(row.get("Telefone / WhatsApp", ""))
  mails = extrair_emails_normalizados(row.get("E-mail Institucional", ""))
  tem_tel = 1 if tels else 0
  tem_mail = 1 if mails else 0
  tem_end = 1 if limpar_valor(row.get("Endereço / Local", "")) else 0
  tem_aut = 1 if limpar_valor(row.get("Nome da Autoridade", "")) else 0
  tem_cargo = 1 if limpar_valor(row.get("Cargo / Função", "")) else 0
  tem_obs = 1 if limpar_valor(row.get("Observações", "")) else 0
  total_chars = sum(
      len(limpar_valor(row.get(c, ""))) for c in COLUNAS_OFICIAIS
  )
  # Prioriza: ter tel + e-mail juntos > ter tel ou e-mail > quantidade de números/e-mails > demais campos > linha mais antiga
  return (
      tem_tel + tem_mail,
      tem_tel,
      tem_mail,
      len(tels) + len(mails),
      tem_end + tem_aut + tem_cargo + tem_obs,
      total_chars,
      -int(row.get("_linha_sheet", 999999)),
  )


def token_parecido(termo_tok: str, alvo_norm: str, palavras_alvo: list) -> bool:
  if termo_tok in alvo_norm:
    return True
  if len(termo_tok) >= 4:
    for pal in palavras_alvo:
      if abs(len(pal) - len(termo_tok)) <= 2:
        ratio = difflib.SequenceMatcher(None, termo_tok, pal).ratio()
        if ratio >= 0.78:
          return True
  return False


def corresponde_alvo_normalizado(alvo_norm: str, termo: str) -> bool:
  termo_norm = normalizar_busca(termo)
  if not termo_norm:
    return True
  if termo_norm in alvo_norm:
    return True
  palavras_alvo = alvo_norm.split()
  termos_tokens = termo_norm.split()
  return all(
      token_parecido(tok, alvo_norm, palavras_alvo) for tok in termos_tokens
  )


def montar_link_whatsapp(telefone_texto: str) -> str:
  if not telefone_texto:
    return ""
  digitos = re.sub(r"\D", "", telefone_texto.split("/")[0])
  if len(digitos) in (10, 11):
    return f"https://wa.me/55{digitos}"
  if len(digitos) in (12, 13) and digitos.startswith("55"):
    return f"https://wa.me/{digitos}"
  return ""


def formatar_contato_copiar(row: pd.Series) -> str:
  orgao = limpar_valor(row.get("Órgão / Instituição", ""))
  cargo = limpar_valor(row.get("Cargo / Função", ""))
  autoridade = limpar_valor(row.get("Nome da Autoridade", ""))
  telefone = limpar_valor(row.get("Telefone / WhatsApp", ""))
  email = limpar_valor(row.get("E-mail Institucional", ""))
  endereco = limpar_valor(row.get("Endereço / Local", ""))
  obs = limpar_valor(row.get("Observações", ""))

  partes = []
  if orgao:
    partes.append(orgao)
  if cargo and autoridade:
    partes.append(f"{cargo}: {autoridade}")
  elif autoridade:
    partes.append(autoridade)
  elif cargo:
    partes.append(cargo)
  if telefone:
    partes.append(f"Tel: {telefone}")
  if email:
    partes.append(f"E-mail: {email}")
  if endereco:
    partes.append(f"Local: {endereco}")
  if obs:
    partes.append(f"Obs: {obs}")
  return " | ".join(partes)


def conectar_planilha():
  if "gcp_json" not in st.secrets:
    raise RuntimeError(
        "Chave 'gcp_json' não encontrada em Secrets do Streamlit."
    )
  raw_secret = st.secrets["gcp_json"]
  if isinstance(raw_secret, str):
    credenciais_dict = json.loads(raw_secret)
  else:
    credenciais_dict = dict(raw_secret)

  if "private_key" in credenciais_dict and isinstance(
      credenciais_dict["private_key"], str
  ):
    credenciais_dict["private_key"] = credenciais_dict["private_key"].replace(
        "\\n", "\n"
    )

  gc = gspread.service_account_from_dict(credenciais_dict)
  planilha = gc.open_by_key(SHEET_ID)
  return planilha.sheet1


def excluir_linhas_planilha(aba_sheet, linhas_indices: list[int]):
  linhas_validas = sorted(
      {int(x) for x in linhas_indices if int(x) >= HEADER_ROW_INDEX + 1},
      reverse=True,
  )
  if not linhas_validas:
    return

  sheet_id = aba_sheet.id
  tamanho_lote = 500
  for i in range(0, len(linhas_validas), tamanho_lote):
    lote = linhas_validas[i : i + tamanho_lote]
    requests = [
        {
            "deleteDimension": {
                "range": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "startIndex": linha_num - 1,
                    "endIndex": linha_num,
                }
            }
        }
        for linha_num in lote
    ]
    aba_sheet.spreadsheet.batch_update({"requests": requests})


def _carregar_via_gspread() -> pd.DataFrame:
  aba_sheet = conectar_planilha()
  todas_linhas = aba_sheet.get_all_values()
  if len(todas_linhas) <= HEADER_ROW_INDEX:
    return pd.DataFrame(columns=COLUNAS_OFICIAIS + ["_linha_sheet"])

  dados_linhas = []
  for idx_zero in range(HEADER_ROW_INDEX, len(todas_linhas)):
    linha_bruta = todas_linhas[idx_zero]
    vals = [
        limpar_valor(linha_bruta[i]) if i < len(linha_bruta) else ""
        for i in range(len(COLUNAS_OFICIAIS))
    ]
    if any(vals):
      registro = dict(zip(COLUNAS_OFICIAIS, vals))
      registro["_linha_sheet"] = idx_zero + 1
      dados_linhas.append(registro)

  return pd.DataFrame(dados_linhas)


def _carregar_via_csv() -> pd.DataFrame:
  df = pd.read_csv(SHEET_URL, skiprows=4, dtype=str)
  df.columns = [str(c).strip() for c in df.columns]
  if "Órgão / Instituição" not in df.columns and len(df.columns) > 0:
    df = df.rename(columns={df.columns[0]: "Órgão / Instituição"})
  df["_linha_sheet"] = df.index + HEADER_ROW_INDEX + 1
  for col in COLUNAS_OFICIAIS:
    if col not in df.columns:
      df[col] = ""
    df[col] = df[col].apply(limpar_valor)
  mask_tem_dado = df[COLUNAS_OFICIAIS].apply(
      lambda r: any(bool(x) for x in r), axis=1
  )
  return df[mask_tem_dado].copy()


@st.cache_data(ttl=60, show_spinner=False)
def carregar_dados():
  try:
    df = None
    if "gcp_json" in st.secrets:
      try:
        df = _carregar_via_gspread()
      except Exception:
        df = None

    if df is None:
      df = _carregar_via_csv()

    if df.empty:
      return pd.DataFrame(columns=COLUNAS_OFICIAIS + ["_linha_sheet", "_busca_norm"])

    for col in COLUNAS_OFICIAIS:
      if col not in df.columns:
        df[col] = ""
      df[col] = df[col].apply(limpar_valor)

    df["_busca_norm"] = df.apply(
        lambda r: normalizar_busca(
            " ".join(limpar_valor(r[c]) for c in COLUNAS_OFICIAIS)
        ),
        axis=1,
    )
    return df.reset_index(drop=True)
  except Exception as e:
    st.error(f"Erro ao carregar dados: {e}")
    return pd.DataFrame(columns=COLUNAS_OFICIAIS + ["_linha_sheet", "_busca_norm"])


def rastrear_duplicados_inteligente(
    df: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
  """Retorna (df_seguros, df_revisao).

  - df_seguros: contatos 100% idênticos, cópias vazias (sem tel/e-mail) ou
    cópias incompletas do mesmo nome cujo telefone/e-mail já está contido no
    registro mais completo. Sempre mantém o registro mais completo e marca os
    demais como Apagar? = True.
  - df_revisao: contatos com o mesmo nome/órgão, mas com telefones ou e-mails
    DIFERENTES. Nunca são marcados automaticamente (Apagar? = False) para o
    usuário analisar e decidir antes de excluir.
  """
  if df.empty or len(df) < 2:
    return pd.DataFrame(), pd.DataFrame()

  grupos_por_nome = {}
  for _, row in df.iterrows():
    org_n = normalizar_busca(row.get("Órgão / Instituição", ""))
    aut_n = normalizar_busca(row.get("Nome da Autoridade", ""))
    chave_nome = org_n or aut_n
    if chave_nome:
      grupos_por_nome.setdefault(chave_nome, []).append(row)

  linhas_seguras = []
  linhas_revisao = []
  grp_seguro_id = 0
  grp_revisao_id = 0
  linhas_ja_marcadas_seguro = set()

  for _, rows in grupos_por_nome.items():
    if len(rows) < 2:
      continue

    # Ordena do mais completo (tel + email + dados) para o mais vazio
    ordenados = sorted(rows, key=pontuacao_completude, reverse=True)

    mantidos = []
    descartados_info = []  # lista de (row_descartada, row_mantida, motivo)

    for r in ordenados:
      tels_r = extrair_telefones_normalizados(r.get("Telefone / WhatsApp", ""))
      mails_r = extrair_emails_normalizados(r.get("E-mail Institucional", ""))

      duplicado_de = None
      motivo = ""

      for m in mantidos:
        tels_m = extrair_telefones_normalizados(
            m.get("Telefone / WhatsApp", "")
        )
        mails_m = extrair_emails_normalizados(
            m.get("E-mail Institucional", "")
        )

        # Caso A: r não tem telefone nem e-mail (vazio)
        if not tels_r and not mails_r:
          duplicado_de = m
          if tels_m or mails_m:
            motivo = "Cópia vazia (outro registro tem tel/e-mail)"
          else:
            motivo = "Cópia duplicada vazia"
          break

        # Caso B: todos os telefones e e-mails de r já existem em m
        tels_contidos = tels_r.issubset(tels_m)
        mails_contidos = mails_r.issubset(mails_m)

        if tels_contidos and mails_contidos:
          duplicado_de = m
          if tels_r == tels_m and mails_r == mails_m:
            motivo = "Mesmo nome e mesmo contato (idêntico)"
          else:
            motivo = "Cópia incompleta (outro registro é mais completo)"
          break

      if duplicado_de is not None:
        descartados_info.append((r, duplicado_de, motivo))
      else:
        mantidos.append(r)

    # Registra grupo seguro (mantidos que tiveram cópias + suas cópias marcadas)
    if descartados_info:
      grp_seguro_id += 1
      mantidos_envolvidos = []
      ids_mantidos_env = set()
      for _, m, _ in descartados_info:
        ln_m = int(m["_linha_sheet"])
        if ln_m not in ids_mantidos_env:
          ids_mantidos_env.add(ln_m)
          mantidos_envolvidos.append(m)

      for m in mantidos_envolvidos:
        linhas_seguras.append({
            "Apagar?": False,
            "Motivo": "✅ Manter (mais completo)",
            "Grupo": f"Seguro #{grp_seguro_id}",
            "Linha Planilha": int(m["_linha_sheet"]),
            "Órgão / Instituição": m["Órgão / Instituição"],
            "Nome da Autoridade": m["Nome da Autoridade"],
            "Telefone / WhatsApp": m["Telefone / WhatsApp"],
            "E-mail Institucional": m["E-mail Institucional"],
            "Endereço / Local": m["Endereço / Local"],
        })

      for r, _, motivo in descartados_info:
        ln_r = int(r["_linha_sheet"])
        linhas_ja_marcadas_seguro.add(ln_r)
        linhas_seguras.append({
            "Apagar?": True,
            "Motivo": f"🗑️ {motivo}",
            "Grupo": f"Seguro #{grp_seguro_id}",
            "Linha Planilha": ln_r,
            "Órgão / Instituição": r["Órgão / Instituição"],
            "Nome da Autoridade": r["Nome da Autoridade"],
            "Telefone / WhatsApp": r["Telefone / WhatsApp"],
            "E-mail Institucional": r["E-mail Institucional"],
            "Endereço / Local": r["Endereço / Local"],
        })

    # Se sobraram 2 ou mais registros "mantidos" com o mesmo nome, eles têm números/e-mails diferentes -> revisão manual!
    if len(mantidos) >= 2:
      grp_revisao_id += 1
      for m in mantidos:
        linhas_revisao.append({
            "Apagar?": False,
            "Motivo": "⚠️ Mesmo nome, mas telefone/e-mail diferente",
            "Grupo": f"Analisar #{grp_revisao_id}",
            "Linha Planilha": int(m["_linha_sheet"]),
            "Órgão / Instituição": m["Órgão / Instituição"],
            "Nome da Autoridade": m["Nome da Autoridade"],
            "Telefone / WhatsApp": m["Telefone / WhatsApp"],
            "E-mail Institucional": m["E-mail Institucional"],
            "Endereço / Local": m["Endereço / Local"],
        })

  # Também verifica se há linhas vazias isoladas (sem telefone e sem e-mail) na base
  vazios_isolados = []
  for _, row in df.iterrows():
    ln = int(row["_linha_sheet"])
    if ln in linhas_ja_marcadas_seguro:
      continue
    if not extrair_telefones_normalizados(
        row.get("Telefone / WhatsApp", "")
    ) and not extrair_emails_normalizados(row.get("E-mail Institucional", "")):
      vazios_isolados.append(row)

  if vazios_isolados:
    grp_revisao_id += 1
    for v in vazios_isolados:
      linhas_revisao.append({
          "Apagar?": False,
          "Motivo": "⚠️ Registro sem telefone e sem e-mail",
          "Grupo": f"Sem contato #{grp_revisao_id}",
          "Linha Planilha": int(v["_linha_sheet"]),
          "Órgão / Instituição": v["Órgão / Instituição"],
          "Nome da Autoridade": v["Nome da Autoridade"],
          "Telefone / WhatsApp": v["Telefone / WhatsApp"],
          "E-mail Institucional": v["E-mail Institucional"],
          "Endereço / Local": v["Endereço / Local"],
      })

  return pd.DataFrame(linhas_seguras), pd.DataFrame(linhas_revisao)


def extrair_texto_pdf(arquivo_bytes: bytes) -> str:
  reader = PdfReader(io.BytesIO(arquivo_bytes))
  partes = []
  for page in reader.pages:
    txt = page.extract_text() or ""
    if txt.strip():
      partes.append(txt)
  return "\n".join(partes)


def extrair_texto_docx(arquivo_bytes: bytes) -> str:
  doc = Document(io.BytesIO(arquivo_bytes))
  linhas = []
  for p in doc.paragraphs:
    if p.text and p.text.strip():
      linhas.append(p.text.strip())
  for tabela in doc.tables:
    for row in tabela.rows:
      celulas = [
          limpar_valor(cell.text)
          for cell in row.cells
          if limpar_valor(cell.text)
      ]
      if celulas:
        linhas.append(" | ".join(dict.fromkeys(celulas)))
  return "\n".join(linhas)


def extrair_texto_arquivo_enviado(arquivo_up) -> tuple[str, str]:
  if arquivo_up is None:
    return "", ""
  nome = (arquivo_up.name or "").lower()
  dados = arquivo_up.getvalue()
  if not dados:
    return "", "O arquivo enviado está vazio."
  if nome.endswith(".pdf"):
    texto = extrair_texto_pdf(dados)
    if not texto.strip():
      return "", (
          "Não foi possível extrair texto desse PDF (pode ser um PDF"
          " escaneado apenas como imagem)."
      )
    return texto, ""
  if nome.endswith(".docx"):
    texto = extrair_texto_docx(dados)
    if not texto.strip():
      return "", "Não foi possível encontrar texto ou tabela nesse Word (.docx)."
    return texto, ""
  if nome.endswith(".doc"):
    return "", (
        "Arquivos antigos '.doc' não são suportados diretamente. Salve como"
        " '.docx' ou '.pdf' e envie novamente."
    )
  return "", "Formato não suportado. Envie um arquivo .pdf, .docx, .jpg ou .png."


def extrair_contatos_imagem_gemini(arquivo_up) -> tuple[list, int, str]:
  """Retorna (linhas_validas, qtd_rejeitadas_sem_contato, mensagem_erro)."""
  api_key = ""
  try:
    if "gemini_api_key" in st.secrets:
      api_key = str(st.secrets["gemini_api_key"]).strip()
  except Exception:
    pass

  if not api_key:
    return [], 0, (
        "Chave 'gemini_api_key' não configurada nos Secrets do Streamlit."
    )

  dados = arquivo_up.getvalue()
  if not dados:
    return [], 0, "A imagem enviada está vazia."

  nome = (arquivo_up.name or "").lower()
  mime_type = "image/png" if nome.endswith(".png") else "image/jpeg"

  prompt = (
      "Analise esta imagem e extraia CADA contato individual em um objeto"
      " separado (um contato por item da lista). Retorne EXCLUSIVAMENTE um JSON"
      " válido no formato de lista de objetos, onde cada objeto tenha"
      ' exatamente estas chaves: "Órgão / Instituição", "Cargo / Função",'
      ' "Nome da Autoridade", "Telefone / WhatsApp", "E-mail Institucional",'
      ' "Endereço / Local", "Observações".\n'
      "REGRAS OBRIGATÓRIAS:\n"
      "1) Separe cada setor, pessoa ou órgão em um objeto próprio (nunca"
      " misture contatos diferentes no mesmo objeto).\n"
      "2) INCLUA APENAS contatos que possuam pelo menos um TELEFONE/WHATSAPP/"
      "RAMAL ou um E-MAIL visível. IGNORE e NÃO retorne títulos, cabeçalhos"
      " ou linhas sem telefone e sem e-mail.\n"
      '3) NUNCA deixe "Órgão / Instituição" vazio — se houver apenas nome da'
      ' pessoa ou setor, preencha "Órgão / Instituição" com ele.\n'
      "4) Extraia os números exatamente como aparecem (com DDD, se houver).\n"
      '5) Use string vazia "" para campos não encontrados.'
  )

  client = genai.Client(api_key=api_key)
  modelos_tentativa = [
      "gemini-3.5-flash-lite",
      "gemini-3.5-flash",
  ]

  response = None
  ultimo_erro = None

  for modelo_atual in modelos_tentativa:
    for tentativa in range(2):
      try:
        response = client.models.generate_content(
            model=modelo_atual,
            contents=[
                types.Part.from_bytes(data=dados, mime_type=mime_type),
                prompt,
            ],
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                temperature=0.1,
            ),
        )
        break
      except Exception as e:
        ultimo_erro = e
        msg_erro = str(e)
        if "404" in msg_erro or "NOT_FOUND" in msg_erro:
          break
        if (
            "503" in msg_erro
            or "UNAVAILABLE" in msg_erro
            or "429" in msg_erro
            or "RESOURCE_EXHAUSTED" in msg_erro
        ):
          if tentativa == 0:
            time.sleep(3)
            continue
          break
        raise
    if response is not None:
      break

  if response is None:
    msg_final = str(ultimo_erro) if ultimo_erro else ""
    if "503" in msg_final or "UNAVAILABLE" in msg_final:
      return [], 0, (
          f"[{arquivo_up.name}] Servidores da IA com alta demanda (erro 503)."
          " Aguarde 15 segundos e tente novamente."
      )
    if "429" in msg_final or "RESOURCE_EXHAUSTED" in msg_final:
      return [], 0, (
          f"[{arquivo_up.name}] Limite temporário da API do Gemini atingido"
          " (erro 429). Aguarde 1 minuto e tente novamente."
      )
    return [], 0, f"[{arquivo_up.name}] Erro ao ler imagem: {msg_final}"

  texto_json = (response.text or "").strip()
  if texto_json.startswith("```"):
    texto_json = re.sub(r"^```(?:json)?\s*", "", texto_json)
    texto_json = re.sub(r"\s*```$", "", texto_json)

  itens = json.loads(texto_json)
  if isinstance(itens, dict):
    itens = [itens]

  linhas = []
  rejeitadas = 0
  for item in itens:
    if not isinstance(item, dict):
      continue
    vals = [limpar_valor(item.get(c, "")) for c in COLUNAS_OFICIAIS]
    if not any(vals):
      continue
    if not tem_contato_valido(vals):
      rejeitadas += 1
      continue
    vals = garantir_orgao_preenchido(vals)
    linhas.append([True] + vals)

  if not linhas and rejeitadas == 0:
    return [], 0, f"[{arquivo_up.name}] Nenhum contato com telefone ou e-mail encontrado."
  return linhas, rejeitadas, ""


def extrair_cargo_e_autoridade(trecho: str) -> tuple[str, str]:
  texto = trecho.strip(" -–—|;,")
  if not texto:
    return "", ""

  padrao_titulo_nome = re.compile(
      r"\b(Dr\.?|Dra\.?|Sgt\.?|Sargento|Ten\.?|Tenente|Cap\.?|Capitão|Capitao|Maj\.?|Major|Cel\.?|Coronel|Delegado\(a\)?|Delegado|Delegada|Promotor\(a\)?|Promotor|Promotora|Juiz\(a\)?|Juiz|Juíza|Diretor\(a\)?|Diretor|Diretora|Secretário\(a\)?|Secretario|Secretaria|Coordenador\(a\)?)\s+([A-ZÁÉÍÓÚÂÊÔÃÕÇ][a-záéíóúâêôãõç]+(?:\s+[A-ZÁÉÍÓÚÂÊÔÃÕÇa-záéíóúâêôãõç]+){0,4})",
      re.IGNORECASE,
  )
  match = padrao_titulo_nome.search(texto)
  if match:
    cargo = match.group(1).strip()
    autoridade = match.group(2).strip()
    return cargo, autoridade

  if re.match(
      r"^(Diretor|Diretora|Delegado|Delegada|Promotor|Promotora|Juiz|Juíza|Coordenador|Secretário|Secretario)\b",
      texto,
      re.IGNORECASE,
  ):
    return texto, ""

  return "", texto


def separar_local_e_orgao(
    texto_sem_contatos: str,
) -> tuple[str, str, str, str, str]:
  limpa = re.sub(
      r"\b(e-?mail|contato|telefone|tel|ramal\s*n[º°o.]*\s*\d*)\s*:?",
      "",
      texto_sem_contatos,
      flags=re.IGNORECASE,
  )
  limpa = limpa.replace("*", " ")

  observacoes = []
  for m_obs in re.finditer(r"\(([^)]+)\)", limpa):
    conteudo_par = m_obs.group(1).strip()
    if re.search(
        r"(enviar|ofício|oficio|agênc|agenc|nº|no\b|assunto|e-?mail|ramal|whatsapp|plantão|plantao)",
        conteudo_par,
        re.IGNORECASE,
    ):
      observacoes.append(conteudo_par)

  limpa = re.sub(r"\([^)]*\)", " ", limpa)
  limpa = re.sub(r"\s{2,}", " ", limpa).strip(" -–—|;,")

  partes = [
      p.strip(" -–—|;,")
      for p in re.split(r"\s+[-–—|;]+\s+", limpa)
      if p.strip(" -–—|;,")
  ]

  orgao_base = partes[0] if len(partes) >= 1 else limpa
  resto_partes = partes[1:] if len(partes) >= 2 else []

  locais = []
  outros = []

  padrao_endereco = re.compile(
      r"\b(Fórum\s+de\b|Forum\s+de\b|Rua\b|Av\.?|Avenida\b|Qd\.?|Quadra\b|Lt\.?|Lote\b|Setor\b|Centro\b|Parque\b|Rod\.?|Rodovia\b|BR-\d+|GO-\d+|MG-\d+|DF-\d+|BA-\d+|CEP)\b",
      re.IGNORECASE,
  )
  padrao_cidade_uf = re.compile(
      r"\b([A-ZÁÉÍÓÚÂÊÔÃÕÇa-zàéíóúâêôãõç]+(?:\s+[A-ZÁÉÍÓÚÂÊÔÃÕÇa-zàéíóúâêôãõç]+){0,3})\s*[/\-]\s*(GO|MG|DF|BA|TO|MT|MS|SP|RJ|RS|PR|SC)\b",
      re.IGNORECASE,
  )

  m_forum_colado = re.search(
      r"\s+(Fórum\s+de\s+[^\s]+(?:\s+[^\s]+){0,3})$",
      orgao_base,
      re.IGNORECASE,
  )
  if m_forum_colado:
    locais.append(m_forum_colado.group(1).strip())
    orgao_base = orgao_base[: m_forum_colado.start()].strip()

  m_uf_fim = re.search(
      r"\b([A-ZÁÉÍÓÚÂÊÔÃÕÇa-zàéíóúâêôãõç-]+)\s*[/\-]\s*(GO|MG|DF|BA|TO|MT|MS|SP|RJ|RS|PR|SC)\b$",
      orgao_base,
      re.IGNORECASE,
  )
  if m_uf_fim:
    locais.append(m_uf_fim.group(0).strip())

  for p in resto_partes:
    if padrao_endereco.search(p) or padrao_cidade_uf.search(p):
      locais.append(p)
    else:
      outros.append(p)

  cargo = ""
  autoridade = ""
  for item in outros:
    c, a = extrair_cargo_e_autoridade(item)
    if c and not cargo:
      cargo = c
    if a and not autoridade:
      autoridade = a
    elif not c and not a and not autoridade:
      autoridade = item

  if not autoridade and not cargo:
    c_base, a_base = extrair_cargo_e_autoridade(orgao_base)
    if c_base and a_base:
      cargo = c_base
      autoridade = a_base

  endereco_final = " | ".join(dict.fromkeys(locais))
  obs_final = " | ".join(dict.fromkeys(observacoes))
  return orgao_base, cargo, autoridade, endereco_final, obs_final


def organizar_e_limpar_lista(texto_bruto: str) -> tuple[list, int]:
  """Retorna (linhas_validas_com_contato, qtd_rejeitadas_sem_contato)."""
  linhas_raw = [l.strip() for l in texto_bruto.splitlines() if l.strip()]
  linhas_unidas = []

  regex_email = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
  regex_telefone = re.compile(
      r"(?:\+?55[\s.-]*)?(?:\(?\d{2}\)?[\s.-]*)?(?:9[\s.-]?)?\d{4,5}[\s.-]?\d{4}"
  )
  regex_inicio_local = re.compile(
      r"^(?:Endere[çc]o|Local|Rua|Av\.?|Avenida|Qd\.?|Quadra|Lt\.?|Lote|Setor|Centro|CEP|F[óo]rum\s+de)\b",
      re.IGNORECASE,
  )
  regex_inicio_contato = re.compile(
      r"^(?:Tel(?:efone)?|Fone|WhatsApp|E-?mail|Ramal|Contato)\b",
      re.IGNORECASE,
  )

  for linha in linhas_raw:
    if (
        linha.lower().startswith("destinatário:")
        or linha.lower().startswith("destinatario:")
        or linha in ("*", "-", "•")
    ):
      continue

    limpa_teste = regex_email.sub("", linha)
    limpa_teste = regex_telefone.sub("", limpa_teste)
    limpa_teste = re.sub(
        r"\b(?:tel|telefone|fone|whatsapp|e-?mail|ramal|cep|contato)\b[:\s-]*",
        "",
        limpa_teste,
        flags=re.IGNORECASE,
    )
    limpa_teste = limpa_teste.replace("*", "").strip(" -:|;/•")

    eh_continuacao = bool(linhas_unidas) and (
        not limpa_teste
        or bool(regex_inicio_local.match(linha))
        or bool(regex_inicio_contato.match(linha))
    )

    if eh_continuacao:
      linhas_unidas[-1] += " | " + linha
    else:
      linhas_unidas.append(linha)

  novas_linhas = []
  rejeitadas = 0

  for linha in linhas_unidas:
    emails = regex_email.findall(linha)
    email_str = ", ".join(dict.fromkeys(emails))
    sem_email = regex_email.sub("", linha)

    telefones = regex_telefone.findall(sem_email)
    tel_str = " / ".join(dict.fromkeys([t.strip() for t in telefones]))
    sem_tel = regex_telefone.sub("", sem_email)

    orgao, cargo, autoridade, endereco, obs = separar_local_e_orgao(sem_tel)

    vals = [orgao, cargo, autoridade, tel_str, email_str, endereco, obs]
    if not any(vals):
      continue
    if not tem_contato_valido(vals):
      rejeitadas += 1
      continue
    vals = garantir_orgao_preenchido(vals)
    novas_linhas.append([True] + vals)

  return novas_linhas, rejeitadas


def verificar_duplicados(
    linhas_df: pd.DataFrame, df_existente: pd.DataFrame
) -> list:
  if df_existente.empty or linhas_df.empty:
    return []
  duplicados = []
  for idx, r in linhas_df.iterrows():
    org_n = normalizar_busca(r.get("Órgão / Instituição", ""))
    mails_n = extrair_emails_normalizados(r.get("E-mail Institucional", ""))
    tels_n = extrair_telefones_normalizados(r.get("Telefone / WhatsApp", ""))

    for _, ex in df_existente.iterrows():
      org_ex = normalizar_busca(ex.get("Órgão / Instituição", ""))
      mails_ex = extrair_emails_normalizados(ex.get("E-mail Institucional", ""))
      tels_ex = extrair_telefones_normalizados(
          ex.get("Telefone / WhatsApp", "")
      )

      mesmo_org = bool(org_n and org_ex and org_n == org_ex)
      mesmo_mail = bool(mails_n and mails_ex and (mails_n & mails_ex))
      mesmo_tel = bool(tels_n and tels_ex and (tels_n & tels_ex))

      if (mesmo_org and (mesmo_mail or mesmo_tel)) or (
          mesmo_mail and mesmo_tel
      ):
        duplicados.append(
            f"Linha {idx + 1}: {r.get('Órgão / Instituição', '')}"
        )
        break
  return duplicados


def renderizar_cartao_contato(row: pd.Series, indice_global: int):
  orgao = limpar_valor(row.get("Órgão / Instituição", ""))
  cargo = limpar_valor(row.get("Cargo / Função", ""))
  autoridade = limpar_valor(row.get("Nome da Autoridade", ""))
  telefone = limpar_valor(row.get("Telefone / WhatsApp", ""))
  email = limpar_valor(row.get("E-mail Institucional", ""))
  endereco = limpar_valor(row.get("Endereço / Local", ""))
  obs = limpar_valor(row.get("Observações", ""))
  wa_link = montar_link_whatsapp(telefone)

  titulo_cartao = orgao or autoridade or cargo or telefone or email or "Contato"

  badges = []
  if cargo or autoridade:
    badges.append('<span class="teo-badge b-cargo">👤 Autoridade</span>')
  if telefone:
    badges.append('<span class="teo-badge b-tel">📞 Telefone</span>')
  if email:
    badges.append('<span class="teo-badge b-mail">✉️ E-mail</span>')
  if endereco:
    badges.append('<span class="teo-badge b-local">📍 Endereço</span>')

  linhas_html = []
  if cargo and autoridade:
    linhas_html.append(
        f'<div class="teo-info-row"><strong>Cargo/Setor:</strong> {escapar_html(cargo)} — <strong>{escapar_html(autoridade)}</strong></div>'
    )
  elif autoridade:
    linhas_html.append(
        f'<div class="teo-info-row"><strong>Autoridade:</strong> {escapar_html(autoridade)}</div>'
    )
  elif cargo:
    linhas_html.append(
        f'<div class="teo-info-row"><strong>Cargo/Setor:</strong> {escapar_html(cargo)}</div>'
    )

  if endereco:
    linhas_html.append(
        f'<div class="teo-info-row"><strong>📍 Local:</strong> {escapar_html(endereco)}</div>'
    )
  if telefone:
    linhas_html.append(
        f'<div class="teo-info-row"><strong>📞 Telefone:</strong> {escapar_html(telefone)}</div>'
    )
  if email:
    linhas_html.append(
        f'<div class="teo-info-row"><strong>✉️ E-mail:</strong> {escapar_html(email)}</div>'
    )

  acoes = []
  if wa_link:
    acoes.append(
        f'<a class="teo-btn-wa" href="{wa_link}" target="_blank" rel="noopener noreferrer">💬 Abrir WhatsApp</a>'
    )
  if email:
    primeiro_email = email.split(",")[0].strip()
    acoes.append(
        f'<a class="teo-btn-mail" href="mailto:{escapar_html(primeiro_email)}">✉️ Enviar E-mail</a>'
    )

  acoes_html = (
      f'<div class="teo-actions">{"".join(acoes)}</div>' if acoes else ""
  )
  obs_html = (
      f'<div class="teo-obs">💡 <strong>Observações:</strong> {escapar_html(obs)}</div>'
      if obs
      else ""
  )

  st.markdown(
      f"""
      <div class="teo-card">
          <div class="teo-card-top">
              <div class="teo-card-title">🏢 {escapar_html(titulo_cartao)}</div>
              <div class="teo-badges">{"".join(badges)}</div>
          </div>
          {"".join(linhas_html)}
          {acoes_html}
          {obs_html}
      </div>
      """,
      unsafe_allow_html=True,
  )
  with st.expander(f"📋 Copiar contato completo #{indice_global}"):
    st.code(formatar_contato_copiar(row), language="text")


def limpar_busca_callback():
  st.session_state["busca_termo"] = ""
  st.session_state["pagina_atual_teo"] = 1


def atualizar_dados_callback():
  st.cache_data.clear()


df_base = carregar_dados()

if "teo_msg_sucesso" in st.session_state:
  st.success(st.session_state.pop("teo_msg_sucesso"))

aba_consulta, aba_alimentador, aba_editar = st.tabs([
    "🔍 Triagem e Consulta Rápida",
    "⚡ Téo — Alimentador de Endereços e Contatos",
    "✏️ Editar, Excluir e Duplicados",
])

with aba_consulta:
  if not df_base.empty:
    if "busca_termo" not in st.session_state:
      st.session_state["busca_termo"] = ""
    if "pagina_atual_teo" not in st.session_state:
      st.session_state["pagina_atual_teo"] = 1

    col_busca, col_filtro, col_ordem, col_limpar, col_atualizar = st.columns(
        [3.6, 1.8, 1.8, 1.0, 1.1]
    )
    with col_busca:
      termo = st.text_input(
          "🔍 Pesquisar Órgão, Autoridade, Telefone ou Local:",
          key="busca_termo",
          placeholder="Ex: forum, 3a vara, luziania, delegacia...",
      )
    with col_filtro:
      filtro_tipo = st.selectbox(
          "Filtrar por:",
          ["Todos", "Com Telefone", "Com E-mail", "Com Endereço"],
          key="filtro_tipo_teo",
      )
    with col_ordem:
      ordem_exibicao = st.selectbox(
          "Ordenar:",
          ["Mais recentes primeiro", "Ordem da planilha"],
          key="ordem_teo",
      )
    with col_limpar:
      st.write("")
      st.write("")
      st.button("🧹 Limpar", on_click=limpar_busca_callback, use_container_width=True)
    with col_atualizar:
      st.write("")
      st.write("")
      st.button("🔄 Atualizar", on_click=atualizar_dados_callback, use_container_width=True)

    df_filtrado = df_base
    if termo:
      mask = df_filtrado["_busca_norm"].apply(
          lambda alvo: corresponde_alvo_normalizado(alvo, termo)
      )
      df_filtrado = df_filtrado[mask]

    if filtro_tipo == "Com Telefone":
      df_filtrado = df_filtrado[df_filtrado["Telefone / WhatsApp"] != ""]
    elif filtro_tipo == "Com E-mail":
      df_filtrado = df_filtrado[df_filtrado["E-mail Institucional"] != ""]
    elif filtro_tipo == "Com Endereço":
      df_filtrado = df_filtrado[df_filtrado["Endereço / Local"] != ""]

    if ordem_exibicao == "Mais recentes primeiro" and "_linha_sheet" in df_filtrado.columns:
      df_filtrado = df_filtrado.sort_values(by="_linha_sheet", ascending=False)

    total_reg = len(df_filtrado)
    com_email = int((df_filtrado["E-mail Institucional"] != "").sum())
    com_tel = int((df_filtrado["Telefone / WhatsApp"] != "").sum())
    com_local = int((df_filtrado["Endereço / Local"] != "").sum())

    st.markdown(
        f"""
        <div class="teo-kpi-grid">
            <div class="teo-kpi-card kpi-accent-blue">
                <div class="teo-kpi-label">🏛️ Registros encontrados</div>
                <div class="teo-kpi-value">{total_reg}</div>
            </div>
            <div class="teo-kpi-card kpi-accent-amber">
                <div class="teo-kpi-label">✉️ Com e-mail</div>
                <div class="teo-kpi-value">{com_email}</div>
            </div>
            <div class="teo-kpi-card kpi-accent-green">
                <div class="teo-kpi-label">📞 Com telefone</div>
                <div class="teo-kpi-value">{com_tel}</div>
            </div>
            <div class="teo-kpi-card kpi-accent-purple">
                <div class="teo-kpi-label">📍 Com endereço</div>
                <div class="teo-kpi-value">{com_local}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if total_reg == 0:
      st.warning("Nenhum contato encontrado para esse filtro.")
    else:
      total_paginas = max(1, math.ceil(total_reg / ITENS_POR_PAGINA))
      if st.session_state["pagina_atual_teo"] > total_paginas:
        st.session_state["pagina_atual_teo"] = 1

      col_p1, col_p2, col_p3 = st.columns([2, 3, 2])
      with col_p1:
        if st.button(
            "⬅️ Anterior",
            disabled=st.session_state["pagina_atual_teo"] <= 1,
            use_container_width=True,
        ):
          st.session_state["pagina_atual_teo"] -= 1
          st.rerun()
      with col_p2:
        inicio_idx = (st.session_state["pagina_atual_teo"] - 1) * ITENS_POR_PAGINA
        fim_idx = min(inicio_idx + ITENS_POR_PAGINA, total_reg)
        st.markdown(
            f"<div style='text-align:center; padding-top:6px; color:#475569; font-weight:600;'>"
            f"Página {st.session_state['pagina_atual_teo']} de {total_paginas} "
            f"• Exibindo {inicio_idx + 1}–{fim_idx} de {total_reg}</div>",
            unsafe_allow_html=True,
        )
      with col_p3:
        if st.button(
            "Próxima ➡️",
            disabled=st.session_state["pagina_atual_teo"] >= total_paginas,
            use_container_width=True,
        ):
          st.session_state["pagina_atual_teo"] += 1
          st.rerun()

      st.markdown("")
      df_pagina = df_filtrado.iloc[inicio_idx:fim_idx]

      col_esq, col_dir = st.columns(2, gap="medium")
      for pos_local, (_, row) in enumerate(df_pagina.iterrows()):
        indice_global = inicio_idx + pos_local + 1
        alvo_col = col_esq if pos_local % 2 == 0 else col_dir
        with alvo_col:
          renderizar_cartao_contato(row, indice_global)
  else:
    st.info("Nenhum registro carregado no momento.")

with aba_alimentador:
  st.subheader("⚡ Téo — Triar Lista, PDF, Word ou Múltiplas Imagens")
  if verificar_acesso_admin("alimentador"):
    st.markdown(
        "Envie **várias imagens (JPG/PNG)**, **PDFs** ou **Word (.docx)** de"
        " uma só vez, ou cole a lista bruta abaixo. O **Téo** separa cada"
        " contato em uma linha própria e **aceita apenas registros com telefone"
        " ou e-mail** (rejeitando automaticamente linhas vazias)."
    )

    arquivos_docs = st.file_uploader(
        "📎 Subir arquivos PDF, Word (.docx) ou várias Imagens (JPG/PNG):",
        type=["pdf", "docx", "jpg", "jpeg", "png"],
        accept_multiple_files=True,
        key="upload_doc_teo",
    )
    texto_entrada = st.text_area(
        "Ou cole sua lista aqui (também serve para revisar ou complementar):",
        height=180,
        key="texto_bruto_teo",
    )

    if st.button("🧪 Téo: Preparar e Conferir Lista", type="primary"):
      try:
        linhas_preparadas = []
        texto_combinado = []
        total_rejeitados_vazios = 0
        avisos_arquivos = []

        if arquivos_docs:
          progresso = st.progress(0)
          total_arqs = len(arquivos_docs)
          for idx_arq, arq_item in enumerate(arquivos_docs, start=1):
            nome_up = (arq_item.name or "").lower()
            if nome_up.endswith((".jpg", ".jpeg", ".png")):
              with st.spinner(
                  f"🤖 Téo (Gemini) lendo imagem {idx_arq}/{total_arqs}:"
                  f" {arq_item.name}..."
              ):
                linhas_img, rej_img, erro_img = extrair_contatos_imagem_gemini(
                    arq_item
                )
              total_rejeitados_vazios += rej_img
              if erro_img:
                avisos_arquivos.append(erro_img)
              else:
                linhas_preparadas.extend(linhas_img)
            else:
              texto_arq, erro_arq = extrair_texto_arquivo_enviado(arq_item)
              if erro_arq:
                avisos_arquivos.append(f"[{arq_item.name}] {erro_arq}")
              elif texto_arq.strip():
                texto_combinado.append(texto_arq)
            progresso.progress(idx_arq / total_arqs)
          progresso.empty()

        if texto_entrada and texto_entrada.strip():
          texto_combinado.append(texto_entrada.strip())

        texto_final = "\n".join(texto_combinado).strip()
        if texto_final:
          linhas_txt, rej_txt = organizar_e_limpar_lista(texto_final)
          linhas_preparadas.extend(linhas_txt)
          total_rejeitados_vazios += rej_txt

        for av in avisos_arquivos:
          st.warning(av)

        if total_rejeitados_vazios > 0:
          st.info(
              f"🚫 {total_rejeitados_vazios} linha(s) sem telefone e sem e-mail"
              " foram rejeitadas automaticamente."
          )

        if linhas_preparadas:
          df_prev = pd.DataFrame(
              linhas_preparadas,
              columns=["Gravar?"] + COLUNAS_OFICIAIS,
          )
          st.session_state["teo_previa_df"] = df_prev
        elif not arquivos_docs and not texto_final:
          st.warning(
              "Envie um ou mais arquivos (PDF/Word/Imagens) ou cole uma lista"
              " antes de clicar no botão."
          )
        else:
          st.warning(
              "Nenhum contato válido (com telefone ou e-mail) foi encontrado no"
              " conteúdo enviado."
          )
      except Exception as e:
        st.error(f"Erro ao processar entrada: {type(e).__name__}: {e}")
        st.code(traceback.format_exc(), language="text")

    if "teo_previa_df" in st.session_state and not st.session_state[
        "teo_previa_df"
    ].empty:
      duplicados = verificar_duplicados(
          st.session_state["teo_previa_df"], df_base
      )
      if duplicados:
        st.warning(
            "⚠️ Possíveis registros já existentes na planilha: "
            + "; ".join(duplicados)
        )

      st.markdown(
          "**Pré-visualização editável** (cada contato em sua própria linha —"
          " apenas linhas com telefone ou e-mail serão gravadas):"
      )
      df_editado = st.data_editor(
          st.session_state["teo_previa_df"],
          use_container_width=True,
          hide_index=True,
          num_rows="dynamic",
          key="editor_previa_teo",
      )

      if st.button("✅ Confirmar e Gravar Linhas Marcadas na Planilha"):
        with st.spinner("Gravando registros selecionados no Google Sheets..."):
          try:
            linhas_para_gravar = []
            ignoradas_sem_contato = 0
            for _, r in df_editado.iterrows():
              if bool(r.get("Gravar?", True)):
                linha_vals = [
                    limpar_valor(r.get(c, "")) for c in COLUNAS_OFICIAIS
                ]
                if not any(linha_vals):
                  continue
                if not tem_contato_valido(linha_vals):
                  ignoradas_sem_contato += 1
                  continue
                linha_vals = garantir_orgao_preenchido(linha_vals)
                linhas_para_gravar.append(linha_vals)

            if not linhas_para_gravar:
              st.warning(
                  "Nenhuma linha válida com telefone ou e-mail marcada para"
                  " gravação."
              )
            else:
              aba_sheet = conectar_planilha()
              aba_sheet.append_rows(
                  linhas_para_gravar,
                  value_input_option="RAW",
                  insert_data_option="INSERT_ROWS",
                  table_range="A5:G5",
              )
              st.cache_data.clear()
              del st.session_state["teo_previa_df"]
              extra_msg = (
                  f" ({ignoradas_sem_contato} linha(s) vazia(s) sem tel/e-mail"
                  " rejeitada(s))"
                  if ignoradas_sem_contato > 0
                  else ""
              )
              st.session_state["teo_msg_sucesso"] = (
                  f"✅ Pronto! {len(linhas_para_gravar)} registro(s) gravado(s)"
                  f" na planilha{extra_msg} e já disponíveis na consulta!"
              )
              st.rerun()
          except Exception as e:
            st.error(f"Erro ao gravar na planilha: {type(e).__name__}: {e}")
            st.code(traceback.format_exc(), language="text")

with aba_editar:
  st.subheader("✏️ Editar, Excluir e Rastrear Duplicados")
  if verificar_acesso_admin("editar"):
    if df_base.empty:
      st.info("Nenhum registro disponível na planilha.")
    else:
      sub_edicao, sub_duplicados = st.tabs([
          "📝 Editar ou Excluir Registro",
          "🔎 Rastrear e Apagar Duplicados",
      ])

      with sub_edicao:
        opcoes_reg = {
            f"Linha {int(r['_linha_sheet'])} — {r['Órgão / Instituição'] or r['Nome da Autoridade'] or r['Telefone / WhatsApp']}"
            + (
                f" ({r['E-mail Institucional']})"
                if r["E-mail Institucional"]
                else ""
            ): int(r["_linha_sheet"])
            for _, r in df_base.iterrows()
        }
        escolha_label = st.selectbox(
            "Selecione o registro:", list(opcoes_reg.keys())
        )
        linha_alvo = opcoes_reg[escolha_label]
        registro_atual = df_base[df_base["_linha_sheet"] == linha_alvo].iloc[0]

        with st.form("form_editar_registro"):
          novo_orgao = st.text_input(
              "Órgão / Instituição",
              value=registro_atual["Órgão / Instituição"],
          )
          col_e1, col_e2 = st.columns(2)
          with col_e1:
            novo_cargo = st.text_input(
                "Cargo / Função", value=registro_atual["Cargo / Função"]
            )
            novo_tel = st.text_input(
                "Telefone / WhatsApp",
                value=registro_atual["Telefone / WhatsApp"],
            )
          with col_e2:
            novo_aut = st.text_input(
                "Nome da Autoridade",
                value=registro_atual["Nome da Autoridade"],
            )
            novo_mail = st.text_input(
                "E-mail Institucional",
                value=registro_atual["E-mail Institucional"],
            )

          novo_end = st.text_input(
              "Endereço / Local", value=registro_atual["Endereço / Local"]
          )
          nova_obs = st.text_area(
              "Observações", value=registro_atual["Observações"], height=80
          )

          salvar_edicao = st.form_submit_button(
              "💾 Salvar Alterações na Planilha", type="primary"
          )

        if salvar_edicao:
          with st.spinner("Atualizando linha no Google Sheets..."):
            try:
              aba_sheet = conectar_planilha()
              valores_atualizados = garantir_orgao_preenchido([
                  novo_orgao.strip(),
                  novo_cargo.strip(),
                  novo_aut.strip(),
                  novo_tel.strip(),
                  novo_mail.strip(),
                  novo_end.strip(),
                  nova_obs.strip(),
              ])
              aba_sheet.update(
                  f"A{linha_alvo}:G{linha_alvo}",
                  [valores_atualizados],
                  value_input_option="RAW",
              )
              st.cache_data.clear()
              st.session_state["teo_msg_sucesso"] = (
                  f"✅ Registro da linha {linha_alvo} atualizado com sucesso!"
              )
              st.rerun()
            except Exception as e:
              st.error(f"Erro ao atualizar registro: {type(e).__name__}: {e}")
              st.code(traceback.format_exc(), language="text")

        st.markdown("---")
        st.markdown("**🗑️ Excluir este registro da planilha**")
        confirmar_exclusao = st.checkbox(
            f"Confirmo que desejo excluir permanentemente o registro da linha"
            f" {linha_alvo} ({registro_atual['Órgão / Instituição']}).",
            key=f"conf_exc_{linha_alvo}",
        )
        if st.button(
            "🗑️ Excluir Registro",
            key=f"btn_exc_{linha_alvo}",
            disabled=not confirmar_exclusao,
        ):
          with st.spinner("Excluindo linha do Google Sheets..."):
            try:
              aba_sheet = conectar_planilha()
              excluir_linhas_planilha(aba_sheet, [linha_alvo])
              st.cache_data.clear()
              st.session_state["teo_msg_sucesso"] = (
                  f"🗑️ Registro da linha {linha_alvo} excluído com sucesso!"
              )
              st.rerun()
            except Exception as e:
              st.error(f"Erro ao excluir registro: {type(e).__name__}: {e}")
              st.code(traceback.format_exc(), language="text")

      with sub_duplicados:
        st.markdown(
            "O **Téo** analisa a planilha separando em dois grupos:\n"
            "1. **🧹 Duplicados Seguros:** mantém sempre o registro **mais"
            " completo** (com telefone + e-mail) e marca para exclusão apenas"
            " cópias **vazias**, **incompletas** ou **com o mesmo número/"
            "e-mail**.\n"
            "2. **⚠️ Análise Manual:** contatos com o **mesmo nome, mas"
            " telefones ou e-mails diferentes** (nunca são excluídos"
            " automaticamente — você analisa e escolhe)."
        )

        if st.button("🔎 1. Varrer e Analisar Duplicados na Planilha", type="primary"):
          df_seg, df_rev = rastrear_duplicados_inteligente(df_base)
          st.session_state["teo_dup_seguros_df"] = df_seg
          st.session_state["teo_dup_revisao_df"] = df_rev

        if "teo_dup_seguros_df" in st.session_state:
          df_seg = st.session_state["teo_dup_seguros_df"]
          df_rev = st.session_state.get("teo_dup_revisao_df", pd.DataFrame())

          st.markdown("---")
          st.markdown("### 🧹 1. Duplicados Seguros (Idênticos, Vazios ou Incompletos)")
          if df_seg.empty:
            st.success(
                "✅ Nenhum duplicado exato ou cópia vazia encontrada!"
            )
          else:
            qtd_sugerida = int(df_seg["Apagar?"].sum())
            st.info(
                f"Encontradas **{qtd_sugerida}** cópia(s) segura(s) para"
                " exclusão (cópias vazias/incompletas ou com mesmo número)."
                " Revise a tabela abaixo se quiser ajustar antes de excluir:"
            )
            df_seg_edit = st.data_editor(
                df_seg,
                use_container_width=True,
                hide_index=True,
                disabled=[
                    "Motivo",
                    "Grupo",
                    "Linha Planilha",
                    "Órgão / Instituição",
                    "Nome da Autoridade",
                    "Telefone / WhatsApp",
                    "E-mail Institucional",
                    "Endereço / Local",
                ],
                key="editor_dup_seguros_teo",
            )

            confirmar_seguros = st.checkbox(
                "Confirmo a exclusão das cópias marcadas em 'Apagar?' na"
                " tabela de Duplicados Seguros acima.",
                key="conf_seguros_dup",
            )
            if st.button(
                "🗑️ Excluir Duplicados Seguros Marcados",
                type="primary",
                disabled=not confirmar_seguros,
            ):
              linhas_apagar = [
                  int(r["Linha Planilha"])
                  for _, r in df_seg_edit.iterrows()
                  if bool(r.get("Apagar?", False))
              ]
              if not linhas_apagar:
                st.warning("Nenhuma linha marcada em Apagar?.")
              else:
                with st.spinner("Removendo cópias duplicadas da planilha..."):
                  try:
                    aba_sheet = conectar_planilha()
                    excluir_linhas_planilha(aba_sheet, linhas_apagar)
                    st.cache_data.clear()
                    del st.session_state["teo_dup_seguros_df"]
                    if "teo_dup_revisao_df" in st.session_state:
                      del st.session_state["teo_dup_revisao_df"]
                    st.session_state["teo_msg_sucesso"] = (
                        f"🧹 Limpeza concluída! {len(linhas_apagar)} cópia(s)"
                        " duplicada(s)/vazia(s) excluída(s) da planilha."
                    )
                    st.rerun()
                  except Exception as e:
                    st.error(
                        f"Erro ao apagar duplicados: {type(e).__name__}: {e}"
                    )
                    st.code(traceback.format_exc(), language="text")

          st.markdown("---")
          st.markdown(
              "### ⚠️ 2. Análise Manual (Mesmo Nome com Números Diferentes ou"
              " Sem Contato)"
          )
          if df_rev.empty:
            st.success(
                "✅ Nenhum conflito de mesmo nome com telefones diferentes!"
            )
          else:
            st.warning(
                "Estes contatos **NÃO** são apagados automaticamente porque"
                " têm telefones/e-mails diferentes (ou estão sem contato"
                " isolados). Marque manualmente em **Apagar?** apenas os que"
                " você realmente quiser excluir:"
            )
            df_rev_edit = st.data_editor(
                df_rev,
                use_container_width=True,
                hide_index=True,
                disabled=[
                    "Motivo",
                    "Grupo",
                    "Linha Planilha",
                    "Órgão / Instituição",
                    "Nome da Autoridade",
                    "Telefone / WhatsApp",
                    "E-mail Institucional",
                    "Endereço / Local",
                ],
                key="editor_dup_revisao_teo",
            )

            confirmar_revisao = st.checkbox(
                "Revisei os números/e-mails acima e confirmo a exclusão apenas"
                " das linhas que marquei em 'Apagar?'.",
                key="conf_revisao_dup",
            )
            if st.button(
                "🗑️ Excluir Itens Selecionados da Análise Manual",
                disabled=not confirmar_revisao,
            ):
              linhas_rev_apagar = [
                  int(r["Linha Planilha"])
                  for _, r in df_rev_edit.iterrows()
                  if bool(r.get("Apagar?", False))
              ]
              if not linhas_rev_apagar:
                st.warning("Nenhuma linha marcada em Apagar? na análise manual.")
              else:
                with st.spinner("Excluindo registros selecionados..."):
                  try:
                    aba_sheet = conectar_planilha()
                    excluir_linhas_planilha(aba_sheet, linhas_rev_apagar)
                    st.cache_data.clear()
                    del st.session_state["teo_dup_seguros_df"]
                    del st.session_state["teo_dup_revisao_df"]
                    st.session_state["teo_msg_sucesso"] = (
                        f"🗑️ {len(linhas_rev_apagar)} registro(s) da análise"
                        " manual excluído(s) da planilha!"
                    )
                    st.rerun()
                  except Exception as e:
                    st.error(
                        f"Erro ao excluir selecionados: {type(e).__name__}: {e}"
                    )
                    st.code(traceback.format_exc(), language="text")

st.markdown(
    """
    <div class="teo-footer">
        Criado por Nilton R Silva • Téo — Triagem e Endereços Oficiais
    </div>
    """,
    unsafe_allow_html=True,
)

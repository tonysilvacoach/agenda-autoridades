import difflib
import io
import json
import math
import re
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


@st.cache_data(ttl=60, show_spinner=False)
def carregar_dados():
  try:
    df = pd.read_csv(SHEET_URL, skiprows=4)
    df.columns = [str(c).strip() for c in df.columns]
    if "Órgão / Instituição" not in df.columns and len(df.columns) > 0:
      df = df.rename(columns={df.columns[0]: "Órgão / Instituição"})
    df["_linha_sheet"] = df.index + HEADER_ROW_INDEX + 1
    df = df.dropna(subset=["Órgão / Instituição"]).copy()
    for col in COLUNAS_OFICIAIS:
      if col not in df.columns:
        df[col] = ""
      df[col] = df[col].apply(limpar_valor)
    df = df[df["Órgão / Instituição"] != ""].copy()

    df["_busca_norm"] = df.apply(
        lambda r: normalizar_busca(
            " ".join(limpar_valor(r[c]) for c in COLUNAS_OFICIAIS)
        ),
        axis=1,
    )
    return df
  except Exception as e:
    st.error(f"Erro ao carregar dados: {e}")
    return pd.DataFrame(columns=COLUNAS_OFICIAIS + ["_busca_norm"])


def rastrear_duplicados_na_base(df: pd.DataFrame) -> pd.DataFrame:
  if df.empty or len(df) < 2:
    return pd.DataFrame()

  colunas_chave = [
      "Órgão / Instituição",
      "Cargo / Função",
      "Nome da Autoridade",
      "Telefone / WhatsApp",
      "E-mail Institucional",
      "Endereço / Local",
  ]

  mapa_grupo = {}
  for _, row in df.iterrows():
    chave_exata = tuple(normalizar_busca(row.get(c, "")) for c in colunas_chave)
    if any(chave_exata):
      mapa_grupo.setdefault(chave_exata, []).append(row)

  linhas_resultado = []
  grupo_contador = 0

  for _, rows_iguais in mapa_grupo.items():
    if len(rows_iguais) > 1:
      grupo_contador += 1
      for pos_no_grupo, r in enumerate(rows_iguais):
        linhas_resultado.append({
            "Apagar?": pos_no_grupo > 0,
            "Grupo": f"Igual #{grupo_contador}",
            "Linha Planilha": int(r["_linha_sheet"]),
            "Órgão / Instituição": r["Órgão / Instituição"],
            "Nome da Autoridade": r["Nome da Autoridade"],
            "Telefone / WhatsApp": r["Telefone / WhatsApp"],
            "E-mail Institucional": r["E-mail Institucional"],
            "Endereço / Local": r["Endereço / Local"],
        })

  return pd.DataFrame(linhas_resultado)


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


def extrair_contatos_imagem_gemini(arquivo_up) -> tuple[list, str]:
  api_key = ""
  try:
    if "gemini_api_key" in st.secrets:
      api_key = str(st.secrets["gemini_api_key"]).strip()
  except Exception:
    pass

  if not api_key:
    return [], (
        "Chave 'gemini_api_key' não configurada nos Secrets do Streamlit."
    )

  dados = arquivo_up.getvalue()
  if not dados:
    return [], "A imagem enviada está vazia."

  nome = (arquivo_up.name or "").lower()
  mime_type = "image/png" if nome.endswith(".png") else "image/jpeg"

  prompt = (
      "Extraia TODOS os contatos, órgãos, autoridades, telefones, e-mails e"
      " endereços visíveis nesta imagem. Retorne EXCLUSIVAMENTE um JSON válido"
      " no formato de lista de objetos, onde cada objeto tenha exatamente estas"
      ' chaves: "Órgão / Instituição", "Cargo / Função", "Nome da Autoridade",'
      ' "Telefone / WhatsApp", "E-mail Institucional", "Endereço / Local",'
      ' "Observações". Use string vazia "" para campos não encontrados.'
  )

  client = genai.Client(api_key=api_key)
  response = client.models.generate_content(
      model="gemini-3.5-flash-lite",
      contents=[
          types.Part.from_bytes(data=dados, mime_type=mime_type),
          prompt,
      ],
      config=types.GenerateContentConfig(
          response_mime_type="application/json",
          temperature=0.1,
      ),
  )

  itens = json.loads(response.text)
  if isinstance(itens, dict):
    itens = [itens]

  linhas = []
  for item in itens:
    if not isinstance(item, dict):
      continue
    vals = [limpar_valor(item.get(c, "")) for c in COLUNAS_OFICIAIS]
    if any(vals):
      linhas.append([True] + vals)

  if not linhas:
    return [], "Nenhum contato foi identificado nesta imagem."
  return linhas, ""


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

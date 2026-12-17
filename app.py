import difflib
import io
import json
import re
import traceback
import unicodedata
from docx import Document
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
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}

    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
    }

    .teo-banner {
        background: linear-gradient(135deg, #0b1324 0%, #162447 55%, #1f4068 100%);
        color: #f8fafc;
        padding: 22px 26px;
        border-radius: 16px;
        border: 1px solid rgba(56, 189, 248, 0.28);
        border-left: 7px solid #38bdf8;
        box-shadow: 0 10px 25px rgba(2, 6, 23, 0.22);
        margin-bottom: 18px;
    }
    .teo-banner-tag {
        display: inline-block;
        background: rgba(56, 189, 248, 0.16);
        color: #7dd3fc;
        border: 1px solid rgba(125, 211, 252, 0.35);
        font-size: 0.78rem;
        font-weight: 600;
        padding: 3px 10px;
        border-radius: 999px;
        margin-bottom: 8px;
        letter-spacing: 0.3px;
    }
    .teo-banner h2 {
        margin: 0 0 6px 0;
        color: #ffffff;
        font-size: 1.65rem;
        font-weight: 700;
    }
    .teo-banner p {
        margin: 0;
        color: #cbd5e1;
        font-size: 0.96rem;
    }

    .teo-card-header {
        display: flex;
        flex-wrap: wrap;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        margin-bottom: 8px;
    }
    .teo-orgao-titulo {
        font-size: 1.18rem;
        font-weight: 700;
        color: #f1f5f9;
        margin: 0;
    }
    .teo-badges {
        display: flex;
        flex-wrap: wrap;
        gap: 6px;
    }
    .teo-badge {
        font-size: 0.75rem;
        font-weight: 600;
        padding: 3px 9px;
        border-radius: 999px;
        border: 1px solid transparent;
    }
    .badge-cargo {
        background: rgba(56, 189, 248, 0.14);
        color: #7dd3fc;
        border-color: rgba(56, 189, 248, 0.3);
    }
    .badge-tel {
        background: rgba(34, 197, 94, 0.14);
        color: #86efac;
        border-color: rgba(34, 197, 94, 0.3);
    }
    .badge-email {
        background: rgba(250, 204, 21, 0.14);
        color: #fde047;
        border-color: rgba(250, 204, 21, 0.3);
    }
    .badge-local {
        background: rgba(168, 85, 247, 0.14);
        color: #d8b4fe;
        border-color: rgba(168, 85, 247, 0.3);
    }

    .teo-meta-linha {
        color: #e2e8f0;
        font-size: 0.94rem;
        margin: 4px 0;
    }
    .teo-meta-rotulo {
        color: #94a3b8;
        font-weight: 600;
    }

    .teo-obs-box {
        background: rgba(15, 23, 42, 0.65);
        border-left: 3px solid #38bdf8;
        padding: 8px 12px;
        border-radius: 8px;
        color: #cbd5e1;
        font-size: 0.88rem;
        margin-top: 8px;
    }

    .teo-footer {
        margin-top: 32px;
        padding-top: 16px;
        border-top: 1px solid #334155;
        text-align: center;
        color: #94a3b8;
        font-size: 0.88rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="teo-banner">
        <div class="teo-banner-tag">DIRETORIO &amp; TRIAGEM OFICIAL</div>
        <h2>🤖 Téo — Triagem e Endereços Oficiais</h2>
        <p>Consulta rápida, triagem inteligente de listas, PDF e Word, rastreio de duplicados e edição direta</p>
    </div>
    """,
    unsafe_allow_html=True,
)

SHEET_ID = "1PWxjWALBtB_SNNHIwPErRu5mVn5PEkZv3B8MEP79Hfg"
SHEET_URL = (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv"
)
HEADER_ROW_INDEX = 5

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
  # Exclui de baixo para cima para que os índices superiores não mudem durante a remoção.
  for linha_num in sorted(set(int(x) for x in linhas_indices), reverse=True):
    if linha_num >= HEADER_ROW_INDEX + 1:
      aba_sheet.delete_rows(linha_num)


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

  registros = []
  for _, row in df.iterrows():
    org_n = normalizar_busca(row.get("Órgão / Instituição", ""))
    aut_n = normalizar_busca(row.get("Nome da Autoridade", ""))
    mail_n = normalizar_busca(row.get("E-mail Institucional", ""))
    tel_digitos = re.sub(r"\D", "", str(row.get("Telefone / WhatsApp", "")))
    tel_key = tel_digitos[-8:] if len(tel_digitos) >= 8 else ""

    chaves = []
    if org_n and aut_n:
      chaves.append(f"org_aut:{org_n}|{aut_n}")
    elif org_n and mail_n:
      chaves.append(f"org_mail:{org_n}|{mail_n}")
    elif org_n and tel_key:
      chaves.append(f"org_tel:{org_n}|{tel_key}")

    if mail_n:
      chaves.append(f"mail:{mail_n}")
    if tel_key:
      chaves.append(f"tel:{tel_key}")

    registros.append({
        "row": row,
        "chaves": chaves,
        "org_n": org_n,
    })

  # Agrupa por chaves exatas (e-mail, telefone ou combinação órgão + autoridade/contato)
  mapa_grupo = {}
  for idx_reg, item in enumerate(registros):
    for ch in item["chaves"]:
      mapa_grupo.setdefault(ch, []).append(idx_reg)

  grupos_duplicados = [
      indices for indices in mapa_grupo.values() if len(indices) > 1
  ]
  if not grupos_duplicados:
    return pd.DataFrame()

  # Une grupos que compartilham registros
  visitados = set()
  linhas_resultado = []
  grupo_contador = 0

  for inicio in sorted({i for grp in grupos_duplicados for i in grp}):
    if inicio in visitados:
      continue
    pilha = [inicio]
    componente = set()
    while pilha:
      atual = pilha.pop()
      if atual in componente:
        continue
      componente.add(atual)
      for grp in grupos_duplicados:
        if atual in grp:
          for viz in grp:
            if viz not in componente:
              pilha.append(viz)

    visitados.update(componente)
    grupo_contador += 1
    ordenados = sorted(componente)

    # Marca por padrão a partir do 2º registro do grupo para facilitar limpeza rápida
    for pos_no_grupo, idx_reg in enumerate(ordenados):
      r = registros[idx_reg]["row"]
      sugestao_apagar = pos_no_grupo > 0
      linhas_resultado.append({
          "Apagar?": sugestao_apagar,
          "Grupo": f"Duplicado #{grupo_contador}",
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
  return "", "Formato não suportado. Envie um arquivo .pdf ou .docx."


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


def organizar_e_limpar_lista(texto_bruto: str) -> list:
  linhas_raw = [l.strip() for l in texto_bruto.splitlines() if l.strip()]
  linhas_unidas = []

  regex_email = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
  regex_telefone = re.compile(
      r"(?:\+?55\s*)?(?:\(?\d{2}\)?\s*)?\d{4,5}-?\d{4}"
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

  for linha in linhas_unidas:
    emails = regex_email.findall(linha)
    email_str = ", ".join(dict.fromkeys(emails))
    sem_email = regex_email.sub("", linha)

    telefones = regex_telefone.findall(sem_email)
    tel_str = " / ".join(dict.fromkeys([t.strip() for t in telefones]))
    sem_tel = regex_telefone.sub("", sem_email)

    orgao, cargo, autoridade, endereco, obs = separar_local_e_orgao(sem_tel)

    if orgao or email_str or tel_str:
      novas_linhas.append([
          True,
          orgao,
          cargo,
          autoridade,
          tel_str,
          email_str,
          endereco,
          obs,
      ])

  return novas_linhas


def verificar_duplicados(
    linhas_df: pd.DataFrame, df_existente: pd.DataFrame
) -> list:
  if df_existente.empty or linhas_df.empty:
    return []
  duplicados = []
  for idx, r in linhas_df.iterrows():
    org_n = normalizar_busca(r.get("Órgão / Instituição", ""))
    mail_n = normalizar_busca(r.get("E-mail Institucional", ""))
    tel_n = re.sub(r"\D", "", str(r.get("Telefone / WhatsApp", "")))

    for _, ex in df_existente.iterrows():
      org_ex = normalizar_busca(ex.get("Órgão / Instituição", ""))
      mail_ex = normalizar_busca(ex.get("E-mail Institucional", ""))
      tel_ex = re.sub(r"\D", "", str(ex.get("Telefone / WhatsApp", "")))

      mesmo_org = bool(org_n and org_ex and org_n == org_ex)
      mesmo_mail = bool(mail_n and mail_ex and mail_n in mail_ex)
      mesmo_tel = bool(tel_n and tel_ex and len(tel_n) >= 8 and tel_n in tel_ex)

      if (mesmo_org and (mesmo_mail or mesmo_tel)) or (mesmo_mail and mesmo_tel):
        duplicados.append(
            f"Linha {idx + 1}: {r.get('Órgão / Instituição', '')}"
        )
        break
  return duplicados


def limpar_busca_callback():
  st.session_state["busca_termo"] = ""


def atualizar_dados_callback():
  st.cache_data.clear()


df_base = carregar_dados()

aba_consulta, aba_alimentador, aba_editar = st.tabs([
    "🔍 Triagem e Consulta Rápida",
    "⚡ Téo — Alimentador de Endereços e Contatos",
    "✏️ Editar, Excluir e Duplicados",
])

with aba_consulta:
  if not df_base.empty:
    if "busca_termo" not in st.session_state:
      st.session_state["busca_termo"] = ""

    col_busca, col_limpar, col_atualizar = st.columns([5, 1, 1])
    with col_busca:
      termo = st.text_input(
          "🔍 Pesquisar Órgão, Autoridade, Cargo ou Local:",
          key="busca_termo",
          placeholder="Ex: forum, 3a vara, luziania, delegacia...",
      )
    with col_limpar:
      st.write("")
      st.write("")
      st.button("🧹 Limpar", on_click=limpar_busca_callback)
    with col_atualizar:
      st.write("")
      st.write("")
      st.button("🔄 Atualizar", on_click=atualizar_dados_callback)

    if termo:
      mask = df_base["_busca_norm"].apply(
          lambda alvo: corresponde_alvo_normalizado(alvo, termo)
      )
      df_filtrado = df_base[mask]
    else:
      df_filtrado = df_base

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Registros encontrados", len(df_filtrado))
    m2.metric(
        "Com e-mail",
        int((df_filtrado["E-mail Institucional"] != "").sum()),
    )
    m3.metric(
        "Com telefone",
        int((df_filtrado["Telefone / WhatsApp"] != "").sum()),
    )
    m4.metric(
        "Com local/endereço",
        int((df_filtrado["Endereço / Local"] != "").sum()),
    )

    st.markdown("---")

    for pos, (_, row) in enumerate(df_filtrado.iterrows()):
      orgao = limpar_valor(row.get("Órgão / Instituição", ""))
      cargo = limpar_valor(row.get("Cargo / Função", ""))
      autoridade = limpar_valor(row.get("Nome da Autoridade", ""))
      telefone = limpar_valor(row.get("Telefone / WhatsApp", ""))
      email = limpar_valor(row.get("E-mail Institucional", ""))
      endereco = limpar_valor(row.get("Endereço / Local", ""))
      obs = limpar_valor(row.get("Observações", ""))
      wa_link = montar_link_whatsapp(telefone)

      badges_html = []
      if cargo or autoridade:
        badges_html.append(
            '<span class="teo-badge badge-cargo">👤 Autoridade / Setor</span>'
        )
      if telefone:
        badges_html.append(
            '<span class="teo-badge badge-tel">📞 Telefone</span>'
        )
      if email:
        badges_html.append(
            '<span class="teo-badge badge-email">✉️ E-mail</span>'
        )
      if endereco:
        badges_html.append(
            '<span class="teo-badge badge-local">📍 Endereço</span>'
        )

      with st.container(border=True):
        st.markdown(
            f"""
            <div class="teo-card-header">
                <div class="teo-orgao-titulo">🏢 {escapar_html(orgao)}</div>
                <div class="teo-badges">{"".join(badges_html)}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if cargo and autoridade:
          st.markdown(
              f'<div class="teo-meta-linha"><span class="teo-meta-rotulo">Cargo/Setor:</span> {escapar_html(cargo)} — <em>{escapar_html(autoridade)}</em></div>',
              unsafe_allow_html=True,
          )
        elif autoridade:
          st.markdown(
              f'<div class="teo-meta-linha"><span class="teo-meta-rotulo">Referência/Autoridade:</span> <em>{escapar_html(autoridade)}</em></div>',
              unsafe_allow_html=True,
          )
        elif cargo:
          st.markdown(
              f'<div class="teo-meta-linha"><span class="teo-meta-rotulo">Cargo/Setor:</span> {escapar_html(cargo)}</div>',
              unsafe_allow_html=True,
          )

        if endereco:
          st.markdown(
              f'<div class="teo-meta-linha"><span class="teo-meta-rotulo">📍 Local:</span> {escapar_html(endereco)}</div>',
              unsafe_allow_html=True,
          )

        col1, col2 = st.columns(2)
        with col1:
          if telefone:
            if wa_link:
              st.markdown(
                  f"📞 **Telefone:** {telefone} • [💬 WhatsApp]({wa_link})"
              )
            else:
              st.write(f"📞 **Telefone:** {telefone}")
        with col2:
          if email:
            st.markdown(f"✉️ **E-mail:** [{email}](mailto:{email})")

        if obs:
          st.markdown(
              f'<div class="teo-obs-box">💡 <strong>Observações:</strong> {escapar_html(obs)}</div>',
              unsafe_allow_html=True,
          )

        with st.expander(f"📋 Copiar contato rápido #{pos + 1}"):
          st.code(formatar_contato_copiar(row), language="text")
  else:
    st.info("Nenhum registro carregado no momento.")

with aba_alimentador:
  st.subheader("⚡ Téo — Triar Lista, PDF ou Word e Gravar na Planilha")
  if verificar_acesso_admin("alimentador"):
    st.markdown(
        "Envie um arquivo **PDF** ou **Word (.docx)**, ou cole a lista bruta"
        " abaixo. O **Téo** extrai o texto, organiza os campos e monta uma"
        " tabela editável antes de gravar."
    )

    arquivo_doc = st.file_uploader(
        "📎 Subir arquivo PDF ou Word (.docx):",
        type=["pdf", "docx"],
        key="upload_doc_teo",
    )
    texto_entrada = st.text_area(
        "Ou cole sua lista aqui (também serve para revisar o texto extraído):",
        height=180,
        key="texto_bruto_teo",
    )

    if st.button("🧪 Téo: Preparar e Conferir Lista", type="primary"):
      try:
        texto_combinado = []
        if arquivo_doc is not None:
          texto_arq, erro_arq = extrair_texto_arquivo_enviado(arquivo_doc)
          if erro_arq:
            st.warning(erro_arq)
          elif texto_arq.strip():
            texto_combinado.append(texto_arq)

        if texto_entrada and texto_entrada.strip():
          texto_combinado.append(texto_entrada.strip())

        texto_final = "\n".join(texto_combinado).strip()
        if texto_final:
          linhas_preparadas = organizar_e_limpar_lista(texto_final)
          if linhas_preparadas:
            df_prev = pd.DataFrame(
                linhas_preparadas,
                columns=["Gravar?"] + COLUNAS_OFICIAIS,
            )
            st.session_state["teo_previa_df"] = df_prev
          else:
            st.warning(
                "Não foi possível identificar registros válidos no conteúdo"
                " informado."
            )
        else:
          st.warning(
              "Envie um arquivo PDF/Word ou cole uma lista antes de clicar no"
              " botão."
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
          "**Pré-visualização editável** (você pode ajustar qualquer campo ou"
          " desmarcar `Gravar?` antes de salvar):"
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
            for _, r in df_editado.iterrows():
              if bool(r.get("Gravar?", True)):
                linha_vals = [
                    limpar_valor(r.get(c, "")) for c in COLUNAS_OFICIAIS
                ]
                if any(linha_vals):
                  linhas_para_gravar.append(linha_vals)

            if not linhas_para_gravar:
              st.warning("Nenhuma linha marcada para gravação.")
            else:
              aba_sheet = conectar_planilha()
              aba_sheet.append_rows(
                  linhas_para_gravar, value_input_option="USER_ENTERED"
              )
              st.cache_data.clear()
              del st.session_state["teo_previa_df"]
              st.success(
                  f"✅ Pronto! {len(linhas_para_gravar)} registro(s) gravado(s)"
                  " diretamente na planilha!"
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
            f"Linha {int(r['_linha_sheet'])} — {r['Órgão / Instituição']}"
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
              valores_atualizados = [
                  novo_orgao.strip(),
                  novo_cargo.strip(),
                  novo_aut.strip(),
                  novo_tel.strip(),
                  novo_mail.strip(),
                  novo_end.strip(),
                  nova_obs.strip(),
              ]
              aba_sheet.update(
                  f"A{linha_alvo}:G{linha_alvo}",
                  [valores_atualizados],
                  value_input_option="USER_ENTERED",
              )
              st.cache_data.clear()
              st.success(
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
              st.success(
                  f"🗑️ Registro da linha {linha_alvo} excluído com sucesso!"
              )
              st.rerun()
            except Exception as e:
              st.error(f"Erro ao excluir registro: {type(e).__name__}: {e}")
              st.code(traceback.format_exc(), language="text")

      with sub_duplicados:
        st.markdown(
            "Rastreia contatos com o mesmo **e-mail**, **telefone** ou"
            " **órgão/autoridade** na planilha. Por padrão, apenas a 2ª"
            " ocorrência em diante vem marcada em `Apagar?` para você manter o"
            " primeiro registro."
        )

        if st.button("🔎 Rastrear Duplicados Agora", type="primary"):
          st.session_state["teo_duplicados_df"] = rastrear_duplicados_na_base(
              df_base
          )

        if "teo_duplicados_df" not in st.session_state:
          st.session_state["teo_duplicados_df"] = rastrear_duplicados_na_base(
              df_base
          )

        df_dup = st.session_state["teo_duplicados_df"]
        if df_dup.empty:
          st.success(
              "✅ Nenhum contato duplicado encontrado. A base já está enxuta!"
          )
        else:
          st.warning(
              f"⚠️ Foram encontradas {len(df_dup)} linhas em grupos de possível"
              " duplicidade."
          )
          df_dup_edit = st.data_editor(
              df_dup,
              use_container_width=True,
              hide_index=True,
              disabled=[
                  "Grupo",
                  "Linha Planilha",
                  "Órgão / Instituição",
                  "Nome da Autoridade",
                  "Telefone / WhatsApp",
                  "E-mail Institucional",
                  "Endereço / Local",
              ],
              key="editor_duplicados_teo",
          )

          confirmar_lote = st.checkbox(
              "Confirmo que desejo excluir da planilha todas as linhas marcadas"
              " como Apagar?.",
              key="conf_lote_dup",
          )
          if st.button(
              "🗑️ Apagar Duplicados Marcados",
              disabled=not confirmar_lote,
          ):
            linhas_apagar = [
                int(r["Linha Planilha"])
                for _, r in df_dup_edit.iterrows()
                if bool(r.get("Apagar?", False))
            ]
            if not linhas_apagar:
              st.warning("Nenhuma linha marcada em Apagar?.")
            else:
              with st.spinner("Removendo registros duplicados da planilha..."):
                try:
                  aba_sheet = conectar_planilha()
                  excluir_linhas_planilha(aba_sheet, linhas_apagar)
                  st.cache_data.clear()
                  if "teo_duplicados_df" in st.session_state:
                    del st.session_state["teo_duplicados_df"]
                  st.success(
                      f"🗑️ {len(linhas_apagar)} linha(s) duplicada(s)"
                      " removida(s) da planilha!"
                  )
                  st.rerun()
                except Exception as e:
                  st.error(
                      f"Erro ao apagar duplicados: {type(e).__name__}: {e}"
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

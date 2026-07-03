"""
fetch_empreendimentos.py
Morais Engenharia · Site de Empreendimentos
v4 — Junho 2026

Gera:
  data_emp.json                      — dados para o site
  data_checklists.json               — checklists de aprovacao (Pre-Analise, Analise Definitiva, Contratacao)
  FRE__<NOME>__RV<N>.xlsx            — Ficha Resumo do Empreendimento
  CARTA_PROPOSTA__<NOME>__RV<N>.docx — Carta Proposta CEF
  MEMORIAL_HABITACAO__<NOME>__RV<N>.docx
  MEMORIAL_INFRAESTRUTURA__<NOME>__RV<N>.docx
  QUADROS_ABNT__<NOME>__RV<N>.xlsx   — Quadros NBR 12.721

Segredos necessarios (GitHub Actions Secrets):
  NOTION_TOKEN_EMP       — token do BD EMPREENDIMENTOS (e checklists)
  NOTION_DB_EMP          — ID do BD EMPREENDIMENTOS
  NOTION_TOKEN_UH        — token do BD UNIDADES DO EMPREENDIMENTO
  NOTION_DB_UH           — ID do BD UNIDADES DO EMPREENDIMENTO
  NOTION_TOKEN_CL        — token dos BDs de checklist de aprovacao
  NOTION_DB_PRE_ANALISE  — ID do BD CHECKLIST PRE-ANALISE        (fallback: 387c5ab532d380fcb6d0d2cb563926b6)
  NOTION_DB_ANALISE_DEF  — ID do BD CHECKLIST ANALISE DEFINITIVA (fallback: 387c5ab532d38040b1a4d3d3c4890235)
  NOTION_DB_CONTRATACAO  — ID do BD CHECKLIST CONTRATACAO        (fallback: 387c5ab532d380378ed7ea77833705c3)
  NOTION_DB_PROJETOS     — ID do BD CHECKLIST PROJETOS           (fallback: 388c5ab532d380349718d1defeebdf80)
"""

import os, json, requests, shutil, re, copy, zipfile
from datetime import datetime, date
from xml.sax.saxutils import escape as _xml_escape

# ── Credenciais ───────────────────────────────────────────────────────────────
NOTION_TOKEN = os.environ.get("NOTION_TOKEN_EMP", "")
NOTION_DB    = os.environ.get("NOTION_DB_EMP", "")

# BD de Unidades — token e DB separados
NOTION_TOKEN_UH = os.environ.get("NOTION_TOKEN_UH", "")
NOTION_DB_UH    = os.environ.get("NOTION_DB_UH", "")

# BD de Checklists de Aprovacao — token e DBs proprios
# Os IDs abaixo sao fallback caso o secret nao esteja configurado
NOTION_TOKEN_CL = os.environ.get("NOTION_TOKEN_CL", "")
NOTION_DB_PRE_ANALISE = os.environ.get(
    "NOTION_DB_PRE_ANALISE", "387c5ab532d380fcb6d0d2cb563926b6"
)
NOTION_DB_ANALISE_DEF = os.environ.get(
    "NOTION_DB_ANALISE_DEF", "387c5ab532d38040b1a4d3d3c4890235"
)
NOTION_DB_CONTRATACAO = os.environ.get(
    "NOTION_DB_CONTRATACAO", "387c5ab532d380378ed7ea77833705c3"
)

NOTION_DB_PROJETOS = os.environ.get(
    "NOTION_DB_PROJETOS", "388c5ab532d380349718d1defeebdf80"
)

CHECKLISTS_CONFIG = {
    "pre_analise":  {"db_id": NOTION_DB_PRE_ANALISE,  "label": "PRE-ANALISE"},
    "analise_def":  {"db_id": NOTION_DB_ANALISE_DEF,  "label": "ANALISE DEFINITIVA"},
    "contratacao":  {"db_id": NOTION_DB_CONTRATACAO,   "label": "CONTRATACAO"},
    "projetos":     {"db_id": NOTION_DB_PROJETOS,      "label": "PROJETOS"},
}

# (bloco de debug removido na v4)

def _headers(token):
    return {
        "Authorization": f"Bearer {token}",
        "Content-Type":  "application/json",
        "Notion-Version": "2022-06-28",
    }

HEADERS        = _headers(NOTION_TOKEN)
HEADERS_UH     = _headers(NOTION_TOKEN_UH)
# Checklists usam token proprio (NOTION_TOKEN_CL)
HEADERS_CL     = _headers(NOTION_TOKEN_CL)

# ── Helpers de propriedades Notion ───────────────────────────────────────────

def get_texto(prop):
    if not prop: return ""
    t = prop.get("type", "")
    if t == "title":     items = prop.get("title", [])
    elif t == "rich_text": items = prop.get("rich_text", [])
    else: return ""
    return "".join(i.get("plain_text", "") for i in items).strip()

def get_select(prop):
    if not prop: return ""
    s = prop.get("select")
    return s.get("name", "").strip() if s else ""

def get_numero(prop):
    if not prop: return None
    return prop.get("number")

def get_data(prop):
    if not prop: return ""
    d = prop.get("date")
    return d.get("start", "") if d else ""

def get_texto_ou_select(prop):
    """Lê campo que pode ser rich_text OU select (migração Notion)."""
    if not prop: return ""
    t = prop.get("type", "")
    if t == "select":    return get_select(prop)
    if t == "rich_text": return get_texto(prop)
    if t == "title":     return get_texto(prop)
    return ""

def sim_nao(props, *nomes):
    for n in nomes:
        v = get_select(props.get(n) or {})
        if v.upper() in ("SIM", "S", "YES", "TRUE"): return True
        if v.upper() in ("NÃO", "NAO", "N", "NO", "FALSE"): return False
    return False

def get_prop(props, *nomes):
    for n in nomes:
        v = props.get(n)
        if v is not None: return v
    return {}

# ── Busca genérica de páginas ─────────────────────────────────────────────────

def buscar_paginas(db_id, headers, label=""):
    db_id = db_id.replace("ntn_", "", 1) if db_id.startswith("ntn_") else db_id
    print(f"Buscando {label} — DB: {db_id}")

    url = f"https://api.notion.com/v1/databases/{db_id}/query"
    resultados, has_more, cursor = [], True, None

    while has_more:
        body = {"page_size": 100}
        if cursor: body["start_cursor"] = cursor
        resp = requests.post(url, headers=headers, json=body, timeout=30)
        print(f"  HTTP {resp.status_code}")
        if resp.status_code != 200:
            print(f"  ERRO: {resp.text[:500]}"); break
        data = resp.json()
        resultados.extend(data.get("results", []))
        has_more = data.get("has_more", False)
        cursor   = data.get("next_cursor")

    print(f"  → {len(resultados)} registros")

    # Debug: mostra campos da 1ª página
    if resultados:
        print(f"  Campos ({label}):")
        for k, v in resultados[0].get("properties", {}).items():
            t = v.get("type", "?")
            if   t == "select":    val = get_select(v)
            elif t == "title":     val = get_texto(v)
            elif t == "rich_text": val = get_texto(v)
            elif t == "number":    val = str(get_numero(v))
            else:                  val = ""
            print(f"    {t:12} | {k:40} | {val}")

    return resultados

# ── Processar página EMPREENDIMENTOS ─────────────────────────────────────────

def processar_pagina(page):
    props = page.get("properties", {})

    nome = ""
    for v in props.values():
        if v.get("type") == "title":
            nome = get_texto(v); break

    setor       = get_texto_ou_select(get_prop(props, "SETOR", "Setor", "setor"))
    cidade      = get_texto_ou_select(get_prop(props, "CIDADE", "Cidade", "cidade"))
    proponente  = get_texto_ou_select(get_prop(props, "PROPONENTE", "Proponente"))
    doc_prop    = get_texto_ou_select(get_prop(props, "DOC. PROPONENTE", "DOC PROPONENTE", "CNPJ PROPONENTE"))
    construtora = get_texto_ou_select(get_prop(props, "CONSTRUTORA", "Construtora"))
    doc_const   = get_texto_ou_select(get_prop(props, "DOC. CONSTRUTORA", "DOC CONSTRUTORA", "CNPJ CONSTRUTORA"))
    resp_tec    = get_texto_ou_select(get_prop(props, "RESPONSÁVEL TÉCNICO", "RESPONSAVEL TECNICO", "Responsável Técnico"))
    doc_resp    = get_texto_ou_select(get_prop(props, "DOC. RESPONSÁVEL", "DOC RESPONSAVEL", "CPF RESPONSÁVEL"))

    rua         = get_texto(get_prop(props, "RUA", "Rua", "rua", "ENDEREÇO", "Endereço"))
    complemento = get_texto(get_prop(props, "COMPLEMENTO", "Complemento"))
    cep         = get_texto(get_prop(props, "CEP", "Cep", "cep"))
    crea        = get_texto_ou_select(get_prop(props, "CREA", "CAU/CREA", "CAU"))
    incorporador  = get_texto_ou_select(get_prop(props, "INCORPORADOR", "Incorporador"))
    doc_incorp    = get_texto_ou_select(get_prop(props, "DOC. INCORPORADOR", "DOC INCORPORADOR"))
    tel           = get_texto(get_prop(props, "TEL. CONTATO", "TEL CONTATO", "TELEFONE", "Telefone"))
    email         = get_texto(get_prop(props, "EMAIL", "E-MAIL", "Email"))
    agencia       = get_texto(get_prop(props, "AGÊNCIA", "AGENCIA", "Agência"))

    n_un_v = get_numero(get_prop(props, "Nº DE UNIDADES", "N DE UNIDADES", "N° DE UNIDADES", "UNIDADES", "Nº UNIDADES"))
    n_un   = int(n_un_v) if n_un_v is not None else ""

    prazo_v = get_numero(get_prop(props, "PRAZO PREVISTO", "PRAZO", "Prazo Previsto"))
    prazo   = int(prazo_v) if prazo_v is not None else ""

    area_lote_v  = get_numero(get_prop(props, "ÁREA LOTE", "ÁREA DO LOTE", "AREA LOTE", "AREA DO LOTE", "Área do Lote"))
    area_lote    = area_lote_v if area_lote_v is not None else ""

    area_equiv_v = get_numero(get_prop(props, "ÁREA EQUIVALENTE TOTAL", "ÁREA EQUIVALENTE", "AREA EQUIVALENTE TOTAL", "AREA EQUIVALENTE", "Área Equivalente"))
    area_equiv   = area_equiv_v if area_equiv_v is not None else ""

    # Links OneDrive
    def get_url(p):
        if not p: return ""
        if p.get("type") == "url": return p.get("url") or ""
        if p.get("type") == "rich_text":
            return "".join(t.get("plain_text","") for t in p.get("rich_text",[])).strip()
        return ""
    link_pasta  = get_url(get_prop(props, "PASTA EMPREENDIMENTO", "LINK DA PASTA", "PASTA DO EMPREENDIMENTO", "LINK PASTA", "Link da Pasta", "PASTA EMPREEND"))
    link_base   = get_url(get_prop(props, "PASTA DOCUMENTOS BASE", "PASTA DOCUME", "LINK PASTA BASE", "PASTA DE ARQUIVOS BASE", "LINK BASE", "Link Base", "Arquivos Base"))

    valor_terreno_v = get_numero(get_prop(props, "VALOR DO TERRENO", "Valor do Terreno", "VALOR TERRENO"))
    valor_terreno   = valor_terreno_v if valor_terreno_v is not None else ""

    revisao_v = get_numero(get_prop(props, "REVISÃO", "REVISAO", "Revisão", "Revisao"))
    revisao   = int(revisao_v) if revisao_v is not None else 0

    proc  = sim_nao(props, "PROCESSO INICIADO", "PROCESSO INCIADO", "Processo Iniciado")
    apri  = sim_nao(props, "APROVAÇÃO INICIADA", "APROVAÇÃO INCIADA", "APROVACAO INICIADA", "APROVACAO INCIADA", "Aprovação Iniciada")
    aprc  = sim_nao(props, "APROVAÇÃO CONCLUÍDA", "APROVACAO CONCLUIDA", "Aprovação Concluída")
    obra  = sim_nao(props, "OBRA INICIADA", "OBRA INCIADA", "Obra Iniciada")
    obraf = sim_nao(props, "OBRA FINALIZADA", "OBRA FINALZIADA", "Obra Finalizada")

    ini_proc = get_data(get_prop(props, "INÍCIO DO PROCESSO", "INICIO DO PROCESSO", "Início do Processo"))
    ini_apro = get_data(get_prop(props, "INÍCIO DA APROVAÇÃO", "INICIO DA APROVACAO", "Início da Aprovação"))
    ter_apro = get_data(get_prop(props, "TÉRMINO DA APROVAÇÃO", "TERMINO DA APROVACAO"))
    ini_obra = get_data(get_prop(props, "INÍCIO DAS OBRAS", "INICIO DAS OBRAS", "Início das Obras"))
    ter_obra = get_data(get_prop(props, "TÉRMINO DAS OBRAS", "TERMINO DAS OBRAS"))

    if   obraf: sl, sc = "OBRA FINALIZADA",    "finalizada"
    elif obra:  sl, sc = "OBRA INICIADA",       "obra"
    elif aprc:  sl, sc = "APROVAÇÃO CONCLUÍDA", "aprovada"
    elif apri:  sl, sc = "APROVAÇÃO INICIADA",  "aprovando"
    elif proc:  sl, sc = "PROCESSO INICIADO",   "processo"
    else:       sl, sc = "NÃO INICIADO",        "pendente"

    return {
        "id": page["id"], "nome": nome,
        "setor": setor, "cidade": cidade, "rua": rua,
        "complemento": complemento, "cep": cep,
        "status_label": sl, "status_cor": sc,
        "processo_iniciado": proc, "aprovacao_iniciada": apri,
        "aprovacao_concluida": aprc, "obra_iniciada": obra, "obra_finalizada": obraf,
        "inicio_processo": ini_proc, "inicio_aprovacao": ini_apro,
        "termino_aprovacao": ter_apro, "inicio_obras": ini_obra, "termino_obras": ter_obra,
        "proponente": proponente, "doc_proponente": doc_prop,
        "construtora": construtora, "doc_construtora": doc_const,
        "responsavel_tecnico": resp_tec, "crea": crea, "doc_responsavel": doc_resp,
        "incorporador": incorporador, "doc_incorporador": doc_incorp,
        "tel_contato": tel, "email": email, "agencia": agencia,
        "n_unidades": n_un, "prazo_previsto": prazo,
        "area_lote": area_lote, "area_equivalente": area_equiv,
        "valor_terreno": valor_terreno, "revisao": revisao,
        "link_pasta": link_pasta, "link_base": link_base,
    }

# ── Processar página UNIDADES DO EMPREENDIMENTO ───────────────────────────────

def processar_unidade(page):
    """
    Retorna dict com os dados de uma unidade.
    - uh_num: número da UH (nome da página, ex: "1", "2"...)
    - nome_emp: campo NOME DO EMPREENDIMENTO (texto) — chave de ligação
    - area_const_priv, area_const_com: áreas construídas
    - area_desc_priv, area_desc_com: áreas descobertas
    - tipologia: campo TIPOLOGIA (select ou texto)
    """
    props = page.get("properties", {})

    # Nome da página = número da UH
    uh_num = ""
    for v in props.values():
        if v.get("type") == "title":
            uh_num = get_texto(v); break

    nome_emp = get_texto(get_prop(props,
        "NOME DO EMPREENDIMENTO", "NOME DO EMPREENDI...", "nome_empreendimento"))

    tipologia = get_texto_ou_select(get_prop(props, "TIPOLOGIA", "Tipologia"))

    area_const_priv = get_numero(get_prop(props,
        "ÁREA CONSTRUÍDA PRIVATIVA", "AREA CONSTRUIDA PRIVATIVA",
        "Área Construída Privativa")) or 0.0

    area_const_com = get_numero(get_prop(props,
        "ÁREA CONSTRUÍDA COMUM", "AREA CONSTRUIDA COMUM",
        "Área Construída Comum")) or 0.0

    area_desc_priv = get_numero(get_prop(props,
        "ÁREA DESCOBERTA PRIVATIVA", "AREA DESCOBERTA PRIVATIVA",
        "Área Descoberta Privativa")) or 0.0

    area_desc_com = get_numero(get_prop(props,
        "ÁREA DESCOBERTA COMUM", "AREA DESCOBERTA COMUM",
        "Área Descoberta Comum")) or 0.0

    return {
        "uh_num":         uh_num,
        "nome_emp":       nome_emp,
        "tipologia":      tipologia,
        "area_const_priv": area_const_priv,
        "area_const_com":  area_const_com,
        "area_desc_priv":  area_desc_priv,
        "area_desc_com":   area_desc_com,
    }

# ── Helpers de formatação ─────────────────────────────────────────────────────

def nome_arquivo(emp, prefixo, ext):
    """FRE__VALE_DAS_BRISAS__RV0.xlsx"""
    rv   = emp.get("revisao", 0)
    safe = "".join(c for c in emp["nome"] if c.isalnum() or c in " _-")
    safe = safe.strip().replace(" ", "_")
    return f"{prefixo}__{safe}__RV{rv}.{ext}"

def brl_fmt(v):
    if v == "" or v is None: return ""
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def data_extenso():
    meses = ["janeiro","fevereiro","março","abril","maio","junho",
             "julho","agosto","setembro","outubro","novembro","dezembro"]
    h = date.today()
    return str(h.day), meses[h.month - 1], str(h.year)

def data_hoje_fmt():
    return date.today().strftime("%d/%m/%Y")

# ── Substituição genérica em Word (.docx) ─────────────────────────────────────

def substituir_docx(doc, mapa):
    """
    Substitui todos os placeholders em parágrafos e tabelas do Word.
    Reconstrói runs do parágrafo inteiro para tratar fragmentação do Word.
    """
    def sub_para(paragraph):
        texto = "".join(r.text for r in paragraph.runs)
        for k, v in mapa.items():
            texto = texto.replace(k, str(v) if v else "")
        if paragraph.runs:
            paragraph.runs[0].text = texto
            for r in paragraph.runs[1:]:
                r.text = ""

    for para in doc.paragraphs:
        sub_para(para)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    sub_para(para)

# ── Patch cirúrgico de XML (preserva cabeçalhos/imagens/VML das demais abas) ───
#
# MOTIVO: a FRE_v0xx.xlsx tem, em CADA aba (FRE, Orç_sintético_Hab,
# Orç_analítico_Hab, Orç_eventos_Infra, Orç_analítico_Equipamen_Faixa_I,
# Cronograma), uma logo + controles de formulário legados (VML/"(escolha)")
# ancorados no cabeçalho. O openpyxl NÃO preserva esses elementos VML/EMF ao
# fazer load_workbook()+save() — ele recompacta o pacote inteiro e troca essas
# imagens/controles por versões simplificadas (ou as descarta), corrompendo
# visualmente o cabeçalho de TODAS as abas, mesmo as que o script nunca tocou.
#
# Solução: editar diretamente, dentro do .zip do .xlsx, apenas o XML da aba
# "FRE" (xl/worksheets/sheetN.xml), célula a célula, e regravar o pacote
# mantendo todas as demais partes (drawings, vmlDrawings, media, comments,
# sharedStrings, outras worksheets) byte a byte idênticas ao modelo original.

def _achar_sheet_xml(zin, nome_aba):
    wb_xml   = zin.read("xl/workbook.xml").decode("utf-8")
    rels_xml = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = re.search(r'<sheet name="%s" sheetId="\d+" r:id="(rId\d+)"/>' % re.escape(nome_aba), wb_xml)
    if not m:
        raise RuntimeError(f"Aba '{nome_aba}' não encontrada no workbook.xml")
    rid = m.group(1)
    m2 = re.search(r'<Relationship Id="%s"[^>]*Target="([^"]+)"' % re.escape(rid), rels_xml)
    return "xl/" + m2.group(1)

def _shared_strings(zin):
    try:
        shared_xml = zin.read("xl/sharedStrings.xml").decode("utf-8")
    except KeyError:
        return []
    return ["".join(re.findall(r'<t[^>]*>(.*?)</t>', si.group(1), re.S))
            for si in re.finditer(r'<si>(.*?)</si>', shared_xml, re.S)]

def _cell_replacement(ref, attrs, novo_valor):
    s_m = re.search(r's="(\d+)"', attrs or "")
    s_attr = f' s="{s_m.group(1)}"' if s_m else ""
    if isinstance(novo_valor, (int, float)) and not isinstance(novo_valor, bool):
        return f'<c r="{ref}"{s_attr}><v>{novo_valor}</v></c>'
    texto = "" if novo_valor is None else _xml_escape(str(novo_valor))
    return f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">{texto}</t></is></c>'

def patch_planilha(caminho_xlsx, nome_aba, valores_por_celula, placeholders=None):
    """
    Define valores de células e substitui placeholders de texto SOMENTE na
    aba `nome_aba`, sem reserializar o restante do pacote .xlsx (preserva
    imagens, controles de formulário/VML e cabeçalhos das demais abas).
    """
    with zipfile.ZipFile(caminho_xlsx, "r") as zin:
        names = zin.namelist()
        sheet_path = _achar_sheet_xml(zin, nome_aba)
        shared = _shared_strings(zin)
        sheet_xml = zin.read(sheet_path).decode("utf-8")
        contents = {n: zin.read(n) for n in names}

    def cell_pat(ref):
        return re.compile(r'<c r="%s"((?:\s+[^>]*?)?)(/>|>(.*?)</c>)' % re.escape(ref), re.S)

    # 1) valores diretos por endereço de célula
    for ref, val in (valores_por_celula or {}).items():
        if val is None or val == "":
            continue
        m = cell_pat(ref).search(sheet_xml)
        if not m:
            print(f"  AVISO: célula {ref} não encontrada em {sheet_path}, ignorando")
            continue
        sheet_xml = sheet_xml[:m.start()] + _cell_replacement(ref, m.group(1), val) + sheet_xml[m.end():]

    # 2) substituição de placeholders em qualquer célula de texto da aba
    if placeholders:
        def resolver_texto(attrs, inner):
            t_m = re.search(r't="([^"]+)"', attrs or "")
            t = t_m.group(1) if t_m else None
            if inner is None:
                return None
            if t == "s":
                vm = re.search(r'<v>(\d+)</v>', inner)
                return shared[int(vm.group(1))] if vm else None
            if t == "inlineStr":
                return "".join(re.findall(r'<t[^>]*>(.*?)</t>', inner, re.S))
            if t == "str":
                vm = re.search(r'<v>(.*?)</v>', inner, re.S)
                return vm.group(1) if vm else ""
            return None

        def repl(m):
            ref, attrs, inner = m.group("ref"), m.group("attrs"), m.group("inner")
            texto = resolver_texto(attrs, inner)
            if texto is None:
                return m.group(0)
            novo = texto
            mudou = False
            for ph, val in placeholders.items():
                if ph in novo:
                    novo = novo.replace(ph, "" if val is None else str(val))
                    mudou = True
            return _cell_replacement(ref, attrs, novo) if mudou else m.group(0)

        big_pat = re.compile(r'<c r="(?P<ref>[A-Z]+\d+)"(?P<attrs>(?:\s+[^>]*?)?)(?:/>|>(?P<inner>.*?)</c>)', re.S)
        sheet_xml = big_pat.sub(repl, sheet_xml)

    contents[sheet_path] = sheet_xml.encode("utf-8")

    tmp = caminho_xlsx + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for n in names:
            zout.writestr(n, contents[n])
    shutil.move(tmp, caminho_xlsx)

# ── Gerar FRE (.xlsx) ─────────────────────────────────────────────────────────

def gerar_fre(emp):
    src = None
    for f in sorted(os.listdir("."), reverse=True):
        if f.upper().startswith("FRE") and f.endswith(".xlsx"):
            src = f; break
    if not src:
        print("  AVISO: FRE_v*.xlsx não encontrado"); return None

    hoje = data_hoje_fmt()
    n_un = emp["n_unidades"]
    vt_fmt = brl_fmt(emp.get("valor_terreno", ""))

    mapa_cel = {
        "B7":  emp["nome"],       "B10": emp["rua"],
        "M10": emp["complemento"], "B13": emp["setor"],
        "I13": emp["cidade"],     "N13": emp["cep"],
        "B16": emp["proponente"], "M16": emp["doc_proponente"],
        "B19": emp["construtora"],"M19": emp["doc_construtora"],
        "B22": emp["responsavel_tecnico"], "J22": emp["crea"],
        "M22": emp["doc_responsavel"],
        "B25": emp["incorporador"],"M25": emp["doc_incorporador"],
        "B28": emp["responsavel_tecnico"],"J28": emp["tel_contato"],
        "M28": emp["email"],
        "E36": n_un if n_un != "" else None,
        "N59": emp["prazo_previsto"] if emp["prazo_previsto"] != "" else None,
        "I66": emp["area_lote"] if emp["area_lote"] != "" else None,
        "I67": emp["area_equivalente"] if emp["area_equivalente"] != "" else None,
        "C227": hoje,
    }
    placeholders = {
        "{VALOR DO TERRENO}": vt_fmt,
        "{Nº UNIDADES}": str(n_un) if n_un != "" else "",
    }

    out = nome_arquivo(emp, "FRE", "xlsx")
    shutil.copy2(src, out)
    patch_planilha(out, "FRE", mapa_cel, placeholders)

    print(f"  FRE: {out}")
    return out

# ── Gerar Carta Proposta (.docx) ──────────────────────────────────────────────

def remover_protecao_docx(doc):
    """Remove proteção de edição do documento Word (w:documentProtection)."""
    from docx.oxml.ns import qn
    settings = doc.settings.element
    protection = settings.find(qn('w:documentProtection'))
    if protection is not None:
        settings.remove(protection)

def gerar_carta_proposta(emp):
    try:
        from docx import Document
    except ImportError:
        print("  AVISO: python-docx não instalado"); return None

    src = next((f for f in ["CARTA PROPOSTA.docx","CARTA_PROPOSTA.docx"] if os.path.exists(f)), None)
    if not src:
        print(f"  AVISO: {src} não encontrado"); return None

    dia, mes, ano = data_extenso()
    n_un  = str(emp["n_unidades"]) if emp["n_unidades"] != "" else ""
    prazo = str(emp["prazo_previsto"]) if emp["prazo_previsto"] != "" else ""
    vt_fmt = brl_fmt(emp.get("valor_terreno", ""))

    mapa = {
        "{AGÊNCIA}":                 emp.get("agencia", ""),
        "{NOME DO EMPRRENDIMENTO}":  emp["nome"],
        "{NOME DO EMPREENDIMENTO}":  emp["nome"],
        "{CONSTRUTORA}":             emp["construtora"],
        "{DOC. CONSTRUTORA}":        emp["doc_construtora"],
        "{RESPONSÁVEL TÉCNICO}":     emp["responsavel_tecnico"],
        "{TEL. CONTATO}":            emp["tel_contato"],
        "{RUA}":                     emp["rua"],
        "{COMPLEMENTO}":             emp["complemento"],
        "{SETOR}":                   emp["setor"],
        "{CIDADE}":                  emp["cidade"],
        "{CEP}":                     emp["cep"],
        "{Nº DE UNIDADES}":          n_un,
        "{VALOR DO TERRENO}":        vt_fmt,
        # datas fracionadas que o Word cortou
        "HJ":  dia,
        "MES": mes,
        "ANO": ano,
    }

    doc = Document(src)

    # Tratamento especial: {PRAZO} cortado como {PRA pelo Word
    def sub_para_carta(paragraph):
        texto = "".join(r.text for r in paragraph.runs)
        # Normaliza qualquer fragmento de {PRAZO}
        texto = re.sub(r'\{PRA[ZO]*\}?', prazo, texto)
        texto = re.sub(r'\{PRAZO\}', prazo, texto)
        for k, v in mapa.items():
            texto = texto.replace(k, str(v) if v else "")
        if paragraph.runs:
            paragraph.runs[0].text = texto
            for r in paragraph.runs[1:]:
                r.text = ""

    for para in doc.paragraphs:
        sub_para_carta(para)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    sub_para_carta(para)

    remover_protecao_docx(doc)
    out = nome_arquivo(emp, "CARTA_PROPOSTA", "docx")
    doc.save(out)
    print(f"  Carta Proposta: {out}")
    return out

# ── Gerar Memoriais (.docx) ───────────────────────────────────────────────────

def gerar_memorial(emp, tipo):
    try:
        from docx import Document
    except ImportError:
        print("  AVISO: python-docx não instalado"); return None

    srcs = {
        "HABITACAO":      ["MEMORIAL DESCRITIVO DE HABITACAO.docx","MEMORIAL_DESCRITIVO_DE_HABITACAO.docx","MEMORIAL DESCRITIVO DE HABITACAO.doc","MEMORIAL_DESCRITIVO_DE_HABITACAO.doc"],
        "INFRAESTRUTURA": ["MEMORIAL DESCRITIVO INFRAESTRUTURA.docx","MEMORIAL_DESCRITIVO_INFRAESTRUTURA.docx","MEMORIAL DESCRITIVO INFRAESTRUTURA.doc","MEMORIAL_DESCRITIVO_INFRAESTRUTURA.doc"],
    }
    src = next((n for n in srcs.get(tipo, []) if os.path.exists(n)), None)
    if not src:
        print(f"  AVISO: memorial {tipo} não encontrado"); return None

    dia, mes, ano = data_extenso()
    data_hoje_ext = f"{dia} de {mes} de {ano}"

    mapa = {
        "{PROPORNENTE}":            emp["proponente"],  # typo original
        "{PROPONENTE}":             emp["proponente"],
        "{CONSTRUTORA}":            emp["construtora"],
        "{NOME DO EMPREENDIMENTO}": emp["nome"],
        "{RUA}":                    emp["rua"],
        "{COMPLEMENTO}":            emp["complemento"],
        "{SETOR}":                  emp["setor"],
        "{CIDADE}":                 emp["cidade"],
        "{DATA HOJE}":              data_hoje_ext,
        "{DOC. CONSTRUTORA}":       emp["doc_construtora"],
        "{DOC. PROPONENTE}":        emp["doc_proponente"],
        "{RESPONSÁVEL TÉCNICO}":    emp["responsavel_tecnico"],
        "{CREA}":                   emp["crea"],
    }

    doc = Document(src)
    substituir_docx(doc, mapa)

    prefixo = "MEMORIAL_HABITACAO" if tipo == "HABITACAO" else "MEMORIAL_INFRAESTRUTURA"
    out = nome_arquivo(emp, prefixo, "docx")
    doc.save(out)
    print(f"  Memorial {tipo}: {out}")
    return out



# ── Gerar Declaração de Atendimento ABNT NBR 15.575 (.docx) ──────────────────

def gerar_declaracao_abnt(emp):
    try:
        from docx import Document
    except ImportError:
        print("  AVISO: python-docx não instalado"); return None

    # Apenas .docx: python-docx não abre o formato binário .doc antigo.
    src = next((f for f in [
        "DECLARAÇÃO DE ATENDIMENTO ABNT.docx",
        "DECLARACAO DE ATENDIMENTO ABNT.docx",
        "DECLARAÇÃO_DE_ATENDIMENTO_ABNT.docx",
        "DECLARACAO_DE_ATENDIMENTO_ABNT.docx",
    ] if os.path.exists(f)), None)

    if not src:
        print("  AVISO: template Declaração de Atendimento ABNT não encontrado"); return None

    mapa = {
        "{PROPONENTE}":             emp.get("proponente", ""),
        "{DOC. PROPONENTE}":        emp.get("doc_proponente", ""),
        "{CONSTRUTORA}":            emp.get("construtora", ""),
        "{DOC. CONSTRUTORA}":       emp.get("doc_construtora", ""),
        "{NOME DO EMPREENDIMENTO}": emp.get("nome", ""),
        "{RUA}":                    emp.get("rua", ""),
        "{COMPLEMENTO}":            emp.get("complemento", ""),
        "{SETOR}":                  emp.get("setor", ""),
        "{CIDADE}":                 emp.get("cidade", ""),
        "{CEP}":                    emp.get("cep", ""),
        "{DATA HOJE}":              data_hoje_fmt(),
    }

    doc = Document(src)
    substituir_docx(doc, mapa)
    remover_protecao_docx(doc)

    out = nome_arquivo(emp, "DECLARACAO_ABNT", "docx")
    doc.save(out)
    print(f"  Declaração ABNT: {out}")
    return out


# ── Gerar Parecer Técnico Estrutural (.docx) ──────────────────────────────────

def gerar_parecer_estrutural(emp):
    try:
        from docx import Document
    except ImportError:
        print("  AVISO: python-docx não instalado"); return None

    src = next((f for f in [
        "PARECER ESTRUTURAL.docx",
        "PARECER_ESTRUTURAL.docx",
        "PARECER TECNICO ESTRUTURAL.docx",
        "PARECER_TECNICO_ESTRUTURAL.docx",
    ] if os.path.exists(f)), None)

    if not src:
        print("  AVISO: template Parecer Estrutural não encontrado"); return None

    mapa = {
        "{NOME DO EMPREENDIMENTO}": emp.get("nome", ""),
        "{RUA}":                    emp.get("rua", ""),
        "{COMPLEMENTO}":            emp.get("complemento", ""),
        "{SETOR}":                  emp.get("setor", ""),
        "{CIDADE}":                 emp.get("cidade", ""),
        # Responsável técnico — com e sem typo ({REPONSÁVEL} vs {RESPONSÁVEL})
        "{RESPONSÁVEL TÉCNICO}":    emp.get("responsavel_tecnico", ""),
        "{REPONSÁVEL TÉCNICO}":     emp.get("responsavel_tecnico", ""),
        "{CREA}":                   emp.get("crea", ""),
        "{DATA DE HOJE}":           data_hoje_fmt(),
    }

    doc = Document(src)
    substituir_docx(doc, mapa)
    remover_protecao_docx(doc)

    out = nome_arquivo(emp, "PARECER_ESTRUTURAL", "docx")
    doc.save(out)
    print(f"  Parecer Estrutural: {out}")
    return out

# ── Gerar Código de Boas Práticas (.docx) ─────────────────────────────────────

def gerar_codigo_boas_praticas(emp):
    try:
        from docx import Document
    except ImportError:
        print("  AVISO: python-docx não instalado"); return None

    src = next((f for f in [
        "CÓDIGO DE BOAS PRÁTICAS.docx",
        "CODIGO DE BOAS PRATICAS.docx",
        "CÓDIGO_DE_BOAS_PRÁTICAS.docx",
        "CODIGO_DE_BOAS_PRATICAS.docx",
    ] if os.path.exists(f)), None)

    if not src:
        print("  AVISO: template Código de Boas Práticas não encontrado"); return None

    dia, mes, ano = data_extenso()

    mapa = {
        # Identificação
        "{PROPONENTE}":             emp.get("proponente", ""),
        "{DOC. PROPONENTE}":        emp.get("doc_proponente", ""),
        "{CONSTRUTORA}":            emp.get("construtora", ""),
        "{DOC. CONSTRUTORA}":       emp.get("doc_construtora", ""),
        "{NOME DO EMPREENDIMENTO}": emp.get("nome", ""),
        "{RUA}":                    emp.get("rua", ""),
        "{COMPLEMENTO}":            emp.get("complemento", ""),
        "{SETOR}":                  emp.get("setor", ""),
        "{CIDADE}":                 emp.get("cidade", ""),
        "{CEP}":                    emp.get("cep", ""),
        # Data na assinatura — os campos foram cortados pelo Word no template
        # Aparecem no XML como: {D  {MÊS}  {ANO  (sem fechar chaves)
        "{MÊS}": mes,
        "{D":    dia,
        "{ANO":  ano,
    }

    doc = Document(src)
    substituir_docx(doc, mapa)
    remover_protecao_docx(doc)

    out = nome_arquivo(emp, "CODIGO_BOAS_PRATICAS", "docx")
    doc.save(out)
    print(f"  Código de Boas Práticas: {out}")
    return out

# ── Gerar Quadros ABNT (.xlsx) ────────────────────────────────────────────────

def gerar_quadros_abnt(emp, unidades):
    """
    Gera QUADROS_ABNT__<NOME>__RV<N>.xlsx.
    Correções aplicadas:
    - CAPA: insert_rows antes do TOTAL, fórmulas corretas, merges e formatação preservados
    - QUADRO II: bordas copiadas para todas as linhas de UH
    - QUADRO I: referência CAPA!D{total_row} correta (linha TOTAL dinâmica)
    - QUADROS IV A, IV B, IV B.1: fórmulas corretas por UH, linhas excedentes deletadas
    """
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
        import copy as _copy
    except ImportError:
        print("  AVISO: openpyxl não instalado"); return None

    src = next((f for f in ["QUADROS ABNT.xlsx","QUADROS_ABNT.xlsx"] if os.path.exists(f)), None)
    if not src:
        print("  AVISO: QUADROS ABNT.xlsx não encontrado"); return None

    uhs = [u for u in unidades if u["nome_emp"].strip().upper() == emp["nome"].strip().upper()]
    def sort_key(u):
        try: return int(u["uh_num"])
        except: return u["uh_num"]
    uhs.sort(key=sort_key)

    n = len(uhs)
    if n == 0:
        print(f"  AVISO: nenhuma UH encontrada para '{emp['nome']}'"); return None

    print(f"  Quadros ABNT: {n} UH(s) para '{emp['nome']}'")

    hoje_fmt = data_hoje_fmt()
    out = nome_arquivo(emp, "QUADROS_ABNT", "xlsx")
    shutil.copy2(src, out)
    wb = load_workbook(out)

    def copiar_estilo(src_cell, dst_cell):
        dst_cell.font          = _copy.copy(src_cell.font)
        dst_cell.fill          = _copy.copy(src_cell.fill)
        dst_cell.border        = _copy.copy(src_cell.border)
        dst_cell.alignment     = _copy.copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format

    # ── 1. CAPA ───────────────────────────────────────────────────────────────
    # Template: L9=UH1, L10=TOTAL (merge B10:H10), L11=data (merge B11:H11),
    #           L13=assin, L14=resp (merge B14:H14), L15=crea (merge B15:H15)
    # Para n>1: inserir n-1 linhas na posição 10 (antes do TOTAL)
    ws_capa = wb["CAPA"]

    ws_capa["C3"] = f"{emp['rua']}, {emp['complemento']}; {emp['setor']} - {emp['cidade']}"

    CAPA_TPL = 9    # linha da 1ª UH no template
    CAPA_TOT = 10   # linha TOTAL original

    # Capturar estilos ANTES do insert_rows para não perder a formatação original
    h_uh  = ws_capa.row_dimensions[CAPA_TPL].height
    h_tot = ws_capa.row_dimensions[CAPA_TOT].height
    # Guardar estilo completo da linha TOTAL (bold, bordas thick, etc.)
    estilo_total = {}
    for col in range(1, 10):
        src = ws_capa.cell(row=CAPA_TOT, column=col)
        estilo_total[col] = {
            "font":          _copy.copy(src.font),
            "fill":          _copy.copy(src.fill),
            "border":        _copy.copy(src.border),
            "alignment":     _copy.copy(src.alignment),
            "number_format": src.number_format,
        }

    total_row = CAPA_TPL + n   # linha TOTAL após inserção (dinâmico para qualquer N)

    # Capturar merges do bloco de assinatura ANTES do insert.
    # São os merges com min_row >= CAPA_TOT+1 (linha 11 em diante no template).
    # Após insert de (n-1) linhas, cada merge sobe (n-1) posições.
    merges_assinatura = []
    for m in ws_capa.merged_cells.ranges:
        if m.min_row >= CAPA_TOT + 1:   # linhas 11+ = bloco de assinatura
            merges_assinatura.append((
                m.min_row + (n - 1),    # nova posição após insert
                m.min_col,
                m.max_row + (n - 1),
                m.max_col,
            ))

    if n > 1:
        ws_capa.insert_rows(CAPA_TOT, amount=n - 1)
        # Remover merges espúrios criados pelo insert nas linhas das UHs.
        # Linhas 9-10 não têm merges no template, então qualquer merge
        # nesse range após o insert é espúrio.
        for m in list(ws_capa.merged_cells.ranges):
            if CAPA_TPL <= m.min_row <= total_row - 1:
                ws_capa.merged_cells.remove(m)
        # Remover também os merges de assinatura que o insert deslocou
        # (vamos restaurá-los nas posições corretas logo abaixo)
        for m in list(ws_capa.merged_cells.ranges):
            if m.min_row > total_row:
                ws_capa.merged_cells.remove(m)
        # Restaurar merges de assinatura nas posições corretas
        for min_r, min_c, max_r, max_c in merges_assinatura:
            col_ini = get_column_letter(min_c)
            col_fim = get_column_letter(max_c)
            ws_capa.merge_cells(f"{col_ini}{min_r}:{col_fim}{max_r}")

    # Copiar estilo da linha UH1 (L9) para TODAS as linhas de UH
    for i in range(n):
        nr = CAPA_TPL + i
        for col in range(1, 10):
            copiar_estilo(ws_capa.cell(row=CAPA_TPL, column=col),
                          ws_capa.cell(row=nr,        column=col))
        ws_capa.row_dimensions[nr].height = h_uh

    # Preenche cada UH na CAPA
    for i, uh in enumerate(uhs):
        r          = CAPA_TPL + i
        area_const = round(uh["area_const_priv"] + uh["area_const_com"], 2)
        area_desc  = round(uh["area_desc_priv"]  + uh["area_desc_com"],  2)
        ws_capa.cell(row=r, column=2).value = f"FRAÇÃO  {i+1}"
        ws_capa.cell(row=r, column=3).value = f"CASA {i+1}"
        ws_capa.cell(row=r, column=4).value = area_const
        ws_capa.cell(row=r, column=5).value = area_desc
        ws_capa.cell(row=r, column=6).value = f"=SUM(E{r},D{r})"
        ws_capa.cell(row=r, column=7).value = f"=F{r}"
        ws_capa.cell(row=r, column=8).value = f"=SUM(G{r}/G{total_row})"

    # TOTAL — o template NÃO tem merge na linha TOTAL (cada célula B-H é independente).
    # Garantir que não há merge espúrio nessa linha (criado pelo insert_rows),
    # escrever fórmulas e reaplicar o estilo original capturado antes do insert.
    for m in list(ws_capa.merged_cells.ranges):
        if m.min_row == total_row:
            ws_capa.merged_cells.remove(m)

    first, last = CAPA_TPL, CAPA_TPL + n - 1
    ws_capa.cell(row=total_row, column=4).value = f"=SUM(D{first}:D{last})"
    ws_capa.cell(row=total_row, column=5).value = f"=SUM(E{first}:E{last})"
    ws_capa.cell(row=total_row, column=6).value = f"=SUM(F{first}:F{last})"
    ws_capa.cell(row=total_row, column=7).value = f"=SUM(G{first}:G{last})"
    ws_capa.cell(row=total_row, column=8).value = f"=SUM(H{first}:H{last})"

    # Reaplicar estilo original da linha TOTAL (capturado antes do insert)
    for col, est in estilo_total.items():
        dst = ws_capa.cell(row=total_row, column=col)
        dst.font          = est["font"]
        dst.fill          = est["fill"]
        dst.border        = est["border"]
        dst.alignment     = est["alignment"]
        dst.number_format = est["number_format"]

    ws_capa.row_dimensions[total_row].height = h_tot

    # Corrigir referências D4 (área terreno) e D5 (área construída)
    ws_capa["D4"] = f"=G{total_row}"
    ws_capa["D5"] = f"=D{total_row}"

    # Substituir placeholders no bloco de assinatura.
    # Estratégia: localizar cada placeholder varrendo toda a aba por value,
    # escrevendo diretamente na célula âncora (Cell, não MergedCell).
    for row_obj in ws_capa.iter_rows():
        for cell in row_obj:
            if not isinstance(cell.value, str):
                continue
            v = (cell.value
                 .replace("{CIDADE}", emp.get("cidade", ""))
                 .replace("{DATA HOJE}", hoje_fmt)
                 .replace("{RESPONSÁVEL TÉCNICO}", emp.get("responsavel_tecnico", ""))
                 .replace("{CREA}", emp.get("crea", "")))
            if v != cell.value:
                cell.value = v

    # ── 2. INFORMAÇÕES PRELIMINARES ───────────────────────────────────────────
    ws_ip = wb["INFORMAÇÕES PRELIMINARES"]
    n_un_str  = str(emp["n_unidades"]) if emp["n_unidades"] != "" else str(n)
    casas_str = f"CASA 01 A CASA {n:02d}" if n > 1 else "CASA 01"

    ws_ip["G10"] = emp.get("responsavel_tecnico", "")
    ws_ip["G11"] = emp.get("crea", "")

    mapa_ip = {
        "{IMCORPORADOR}":           emp.get("incorporador", ""),
        "{DOC. INCORPORADOR}":      emp.get("doc_incorporador", ""),
        "{NOME DO EMPREENDIMENTO}": emp["nome"],
        "{Nº DE UNIDADES}":         n_un_str,
        "{RESPONSÁVEL TÉCNICO}":    emp.get("responsavel_tecnico", ""),
        "{CREA}":                   emp.get("crea", ""),
    }
    for row in ws_ip.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and "{" in cell.value:
                v = cell.value
                for k, val in mapa_ip.items():
                    v = v.replace(k, str(val) if val else "")
                if "CASA 01 A" in v:
                    v = v.replace(f"CASA 01 A {n_un_str}", casas_str)
                if v != cell.value:
                    cell.value = v

    # ── 3. QUADRO I ───────────────────────────────────────────────────────────
    ws_q1 = wb["QUADRO I"]
    ws_q1["C10"] = hoje_fmt
    # C16 = soma da coluna D da CAPA (linha TOTAL dinâmica)
    ws_q1["C16"] = f"=CAPA!D{total_row}"
    # Linha TOTAIS do QI (linha 39 no template) — referenciam CAPA!D{total_row}
    ws_q1["C39"] = f"=CAPA!D{total_row}"
    ws_q1["F39"] = f"=CAPA!D{total_row}"
    ws_q1["G39"] = f"=CAPA!D{total_row}"
    ws_q1["R39"] = f"=CAPA!D{total_row}"
    ws_q1["S39"] = f"=CAPA!D{total_row}"

    # ── 4. QUADRO II ──────────────────────────────────────────────────────────
    # Template: L17=CASA01, L18=linha vazia, L19=TOTAIS, L20=ÁREA REAL GLOBAL
    # Estratégia: deletar L18 vazia, inserir n linhas em L18, copiar bordas para todas
    ws_q2 = wb["QUADRO II"]
    ws_q2["C10"] = hoje_fmt

    Q2_TPL   = 17   # linha CASA01 original
    Q2_VAZIA = 18   # linha vazia — deletar
    Q2_TOT   = 19   # linha TOTAIS original

    ws_q2.delete_rows(Q2_VAZIA)
    # Agora: L17=CASA01, L18=TOTAIS

    ws_q2.insert_rows(Q2_VAZIA, amount=n)
    # Agora: L17=CASA01_tpl, L18..17+n=novas, 18+n=TOTAIS
    # ATENÇÃO: insert_rows(18, n) cria n linhas (18,19,...,17+n),
    # mas escrevemos UHs em 17,18,...,16+n — a linha 17+n fica vazia.
    # Deletar essa linha excedente antes de continuar.
    ws_q2.delete_rows(Q2_TPL + n)
    # Agora: L17..16+n=slots das UHs, L17+n=TOTAIS

    q2_totais      = Q2_TPL + n       # linha TOTAIS (corrigida após deleção)
    q2_area_global = q2_totais + 1    # linha ÁREA REAL GLOBAL

    h2 = ws_q2.row_dimensions[Q2_TPL].height

    for i in range(n):
        r      = Q2_TPL + i
        nr     = r  # alias para clareza
        capa_r = CAPA_TPL + i

        # Copiar bordas/estilo da linha 17 para todas as linhas de UH (inclusive a 1ª)
        for col in range(1, 24):
            copiar_estilo(ws_q2.cell(row=Q2_TPL, column=col),
                          ws_q2.cell(row=nr,      column=col))
        ws_q2.row_dimensions[nr].height = h2

        ws_q2.cell(row=r, column=2).value  = f"CASA {i+1:02d}"
        ws_q2.cell(row=r, column=3).value  = f"=CAPA!D{capa_r}"
        ws_q2.cell(row=r, column=4).value  = f"=CAPA!E{capa_r}"
        ws_q2.cell(row=r, column=6).value  = f"=SUM(C{r}+D{r})"
        ws_q2.cell(row=r, column=7).value  = f"=SUM(C{r}+E{r})"
        ws_q2.cell(row=r, column=11).value = f"=SUM(H{r}+I{r})"
        ws_q2.cell(row=r, column=12).value = f"=SUM(H{r}+J{r})"
        ws_q2.cell(row=r, column=13).value = f"=SUM(G{r}+L{r})"
        ws_q2.cell(row=r, column=14).value = f"=CAPA!H{capa_r}"
        ws_q2.cell(row=r, column=15).value = f"=ROUND('QUADRO II'!N{r}*'QUADRO I'!$M$39,2)"
        ws_q2.cell(row=r, column=16).value = f"=ROUND('QUADRO II'!N{r}*'QUADRO I'!$N$39,2)"
        ws_q2.cell(row=r, column=17).value = f"=ROUND('QUADRO II'!N{r}*'QUADRO I'!$O$39,2)"
        ws_q2.cell(row=r, column=18).value = f"=SUM(O{r}+P{r})"
        ws_q2.cell(row=r, column=19).value = f"=SUM(O{r}+Q{r})"
        ws_q2.cell(row=r, column=20).value = f"=SUM(F{r}+K{r}+R{r})"
        ws_q2.cell(row=r, column=21).value = f"=SUM(M{r}+S{r})"
        ws_q2.cell(row=r, column=22).value = 1

    # Atualiza TOTAIS do Q2
    f2, l2 = Q2_TPL, Q2_TPL + n - 1
    for col_letter in list("CDEFGHIJKLMNOPQRSTU"):
        ws_q2[f"{col_letter}{q2_totais}"] = (
            f"=SUMPRODUCT({col_letter}{f2}:{col_letter}{l2},"
            f"$V{f2}:$V{l2})"
        )
    ws_q2[f"V{q2_totais}"] = f"=SUM(V{f2}:V{l2})"

    # Corrigir referências ÁREA REAL GLOBAL e ÁREA EQUIVALENTE GLOBAL
    ws_q2[f"G{q2_area_global}"] = f"=T{q2_totais}"
    ws_q2[f"S{q2_area_global}"] = f"=U{q2_totais}"

    # ── 5. QUADROS IV A, IV B e IV B.1 ───────────────────────────────────────
    # Função auxiliar genérica: ajusta qualquer quadro para N unidades.
    # N <= slots_tpl → deleta excedentes
    # N > slots_tpl  → insere linhas extras copiando estilo da UH1 do template
    def ajustar_slots(ws, first, tot_tpl, n_uhs):
        slots_tpl = tot_tpl - first
        if n_uhs < slots_tpl:
            ws.delete_rows(first + n_uhs, slots_tpl - n_uhs)
        elif n_uhs > slots_tpl:
            extras = n_uhs - slots_tpl
            ws.insert_rows(tot_tpl, extras)
            h_ref = ws.row_dimensions[first].height
            for i in range(slots_tpl, n_uhs):
                nr = first + i
                for col in range(1, ws.max_column + 1):
                    copiar_estilo(ws.cell(row=first, column=col),
                                  ws.cell(row=nr,    column=col))
                ws.row_dimensions[nr].height = h_ref
        return first + n_uhs   # nova linha do TOTAIS

    # ── 5a. QUADRO IV A ── (62 slots, TOTAIS na L76) ──────────────────────────
    ws_4a = wb["QUADRO IV A"]
    IVA_FIRST   = 14
    IVA_TOT_TPL = 76

    nova_tot_4a = ajustar_slots(ws_4a, IVA_FIRST, IVA_TOT_TPL, n)

    for i in range(n):
        row_4a = IVA_FIRST + i
        row_q2 = Q2_TPL + i
        ws_4a.cell(row=row_4a, column=2).value  = f"=('QUADRO II'!B{row_q2})"
        ws_4a.cell(row=row_4a, column=3).value  = f"=('QUADRO II'!U{row_q2})"
        ws_4a.cell(row=row_4a, column=4).value  = f"='QUADRO III'!L32*0.0161290322580645"
        ws_4a.cell(row=row_4a, column=5).value  = f"=('QUADRO II'!N{row_q2})"
        ws_4a.cell(row=row_4a, column=12).value = f"=ROUND(G{row_4a}*$K${nova_tot_4a},2)"
        ws_4a.cell(row=row_4a, column=13).value = f"=('QUADRO II'!V{row_q2})"
        ws_4a.cell(row=row_4a, column=15).value = f"=SUM(M{row_4a}-N{row_4a})"

    f4a, l4a = IVA_FIRST, IVA_FIRST + n - 1
    ws_4a[f"C{nova_tot_4a}"] = f"=SUM(C{f4a}:C{l4a})"
    ws_4a[f"D{nova_tot_4a}"] = f"=SUM(D{f4a}:D{l4a})"
    ws_4a[f"E{nova_tot_4a}"] = f"=SUM(E{f4a}:E{l4a})"
    ws_4a[f"F{nova_tot_4a}"] = f"=SUMPRODUCT(F{f4a}:F{l4a},$O{f4a}:$O{l4a})"
    ws_4a[f"M{nova_tot_4a}"] = f"=SUM(M{f4a}:M{l4a})"
    ws_4a[f"O{nova_tot_4a}"] = f"=SUM(O{f4a}:O{l4a})"

    # ── 5b. QUADRO IV B ── (62 slots UH + 1 linha vazia, TOTAIS na L77) ───────
    ws_4b = wb["QUADRO IV B"]
    IVB_FIRST   = 14
    IVB_TOT_TPL = 77   # linha vazia (L76) inclusa como excedente

    nova_tot_4b = ajustar_slots(ws_4b, IVB_FIRST, IVB_TOT_TPL, n)

    for i in range(n):
        row_4b = IVB_FIRST + i
        row_q2 = Q2_TPL + i
        capa_r = CAPA_TPL + i
        ws_4b.cell(row=row_4b, column=2).value = f"=('QUADRO II'!B{row_q2})"
        ws_4b.cell(row=row_4b, column=3).value = f"=CAPA!D{capa_r}"
        ws_4b.cell(row=row_4b, column=4).value = f"='QUADRO II'!D{row_q2}"
        ws_4b.cell(row=row_4b, column=5).value = f"='QUADRO II'!F{row_q2}"
        ws_4b.cell(row=row_4b, column=6).value = f"=('QUADRO II'!K{row_q2})+('QUADRO II'!R{row_q2})"
        ws_4b.cell(row=row_4b, column=7).value = f"=SUM(E{row_4b}+F{row_4b})"
        ws_4b.cell(row=row_4b, column=8).value = f"=('QUADRO II'!N{row_q2})"
        ws_4b.cell(row=row_4b, column=9).value = f"=('QUADRO II'!V{row_q2})"

    f4b, l4b = IVB_FIRST, IVB_FIRST + n - 1
    ws_4b[f"C{nova_tot_4b}"] = f"=SUMPRODUCT(C{f4b}:C{l4b},$I{f4b}:$I{l4b})"
    ws_4b[f"D{nova_tot_4b}"] = f"=SUMPRODUCT(D{f4b}:D{l4b},$I{f4b}:$I{l4b})"
    ws_4b[f"E{nova_tot_4b}"] = f"=SUMPRODUCT(E{f4b}:E{l4b},$I{f4b}:$I{l4b})"
    ws_4b[f"F{nova_tot_4b}"] = f"=SUMPRODUCT(F{f4b}:F{l4b},$I{f4b}:$I{l4b})"
    ws_4b[f"G{nova_tot_4b}"] = f"=SUMPRODUCT(G{f4b}:G{l4b},$I{f4b}:$I{l4b})"
    ws_4b[f"H{nova_tot_4b}"] = f"=SUMPRODUCT(H{f4b}:H{l4b},$I{f4b}:$I{l4b})"
    ws_4b[f"I{nova_tot_4b}"] = f"=SUM(I{f4b}:I{l4b})"

    # ── 5c. QUADRO IV B.1 ── (62 slots UH + 1 linha vazia, TOTAIS na L78) ─────
    ws_4b1 = wb["QUADRO IV B.1"]
    IVB1_FIRST   = 15
    IVB1_TOT_TPL = 78   # linha vazia (L77) inclusa como excedente

    nova_tot_4b1 = ajustar_slots(ws_4b1, IVB1_FIRST, IVB1_TOT_TPL, n)

    for i in range(n):
        row_b1 = IVB1_FIRST + i
        row_q2 = Q2_TPL + i
        capa_r = CAPA_TPL + i
        row_4b = IVB_FIRST + i
        ws_4b1.cell(row=row_b1, column=2).value  = f"=('QUADRO II'!B{row_q2})"
        ws_4b1.cell(row=row_b1, column=3).value  = f"=CAPA!D{capa_r}"
        ws_4b1.cell(row=row_b1, column=4).value  = f"='QUADRO IV B'!D{row_4b}"
        ws_4b1.cell(row=row_b1, column=5).value  = f"=SUM(C{row_b1}+D{row_b1})"
        ws_4b1.cell(row=row_b1, column=6).value  = f"=('QUADRO II'!K{row_q2})+('QUADRO II'!R{row_q2})"
        ws_4b1.cell(row=row_b1, column=7).value  = f"=SUM(E{row_b1}+F{row_b1})"
        ws_4b1.cell(row=row_b1, column=8).value  = f"=G{row_b1}"
        ws_4b1.cell(row=row_b1, column=10).value = f"=SUM(H{row_b1}+I{row_b1})"
        ws_4b1.cell(row=row_b1, column=11).value = f"=('QUADRO II'!N{row_q2})"
        ws_4b1.cell(row=row_b1, column=12).value = f"=('QUADRO II'!V{row_q2})"

    f4b1, l4b1 = IVB1_FIRST, IVB1_FIRST + n - 1
    ws_4b1[f"C{nova_tot_4b1}"] = f"=SUMPRODUCT(C{f4b1}:C{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"D{nova_tot_4b1}"] = f"=SUMPRODUCT(D{f4b1}:D{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"E{nova_tot_4b1}"] = f"=SUMPRODUCT(E{f4b1}:E{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"F{nova_tot_4b1}"] = f"=SUMPRODUCT(F{f4b1}:F{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"G{nova_tot_4b1}"] = f"=SUMPRODUCT(G{f4b1}:G{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"H{nova_tot_4b1}"] = f"=SUMPRODUCT(H{f4b1}:H{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"I{nova_tot_4b1}"] = f"=SUMPRODUCT(I{f4b1}:I{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"J{nova_tot_4b1}"] = f"=SUMPRODUCT(J{f4b1}:J{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"K{nova_tot_4b1}"] = f"=SUMPRODUCT(K{f4b1}:K{l4b1},$L{f4b1}:$L{l4b1})"
    ws_4b1[f"L{nova_tot_4b1}"] = f"=SUM(L{f4b1}:L{l4b1})"

    # ── 6. QUADRO V — atualizar referências e textos com N dinâmico ─────────
    ws_5 = wb["QUADRO V"]

    # D27 e F27 referenciam a 1ª linha de UH do QUADRO II e CAPA
    # Para n=1: QUADRO II linha Q2_TPL, CAPA linha CAPA_TPL
    # O template só tem 1 grupo (L27). Para empreendimentos homogêneos (1 tipo de UH)
    # todas as unidades são idênticas — basta atualizar L27 e limpar L28:L32.
    primeira_uh_q2   = Q2_TPL          # linha da 1ª UH no QUADRO II
    primeira_uh_capa = CAPA_TPL        # linha da 1ª UH na CAPA

    ws_5["D27"] = f"='QUADRO II'!F{primeira_uh_q2}"
    ws_5["F27"] = f"=CAPA!H{primeira_uh_capa}"

    # Atualizar texto de B27 — "A fração ideal 1 a N com área"
    ws_5["B27"] = f"A fração ideal  1  a  {n} com área "

    # Limpar linhas de grupos extras (L28:L32) — #REF! do template
    from openpyxl.utils import column_index_from_string
    for r_v in range(28, 33):
        for col_v in ["B", "D", "E", "F", "G"]:
            cell_v = ws_5.cell(row=r_v, column=column_index_from_string(col_v))
            if cell_v.value is not None:
                cell_v.value = None

    # Atualizar texto B36 — "CASAS 01 A N" automático
    casas_b36 = f"CASA 01" if n == 1 else f"CASAS 01 A {n:02d}"
    ws_5["B36"] = (f"{casas_b36} - CONFORME MEMORIAL DE INSTITUIÇÃO DE CONDOMÍNIO"
                   f" E CERTIDÃO DE LANÇAMENTO.")

    wb.save(out)
    print(f"  Quadros ABNT: {out}")
    return out


# ── Main ─────────────────────────────────────────────────────────────────────


# ── Processa e exporta checklists de aprovação ────────────────────────────────

STATUS_VALIDOS = {"SIM", "NÃO", "NAO", "SOLICITADO", "INEXISTE", "APROVADO"}

def _get_nome_titulo(props):
    """Retorna o valor do campo título (Name) de uma página Notion."""
    for campo in ("Name", "name", "Nome", "NOME"):
        p = props.get(campo)
        if p and p.get("type") == "title":
            itens = p.get("title", [])
            return "".join(i.get("plain_text", "") for i in itens).strip()
    # fallback: primeiro campo título encontrado
    for p in props.values():
        if p.get("type") == "title":
            itens = p.get("title", [])
            return "".join(i.get("plain_text", "") for i in itens).strip()
    return ""

def _get_select_valor(prop):
    """Lê um campo select ou rich_text como string."""
    if not prop:
        return None
    t = prop.get("type", "")
    if t == "select":
        s = prop.get("select")
        return s.get("name", "").strip() if s else None
    if t == "rich_text":
        itens = prop.get("rich_text", [])
        return "".join(i.get("plain_text", "") for i in itens).strip() or None
    return None

def processar_checklist_pagina(page):
    """
    Converte uma página do checklist em dict:
      { "nome": <titulo>, "campos": { <campo>: <status> , ... } }
    Campos do tipo 'title' são ignorados (é o nome da linha).
    """
    props = page.get("properties", {})
    nome  = _get_nome_titulo(props)

    campos = {}
    for campo, prop in props.items():
        if prop.get("type") == "title":
            continue  # já virou 'nome'
        valor = _get_select_valor(prop)
        if valor is not None:
            campos[campo] = valor

    return {"nome": nome, "campos": campos}

def calcular_stats(itens):
    """
    Conta SIM / NÃO / SOLICITADO / APROVADO / INEXISTE
    por célula (cada campo de cada item = 1 célula).
    INEXISTE é excluído dos denominadores de %, conforme solicitado.
    """
    total = sim = nao = solicitado = aprovado = inexiste = 0
    for item in itens:
        for v in item["campos"].values():
            total += 1
            vu = v.upper().strip()
            if vu in ("SIM",):                  sim        += 1
            elif vu in ("NÃO", "NAO"):          nao        += 1
            elif vu == "SOLICITADO":             solicitado += 1
            elif vu == "APROVADO":               aprovado   += 1
            elif vu == "INEXISTE":               inexiste   += 1

    considerados = total - inexiste  # denominador real
    def pct(n): return round(n / considerados * 100, 1) if considerados else 0

    return {
        "total_celulas":   total,
        "inexiste":        inexiste,
        "considerados":    considerados,
        "sim":             sim,
        "nao":             nao,
        "solicitado":      solicitado,
        "aprovado":        aprovado,
        "pct_iniciados":   pct(sim),
        "pct_solicitados": pct(solicitado),
        "pct_aprovados":   pct(aprovado),
    }

def _relation_ids(props):
    """Retorna set de page_ids (normalizados sem hífen) de TODAS as
    propriedades do tipo 'relation' da página. Notion retorna IDs em UUID
    com hífens, mas em outros contextos sem — normalizamos p/ comparar."""
    ids = set()
    for prop in props.values():
        if prop.get("type") != "relation":
            continue
        for rel in prop.get("relation", []) or []:
            rid = (rel.get("id") or "").replace("-", "").lower()
            if rid:
                ids.add(rid)
    return ids

def gerar_checklists_json(empreendimentos):
    """
    Busca os 4 BDs de checklist no Notion e grava data_checklists.json.

    Casa cada linha de checklist com um empreendimento por RELATION
    (page_id do empreendimento presente em qualquer campo relation da
    linha). Como fallback, mantém o match por título — para o caso de
    algum BD futuro usar título em vez de relação.

    Recebe a lista completa de empreendimentos (dicts), pois precisa
    do 'id' de cada um para o match por relation.
    """
    print("\n" + "─" * 50)
    print("Buscando checklists de aprovação...")

    # 1. Busca todas as páginas de cada BD
    paginas_por_tab = {}
    for tab_key, cfg in CHECKLISTS_CONFIG.items():
        db_id = cfg["db_id"].replace("-", "")
        paginas = buscar_paginas(db_id, HEADERS_CL, cfg["label"])
        paginas_por_tab[tab_key] = paginas

    # 2. Mapas de lookup — por page_id (relation) e por nome (fallback)
    ids_para_nome = {
        (e["id"] or "").replace("-", "").lower(): e["nome"]
        for e in empreendimentos if e.get("id")
    }
    nomes_upper = {e["nome"].strip().upper(): e["nome"] for e in empreendimentos}

    resultado = {}
    stats_match = {"por_relation": 0, "por_titulo": 0, "sem_match": 0}

    for tab_key, paginas in paginas_por_tab.items():
        for page in paginas:
            props = page.get("properties", {})
            nome_match = None

            # 2a. Match por RELATION (caminho principal)
            for rid in _relation_ids(props):
                if rid in ids_para_nome:
                    nome_match = ids_para_nome[rid]
                    stats_match["por_relation"] += 1
                    break

            # 2b. Fallback: match por título (caso o BD não use relation)
            if not nome_match:
                titulo = _get_nome_titulo(props).strip().upper()
                if titulo and titulo != "UNTITLED":
                    if titulo in nomes_upper:
                        nome_match = nomes_upper[titulo]
                    else:
                        for nu, norig in nomes_upper.items():
                            if titulo in nu or nu in titulo:
                                nome_match = norig; break
                    if nome_match:
                        stats_match["por_titulo"] += 1

            if not nome_match:
                stats_match["sem_match"] += 1
                continue

            item = processar_checklist_pagina(page)
            resultado.setdefault(nome_match, {})
            resultado[nome_match].setdefault(tab_key, {"itens": []})
            resultado[nome_match][tab_key]["itens"].append(item)

    print(f"  Match por relation: {stats_match['por_relation']}  "
          f"por titulo: {stats_match['por_titulo']}  "
          f"sem match: {stats_match['sem_match']}")

    # 3. Calcula stats por tab por empreendimento
    for nome, tabs in resultado.items():
        for tab_key, dados in tabs.items():
            dados["stats"] = calcular_stats(dados["itens"])

    saida = {
        "updated_at": datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
        "checklists": resultado,
    }

    with open("data_checklists.json", "w", encoding="utf-8") as f:
        json.dump(saida, f, ensure_ascii=False, indent=2)

    total_tabs = sum(len(tabs) for tabs in resultado.values())
    print(f"data_checklists.json: {len(resultado)} empreendimento(s), {total_tabs} tab(s) com dados")
    return resultado


def main():
    print("=" * 60)
    print("fetch_empreendimentos.py — Morais Engenharia  v3")
    print("=" * 60)

    # 1. Busca empreendimentos
    paginas_emp = buscar_paginas(NOTION_DB, HEADERS, "EMPREENDIMENTOS")

    # 2. Busca unidades
    paginas_uh = buscar_paginas(NOTION_DB_UH, HEADERS_UH, "UNIDADES DO EMPREENDIMENTO")
    unidades = []
    for p in paginas_uh:
        try:
            unidades.append(processar_unidade(p))
        except Exception as ex:
            print(f"  ERRO UH {p.get('id','?')}: {ex}")

    print(f"\nUnidades processadas: {len(unidades)}")

    # 3. Processa empreendimentos e gera documentos
    empreendimentos = []
    for p in paginas_emp:
        try:
            emp = processar_pagina(p)
            if not emp["nome"]:
                print(f"  IGNORADO: sem nome (id={p.get('id','?')})"); continue

            empreendimentos.append(emp)
            print(f"\n{'─'*50}")
            print(f"  {emp['nome']} — {emp['status_label']}  (RV{emp['revisao']})")

            # Cada gerador em seu próprio try/except: falha em um NÃO deve
            # cancelar os demais para o mesmo empreendimento.
            for _fn, _label in (
                (gerar_fre,                 "FRE"),
                (gerar_carta_proposta,      "Carta Proposta"),
                (lambda e: gerar_memorial(e, "HABITACAO"),      "Memorial Habitação"),
                (lambda e: gerar_memorial(e, "INFRAESTRUTURA"), "Memorial Infraestrutura"),
                (lambda e: gerar_quadros_abnt(e, unidades),     "Quadros ABNT"),
                (gerar_codigo_boas_praticas,"Código de Boas Práticas"),
                (gerar_declaracao_abnt,     "Declaração ABNT"),
                (gerar_parecer_estrutural,  "Parecer Estrutural"),
            ):
                try:
                    _fn(emp)
                except Exception as _ex:
                    import traceback
                    print(f"  ERRO gerando {_label}: {_ex}")
                    traceback.print_exc()

        except Exception as ex:
            import traceback
            print(f"  ERRO {p.get('id','?')}: {ex}")
            traceback.print_exc()

    empreendimentos.sort(key=lambda x: x["nome"].lower())

    saida = {
        "updated_at": datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
        "empreendimentos": empreendimentos,
    }
    with open("data_emp.json", "w", encoding="utf-8") as f:
        json.dump(saida, f, ensure_ascii=False, indent=2)

    print(f"\n{'=' * 60}")
    print(f"data_emp.json: {len(empreendimentos)} empreendimento(s)")
    print("=" * 60)

    # ── 4. Gera checklists de aprovação ──────────────────────────────────────
    try:
        gerar_checklists_json(empreendimentos)
    except Exception as ex:
        import traceback
        print(f"ERRO gerando data_checklists.json: {ex}")
        traceback.print_exc()
        # grava JSON vazio para o site não quebrar com 404
        with open("data_checklists.json", "w", encoding="utf-8") as f:
            json.dump({
                "updated_at": datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
                "checklists": {},
            }, f, ensure_ascii=False, indent=2)

    print(f"\n{'=' * 60}")
    print("Concluido!")
    print("=" * 60)

if __name__ == "__main__":
    main()

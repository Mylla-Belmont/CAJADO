import os, re, shutil, html, math
from openpyxl import load_workbook

ROOT = os.path.dirname(os.path.abspath(__file__))
DOCS = os.path.join(ROOT, "docs")
ASSETS = os.path.join(DOCS, "assets")
ORIG = os.path.join(DOCS, "originais")
REF = os.path.join(ROOT, "referencias")

PROCESS_STAGES = [
    {"slug": "selecao-dos-jogos", "title": "Seleção dos jogos", "source": "selecao_jogos_editavel (1).xlsx", "desc": "Tabelas referentes à etapa de seleção dos jogos."},
    {"slug": "analise-dos-manuais", "title": "Análise dos manuais", "source": "Analise dos manuais.xlsx", "desc": "Tabelas referentes à análise dos manuais dos jogos selecionados."},
    {"slug": "consolidacao-dos-resultados", "title": "Consolidação dos resultados", "source": "Consolidação dos resultados.xlsx", "desc": "Tabelas referentes à consolidação dos resultados da análise."},
    {"slug": "criacao-do-catalogo", "title": "Criação do catálogo", "source": "Criação do catalogo.xlsx", "desc": "Tabelas referentes à criação do catálogo."},
]

CATALOG_SOURCE = os.path.join(REF, "Catalogo.xlsx")
SITE_NAME = "CAJADO"
SITE_FULL = "Catálogo de Jogos Analógicos e Digitais Orientado a Requisitos Não Funcionais"
SITE_TAG = "Um catálogo de requisitos não funcionais para adaptação de jogos analógicos para o meio digital."


def slugify(text):
    text = str(text).strip().lower()
    repl = {"á":"a","à":"a","â":"a","ã":"a","ä":"a","é":"e","ê":"e","í":"i","ó":"o","ô":"o","õ":"o","ú":"u","ü":"u","ç":"c","ñ":"n"}
    for k,v in repl.items():
        text = text.replace(k,v)
    text = re.sub(r"[^a-z0-9]+", "-", text)
    return text.strip("-") or "item"

def is_number(value):
    if isinstance(value, bool): return False
    if isinstance(value, (int, float)):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)): return False
        return True
    if isinstance(value, str):
        s = value.strip().replace(",", ".")
        if re.fullmatch(r"-?\d+(\.\d+)?", s):
            try: float(s); return True
            except: return False
    return False

def fmt_cell(value):
    if value is None: return ""
    if isinstance(value, bool): return "Sim" if value else "Não"
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value): return ""
        if value.is_integer(): return str(int(value))
        return f"{value:.10g}"
    if isinstance(value, int): return str(value)
    return str(value)

def cell_html(value):
    text = fmt_cell(value)
    if text == "": return ""
    escaped = html.escape(text).replace("\r\n","\n").replace("\r","\n").replace("\n","<br>\n")
    return escaped

def norm_text(s):
    s = str(s or "").strip().lower()
    repl = {"á":"a","à":"a","â":"a","ã":"a","é":"e","ê":"e","í":"i","ó":"o","ô":"o","õ":"o","ú":"u","ü":"u","ç":"c"}
    for k,v in repl.items(): s = s.replace(k,v)
    return s

def extract_table(ws):
    rows = []
    for row in ws.iter_rows():
        rows.append([c.value for c in row])
    if not rows: return None
    def row_empty(r):
        for v in r:
            if v is None: continue
            if isinstance(v, str) and v.strip() == "": continue
            return False
        return True
    last = len(rows)-1
    while last >= 0 and row_empty(rows[last]): last -= 1
    if last < 0: return None
    rows = rows[:last+1]
    max_col = 0
    for r in rows:
        for i,v in enumerate(r):
            if v is None: continue
            if isinstance(v,str) and v.strip() == "": continue
            if i+1 > max_col: max_col = i+1
    if max_col == 0: return None
    rows = [(r[:max_col] + [None]*(max_col-len(r))) for r in rows]
    header = rows[0]
    data_rows = rows[1:]
    note = None
    if len(data_rows) >= 2:
        r2 = data_rows[0]
        non_empty = [(i,v) for i,v in enumerate(r2) if v is not None and str(v).strip()!=""]
        r3 = data_rows[1]
        r3_non_empty = [v for v in r3 if v is not None and str(v).strip()!=""]
        if len(non_empty)==1 and len(str(non_empty[0][1]).strip())>30 and len(r3_non_empty)>=2:
            note = str(non_empty[0][1]).strip()
            data_rows = data_rows[1:]
    cleaned = [r for r in data_rows if any(v is not None and str(v).strip()!="" for v in r)]
    return {"header": header, "rows": cleaned, "note": note, "cols": max_col}


def render_table_html(table, table_id, title):
    header = table["header"]; rows = table["rows"]; cols = table["cols"]; note = table["note"]
    numeric_col = [False]*cols
    for ci in range(cols):
        num=0; non=0
        for r in rows:
            v = r[ci] if ci < len(r) else None
            if v is None or (isinstance(v,str) and v.strip()==""): continue
            non+=1
            if is_number(v): num+=1
        if non>0 and (num/non)>=0.75: numeric_col[ci]=True
    out = []
    out.append(f'<section class="table-section" id="{html.escape(table_id)}" data-table-section>')
    out.append('  <div class="table-section-header">')
    out.append(f'    <h2 class="table-title">{html.escape(title)}</h2>')
    count = len(rows)
    out.append(f'    <p class="table-meta">{count} registro{"s" if count!=1 else ""}</p>')
    out.append('  </div>')
    if note:
        out.append(f'  <p class="table-note"><strong>Nota:</strong> {cell_html(note)}</p>')
    out.append('  <div class="table-toolbar">')
    out.append(f'    <label class="search-label" for="search-{html.escape(table_id)}">Buscar nesta tabela</label>')
    out.append('    <div class="search-controls">')
    out.append(f'      <input type="search" id="search-{html.escape(table_id)}" class="table-search" data-table-search="{html.escape(table_id)}" placeholder="Digite para filtrar..." autocomplete="off">')
    out.append(f'      <button type="button" class="btn-clear" data-clear-search="{html.escape(table_id)}">Limpar</button>')
    out.append('    </div>')
    out.append(f'    <p class="search-result" data-search-result="{html.escape(table_id)}" aria-live="polite">{count} registro{"s" if count!=1 else ""} exibido{"s" if count!=1 else ""}</p>')
    out.append('  </div>')
    out.append(f'  <div class="table-wrap" tabindex="0" role="region" aria-label="{html.escape(title)}">')
    out.append(f'    <table class="data-table" data-searchable-table="{html.escape(table_id)}">')
    out.append('      <thead><tr>')
    for ci in range(cols):
        h = header[ci] if ci < len(header) else None
        h_text = fmt_cell(h).strip()
        cls = ' class="col-num"' if numeric_col[ci] else ""
        label = html.escape(h_text) if h_text else f"Coluna {ci+1}"
        out.append(f'          <th scope="col"{cls}>{label}</th>')
    out.append('      </tr></thead><tbody>')
    for r in rows:
        out.append('        <tr>')
        for ci in range(cols):
            v = r[ci] if ci < len(r) else None
            cls = ' class="col-num"' if numeric_col[ci] else ""
            out.append(f'          <td{cls}>{cell_html(v)}</td>')
        out.append('        </tr>')
    if not rows:
        out.append(f'        <tr><td colspan="{cols}" class="empty-row">Nenhum registro.</td></tr>')
    out.append('      </tbody></table></div>')
    out.append('  <p class="scroll-hint">Deslize horizontalmente para ver mais colunas, se necessário.</p>')
    out.append('</section>')
    return "\n".join(out)

def char_slug(name):
    s = norm_text(name)
    if "adequa" in s: return "adequacao"
    if "intera" in s: return "interacao"
    if "confiab" in s: return "confiabilidade"
    if "desempen" in s or "eficien" in s: return "desempenho"
    if "flex" in s: return "flexibilidade"
    if "seguran" in s: return "seguranca"
    if "compat" in s: return "compatibilidade"
    if "manuten" in s: return "manutenibilidade"
    if "portab" in s: return "portabilidade"
    return "geral"

def char_icon(name):
    s = char_slug(name)
    icons = {
        "adequacao": "&#9878;",      # scales/balance
        "interacao": "&#9995;",      # hand/interaction
        "confiabilidade": "&#9670;", # diamond
        "desempenho": "&#9889;",     # bolt
        "flexibilidade": "&#10022;", # lozenge
        "seguranca": "&#9672;",      # shield-like
    }
    return icons.get(s, "&#9679;")


def load_catalog():
    if not os.path.exists(CATALOG_SOURCE):
        return []
    wb = load_workbook(CATALOG_SOURCE, data_only=True)
    ws = wb.active
    headers = []
    for i, cell in enumerate(next(ws.iter_rows(min_row=1, max_row=1)), 1):
        headers.append(fmt_cell(cell.value).strip())
    items = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(v is not None and str(v).strip() != "" for v in row):
            continue
        rec = {}
        for i, h in enumerate(headers):
            rec[h] = fmt_cell(row[i]).strip() if i < len(row) else ""
        # normalize key names
        item = {
            "id": rec.get("Identificador", ""),
            "nome": rec.get("Nome", ""),
            "descricao": rec.get("Descrição", rec.get("Descricao", "")),
            "caracteristica": rec.get("Característica de qualidade", rec.get("Caracteristica de qualidade", "")),
            "subcaracteristica": rec.get("Subcaracterística de qualidade", rec.get("Subcaracteristica de qualidade", "")),
            "mecanicas": rec.get("Mecânicas associadas", rec.get("Mecanicas associadas", "")),
            "justificativa": rec.get("Justificativa", ""),
            "aplicabilidade": rec.get("Aplicabilidade", ""),
            "criterio": rec.get("Critério de verificação", rec.get("Criterio de verificação", rec.get("Criterio de verificacao", ""))),
            "evidencias": rec.get("Evidências documentais", rec.get("Evidencias documentais", "")),
        }
        if item["id"] or item["nome"]:
            items.append(item)
    return items


def split_mecanicas(s):
    if not s: return []
    parts = re.split(r";\s*", s)
    return [p.strip() for p in parts if p.strip()]


def catalog_stats(items):
    chars = {}
    subs = {}
    mecs = {}
    for it in items:
        c = it['caracteristica']
        chars[c] = chars.get(c, 0) + 1
        subs[it['subcaracteristica']] = subs.get(it['subcaracteristica'], 0) + 1
        for m in split_mecanicas(it['mecanicas']):
            mecs[m] = mecs.get(m, 0) + 1
    return chars, subs, mecs



def esc(x): return html.escape(str(x), quote=True)

LOGO = '''<svg viewBox="0 0 48 48" fill="none" aria-hidden="true"><path d="M24 42V15C24 3 9 3 9 13" stroke="currentColor" stroke-width="4" stroke-linecap="round"/><path d="m24 13 10 7-10 7-10-7 10-7Z" fill="currentColor"/><path d="M7 31h5v5H7zm30-14h5v5h-5zm0 15h5v5h-5z" fill="currentColor" opacity=".65"/></svg>'''
HERO_ART = '''<svg class="hero-art" viewBox="0 0 500 250" fill="none" aria-hidden="true"><defs><pattern id="grid" width="24" height="24" patternUnits="userSpaceOnUse"><path d="M24 0H0V24" stroke="#a7e5cf" stroke-opacity=".15"/></pattern></defs><rect width="500" height="250" fill="url(#grid)"/><path d="M35 137 152 75l115 62-115 65L35 137Z" fill="#d5a66a" stroke="#ffe3a3" stroke-width="2"/><path d="M35 137v12l117 65 115-65v-12l-115 65-117-65Z" fill="#94633d"/><path d="m64 121 116 64m-86-79 116 63m-87-79 117 63M64 153 180 90M94 169l116-63m-87 79 117-64" stroke="#916442" stroke-width="1.5"/><g transform="translate(104 71)"><path d="M16 19a10 10 0 1 0 0-19 10 10 0 0 0 0 19ZM9 18 0 45l9 3 7-12 7 12 9-3-9-27Z" fill="#f4d48e" stroke="#152e31" stroke-width="2"/></g><g transform="translate(166 109)"><rect width="35" height="35" rx="7" fill="#fff0ce" stroke="#243d3b" stroke-width="2" transform="rotate(-13 17 17)"/><circle cx="9" cy="10" r="3" fill="#203b38"/><circle cx="17" cy="17" r="3" fill="#203b38"/><circle cx="25" cy="24" r="3" fill="#203b38"/></g><path d="M251 107h49m-12-12 12 12-12 12" stroke="#f4d48e" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" stroke-dasharray="5 6"/><rect x="315" y="37" width="150" height="154" rx="13" fill="#102b31" stroke="#a7e5cf" stroke-width="2"/><rect x="327" y="49" width="126" height="116" rx="5" fill="#254b4b"/><path d="M327 87h126m-126 39h126m-84-77v116m42-116v116" stroke="#73a99b" stroke-opacity=".6"/><rect x="336" y="58" width="23" height="23" rx="3" fill="#f3c777"/><rect x="378" y="97" width="23" height="23" rx="3" fill="#9be2bd"/><path d="m422 138 9-9 9 9-9 9-9-9Z" fill="#df916f"/><circle cx="390" cy="178" r="4" fill="#a7e5cf"/><path d="M367 192v12m46-12v12m-61 0h76" stroke="#a7e5cf" stroke-width="3" stroke-linecap="round"/><text x="150" y="235" text-anchor="middle" fill="#f7db9e" font-size="12" font-family="sans-serif" letter-spacing="2">ANALÓGICO</text><text x="390" y="235" text-anchor="middle" fill="#a7e5cf" font-size="12" font-family="sans-serif" letter-spacing="2">DIGITAL</text></svg>'''


def page_template(*,title,content,root_path='',process=False,description=SITE_TAG,**kwargs):
    nav = f'''<header class="topbar"><div class="top-inner"><a class="brand" href="{root_path}index.html" aria-label="CAJADO — início">{LOGO}<span>CAJADO<span class="brand-sub">CATÁLOGO DE REQUISITOS</span></span></a><nav aria-label="Navegação principal"><a href="{root_path}index.html" {'aria-current="page"' if not process else ''}>Catálogo</a><a href="{root_path}processo.html" {'aria-current="page"' if process else ''}>Processo de Pesquisa</a></nav></div></header>'''
    return f'''<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><meta name="description" content="{esc(description)}"><meta name="theme-color" content="#173c3a"><title>{esc(title)} | CAJADO</title><link rel="icon" href="{root_path}assets/cajado.svg" type="image/svg+xml"><link rel="stylesheet" href="{root_path}assets/style.css"></head><body><a class="skip-link" href="#conteudo">Pular para o conteúdo</a>{nav}<main id="conteudo" class="{'process-main' if process else 'catalog-main'}">{content}</main><footer class="footer"><div><strong>CAJADO</strong><span>{esc(SITE_FULL)}</span></div><a href="{root_path}index.html">Catálogo</a></footer><script src="{root_path}assets/script.js" defer></script></body></html>'''


def render_catalog_cards(items):
    chars,subs,mecs=catalog_stats(items)
    opts=lambda vals: ''.join(f'<option value="{esc(x)}">{esc(x)}</option>' for x in sorted(vals,key=norm_text))
    out=['''<section id="explorar" class="explorer" aria-labelledby="explore-title"><div class="section-head"><div><p class="eyebrow">Explore o acervo</p><h2 id="explore-title">Encontre requisitos para seu jogo</h2><p>Selecione a mecânica ou a característica de qualidade que deseja investigar.</p></div><a class="text-link" href="originais/Catalogo.xlsx" download>↓ Baixar catálogo (.xlsx)</a></div><div class="category-grid" aria-label="Categorias de qualidade">''']
    for c,count in chars.items():
        out.append(f'<button class="category cat-{char_slug(c)}" data-category="{esc(c)}" aria-pressed="false"><span class="category-icon" aria-hidden="true">{char_icon(c)}</span><span><strong>{esc(c)}</strong><small>{count} requisitos</small></span><span aria-hidden="true" class="cat-arrow">›</span></button>')
    out.append(f'''</div><div class="filter-panel"><div class="search-line"><div class="field search-field"><label for="catalog-search">Buscar no catálogo</label><div class="search-box"><span aria-hidden="true">⌕</span><input id="catalog-search" type="search" placeholder="Ex.: pontuação, RQ-001, aleatorização"></div></div><button class="secondary clear" id="catalog-clear" type="button">Limpar filtros</button></div><div class="filter-grid"><div class="field"><label for="filter-char">Característica de qualidade</label><select id="filter-char"><option value="">Todas</option>{opts(chars)}</select></div><div class="field"><label for="filter-sub">Subcaracterística</label><select id="filter-sub"><option value="">Todas</option>{opts(subs)}</select></div><div class="field"><label for="filter-mec">Mecânica associada</label><select id="filter-mec"><option value="">Todas</option>{opts(mecs)}</select></div></div></div><div class="result-toolbar"><div><h3 id="catalog-count" aria-live="polite">{len(items)} requisitos</h3><p id="active-filters" class="muted">Todas as categorias</p></div><div class="view-tools"><button id="saved-filter" class="secondary" aria-pressed="false">☆ Salvos <span id="saved-count">0</span></button><div class="view-toggle" role="group" aria-label="Visualização"><button data-view="cards" aria-pressed="true">▦ Cards</button><button data-view="list" aria-pressed="false">☰ Lista</button></div></div></div><div class="catalog-grid" id="catalog-grid">''')
    for it in items:
        c=it['caracteristica']; m=split_mecanicas(it['mecanicas']); rid=it['id']; tags=''.join(f'<button class="mec-tag" data-mechanic="{esc(x)}" title="Filtrar por {esc(x)}">{esc(x)}</button>' for x in m)
        links=' · '.join(re.findall(r'(?:G|Q|OP)-\d+',it['evidencias'].split('\n')[0]))
        fields=''.join(f'<div class="detail-field"><h4>{title}</h4><p>{cell_html(it[key])}</p></div>' for title,key in [('Quando aplicar','aplicabilidade'),('Justificativa','justificativa'),('Critério de verificação','criterio')])
        out.append(f'''<article class="rq-card cat-{char_slug(c)}" id="{esc(rid)}" data-rq-card data-char="{esc(c)}" data-sub="{esc(it['subcaracteristica'])}" data-mecs="{esc(it['mecanicas'])}"><div class="card-top"><span class="rq-id">{esc(rid)}</span><button class="save" type="button" data-save="{esc(rid)}" aria-label="Salvar {esc(rid)}" aria-pressed="false" title="Salvar requisito">☆</button></div><span class="quality-label"><span aria-hidden="true">{char_icon(c)}</span> {esc(c)}</span><h3>{esc(it['nome'])}</h3><p class="rq-description">{cell_html(it['descricao'])}</p><div class="card-meta"><span class="meta-label">Subcaracterística</span><strong>{esc(it['subcaracteristica'])}</strong><span class="meta-label">Mecânicas associadas</span><div class="tags">{tags}</div></div><details class="rq-details"><summary>Consultar requisito <span aria-hidden="true">+</span></summary><div class="detail-body">{fields}<details class="evidence"><summary>Evidências documentais e vínculos GQO <span aria-hidden="true">+</span></summary><p>{cell_html(it['evidencias'])}</p></details><p class="gqo-line">{esc(links)}</p><button class="secondary copy-link" data-copy="{esc(rid)}" type="button">Copiar link do requisito</button></div></details></article>''')
    out.append('''</div><div id="no-results" class="empty" hidden><h3>Nenhum requisito encontrado</h3><p>Tente outra palavra ou limpe os filtros.</p><button class="secondary" id="empty-clear">Limpar filtros</button></div><div class="more-area"><button id="show-more" class="secondary" hidden>Mostrar mais requisitos</button><p id="shown-count" class="muted" aria-live="polite"></p></div><p id="feedback" class="sr-only" role="status"></p></section>''')
    return '\n'.join(out)


def build_index(catalog_items,stage_summaries,nav_html,root_path):
    chars,subs,mecs=catalog_stats(catalog_items)
    content=f'''<section class="hero"><div class="hero-copy"><p class="hero-kicker">DO TABULEIRO À TELA</p><h1>CAJADO<span class="hero-dot">.</span></h1><p class="hero-name">{esc(SITE_FULL)}</p><p class="hero-lead">Uma referência reutilizável para identificar e especificar requisitos de qualidade durante a adaptação das mecânicas de jogos de tabuleiro para o meio digital.</p><a class="primary" href="#explorar">Explorar catálogo <span aria-hidden="true">↓</span></a></div><div class="hero-visual">{HERO_ART}</div></section><div class="stats" aria-label="Composição do catálogo"><div><strong>{len(catalog_items)}</strong><span>Requisitos</span></div><div><strong>{len(mecs)}</strong><span>Categorias de mecânicas</span></div><div><strong>{len(chars)}</strong><span>Características de qualidade</span></div><div><strong>{len(subs)}</strong><span>Subcaracterísticas</span></div></div><details class="guide"><summary><div><p class="eyebrow">Como utilizar</p><h2>Da mecânica ao requisito</h2></div><span class="plus" aria-hidden="true">+</span></summary><ol><li><span>01</span><div><strong>Identifique</strong><p>Escolha a mecânica que será adaptada.</p></div></li><li><span>02</span><div><strong>Investigue</strong><p>Explore as necessidades de qualidade.</p></div></li><li><span>03</span><div><strong>Especifique</strong><p>Consulte a aplicabilidade e o critério de verificação.</p></div></li></ol><p class="guide-note">Catálogo preliminar, estruturado com referência à ISO/IEC 25010:2023. Utilize os requisitos como apoio à especificação, considerando o contexto do seu jogo.</p></details>{render_catalog_cards(catalog_items)}'''
    return page_template(title='Catálogo',content=content)


def build_process(stage_summaries):
    descriptions=['Aplicação dos critérios de seleção em duas etapas, até a escolha dos manuais analisados.','Extração dos trechos dos manuais, identificação de mecanismos e mecânicas e análise dos desafios de adaptação digital.','Agrupamento das necessidades de qualidade e associação às características da ISO/IEC 25010:2023.','Definição das metas, questões e operacionalizações conforme a abordagem GQO.']
    stages=[]
    for i,st in enumerate(PROCESS_STAGES):
        s=stage_summaries[st['slug']]; sheets=''.join(f'<li>{esc(x)}</li>' for x in s['sheets'])
        stages.append(f'''<details class="process-step"><summary><span class="step-num">0{i+1}</span><span><strong>{esc(st['title'])}</strong><small>{s['table_count']} conjuntos de registros</small></span><span class="plus" aria-hidden="true">+</span></summary><div class="step-body"><p>{descriptions[i]}</p><ul class="sheet-list">{sheets}</ul><div class="actions"><a class="primary" href="pages/{st['slug']}.html">Explorar registros →</a><a class="secondary" href="originais/{esc(st['source'])}" download>↓ Arquivo original</a></div></div></details>''')
    content=f'''<section class="process-intro"><p class="eyebrow">Rastreabilidade e metodologia</p><h1>Processo de Pesquisa</h1><p>Conheça o percurso de construção do CAJADO, da seleção de jogos à consolidação do catálogo. Os registros originais permanecem disponíveis para consulta.</p><a class="secondary" href="originais/Artigo.pdf">Ler artigo de referência ↗</a></section><section class="research-summary"><h2>Sobre a pesquisa</h2><details class="process-step"><summary><strong>Objetivo e escopo</strong><span class="plus" aria-hidden="true">+</span></summary><div class="step-body"><p>Apoiar a identificação e especificação de requisitos não funcionais para a transposição de mecânicas de jogos analógicos ao digital, com base na Tétrade Elementar de Schell, na análise documental de manuais e na ISO/IEC 25010:2023.</p><p>O artigo descreve o artefato como preliminar. Demonstração e avaliação foram previstas como trabalhos futuros.</p></div></details><details class="process-step"><summary><strong>Base documental e jogos analisados</strong><span class="plus" aria-hidden="true">+</span></summary><div class="step-body"><p>De 340 jogos da lista inicial, 36 passaram pela primeira etapa e nove atenderam aos critérios da segunda. Cinco tiveram a leitura integral dos manuais concluída:</p><div class="game-tags">{''.join(f'<span>{x}</span>' for x in ['Beacon Patrol','Canvas','Imperial Miners','Red Rising','Rolling Realms'])}</div><p>O artigo registra 173 trechos extraídos e 422 ocorrências de mecânicas.</p></div></details><details class="process-step"><summary><strong>Estrutura GQO</strong><span class="plus" aria-hidden="true">+</span></summary><div class="step-body"><div class="gqo-grid"><div><strong>Goal · 51 metas</strong><p>Objetivos de qualidade.</p></div><div><strong>Question · 118 questões</strong><p>Investigação das necessidades de qualidade.</p></div><div><strong>Operationalization · 118 operacionalizações</strong><p>Possíveis formas de atender às metas.</p></div></div><p>As recomendações não constituem soluções obrigatórias. Os requisitos apresentados no CAJADO seguem a planilha final de referência, que mantém vínculos candidatos com esses elementos.</p></div></details></section><section class="research-stages"><div class="section-head"><div><p class="eyebrow">Documentação</p><h2>Etapas registradas</h2></div><button class="secondary" id="toggle-process">Expandir tudo</button></div>{''.join(stages)}</section><section class="source-panel"><h2>Arquivos de referência</h2><p>Belmont, Bezerra e Mathews — <em>Um Catálogo de Requisitos Não Funcionais para Mecânicas de Jogos Analógicos Adaptados ao Meio Digital.</em></p><div class="actions"><a class="secondary" href="originais/Artigo.pdf" download>↓ Artigo.pdf</a><a class="secondary" href="originais/Catalogo.xlsx" download>↓ Catalogo.xlsx</a></div></section>'''
    return page_template(title='Processo de Pesquisa',content=content,process=True)


def build_stage_page(stage,tables_info,nav_html,root_path):
    sections=''.join(f'''<details class="process-step table-detail" id="{esc(t['id'])}"><summary><span><strong>{esc(t['title'])}</strong><small>{t['count']} registros</small></span><span class="plus" aria-hidden="true">+</span></summary><div class="step-body">{t['html'].replace('id="'+esc(t['id'])+'"','',1)}</div></details>''' for t in tables_info)
    content=f'''<a class="back-link" href="../processo.html">← Processo de Pesquisa</a><section class="process-intro"><p class="eyebrow">Registros da pesquisa</p><h1>{esc(stage['title'])}</h1><p>{esc(stage['desc'])}</p><a class="secondary" href="../originais/{esc(stage['source'])}" download>↓ Baixar arquivo original</a></section><div class="section-head"><h2>Conjuntos de registros</h2><button class="secondary" id="toggle-process">Expandir tudo</button></div>{sections}'''
    return page_template(title=stage['title'],content=content,root_path=root_path,process=True)


def ensure_dirs():
    os.makedirs(ASSETS, exist_ok=True)
    os.makedirs(ORIG, exist_ok=True)
    os.makedirs(os.path.join(DOCS, "pages"), exist_ok=True)


def copy_sources():
    for st in PROCESS_STAGES:
        src = os.path.join(ROOT, st["source"])
        if os.path.exists(src):
            shutil.copy2(src, os.path.join(ORIG, st["source"]))
    if os.path.exists(CATALOG_SOURCE):
        shutil.copy2(CATALOG_SOURCE, os.path.join(ORIG, "Catalogo.xlsx"))
    artigo = os.path.join(REF, "Artigo.pdf")
    if os.path.exists(artigo):
        shutil.copy2(artigo, os.path.join(ORIG, "Artigo.pdf"))


def generate():
    ensure_dirs()
    copy_sources()
    stage_summaries = {}
    stage_pages = {}
    for st in PROCESS_STAGES:
        src = os.path.join(ROOT, st["source"])
        if not os.path.exists(src):
            stage_summaries[st["slug"]] = {"table_count": 0, "sheets": []}
            stage_pages[st["slug"]] = []
            continue
        wb = load_workbook(src, data_only=True)
        tables_info = []
        seen_ids = {}
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            table = extract_table(ws)
            if not table:
                continue
            base_id = slugify(sheet_name)
            seen_ids[base_id] = seen_ids.get(base_id, 0) + 1
            tid = base_id if seen_ids[base_id] == 1 else f"{base_id}-{seen_ids[base_id]}"
            title = str(sheet_name).strip()
            t_html = render_table_html(table, tid, title)
            tables_info.append({"id": tid, "title": title, "html": t_html, "count": len(table["rows"])})
        stage_summaries[st["slug"]] = {"table_count": len(tables_info), "sheets": [t["title"] for t in tables_info]}
        stage_pages[st["slug"]] = tables_info
        print(f"OK: {st['source']} -> {len(tables_info)} tabela(s)")

    catalog_items = load_catalog()
    print(f"OK: Catalogo.xlsx -> {len(catalog_items)} requisitos")

    with open(os.path.join(DOCS, "processo.html"), "w", encoding="utf-8") as f:
        f.write(build_process(stage_summaries))
    nav_home = ""
    index_html = build_index(catalog_items, stage_summaries, nav_home, "")
    with open(os.path.join(DOCS, "index.html"), "w", encoding="utf-8") as f:
        f.write(index_html)
    print("OK: docs/index.html")

    for st in PROCESS_STAGES:
        nav = ""
        page = build_stage_page(st, stage_pages.get(st["slug"], []), nav, "../")
        out = os.path.join(DOCS, "pages", f"{st['slug']}.html")
        with open(out, "w", encoding="utf-8") as f:
            f.write(page)
        print(f"OK: docs/pages/{st['slug']}.html")

    with open(os.path.join(DOCS, ".nojekyll"), "w", encoding="utf-8") as f:
        f.write("")
    print("OK: docs/.nojekyll")


if __name__ == "__main__":
    generate()
    print("DONE")

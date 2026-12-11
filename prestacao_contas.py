"""
Módulo PRESTAÇÃO DE CONTAS — PDDE (Básico / Qualidade / Equidade) do Sistema Pedagógico do Walmir.
Arquivo separado do main.py (a pedido de Felipe, 11/12/2026), no mesmo padrão do horarios.py:
o main.py importa este arquivo e, no final, chama

    prestacao_contas.registrar(app, get_db=get_db, render_page=render_page, get_current_professor=get_current_professor)

e o menu lateral usa prestacao_contas.itens_menu(professor, nav_item).
Este arquivo NÃO importa o main.py (evita importação circular): as funções do main chegam por registrar().
Usa o mesmo banco (tabelas pc_*), o mesmo login e o mesmo layout.
"""

from __future__ import annotations

import html
import json
import os
import re
import unicodedata
import urllib.parse
import uuid
from datetime import date, datetime
from io import BytesIO

from fastapi import APIRouter, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse, StreamingResponse
from openpyxl import load_workbook

router = APIRouter()

# Funções emprestadas do main.py (preenchidas em registrar()).
_ctx: dict = {}


def registrar(app, get_db, render_page, get_current_professor):
    """Chamada uma única vez, no final do main.py."""
    _ctx["get_db"] = get_db
    _ctx["render_page"] = render_page
    _ctx["get_prof"] = get_current_professor
    app.include_router(router)


def itens_menu(professor, nav_item) -> str:
    """Seção 'Financeiro' do menu lateral (só para quem pode ver a prestação de contas)."""
    if not _pode_prestacao(professor):
        return ""
    return '<div class="sidebar-section">Financeiro</div>' + nav_item("/prestacao-contas", "prestacao-contas", "💰", "Prestação de Contas")


def _fmt_data_br(data_iso: str) -> str:
    """AAAA-MM-DD → DD/MM/AAAA (mesma regra do main.py)."""
    if not data_iso:
        return "—"
    try:
        return date.fromisoformat(data_iso).strftime("%d/%m/%Y")
    except (ValueError, TypeError):
        return data_iso


# ==========================================
#  PRESTAÇÃO DE CONTAS — PDDE (Básico / Qualidade / Equidade) — 11/12/2026
# ==========================================
# Fluxo: sobe o PDF da DANFE → o sistema lê fornecedor, CNPJ, número, data, itens e valores →
# a equipe confere, marca custeio (C) / capital (K), informa pagamento e orçamentos →
# certidões do fornecedor (Cartão CNPJ, CND Federal, CRF/FGTS, CNDT): os sites do governo
# exigem "código de verificação" (captcha), então o sistema abre cada site com o CNPJ já
# copiado, a equipe baixa o PDF e arrasta aqui; o sistema lê o PDF e confere CNPJ, situação
# e validade na data do pagamento. Uma certidão vale para todas as notas do mesmo fornecedor
# dentro da validade.
# Documentos (Carta, Parecer, Rol, Relação de Bens, Termo de Doação, Demonstrativo, Consolidação
# de Pesquisa de Preço, Ata) saem prontos para imprimir e assinar À MÃO (manual SME, item 10);
# depois de assinados e digitalizados, sobem no "lugar" de cada um. O ZIP final sai no padrão
# do Anexo I do manual (1_ca.pdf, 2_pa.pdf … 7_despesa_001.pdf …), um ZIP por conta
# (Básico, Qualidade, Equidade — manual item 11), para enviar pelo site pdde.smevr.com.br.
# As planilhas do Drive da SME devem ser preenchidas NO Drive (manual 9.1): a tela "Copiar para
# o Drive" entrega as linhas já na ordem das colunas, e o sistema também gera os .xlsx
# preenchidos a partir dos modelos da escola (cópia para arquivo).
# Arquivos ficam no servidor em dados_prestacao_contas/ (fora do GitHub e fora de /static).
# Leitura e junção de PDF: biblioteca pypdf (requirements.txt).

PC_DIR = "dados_prestacao_contas"
PC_GRUPOS = {"basico": "PDDE Básico", "qualidade": "PDDE Qualidade", "equidade": "PDDE Equidade"}
PC_CERTIDOES = {
    "cnpj": {"nome": "Cartão CNPJ (situação cadastral)", "curto": "Cartão CNPJ",
             "url": "https://solucoes.receita.fazenda.gov.br/Servicos/cnpjreva/Cnpjreva_Solicitacao.asp"},
    "cnd": {"nome": "CND Federal (Receita Federal / PGFN)", "curto": "CND Federal",
            "url": "https://servicos.receitafederal.gov.br/servico/certidoes/#/home/cnpj"},
    "fgts": {"nome": "CRF — Regularidade do FGTS (Caixa)", "curto": "CRF FGTS",
             "url": "https://consulta-crf.caixa.gov.br/consultacrf/pages/consultaEmpregador.jsf"},
    "cndt": {"nome": "CNDT — Débitos Trabalhistas (TST)", "curto": "CNDT",
             "url": "https://cndt-certidao.tst.jus.br/gerarCertidao.faces"},
}
PC_SLOTS_DESPESA = [  # ordem obrigatória do 7_despesa_NNN.pdf (manual, Anexo I) + certidões no final
    ("nf", "1. Nota fiscal — frente e verso, com identificação do recurso e atesto (digitalizada depois de assinada)"),
    ("pagamento", "2. Comprovante de pagamento"),
    ("consolidacao", "3. Consolidação de Pesquisa de Preço (assinada)"),
    ("orc_a", "4. Orçamento — Proponente A"),
    ("orc_b", "5. Orçamento — Proponente B"),
    ("orc_c", "6. Orçamento — Proponente C"),
    ("justificativa", "Justificativa (quando não houver 3 orçamentos)"),
    ("tombamento", "Recibo do Patrimônio / tombamento (itens de capital, entrega presencial)"),
    ("outro", "Outro documento desta despesa"),
]
PC_SLOTS_GRUPO = [  # (slot, rótulo, nome do arquivo no ZIP)
    ("ca", "1. Carta de Apresentação (CA)", "1_ca"),
    ("pa", "2. Parecer do Conselho Fiscal (PA)", "2_pa"),
    ("rol", "3. Rol de Materiais (ROL)", "3_rol"),
    ("rb", "4. Relação de Bens (RB)", "4_rb"),
    ("td", "5. Termo de Doação (TD)", "5_td"),
    ("ext_cc", "8. Extrato da Conta Corrente (jan a dez)", "8_ext_cc"),
    ("ext_fi", "9. Extrato do Fundo de Investimento (jan a dez)", "9_ext_fi"),
    ("ata", "10. Ata de Fechamento Anual (a mesma para todas as contas)", "10_ata_fechamento_anual"),
    ("outro", "11+. Demais documentos", "11"),
]
PC_CONFIG_PADRAO = {
    "uex_nome": "CCE DA ESCOLA MUNICIPAL WALMIR DE FREITAS MONTEIRO",
    "uex_cnpj": "01.862.030/0001-70",
    "escola_nome": "ESCOLA MUNICIPAL WALMIR DE FREITAS MONTEIRO",
    "endereco": "AVENIDA NOSSA SENHORA DO AMPARO, Nº 4877, SANTA RITA DO ZARUR",
    "municipio": "Volta Redonda", "uf": "RJ", "uf_extenso": "Rio de Janeiro", "esfera": "Municipal",
    "codigo_censo": "", "presidente_nome": "", "presidente_cpf": "", "diretor_nome": "",
    "conselho_fiscal": "", "cce_vice": "", "cce_tesoureiro": "", "cce_secretario": "", "cce_membros": "",
    "atesto1_nome": "", "atesto1_funcao": "", "atesto1_matricula": "",
    "atesto2_nome": "", "atesto2_funcao": "", "atesto2_matricula": "",
}
PC_MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
_PC_TABELAS_OK = False


def _pode_prestacao(prof) -> bool:
    return bool(prof and (prof.get("is_admin") or prof.get("is_gestor") or prof.get("papel") == "gestao"))


def _pc_db():
    """Conexão + garante as tabelas do módulo (uma vez por processo)."""
    global _PC_TABELAS_OK
    conn = _ctx["get_db"]()
    if not _PC_TABELAS_OK:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS pc_config (chave TEXT PRIMARY KEY, valor TEXT);
            CREATE TABLE IF NOT EXISTS pc_conta (
                id INTEGER PRIMARY KEY AUTOINCREMENT, exercicio INTEGER NOT NULL, grupo TEXT NOT NULL,
                programa TEXT, carimbo TEXT, sufixo TEXT, ordem INTEGER DEFAULT 0,
                saldo_ant_c REAL DEFAULT 0, saldo_ant_k REAL DEFAULT 0, credito_c REAL DEFAULT 0, credito_k REAL DEFAULT 0,
                proprios_c REAL DEFAULT 0, proprios_k REAL DEFAULT 0, rend_c REAL DEFAULT 0, rend_k REAL DEFAULT 0,
                devol_c REAL DEFAULT 0, devol_k REAL DEFAULT 0, saldo_devolvido_c REAL DEFAULT 0, saldo_devolvido_k REAL DEFAULT 0,
                saldo_extrato REAL, criado_em TEXT DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS pc_despesa (
                id INTEGER PRIMARY KEY AUTOINCREMENT, exercicio INTEGER NOT NULL, conta_id INTEGER,
                ordem INTEGER, doc_tipo TEXT DEFAULT 'NF', doc_numero TEXT, doc_serie TEXT, doc_data TEXT, chave TEXT,
                fornecedor_nome TEXT, fornecedor_cnpj TEXT, valor_total REAL DEFAULT 0, desconto REAL DEFAULT 0,
                categoria TEXT, especificacao TEXT, pag_tipo TEXT, pag_numero TEXT, pag_data TEXT,
                consol_data TEXT, prop_a_valor REAL, prop_b_nome TEXT, prop_b_cnpj TEXT, prop_b_valor REAL,
                prop_c_nome TEXT, prop_c_cnpj TEXT, prop_c_valor REAL, justificativa_orc TEXT, obs TEXT,
                leitura TEXT, criado_em TEXT DEFAULT CURRENT_TIMESTAMP, atualizado_em TEXT, criado_por INTEGER);
            CREATE TABLE IF NOT EXISTS pc_item (
                id INTEGER PRIMARY KEY AUTOINCREMENT, despesa_id INTEGER NOT NULL, ordem INTEGER DEFAULT 0,
                codigo TEXT, descricao TEXT, ncm TEXT, unidade TEXT, qtd REAL DEFAULT 1, vunit REAL DEFAULT 0,
                vtotal REAL DEFAULT 0, natureza TEXT DEFAULT 'C');
            CREATE TABLE IF NOT EXISTS pc_rateio (
                id INTEGER PRIMARY KEY AUTOINCREMENT, despesa_id INTEGER NOT NULL, conta_id INTEGER NOT NULL,
                valor_c REAL DEFAULT 0, valor_k REAL DEFAULT 0);
            CREATE TABLE IF NOT EXISTS pc_arquivo (
                id INTEGER PRIMARY KEY AUTOINCREMENT, exercicio INTEGER, grupo TEXT, despesa_id INTEGER, slot TEXT,
                rotulo TEXT, nome_original TEXT, caminho TEXT, paginas INTEGER, tamanho INTEGER,
                enviado_em TEXT DEFAULT CURRENT_TIMESTAMP, enviado_por INTEGER);
            CREATE TABLE IF NOT EXISTS pc_certidao (
                id INTEGER PRIMARY KEY AUTOINCREMENT, cnpj TEXT, tipo TEXT, numero TEXT, emissao TEXT,
                validade_ini TEXT, validade_fim TEXT, situacao TEXT, resultado TEXT, nome_original TEXT, caminho TEXT,
                paginas INTEGER, texto TEXT, enviado_em TEXT DEFAULT CURRENT_TIMESTAMP, enviado_por INTEGER);
            CREATE TABLE IF NOT EXISTS pc_rol (exercicio INTEGER, grupo TEXT, especificacao TEXT, razoes TEXT,
                local_data TEXT, PRIMARY KEY (exercicio, grupo));
            CREATE TABLE IF NOT EXISTS pc_ata (exercicio INTEGER PRIMARY KEY, data TEXT, hora TEXT,
                aquis_basico TEXT, aquis_qualidade TEXT, aquis_equidade TEXT, programas_qualidade TEXT);
            CREATE INDEX IF NOT EXISTS idx_pc_item_desp ON pc_item(despesa_id);
            CREATE INDEX IF NOT EXISTS idx_pc_arq_desp ON pc_arquivo(despesa_id);
            CREATE INDEX IF NOT EXISTS idx_pc_cert_cnpj ON pc_certidao(cnpj);
        """)
        conn.commit()
        _PC_TABELAS_OK = True
    return conn


# ---------- utilidades ----------
def _pc_dig(s) -> str:
    return re.sub(r"\D", "", str(s or ""))


def _pc_fmt_cnpj(s) -> str:
    d = _pc_dig(s)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(s or "")


def _pc_cnpj_valido(s) -> bool:
    d = _pc_dig(s)
    if len(d) != 14 or d == d[0] * 14:
        return False
    def dv(base, pesos):
        r = sum(int(a) * b for a, b in zip(base, pesos)) % 11
        return "0" if r < 2 else str(11 - r)
    p1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    p2 = [6] + p1
    return d[12] == dv(d[:12], p1) and d[13] == dv(d[:13], p2)


def _pc_num(s) -> float:
    """'1.234,56' / '1234.56' / 1234.56 → 1234.56 (0 se vazio/inválido)."""
    if s is None:
        return 0.0
    if isinstance(s, (int, float)):
        return float(s)
    t = str(s).strip().replace("R$", "").replace(" ", "")
    if not t:
        return 0.0
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return 0.0


def _pc_moeda(v, vazio="0,00") -> str:
    if v is None or v == "":
        return vazio
    s = f"{float(v):,.2f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _pc_qtd(v) -> str:
    v = float(v or 0)
    return str(int(v)) if v == int(v) else (f"{v:.4f}".rstrip("0").rstrip(".").replace(".", ","))


def _pc_data_iso(s) -> str:
    """dd/mm/aaaa ou aaaa-mm-dd → aaaa-mm-dd ('' se inválida)."""
    s = (s or "").strip()
    m = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", s)
    try:
        if m:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1))).isoformat()
        if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
            return date.fromisoformat(s).isoformat()
    except ValueError:
        return ""
    return ""


def _pc_br(iso) -> str:
    return _fmt_data_br(iso) if iso else ""


def _pc_extenso(iso, maiusc=False) -> str:
    try:
        d = date.fromisoformat(iso)
    except (TypeError, ValueError):
        return ""
    t = f"{d.day} de {PC_MESES[d.month - 1]} de {d.year}"
    return t.upper() if maiusc else t


def _pc_sem_acento(s) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", str(s or "")) if unicodedata.category(c) != "Mn")


def _pc_titulo(s) -> str:
    """'ESCOLA MUNICIPAL WALMIR DE FREITAS' → 'Escola Municipal Walmir de Freitas'."""
    pequenas = {"de", "da", "do", "das", "dos", "e", "a", "o", "em", "na", "no"}
    out = []
    for i, w in enumerate(str(s or "").lower().split()):
        out.append(w if (i and w in pequenas) else (w[:1].upper() + w[1:]))
    return " ".join(out)


def _pc_config(conn) -> dict:
    cfg = dict(PC_CONFIG_PADRAO)
    for r in conn.execute("SELECT chave, valor FROM pc_config"):
        cfg[r["chave"]] = r["valor"] or ""
    return cfg


def _pc_ano(request) -> int:
    a = request.query_params.get("ano") or ""
    return int(a) if a.isdigit() and 2020 <= int(a) <= 2100 else date.today().year


def _pc_pypdf():
    try:
        import pypdf  # noqa
        return pypdf
    except ImportError:
        return None


_PC_SEM_PYPDF = ('<div style="background:#fef2f2; border:1px solid #fca5a5; color:#991b1b; padding:10px 14px; border-radius:8px; margin-bottom:12px;">'
                 '⚠️ Falta instalar a biblioteca <strong>pypdf</strong> no servidor (lê e junta os PDFs). Na VM, rode uma vez: '
                 '<code>cd ~/corretor && venv/bin/pip install pypdf && sudo systemctl restart corretor</code></div>')


# ---------- leitura de PDF (DANFE e certidões) ----------
def _pc_pdf_texto(caminho: str) -> tuple:
    """(texto simples, texto com layout, nº de páginas). Vazio se o PDF for só imagem (escaneado)."""
    pypdf = _pc_pypdf()
    if not pypdf:
        return "", "", 0
    try:
        r = pypdf.PdfReader(caminho)
        t1 = "\n".join((p.extract_text() or "") for p in r.pages)
        try:
            t2 = "\n".join((p.extract_text(extraction_mode="layout") or "") for p in r.pages)
        except Exception:
            t2 = t1
        return t1, t2, len(r.pages)
    except Exception:
        return "", "", 0


def _pc_chave_valida(ch: str) -> bool:
    if len(ch) != 44 or not ch.isdigit():
        return False
    pesos, soma, p = [], 0, 2
    for c in reversed(ch[:43]):
        soma += int(c) * p
        p = 2 if p == 9 else p + 1
    r = soma % 11
    return str(0 if r < 2 else 11 - r) == ch[43]


def _pc_parse_nf(t1: str, t2: str, cnpj_uex: str = "") -> dict:
    """Lê a DANFE (NF-e), DANFE NFC-e ou NFS-e em PDF com texto. Tudo é conferido/corrigido depois na tela."""
    d = {"itens": [], "avisos": []}
    base = (t1 or "") + "\n" + (t2 or "")
    plano = re.sub(r"\s+", " ", _pc_sem_acento(t1 or t2)).upper()
    uex = _pc_dig(cnpj_uex)
    # chave de acesso (44 dígitos, às vezes em grupos de 4)
    for m in re.finditer(r"(?<!\d)((?:\d{4}[ .]?){10}\d{4})(?!\d)", base):
        ch = _pc_dig(m.group(1))
        if _pc_chave_valida(ch):
            d["chave"] = ch
            break
    if d.get("chave"):
        ch = d["chave"]
        d["fornecedor_cnpj"] = _pc_fmt_cnpj(ch[6:20])
        d["doc_serie"] = str(int(ch[22:25]))
        d["doc_numero"] = str(int(ch[25:34]))
        d["modelo"] = ch[20:22]
    # fornecedor (canhoto "RECEBEMOS DE ... OS PRODUTOS")
    m = re.search(r"RECEBEMOS DE (.+?) OS (?:PRODUTOS|SERVICOS)", plano)
    if m:
        d["fornecedor_nome"] = m.group(1).strip(" ,-")[:120]
    cnpjs = [c for c in re.findall(r"\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}", base) if _pc_dig(c) != uex and _pc_cnpj_valido(c)]
    if not d.get("fornecedor_cnpj") and cnpjs:
        d["fornecedor_cnpj"] = _pc_fmt_cnpj(cnpjs[0])
    if not d.get("fornecedor_nome"):
        # linha antes do primeiro "CNPJ" do emitente (NFC-e / NFS-e)
        linhas = [l.strip() for l in (t1 or "").splitlines() if l.strip()]
        for i, l in enumerate(linhas):
            if re.search(r"CNPJ", _pc_sem_acento(l).upper()) and (not uex or uex not in _pc_dig(l)):
                for j in range(i - 1, max(-1, i - 4), -1):
                    cand = linhas[j]
                    if len(cand) > 4 and not re.search(r"DANFE|DOCUMENTO AUXILIAR|NOTA FISCAL|PRESTADOR|EMITENTE|\d{2}/\d{2}/\d{4}", _pc_sem_acento(cand).upper()):
                        d["fornecedor_nome"] = cand[:120]
                        break
                break
    if not d.get("doc_numero"):
        m = re.search(r"(?:N[OUº°]?\.?|NUMERO(?: DA NOTA)?|NFS-?E)\s*[:.]?\s*0*(\d{1,9})\b", plano)
        if m:
            d["doc_numero"] = m.group(1)
    # data de emissão
    m = re.search(r"DATA (?:DA |DE )?EMISSAO.{0,250}?(\d{2}/\d{2}/\d{4})", plano) or re.search(r"EMISSAO\s*:?\s*(\d{2}/\d{2}/\d{4})", plano)
    datas = re.findall(r"\d{2}/\d{2}/\d{4}", plano)
    if m:
        d["doc_data"] = _pc_data_iso(m.group(1))
    elif datas:
        d["doc_data"] = _pc_data_iso(datas[0])
    # valor total
    totais = []
    linhas2 = (t2 or t1 or "").splitlines()
    for i, l in enumerate(linhas2):
        L = _pc_sem_acento(l).upper()
        if "TOTAL DA NOTA" in L or "VALOR TOTAL DA NF" in L:
            nums = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", l)
            pos = L.find("TOTAL DA NOTA")
            if nums and pos >= 0 and L.rfind(nums[-1]) > pos:
                totais.append(_pc_num(nums[-1]))
            else:
                for prox in linhas2[i + 1:i + 3]:
                    n2 = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", prox)
                    if n2:
                        totais.append(_pc_num(n2[-1]))
                        break
    for rx in (r"VALOR TOTAL DA NOTA\s*:?\s*R?\$?\s*([\d.]+,\d{2})", r"VALOR TOTAL\s*:?\s*R\$\s*([\d.]+,\d{2})",
               r"VALOR A PAGAR\s*R?\$?\s*:?\s*([\d.]+,\d{2})", r"VALOR (?:LIQUIDO|TOTAL) (?:DA NOTA|DO SERVICO|DOS SERVICOS)\s*:?\s*R?\$?\s*([\d.]+,\d{2})"):
        for mm in re.finditer(rx, plano):
            totais.append(_pc_num(mm.group(1)))
    # itens (linha da DANFE: código descrição NCM CST CFOP UN QTD V.UNIT V.TOTAL ...)
    num = r"\d{1,3}(?:\.\d{3})*,\d{2,10}|\d+,\d{2,10}|\d+"
    rx_item = re.compile(rf"^\s*(?P<cod>\S{{1,20}})\s+(?P<desc>.+?)\s+(?P<ncm>\d{{8}})\s+(?P<cst>\d{{2,4}})\s+(?P<cfop>[1-7]\d{{3}})\s+(?P<un>[A-Za-z]{{1,6}}\.?)\s+(?P<qtd>{num})\s+(?P<vu>{num})\s+(?P<vt>\d{{1,3}}(?:\.\d{{3}})*,\d{{2}})")
    rx_cupom = re.compile(rf"^\s*(?:\d{{1,3}}\s+)?(?P<cod>\d{{3,14}})\s+(?P<desc>.+?)\s+(?P<qtd>\d+(?:,\d{{1,4}})?)\s+(?P<un>[A-Za-z]{{1,4}})\s*X?\s+(?P<vu>\d{{1,3}}(?:\.\d{{3}})*,\d{{2,4}})\s+(?P<vt>\d{{1,3}}(?:\.\d{{3}})*,\d{{2}})\s*$")
    atual = None
    fim_itens = re.compile(r"DADOS ADICIONAIS|CALCULO DO ISSQN|INFORMACOES COMPLEMENTARES|VALOR TOTAL R\$|QTD\. TOTAL DE ITENS|FORMA DE PAGAMENTO")
    for l in (t2 or t1 or "").splitlines():
        L = _pc_sem_acento(l).upper()
        m = rx_item.match(l) or rx_cupom.match(l)
        if m:
            g = m.groupdict()
            atual = {"codigo": g.get("cod") or "", "descricao": " ".join(g["desc"].split())[:200], "ncm": g.get("ncm") or "",
                     "unidade": (g.get("un") or "").upper().strip("."), "qtd": _pc_num(g["qtd"]), "vunit": _pc_num(g["vu"]),
                     "vtotal": _pc_num(g["vt"])}
            d["itens"].append(atual)
            continue
        if fim_itens.search(L):
            atual = None
            continue
        if atual and l.strip() and len(l.strip()) < 120 and not re.search(r"\d{8}\s+\d{2,4}\s+[1-7]\d{3}", l):
            extra = " ".join(l.split())
            if re.match(r"^[A-Za-zÀ-ú0-9(]", extra) and not re.search(r"\d{1,3}(?:\.\d{3})*,\d{2}\s*$", extra) and len(atual["descricao"]) < 160:
                atual["descricao"] = (atual["descricao"] + " " + extra)[:200]
            else:
                atual = None
    soma = round(sum(i["vtotal"] for i in d["itens"]), 2)
    cand = [t for t in totais if t > 0]
    iguais = [t for t in cand if soma and abs(t - soma) < 0.01]
    d["valor_total"] = iguais[0] if iguais else (cand[0] if cand else soma)
    if soma and d.get("valor_total") and soma - d["valor_total"] > 0.009:
        d["desconto"] = round(soma - d["valor_total"], 2)
    # sugestão custeio/capital: capítulos NCM 84/85/90/94 (máquinas, eletrônicos, instrumentos, móveis) com valor unitário ≥ R$ 100
    for it in d["itens"]:
        it["natureza"] = "K" if (it.get("ncm", "")[:2] in ("84", "85", "90", "94") and it["vunit"] >= 100) else "C"
    if not (t1 or t2).strip():
        d["avisos"].append("O PDF não tem texto (parece digitalizado/foto) — preencha os dados à mão.")
    else:
        if not d.get("chave"):
            d["avisos"].append("Não encontrei a chave de acesso de 44 dígitos — confira número e CNPJ.")
        if not d["itens"]:
            d["avisos"].append("Não consegui separar os itens da nota — digite-os (ou um item só com o total).")
        elif d.get("valor_total") and abs(soma - d.get("desconto", 0) - d["valor_total"]) > 0.01:
            d["avisos"].append(f"A soma dos itens lidos (R$ {_pc_moeda(soma)}) não bate com o total da nota (R$ {_pc_moeda(d['valor_total'])}) — confira os itens.")
    return d


def _pc_parse_certidao(texto: str) -> dict:
    """Identifica a certidão e extrai CNPJ, número, emissão, validade e resultado."""
    P = re.sub(r"\s+", " ", _pc_sem_acento(texto)).upper()
    d = {"tipo": "", "cnpj": "", "numero": "", "emissao": "", "validade_ini": "", "validade_fim": "", "situacao": "", "resultado": "?"}
    m = re.search(r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}", P)
    if m:
        d["cnpj"] = _pc_dig(m.group(0))
    if "REGULARIDADE DO FGTS" in P or "CERTIFICADO DE REGULARIDADE" in P:
        d["tipo"] = "fgts"
        m = re.search(r"INSCRICAO\s*:?\s*(\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2})", P)
        if m:
            d["cnpj"] = _pc_dig(m.group(1))
        m = re.search(r"VALIDADE\s*:?\s*(\d{2}/\d{2}/\d{4})\s*A\s*(\d{2}/\d{2}/\d{4})", P)
        if m:
            d["validade_ini"], d["validade_fim"] = _pc_data_iso(m.group(1)), _pc_data_iso(m.group(2))
        m = re.search(r"CERTIFICACAO NUMERO\s*:?\s*([\w-]+)", P)
        d["numero"] = m.group(1) if m else ""
        m = re.search(r"INFORMACAO OBTIDA EM\s*(\d{2}/\d{2}/\d{4})", P)
        d["emissao"] = _pc_data_iso(m.group(1)) if m else d["validade_ini"]
        d["resultado"] = "ok" if "SITUACAO REGULAR" in P or "REGULAR PERANTE" in P else "?"
        d["situacao"] = "Regular" if d["resultado"] == "ok" else ""
    elif "DEBITOS TRABALHISTAS" in P:
        d["tipo"] = "cndt"
        m = re.search(r"CERTIDAO N[OUº°]?\s*:?\s*([\d/.-]+)", P)
        d["numero"] = m.group(1) if m else ""
        m = re.search(r"EXPEDICAO\s*:?\s*(\d{2}/\d{2}/\d{4})", P)
        d["emissao"] = d["validade_ini"] = _pc_data_iso(m.group(1)) if m else ""
        m = re.search(r"VALIDADE\s*:?\s*(\d{2}/\d{2}/\d{4})", P)
        d["validade_fim"] = _pc_data_iso(m.group(1)) if m else ""
        if "POSITIVA DE DEBITOS TRABALHISTAS COM EFEITO DE NEGATIVA" in P:
            d["situacao"], d["resultado"] = "Positiva com efeito de negativa", "ok"
        elif "CERTIDAO POSITIVA DE DEBITOS TRABALHISTAS" in P:
            d["situacao"], d["resultado"] = "POSITIVA (há débitos)", "irregular"
        elif "CERTIDAO NEGATIVA DE DEBITOS TRABALHISTAS" in P:
            d["situacao"], d["resultado"] = "Negativa", "ok"
    elif "TRIBUTOS FEDERAIS" in P or "DIVIDA ATIVA DA UNIAO" in P:
        d["tipo"] = "cnd"
        m = re.search(r"EMITIDA AS [\d:]+ DO DIA (\d{2}/\d{2}/\d{4})", P)
        d["emissao"] = d["validade_ini"] = _pc_data_iso(m.group(1)) if m else ""
        m = re.search(r"VALIDA ATE (\d{2}/\d{2}/\d{4})", P)
        d["validade_fim"] = _pc_data_iso(m.group(1)) if m else ""
        m = re.search(r"CODIGO DE CONTROLE DA CERTIDAO\s*:?\s*([\w.]+)", P)
        d["numero"] = m.group(1) if m else ""
        if "POSITIVA COM EFEITOS DE NEGATIVA" in P:
            d["situacao"], d["resultado"] = "Positiva com efeitos de negativa", "ok"
        elif "CERTIDAO POSITIVA" in P:
            d["situacao"], d["resultado"] = "POSITIVA (há débitos)", "irregular"
        elif "CERTIDAO NEGATIVA" in P:
            d["situacao"], d["resultado"] = "Negativa", "ok"
    elif "SITUACAO CADASTRAL" in P and ("COMPROVANTE DE INSCRICAO" in P or "CADASTRO NACIONAL DA PESSOA JURIDICA" in P):
        d["tipo"] = "cnpj"
        m = re.search(r"NUMERO DE INSCRICAO\s*(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})", P)
        if m:
            d["cnpj"] = _pc_dig(m.group(1))
        m = re.search(r"SITUACAO CADASTRAL.{0,60}?\b(ATIVA|BAIXADA|INAPTA|SUSPENSA|NULA)\b", P)
        d["situacao"] = m.group(1).capitalize() if m else ""
        d["resultado"] = "ok" if d["situacao"] == "Ativa" else ("irregular" if d["situacao"] else "?")
        m = re.search(r"EMITIDO NO DIA\s*(\d{2}/\d{2}/\d{4})", P)
        d["emissao"] = d["validade_ini"] = _pc_data_iso(m.group(1)) if m else ""
    return d


# ---------- arquivos ----------
def _pc_salvar_upload(dados: bytes, nome: str, pasta: str) -> tuple:
    """Grava o arquivo como PDF (fotos JPG/PNG viram PDF). Devolve (caminho, páginas, erro)."""
    ext = os.path.splitext(nome or "")[1].lower()
    os.makedirs(pasta, exist_ok=True)
    destino = os.path.join(pasta, f"{uuid.uuid4().hex}.pdf")
    if not dados:
        return "", 0, "Arquivo vazio."
    if len(dados) > 25 * 1024 * 1024:
        return "", 0, "Arquivo maior que 25 MB."
    if ext == ".pdf" or dados[:5] == b"%PDF-":
        with open(destino, "wb") as f:
            f.write(dados)
    elif ext in (".jpg", ".jpeg", ".png", ".webp"):
        try:
            from PIL import Image
            im = Image.open(BytesIO(dados))
            im = im.convert("RGB")
            im.save(destino, "PDF", resolution=150.0)
        except Exception as ex:
            return "", 0, f"Não consegui converter a imagem em PDF ({ex})."
    else:
        return "", 0, "Formato não aceito — envie PDF (ou foto JPG/PNG, que vira PDF)."
    paginas = 0
    pypdf = _pc_pypdf()
    if pypdf:
        try:
            paginas = len(pypdf.PdfReader(destino).pages)
        except Exception:
            os.remove(destino)
            return "", 0, "O PDF está corrompido ou protegido por senha."
    return destino, paginas, ""


def _pc_arquivos(conn, despesa_id=None, exercicio=None, grupo=None) -> dict:
    """{slot: [linhas]}"""
    if despesa_id:
        rows = conn.execute("SELECT * FROM pc_arquivo WHERE despesa_id = ? ORDER BY id", (despesa_id,)).fetchall()
    else:
        rows = conn.execute("SELECT * FROM pc_arquivo WHERE despesa_id IS NULL AND exercicio = ? AND grupo = ? ORDER BY id",
                            (exercicio, grupo)).fetchall()
    out = {}
    for r in rows:
        out.setdefault(r["slot"], []).append(r)
    return out


# ---------- contas, despesas e valores ----------
def _pc_contas(conn, ano, grupo=None) -> list:
    if grupo:
        return conn.execute("SELECT * FROM pc_conta WHERE exercicio = ? AND grupo = ? ORDER BY ordem, id", (ano, grupo)).fetchall()
    return conn.execute("SELECT * FROM pc_conta WHERE exercicio = ? ORDER BY CASE grupo WHEN 'basico' THEN 1 WHEN 'qualidade' THEN 2 ELSE 3 END, ordem, id",
                        (ano,)).fetchall()


def _pc_nome_conta(c) -> str:
    if not c:
        return "—"
    g = PC_GRUPOS.get(c["grupo"], c["grupo"])
    return f'{g} — {c["programa"]}' if c["programa"] else g


def _pc_carimbo_padrao(grupo, programa, ano) -> str:
    if grupo == "basico":
        return f"FNDE/PDDE/{ano}" if not programa else f"FNDE/PDDE/{programa.upper()}/{ano}"
    base = "PDDE QUALIDADE" if grupo == "qualidade" else "PDDE EQUIDADE"
    return f"FNDE/{base}/{programa.upper()}/{ano}" if programa else f"FNDE/{base}/{ano}"


def _pc_itens(conn, did) -> list:
    return conn.execute("SELECT * FROM pc_item WHERE despesa_id = ? ORDER BY ordem, id", (did,)).fetchall()


def _pc_partes(conn, desp) -> list:
    """Quanto da despesa cabe a cada conta: [(conta_id, custeio, capital)].
    Sem composição: tudo na conta principal, separado pela natureza dos itens (com desconto proporcional)."""
    rat = conn.execute("SELECT * FROM pc_rateio WHERE despesa_id = ? ORDER BY id", (desp["id"],)).fetchall()
    itens = _pc_itens(conn, desp["id"])
    c = sum(i["vtotal"] or 0 for i in itens if i["natureza"] != "K")
    k = sum(i["vtotal"] or 0 for i in itens if i["natureza"] == "K")
    bruto = c + k
    total = float(desp["valor_total"] or 0) or bruto
    if bruto > 0 and abs(bruto - total) > 0.004:  # desconto/acréscimo proporcional
        c, k = c * total / bruto, k * total / bruto
    c, k = round(c, 2), round(k, 2)
    if abs(c + k - total) > 0.004 and bruto > 0:
        k = round(total - c, 2) if k else k
        c = round(total - k, 2)
    if not itens:
        c, k = total, 0.0
    if not rat:
        return [(desp["conta_id"], c, k)]
    partes = [(r["conta_id"], float(r["valor_c"] or 0), float(r["valor_k"] or 0)) for r in rat]
    rc = round(c - sum(p[1] for p in partes), 2)
    rk = round(k - sum(p[2] for p in partes), 2)
    if (rc > 0.004 or rk > 0.004) and desp["conta_id"] not in [p[0] for p in partes]:
        partes.insert(0, (desp["conta_id"], max(rc, 0), max(rk, 0)))
    return [p for p in partes if p[1] or p[2]]


def _pc_despesas(conn, ano, grupo=None) -> list:
    """Despesas do exercício (de um grupo, considerando composição), na ordem do extrato (data do pagamento).
    Cada item: dict da despesa + 'partes' + 'numero' (7_despesa_NNN, contado dentro do grupo)."""
    contas = {c["id"]: c for c in _pc_contas(conn, ano)}
    out = []
    for d in conn.execute("SELECT * FROM pc_despesa WHERE exercicio = ? ORDER BY COALESCE(ordem, 999999), COALESCE(pag_data, doc_data, '9999'), doc_data, id",
                          (ano,)).fetchall():
        partes = _pc_partes(conn, d)
        grupos = {contas[p[0]]["grupo"] for p in partes if p[0] in contas}
        if grupo and grupo not in grupos:
            continue
        x = dict(d)
        x["partes"] = partes
        x["grupos"] = grupos
        out.append(x)
    for n, x in enumerate(out, 1):
        x["numero"] = n
    return out


def _pc_numeros(conn, ano) -> dict:
    """{despesa_id: {grupo: número do 7_despesa_NNN naquele grupo}} — a numeração é por conta (cada uma tem seu ZIP)."""
    out = {}
    for g in PC_GRUPOS:
        for x in _pc_despesas(conn, ano, g):
            out.setdefault(x["id"], {})[g] = x["numero"]
    return out


def _pc_rotulo_numero(nums: dict) -> str:
    if not nums:
        return "—"
    curto = {"basico": "Básico", "qualidade": "Qualidade", "equidade": "Equidade"}
    if len(nums) == 1:
        return f"7_despesa_{list(nums.values())[0]:03d}"
    return " · ".join(f"{curto[g]} {n:03d}" for g, n in nums.items())


def _pc_linhas_de(conn, ano, conta_ids: list) -> list:
    """Linhas do Bloco 3 do Demonstrativo: uma por despesa × natureza (C/K) das contas pedidas."""
    contas = {c["id"]: c for c in _pc_contas(conn, ano)}
    linhas = []
    grupo = contas[conta_ids[0]]["grupo"] if conta_ids and conta_ids[0] in contas else None
    for d in _pc_despesas(conn, ano, grupo):
        for cid, vc, vk in d["partes"]:
            if cid not in conta_ids:
                continue
            for nat, v in (("C", vc), ("K", vk)):
                if v > 0.004:
                    linhas.append({"despesa": d, "conta_id": cid, "natureza": nat, "valor": round(v, 2)})
    return linhas


def _pc_totais_conta(conn, ano, contas_sel: list) -> dict:
    """Bloco 2 do Demonstrativo (somando as contas pedidas) — mesmas fórmulas da planilha da SME."""
    t = {k: 0.0 for k in ("saldo_ant_c", "saldo_ant_k", "credito_c", "credito_k", "proprios_c", "proprios_k", "rend_c", "rend_k",
                          "devol_c", "devol_k", "saldo_devolvido_c", "saldo_devolvido_k")}
    extrato, tem_extrato = 0.0, False
    for c in contas_sel:
        for k in t:
            t[k] += float(c[k] or 0)
        if c["saldo_extrato"] is not None:
            extrato += float(c["saldo_extrato"] or 0)
            tem_extrato = True
    linhas = _pc_linhas_de(conn, ano, [c["id"] for c in contas_sel])
    t["desp_c"] = round(sum(l["valor"] for l in linhas if l["natureza"] == "C"), 2)
    t["desp_k"] = round(sum(l["valor"] for l in linhas if l["natureza"] == "K"), 2)
    t["receita_c"] = round(t["saldo_ant_c"] + t["credito_c"] + t["proprios_c"] + t["rend_c"] + t["devol_c"] + t["saldo_devolvido_c"], 2)
    t["receita_k"] = round(t["saldo_ant_k"] + t["credito_k"] + t["proprios_k"] + t["rend_k"] + t["devol_k"] + t["saldo_devolvido_k"], 2)
    t["reprog_c"] = round(t["receita_c"] - t["desp_c"], 2)
    t["reprog_k"] = round(t["receita_k"] - t["desp_k"], 2)
    t["saldo_extrato"] = round(extrato, 2) if tem_extrato else None
    t["rend_a_classificar"] = round(extrato - t["reprog_c"] - t["reprog_k"], 2) if tem_extrato else None
    t["linhas"] = linhas
    return t


# ---------- certidões: qual vale para a despesa ----------
def _pc_data_ref(d) -> str:
    return d.get("pag_data") or d.get("doc_data") or ""


def _pc_certidao_para(conn, cnpj: str, tipo: str, data_ref: str):
    """A certidão do fornecedor válida na data (CND Federal vale pela raiz do CNPJ). Devolve (linha, situação)."""
    dig = _pc_dig(cnpj)
    if not dig:
        return None, "sem_cnpj"
    if tipo in ("cnd", "cndt"):  # emitidas pela raiz do CNPJ (matriz e filiais)
        rows = conn.execute("SELECT * FROM pc_certidao WHERE tipo = ? AND substr(cnpj, 1, 8) = ? ORDER BY emissao DESC, id DESC", (tipo, dig[:8])).fetchall()
    else:
        rows = conn.execute("SELECT * FROM pc_certidao WHERE tipo = ? AND cnpj = ? ORDER BY emissao DESC, id DESC", (tipo, dig)).fetchall()
    if not rows:
        return None, "falta"
    if tipo == "cnpj":
        r = rows[0]
        return r, ("ok" if r["resultado"] == "ok" else "irregular")
    if data_ref:
        for r in rows:
            ini, fim = r["validade_ini"] or r["emissao"] or "", r["validade_fim"] or ""
            if (not ini or ini <= data_ref) and (not fim or data_ref <= fim):
                return r, ("ok" if r["resultado"] == "ok" else "irregular")
        return rows[0], "fora_validade"
    return rows[0], ("ok" if rows[0]["resultado"] == "ok" else "irregular")


# ---------- pendências ----------
def _pc_pendencias_despesa(conn, d, arqs=None) -> list:
    """[(nível 'erro'|'aviso', texto)]"""
    p = []
    arqs = arqs if arqs is not None else _pc_arquivos(conn, despesa_id=d["id"])
    itens = _pc_itens(conn, d["id"])
    if not d.get("conta_id"):
        p.append(("erro", "Escolha a conta (Básico / Qualidade / Equidade) que pagou a despesa."))
    if not d.get("fornecedor_nome") or not _pc_cnpj_valido(d.get("fornecedor_cnpj")):
        p.append(("erro", "Fornecedor sem nome ou CNPJ inválido."))
    if not d.get("doc_numero") or not d.get("doc_data"):
        p.append(("erro", "Falta número ou data do documento."))
    if not itens:
        p.append(("erro", "Sem itens — cadastre ao menos um item (descrição e valor)."))
    soma = round(sum(i["vtotal"] or 0 for i in itens), 2)
    if itens and abs(soma - float(d.get("desconto") or 0) - float(d.get("valor_total") or 0)) > 0.01:
        p.append(("aviso", f"Soma dos itens (R$ {_pc_moeda(soma)}) − desconto ≠ total da nota (R$ {_pc_moeda(d.get('valor_total'))})."))
    if not d.get("pag_data"):
        p.append(("erro", "Falta a data do pagamento."))
    elif not str(d["pag_data"]).startswith(str(d["exercicio"])):
        p.append(("aviso", f"Pagamento fora do exercício {d['exercicio']}."))
    if not d.get("categoria") and not d.get("especificacao"):
        p.append(("aviso", "Preencha a especificação (ex.: “Robótica | Pista de competição”) — vai para o Demonstrativo."))
    if not any((a["rotulo"] or "").startswith("Nota fiscal assinada") for a in arqs.get("nf", [])):
        p.append(("erro", "Falta a nota fiscal ASSINADA, digitalizada frente e verso com a identificação do recurso e o atesto (a DANFE original sozinha não basta — manual 3.1/3.2)."))
    if not arqs.get("pagamento"):
        p.append(("erro", "Falta o comprovante de pagamento."))
    if not arqs.get("consolidacao"):
        p.append(("erro", "Falta a Consolidação de Pesquisa de Preço assinada."))
    if not d.get("consol_data"):
        p.append(("erro", "Falta a data da Consolidação (escolha do fornecedor pelo Conselho)."))
    elif d.get("doc_data") and d["consol_data"] > d["doc_data"]:
        p.append(("erro", f"Consolidação datada em {_pc_br(d['consol_data'])}, DEPOIS da nota ({_pc_br(d['doc_data'])}) — o manual (9.3) exige data anterior à compra."))
    n_orc = sum(1 for s in ("orc_a", "orc_b", "orc_c") if arqs.get(s))
    if n_orc < 3 and not arqs.get("justificativa"):
        p.append(("erro", f"Só {n_orc} de 3 orçamentos — anexe os que faltam ou a justificativa formal."))
    vencedor = float(d.get("prop_a_valor") or d.get("valor_total") or 0)
    for letra in ("b", "c"):
        v = d.get(f"prop_{letra}_valor")
        if v and float(v) < vencedor - 0.009:
            p.append(("aviso", f"Proponente {letra.upper()} tem valor MENOR que o vencedor — confira (o escolhido deve ser o de menor preço ou justificar)."))
    data_ref = _pc_data_ref(d)
    for tipo, info in PC_CERTIDOES.items():
        cert, sit = _pc_certidao_para(conn, d.get("fornecedor_cnpj"), tipo, data_ref)
        if sit == "falta":
            p.append(("erro", f"Falta a certidão: {info['curto']}."))
        elif sit == "fora_validade":
            p.append(("erro", f"{info['curto']}: nenhuma certidão válida em {_pc_br(data_ref)} (data do pagamento)."))
        elif sit == "irregular":
            p.append(("erro", f"{info['curto']}: situação irregular ({cert['situacao'] or '?'})."))
    if any(i["natureza"] == "K" for i in itens):
        if not arqs.get("tombamento"):
            p.append(("aviso", "Há itens de CAPITAL: entram na Relação de Bens e no Termo de Doação; envie o tombamento ao Patrimônio no ano da execução (formulário do site ou recibo presencial)."))
    return p


# ---------- estilos ----------
_PC_CSS = """<style>
.pc-card { background: var(--card-bg, #fff); border: 1px solid var(--border, #e5e7eb); border-radius: 10px; padding: 14px 16px; margin-bottom: 14px; }
.pc-card h3 { margin: 0 0 10px; font-size: 16px; }
.pc-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(240px, 1fr)); gap: 10px 14px; }
.pc-grid label, .pc-lab { display: block; font-size: 12.5px; font-weight: 600; margin: 0; }
.pc-grid input, .pc-grid select, .pc-grid textarea, .pc-in { width: 100%; box-sizing: border-box; padding: 7px 9px; border: 1px solid var(--border, #d1d5db); border-radius: 6px; font-size: 14px; font-weight: 400; margin-top: 3px; background: var(--input-bg, #fff); color: inherit; }
.pc-tab { width: 100%; border-collapse: collapse; font-size: 13px; }
.pc-tab th { background: var(--bg-subtle, #f3f4f6); text-align: left; padding: 6px 8px; font-size: 12px; }
.pc-tab td { padding: 5px 8px; border-top: 1px solid var(--border, #e5e7eb); vertical-align: top; }
.pc-tab input, .pc-tab select { padding: 5px 6px; border: 1px solid var(--border, #d1d5db); border-radius: 5px; font-size: 13px; width: 100%; box-sizing: border-box; background: var(--input-bg, #fff); color: inherit; }
.pc-ok { color: #15803d; } .pc-erro { color: #b91c1c; } .pc-aviso { color: #b45309; }
.pc-selo { display: inline-block; font-size: 11px; padding: 1px 8px; border-radius: 10px; white-space: nowrap; }
.pc-pend { margin: 0; padding-left: 18px; font-size: 13px; } .pc-pend li { margin: 2px 0; }
.pc-slot { display: flex; flex-wrap: wrap; gap: 6px 10px; align-items: center; padding: 7px 0; border-top: 1px dashed var(--border, #e5e7eb); font-size: 13px; }
.pc-slot:first-child { border-top: none; }
.pc-slot .rot { flex: 1 1 300px; }
.pc-slot form { display: inline-flex; gap: 6px; align-items: center; margin: 0; }
.pc-slot input[type=file] { font-size: 12px; max-width: 230px; }
.pc-mini { padding: 2px 8px !important; font-size: 11.5px !important; }
.pc-cert { border: 1px solid var(--border, #e5e7eb); border-radius: 8px; padding: 9px 11px; }
.pc-cert.ok { border-color: #86efac; background: #f0fdf4; } .pc-cert.ruim { border-color: #fca5a5; background: #fef2f2; } .pc-cert.falta { border-color: #fcd34d; background: #fffbeb; }
html[data-theme=dark] .pc-cert.ok, html[data-theme=dark] .pc-cert.ruim, html[data-theme=dark] .pc-cert.falta { background: transparent; }
</style>"""

_PC_DOC_CSS = """<style>
@page { size: A4; margin: 14mm 14mm 14mm 14mm; }
* { box-sizing: border-box; }
body { font-family: Arial, Helvetica, sans-serif; color: #000; margin: 0; background: #eee; }
.pg { width: 210mm; min-height: 297mm; padding: 14mm; margin: 8mm auto; background: #fff; page-break-after: always; position: relative; }
.pg.paisagem { width: 297mm; min-height: 210mm; }
.pg:last-child { page-break-after: auto; }
.cab-cce { text-align: center; font-weight: 700; font-size: 13px; line-height: 1.5; border-bottom: 2px solid #000; padding-bottom: 6px; margin-bottom: 14mm; }
.cab-fnde { display: flex; justify-content: space-between; align-items: flex-start; font-size: 11px; margin-bottom: 4mm; }
.cab-fnde .d { text-align: right; font-weight: 700; }
.bl { border: 1px solid #000; margin-bottom: 3mm; }
.bl-t { background: #d9d9d9; font-weight: 700; font-size: 11px; padding: 2px 6px; border-bottom: 1px solid #000; }
table.f { width: 100%; border-collapse: collapse; font-size: 10.5px; }
table.f td, table.f th { border: 1px solid #000; padding: 2px 4px; vertical-align: top; }
table.f th { background: #f0f0f0; font-weight: 700; font-size: 9.5px; text-align: center; }
.lbl { font-size: 8.5px; color: #222; display: block; }
.v { font-size: 11px; font-weight: 700; min-height: 13px; display: block; }
.dir { text-align: right; } .cen { text-align: center; }
.txt { font-size: 14px; line-height: 1.9; text-align: justify; }
.ass { margin-top: 18mm; text-align: center; font-size: 12.5px; }
.ass .l { border-top: 1px solid #000; width: 95mm; margin: 0 auto 2px; }
.no-print { position: sticky; top: 0; z-index: 9; background: #1f2937; color: #fff; padding: 8px 14px; font-family: Arial; font-size: 13px; }
.no-print button { font-size: 14px; padding: 6px 14px; cursor: pointer; }
.no-print a { color: #93c5fd; }
@media print { body { background: #fff; } .pg, .pg.paisagem { margin: 0; padding: 0; width: auto; min-height: 0; } .no-print { display: none !important; } }
</style>"""


def _pc_pagina_doc(titulo: str, corpo: str, paisagem: bool = False, extra_css: str = "") -> HTMLResponse:
    css = _PC_DOC_CSS + ("<style>@page { size: A4 landscape; margin: 7mm 9mm; } table.f td, table.f th { padding: 1px 3px; font-size: 9px; line-height: 1.15; } "
                         ".v { font-size: 9.5px; min-height: 11px; } .lbl { font-size: 7.5px; } .cab-fnde { margin-bottom: 2mm; font-size: 9.5px; } .bl { margin-bottom: 1.6mm; } "
                         ".bl-t { font-size: 9.5px; padding: 1px 5px; }</style>" if paisagem else "") + extra_css
    return HTMLResponse(f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>{html.escape(titulo)}</title>{css}</head><body>
    <div class="no-print"><button onclick="window.print()">🖨️ Imprimir / Salvar PDF</button> &nbsp; <a href="javascript:window.close()">Fechar</a>
    &nbsp;·&nbsp; Imprima, <strong>assine à caneta</strong> (manual SME, item 10), digitalize e envie no lugar deste documento.</div>
    {corpo}</body></html>""")


def _pc_cab_cce(cfg) -> str:
    e = html.escape
    return (f'<div class="cab-cce">{e(cfg["uex_nome"])}<br>{e(cfg["endereco"])}, {e(cfg["municipio"].upper())}/{e(cfg["uf"])}.<br>'
            f'CNPJ Nº: {e(cfg["uex_cnpj"])}</div>')


def _pc_cab_fnde(titulo) -> str:
    return (f'<div class="cab-fnde"><div><strong>Fundo Nacional de Desenvolvimento da Educação</strong><br>Diretoria Financeira<br>'
            f'COORDENAÇÃO-GERAL DE CONTABILIDADE E ACOMPANHAMENTO DE PRESTAÇÃO DE CONTAS</div>'
            f'<div class="d">PRESTAÇÃO DE CONTAS<br>{html.escape(titulo)}</div></div>')


def _pc_nav(ano: int, ativo: str = "") -> str:
    abas = [("painel", f"/prestacao-contas?ano={ano}", "📊 Painel"), ("despesas", f"/prestacao-contas/despesas?ano={ano}", "🧾 Despesas"),
            ("contas", f"/prestacao-contas/contas?ano={ano}", "🏦 Contas e saldos"), ("docs", f"/prestacao-contas/documentos?ano={ano}", "📄 Documentos e ZIP"),
            ("drive", f"/prestacao-contas/drive?ano={ano}", "📋 Copiar para o Drive"), ("config", f"/prestacao-contas/config?ano={ano}", "⚙️ Dados da UEx")]
    anos = "".join(f'<option value="{a}"{" selected" if a == ano else ""}>{a}</option>' for a in range(date.today().year - 2, date.today().year + 2))
    botoes = "".join(f'<a href="{u}" class="btn{" btn-primary" if k == ativo else ""}">{t}</a>' for k, u, t in abas)
    return f"""{_PC_CSS}<div class="page-header"><h1>💰 Prestação de Contas — PDDE</h1>
        <p class="subtitle">Notas fiscais, certidões, demonstrativos e o pacote de PDFs no padrão do manual da SME.
        Exercício: <select onchange="location.search='?ano='+this.value" style="width:auto; display:inline-block; padding:2px 6px;">{anos}</select></p></div>
        <div style="display:flex; gap:8px; flex-wrap:wrap; margin-bottom:14px;">{botoes}
        <a href="/prestacao-contas/despesas/nova?ano={ano}" class="btn" style="margin-left:auto; background:#16a34a; color:#fff; border-color:#16a34a;">➕ Subir nota fiscal</a></div>"""


def _pc_msg(request) -> str:
    msg = request.query_params.get("msg") or ""
    err = request.query_params.get("erro") or ""
    out = ""
    if msg:
        out += f'<div style="background:#ecfdf5; color:#047857; border:1px solid #10b981; padding:9px 14px; border-radius:6px; margin-bottom:12px; font-size:13.5px;">{html.escape(msg)}</div>'
    if err:
        out += f'<div style="background:#fef2f2; color:#991b1b; border:1px solid #fca5a5; padding:9px 14px; border-radius:6px; margin-bottom:12px; font-size:13.5px;">⚠️ {html.escape(err)}</div>'
    return out


def _pc_redir(url: str, msg: str = "", erro: str = "") -> RedirectResponse:
    sep = "&" if "?" in url else "?"
    if msg:
        url += sep + "msg=" + urllib.parse.quote(msg)
        sep = "&"
    if erro:
        url += sep + "erro=" + urllib.parse.quote(erro)
    return RedirectResponse(url, status_code=303)


# ==========================================
#  ROTAS
# ==========================================
@router.get("/prestacao-contas", response_class=HTMLResponse)
def pc_painel(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    contas = _pc_contas(conn, ano)
    aviso_lib = "" if _pc_pypdf() else _PC_SEM_PYPDF
    cards = ""
    for g, gnome in PC_GRUPOS.items():
        cs = [c for c in contas if c["grupo"] == g]
        desps = _pc_despesas(conn, ano, g)
        if not cs and not desps:
            continue
        tot = _pc_totais_conta(conn, ano, cs) if cs else None
        n_ok = n_pend = 0
        for d in desps:
            if any(n == "erro" for n, _ in _pc_pendencias_despesa(conn, d)):
                n_pend += 1
            else:
                n_ok += 1
        ga = _pc_arquivos(conn, exercicio=ano, grupo=g)
        faltam_docs = [r for s, r, _ in PC_SLOTS_GRUPO if s not in ("outro", "ata") and not ga.get(s)]
        cards += f"""<div class="pc-card"><h3>🏦 {gnome}</h3>
            <div style="font-size:13px; line-height:1.7;">
            {"".join(f'<div>• {html.escape(_pc_nome_conta(c))}</div>' for c in cs) or '<div class="pc-aviso">Cadastre a(s) conta(s) em “Contas e saldos”.</div>'}
            {f'<div>Receita: <strong>R$ {_pc_moeda(tot["receita_c"])}</strong> custeio · <strong>R$ {_pc_moeda(tot["receita_k"])}</strong> capital</div>'
             f'<div>Despesas: <strong>R$ {_pc_moeda(tot["desp_c"])}</strong> custeio · <strong>R$ {_pc_moeda(tot["desp_k"])}</strong> capital</div>'
             f'<div>Saldo a reprogramar: <strong>R$ {_pc_moeda(tot["reprog_c"])}</strong> C · <strong>R$ {_pc_moeda(tot["reprog_k"])}</strong> K</div>' if tot else ""}
            <div style="margin-top:4px;">🧾 {len(desps)} despesa(s): <span class="pc-ok">✅ {n_ok} completa(s)</span> · <span class="pc-erro">⚠️ {n_pend} com pendência</span></div>
            <div>📄 Documentos da conta: {"<span class='pc-ok'>todos enviados</span>" if not faltam_docs else f"<span class='pc-aviso'>faltam {len(faltam_docs)}</span>"}</div></div>
            <div style="margin-top:8px; display:flex; gap:6px; flex-wrap:wrap;">
              <a class="btn pc-mini" href="/prestacao-contas/despesas?ano={ano}&grupo={g}">Ver despesas</a>
              <a class="btn pc-mini" href="/prestacao-contas/documentos?ano={ano}&grupo={g}">Documentos</a>
              <a class="btn pc-mini" href="/prestacao-contas/zip?ano={ano}&grupo={g}">📦 Baixar ZIP</a></div></div>"""
    conn.close()
    if not cards:
        cards = f"""<div class="pc-card"><h3>Como começar</h3><ol style="margin:0; padding-left:20px; line-height:1.9; font-size:14px;">
            <li>Confira os <a href="/prestacao-contas/config?ano={ano}">dados da UEx</a> (presidente, conselho fiscal, quem atesta as notas).</li>
            <li>Cadastre as <a href="/prestacao-contas/contas?ano={ano}">contas e saldos</a> do exercício {ano} (PDDE Básico, Qualidade/programas, Equidade).</li>
            <li>Clique em <strong>➕ Subir nota fiscal</strong> e envie o PDF da DANFE — o sistema lê fornecedor, itens e valores.</li>
            <li>Em cada despesa: pagamento, orçamentos, consolidação e as 4 certidões do fornecedor.</li>
            <li>Em <strong>Documentos e ZIP</strong>: imprima, assine, digitalize, envie e baixe o ZIP no padrão do manual.</li></ol></div>"""
    content = _pc_nav(ano, "painel") + _pc_msg(request) + aviso_lib + f'<div class="pc-grid" style="grid-template-columns:repeat(auto-fill,minmax(320px,1fr));">{cards}</div>'
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


# ---------- dados da UEx ----------
@router.get("/prestacao-contas/config", response_class=HTMLResponse)
def pc_config_tela(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    cfg = _pc_config(conn)
    modelos = {k: os.path.exists(os.path.join(PC_DIR, "modelos", f"{k}.xlsx")) for k in ("de", "rb", "td")}
    conn.close()
    e = lambda k: html.escape(cfg.get(k, ""), quote=True)
    def campo(k, rot, ph=""):
        return f'<label>{rot}<input name="{k}" value="{e(k)}" placeholder="{html.escape(ph, quote=True)}"></label>'
    def area(k, rot, ph, linhas=4):
        return f'<label style="grid-column:1/-1;">{rot}<textarea name="{k}" rows="{linhas}" placeholder="{html.escape(ph, quote=True)}">{html.escape(cfg.get(k, ""))}</textarea></label>'
    mod_html = "".join(
        f'<div class="pc-slot"><div class="rot">{rot} {"<span class=pc-ok>✅ modelo enviado</span>" if modelos[k] else "<span class=pc-aviso>— ainda não enviado</span>"}</div>'
        f'<form method="post" action="/prestacao-contas/config/modelo?ano={ano}" enctype="multipart/form-data"><input type="hidden" name="tipo" value="{k}">'
        f'<input type="file" name="arquivo" accept=".xlsx" required><button class="btn pc-mini">Enviar</button></form></div>'
        for k, rot in (("de", "Demonstrativo de Execução (DE)"), ("rb", "Relação de Bens (RB)"), ("td", "Termo de Doação (TD)")))
    content = _pc_nav(ano, "config") + _pc_msg(request) + f"""
    <form method="post" action="/prestacao-contas/config?ano={ano}">
    <div class="pc-card"><h3>🏫 Unidade Executora (UEx)</h3><div class="pc-grid">
        {campo("uex_nome", "Razão social da UEx")}{campo("uex_cnpj", "CNPJ da UEx")}{campo("escola_nome", "Nome da escola")}
        {campo("codigo_censo", "Código Censo (INEP)")}{campo("endereco", "Endereço")}{campo("municipio", "Município")}
        {campo("uf", "UF (sigla)")}{campo("uf_extenso", "UF por extenso")}{campo("esfera", "Esfera administrativa")}</div></div>
    <div class="pc-card"><h3>👥 Conselho Comunitário Escolar (CCE)</h3>
        <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 8px;">Ficam só no banco de dados do servidor (não vão para o GitHub). Usados na Carta, Parecer, Ata, Demonstrativo e Consolidação.</p>
        <div class="pc-grid">{campo("presidente_nome", "Presidente do CCE")}{campo("presidente_cpf", "CPF do presidente")}{campo("diretor_nome", "Diretor(a) da escola (Rol de materiais)")}
        {campo("cce_vice", "Vice-presidente")}{campo("cce_tesoureiro", "Tesoureiro(a)")}{campo("cce_secretario", "Secretário(a)")}
        {area("cce_membros", "Membros (um por linha) — entram na Ata", "Nome do membro", 2)}
        {area("conselho_fiscal", "Conselho Fiscal — membros efetivos (um por linha: Nome ; CPF) — entram no Parecer", "Maria da Silva ; 000.000.000-00", 5)}</div></div>
    <div class="pc-card"><h3>✍️ Atesto das notas (2 assinaturas — manual 3.2)</h3><div class="pc-grid">
        {campo("atesto1_nome", "1º — Nome")}{campo("atesto1_funcao", "1º — Função")}{campo("atesto1_matricula", "1º — Matrícula")}
        {campo("atesto2_nome", "2º — Nome")}{campo("atesto2_funcao", "2º — Função")}{campo("atesto2_matricula", "2º — Matrícula")}</div></div>
    <button class="btn btn-primary" type="submit">💾 Salvar dados</button></form>
    <div class="pc-card" style="margin-top:16px;"><h3>📗 Modelos das planilhas da escola (.xlsx)</h3>
        <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 6px;">Para gerar a cópia preenchida das planilhas (arquivo da escola). Envie os mesmos arquivos que você usa (com as abas 2026, 2027…).</p>
        {mod_html}</div>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/config")
async def pc_config_salvar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    conn = _pc_db()
    for k in PC_CONFIG_PADRAO:
        if k in form:
            v = str(form.get(k) or "").strip()[:4000]
            if k == "uex_cnpj":
                v = _pc_fmt_cnpj(v)
            conn.execute("INSERT INTO pc_config (chave, valor) VALUES (?, ?) ON CONFLICT(chave) DO UPDATE SET valor = excluded.valor", (k, v))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/config?ano={ano}", "Dados salvos.")


@router.post("/prestacao-contas/config/modelo")
async def pc_config_modelo(request: Request, tipo: str = Form(...), arquivo: UploadFile = File(...)):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    if tipo not in ("de", "rb", "td"):
        return _pc_redir(f"/prestacao-contas/config?ano={ano}", erro="Tipo de modelo inválido.")
    dados = await arquivo.read()
    try:
        wb = load_workbook(BytesIO(dados))
        abas = wb.sheetnames
    except Exception:
        return _pc_redir(f"/prestacao-contas/config?ano={ano}", erro="O arquivo não é uma planilha .xlsx válida.")
    os.makedirs(os.path.join(PC_DIR, "modelos"), exist_ok=True)
    with open(os.path.join(PC_DIR, "modelos", f"{tipo}.xlsx"), "wb") as f:
        f.write(dados)
    return _pc_redir(f"/prestacao-contas/config?ano={ano}", f"Modelo salvo (abas: {', '.join(abas)}).")


# ---------- contas ----------
@router.get("/prestacao-contas/contas", response_class=HTMLResponse)
def pc_contas_tela(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    contas = _pc_contas(conn, ano)
    anteriores = _pc_contas(conn, ano - 1)
    blocos = ""
    for c in contas:
        tot = _pc_totais_conta(conn, ano, [c])
        n_desp = len({l["despesa"]["id"] for l in tot["linhas"]})
        def inp(k, rot):
            v = c[k]
            return f'<label>{rot}<input name="{k}" value="{_pc_moeda(v) if v is not None else ""}" inputmode="decimal"></label>'
        blocos += f"""<form method="post" action="/prestacao-contas/contas/{c['id']}?ano={ano}" class="pc-card">
          <h3>🏦 {html.escape(_pc_nome_conta(c))}</h3>
          <div class="pc-grid">
            <label>Conta<select name="grupo">{"".join(f'<option value="{g}"{" selected" if g == c["grupo"] else ""}>{n}</option>' for g, n in PC_GRUPOS.items())}</select></label>
            <label>Programa (vazio = conta principal)<input name="programa" value="{html.escape(c['programa'] or '', quote=True)}" placeholder="ex.: Educação Conectada"></label>
            <label>Identificação na nota (carimbo)<input name="carimbo" value="{html.escape(c['carimbo'] or '', quote=True)}"></label>
            <label>Nome no arquivo do DE (6.N_de_…)<input name="sufixo" value="{html.escape(c['sufixo'] or '', quote=True)}" placeholder="ex.: ed_conectada"></label>
            {inp("saldo_ant_c", "08 · Saldo reprogramado — Custeio")}{inp("saldo_ant_k", "08 · Saldo reprogramado — Capital")}
            {inp("credito_c", "09 · Creditado pelo FNDE — Custeio")}{inp("credito_k", "09 · Creditado pelo FNDE — Capital")}
            {inp("proprios_c", "10 · Recursos próprios — Custeio")}{inp("proprios_k", "10 · Recursos próprios — Capital")}
            {inp("rend_c", "11 · Rendimento — Custeio")}{inp("rend_k", "11 · Rendimento — Capital")}
            {inp("devol_c", "12 · Devolução ao FNDE — Custeio")}{inp("devol_k", "12 · Devolução ao FNDE — Capital")}
            {inp("saldo_devolvido_c", "16 · Saldo devolvido — Custeio")}{inp("saldo_devolvido_k", "16 · Saldo devolvido — Capital")}
            {inp("saldo_extrato", f"Saldo no extrato em 31/12/{ano}")}
          </div>
          <div style="font-size:13px; margin-top:10px; line-height:1.7; background:var(--bg-subtle,#f9fafb); padding:8px 10px; border-radius:6px;">
            13 · Receita: <strong>R$ {_pc_moeda(tot['receita_c'])}</strong> C · <strong>R$ {_pc_moeda(tot['receita_k'])}</strong> K &nbsp;|&nbsp;
            14 · Despesa ({n_desp} nota(s)): <strong>R$ {_pc_moeda(tot['desp_c'])}</strong> C · <strong>R$ {_pc_moeda(tot['desp_k'])}</strong> K &nbsp;|&nbsp;
            15 · A reprogramar: <strong>R$ {_pc_moeda(tot['reprog_c'])}</strong> C · <strong>R$ {_pc_moeda(tot['reprog_k'])}</strong> K
            {f" &nbsp;|&nbsp; Rendimento a classificar (extrato − saldo): <strong>R$ {_pc_moeda(tot['rend_a_classificar'])}</strong>" if tot['rend_a_classificar'] is not None else ""}
            {'<div class="pc-erro">⚠️ Saldo NEGATIVO numa categoria: gastou mais do que tinha (risco de ressalva por inversão de categoria — manual item 5).</div>' if tot['reprog_c'] < -0.004 or tot['reprog_k'] < -0.004 else ""}
          </div>
          <div style="margin-top:10px; display:flex; gap:8px;"><button class="btn btn-primary pc-mini">💾 Salvar</button>
            <button class="btn pc-mini" style="color:var(--red);" formaction="/prestacao-contas/contas/{c['id']}/excluir?ano={ano}" onclick="return confirm('Excluir esta conta? As despesas dela ficam sem conta.');">🗑️ Excluir</button></div>
        </form>"""
    conn.close()
    sug_ant = ""
    if anteriores and not contas:
        sug_ant = (f'<form method="post" action="/prestacao-contas/contas/copiar?ano={ano}" style="display:inline;"><button class="btn">📥 Copiar as contas de {ano - 1} '
                   f'(o saldo a reprogramar vira o saldo reprogramado de {ano})</button></form>')
    content = _pc_nav(ano, "contas") + _pc_msg(request) + f"""
      <div class="pc-card" style="font-size:13px;">Valores do <strong>Bloco 2 do Demonstrativo</strong> por conta. Os créditos por categoria estão no <strong>PDDE Info</strong>;
      o saldo reprogramado, na prestação de contas anterior (manual item 14). Valores em reais com vírgula (ex.: 1.234,56). {sug_ant}</div>
      {blocos}
      <form method="post" action="/prestacao-contas/contas/nova?ano={ano}" class="pc-card"><h3>➕ Nova conta / programa</h3><div class="pc-grid">
        <label>Conta<select name="grupo">{"".join(f'<option value="{g}">{n}</option>' for g, n in PC_GRUPOS.items())}</select></label>
        <label>Programa (vazio = conta principal)<input name="programa" placeholder="ex.: Educação Conectada, Cantinho da Leitura"></label></div>
        <button class="btn btn-primary" style="margin-top:10px;">Criar</button></form>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


def _pc_sufixo(programa: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", _pc_sem_acento(programa or "").lower()).strip("_")
    return s[:30]


@router.post("/prestacao-contas/contas/nova")
async def pc_contas_nova(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    g = str(form.get("grupo") or "")
    prog = " ".join(str(form.get("programa") or "").split())[:80]
    if g not in PC_GRUPOS:
        return _pc_redir(f"/prestacao-contas/contas?ano={ano}", erro="Escolha a conta.")
    conn = _pc_db()
    conn.execute("INSERT INTO pc_conta (exercicio, grupo, programa, carimbo, sufixo, ordem) VALUES (?, ?, ?, ?, ?, ?)",
                 (ano, g, prog or None, _pc_carimbo_padrao(g, prog, ano), _pc_sufixo(prog) or (f"conta_{g}"), 0))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/contas?ano={ano}", "Conta criada — preencha os saldos.")


@router.post("/prestacao-contas/contas/copiar")
def pc_contas_copiar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    if not _pc_contas(conn, ano):
        for c in _pc_contas(conn, ano - 1):
            t = _pc_totais_conta(conn, ano - 1, [c])
            conn.execute("INSERT INTO pc_conta (exercicio, grupo, programa, carimbo, sufixo, ordem, saldo_ant_c, saldo_ant_k) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                         (ano, c["grupo"], c["programa"], _pc_carimbo_padrao(c["grupo"], c["programa"] or "", ano), c["sufixo"], c["ordem"],
                          t["reprog_c"], t["reprog_k"]))
        conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/contas?ano={ano}", "Contas copiadas.")


@router.post("/prestacao-contas/contas/{cid}")
async def pc_contas_salvar(request: Request, cid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    conn = _pc_db()
    campos = ["saldo_ant_c", "saldo_ant_k", "credito_c", "credito_k", "proprios_c", "proprios_k", "rend_c", "rend_k",
              "devol_c", "devol_k", "saldo_devolvido_c", "saldo_devolvido_k"]
    vals = [_pc_num(form.get(k)) for k in campos]
    ext = str(form.get("saldo_extrato") or "").strip()
    g = str(form.get("grupo") or "basico")
    conn.execute(f"UPDATE pc_conta SET grupo = ?, programa = ?, carimbo = ?, sufixo = ?, saldo_extrato = ?, {', '.join(f'{k} = ?' for k in campos)} WHERE id = ?",
                 [g if g in PC_GRUPOS else "basico", " ".join(str(form.get("programa") or "").split())[:80] or None,
                  str(form.get("carimbo") or "").strip()[:120], _pc_sufixo(str(form.get("sufixo") or "")) or None,
                  _pc_num(ext) if ext else None] + vals + [cid])
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/contas?ano={ano}", "Conta salva.")


@router.post("/prestacao-contas/contas/{cid}/excluir")
def pc_contas_excluir(request: Request, cid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    conn.execute("DELETE FROM pc_conta WHERE id = ?", (cid,))
    conn.execute("UPDATE pc_despesa SET conta_id = NULL WHERE conta_id = ?", (cid,))
    conn.execute("DELETE FROM pc_rateio WHERE conta_id = ?", (cid,))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/contas?ano={ano}", "Conta excluída.")


# ---------- despesas ----------
@router.get("/prestacao-contas/despesas", response_class=HTMLResponse)
def pc_despesas_lista(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or ""
    conn = _pc_db()
    contas = {c["id"]: c for c in _pc_contas(conn, ano)}
    desps = _pc_despesas(conn, ano, grupo if grupo in PC_GRUPOS else None)
    numeros = _pc_numeros(conn, ano)
    linhas = ""
    for d in desps:
        pend = _pc_pendencias_despesa(conn, d)
        erros = [t for n, t in pend if n == "erro"]
        c_tot = sum(p[1] for p in d["partes"])
        k_tot = sum(p[2] for p in d["partes"])
        nomes_c = ", ".join(_pc_nome_conta(contas.get(p[0])) for p in d["partes"]) or "<span class='pc-erro'>sem conta</span>"
        sel = ('<span class="pc-selo" style="background:#dcfce7; color:#166534;">✅ completa</span>' if not erros else
               f'<span class="pc-selo" style="background:#fef3c7; color:#92400e;" title="{html.escape(" · ".join(erros), quote=True)}">⚠️ {len(erros)} pendência(s)</span>')
        nums = numeros.get(d["id"], {})
        rot_num = f"7_despesa_{nums[grupo]:03d}" if grupo in nums else _pc_rotulo_numero(nums)
        linhas += f"""<tr><td style="white-space:nowrap;">{rot_num}</td>
            <td><strong>{html.escape(d['fornecedor_nome'] or '—')}</strong><div style="font-size:11.5px; color:var(--text-muted);">{_pc_fmt_cnpj(d['fornecedor_cnpj'])} · {html.escape(d['especificacao'] or '')}</div></td>
            <td style="white-space:nowrap;">{html.escape(d['doc_tipo'] or 'NF')} {html.escape(d['doc_numero'] or '')}<div style="font-size:11.5px;">{_pc_br(d['doc_data'])}</div></td>
            <td style="white-space:nowrap;">{_pc_br(d['pag_data']) or '<span class="pc-erro">—</span>'}</td>
            <td style="font-size:12px;">{nomes_c}</td>
            <td class="dir" style="white-space:nowrap; text-align:right;">R$ {_pc_moeda(d['valor_total'])}<div style="font-size:11px; color:var(--text-muted);">C {_pc_moeda(c_tot)} · K {_pc_moeda(k_tot)}</div></td>
            <td>{sel}</td><td><a class="btn pc-mini" href="/prestacao-contas/despesas/{d['id']}?ano={ano}">✏️ Abrir</a></td></tr>"""
    conn.close()
    filtro = "".join(f'<a href="?ano={ano}&grupo={g}" class="btn pc-mini{" btn-primary" if g == grupo else ""}">{n}</a>' for g, n in [("", "Todas")] + list(PC_GRUPOS.items()))
    content = _pc_nav(ano, "despesas") + _pc_msg(request) + f"""
      <div style="display:flex; gap:6px; flex-wrap:wrap; margin-bottom:10px;">{filtro}</div>
      <div class="pc-card" style="padding:0; overflow-x:auto;"><table class="pc-tab"><thead><tr><th>Arquivo</th><th>Fornecedor</th><th>Documento</th><th>Pagamento</th><th>Conta</th><th style="text-align:right;">Valor</th><th>Situação</th><th></th></tr></thead>
      <tbody>{linhas or '<tr><td colspan="8" style="padding:18px; text-align:center; color:var(--text-muted);">Nenhuma despesa ainda — clique em ➕ Subir nota fiscal.</td></tr>'}</tbody></table></div>
      <p style="font-size:12px; color:var(--text-muted);">A numeração (7_despesa_001, 002…) segue a ordem do extrato: data do pagamento. Para mudar, use o campo “Ordem” dentro da despesa.</p>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.get("/prestacao-contas/despesas/nova", response_class=HTMLResponse)
def pc_despesa_nova_tela(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    contas = _pc_contas(conn, ano)
    conn.close()
    opts = "".join(f'<option value="{c["id"]}">{html.escape(_pc_nome_conta(c))}</option>' for c in contas)
    aviso = "" if contas else f'<div class="pc-card pc-aviso">Cadastre antes as <a href="/prestacao-contas/contas?ano={ano}">contas do exercício {ano}</a> (dá para escolher depois também).</div>'
    content = _pc_nav(ano, "despesas") + _pc_msg(request) + (_PC_SEM_PYPDF if not _pc_pypdf() else "") + aviso + f"""
      <form method="post" action="/prestacao-contas/despesas/nova?ano={ano}" enctype="multipart/form-data" class="pc-card" style="max-width:760px;">
        <h3>➕ Subir nota fiscal (PDF da DANFE)</h3>
        <p style="font-size:13px; margin-top:0;">O sistema lê do PDF: fornecedor, CNPJ, número, série, data, itens e valores. Você confere tudo na próxima tela.
        Pode mandar <strong>várias notas de uma vez</strong> (cada uma vira uma despesa). Nota de papel/foto: o sistema guarda a imagem e você digita os dados.</p>
        <div class="pc-grid"><label>Conta que pagou<select name="conta_id"><option value="">— escolher depois —</option>{opts}</select></label>
        <label>Arquivo(s) da nota<input type="file" name="arquivos" accept=".pdf,.jpg,.jpeg,.png" multiple required></label></div>
        <button class="btn btn-primary" style="margin-top:12px;">📤 Enviar e ler a nota</button></form>
      <div class="pc-card" style="max-width:760px; font-size:13px;">Sem o PDF? <a href="/prestacao-contas/despesas/nova-manual?ano={ano}">Cadastrar despesa digitando os dados</a> (boleto, recibo, fatura).</div>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


def _pc_criar_despesa(conn, ano, conta_id, dados: dict, prof_id) -> int:
    cur = conn.execute("""INSERT INTO pc_despesa (exercicio, conta_id, doc_tipo, doc_numero, doc_serie, doc_data, chave, fornecedor_nome,
                          fornecedor_cnpj, valor_total, desconto, especificacao, leitura, atualizado_em, criado_por)
                          VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP, ?)""",
                       (ano, conta_id, dados.get("doc_tipo") or "NF", dados.get("doc_numero"), dados.get("doc_serie"), dados.get("doc_data"),
                        dados.get("chave"), dados.get("fornecedor_nome"), dados.get("fornecedor_cnpj"), dados.get("valor_total") or 0,
                        dados.get("desconto") or 0, dados.get("especificacao"), json.dumps(dados.get("avisos") or [], ensure_ascii=False), prof_id))
    did = cur.lastrowid
    for n, it in enumerate(dados.get("itens") or [], 1):
        conn.execute("INSERT INTO pc_item (despesa_id, ordem, codigo, descricao, ncm, unidade, qtd, vunit, vtotal, natureza) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                     (did, n, it.get("codigo"), it.get("descricao"), it.get("ncm"), it.get("unidade"), it.get("qtd") or 1,
                      it.get("vunit") or 0, it.get("vtotal") or 0, it.get("natureza") or "C"))
    return did


@router.post("/prestacao-contas/despesas/nova")
async def pc_despesa_nova(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    conta = str(form.get("conta_id") or "")
    arquivos = [a for a in form.getlist("arquivos") if hasattr(a, "read")]
    if not arquivos:
        return _pc_redir(f"/prestacao-contas/despesas/nova?ano={ano}", erro="Escolha o arquivo da nota.")
    conn = _pc_db()
    cfg = _pc_config(conn)
    criadas, erros = [], []
    for a in arquivos:
        dados_b = await a.read()
        caminho, pags, erro = _pc_salvar_upload(dados_b, a.filename, os.path.join(PC_DIR, str(ano), "notas"))
        if erro:
            erros.append(f"{a.filename}: {erro}")
            continue
        t1, t2, _ = _pc_pdf_texto(caminho)
        dados = _pc_parse_nf(t1, t2, cfg["uex_cnpj"])
        if not dados.get("itens") and dados.get("valor_total"):
            dados["itens"] = [{"descricao": "Conforme nota fiscal", "qtd": 1, "vunit": dados["valor_total"], "vtotal": dados["valor_total"], "natureza": "C"}]
        if t1.strip() or t2.strip():
            dados["avisos"] = dados.get("avisos") or []
        if dados.get("chave"):
            dup = conn.execute("SELECT id FROM pc_despesa WHERE chave = ?", (dados["chave"],)).fetchone()
            if dup:
                os.remove(caminho)
                erros.append(f"{a.filename}: esta nota (chave {dados['chave'][:10]}…) já foi cadastrada.")
                continue
        did = _pc_criar_despesa(conn, ano, int(conta) if conta.isdigit() else None, dados, prof["id"])
        conn.execute("INSERT INTO pc_arquivo (exercicio, despesa_id, slot, rotulo, nome_original, caminho, paginas, tamanho, enviado_por) VALUES (?, ?, 'nf', ?, ?, ?, ?, ?, ?)",
                     (ano, did, "DANFE (PDF original)", a.filename, caminho, pags, len(dados_b), prof["id"]))
        criadas.append(did)
    conn.commit()
    conn.close()
    if len(criadas) == 1:
        return _pc_redir(f"/prestacao-contas/despesas/{criadas[0]}?ano={ano}", "Nota lida — confira os dados abaixo.", " · ".join(erros))
    return _pc_redir(f"/prestacao-contas/despesas?ano={ano}", f"{len(criadas)} nota(s) cadastrada(s) — abra cada uma para conferir." if criadas else "",
                     " · ".join(erros))


@router.get("/prestacao-contas/despesas/nova-manual")
def pc_despesa_nova_manual(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    did = _pc_criar_despesa(conn, ano, None, {"doc_tipo": "NF"}, prof["id"])
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/despesas/{did}?ano={ano}", "Despesa criada — preencha os dados.")


def _pc_bloco_certidoes(conn, d, ano) -> str:
    cnpj = _pc_dig(d.get("fornecedor_cnpj"))
    data_ref = _pc_data_ref(d)
    if len(cnpj) != 14:
        return '<div class="pc-aviso">Informe o CNPJ do fornecedor para ver as certidões.</div>'
    cards = ""
    for tipo, info in PC_CERTIDOES.items():
        cert, sit = _pc_certidao_para(conn, cnpj, tipo, data_ref)
        if sit == "ok":
            cls, st = "ok", "✅ válida"
        elif sit == "falta":
            cls, st = "falta", "⏳ falta"
        elif sit == "fora_validade":
            cls, st = "ruim", f"❌ nenhuma válida em {_pc_br(data_ref)}"
        else:
            cls, st = "ruim", "❌ irregular"
        det = ""
        if cert:
            val = (f"válida de {_pc_br(cert['validade_ini'])} a {_pc_br(cert['validade_fim'])}" if cert["validade_fim"] else
                   (f"emitida em {_pc_br(cert['emissao'])}" if cert["emissao"] else ""))
            det = (f'<div style="font-size:12px;">{html.escape(cert["situacao"] or "")} · {val}'
                   f' · <a href="/prestacao-contas/certidao/{cert["id"]}/ver" target="_blank">ver PDF</a></div>')
        cards += f"""<div class="pc-cert {cls}"><div style="font-weight:700; font-size:13px;">{info['nome']}</div>
          <div style="font-size:12.5px; margin:2px 0 4px;">{st}</div>{det}
          <div style="display:flex; gap:6px; flex-wrap:wrap; margin-top:6px;">
            <button type="button" class="btn pc-mini" onclick="pcAbrirSite('{info['url']}', '{cnpj}', this)">🌐 Abrir site (CNPJ copiado)</button></div></div>"""
    return f"""<div class="pc-grid" style="grid-template-columns:repeat(auto-fill,minmax(250px,1fr));">{cards}</div>
      <form method="post" action="/prestacao-contas/certidoes?ano={ano}&volta={d['id']}" enctype="multipart/form-data"
            style="margin-top:10px; border:2px dashed #93c5fd; border-radius:8px; padding:10px 12px; display:flex; flex-wrap:wrap; gap:8px; align-items:center;">
        <strong style="font-size:13px;">📥 Enviar certidões baixadas</strong>
        <input type="file" name="arquivos" accept=".pdf" multiple required style="font-size:12.5px;">
        <input type="hidden" name="cnpj" value="{cnpj}">
        <button class="btn btn-primary pc-mini">Enviar e conferir</button>
        <span style="font-size:12px; color:var(--text-muted); flex-basis:100%;">Pode mandar as 4 de uma vez: o sistema descobre qual é qual pelo texto do PDF,
        confere se o CNPJ é deste fornecedor e se estava válida em {_pc_br(data_ref) or "(informe a data do pagamento)"}.
        A certidão fica guardada e vale para outras notas do mesmo fornecedor dentro da validade.</span></form>"""


_PC_JS = """<script>
function pcAbrirSite(url, cnpj, btn) {
  try { navigator.clipboard.writeText(cnpj); } catch (e) {}
  if (btn) { var t = btn.textContent; btn.textContent = '✓ CNPJ ' + cnpj + ' copiado'; setTimeout(function(){ btn.textContent = t; }, 4000); }
  window.open(url, '_blank', 'noopener');
}
function pcNum(s) { s = String(s || '').replace(/\\s|R\\$/g, ''); if (s.indexOf(',') >= 0) s = s.replace(/\\./g, '').replace(',', '.'); var v = parseFloat(s); return isNaN(v) ? 0 : v; }
function pcFmt(v) { return v.toLocaleString('pt-BR', {minimumFractionDigits: 2, maximumFractionDigits: 2}); }
function pcRecalc() {
  var c = 0, k = 0;
  document.querySelectorAll('#pc-itens tbody tr.it').forEach(function(tr) {
    if (tr.querySelector('[name=item_excluir]') && tr.querySelector('[name=item_excluir]').checked) return;
    var v = pcNum(tr.querySelector('[name=item_vtotal]').value);
    if (tr.querySelector('[name=item_natureza]').value === 'K') k += v; else c += v;
  });
  var el = document.getElementById('pc-soma');
  if (el) {
    var tot = pcNum(document.querySelector('[name=valor_total]').value), des = pcNum(document.querySelector('[name=desconto]').value);
    var dif = Math.round((c + k - des - tot) * 100) / 100;
    el.innerHTML = 'Custeio: <strong>R$ ' + pcFmt(c) + '</strong> · Capital: <strong>R$ ' + pcFmt(k) + '</strong> · Soma: <strong>R$ ' + pcFmt(c + k) + '</strong>'
      + (Math.abs(dif) > 0.009 ? ' <span class="pc-erro">— diferença de R$ ' + pcFmt(dif) + ' em relação ao total da nota menos desconto</span>' : ' <span class="pc-ok">✓ bate com o total</span>');
  }
}
function pcNovoItem() {
  var tb = document.querySelector('#pc-itens tbody'), m = document.getElementById('pc-item-modelo');
  var tr = m.content.firstElementChild.cloneNode(true); tb.appendChild(tr); tr.querySelector('[name=item_descricao]').focus();
}
document.addEventListener('input', function(ev) {
  var n = ev.target.name;
  if (n === 'item_qtd' || n === 'item_vunit') {
    var tr = ev.target.closest('tr'), q = pcNum(tr.querySelector('[name=item_qtd]').value), u = pcNum(tr.querySelector('[name=item_vunit]').value);
    if (q && u) tr.querySelector('[name=item_vtotal]').value = pcFmt(Math.round(q * u * 100) / 100);
  }
  if (ev.target.closest && ev.target.closest('#pc-itens, .pc-totais')) pcRecalc();
});
document.addEventListener('change', function(ev) { if (ev.target.closest && ev.target.closest('#pc-itens')) pcRecalc(); });
window.addEventListener('load', pcRecalc);
</script>"""


@router.get("/prestacao-contas/despesas/{did}", response_class=HTMLResponse)
def pc_despesa_tela(request: Request, did: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    d = conn.execute("SELECT * FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    if not d:
        conn.close()
        return RedirectResponse("/prestacao-contas/despesas", status_code=303)
    d = dict(d)
    ano = d["exercicio"]
    contas = _pc_contas(conn, ano)
    itens = _pc_itens(conn, did)
    rateio = conn.execute("SELECT * FROM pc_rateio WHERE despesa_id = ? ORDER BY id", (did,)).fetchall()
    arqs = _pc_arquivos(conn, despesa_id=did)
    pend = _pc_pendencias_despesa(conn, d, arqs)
    rot_num = _pc_rotulo_numero(_pc_numeros(conn, ano).get(did, {}))
    cert_html = _pc_bloco_certidoes(conn, d, ano)
    conn.close()
    e = lambda v: html.escape(str(v if v is not None else ""), quote=True)
    try:
        avisos_leitura = json.loads(d.get("leitura") or "[]")
    except ValueError:
        avisos_leitura = []
    opts_conta = "".join(f'<option value="{c["id"]}"{" selected" if c["id"] == d["conta_id"] else ""}>{html.escape(_pc_nome_conta(c))}</option>' for c in contas)

    def item_tr(i=None):
        g = (lambda k: i[k]) if i else (lambda k: None)
        nat = g("natureza") or "C"
        return f"""<tr class="it"><td><input type="hidden" name="item_id" value="{e(g('id') or '')}"><input name="item_descricao" value="{e(g('descricao') or '')}" placeholder="Descrição do item"></td>
          <td style="width:70px;"><input name="item_qtd" value="{_pc_qtd(g('qtd') if i else 1)}" inputmode="decimal"></td>
          <td style="width:110px;"><input name="item_vunit" value="{_pc_moeda(g('vunit'), '') if i else ''}" inputmode="decimal"></td>
          <td style="width:110px;"><input name="item_vtotal" value="{_pc_moeda(g('vtotal'), '') if i else ''}" inputmode="decimal"></td>
          <td style="width:120px;"><select name="item_natureza"><option value="C"{" selected" if nat != "K" else ""}>C — Custeio</option><option value="K"{" selected" if nat == "K" else ""}>K — Capital</option></select></td>
          <td style="width:44px; text-align:center;"><input type="checkbox" name="item_excluir" value="{e(g('id') or 'novo')}" title="Excluir item" style="width:auto;"></td></tr>"""
    itens_html = "".join(item_tr(i) for i in itens)
    rat_html = ""
    for n in range(2):
        r = rateio[n] if n < len(rateio) else None
        o = '<option value="">—</option>' + "".join(f'<option value="{c["id"]}"{" selected" if r and r["conta_id"] == c["id"] else ""}>{html.escape(_pc_nome_conta(c))}</option>' for c in contas)
        rat_html += (f'<div class="pc-grid" style="margin-top:6px;"><label>Outra conta<select name="rat_conta">{o}</select></label>'
                     f'<label>Valor pago por ela — Custeio<input name="rat_c" value="{_pc_moeda(r["valor_c"], "") if r else ""}" inputmode="decimal"></label>'
                     f'<label>Valor pago por ela — Capital<input name="rat_k" value="{_pc_moeda(r["valor_k"], "") if r else ""}" inputmode="decimal"></label></div>')

    def slot_html(slot, rotulo):
        lst = arqs.get(slot, [])
        itens_a = "".join(
            f'<div style="font-size:12.5px;">📎 <a href="/prestacao-contas/arquivo/{a["id"]}" target="_blank">{html.escape(a["rotulo"] or a["nome_original"] or "arquivo")}</a>'
            f' <span style="color:var(--text-muted);">({a["paginas"] or "?"} pág.)</span>'
            f' <button class="btn pc-mini" style="color:var(--red);" form="pc-del-{a["id"]}" onclick="return confirm(\'Remover este arquivo?\');">remover</button></div>' for a in lst)
        forms_del = "".join(f'<form id="pc-del-{a["id"]}" method="post" action="/prestacao-contas/arquivo/{a["id"]}/excluir"></form>' for a in lst)
        ok = "✅" if lst else ("➖" if slot in ("justificativa", "tombamento", "outro") else "⏳")
        if slot == "nf" and not any((a["rotulo"] or "").startswith("Nota fiscal assinada") for a in lst):
            ok = "⏳"
        return (f'<div class="pc-slot"><div class="rot">{ok} {html.escape(rotulo)}{itens_a}</div>'
                f'<form method="post" action="/prestacao-contas/despesas/{did}/arquivo" enctype="multipart/form-data"><input type="hidden" name="slot" value="{slot}">'
                f'<input type="file" name="arquivo" accept=".pdf,.jpg,.jpeg,.png" required><button class="btn pc-mini">Enviar</button></form>{forms_del}</div>')
    slots = "".join(slot_html(s, r) for s, r in PC_SLOTS_DESPESA)
    nerros = sum(1 for n, _ in pend if n == "erro")
    pend_html = ("".join(f'<li class="pc-{"erro" if n == "erro" else "aviso"}">{"❌" if n == "erro" else "⚠️"} {html.escape(t)}</li>' for n, t in pend)
                 or '<li class="pc-ok">✅ Tudo certo com esta despesa.</li>')
    leitura = "".join(f'<li>{html.escape(a)}</li>' for a in avisos_leitura)
    content = _pc_nav(ano, "despesas") + _pc_msg(request) + f"""
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center; margin-bottom:10px;">
        <a href="/prestacao-contas/despesas?ano={ano}">← despesas</a>
        <strong style="font-size:17px;">{rot_num} — {html.escape(d['fornecedor_nome'] or 'Nova despesa')}</strong>
        <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/carimbo">🖨️ Identificação + atesto (verso da NF)</a>
        <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/consolidacao">🖨️ Consolidação de Pesquisa de Preço</a>
        <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/pdf">📄 Ver PDF final desta despesa</a></div>
      <div class="pc-card" style="border-color:{'#fca5a5' if nerros else '#86efac'};"><h3>{'⚠️ Pendências' if pend else '✅ Conferência'}</h3><ul class="pc-pend">{pend_html}</ul>
        {f'<div style="font-size:12px; color:var(--text-muted); margin-top:6px;">Leitura automática do PDF:<ul class="pc-pend">{leitura}</ul></div>' if leitura else ''}</div>
      <form method="post" action="/prestacao-contas/despesas/{did}">
      <div class="pc-card"><h3>🧾 Documento e fornecedor</h3><div class="pc-grid">
        <label>Conta que pagou<select name="conta_id"><option value="">— escolher —</option>{opts_conta}</select></label>
        <label>Tipo<select name="doc_tipo">{"".join(f'<option{" selected" if (d["doc_tipo"] or "NF") == t else ""}>{t}</option>' for t in ("NF", "Boleto", "Fatura", "Recibo", "Cupom"))}</select></label>
        <label>Número<input name="doc_numero" value="{e(d['doc_numero'])}"></label>
        <label>Data de emissão<input type="date" name="doc_data" value="{e(d['doc_data'])}"></label>
        <label style="grid-column:span 2;">Fornecedor (razão social)<input name="fornecedor_nome" value="{e(d['fornecedor_nome'])}"></label>
        <label>CNPJ / CPF do fornecedor<input name="fornecedor_cnpj" value="{e(_pc_fmt_cnpj(d['fornecedor_cnpj']))}"></label>
        <label>Chave de acesso (44 dígitos)<input name="chave" value="{e(d['chave'])}" maxlength="60"></label>
        <label style="grid-column:span 2;">Especificação para o Demonstrativo (“Categoria | descrição”)<input name="especificacao" value="{e(d['especificacao'])}" placeholder="ex.: Robótica | Pista de competição"></label>
        <label>Ordem no extrato (opcional)<input name="ordem" value="{e(d['ordem'])}" inputmode="numeric" placeholder="automática"></label></div></div>
      <div class="pc-card"><h3>📦 Itens da nota</h3>
        <p style="font-size:12.5px; margin:0 0 6px; color:var(--text-muted);"><strong>C (custeio)</strong>: material de consumo e serviços. <strong>K (capital)</strong>: bens permanentes — entram na Relação de Bens e no Termo de Doação.
        O sistema sugere K para máquinas, eletrônicos, instrumentos e móveis a partir de R$ 100 — confira sempre pelo planejamento das categorias (manual item 14).</p>
        <div style="overflow-x:auto;"><table class="pc-tab" id="pc-itens"><thead><tr><th>Descrição</th><th>Qtd</th><th>Valor unit.</th><th>Valor total</th><th>Natureza</th><th>🗑️</th></tr></thead>
        <tbody>{itens_html}</tbody></table></div>
        <template id="pc-item-modelo">{item_tr()}</template>
        <button type="button" class="btn pc-mini" style="margin-top:6px;" onclick="pcNovoItem()">➕ Item</button>
        <div class="pc-grid pc-totais" style="margin-top:10px;"><label>Valor total da nota (R$)<input name="valor_total" value="{_pc_moeda(d['valor_total'])}" inputmode="decimal"></label>
          <label>Desconto (R$)<input name="desconto" value="{_pc_moeda(d['desconto'])}" inputmode="decimal"></label></div>
        <div id="pc-soma" style="font-size:13px; margin-top:8px;"></div></div>
      <div class="pc-card"><h3>💳 Pagamento</h3><div class="pc-grid">
        <label>Forma<select name="pag_tipo">{"".join(f'<option{" selected" if (d["pag_tipo"] or "OP") == t else ""}>{t}</option>' for t in ("OP", "Cheque", "Pix", "TED", "Débito", "Cartão", "Boleto"))}</select></label>
        <label>Nº Ch/OP (como sai no extrato)<input name="pag_numero" value="{e(d['pag_numero'])}"></label>
        <label>Data do pagamento<input type="date" name="pag_data" value="{e(d['pag_data'])}"></label></div>
        <details style="margin-top:10px;" {"open" if rateio else ""}><summary style="cursor:pointer; font-size:13px;">Pago com mais de uma conta? (composição de valores — manual 3.3)</summary>
          <p style="font-size:12.5px; margin:6px 0 0;">Informe só o que a(s) OUTRA(S) conta(s) pagou(aram); o resto fica na conta principal. A nota entra nas duas prestações.</p>{rat_html}</details></div>
      <div class="pc-card"><h3>⚖️ Pesquisa de preço (3 orçamentos)</h3>
        <p style="font-size:12.5px; margin:0 0 6px; color:var(--text-muted);">Proponente A = o fornecedor escolhido (o desta nota). A data da consolidação é a da escolha do fornecedor pelo Conselho, ANTES da compra (manual 9.3).</p>
        <div class="pc-grid">
        <label>Data da consolidação<input type="date" name="consol_data" value="{e(d['consol_data'])}"></label>
        <label>Valor do Proponente A (R$)<input name="prop_a_valor" value="{_pc_moeda(d['prop_a_valor'], '') if d['prop_a_valor'] is not None else ''}" placeholder="= total da nota" inputmode="decimal"></label>
        <label>Proponente B — razão social<input name="prop_b_nome" value="{e(d['prop_b_nome'])}"></label>
        <label>Proponente B — CNPJ<input name="prop_b_cnpj" value="{e(_pc_fmt_cnpj(d['prop_b_cnpj']))}"></label>
        <label>Proponente B — valor (R$)<input name="prop_b_valor" value="{_pc_moeda(d['prop_b_valor'], '')}" inputmode="decimal"></label>
        <label>Proponente C — razão social<input name="prop_c_nome" value="{e(d['prop_c_nome'])}"></label>
        <label>Proponente C — CNPJ<input name="prop_c_cnpj" value="{e(_pc_fmt_cnpj(d['prop_c_cnpj']))}"></label>
        <label>Proponente C — valor (R$)<input name="prop_c_valor" value="{_pc_moeda(d['prop_c_valor'], '')}" inputmode="decimal"></label>
        <label style="grid-column:1/-1;">Observações<textarea name="obs" rows="2">{html.escape(d['obs'] or '')}</textarea></label></div></div>
      <div style="position:sticky; bottom:0; background:var(--bg); padding:10px 0; border-top:1px solid var(--border); z-index:5;">
        <button class="btn btn-primary">💾 Salvar despesa</button>
        <button class="btn" style="color:var(--red); float:right;" formaction="/prestacao-contas/despesas/{did}/excluir" onclick="return confirm('Excluir esta despesa e todos os arquivos dela?');">🗑️ Excluir despesa</button></div>
      </form>
      <div class="pc-card" style="margin-top:14px;"><h3>🏛️ Certidões do fornecedor</h3>
        <p style="font-size:12.5px; margin:0 0 8px; color:var(--text-muted);">Os sites do governo pedem um código de verificação (captcha), por isso não dá para baixar sozinho:
        clique em <strong>Abrir site</strong> (o CNPJ já vai copiado — é só colar), baixe o PDF e envie aqui embaixo.</p>{cert_html}</div>
      <div class="pc-card"><h3>📎 Documentos desta despesa (na ordem do PDF final)</h3>{slots}
        <p style="font-size:12px; color:var(--text-muted); margin:8px 0 0;">Ordem do PDF da despesa ({rot_num}): nota (frente e verso assinada) → comprovante → consolidação → orçamentos A, B, C (ou justificativa) → certidões.
        Se a nota assinada ainda não foi digitalizada, o PDF usa a DANFE original (e fica a pendência).</p></div>
      {_PC_JS}"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/despesas/{did}")
async def pc_despesa_salvar(request: Request, did: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    form = await request.form()
    conn = _pc_db()
    d = conn.execute("SELECT * FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    if not d:
        conn.close()
        return RedirectResponse("/prestacao-contas/despesas", status_code=303)
    g = lambda k: " ".join(str(form.get(k) or "").split())
    conta = g("conta_id")
    ordem = g("ordem")
    pa = g("prop_a_valor")
    conn.execute("""UPDATE pc_despesa SET conta_id = ?, doc_tipo = ?, doc_numero = ?, doc_data = ?, fornecedor_nome = ?, fornecedor_cnpj = ?, chave = ?,
                    especificacao = ?, ordem = ?, valor_total = ?, desconto = ?, pag_tipo = ?, pag_numero = ?, pag_data = ?, consol_data = ?,
                    prop_a_valor = ?, prop_b_nome = ?, prop_b_cnpj = ?, prop_b_valor = ?, prop_c_nome = ?, prop_c_cnpj = ?, prop_c_valor = ?, obs = ?,
                    atualizado_em = CURRENT_TIMESTAMP WHERE id = ?""",
                 (int(conta) if conta.isdigit() else None, g("doc_tipo")[:20] or "NF", g("doc_numero")[:30], _pc_data_iso(g("doc_data")),
                  g("fornecedor_nome")[:150].upper(), _pc_fmt_cnpj(g("fornecedor_cnpj")), _pc_dig(g("chave"))[:44] or None, g("especificacao")[:200],
                  int(ordem) if ordem.isdigit() else None, _pc_num(g("valor_total")), _pc_num(g("desconto")), g("pag_tipo")[:20], g("pag_numero")[:40],
                  _pc_data_iso(g("pag_data")), _pc_data_iso(g("consol_data")), _pc_num(pa) if pa else None, g("prop_b_nome")[:150].upper(),
                  _pc_fmt_cnpj(g("prop_b_cnpj")), _pc_num(g("prop_b_valor")) if g("prop_b_valor") else None, g("prop_c_nome")[:150].upper(),
                  _pc_fmt_cnpj(g("prop_c_cnpj")), _pc_num(g("prop_c_valor")) if g("prop_c_valor") else None, str(form.get("obs") or "")[:2000], did))
    # itens
    ids, descs, qtds = form.getlist("item_id"), form.getlist("item_descricao"), form.getlist("item_qtd")
    vus, vts, nats = form.getlist("item_vunit"), form.getlist("item_vtotal"), form.getlist("item_natureza")
    excluir = set(form.getlist("item_excluir"))
    existentes = {str(r["id"]) for r in _pc_itens(conn, did)}
    vistos = set()
    for n in range(len(descs)):
        iid = ids[n] if n < len(ids) else ""
        desc = " ".join(str(descs[n] or "").split())[:200]
        q = _pc_num(qtds[n] if n < len(qtds) else 1) or 1
        vu = _pc_num(vus[n] if n < len(vus) else 0)
        vt = _pc_num(vts[n] if n < len(vts) else 0) or round(q * vu, 2)
        if not vu and vt:
            vu = round(vt / q, 4)
        nat = "K" if (nats[n] if n < len(nats) else "C") == "K" else "C"
        if iid and iid in excluir:
            continue
        if not desc and not vt:
            continue
        if iid in existentes:
            conn.execute("UPDATE pc_item SET descricao = ?, qtd = ?, vunit = ?, vtotal = ?, natureza = ?, ordem = ? WHERE id = ?", (desc, q, vu, vt, nat, n + 1, int(iid)))
            vistos.add(iid)
        else:
            conn.execute("INSERT INTO pc_item (despesa_id, ordem, descricao, qtd, vunit, vtotal, natureza) VALUES (?, ?, ?, ?, ?, ?, ?)", (did, n + 1, desc, q, vu, vt, nat))
    for iid in existentes - vistos:
        conn.execute("DELETE FROM pc_item WHERE id = ?", (int(iid),))
    # composição
    conn.execute("DELETE FROM pc_rateio WHERE despesa_id = ?", (did,))
    for cid, vc, vk in zip(form.getlist("rat_conta"), form.getlist("rat_c"), form.getlist("rat_k")):
        if str(cid).isdigit() and (_pc_num(vc) or _pc_num(vk)) and str(cid) != conta:
            conn.execute("INSERT INTO pc_rateio (despesa_id, conta_id, valor_c, valor_k) VALUES (?, ?, ?, ?)", (did, int(cid), _pc_num(vc), _pc_num(vk)))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/despesas/{did}", "Despesa salva.")


@router.post("/prestacao-contas/despesas/{did}/excluir")
def pc_despesa_excluir(request: Request, did: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    d = conn.execute("SELECT exercicio FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    ano = d["exercicio"] if d else date.today().year
    for a in conn.execute("SELECT caminho FROM pc_arquivo WHERE despesa_id = ?", (did,)).fetchall():
        try:
            os.remove(a["caminho"])
        except OSError:
            pass
    conn.execute("DELETE FROM pc_arquivo WHERE despesa_id = ?", (did,))
    conn.execute("DELETE FROM pc_item WHERE despesa_id = ?", (did,))
    conn.execute("DELETE FROM pc_rateio WHERE despesa_id = ?", (did,))
    conn.execute("DELETE FROM pc_despesa WHERE id = ?", (did,))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/despesas?ano={ano}", "Despesa excluída.")


@router.post("/prestacao-contas/despesas/{did}/arquivo")
async def pc_despesa_arquivo(request: Request, did: int, slot: str = Form(...), arquivo: UploadFile = File(...)):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    slots = dict(PC_SLOTS_DESPESA)
    if slot not in slots:
        return _pc_redir(f"/prestacao-contas/despesas/{did}", erro="Tipo de documento inválido.")
    conn = _pc_db()
    d = conn.execute("SELECT exercicio FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    if not d:
        conn.close()
        return RedirectResponse("/prestacao-contas/despesas", status_code=303)
    dados = await arquivo.read()
    caminho, pags, erro = _pc_salvar_upload(dados, arquivo.filename, os.path.join(PC_DIR, str(d["exercicio"]), "despesas", str(did)))
    if erro:
        conn.close()
        return _pc_redir(f"/prestacao-contas/despesas/{did}", erro=erro)
    rot = arquivo.filename
    if slot == "nf":
        rot = "Nota fiscal assinada (frente e verso)"
    conn.execute("INSERT INTO pc_arquivo (exercicio, despesa_id, slot, rotulo, nome_original, caminho, paginas, tamanho, enviado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                 (d["exercicio"], did, slot, rot, arquivo.filename, caminho, pags, len(dados), prof["id"]))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/despesas/{did}", f"Arquivo enviado ({pags} pág.).")


@router.get("/prestacao-contas/arquivo/{aid}")
def pc_arquivo_ver(request: Request, aid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    a = conn.execute("SELECT * FROM pc_arquivo WHERE id = ?", (aid,)).fetchone()
    conn.close()
    if not a or not os.path.exists(a["caminho"] or ""):
        return HTMLResponse("Arquivo não encontrado.", status_code=404)
    return FileResponse(a["caminho"], media_type="application/pdf", headers={"Content-Disposition": f'inline; filename="arquivo_{aid}.pdf"'})


@router.post("/prestacao-contas/arquivo/{aid}/excluir")
def pc_arquivo_excluir(request: Request, aid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    a = conn.execute("SELECT * FROM pc_arquivo WHERE id = ?", (aid,)).fetchone()
    volta = "/prestacao-contas"
    if a:
        volta = f"/prestacao-contas/despesas/{a['despesa_id']}" if a["despesa_id"] else f"/prestacao-contas/documentos?ano={a['exercicio']}&grupo={a['grupo']}"
        try:
            os.remove(a["caminho"])
        except OSError:
            pass
        conn.execute("DELETE FROM pc_arquivo WHERE id = ?", (aid,))
        conn.commit()
    conn.close()
    return _pc_redir(volta, "Arquivo removido.")


# ---------- certidões ----------
@router.post("/prestacao-contas/certidoes")
async def pc_certidoes_enviar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    form = await request.form()
    volta = request.query_params.get("volta") or ""
    url = f"/prestacao-contas/despesas/{volta}" if volta.isdigit() else "/prestacao-contas"
    cnpj_esp = _pc_dig(form.get("cnpj"))
    conn = _pc_db()
    ok, problemas = [], []
    for a in [x for x in form.getlist("arquivos") if hasattr(x, "read")]:
        dados = await a.read()
        caminho, pags, erro = _pc_salvar_upload(dados, a.filename, os.path.join(PC_DIR, "certidoes"))
        if erro:
            problemas.append(f"{a.filename}: {erro}")
            continue
        t1, t2, _ = _pc_pdf_texto(caminho)
        info = _pc_parse_certidao(t1 or t2)
        if not info["tipo"]:
            os.remove(caminho)
            problemas.append(f"{a.filename}: não reconheci a certidão (é o PDF baixado do site, com texto? Foto/digitalização não dá para ler).")
            continue
        cn = info["cnpj"] or cnpj_esp
        if cnpj_esp and cn:
            mesmo = cn[:8] == cnpj_esp[:8] if info["tipo"] in ("cnd", "cndt") else cn == cnpj_esp
            if not mesmo:
                os.remove(caminho)
                problemas.append(f"{a.filename}: é do CNPJ {_pc_fmt_cnpj(cn)}, não do fornecedor {_pc_fmt_cnpj(cnpj_esp)}.")
                continue
        conn.execute("""INSERT INTO pc_certidao (cnpj, tipo, numero, emissao, validade_ini, validade_fim, situacao, resultado, nome_original, caminho, paginas, texto, enviado_por)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                     (cn, info["tipo"], info["numero"], info["emissao"] or None, info["validade_ini"] or None, info["validade_fim"] or None,
                      info["situacao"], info["resultado"], a.filename, caminho, pags, (t1 or t2)[:20000], prof["id"]))
        ok.append(f'{PC_CERTIDOES[info["tipo"]]["curto"]} ({info["situacao"] or "?"}{", até " + _pc_br(info["validade_fim"]) if info["validade_fim"] else ""})')
    conn.commit()
    conn.close()
    return _pc_redir(url, ("Certidões recebidas: " + "; ".join(ok)) if ok else "", " · ".join(problemas))


@router.get("/prestacao-contas/certidao/{cid}/ver")
def pc_certidao_ver(request: Request, cid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    c = conn.execute("SELECT * FROM pc_certidao WHERE id = ?", (cid,)).fetchone()
    conn.close()
    if not c or not os.path.exists(c["caminho"] or ""):
        return HTMLResponse("Certidão não encontrada.", status_code=404)
    return FileResponse(c["caminho"], media_type="application/pdf", headers={"Content-Disposition": f'inline; filename="{c["tipo"]}_{c["cnpj"]}.pdf"'})


# ---------- documentos impressos de cada despesa ----------
def _pc_despesa_ctx(conn, did):
    d = conn.execute("SELECT * FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    if not d:
        return None
    d = dict(d)
    contas = {c["id"]: c for c in _pc_contas(conn, d["exercicio"])}
    d["partes"] = _pc_partes(conn, d)
    d["itens"] = _pc_itens(conn, did)
    d["contas"] = contas
    return d


@router.get("/prestacao-contas/despesas/{did}/carimbo", response_class=HTMLResponse)
def pc_doc_carimbo(request: Request, did: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    d = _pc_despesa_ctx(conn, did)
    cfg = _pc_config(conn)
    conn.close()
    if not d:
        return HTMLResponse("Despesa não encontrada.", status_code=404)
    e = html.escape
    ident = []
    for cid, vc, vk in d["partes"]:
        c = d["contas"].get(cid)
        if c:
            ident.append((c["carimbo"] or _pc_carimbo_padrao(c["grupo"], c["programa"] or "", d["exercicio"]), vc + vk, _pc_nome_conta(c)))
    if not ident:
        ident = [(f"FNDE/PDDE/{d['exercicio']}", float(d["valor_total"] or 0), "PDDE")]
    comp = ""
    if len(ident) > 1:
        comp = "<div style='font-size:15px; margin-top:6mm;'>" + "Pago " + " e ".join(f"R$ {_pc_moeda(v)} com {e(n)} {d['exercicio']}" for _, v, n in ident) + ".</div>"
    linhas_at = ""
    for n in (1, 2):
        linhas_at += (f'<div style="margin:7mm 0; font-size:14px;">{n}. Nome: <strong>{e(cfg.get(f"atesto{n}_nome") or "_" * 40)}</strong> | Função: <strong>{e(cfg.get(f"atesto{n}_funcao") or "_" * 18)}</strong>'
                      f' | Matrícula: <strong>{e(cfg.get(f"atesto{n}_matricula") or "_" * 12)}</strong><br><br>Assinatura: ______________________________________</div>')
    corpo = f"""<div class="pg"><div style="border:3px solid #000; padding:8mm; text-align:center; margin-bottom:12mm;">
        {"".join(f'<div style="font-size:24px; font-weight:700; letter-spacing:1px;">{e(t)}</div>' for t, _, _ in ident)}{comp}</div>
      <div style="border:2px solid #000; padding:8mm;"><div style="font-size:18px; font-weight:700; text-align:center; margin-bottom:6mm;">ATESTO DE RECEBIMENTO</div>
        <div style="font-size:14px;">Atesto o recebimento do material/serviço conforme descrito neste documento, em ____/____/________.</div>
        {linhas_at}</div>
      <div style="font-size:11px; color:#555; margin-top:8mm;">{e(d['doc_tipo'] or 'NF')} nº {e(d['doc_numero'] or '')} — {e(d['fornecedor_nome'] or '')} — R$ {_pc_moeda(d['valor_total'])}
      · Imprima no VERSO da nota (ou recorte e cole), assine e digitalize frente e verso (manual 3.1 e 3.2).</div></div>"""
    return _pc_pagina_doc("Identificação e atesto", corpo)


@router.get("/prestacao-contas/despesas/{did}/consolidacao", response_class=HTMLResponse)
def pc_doc_consolidacao(request: Request, did: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    d = _pc_despesa_ctx(conn, did)
    cfg = _pc_config(conn)
    conn.close()
    if not d:
        return HTMLResponse("Despesa não encontrada.", status_code=404)
    e = html.escape
    va = d["prop_a_valor"] if d["prop_a_valor"] is not None else d["valor_total"]
    desc = d["especificacao"] or "; ".join(i["descricao"] or "" for i in d["itens"][:6])
    data = _pc_extenso(d["consol_data"], True) if d["consol_data"] else "_____ DE ______________ DE ______"
    corpo = f"""<div class="pg"><div style="text-align:center; font-weight:700; font-size:15px; margin-bottom:6mm;">CONSOLIDAÇÃO DE PESQUISAS DE PREÇOS</div>
      <div class="bl"><div class="bl-t">BLOCO I - IDENTIFICAÇÃO DA UNIDADE EXECUTORA PRÓPRIA (UEx)</div>
        <table class="f"><tr><td style="width:70%;"><span class="lbl">01 - Razão Social</span><span class="v">{e(cfg['uex_nome'])}</span></td>
        <td><span class="lbl">02 - CNPJ</span><span class="v">{e(cfg['uex_cnpj'])}</span></td></tr></table></div>
      <div class="bl"><div class="bl-t">BLOCO II - IDENTIFICAÇÃO DOS PROPONENTES (Fornecedores de produtos ou prestadores de serviços)</div>
        <table class="f"><tr>{"".join(f'<td style="width:33.3%;"><span class="lbl">03 - Razão Social do Proponente ({l})</span><span class="v">{e(n or "")}</span></td>' for l, n in (("A", d["fornecedor_nome"]), ("B", d["prop_b_nome"]), ("C", d["prop_c_nome"])))}</tr>
        <tr>{"".join(f'<td><span class="lbl">04 - CNPJ do Proponente ({l})</span><span class="v">{e(_pc_fmt_cnpj(c) or "")}</span></td>' for l, c in (("A", d["fornecedor_cnpj"]), ("B", d["prop_b_cnpj"]), ("C", d["prop_c_cnpj"])))}</tr></table></div>
      <div class="bl"><div class="bl-t">BLOCO III - PROPOSTAS (R$ 1,00)</div>
        <table class="f"><tr><th style="width:14%;">05 - Comprovante</th><th>06 - Descrição dos Produtos e Serviços</th><th style="width:13%;">07 - Valor Proponente (A)</th><th style="width:13%;">08 - Valor Proponente (B)</th><th style="width:13%;">09 - Valor Proponente (C)</th></tr>
        <tr><td class="cen">{e(d['doc_tipo'] or 'NF')} {e(d['doc_numero'] or '')}</td><td>{e(desc)}</td><td class="dir">{_pc_moeda(va)}</td>
        <td class="dir">{_pc_moeda(d['prop_b_valor'], '')}</td><td class="dir">{_pc_moeda(d['prop_c_valor'], '')}</td></tr></table></div>
      <div class="bl"><div class="bl-t">BLOCO IV - AUTENTICAÇÃO</div>
        <table class="f"><tr><td style="width:30%;"><span class="lbl">10 - Local e Data</span><span class="v">{e(cfg['municipio'].upper())}, {data}</span></td>
        <td style="width:35%;"><span class="lbl">11 - Nome do Dirigente ou do Representante Legal da UEx</span><span class="v">{e((cfg['presidente_nome'] or '').upper())}</span></td>
        <td><span class="lbl">12 - Assinatura do Dirigente ou do Representante Legal da UEx</span><span class="v" style="height:14mm;"></span></td></tr></table></div></div>"""
    return _pc_pagina_doc("Consolidação de Pesquisa de Preço", corpo)


def _pc_juntar_pdf(caminhos: list):
    """Junta PDFs (na ordem) e devolve os bytes."""
    pypdf = _pc_pypdf()
    w = pypdf.PdfWriter()
    for c in caminhos:
        try:
            w.append(c)
        except Exception:
            continue
    buf = BytesIO()
    w.write(buf)
    return buf.getvalue()


def _pc_caminhos_despesa(conn, d) -> list:
    """Arquivos do 7_despesa_NNN.pdf na ordem do manual + certidões válidas na data do pagamento."""
    arqs = _pc_arquivos(conn, despesa_id=d["id"])
    out = []
    nfs = arqs.get("nf", [])
    assinadas = [a for a in nfs if (a["rotulo"] or "").startswith("Nota fiscal assinada")]
    for a in (assinadas or nfs[:1]):
        out.append(a["caminho"])
    for s in ("pagamento", "consolidacao", "orc_a", "orc_b", "orc_c", "justificativa"):
        out += [a["caminho"] for a in arqs.get(s, [])]
    for tipo in ("cnpj", "cnd", "fgts", "cndt"):
        cert, sit = _pc_certidao_para(conn, d.get("fornecedor_cnpj"), tipo, _pc_data_ref(d))
        if cert and os.path.exists(cert["caminho"] or ""):
            out.append(cert["caminho"])
    out += [a["caminho"] for a in arqs.get("tombamento", [])] + [a["caminho"] for a in arqs.get("outro", [])]
    return [c for c in out if c and os.path.exists(c)]


@router.get("/prestacao-contas/despesas/{did}/pdf")
def pc_despesa_pdf(request: Request, did: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    if not _pc_pypdf():
        return HTMLResponse(_PC_SEM_PYPDF)
    conn = _pc_db()
    d = conn.execute("SELECT * FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    if not d:
        conn.close()
        return HTMLResponse("Despesa não encontrada.", status_code=404)
    caminhos = _pc_caminhos_despesa(conn, dict(d))
    conn.close()
    if not caminhos:
        return HTMLResponse("<p style='font-family:Arial; padding:20px;'>Ainda não há arquivos nesta despesa.</p>")
    return StreamingResponse(BytesIO(_pc_juntar_pdf(caminhos)), media_type="application/pdf",
                             headers={"Content-Disposition": f'inline; filename="despesa_{did}.pdf"'})


# ---------- documentos da conta ----------
def _pc_doc_de(conn, ano, contas_sel, cfg, titulo_prog) -> str:
    e = html.escape
    t = _pc_totais_conta(conn, ano, contas_sel)
    linhas = t["linhas"]
    paginas = [linhas[i:i + 15] for i in range(0, len(linhas), 15)] or [[]]
    out = ""
    n = 0
    for pag in paginas:
        corpo_itens = ""
        for l in pag:
            n += 1
            d = l["despesa"]
            corpo_itens += (f'<tr><td class="cen">{n}</td><td>{e(d["fornecedor_nome"] or "")}</td><td class="cen">{e(_pc_fmt_cnpj(d["fornecedor_cnpj"]))}</td>'
                            f'<td>{e(d["especificacao"] or "")}</td><td class="cen">FNDE</td><td class="cen">{l["natureza"]}</td><td class="cen">{e(d["doc_tipo"] or "NF")}</td>'
                            f'<td class="cen">{e(d["doc_numero"] or "")}</td><td class="cen">{_pc_br(d["doc_data"])}</td><td class="cen">{e(d["pag_numero"] or "-")}</td>'
                            f'<td class="cen">{_pc_br(d["pag_data"])}</td><td class="dir">{_pc_moeda(l["valor"])}</td></tr>')
        for _ in range(15 - len(pag)):
            corpo_itens += "<tr>" + "<td>&nbsp;</td>" * 12 + "</tr>"
        v = lambda k: _pc_moeda(t[k])
        out += f"""<div class="pg paisagem">{_pc_cab_fnde("DEMONSTRATIVO DA EXECUÇÃO DA RECEITA E DA DESPESA E DE PAGAMENTOS EFETUADOS")}
          <div class="bl"><div class="bl-t">BLOCO 1 - IDENTIFICAÇÃO</div><table class="f">
            <tr><td colspan="3"><span class="lbl">01 - Programa / Ação</span><span class="v">{e(titulo_prog)}</span></td><td><span class="lbl">02 - Exercício</span><span class="v">{ano}</span></td></tr>
            <tr><td colspan="3"><span class="lbl">03 - Nome</span><span class="v">{e(cfg['uex_nome'])}</span></td><td><span class="lbl">04 - Número do CNPJ</span><span class="v">{e(cfg['uex_cnpj'])}</span></td></tr>
            <tr><td colspan="2"><span class="lbl">05 - Endereço</span><span class="v">{e(cfg['endereco'])}</span></td><td><span class="lbl">06 - Município</span><span class="v">{e(cfg['municipio'])}</span></td><td><span class="lbl">07 - UF</span><span class="v">{e(cfg['uf_extenso'])}</span></td></tr></table></div>
          <div class="bl"><div class="bl-t">BLOCO 2 - SÍNTESE DA EXECUÇÃO DA RECEITA E DA DESPESA</div><table class="f">
            <tr><th colspan="2">08 - Saldo Reprogramado do Exercício Anterior</th><th colspan="2">09 - Valor Creditado pelo FNDE no Exercício</th><th colspan="2">10 - Recursos Próprios</th><th colspan="2">11 - Rendimento da Aplicação Financeira</th><th colspan="2">12 - Devolução de Recursos ao FNDE</th></tr>
            <tr>{"<th>Custeio</th><th>Capital</th>" * 5}</tr>
            <tr class="dir"><td>{v('saldo_ant_c')}</td><td>{v('saldo_ant_k')}</td><td>{v('credito_c')}</td><td>{v('credito_k')}</td><td>{v('proprios_c')}</td><td>{v('proprios_k')}</td><td>{v('rend_c')}</td><td>{v('rend_k')}</td><td>{v('devol_c')}</td><td>{v('devol_k')}</td></tr>
            <tr><th colspan="2">13 - Valor Total da Receita</th><th colspan="2">14 - Valor da Despesa</th><th colspan="2">15 - Saldo a Reprogramar</th><th colspan="2">16 - Saldo Devolvido</th><th>17 - Período de Execução</th><th>18 - Nº de Escolas Atendidas</th></tr>
            <tr>{"<th>Custeio</th><th>Capital</th>" * 4}<th></th><th></th></tr>
            <tr class="dir"><td>{v('receita_c')}</td><td>{v('receita_k')}</td><td>{v('desp_c')}</td><td>{v('desp_k')}</td><td>{v('reprog_c')}</td><td>{v('reprog_k')}</td><td>{v('saldo_devolvido_c')}</td><td>{v('saldo_devolvido_k')}</td>
            <td class="cen">01/01/{ano} a 31/12/{ano}</td><td class="cen">1</td></tr>
            <tr><td colspan="2" class="cen">{_pc_moeda(t['receita_c'] + t['receita_k'])}</td><td colspan="2" class="cen">{_pc_moeda(t['desp_c'] + t['desp_k'])}</td><td colspan="6"></td></tr></table></div>
          <div class="bl"><div class="bl-t">BLOCO 3 - IDENTIFICAÇÃO</div><table class="f">
            <tr><th rowspan="2" style="width:4%;">19 - Item</th><th rowspan="2" style="width:19%;">20 - Nome do Favorecido</th><th rowspan="2" style="width:11%;">21 - CNPJ ou CPF</th><th rowspan="2">22 - Especificações dos Bens / Serviços</th>
              <th rowspan="2" style="width:5%;">23 - Origem</th><th rowspan="2" style="width:6%;">24 - Natureza da Despesa</th><th colspan="3">25 - Documento</th><th colspan="2">26 - Pagamento</th><th rowspan="2" style="width:8%;">27 - Valor da Despesa</th></tr>
            <tr><th style="width:4%;">Tipo</th><th style="width:6%;">Nº</th><th style="width:7%;">Data</th><th style="width:7%;">Nº Ch/OP</th><th style="width:7%;">Data</th></tr>
            {corpo_itens}
            <tr><td></td><td><strong>TOTAL</strong></td><td colspan="9"></td><td class="dir"><strong>{_pc_moeda(sum(l['valor'] for l in pag))}</strong></td></tr></table></div>
          <div class="bl"><div class="bl-t">BLOCO 4 - IDENTIFICAÇÃO</div><table class="f"><tr>
            <td style="width:35%; height:11mm; vertical-align:bottom;">{e(cfg['municipio'])}, 31 de dezembro de {ano}.</td>
            <td style="vertical-align:bottom;" class="cen"><strong>{e((cfg['presidente_nome'] or '').upper())}</strong><br><span class="lbl">Presidente do CCE</span></td>
            <td style="width:30%; vertical-align:bottom;" class="cen"><span class="lbl">Assinatura</span></td></tr></table></div></div>"""
    return out


def _pc_bens(conn, ano, grupo) -> list:
    """Itens de capital (K) das despesas do grupo, para RB e TD."""
    out = []
    contas = {c["id"]: c for c in _pc_contas(conn, ano, grupo)}
    for d in _pc_despesas(conn, ano, grupo):
        if not any(p[0] in contas and p[2] > 0 for p in d["partes"]):
            continue
        for i in _pc_itens(conn, d["id"]):
            if i["natureza"] == "K":
                out.append({"despesa": d, "item": i})
    return out


def _pc_desconto_bens(conn, ano, grupo, bens=None) -> float:
    """Desconto da nota que caiu nos itens de capital (linha DESCONTO da Relação de Bens e do Termo de Doação),
    para o total bater com o capital do Demonstrativo."""
    bens = bens if bens is not None else _pc_bens(conn, ano, grupo)
    contas = {c["id"] for c in _pc_contas(conn, ano, grupo)}
    bruto = sum(b["item"]["vtotal"] or 0 for b in bens)
    pago = 0.0
    vistos = set()
    for b in bens:
        d = b["despesa"]
        if d["id"] in vistos:
            continue
        vistos.add(d["id"])
        pago += sum(p[2] for p in d["partes"] if p[0] in contas)
    return round(max(bruto - pago, 0), 2)


def _pc_programa_titulo(grupo, contas_sel) -> str:
    if grupo == "basico" and all(not c["programa"] for c in contas_sel):
        return "PROGRAMA DINHEIRO DIRETO NA ESCOLA - PDDE"
    progs = ", ".join(c["programa"] for c in contas_sel if c["programa"])
    base = {"basico": "PDDE", "qualidade": "PDDE QUALIDADE", "equidade": "PDDE EQUIDADE"}[grupo]
    return f"{base} - {progs.upper()}" if progs else f"PROGRAMA DINHEIRO DIRETO NA ESCOLA - {base}"


@router.get("/prestacao-contas/doc/{tipo}", response_class=HTMLResponse)
def pc_doc(request: Request, tipo: str):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or "basico"
    if grupo not in PC_GRUPOS:
        grupo = "basico"
    conn = _pc_db()
    cfg = _pc_config(conn)
    contas = _pc_contas(conn, ano, grupo)
    e = html.escape
    data31 = f"{cfg['municipio']}, 31 de dezembro de {ano}."
    if tipo == "ca":
        corpo = f"""<div class="pg">{_pc_cab_cce(cfg)}<div class="txt" style="margin-top:10mm;"><p>Ao Exmo Sr. Prefeito Municipal</p>
          <p style="text-indent:15mm;">Cumpre-nos apresentar a V.Exa. a necessária prestação de contas relativa aos recursos financeiros repassados pelo FUNDO NACIONAL DE DESENVOLVIMENTO DA EDUCAÇÃO/FNDE,
          através do Programa DINHEIRO DIRETO NA ESCOLA – PDDE/{e(PC_GRUPOS[grupo].replace("PDDE ", "").upper()) if grupo != "basico" else ""} anexando para tanto, todos os comprovantes das receitas e despesas, neste período.</p>
          <p style="margin-top:14mm;">{e(data31)}</p></div>
          <div class="ass" style="margin-top:22mm;">Presidente do CCE/APP<br><br><br><div class="l"></div><strong>{e(cfg['presidente_nome'])}</strong><br>CPF: {e(cfg['presidente_cpf'])}</div></div>"""
        titulo = "Carta de Apresentação"
    elif tipo == "pa":
        membros = [l.split(";") for l in (cfg["conselho_fiscal"] or "").splitlines() if l.strip()]
        linhas = "".join(f'<tr><td class="cen">{n:02d}</td><td style="height:11mm;">{e(m[0].strip())}</td><td class="cen">{e(m[1].strip() if len(m) > 1 else "")}</td><td></td></tr>'
                         for n, m in enumerate(membros, 1)) or '<tr><td colspan="4" class="cen" style="height:11mm;">(cadastre o Conselho Fiscal em Dados da UEx)</td></tr>'
        corpo = f"""<div class="pg">{_pc_cab_cce(cfg)}<div style="text-align:center; font-weight:700; font-size:18px; margin:6mm 0 8mm;">PARECER</div>
          <div class="txt"><p style="text-indent:15mm;">O Conselho Comunitário Escolar da {e(_pc_titulo(cfg['escola_nome']))} em reunião realizada na respectiva Unidade Educacional analisou toda a documentação relativa aos recursos financeiros repassados pelo Fundo Nacional de Desenvolvimento da Educação, através do Programa Dinheiro Direto na Escola/PDDE/{e(PC_GRUPOS[grupo].replace("PDDE ", "")) if grupo != "basico" else ""}, e como não encontrou nenhuma irregularidade decidiu pela aprovação da presente prestação de contas.</p>
          <p style="margin-top:10mm;">{e(data31)}</p></div>
          <div style="font-weight:700; margin:10mm 0 3mm;">Conselho Fiscal Membros Efetivos</div>
          <table class="f" style="font-size:12px;"><tr><th style="width:8%;"></th><th>NOME COMPLETO</th><th style="width:22%;">CPF</th><th style="width:30%;">ASSINATURA</th></tr>{linhas}</table></div>"""
        titulo = "Parecer do Conselho Fiscal"
    elif tipo == "rol":
        r = conn.execute("SELECT * FROM pc_rol WHERE exercicio = ? AND grupo = ?", (ano, grupo)).fetchone()
        esp = (r["especificacao"] if r else "") or ""
        raz = (r["razoes"] if r else "") or ""
        ld = (r["local_data"] if r else "") or f"{cfg['municipio']}, ____/____/{ano}"
        corpo = f"""<div class="pg">{_pc_cab_fnde("ROL DE MATERIAIS, BENS E/OU SERVIÇOS PRIORITÁRIOS")}
          <div class="bl"><div class="bl-t">BLOCO 1 - IDENTIFICAÇÃO DA ESCOLA</div><table class="f">
            <tr><td style="width:22%;"><span class="lbl">01 - Código Censo</span><span class="v">{e(cfg['codigo_censo'])}</span></td><td colspan="2"><span class="lbl">02 - Nome</span><span class="v">{e(cfg['escola_nome'])}</span></td></tr>
            <tr><td><span class="lbl">03 - UF</span><span class="v">{e(cfg['uf'])}</span></td><td><span class="lbl">04 - Município</span><span class="v">{e(cfg['municipio'])}</span></td><td><span class="lbl">05 - Esfera Administrativa</span><span class="v">{e(cfg['esfera'])}</span></td></tr></table></div>
          <div class="bl"><div class="bl-t">BLOCO 2 - ESPECIFICAÇÃO DOS MATERIAIS, BENS E/OU SERVIÇOS PRIORITÁRIOS ({e(PC_GRUPOS[grupo])})</div>
            <div style="min-height:85mm; padding:4mm; font-size:12px; white-space:pre-wrap; line-height:1.6;">{e(esp)}</div></div>
          <div class="bl"><div class="bl-t">BLOCO 3 - RAZÕES QUE DETERMINARAM AS PRIORIDADES</div>
            <div style="min-height:50mm; padding:4mm; font-size:12px; white-space:pre-wrap; line-height:1.6;">{e(raz)}</div></div>
          <div class="bl"><div class="bl-t">BLOCO 4 - RESPONSABILIZAÇÃO</div><table class="f"><tr>
            <td style="width:40%; height:16mm;"><span class="lbl">09 - Local e Data</span><span class="v">{e(ld)}</span></td>
            <td><span class="lbl">10 - Nome e Assinatura do(a) Diretor(a) da Escola</span><span class="v">{e(cfg['diretor_nome'] or cfg['presidente_nome'])}</span></td></tr></table></div>
          <div style="font-size:10px;">Este formulário deve ser preenchido em 2 (duas) vias: 1ª via – arquivo na Prefeitura Municipal (PM), SEDUC ou UEx; 2ª via – arquivo na escola beneficiada.</div></div>"""
        titulo = "Rol de Materiais"
    elif tipo in ("rb", "td"):
        bens = _pc_bens(conn, ano, grupo)
        desc_bens = _pc_desconto_bens(conn, ano, grupo, bens)
        if tipo == "rb":
            linhas = "".join(f'<tr><td class="cen">{e(b["despesa"]["doc_tipo"] or "NF")}</td><td class="cen">{e(b["despesa"]["doc_numero"] or "")}</td><td class="cen">{_pc_br(b["despesa"]["doc_data"])}</td>'
                             f'<td>{e(b["item"]["descricao"] or "")}</td><td class="cen">{_pc_qtd(b["item"]["qtd"])}</td><td class="dir">{_pc_moeda(b["item"]["vunit"])}</td><td class="dir">{_pc_moeda(b["item"]["vtotal"])}</td></tr>' for b in bens)
            linhas += "<tr>" + "<td>&nbsp;</td>" * 7 + "</tr>" * max(0, 11 - len(bens))
            corpo = f"""<div class="pg">{_pc_cab_fnde("RELAÇÃO DE BENS ADQUIRIDOS OU PRODUZIDOS")}
              <div class="bl"><div class="bl-t">BLOCO 1 - IDENTIFICAÇÃO</div><table class="f">
                <tr><td colspan="2"><span class="lbl">01 - Programa - Ação</span><span class="v">{e(_pc_programa_titulo(grupo, contas))}</span></td><td><span class="lbl">02 - Exercício</span><span class="v">{ano}</span></td></tr>
                <tr><td colspan="2"><span class="lbl">03 - Nome</span><span class="v">{e(cfg['uex_nome'])}</span></td><td><span class="lbl">04 - Número do CNPJ</span><span class="v">{e(cfg['uex_cnpj'])}</span></td></tr>
                <tr><td><span class="lbl">05 - Endereço</span><span class="v">{e(cfg['endereco'])}</span></td><td><span class="lbl">06 - Município</span><span class="v">{e(cfg['municipio'])}</span></td><td><span class="lbl">07 - UF</span><span class="v">{e(cfg['uf'])}</span></td></tr></table></div>
              <div class="bl"><div class="bl-t">BLOCO 2 - IDENTIFICAÇÃO DOS BENS ADQUIRIDOS OU PRODUZIDOS</div><table class="f">
                <tr><th colspan="3">08 - DOCUMENTO</th><th rowspan="2">09 - ESPECIFICAÇÃO DOS BENS</th><th rowspan="2" style="width:9%;">10 - QUANTIDADE</th><th colspan="2">11 - VALOR (R$ 1,00)</th></tr>
                <tr><th style="width:6%;">TIPO</th><th style="width:9%;">NÚMERO</th><th style="width:10%;">DATA</th><th style="width:11%;">UNITÁRIO</th><th style="width:11%;">TOTAL</th></tr>
                {linhas}<tr><td colspan="6">DESCONTO</td><td class="dir">{_pc_moeda(desc_bens) if desc_bens else ""}</td></tr>
                <tr><td colspan="6"><strong>12 - TOTAL</strong></td><td class="dir"><strong>{_pc_moeda(sum(b['item']['vtotal'] or 0 for b in bens) - desc_bens)}</strong></td></tr></table></div>
              <div class="bl"><div class="bl-t">BLOCO 3 - AUTENTICAÇÃO</div><table class="f"><tr><td style="width:35%; height:14mm; vertical-align:bottom;">{e(cfg['municipio'])}, 31 de dezembro de {ano}.</td>
                <td class="cen" style="vertical-align:bottom;"><strong>{e((cfg['presidente_nome'] or '').upper())}</strong><br><span class="lbl">Presidente do CCE / APP</span></td><td style="width:30%; vertical-align:bottom;" class="cen"><span class="lbl">Assinatura</span></td></tr></table></div></div>"""
            titulo = "Relação de Bens"
        else:
            linhas = "".join(f'<tr><td class="cen">{n}</td><td>{e(b["item"]["descricao"] or "")}</td><td class="cen">{_pc_qtd(b["item"]["qtd"])}</td><td class="cen">{e(b["despesa"]["doc_numero"] or "")}</td>'
                             f'<td class="cen">{_pc_br(b["despesa"]["doc_data"])}</td><td class="dir">{_pc_moeda(b["item"]["vunit"])}</td><td class="dir">{_pc_moeda(b["item"]["vtotal"])}</td></tr>' for n, b in enumerate(bens, 1))
            linhas += "<tr>" + "<td>&nbsp;</td>" * 7 + "</tr>" * max(0, 12 - len(bens))
            data_td = request.query_params.get("data") or ""
            data_txt = (f"{cfg['municipio']}, {_pc_extenso(_pc_data_iso(data_td))}." if _pc_data_iso(data_td) else f"{cfg['municipio']}, ____ de ______________ de {ano}.")
            corpo = f"""<div class="pg"><div style="text-align:center; font-weight:700; font-size:15px; margin-bottom:5mm;">TERMO DE DOAÇÃO</div>
              <div class="txt" style="font-size:12.5px; line-height:1.7; border:1px solid #000; padding:4mm;">Pelo presente instrumento o Conselho Comunitário Escolar da {e(_pc_titulo(cfg['escola_nome']))} faz, em conformidade com a legislação aplicável ao Programa Dinheiro Direto na Escola - PDDE e demais normas pertinentes à matéria, a doação do(s) bem(ns), conforme discriminado(s) abaixo, adquirido(s) ou produzido(s) com recursos do referido Programa, ao(à) SME/PMVR para que seja(m) tombado(s) e incorporado(s) ao seu patrimônio e destinado(s) à escola acima identificada, à qual cabe a responsabilidade pela guarda e conservação do(s) mesmo(s).</div>
              <table class="f" style="margin-top:4mm;"><tr><th rowspan="2" style="width:7%;">Nº ORD</th><th rowspan="2">DESCRIÇÃO DO BEM</th><th rowspan="2" style="width:7%;">QTDE.</th><th colspan="2">NOTA FISCAL</th><th colspan="2">VALOR</th></tr>
                <tr><th style="width:10%;">Nº</th><th style="width:11%;">DATA</th><th style="width:11%;">UNITÁRIO</th><th style="width:11%;">TOTAL</th></tr>
                {linhas}<tr><td colspan="6">DESCONTO</td><td class="dir">{_pc_moeda(desc_bens) if desc_bens else ""}</td></tr>
                <tr><td colspan="6"><strong>12 - TOTAL</strong></td><td class="dir"><strong>{_pc_moeda(sum(b['item']['vtotal'] or 0 for b in bens) - desc_bens)}</strong></td></tr></table>
              <div class="bl" style="margin-top:5mm;"><div class="bl-t">BLOCO 4 - IDENTIFICAÇÃO</div><table class="f"><tr><td style="width:35%; height:14mm; vertical-align:bottom;">{e(data_txt)}</td>
                <td class="cen" style="vertical-align:bottom;"><strong>{e((cfg['presidente_nome'] or '').upper())}{(" - CPF: " + e(cfg['presidente_cpf'])) if cfg['presidente_cpf'] else ""}</strong><br><span class="lbl">Presidente do CCE / APP</span></td>
                <td style="width:30%; vertical-align:bottom;" class="cen"><span class="lbl">Assinatura</span></td></tr></table></div>
              <div style="font-size:10px; margin-top:3mm;">A data do termo deve coincidir com a data de envio ao Patrimônio, dentro do ano de execução (manual 13.1). Para escolher a data: acrescente <code>&amp;data=dd/mm/aaaa</code> no endereço.</div></div>"""
            titulo = "Termo de Doação"
    elif tipo == "de":
        conta = request.query_params.get("conta") or ""
        sel = [c for c in contas if str(c["id"]) == conta] if conta.isdigit() else contas
        if not sel:
            conn.close()
            return HTMLResponse("<p style='font-family:Arial; padding:20px;'>Cadastre as contas deste grupo primeiro.</p>")
        corpo = _pc_doc_de(conn, ano, sel, cfg, _pc_programa_titulo(grupo, sel))
        conn.close()
        return _pc_pagina_doc("Demonstrativo de Execução", corpo, paisagem=True)
    elif tipo == "ata":
        conn.close()
        return pc_doc_ata(request)
    else:
        conn.close()
        return HTMLResponse("Documento desconhecido.", status_code=404)
    conn.close()
    return _pc_pagina_doc(titulo, corpo)


def _pc_ata_valores(conn, ano) -> dict:
    out = {}
    for g in PC_GRUPOS:
        cs = _pc_contas(conn, ano, g)
        if not cs:
            continue
        t = _pc_totais_conta(conn, ano, cs)
        espec = []
        for l in t["linhas"]:
            s = (l["despesa"]["especificacao"] or "").split("|")[-1].strip()
            if s and s not in espec:
                espec.append(s)
        t["aquis_padrao"] = "; ".join(espec)
        t["programas"] = ", ".join(c["programa"] for c in cs if c["programa"])
        out[g] = t
    return out


def pc_doc_ata(request: Request):
    ano = _pc_ano(request)
    conn = _pc_db()
    cfg = _pc_config(conn)
    ata = conn.execute("SELECT * FROM pc_ata WHERE exercicio = ?", (ano,)).fetchone()
    vals = _pc_ata_valores(conn, ano)
    conn.close()
    e = html.escape
    m = lambda v: f"R$ {_pc_moeda(v)}"
    b = lambda s: f"<strong>{e(s)}</strong>" if s else "________________"
    dt = ata["data"] if ata and ata["data"] else ""
    try:
        dd = date.fromisoformat(dt)
        dia, mes, an = str(dd.day), PC_MESES[dd.month - 1], str(dd.year)
    except (TypeError, ValueError):
        dia, mes, an = "____", "__________", "______"
    membros = [x.strip() for x in (cfg["cce_membros"] or "").splitlines() if x.strip()]
    pessoas = (f"{b(cfg['presidente_nome'])} (Presidente), {b(cfg['cce_vice'])} (Vice-presidente), {b(cfg['cce_tesoureiro'])} (Tesoureiro), "
               f"{b(cfg['cce_secretario'])} (Secretário)" + "".join(f", {b(x)} (Membro)" for x in membros))
    partes = []
    if "basico" in vals:
        v = vals["basico"]
        aq = (ata["aquis_basico"] if ata and ata["aquis_basico"] else v["aquis_padrao"])
        partes.append(f"No PDDE Básico iniciamos o ano com saldo de {m(v['saldo_ant_c'])} de custeio e {m(v['saldo_ant_k'])} de capital. Foram creditados nesta conta o valor de "
                      f"{m(v['credito_c'])} de custeio e {m(v['credito_k'])} de capital. Ao longo do exercício, foram debitados desta conta os valores de {m(v['desp_c'])} de custeio e "
                      f"{m(v['desp_k'])} de capital, destinados à aquisição de: {e(aq or '________________')}. Ficando reprogramado para o próximo ano o valor de {m(v['reprog_c'])} de custeio "
                      f"e {m(v['reprog_k'])} de capital, além dos rendimentos que serão inseridos após o fechamento do extrato do fundo de investimento do mês de dezembro.")
    if "qualidade" in vals:
        v = vals["qualidade"]
        aq = (ata["aquis_qualidade"] if ata and ata["aquis_qualidade"] else v["aquis_padrao"])
        progs = (ata["programas_qualidade"] if ata and ata["programas_qualidade"] else v["programas"])
        partes.append(f"No PDDE Qualidade o saldo inicial foi de {m(v['saldo_ant_c'])} de custeio e {m(v['saldo_ant_k'])} de capital. Foram creditados nesta conta o valor de "
                      f"{m(v['credito_c'])} de custeio e {m(v['credito_k'])} de capital referente ao programa {e(progs or '________________')}, até o presente momento. Ao longo do exercício, "
                      f"foram debitados desta conta os valores de {m(v['desp_c'])} de custeio e {m(v['desp_k'])} de capital para aquisição de: {e(aq or '________________')}. Ficando reprogramado "
                      f"para o próximo ano o valor de {m(v['reprog_c'])} de custeio e {m(v['reprog_k'])} de capital, além dos rendimentos que serão inseridos após o fechamento do extrato do "
                      f"fundo de investimento do mês de dezembro.")
    if "equidade" in vals:
        v = vals["equidade"]
        aq = (ata["aquis_equidade"] if ata and ata["aquis_equidade"] else v["aquis_padrao"])
        partes.append(f"No PDDE Equidade o saldo inicial foi de {m(v['saldo_ant_c'])} de custeio e {m(v['saldo_ant_k'])} de capital. Ao longo do exercício, foram debitados desta conta os "
                      f"valores de {m(v['desp_c'])} de custeio e {m(v['desp_k'])} de capital para aquisição de: {e(aq or '________________')}. Ficando reprogramado para o próximo ano o valor de "
                      f"{m(v['reprog_c'])} de custeio e {m(v['reprog_k'])} de capital, além dos rendimentos que serão inseridos após o fechamento do extrato do fundo de investimento do mês de dezembro.")
    progs_txt = ", ".join(PC_GRUPOS[g].replace("PDDE ", "PDDE ").upper() if g != "basico" else "Programa Dinheiro Direto na Escola (PDDE)" for g in vals) or "PDDE"
    corpo = f"""<div class="pg"><div style="text-align:center; font-weight:700; font-size:15px;">ATA DE FECHAMENTO ANUAL – EXERCÍCIO DE {ano}</div>
      <div style="text-align:center; font-size:13px; margin-bottom:8mm;">Programa Dinheiro Direto na Escola - PDDE e Ações Integradas</div>
      <div class="txt" style="font-size:13px; line-height:1.85;">Aos {dia} dias do mês de {mes} do ano de {an}, às {e(ata['hora']) if ata and ata['hora'] else '_____'} horas, reuniram-se nas dependências da
      {e(_pc_titulo(cfg['escola_nome']))}, situada à {e(_pc_titulo(cfg['endereco']))}, {e(cfg['municipio'])}/{e(cfg['uf'])}, os membros do Conselho Comunitário Escolar, a saber: {pessoas},
      para apresentação da prestação de contas dos recursos do {e(progs_txt)}, referentes ao exercício de {ano}. {" ".join(partes)}
      Após análise dos documentos apresentados – incluindo demonstrativos financeiros, notas fiscais, orçamentos, consolidação da pesquisa de preços, relação de bens, termos de doação,
      comprovantes de pagamento, extratos bancários, ata do Conselho Comunitário Escolar (que aprovou as aquisições e o plano de aplicação dos recursos) e relatório fotográfico, quando aplicável –
      o Conselho Comunitário Escolar manifestou concordância com as informações e aprovou o fechamento anual da prestação de contas dos recursos do PDDE e Ações Integradas, referentes ao
      exercício de {ano}. Nada mais havendo a tratar, a presente ata foi lavrada, lida e aprovada pelos membros presentes, sendo assinada por todos para que produza os efeitos legais.</div>
      <table class="f" style="margin-top:8mm; font-size:12px;">{"".join(f'<tr><td style="width:50%; height:11mm;">{e(n)}<br><span class="lbl">{f}</span></td><td></td></tr>' for n, f in
        [(cfg['presidente_nome'], 'Presidente'), (cfg['cce_vice'], 'Vice-presidente'), (cfg['cce_tesoureiro'], 'Tesoureiro'), (cfg['cce_secretario'], 'Secretário')] + [(x, 'Membro') for x in membros])}</table></div>"""
    return _pc_pagina_doc("Ata de Fechamento Anual", corpo)


@router.post("/prestacao-contas/rol")
async def pc_rol_salvar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    g = str(form.get("grupo") or "")
    if g not in PC_GRUPOS:
        return _pc_redir(f"/prestacao-contas/documentos?ano={ano}", erro="Conta inválida.")
    conn = _pc_db()
    conn.execute("""INSERT INTO pc_rol (exercicio, grupo, especificacao, razoes, local_data) VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(exercicio, grupo) DO UPDATE SET especificacao = excluded.especificacao, razoes = excluded.razoes, local_data = excluded.local_data""",
                 (ano, g, str(form.get("especificacao") or "")[:6000], str(form.get("razoes") or "")[:4000], str(form.get("local_data") or "")[:120]))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/documentos?ano={ano}&grupo={g}", "Rol salvo.")


@router.post("/prestacao-contas/ata")
async def pc_ata_salvar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    g = str(form.get("grupo") or "basico")
    s = lambda k: str(form.get(k) or "").strip()[:3000]
    conn = _pc_db()
    conn.execute("""INSERT INTO pc_ata (exercicio, data, hora, aquis_basico, aquis_qualidade, aquis_equidade, programas_qualidade) VALUES (?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(exercicio) DO UPDATE SET data = excluded.data, hora = excluded.hora, aquis_basico = excluded.aquis_basico,
                    aquis_qualidade = excluded.aquis_qualidade, aquis_equidade = excluded.aquis_equidade, programas_qualidade = excluded.programas_qualidade""",
                 (ano, _pc_data_iso(s("data")), s("hora")[:10], s("aquis_basico"), s("aquis_qualidade"), s("aquis_equidade"), s("programas_qualidade")))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/documentos?ano={ano}&grupo={g}", "Dados da ata salvos.")


@router.get("/prestacao-contas/documentos", response_class=HTMLResponse)
def pc_documentos(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or "basico"
    if grupo not in PC_GRUPOS:
        grupo = "basico"
    conn = _pc_db()
    contas = _pc_contas(conn, ano, grupo)
    ga = _pc_arquivos(conn, exercicio=ano, grupo=grupo)
    ata_arqs = _pc_arquivos(conn, exercicio=ano, grupo="todos").get("ata", [])
    rol = conn.execute("SELECT * FROM pc_rol WHERE exercicio = ? AND grupo = ?", (ano, grupo)).fetchone()
    ata = conn.execute("SELECT * FROM pc_ata WHERE exercicio = ?", (ano,)).fetchone()
    vals = _pc_ata_valores(conn, ano)
    desps = _pc_despesas(conn, ano, grupo)
    bens = _pc_bens(conn, ano, grupo)
    n_pend = sum(1 for d in desps if any(n == "erro" for n, _ in _pc_pendencias_despesa(conn, d)))
    conn.close()
    gera = {"ca": "ca", "pa": "pa", "rol": "rol", "rb": "rb", "td": "td", "ata": "ata"}

    def slot(slot, rot, ger=None, extra=""):
        lst = ata_arqs if slot == "ata" else ga.get(slot, [])
        arqs_html = "".join(
            f'<div style="font-size:12.5px;">📎 <a href="/prestacao-contas/arquivo/{a["id"]}" target="_blank">{html.escape(a["nome_original"] or "arquivo")}</a> ({a["paginas"] or "?"} pág.) '
            f'<button class="btn pc-mini" style="color:var(--red);" form="pc-del-{a["id"]}" onclick="return confirm(\'Remover?\');">remover</button></div>' for a in lst)
        dels = "".join(f'<form id="pc-del-{a["id"]}" method="post" action="/prestacao-contas/arquivo/{a["id"]}/excluir"></form>' for a in lst)
        gbtn = f'<a class="btn pc-mini" target="_blank" href="{ger}">🖨️ Gerar para imprimir</a>' if ger else ""
        st = "✅" if lst else ("➖" if slot == "outro" else "⏳")
        return (f'<div class="pc-slot"><div class="rot">{st} <strong>{html.escape(rot)}</strong>{extra}{arqs_html}</div>{gbtn}'
                f'<form method="post" action="/prestacao-contas/documentos/arquivo?ano={ano}&grupo={grupo}" enctype="multipart/form-data"><input type="hidden" name="slot" value="{slot}">'
                f'<input type="file" name="arquivo" accept=".pdf,.jpg,.jpeg,.png" required><button class="btn pc-mini">Enviar assinado</button></form>{dels}</div>')
    base = f"/prestacao-contas/doc/{{}}?ano={ano}&grupo={grupo}"
    slots_html = slot("ca", "1_ca.pdf — Carta de Apresentação", base.format("ca"))
    slots_html += slot("pa", "2_pa.pdf — Parecer do Conselho Fiscal", base.format("pa"))
    slots_html += slot("rol", "3_rol.pdf — Rol de Materiais", base.format("rol"))
    slots_html += slot("rb", "4_rb.pdf — Relação de Bens (itens de capital)", base.format("rb"), f' <span style="font-size:12px; color:var(--text-muted);">({len(bens)} bem(ns))</span>')
    slots_html += slot("td", "5_td.pdf — Termo de Doação (pode ter mais de um: 5_td_1, 5_td_2…)", base.format("td"))
    if len(contas) > 1:
        slots_html += slot("de_cons", "6_de_consolidado.pdf — Demonstrativo consolidado", base.format("de"))
        for n, c in enumerate(contas, 1):
            slots_html += slot(f"de_{c['id']}", f"6.{n}_de_{c['sufixo'] or 'conta' + str(c['id'])}.pdf — Demonstrativo {_pc_nome_conta(c)}", base.format("de") + f"&conta={c['id']}")
    else:
        slots_html += slot("de_cons", "6_de_consolidado.pdf — Demonstrativo de Execução", base.format("de"))
    slots_html += f'<div class="pc-slot"><div class="rot">{"✅" if not n_pend else "⏳"} <strong>7_despesa_001… — {len(desps)} despesa(s)</strong>{f" <span class=pc-erro>({n_pend} com pendência)</span>" if n_pend else ""} — montadas automaticamente a partir de cada despesa</div><a class="btn pc-mini" href="/prestacao-contas/despesas?ano={ano}&grupo={grupo}">ver</a></div>'
    slots_html += slot("ext_cc", "8_ext_cc.pdf — Extrato da conta corrente (jan a 31/dez)")
    slots_html += slot("ext_fi", "9_ext_fi.pdf — Extrato do fundo de investimento (jan a 31/dez)")
    slots_html += slot("ata", "10_ata_fechamento_anual.pdf — Ata (uma só, vai em todas as contas)", f"/prestacao-contas/doc/ata?ano={ano}")
    slots_html += slot("outro", "11_…pdf — Demais documentos (cada um vira 11_nome, 12_nome…)")
    abas = "".join(f'<a href="?ano={ano}&grupo={g}" class="btn{" btn-primary" if g == grupo else ""}">{n}</a>' for g, n in PC_GRUPOS.items())
    e = lambda v: html.escape(str(v or ""), quote=True)
    aq_pad = vals.get(grupo, {}).get("aquis_padrao", "")
    itens_rol = "\n".join(sorted({(b['item']['descricao'] or '') for b in bens} | {(l['despesa']['especificacao'] or '') for l in (vals.get(grupo, {}).get('linhas') or [])}))
    content = _pc_nav(ano, "docs") + _pc_msg(request) + (_PC_SEM_PYPDF if not _pc_pypdf() else "") + f"""
      <div style="display:flex; gap:8px; flex-wrap:wrap; margin-bottom:12px;">{abas}</div>
      <div class="pc-card"><h3>📦 Pacote {html.escape(PC_GRUPOS[grupo])} {ano} — padrão do Anexo I</h3>
        <p style="font-size:13px; margin:0 0 6px;">Para cada documento: <strong>🖨️ Gerar</strong> → imprimir → <strong>assinar à caneta</strong> → digitalizar → <strong>Enviar assinado</strong>.
        As despesas (7_despesa_…) são montadas sozinhas na ordem do manual. No fim, baixe o ZIP e envie os arquivos pelo site <a href="https://pdde.smevr.com.br/home" target="_blank">pdde.smevr.com.br</a>
        (área do {html.escape(PC_GRUPOS[grupo])} — não misture contas).</p>
        {slots_html}
        <div style="margin-top:12px;"><a class="btn btn-primary" href="/prestacao-contas/zip?ano={ano}&grupo={grupo}">📦 Baixar ZIP do {html.escape(PC_GRUPOS[grupo])}</a>
        <a class="btn" href="/prestacao-contas/planilhas?ano={ano}&grupo={grupo}">📗 Planilhas .xlsx preenchidas</a></div></div>
      <form method="post" action="/prestacao-contas/rol?ano={ano}" class="pc-card"><h3>📝 Rol de Materiais — {html.escape(PC_GRUPOS[grupo])}</h3>
        <input type="hidden" name="grupo" value="{grupo}">
        <p style="font-size:12.5px; margin:0 0 6px; color:var(--text-muted);">É feito no início do ano (manual item 2). Itens do rol que não forem comprados devem ser justificados em ata.</p>
        <div class="pc-grid"><label style="grid-column:1/-1;">Bloco 2 — Especificação dos materiais, bens e/ou serviços prioritários
          <textarea name="especificacao" rows="6" id="pc-rol-esp">{html.escape(rol['especificacao'] if rol else '')}</textarea></label>
          <label style="grid-column:1/-1;">Bloco 3 — Razões que determinaram as prioridades<textarea name="razoes" rows="3">{html.escape(rol['razoes'] if rol else '')}</textarea></label>
          <label>Local e data<input name="local_data" value="{e(rol['local_data'] if rol else '')}" placeholder="Volta Redonda, 10/02/{ano}"></label></div>
        <div style="margin-top:8px; display:flex; gap:8px;"><button class="btn btn-primary pc-mini">💾 Salvar rol</button>
          <button type="button" class="btn pc-mini" onclick="document.getElementById('pc-rol-esp').value = {json.dumps(itens_rol)};">Preencher com o que foi comprado</button></div></form>
      <form method="post" action="/prestacao-contas/ata?ano={ano}" class="pc-card"><h3>🗒️ Ata de Fechamento Anual {ano} (comum às contas)</h3><input type="hidden" name="grupo" value="{grupo}">
        <div class="pc-grid"><label>Data da reunião<input type="date" name="data" value="{e(ata['data'] if ata else '')}"></label><label>Hora<input name="hora" value="{e(ata['hora'] if ata else '')}" placeholder="14h"></label>
          <label style="grid-column:1/-1;">PDDE Básico — aquisições (vazio = automático)<input name="aquis_basico" value="{e(ata['aquis_basico'] if ata else '')}" placeholder="{e(vals.get('basico', {}).get('aquis_padrao', ''))}"></label>
          <label style="grid-column:1/-1;">PDDE Qualidade — programa(s)<input name="programas_qualidade" value="{e(ata['programas_qualidade'] if ata else '')}" placeholder="{e(vals.get('qualidade', {}).get('programas', ''))}"></label>
          <label style="grid-column:1/-1;">PDDE Qualidade — aquisições (vazio = automático)<input name="aquis_qualidade" value="{e(ata['aquis_qualidade'] if ata else '')}" placeholder="{e(vals.get('qualidade', {}).get('aquis_padrao', ''))}"></label>
          <label style="grid-column:1/-1;">PDDE Equidade — aquisições (vazio = automático)<input name="aquis_equidade" value="{e(ata['aquis_equidade'] if ata else '')}" placeholder="{e(vals.get('equidade', {}).get('aquis_padrao', ''))}"></label></div>
        <div style="margin-top:8px;"><button class="btn btn-primary pc-mini">💾 Salvar dados da ata</button> <a class="btn pc-mini" target="_blank" href="/prestacao-contas/doc/ata?ano={ano}">🖨️ Ver a ata</a></div></form>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/documentos/arquivo")
async def pc_documentos_arquivo(request: Request, slot: str = Form(...), arquivo: UploadFile = File(...)):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or "basico"
    validos = {s for s, _, _ in PC_SLOTS_GRUPO} | {"de_cons"}
    if grupo not in PC_GRUPOS or not (slot in validos or re.match(r"^de_\d+$", slot)):
        return _pc_redir(f"/prestacao-contas/documentos?ano={ano}", erro="Documento inválido.")
    dados = await arquivo.read()
    caminho, pags, erro = _pc_salvar_upload(dados, arquivo.filename, os.path.join(PC_DIR, str(ano), "conta_" + grupo))
    if erro:
        return _pc_redir(f"/prestacao-contas/documentos?ano={ano}&grupo={grupo}", erro=erro)
    conn = _pc_db()
    conn.execute("INSERT INTO pc_arquivo (exercicio, grupo, slot, rotulo, nome_original, caminho, paginas, tamanho, enviado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                 (ano, "todos" if slot == "ata" else grupo, slot, arquivo.filename, arquivo.filename, caminho, pags, len(dados), prof["id"]))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/documentos?ano={ano}&grupo={grupo}", f"Enviado ({pags} pág.).")


# ---------- ZIP no padrão do Anexo I ----------
@router.get("/prestacao-contas/zip")
def pc_zip(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    if not _pc_pypdf():
        return HTMLResponse(_PC_SEM_PYPDF)
    import zipfile
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or "basico"
    if grupo not in PC_GRUPOS:
        grupo = "basico"
    conn = _pc_db()
    contas = _pc_contas(conn, ano, grupo)
    ga = _pc_arquivos(conn, exercicio=ano, grupo=grupo)
    ga["ata"] = _pc_arquivos(conn, exercicio=ano, grupo="todos").get("ata", [])
    pend = []
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        def put(nome, lst, rot):
            if not lst:
                pend.append(f"{nome}.pdf — {rot}: não enviado.")
                return
            z.writestr(nome + ".pdf", _pc_juntar_pdf([a["caminho"] for a in lst if os.path.exists(a["caminho"] or "")]))
        put("1_ca", ga.get("ca"), "Carta de Apresentação")
        put("2_pa", ga.get("pa"), "Parecer do Conselho Fiscal")
        put("3_rol", ga.get("rol"), "Rol de Materiais")
        bens = _pc_bens(conn, ano, grupo)
        if bens or ga.get("rb"):
            put("4_rb", ga.get("rb"), "Relação de Bens")
        tds = ga.get("td", [])
        if len(tds) > 1:
            for n, a in enumerate(tds, 1):
                put(f"5_td_{n}", [a], "Termo de Doação")
        elif tds or bens:
            put("5_td", tds, "Termo de Doação")
        put("6_de_consolidado", ga.get("de_cons"), "Demonstrativo consolidado")
        if len(contas) > 1:
            for n, c in enumerate(contas, 1):
                put(f"6.{n}_de_{c['sufixo'] or 'conta' + str(c['id'])}", ga.get(f"de_{c['id']}"), f"Demonstrativo {_pc_nome_conta(c)}")
        for d in _pc_despesas(conn, ano, grupo):
            nome = f"7_despesa_{d['numero']:03d}"
            erros = [t for n, t in _pc_pendencias_despesa(conn, d) if n == "erro"]
            for t in erros:
                pend.append(f"{nome}.pdf ({d['fornecedor_nome']} — {d['doc_tipo'] or 'NF'} {d['doc_numero']}): {t}")
            cam = _pc_caminhos_despesa(conn, d)
            if cam:
                z.writestr(nome + ".pdf", _pc_juntar_pdf(cam))
        put("8_ext_cc", ga.get("ext_cc"), "Extrato da conta corrente")
        put("9_ext_fi", ga.get("ext_fi"), "Extrato do fundo de investimento")
        put("10_ata_fechamento_anual", ga.get("ata"), "Ata de Fechamento Anual")
        for n, a in enumerate(ga.get("outro", []), 11):
            base = re.sub(r"[^a-z0-9]+", "_", _pc_sem_acento(os.path.splitext(a["nome_original"] or "documento")[0]).lower()).strip("_")[:40] or "documento"
            z.writestr(f"{n}_{base}.pdf", _pc_juntar_pdf([a["caminho"]]))
        z.writestr("PENDENCIAS.txt", (f"Prestação de contas {PC_GRUPOS[grupo]} {ano} — gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}\n\n"
                                      + ("\n".join(pend) if pend else "Nenhuma pendência encontrada.")).encode("utf-8"))
    conn.close()
    nome_zip = f"prestacao_contas_{grupo}_{ano}.zip"
    return StreamingResponse(BytesIO(buf.getvalue()), media_type="application/zip", headers={"Content-Disposition": f'attachment; filename="{nome_zip}"'})


# ---------- copiar para o Drive (planilhas da SME) ----------
def _pc_tsv(celulas: list) -> str:
    return "\t".join(str(c if c is not None else "").replace("\t", " ").replace("\n", " ") for c in celulas)


@router.get("/prestacao-contas/drive", response_class=HTMLResponse)
def pc_drive(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or "basico"
    if grupo not in PC_GRUPOS:
        grupo = "basico"
    conn = _pc_db()
    contas = _pc_contas(conn, ano, grupo)
    blocos = ""
    alvos = ([("Consolidado", contas)] if len(contas) > 1 else []) + [(_pc_nome_conta(c), [c]) for c in contas]
    for titulo, sel in alvos:
        t = _pc_totais_conta(conn, ano, sel)
        # Bloco 3 do DE: A | B:G | H:J | K:Q | R:S | T:U | V | W:X | Y:Z | AA:AB | AC:AD | AE:AG (33 colunas, com as mescladas em branco)
        linhas_tsv, tab = [], ""
        for n, l in enumerate(t["linhas"], 1):
            d = l["despesa"]
            cel = [n, d["fornecedor_nome"] or "", "", "", "", "", "", _pc_fmt_cnpj(d["fornecedor_cnpj"]), "", "", d["especificacao"] or "", "", "", "", "", "", "",
                   "FNDE", "", l["natureza"], "", d["doc_tipo"] or "NF", d["doc_numero"] or "", "", _pc_br(d["doc_data"]), "", d["pag_numero"] or "-", "",
                   _pc_br(d["pag_data"]), "", _pc_moeda(l["valor"]), "", ""]
            linhas_tsv.append(_pc_tsv(cel))
            tab += "<tr>" + "".join(f'<td class="pc-cp" title="clique para copiar">{html.escape(str(v))}</td>' for v in
                                    [n, d["fornecedor_nome"], _pc_fmt_cnpj(d["fornecedor_cnpj"]), d["especificacao"], "FNDE", l["natureza"], d["doc_tipo"] or "NF",
                                     d["doc_numero"], _pc_br(d["doc_data"]), d["pag_numero"] or "-", _pc_br(d["pag_data"]), _pc_moeda(l["valor"])]) + "</tr>"
        paginas = [linhas_tsv[i:i + 15] for i in range(0, len(linhas_tsv), 15)]
        botoes = "".join(f'<button type="button" class="btn pc-mini" onclick="pcCopiar(this)" data-txt="{html.escape(chr(10).join(p), quote=True)}">'
                         f'📋 Copiar itens {i * 15 + 1}–{i * 15 + len(p)} (colar na célula A{27 + i * 47})</button> ' for i, p in enumerate(paginas))
        b2 = [("A18", "08 Saldo reprogramado C", t["saldo_ant_c"]), ("E18", "08 Saldo reprogramado K", t["saldo_ant_k"]),
              ("H18", "09 Creditado C", t["credito_c"]), ("K18", "09 Creditado K", t["credito_k"]), ("N18", "10 Próprios C", t["proprios_c"]),
              ("R18", "10 Próprios K", t["proprios_k"]), ("U18", "11 Rendimento C", t["rend_c"]), ("X18", "11 Rendimento K", t["rend_k"]),
              ("AA18", "12 Devolução C", t["devol_c"]), ("AD18", "12 Devolução K", t["devol_k"]), ("U21", "16 Saldo devolvido C", t["saldo_devolvido_c"]),
              ("X21", "16 Saldo devolvido K", t["saldo_devolvido_k"]), ("N23", f"Saldo em 31/12/{ano}", t["saldo_extrato"])]
        formula = {"A18", "E18", "H18", "K18"}  # na planilha da SME já vêm por fórmula (ano anterior / IMPORTRANGE do PDDE Info)
        b2_html = "".join(f'<span class="pc-cp" style="display:inline-block; border:1px {"dashed" if c in formula else "solid"} var(--border); border-radius:6px; padding:3px 8px; margin:2px; font-size:12.5px;" '
                          f'title="{"já vem por fórmula na planilha da SME — só confira, não digite por cima" if c in formula else "clique para copiar"}"><span style="color:var(--text-muted);">{c} · {r}{" 🔒" if c in formula else ""}:</span> <strong>{_pc_moeda(v) if v is not None else "—"}</strong></span>' for c, r, v in b2)
        blocos += f"""<div class="pc-card"><h3>📗 Demonstrativo — {html.escape(titulo)}</h3>
          <div style="font-size:12.5px; margin-bottom:6px;"><strong>Bloco 2</strong> — os valores com 🔒 (saldo reprogramado e creditado) já vêm por fórmula na planilha da SME: <strong>só confira, não digite por cima</strong>. Os outros, digite/cole célula por célula:</div><div>{b2_html}</div>
          <div style="font-size:12.5px; margin:10px 0 6px;"><strong>Bloco 3</strong> — {len(t['linhas'])} linha(s). Clique no botão, vá na planilha do Drive, clique na célula indicada e cole (Ctrl+V).
          As colunas mescladas já vão com espaços em branco para cair no lugar certo.</div>{botoes or '<em>Sem despesas.</em>'}
          <div style="overflow-x:auto; margin-top:8px;"><table class="pc-tab"><thead><tr><th>19</th><th>20 Favorecido</th><th>21 CNPJ</th><th>22 Especificação</th><th>23</th><th>24</th><th>Tipo</th><th>Nº</th><th>Data</th><th>Ch/OP</th><th>Data</th><th>27 Valor</th></tr></thead><tbody>{tab}</tbody></table></div></div>"""
    bens = _pc_bens(conn, ano, grupo)
    desc_bens = _pc_desconto_bens(conn, ano, grupo, bens)
    conn.close()
    rb = [_pc_tsv(["NF" if (b["despesa"]["doc_tipo"] or "NF") == "NF" else b["despesa"]["doc_tipo"], b["despesa"]["doc_numero"], _pc_br(b["despesa"]["doc_data"]),
                   b["item"]["descricao"], "", _pc_qtd(b["item"]["qtd"]), _pc_moeda(b["item"]["vunit"])]) for b in bens]
    td = [_pc_tsv([n, b["item"]["descricao"], "", "", _pc_qtd(b["item"]["qtd"]), b["despesa"]["doc_numero"], _pc_br(b["despesa"]["doc_data"]), _pc_moeda(b["item"]["vunit"])])
          for n, b in enumerate(bens, 1)]
    abas = "".join(f'<a href="?ano={ano}&grupo={g}" class="btn{" btn-primary" if g == grupo else ""}">{n}</a>' for g, n in PC_GRUPOS.items())
    content = _pc_nav(ano, "drive") + f"""<div style="display:flex; gap:8px; flex-wrap:wrap; margin-bottom:12px;">{abas}</div>
      <div class="pc-card" style="font-size:13px; background:#fffbeb; border-color:#fcd34d;">⚠️ O manual (item 9.1) manda preencher as planilhas <strong>dentro do Drive</strong>, acessando pelo site
      <a href="https://pdde.smevr.com.br/home" target="_blank">pdde.smevr.com.br</a>. Aqui estão as linhas prontas para colar — <strong>não apague as fórmulas</strong> (colunas de TOTAL).
      Teste colando uma vez e confira; se a planilha estiver com outro layout, use a tabela abaixo (clique numa célula para copiar só aquele valor).</div>
      {blocos}
      <div class="pc-card"><h3>📗 Relação de Bens — {len(bens)} bem(ns)</h3>
        <button type="button" class="btn pc-mini" onclick="pcCopiar(this)" data-txt="{html.escape(chr(10).join(rb), quote=True)}">📋 Copiar linhas (colar na célula A20 — vai até a coluna G; o TOTAL é fórmula)</button>
        {f'<div style="font-size:13px; margin-top:6px;">Linha <strong>DESCONTO</strong> (célula H31): <span class="pc-cp" style="cursor:pointer;"><strong>{_pc_moeda(desc_bens)}</strong></span></div>' if desc_bens else ''}</div>
      <div class="pc-card"><h3>📗 Termo de Doação — {len(bens)} bem(ns)</h3>
        <button type="button" class="btn pc-mini" onclick="pcCopiar(this)" data-txt="{html.escape(chr(10).join(td), quote=True)}">📋 Copiar linhas (colar na célula A11 — vai até a coluna H; o TOTAL é fórmula)</button>
        {f'<div style="font-size:13px; margin-top:6px;">Linha <strong>DESCONTO</strong> (célula I28): <span class="pc-cp" style="cursor:pointer;"><strong>{_pc_moeda(desc_bens)}</strong></span></div>' if desc_bens else ''}</div>
      <script>
      function pcCopiar(b) {{ var t = b.getAttribute('data-txt'); navigator.clipboard.writeText(t).then(function() {{ var o = b.textContent; b.textContent = '✓ Copiado!'; setTimeout(function() {{ b.textContent = o; }}, 2500); }}); }}
      document.addEventListener('click', function(ev) {{ var td = ev.target.closest('.pc-cp'); if (!td) return;
        var s = td.querySelector('strong'); var t = (s ? s.textContent : td.textContent).trim(); navigator.clipboard.writeText(t);
        td.style.outline = '2px solid #16a34a'; setTimeout(function() {{ td.style.outline = ''; }}, 800); }});
      </script>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


# ---------- planilhas .xlsx preenchidas (cópia dos modelos da escola) ----------
@router.get("/prestacao-contas/planilhas", response_class=HTMLResponse)
def pc_planilhas(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or "basico"
    tipo = request.query_params.get("tipo") or ""
    if grupo not in PC_GRUPOS:
        grupo = "basico"
    conn = _pc_db()
    contas = _pc_contas(conn, ano, grupo)
    if tipo:
        caminho = os.path.join(PC_DIR, "modelos", f"{tipo if tipo in ('rb', 'td') else 'de'}.xlsx")
        if not os.path.exists(caminho):
            conn.close()
            return _pc_redir(f"/prestacao-contas/config?ano={ano}", erro="Envie antes o modelo da planilha (Dados da UEx → Modelos).")
        wb = load_workbook(caminho)
        aba = str(ano)
        if aba not in wb.sheetnames:
            conn.close()
            return _pc_redir(f"/prestacao-contas/planilhas?ano={ano}&grupo={grupo}", erro=f"O modelo não tem a aba “{aba}”.")
        ws = wb[aba]
        avisos = []
        def put(ref, v, fmt=None):
            c = ws[ref]
            if type(c).__name__ == "MergedCell":
                return
            c.value = v
            if fmt:
                c.number_format = fmt
        def dt(iso):
            try:
                return datetime.combine(date.fromisoformat(iso), datetime.min.time())
            except (TypeError, ValueError):
                return None
        if tipo.startswith("de"):
            cid = request.query_params.get("conta") or ""
            sel = [c for c in contas if str(c["id"]) == cid] if cid.isdigit() else contas
            t = _pc_totais_conta(conn, ano, sel)
            if grupo != "basico" or any(c["programa"] for c in sel):
                put("A9", _pc_programa_titulo(grupo, sel))
            for ref, k in (("A18", "saldo_ant_c"), ("E18", "saldo_ant_k"), ("H18", "credito_c"), ("K18", "credito_k"), ("N18", "proprios_c"), ("R18", "proprios_k"),
                           ("U18", "rend_c"), ("X18", "rend_k"), ("AA18", "devol_c"), ("AD18", "devol_k"), ("U21", "saldo_devolvido_c"), ("X21", "saldo_devolvido_k")):
                put(ref, round(t[k], 2))
            if t["saldo_extrato"] is not None:
                put("N23", t["saldo_extrato"])
            inicios = [27, 74, 121, 168]
            linhas = t["linhas"]
            if len(linhas) > 60:
                avisos.append(f"{len(linhas)} linhas: o modelo comporta 60 — só as 60 primeiras foram colocadas.")
            for ini in inicios:
                for r in range(ini, ini + 15):
                    for col in ("A", "B", "H", "K", "R", "T", "V", "W", "Y", "AA", "AC", "AE"):
                        put(f"{col}{r}", None)
            for n, l in enumerate(linhas[:60]):
                r = inicios[n // 15] + n % 15
                d = l["despesa"]
                put(f"A{r}", n + 1); put(f"B{r}", d["fornecedor_nome"]); put(f"H{r}", _pc_fmt_cnpj(d["fornecedor_cnpj"])); put(f"K{r}", d["especificacao"])
                put(f"R{r}", "FNDE"); put(f"T{r}", l["natureza"]); put(f"V{r}", d["doc_tipo"] or "NF")
                put(f"W{r}", int(d["doc_numero"]) if str(d["doc_numero"] or "").isdigit() else d["doc_numero"])
                put(f"Y{r}", dt(d["doc_data"]), "DD/MM/YYYY"); put(f"AA{r}", d["pag_numero"] or "-"); put(f"AC{r}", dt(d["pag_data"]), "DD/MM/YYYY")
                put(f"AE{r}", l["valor"], "#,##0.00")
            nome = f"DE_{grupo}_{ano}.xlsx"
        else:
            bens = _pc_bens(conn, ano, grupo)
            if tipo == "rb":
                ini, fim = 20, 30
                for r in range(ini, fim + 1):
                    for col in "ABCDFG":
                        put(f"{col}{r}", None)
                for n, b in enumerate(bens[:fim - ini + 1]):
                    r = ini + n
                    put(f"A{r}", "NF"); put(f"B{r}", int(b["despesa"]["doc_numero"]) if str(b["despesa"]["doc_numero"] or "").isdigit() else b["despesa"]["doc_numero"])
                    put(f"C{r}", dt(b["despesa"]["doc_data"]), "DD/MM/YYYY"); put(f"D{r}", b["item"]["descricao"]); put(f"F{r}", b["item"]["qtd"]); put(f"G{r}", b["item"]["vunit"], "#,##0.00")
                put("H31", _pc_desconto_bens(conn, ano, grupo, bens) or None, "#,##0.00")
                nome = f"RB_{grupo}_{ano}.xlsx"
            else:
                ini, fim = 11, 27
                for r in range(ini, fim + 1):
                    for col in "ABEFGH":
                        put(f"{col}{r}", None)
                for n, b in enumerate(bens[:fim - ini + 1]):
                    r = ini + n
                    put(f"A{r}", n + 1); put(f"B{r}", b["item"]["descricao"]); put(f"E{r}", b["item"]["qtd"])
                    put(f"F{r}", int(b["despesa"]["doc_numero"]) if str(b["despesa"]["doc_numero"] or "").isdigit() else b["despesa"]["doc_numero"])
                    put(f"G{r}", dt(b["despesa"]["doc_data"]), "DD/MM/YYYY"); put(f"H{r}", b["item"]["vunit"], "#,##0.00")
                put("I28", _pc_desconto_bens(conn, ano, grupo, bens) or None, "#,##0.00")
                nome = f"TD_{grupo}_{ano}.xlsx"
            if len(bens) > fim - ini + 1:
                avisos.append(f"{len(bens)} bens: o modelo tem {fim - ini + 1} linhas — os demais ficaram de fora.")
        wb.active = wb.sheetnames.index(aba)
        out = BytesIO()
        wb.save(out)
        conn.close()
        hdr = {"Content-Disposition": f'attachment; filename="{nome}"'}
        if avisos:
            hdr["X-Avisos"] = urllib.parse.quote(" ".join(avisos))
        return StreamingResponse(BytesIO(out.getvalue()), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers=hdr)
    modelos = {k: os.path.exists(os.path.join(PC_DIR, "modelos", f"{k}.xlsx")) for k in ("de", "rb", "td")}
    conn.close()
    links = ""
    if modelos["de"]:
        links += f'<a class="btn" href="?ano={ano}&grupo={grupo}&tipo=de">📗 Demonstrativo {"consolidado" if len(contas) > 1 else ""}</a> '
        if len(contas) > 1:
            links += "".join(f'<a class="btn" href="?ano={ano}&grupo={grupo}&tipo=de&conta={c["id"]}">📗 DE — {html.escape(_pc_nome_conta(c))}</a> ' for c in contas)
    if modelos["rb"]:
        links += f'<a class="btn" href="?ano={ano}&grupo={grupo}&tipo=rb">📗 Relação de Bens</a> '
    if modelos["td"]:
        links += f'<a class="btn" href="?ano={ano}&grupo={grupo}&tipo=td">📗 Termo de Doação</a> '
    faltam = [n for k, n in (("de", "Demonstrativo"), ("rb", "Relação de Bens"), ("td", "Termo de Doação")) if not modelos[k]]
    content = _pc_nav(ano, "docs") + _pc_msg(request) + f"""<div class="pc-card"><h3>📗 Planilhas preenchidas — {html.escape(PC_GRUPOS[grupo])} {ano}</h3>
      <p style="font-size:13px;">Cópia dos modelos da escola, com a aba {ano} preenchida (para arquivo). As fórmulas e as outras abas ficam como estão.</p>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">{links or "<em>Nenhum modelo enviado ainda.</em>"}</div>
      {f'<p class="pc-aviso" style="font-size:13px;">Falta enviar o modelo: {", ".join(faltam)} — em <a href="/prestacao-contas/config?ano={ano}">Dados da UEx</a>.</p>' if faltam else ""}</div>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))

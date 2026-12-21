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
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse, StreamingResponse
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
# certidões do fornecedor (Cartão CNPJ, CND Federal, CNDT — a CRF/FGTS deixou de ser exigida em 18/12/2026): os sites do governo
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
    "cndt": {"nome": "CNDT — Débitos Trabalhistas (TST)", "curto": "CNDT",
             "url": "https://cndt-certidao.tst.jus.br/gerarCertidao.faces"},
}
# A CRF do FGTS (Caixa) NÃO é mais exigida (18/12/2026): não aparece nas pendências, não entra no PDF da despesa
# e, se alguém enviar o PDF dela, o sistema avisa e descarta.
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
PC_CERT_DIAS = 30  # certidão já guardada vale para notas com pagamento até 30 dias antes/depois da emissão (pedido da escola)
PC_MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
_PC_TABELAS_OK = False


def _pc_e_gestao(prof) -> bool:
    """Administrador, gestor ou papel "gestão": entra sempre e é quem libera o acesso para outras pessoas."""
    return bool(prof and (prof.get("is_admin") or prof.get("is_gestor") or prof.get("papel") == "gestao"))


_PC_ACESSO_IDS = None  # ids das pessoas liberadas pela gestão (lido do banco uma vez e atualizado ao liberar/retirar)


def _pc_acesso_ids() -> set:
    global _PC_ACESSO_IDS
    if _PC_ACESSO_IDS is None:
        try:
            conn = _pc_db()
            _PC_ACESSO_IDS = {r[0] for r in conn.execute("SELECT professor_id FROM pc_acesso").fetchall()}
            conn.close()
        except Exception:
            return set()
    return _PC_ACESSO_IDS


def _pode_prestacao(prof) -> bool:
    """Gestão sempre; outras pessoas só se a gestão liberou (⚙️ Dados da UEx → Quem pode usar) — 21/12/2026."""
    if _pc_e_gestao(prof):
        return True
    return bool(prof and prof.get("id") and (prof.get("status") or "ativo") == "ativo" and prof["id"] in _pc_acesso_ids())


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
        conn.execute("""CREATE TABLE IF NOT EXISTS pc_fornecedor (
            cnpj TEXT PRIMARY KEY, razao_social TEXT, nome_fantasia TEXT, endereco TEXT, bairro TEXT, municipio TEXT, uf TEXT,
            cep TEXT, telefone TEXT, email TEXT, situacao TEXT, obs TEXT, origem TEXT, atualizado_em TEXT DEFAULT CURRENT_TIMESTAMP)""")
        # quem já está nas despesas (fornecedor e proponentes B/C) entra no cadastro
        for cn, nome in conn.execute("""SELECT fornecedor_cnpj, fornecedor_nome FROM pc_despesa UNION ALL SELECT prop_b_cnpj, prop_b_nome FROM pc_despesa
                                        UNION ALL SELECT prop_c_cnpj, prop_c_nome FROM pc_despesa""").fetchall():
            dg = _pc_dig(cn)
            if len(dg) in (11, 14) and (nome or "").strip():
                conn.execute("INSERT OR IGNORE INTO pc_fornecedor (cnpj, razao_social, origem) VALUES (?, ?, 'nota')", (dg, nome.strip().upper()))
        _cc = {r[1] for r in conn.execute("PRAGMA table_info(pc_conta)")}
        for c in ("data_credito", "data_proprios", "data_devol"):  # datas para o Livro Caixa (21/12/2026)
            if c not in _cc:
                conn.execute(f"ALTER TABLE pc_conta ADD COLUMN {c} TEXT")
        conn.execute("""CREATE TABLE IF NOT EXISTS pc_extrato_cc (
            id INTEGER PRIMARY KEY AUTOINCREMENT, exercicio INTEGER, grupo TEXT, mes INTEGER, conta_txt TEXT, lancs TEXT,
            caminho TEXT, nome_original TEXT, paginas INTEGER, enviado_em TEXT DEFAULT CURRENT_TIMESTAMP)""")  # extratos da conta corrente (21/12/2026)
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS pc_livro (
                id INTEGER PRIMARY KEY AUTOINCREMENT, exercicio INTEGER, nome TEXT, saldo_ant_c REAL DEFAULT 0, saldo_ant_k REAL DEFAULT 0,
                obs TEXT, criado_em TEXT DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS pc_livro_lanc (
                id INTEGER PRIMARY KEY AUTOINCREMENT, exercicio INTEGER, conta_id INTEGER, livro_id INTEGER, data TEXT,
                historico TEXT, documento TEXT, natureza TEXT DEFAULT 'C', tipo TEXT DEFAULT 'E', valor REAL DEFAULT 0,
                criado_em TEXT DEFAULT CURRENT_TIMESTAMP, criado_por INTEGER);
        """)
        if "ordem" not in {r[1] for r in conn.execute("PRAGMA table_info(pc_arquivo)")}:
            conn.execute("ALTER TABLE pc_arquivo ADD COLUMN ordem INTEGER")  # ordem dos arquivos dentro do mesmo documento (18/12/2026)
        cols = {r[1] for r in conn.execute("PRAGMA table_info(pc_despesa)")}
        for c in ("just_motivo", "just_texto", "just_data",  # justificativa de ausência de orçamentos (11/12/2026)
                  "rol_destino", "rol_motivo"):  # planejado no Rol × ata de alteração do planejamento (16/12/2026)
            if c not in cols:
                conn.execute(f"ALTER TABLE pc_despesa ADD COLUMN {c} TEXT")
        conn.execute("""CREATE TABLE IF NOT EXISTS pc_ata_alt (exercicio INTEGER PRIMARY KEY, data TEXT, hora TEXT,
            textos TEXT, abertura TEXT, presentes TEXT)""")
        conn.execute("""CREATE TABLE IF NOT EXISTS pc_extrato_fi (
            id INTEGER PRIMARY KEY AUTOINCREMENT, exercicio INTEGER, grupo TEXT, mes INTEGER, conta_txt TEXT,
            saldo_ant REAL, aplicacoes REAL, resgates REAL, bruto REAL, ir REAL, iof REAL, liquido REAL, saldo_atual REAL,
            caminho TEXT, nome_original TEXT, paginas INTEGER, enviado_em TEXT DEFAULT CURRENT_TIMESTAMP)""")  # extratos mensais do fundo (17/12/2026)
        if "presentes" not in {r[1] for r in conn.execute("PRAGMA table_info(pc_ata_alt)")}:
            conn.execute("ALTER TABLE pc_ata_alt ADD COLUMN presentes TEXT")  # quem participou da reunião (16/12/2026)
        conn.execute("""CREATE TABLE IF NOT EXISTS pc_acesso (professor_id INTEGER PRIMARY KEY, liberado_por INTEGER,
            liberado_em TEXT DEFAULT CURRENT_TIMESTAMP)""")  # pessoas liberadas pela gestão (21/12/2026)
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
                    if len(cand) > 4 and not re.search(r"DANFE|DOCUMENTO AUXILIAR|NOTA FISCAL|PRESTADOR|EMITENTE|NATUREZA|OPERACAO|VENDA DE|INSCRICAO|DESTINATARIO|REMETENTE|PROTOCOLO|CHAVE|\d{2}/\d{2}/\d{4}", _pc_sem_acento(cand).upper()):
                        d["fornecedor_nome"] = cand[:120]
                        d["nome_incerto"] = True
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
        rows = conn.execute("SELECT * FROM pc_arquivo WHERE despesa_id = ? ORDER BY COALESCE(ordem, id), id", (despesa_id,)).fetchall()
    else:
        rows = conn.execute("SELECT * FROM pc_arquivo WHERE despesa_id IS NULL AND exercicio = ? AND grupo = ? ORDER BY COALESCE(ordem, id), id",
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
    res = lambda r: "ok" if r["resultado"] == "ok" else "irregular"
    if not data_ref:
        return rows[0], res(rows[0])
    # 1) válida na data (validade oficial da certidão) — exceto o Cartão CNPJ, que não tem validade
    if tipo != "cnpj":
        for r in rows:
            ini, fim = r["validade_ini"] or r["emissao"] or "", r["validade_fim"] or ""
            if (not ini or ini <= data_ref) and (not fim or data_ref <= fim):
                return r, res(r)
    # 2) regra da escola: certidão já guardada, emitida até 30 dias antes ou depois da data → reaproveita (não sobe de novo)
    perto = [(_pc_dias(r["emissao"] or r["validade_ini"], data_ref), r) for r in rows]
    perto = sorted([x for x in perto if x[0] is not None and x[0] <= PC_CERT_DIAS], key=lambda x: x[0])
    if perto:
        return perto[0][1], res(perto[0][1])
    return rows[0], "fora_validade"


# ---------- cadastro de fornecedores (11/12/2026) ----------
PC_FORN_CAMPOS = ["razao_social", "nome_fantasia", "endereco", "bairro", "municipio", "uf", "cep", "telefone", "email", "situacao", "obs"]


def _pc_fornecedor(conn, cnpj):
    dg = _pc_dig(cnpj)
    if len(dg) not in (11, 14):
        return None
    r = conn.execute("SELECT * FROM pc_fornecedor WHERE cnpj = ?", (dg,)).fetchone()
    if not r and len(dg) == 14:  # mesma empresa, outro estabelecimento (matriz/filial): aproveita o nome
        r = conn.execute("SELECT * FROM pc_fornecedor WHERE substr(cnpj, 1, 8) = ? ORDER BY atualizado_em DESC LIMIT 1", (dg[:8],)).fetchone()
    return r


def _pc_fornecedor_salvar(conn, cnpj, origem="nota", sobrescrever=False, **campos):
    """Grava/atualiza o fornecedor. Só preenche o que veio com valor; não apaga nada que já existia.
    sobrescrever=True (Cartão CNPJ, que é a fonte oficial) troca os valores existentes."""
    dg = _pc_dig(cnpj)
    if len(dg) not in (11, 14):
        return
    vals = {k: " ".join(str(v).split())[:200] for k, v in campos.items() if k in PC_FORN_CAMPOS and v and str(v).strip()}
    if "razao_social" in vals:
        vals["razao_social"] = vals["razao_social"].upper()
    conn.execute("INSERT OR IGNORE INTO pc_fornecedor (cnpj, origem) VALUES (?, ?)", (dg, origem))
    if not vals:
        return
    if sobrescrever:
        sets = ", ".join(f"{k} = ?" for k in vals)
        conn.execute(f"UPDATE pc_fornecedor SET {sets}, origem = ?, atualizado_em = CURRENT_TIMESTAMP WHERE cnpj = ?", list(vals.values()) + [origem, dg])
    else:
        sets = ", ".join(f"{k} = COALESCE(NULLIF({k}, ''), ?)" for k in vals)
        conn.execute(f"UPDATE pc_fornecedor SET {sets}, atualizado_em = CURRENT_TIMESTAMP WHERE cnpj = ?", list(vals.values()) + [dg])


def _pc_parse_cartao_cnpj(texto: str) -> dict:
    """Dados cadastrais do Comprovante de Inscrição (Cartão CNPJ): rótulo numa linha, valor na linha seguinte."""
    linhas = [l.strip() for l in (texto or "").splitlines() if l.strip()]
    norm = [re.sub(r"\s+", " ", _pc_sem_acento(l)).upper() for l in linhas]
    rotulos = {"NOME EMPRESARIAL": "razao_social", "TITULO DO ESTABELECIMENTO (NOME DE FANTASIA)": "nome_fantasia", "LOGRADOURO": "logradouro",
               "NUMERO": "numero", "COMPLEMENTO": "complemento", "CEP": "cep", "BAIRRO/DISTRITO": "bairro", "MUNICIPIO": "municipio", "UF": "uf",
               "ENDERECO ELETRONICO": "email", "TELEFONE": "telefone"}
    todos = set(rotulos) | {"NUMERO DE INSCRICAO", "DATA DE ABERTURA", "PORTE", "SITUACAO CADASTRAL", "DATA DA SITUACAO CADASTRAL", "ENTE FEDERATIVO RESPONSAVEL (EFR)",
                            "CODIGO E DESCRICAO DA ATIVIDADE ECONOMICA PRINCIPAL", "CODIGO E DESCRICAO DA NATUREZA JURIDICA", "MOTIVO DE SITUACAO CADASTRAL"}
    out = {}
    for i, l in enumerate(norm):
        k = rotulos.get(l)
        if k and k not in out and i + 1 < len(linhas) and norm[i + 1] not in todos:
            v = linhas[i + 1].strip()
            if v and not re.fullmatch(r"\*+", v):
                out[k] = v
    end = " ".join(x for x in [out.get("logradouro"), out.get("numero"), out.get("complemento")] if x)
    d = {k: out.get(k, "") for k in ("razao_social", "nome_fantasia", "bairro", "municipio", "uf", "cep", "email", "telefone")}
    d["endereco"] = end
    return d


def _pc_tem_justificativa(d) -> bool:
    return bool((d.get("just_texto") or "").strip() or (d.get("just_motivo") or "").strip())


def _pc_dias(a: str, b: str):
    try:
        return abs((date.fromisoformat(a) - date.fromisoformat(b)).days)
    except (TypeError, ValueError):
        return None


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
    if _pc_tem_justificativa(d):
        # com justificativa escrita, os orçamentos deixam de ser cobrados: só falta enviar a justificativa assinada
        if not arqs.get("justificativa"):
            p.append(("erro", "Falta enviar a JUSTIFICATIVA assinada (clique em “🖨️ Justificativa”, imprima, assine, digitalize e envie no lugar “Justificativa”)."))
    elif n_orc < 3 and not arqs.get("justificativa"):
        p.append(("erro", f"Só {n_orc} de 3 orçamentos — anexe os que faltam ou escreva a justificativa (quadro “Não há 3 orçamentos?” na pesquisa de preço)."))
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
            p.append(("erro", f"{info['curto']}: a certidão guardada não serve para {_pc_br(data_ref)} (fora da validade e emitida há mais de {PC_CERT_DIAS} dias) — baixe uma nova."))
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
@page { size: A4; margin: 14mm 16mm; }
* { box-sizing: border-box; }
body { font-family: Arial, Helvetica, sans-serif; color: #000; margin: 0; background: #e5e7eb; font-size: 11pt; }
.pg { width: 210mm; min-height: 297mm; padding: 14mm 16mm; margin: 8mm auto; background: #fff; page-break-after: always; position: relative; box-shadow: 0 1px 6px rgba(0,0,0,.25); }
.pg.paisagem { width: 297mm; min-height: 210mm; padding: 9mm 10mm; }
.pg:last-child { page-break-after: auto; }
b, strong { font-weight: 700; }
/* cabeçalho do CCE (Carta, Parecer, Justificativa) — igual aos modelos .docx da escola */
.cab-cce { font-weight: 700; font-size: 10.5pt; line-height: 1.35; text-align: left; margin-bottom: 16mm; }
.txt { font-size: 11pt; line-height: 2.05; text-align: justify; }
.centro { text-align: center; }
.ass { text-align: center; font-size: 11pt; }
.ass .linha { border-top: 1px solid #000; width: 92mm; margin: 0 auto 1mm; }
/* tabela simples com bordas */
table.t { width: 100%; border-collapse: collapse; }
table.t td, table.t th { border: 1px solid #000; padding: 3px 5px; vertical-align: middle; }
/* formulários FNDE (Demonstrativo, Relação de Bens): estilo das planilhas */
.mec { display: flex; justify-content: space-between; align-items: flex-end; margin-bottom: 1.5mm; }
.mec .esq { display: flex; align-items: center; gap: 6mm; }
.mec .logo { font-family: Impact, 'Arial Black', Arial, sans-serif; font-weight: 900; font-size: 15pt; letter-spacing: -0.5px; white-space: nowrap; }
.mec .org { font-size: 8.5pt; line-height: 1.25; }
.mec .tit { text-align: right; font-weight: 700; font-size: 10pt; line-height: 1.3; }
.mec .tit .g { font-size: 13pt; }
.blk { font-weight: 700; font-size: 8pt; border-bottom: 1.5px solid #000; margin: 1.4mm 0 0; padding-bottom: 0.2mm; text-transform: uppercase; }
table.fn { width: 100%; border-collapse: collapse; }
table.fn td, table.fn th { border: 1px solid #000; padding: 0.5mm 1.2mm; vertical-align: top; font-size: 8pt; }
table.fn th { font-weight: 400; font-size: 6.8pt; text-align: center; vertical-align: middle; }
table.fn .l { display: block; font-size: 6.3pt; color: #111; }
table.fn .v { display: block; font-size: 8.6pt; font-weight: 700; min-height: 3.2mm; }
table.fn .n { text-align: right; font-weight: 700; font-size: 9pt; }
table.fn .c { text-align: center; }
table.fn tr.it td { font-size: 7.2pt; height: 4.1mm; line-height: 1.05; vertical-align: middle; padding-top: 0; padding-bottom: 0; }
/* Consolidação de Pesquisas de Preços (modelo com faixas azuis) */
.cons-cab { display: flex; justify-content: space-between; align-items: flex-end; margin-bottom: 3mm; }
.cons-cab .org { font-size: 8.5pt; line-height: 1.3; }
.cons-cab .tit { font-size: 15pt; white-space: nowrap; padding-left: 6mm; }
table.az { width: 100%; border-collapse: collapse; margin-bottom: 7mm; }
table.az td { border: 1px solid #000; padding: 0.8mm 2mm; font-size: 8.5pt; text-align: center; }
table.az tr.faixa td { background: #6d9eeb; color: #fff; font-size: 8.5pt; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
table.az tr.rot td { font-size: 8pt; }
table.az tr.val td { font-size: 9pt; font-weight: 400; height: 6mm; }
/* Rol de Materiais (modelo FNDE com caixas cinza) */
.rol-logo { width: 100%; display: block; margin-bottom: 4mm; }
.rol-bt { font-weight: 700; font-size: 9.5pt; margin: 2.5mm 0 0.6mm; text-transform: uppercase; }
.rol-cx { background: #e6e6e6; border: 1px solid #bbb; padding: 1.5mm; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.rol-cx .l { font-size: 7pt; display: block; }
.rol-cx .b { background: #fff; border: 1px solid #999; padding: 1mm 2mm; font-size: 9.5pt; min-height: 6mm; }
table.rol { width: 100%; border-collapse: collapse; background: #fff; }
table.rol td { border: 1px solid #999; padding: 0.9mm 2mm; font-size: 8.5pt; }
table.rol td.c { text-align: center; width: 21mm; }
.chk { display: inline-block; width: 4.2mm; height: 4.2mm; border: 1px solid #777; background: #fff; vertical-align: middle; text-align: center; font-size: 9pt; line-height: 4mm; margin: 0 1mm; }
/* Ata (modelo em Times) */
.ata { font-family: 'Times New Roman', Times, serif; font-size: 12pt; line-height: 1.5; text-align: justify; }
.ata-ass { font-family: 'Times New Roman', Times, serif; margin-top: 10mm; display: grid; grid-template-columns: 1fr 1fr; gap: 11mm 14mm; }
.ata-ass div { border-top: 1px solid #000; text-align: center; font-size: 10pt; padding-top: 1mm; }
.no-print { position: sticky; top: 0; z-index: 9; background: #1f2937; color: #fff; padding: 8px 14px; font-family: Arial; font-size: 13px; }
.no-print button { font-size: 14px; padding: 6px 14px; cursor: pointer; }
.no-print a { color: #93c5fd; }
@media print { body { background: #fff; } .pg, .pg.paisagem { margin: 0; padding: 0; width: auto; min-height: 0; box-shadow: none; } .no-print { display: none !important; } }
</style>"""

# Cabeçalho oficial do Rol de Materiais (imagem do modelo FNDE enviado pela escola)
PC_LOGO_ROL = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAA0EAAABKBAMAAACP/EK0AAAAMFBMVEX///////v9//7//v/+/v7//vv//P38/Pz49/fa2NikoqGLiopMS0slIiAdGRYREA93Qa52AAAlH0lEQVR42u18fXxTVbb2s5PUc4rSs09akO+epAVBhKZJVRhgmtIizPjBl6hzx/F7HLkXX4IwNn0vyqni21ZxCMod9Oo4zlVHR77KiEKhhSCF8tG0ASoF2iZpEVpom7PTgiQ0yX7/aFHn3vGf63Bv/+jzT5KdnPR31tO19lrPWjvAAAYwgAEMYAADGMAABjCAAQxgAP0RBACcZ5d9b4mX62cCOB1448Z4wPnlB72rGvc16rW9FuLPtX7/+rodE+onuAYMed1gAADPbPP3luI1wgoCRM9evRFw2cwaAMAMa/m7GQCZUfpb9j2GGnKcswfMeL0ZAuHk2kIoicPCAGTOMwDIvhTsfctPkYf3khD/OvN7BCEWchd1Vg/Y8fpBBwAW+v24xW2ypmmaDk8AKM+RAWgao0DANtcc83iPfRcPARA7gds+YMjry9AJQr6/JlMqy3LIAQAOCgCyTBk0kz4NAJn/fT45peqAFa87Q6Dsu8ilAUYCgFCasKD3NQBQLjOYCfBTEvibNIO4orMtA4a8vgzFKKEgvVFLMjGZAgAxyT1bgBA4AHCNAFxn91Jq7PUhrmkM0GQKL7wDhry+DCmUAnGZElmW+zwDQC8RCgBOZKMJFCDmeel96yCyTCkIBdwDZrzeuZyeSow01Xy3DwEATN7H3refmEY4eDWIbPLLgCkB26YCLCnwvWRhgKPr7kMhyvpM3QsJANAFAPsoCDSA+wIygC7cRCgYtGtgBMCkATteZx8K9flDX7pAKOuNckMSLIeuxTwpKEsAofE+/jRCwRnhdMCG/wMMEQBgYN/VOYwChGrKpXnSNe6IxikjJswHKGMcXOv9JNMGEoXrHuV6VQIO3he5GKABxISfhggFB2Pg4H7KIcuA0ptE9H1Y4xGUD9jxOjNEKcC/i3KgkBi95lsgADjTNI0SKsnf1rbsPz0O4DoyJEu9SVmfW+wDgwZQK6iF0N5Yxjk4GJgM0ksa/9aHBii6/vuQLgQAjHWuAYA8IUS5FqBMohpMlEFj4FqBUw4BWirV8d5Nq70UAGIDe9D/SJT7trABgPJrgStEgd4KlqMdaxmjIABh/1UbH8D19CF7VS87DECe0nLVjUyAc6YECCW94iiAjxwuP5OAEOktmBj0NoASZl9jmG65uTAbkSnFQsSxwQF4ooIl8haPrHDpF9dPcBmw/HAllpfkv748siEiLHYBjg2LKTMkl1kMUa8wyZWLqQxwCVhcVwlHuD5mKxFijjV2N4QCtsHhIuARBwBxjd7uJnxxvdtRsmKNEIFzTdRe5TgsIHabCwZ9xH4nSvJL5kSjmF3mBoSIvcoRAS1CQaXNay9EdEXYa4EhuoEsjeldWLxhqtu51oESZ1TvUkOioQOufsiQpQoSwBnVuA6Ij0tvlCkoDTEaIjRoZEwCA+9xXZNQQUjcB3BPALC7Z6yB3oIh2zmC9c41GxyLS1a4lpfAjcKVqw36gnBZmTP8VuIhfSSiqkUF4tQ5O11A4sMPI3gy/6U11c8456wijvGTN29Y5nKsj7rEl2ZWOkRn8ZzyqB4WN16eiV9qiWH9vLJLayN2t4CKqJrY6o64nKKjvqx454riqhdeXrw+WrwTMHyYSsCGX3EWC2qB22lX50xR3ShxZo1evUTILYDlGZE8uXt6KlgTWW+BNnOHuCJnDc/ZIdx9v0ZmRU/MHdev6yE5JMvIAjy4qbci1UxMriWEAbzXweK91Ww3OJEZlY0ASToQzi8BxORcIP6OQ79YEBwp+kRx6TqnU+wAKXYW8wIUqYWrVFSpBWqx3QmHC8QGgBYUPt9YVKhGdmYkZ86AKyyuBsJdtspipzpn72oecriAUBpFXNoiWz8SiDjbjYiwMjF3NylCARwWOPPXrlijRl3FzpVRIJycBeDrQL34TKjIXSwUt6nC1EPO4qpBEAqAvBJH+EblwngbgRLWp1HEtIfW5AIxvvNLG4CrJ8wQIuiHcwqOeneVAt6bWlNtE4JTMpC0pWsBEK/QEh4PSNIWreP1IGaVKACqu2dyACASA7npPY2XVS459ZvbaontfCUIZ5ClJSsgc6AjmdC2sCyxjpRwmDKZM7G4kLeJxUj85mhAl7PreGYwQDVTGzLufpFysnI1bauyZp4UuY5rxBRkERfu2baZpWW/plfes4eHaSFQsBTHGm1doeQnoqjJnFA/CEWYuSB+MbqGsE4QOfjCaiZzZz6BnPSXOx8atCUkSx3dJXPGT7ptz5SJbpJbduW+PUjOXl9euoUkT14fXVYBxAN3XKwt6Y8+5L1zHwDCNRmAJgEy5YQjHuKUyCwIygFEE769QmYSZzI4A+J+yBzTDeMh1UhZ6aeyW0ZP3m7iHx4akWvZmjG2Isn42ajcYOPcz29KSKq4PWm780NrUvUcAOxiU0Ht8CePVxoWttg9L2SEHpjsyU64XWliOnPQkGG4mrOfxj8qATi5uHyFNbPO7H5qTMqZEwtTP/tFXSgn+4Os0RWzV4cTs5IMqUfnvGvNqDgIhAmvosCgXGuj6aF38gZbD5Z8ZopHnHNGFH5ujjfet6J6mPXYBXDPG9/IV+jBt162UjsewI2XlA40FRiiamDaqX7oRDq4AcoA0mt0yJSAIQAeAAhFPNCbuvV8v4Al8rd0ARDWiCDWdPh1yUn+1Tm+5tz1tozNZlMRyfRFTEf9uaoxrUOX29k95SVT47GZKoAkPXOy4UgTvObBW20/Q1fHPtszH2bXZFlgDeusUW275Ov+uQPI5PplcT+FRdWn+QJ5nVunuwIS0+e1l+a9zwxXdNaOFqtgjm3NpQBgfPieu6+kT97YZRKz2t25w97M8bXcrVIU0obATFfyoe4xAdCQ7T80RljdUs6GIeAs5pwiNKv60MduX5rQL7Nth4v0tXwYOIFMSKoMgNdQFjLRm5oJ4QAS8u16DjAOqU+p45oWIlRGZSYQNyy6f/RhHvx8h63p9XuNK41Nh2vZNh77PLh8LiMSonsCsc+Z/MUHtRpRAQCutQwALDj4CKF8zBdeuMxNvoCCkMDjn8+3V1bssVFgLYkUg1DGnOi4+7nJnsazk+di70uD/9zUorxZHkHsXq+87KUKrqOAwCkAmejo0Z++ZPF4NjFb9Zo96akssMo2VyMhNSxLxSJLWHT/TQGw8sMqFVWEVTtBr4BioV39tB7qJYgzyFT+nkDQ91Tjf/P5a68IJbLcJxaB6wZ7qjeXEhRBio/noWFJwQNAD8FbJQ8fWMAugK0lHAx33jYrl4kASGTqYg6wmIuFwQwEb/GAEE9baBrmAoCqQn6JqoQCy7jBiSQGqOAo1M1apMgOdkj2b+AsMWIHYcs4C/9yVlYAQIx0lmdVODtbZuX9SfWR3z1YiHjmWj+oJbypbkFgFQHDqrV8sKf6PSeU/DvBwuBvLXX7AH5o06aHqKpF+iVDrqWEAiAUgEY4OKEgGlBLUyVCDD4gALCY10BlMEoZ/U6KIxoDR2QFEPyw4JE7QRfXh4hApHDIOJHQFLClr81v/4MkXssXh8xv3IylAELCnW+bWu2SHgiDGsA56DLiq9ldqwZBtIq9SG5T4wzg0K81mk5RqOB2Ldjk2e0FtXOTSiSuwgusJfTtrFh5am9aqjnV/M6j5d0LHAov/NQFHS80Ic5em1f9B8Vhn+1iBQ7SmVWu5YMlHitM1RzKEu9LZgbWUbvW6XbQfupDEcIAGZqmaUxjGkivY8Qp4SGgViHgPKCPgUgAYQQA0QBomhYEGLPXRY/FQfMWl3C6YYIv3fpBPD+UNiczYCFYRyS/kXDAAS4AsuRLJiUAkJK3ffIpCyGACMI5CiEXh0zs9kTVHOEkmn0869Zcvwp4Sfr2vJiXURWwrO2S2Cx4yYSlemuy6dQlFcBiAJYgCQEI86683M8m3GE/7Merx60pi5Jqbda0WCcogZbGEi2ZXC5KBPIjFyLAtOV5naddodm/XdjodcnTVmzPsVPpSj+th5YB6KwFOJM1gOlBOAMyAhSU8myAAe4bymcTyihnhAJcC/a6URCIYP9tFh1VHS4HwWL8n5mLQjWRJiXPR/fNoeqLT86CTgF1zSGEIqi/n9DVK0FoFlDtf/OVsEoBRETiXANHk33WmH0qoKNq1LNw1phNAAjJAz+64RUCEOT7cobGtLlk/mP+PF1jQF9URumGT2D3zgr0zr6kpwP7muxzrEdX+hYM7bzQo3+AVXToONfPUjDsGeG5QGIIcBVQ9Y/JeYiXqzcl5yFWLiyT84BoFeHr+qfqI8gAKIfGoAHgut5Hzzh7iFKNazoO4LESKBwAB2VAkF3bsDgAr719a75rttCxRYi8sMvIm1bHjqI7gzZcULFR8cus4bSj4YLXfCH2jhyUowDfCPB2yjey+GbON4avbhGCm8Vn48oun3Eju7oF+s1J9EiVw4VJGwFNQ3DzpfYwwtWd1OdYtjm+dLdRarridRccPZ3TsGXv0Y6ghwFiQzuAYOAd08bglcZNkq8N7yhavXj0dIGk7DbCQcPN43eaL9qvAO0bAe4Tnt0IaJrXthEAD2d4lkZc/XKyfms2EK/t6yNwMnSepNVoHW5xHUGnh43LqNa0ghvY4pFPArT6bCaF5vu26RBW/86XijtmbB46bSrg6Vf3KsSK75v07JofeJOQyv2BfjieqcN3NQDzfjenCKbj4BwA6xV9CELftusoAMY1jXHt7zaHwk1nH8iu7X//jdEXzSVv/sCbEbw0OSD0yyiXk9GXwvCOrR1A3dRHemujeJwyyDLrpIxxwMmsADRGqCZzgHf+0QL8QP87vzFOua/f3SsXf7rliuMHhB0hm28RvDP6Yy7nXkcBaJxDb7fZbIAExhmgcAIaAt3DGa4CeNsCgEIGAWXAu3qbzWbLd/y9L3VJwaZdzf3Ph7KzHyj7QeWt7PwjNPJyf/QhTqS+56+jDMg/cy2YcW8qA9UyAhywVxXnKgzgbAgoBzjydv+wyrj4AvbTftgcj6iuQNUPVKWRFQZHgcPdL7NtovQZM9dtBwZdm/o9q/hSGY0SSQPgvmHVeAaA82uigvspL6KVuX/3+B1lAk2XKvrbvWZb7tzxw2cAaPe6PEHtf5kC0WdZ14eAJk3zO/PKgVf0d1HEarXWohkPPsW5r1Yz+6ABukVJRi3U7h9iAWK1msYAxOC1ssjAEcm+DUMBgHjgv3e1GFaZ6+/vQ5z87Upt7+gcsF8LMiIDGiDLslUiGqS+efu+S/Qped/J3AP4UQhDdP1AphDrFa8BDguAE4RSMIABLwYYA5W5LENOszEwJDENAJhGiCzLsgzIdGAs+B8C0ampPzSn0FfkMBiivao15A4OkLDQJfNkG9NkTgjVUgNGaFqv6i1rcq9kzwcGGr9F/EfVF+G1kR/OFPoI6vzewTrACyxjGRqMITMooxoNyZz4GaOAzhS4Ftv+u1F3AP81I/j38+oPKadMoowBUT0AxGx9U/ZLsPb3lBGtN+YRTkCD/t7zeDprn+fI1QMTc/+oKKd7Yv0PdR9M6D2Z6urNyo5xRgEurFkTCaK3mNV6XSvUxNg6+p9ntjv6we3NEUUIKgoAIT8/XwUMjjmi4JwjAshbkZfncBTnC6KjSBDzDQCK85E/21ks5kNURRF2QRVVqEV2tRgAVNjzRQccsAsOURBFwSCqhjmCaF8NAQ7BKQh2VRWxWkSxo0hQnaJa5BBWqMUGiLMdjhWiKqjFqgpHvuh0FNmLV8NpUFFsUCE41Hw4DCKcDtEhiE6HUDRHhGO2gCJRDBceYoIBQr5aBEcxBKjFyIcoqETvmJgjQarQtGcAAA/e/oREyv1BNQL84rfKd5IJQdCjsTfqvm+ZUHsgeOp/P9sWnh2qEN65be96JfgeeeKkCuHZm1PB/ZqNEn6mFA/Qk5FMfpQOTTo0UaKMhygQ7DJxnL+Q44FeaeocmrHjVhM/aFgJw2orA6/R20OIP1a6OznNp34g+TpeJstyQpz79JPdZlN8x81pZ3Dz4Mb9mWZT/Ohlq8Qkr4my+LrCXTcNSu26zAZlxo/qv1ygBI9iaCY/KICYCQ+WLjBp3KezrHV/QIM1yRYG7V82DNbJGoKfHCn17JupAMGArfHCrSbtpNBlpU3MaYD7JyBx/u1h8EyZEM4QAwDebOld5iGZk6TdjJX86/e1AiId1fqFVrDmD4uAM4tfnWmOa8t+fxIga95bxPnRKbUW4CIw5L7z//dyz4Ni1cS3sucxevWgHdjnWUhwJPvlg0hdsHrNmhz37RbE5gMGMguItUZnAVf1ub7FTefX34+eP6sXjv0/IPpKVDzxG5oUX3CuMzAt8SHnuoOWOD9xPxCdf5mT6LpcT2TI/AOhX3yeA5r98lOItTqrLJA+PrXvpMI6w2PtiJWfyKm6//6+PxH9TfqIoZTRnZZ783w7K7s5aZhcdW7kLIX/9cGPFgaUzaoBCUYEZWjftba5P1XjUQCwBP1y3wQ31yV5mAbH3+Ru3ykM/8s+VIAmRiarZrPHZrFrKgCn1sTSrND6+h9dtDBOVidI5NDDHqtnMHwamLrUq5OXBRiloKr6q3Wry9PlKMDV5z2w0SUOL2LoVvJ5OKOxK0N5TLXEaxE3jGYLUmuS07iGwRyOqM5SbZC1eC044rXE8mjA9NjHfuClHI8+M2qO781ViKVab822q9SjyxCZB8mmhXNFW2fAplTHa0mGCjSRDA8obZYE+DRdqpOzm8Z4kieQtMbmHNGpw3xJkmXt24kRj8TlABiLAfBq8rUfU9Caymu0ztor8t/8fInENK0fHH6IXEK0vCIkph3e+IcsO1UBDnnMps26Ijm6sfx9ABol4B26VJ1ryQzf0fdwtnzaKbVpd4WJUsqUE+OZnb7UUVEhvwxEoDWUe1Mc8fKVu1VqdhGqHK4IJApV4Lu3V+w3hs1Ht1eY1wL7CUVyYUe5nyJePr0cfGP5MalLAdW4wRid5tEZzNXVW6bq4p4XmtWdTGrY2EJpx3avYle6lOpNWyZ447vLW1LAy/d2lrsPmaDEMHr7Zt0w0LTqjeVphZYDnmaqGrDZ2gnEfWf6RENLYwegcZcBwOjY7msuo3mAtIA+EvwbtY3vzbjQH8RGPbBK90TI8pfXhccpAEQ4x9rnmiNoK3EAgDZM80s0JX5JVBkhrtlhp7DzXlqoczAmiIP3TacWxpOVfykIA6IaimiA68U2+0rxcXMh1zD264mLYzO+CUSKFk9Qjix6kw06SxCJxEELXjMO/0UBhRoufAnS1tsJG+FMPTzMYAwWPBslo7eHa+5bpTNVfMjyXc9HJCYhzEDckOPesO8+OwtFWRRQDfeqyPnpn2zLhzDx1dWcQ/lqHZ+ZEZjw8aqlJYbYkdd3CiTsSP1m+SVlq11WQdTopb1TMiQ5iq13B7wJ9vAGoGCjYwMcVC04UBx+Wd8EBdtyS1Sh9BMVYlgVNuW6Y7N2nnKqKroPTFQCiqHMLYbzkYhipzs3IdBz4t7ShZstdcjuTN9k3z9fXSxEhm3MiqZvmkGLneo/YNjiDb0kg9lsBBCKChyeccjY+1QyH7mR0tXLOZclNuZsRvDy0Lfw654MkrIr1P7xPYXJ3L08KiuuR7oPP+vX5f1pt8Hx1jPqb0eMnFxnabkbH/xbnGxcJAUyEC5yrPy56Sfbo4XPEnwwa+vyGwEQri7nuul/fEP33GfoqQN5Qvnqyq1lv/IPCw7377zV9zjadpLCrb+1bdvV3Q1mCNFjqeIEiWdi2+Ps5q2PB2RFTxkQXU3BrUwbHi19BG9oTKfnhlWNXXGW9fLiDosB4q9X8/LYpVo1up8vyFmqskS2qD5lZGNAZkNyfrZjbPyigIIrxep0g5e+dGJzaKkcWojY3q32RKH4maWyVgQULp2nzzk2dvypKwU//+lP7wud02+33zln1auT94axpHjpF2+8ZTBuv+uuu6RN0RHfXFrEiKp2JiJouGlCquwt/vGyRPT1t4fmKdWlv+6x6wkQuZIfARBbEALSs+JfAYSbTjIo1H9uxOTjgA7pFB/OS38KtSDn0jtrSbKdJu61zqK1nUuPITSLaZft5mR6eF7wxCsajiaNk5XfiJaWscqZTIlxAyxdegh3Ejj08YpcanxDl4WLq596ELGPfm3UjWGggDQ9wQCN57C5m215pKzbIY2fMIYlWcZKWyVYpHjpAoAsYjF1LwDY95qT9jyaAv0DvDHADQhunc+N5Uj/y66YDmHJ4ylU6b6CofOP94DrEothHIVo6e3bDvTsbQyUxt5KXFe0TlWh31/oQoSWOKnkMUCnv7LMSdc518VIgdN1Q5O5XSeKEV77zKRYyOuZH5FVVW+PyeKb6hvzMr8yT7O7Myr2RBN0CdtKJbxRsH54Yny+u9X3R7Ew/OOjXBTBQO0eJCWUAwCNlbgAIMCBhnc2OwBwncLYuSSmmQmAOBo+fYcx3hJcyiGZtbndgynov25mmdvWvD4FSbt3d09kwd0ba1mS3yx3/qXClzwV3DX6yDser1SKuUleFgNZh5Dg6Vn5h+6ZLLhr9y5IvjHldwcJCboZ4Zju3gjs427aXl5+bKbipcxm8QTkzq4za3MAxMCowv3SIRUcQEbE6M/upuBafPEocBIjm9Ae3uXXDVYMKEKr+u6lUW9a5B1PZSTp8qLM9esJK39ToPQMtwxJW/fKYCGHlNxkFzE48m4GXv1yp1td8O9D6fLJf8xN/ejDjC1WuTinJEdnWx42/GxfdkivjOmqEnM+TP9w9Ndnf3/iBNn5pl3LzYvusuBTy8l/Y43rnrvNYHs/aqmL2m8clH01nPP+j1aODNPRU7PizDzE7/+MAVeqDUvqgARZBul8WrRXAhKJM3pMpkOMXgLMQMQX4PUPex6bV8qpbFiYRC/g/C834NGMeW1FM3UdLcnDvfEy7yL3kj8+2pzw9MWK+2UUvoT6z2yEW0jsHKieRJ3gxw5889i78qh50qvzSh/km5Mzd/vxuB/0CqGGu+j7L83zn2AH53Y+ux+T1Ad2+1sF3tYzcS6Hl1zmMsCf/fPY3lZ0iSMpPVceNS9W88RjDDpO54Poh15c8mca0KFMd88hByXEcnysJUCf7NQPW4WzjyVIgTvs3szMp0ZfTs1sHp/qnYKXVVNA+SBoXpuNBJZ837m07MCI7ONKdrNFN1OyarPAM40skyR1Bywm78+Sk2wh/mbTqCX2zFrZ1Jn5udLy9tO2KCEWkpLpHy8FbrHU3jHGbbFqv/zRUU5vAfF5zVtbzFufiDHEqpYDQI8xqRt09VI3ANYyhsGaCin0MAAD9FujmAfPcXsOdApBcxpD1h2GIEahfrEd2MR0oEMsUXtoUguV85RgiCLsgLDQKPvix+7oWZDUxVJEwB1fOPPuAAK4/bK9FCP8trO+45lBghgzN+qfnHvCcuyJJOty8JBB78B5H0skCZ50BSzeNXGmMcjYz73JK0EA5ItyQGbjQJq+vOMc4qGxG3Vjvl40JJuB6jAl7julgiDoI0mvM3LkrFTYdSKzJ2AOJb3rYMbTHhp/FAFzGA416RGYjeaIBdOg65LGGGiXbKJN74ld848krTxLLh9LC2g4zdfeQBVL3NccjKcebEl3x36HTj16SuOeI+RwgIIT6atP/CYy2PPPASsGe+qUH51tu4DamrS4L+9JW1IpG/uGmQIk3yb9Na4ba3YB4JoUgLVx47tnTQDc0C+fnQlcrbW6WbPyxT/tNbqh2Z6z8R1Wu+CG/nkzAzHdMdadOkKTeNe4tFSNFLtCxmRTTrCn2XZHVvAoyTQqnYiVpg21as0k0zRuHj73tUyaGMhgdqBJd4eVb2S2J3IPpxoyn5AIcSmiTK+g59CxmdvAQ7PNuT7gUpN5NRgAuk7a9YHXVIr2F9MUxHy2521JtaFMo+UyNaA47xGsSAGj2yZRgF5EZBU6TeeH+8bALoPdDABiZtDQJ8hpe0BROT0odZ5sebKZd7Kbc8R6pWp8JoBmhYEY2DxAcxsgEQ7QlikAhoxmud2pR3ArjTIQAmGYzTc6ROdZfaPJP6KBUcTBa+Y95su5X94J411x6cZCXLqfXJymG3oHypa8vhEhzQuibeWzU4BLGRh7R+DrI6gbr4NyLNgNzQgW784y+pG7B+7AXRLZCd3TPPpGaPuIDGjZQ+L+qMHR9QCN5YxC07w842nFP/eG0WXPDPurLs94JoM8jdiL7O7NTyiX/bpOiV3xnb1f59M3ZefRuq2L8ppjQe5A2AnMgT10Gyj3ztWn1lEq71k4ClgJykhqiPkI2NhTxpE8QdPnGY/U+rNT4u2lehgePvez369I1jKax/RMTf3SMuxM4fK6lFblQlJPzzizN3PU+WHHrMObjV319wx9aPzRBGqM2Kw3n7rl4uWMhsvDT2vp/z7j9ENVQyaMP0Na79tpbUm48dTt7ezmnqa0qpwjt0knDMMs489eGb9y5MRRE09PG3k+03hT9yBLIhsT1VkRGnxp+B2fHfqxDFX+XNrZNlVwJyY2HRyhaKxVuDRUaD23J57MW1vPf31kYTwUL7OEo/tmJEtttwavmq60XgkduaXNbR1KhgleKWQSpd8NTwzuM0xoCs1QtNbzx1Noa2tr5ObuLvmrU0bh3KGKiOchrbV1WCi2Q5HPHTmlFwVPLblsjAw/52kZ3traWj+8MbHLXDNIONVs4p2hWzsrBncR6dyRcZGIsOdP6W/OuVgK3HvpxCCIwhc3X5U8x4n46k9IMkuqHiw8tZ4/4skRxZvd4+WQzueL4Pxhc9sgoSYwVo/4va/V4AnNL1zQfTXe//uFHd4pyedCoW9Sg8duqSGfj0xwZRTObUvVQj1XY8qpRf8SdEwxJza+PWZcTXJSTXdqvZgotQkuecLRyCDH5HNKmxBppc1T9yTEjfUjHvjnc/7EnvFtteNPycQoi+fTgh3dQtf2nINxpfXMQ9uSbsahCRXOH63cz3hrVHv3hdbkt+O7Km9ka/e8XDk3/w8jXq8Z3/q7g/GAp4XpvdW37Pd/df4cOTDG/4mltUx7NWmfPj7JVd2246/J0eNdZTvmvy2e3mwbVeXKuvBPtZ+lDH617Oua/ZcrJx7bMdG345Qay3us4dC5wCfH269eeEv4dKTQcrCt+oMjM/+DtXx6NtFX7udVwSTeuOvkjgn4eH966U+6Xk0a/m/x18ZtrforeUceaWm5UgE0H5zW5arv9p+Je47qtSdb79ksnmy//Nqw21clHSKTfn9qR+ukhuDh8iFbW4+Ev/hqZ+zNEZ/r4YjuW7ZfeXrHqO7zZV3Hk1tOievG4co3zS0XPtF92jrybePxlC+mf+X/ul2dlZ/6qGHMbyJ3fr2vYdi2jz/8dIOlrdX5dVp98ei6urJKU9v+rJVp+Q2H/Td+yGM+9b39yi0XG3Bj/q2nO9paA/vl0+vqhSrDhRZPjdDxvNDRThpPnSuXa1Y4fqwPRc9FDjw6KlzZcM+WNmtSGRIa1Zit0pY+Gf6zByYZzrWM/urr6QnuW45mDRtaOXSHvr6urR6n4mK4Mqpvm9cw7kg0eXhrHU423Fb14JPR7ELdCJ6UfDqT1M7dban0WfYKNecfPnzP4ZtcXafBe6YfIvWTjg9ZXXnosYpXyuK+hlju9tPnfJkdSptu1/wzODH5JM5Ofv+fto7saG2YzxtjuKFjbOL6igoAD31toCfvq8hpbvBNLJlS+8Lq0+VzLq1fXHxP2e3VODBqWkus6WRD1sT9Mw62GzsWGPboB7cS2O+UVzkQEbyKiZfaEamfGpYq0rw5e3IAcmNIwuVoVIyuX3VBLHZsWCZeAY6xiSn7JEtimCcWLaNtoovDMv1Sde6ROaqjdsalGxM0KeSNzI7gCuFkrT0S5jlBMsrglzUqa50GE+NEFFX+cma59Ndo1vv2KT96BMrJo/stg1M0QtBu8M5jrhfKZ2PrjMpJKZL6LNbg+VD1wmaFYe+khFS/UdKY7L2t28SoRgZ377XETtjlTUMmG1k8pMvwAx6bpPMp+yya1xqwBJUve7pzYtVVU+/0TuIJ0cpplyTms9IzHz/75tSqJfov52mUbNKRbLl0usE9X+NASMG23JybllqorJUvJIxxjy12LrtzDVCEbXZpW7ab2xmS3iy4EtmwLHxq7wtRNoytXSzunct0e+8Bq5yeIO01Kw1DJN40Wg/lo/IVJQfmxD7hdRfu+sK25vFLa8ueLs89Oq3C1CXuNg86izfuKq5eMuiyYXr09jVVU441ZzS3jhkz0r3Z/oo9rzin8utRv5qVMmRvdnLdX3ii/V/v7NhLjduP/Cr0u8oDR/bdbX97nnXsDd3V47d0NN6yv87Wfay+2eQ6UE6WfVnWeMvws0reh7f96H1oytoZypHJW1LqRrgvXu4xHbj/tcaKvFt3zN3feKbNFj+EKQfn69zDjqWPPGrTIbqrqV2pG2vY3ZgYGRbsnvLl0PamBl3ejjONWdEDI2Pk9YXR1nj9iak8MbNi1hetgu1E1Dc2PavjT82VUoqhwRL/cmxDU332hN89qxy6a/fcTdZNN4xPa/SfmRvtuFA3+caEVl356fk7U/ebEnQ7J41v+bJx3JGF8pc5q4/EANTEz56ediJCGlvbR84SXm5/rtD+MaYd+nB/TsXcymnb/WNaToqDRxn23mrac8E3+UvPlK1E6IejygO4Fr7dgM4+8EvM/RfC7NUgRQPjVP14/if8lpPsHrBDfwY/SPzKgBn6806UYIjXDIz19mPE7f8fmeSsBTXEXVsAAAAASUVORK5CYII="


def _pc_pagina_doc(titulo: str, corpo: str, paisagem: bool = False, extra_css: str = "") -> HTMLResponse:
    css = _PC_DOC_CSS + ("<style>@page { size: A4 landscape; margin: 8mm 9mm; }</style>" if paisagem else "") + extra_css
    return HTMLResponse(f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><title>{html.escape(titulo)}</title>{css}</head><body>
    <div class="no-print"><button onclick="window.print()">🖨️ Imprimir / Salvar PDF</button> &nbsp; <a href="javascript:window.close()">Fechar</a>
    &nbsp;·&nbsp; Imprima (ou salve em PDF), <strong>assine à caneta</strong> (manual SME, item 10), digitalize e envie no lugar deste documento.</div>
    {corpo}</body></html>""")


def _pc_cab_cce(cfg) -> str:
    e = html.escape
    return (f'<div class="cab-cce">{e(cfg["uex_nome"].upper())}<br>{e(cfg["endereco"].upper())}, {e(cfg["municipio"].upper())}/{e(cfg["uf"].upper())}.<br>'
            f'CNPJ Nº: {e(cfg["uex_cnpj"])}</div>')


def _pc_cab_fnde(titulo) -> str:
    """Cabeçalho 'MEC / FNDE' das planilhas do FNDE (Demonstrativo e Relação de Bens)."""
    return (f'<div class="mec"><div class="esq"><div class="logo">MEC / FNDE</div><div class="org">Fundo Nacional de Desenvolvimento da Educação<br>Diretoria Financeira<br>'
            f'COORDENAÇÃO-GERAL DE CONTABILIDADE E ACOMPANHAMENTO DE PRESTAÇÃO DE CONTAS</div></div>'
            f'<div class="tit"><span class="g">PRESTAÇÃO DE CONTAS</span><br>{html.escape(titulo)}</div></div>')


def _pc_ass_presidente(cfg, rotulo="Presidente do CCE/APP") -> str:
    e = html.escape
    cpf = f'<br><strong>CPF: {e(cfg["presidente_cpf"])}</strong>' if cfg["presidente_cpf"] else ""
    return (f'<div class="ass">{e(rotulo)}<div style="height:18mm;"></div><div class="linha"></div>'
            f'<strong>{e(_pc_titulo(cfg["presidente_nome"]))}</strong>{cpf}</div>')


def _pc_nav(ano: int, ativo: str = "") -> str:
    abas = [("painel", f"/prestacao-contas?ano={ano}", "📊 Painel"), ("despesas", f"/prestacao-contas/despesas?ano={ano}", "🧾 Despesas"),
            ("contas", f"/prestacao-contas/contas?ano={ano}", "🏦 Contas e saldos"), ("planejamento", f"/prestacao-contas/planejamento?ano={ano}", "🧭 Rol e planejamento"), ("rendimentos", f"/prestacao-contas/rendimentos?ano={ano}", "📈 Rendimentos"), ("extrato", f"/prestacao-contas/extrato-cc?ano={ano}", "🏦 Extrato da conta"), ("livro", f"/prestacao-contas/livro-caixa?ano={ano}", "📒 Livro Caixa"), ("docs", f"/prestacao-contas/documentos?ano={ano}", "📄 Documentos e ZIP"),
            ("drive", f"/prestacao-contas/drive?ano={ano}", "📋 Copiar para o Drive"), ("fornecedores", f"/prestacao-contas/fornecedores?ano={ano}", "🏪 Fornecedores"), ("config", f"/prestacao-contas/config?ano={ano}", "⚙️ Dados da UEx")]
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
            <li>Em cada despesa: pagamento, orçamentos, consolidação e as 3 certidões do fornecedor (Cartão CNPJ, CND Federal e CNDT).</li>
            <li>Em <strong>Documentos e ZIP</strong>: imprima, assine, digitalize, envie e baixe o ZIP no padrão do manual.</li></ol></div>"""
    content = _pc_nav(ano, "painel") + _pc_msg(request) + aviso_lib + f'<div class="pc-grid" style="grid-template-columns:repeat(auto-fill,minmax(320px,1fr));">{cards}</div>'
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


# ---------- dados da UEx ----------
def _pc_acesso_card(conn, ano) -> str:
    """Quadro "Quem pode usar a Prestação de Contas" (só a gestão vê e mexe)."""
    profs = conn.execute("SELECT * FROM professores ORDER BY nome COLLATE NOCASE").fetchall()
    lib = {r["professor_id"]: r for r in conn.execute("SELECT * FROM pc_acesso").fetchall()}
    nomes = {p["id"]: p["nome"] for p in profs}
    k = lambda p, c: (p[c] if c in p.keys() else None)
    auto = [p for p in profs if (k(p, "status") or "ativo") == "ativo" and (p["is_admin"] or k(p, "is_gestor") or k(p, "papel") == "gestao")]
    linhas = ""
    for p in profs:
        if p["id"] not in lib:
            continue
        r = lib[p["id"]]
        inativo = (k(p, "status") or "ativo") != "ativo"
        linhas += f"""<tr><td><strong>{html.escape(p['nome'] or '')}</strong>{' <span class="pc-aviso">(usuário inativo — sem acesso)</span>' if inativo else ''}
            <div style="font-size:12px; color:var(--text-muted);">{html.escape(p['email'] or '')}</div></td>
          <td style="font-size:12px;">{_pc_br(str(r['liberado_em'] or '')[:10])}{(' por ' + html.escape(nomes.get(r['liberado_por'], ''))) if r['liberado_por'] in nomes else ''}</td>
          <td><form method="post" action="/prestacao-contas/acesso/retirar?ano={ano}" onsubmit="return confirm('Retirar o acesso de {html.escape((p['nome'] or '').replace(chr(39), ' '), quote=True)} à Prestação de Contas?');">
            <input type="hidden" name="professor_id" value="{p['id']}"><button class="btn pc-mini" style="color:var(--red);">🚫 Retirar acesso</button></form></td></tr>"""
    ids_auto = {p["id"] for p in auto}
    opts = "".join(f'<option value="{p["id"]}">{html.escape(p["nome"] or "")} — {html.escape(p["email"] or "")}</option>'
                   for p in profs if p["id"] not in lib and p["id"] not in ids_auto and (k(p, "status") or "ativo") == "ativo")
    return f"""<div class="pc-card" style="border-color:#93c5fd;"><h3>👥 Quem pode usar a Prestação de Contas</h3>
      <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 8px;">A gestão entra sempre: {html.escape(", ".join(p["nome"] for p in auto) or "—")}.
        Libere aqui outras pessoas (ex.: secretária, tesoureira do CCE). Quem for liberado vê o item “Prestação de Contas” no menu e pode fazer tudo no módulo
        (cadastrar e excluir despesas, gerar documentos e planilhas) — só não vê este quadro de acesso. O acesso cai sozinho se o usuário for desativado.</p>
      {f'<table class="pc-tab" style="margin-bottom:10px;"><thead><tr><th>Pessoa liberada</th><th>Liberado em</th><th></th></tr></thead><tbody>{linhas}</tbody></table>' if linhas else '<p style="font-size:13px;"><em>Ninguém além da gestão por enquanto.</em></p>'}
      <form method="post" action="/prestacao-contas/acesso/liberar?ano={ano}" style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
        <select name="professor_id" required style="max-width:480px;"><option value="">— escolha a pessoa (usuários cadastrados no sistema) —</option>{opts}</select>
        <button class="btn btn-primary pc-mini">✅ Liberar acesso</button></form>
      <div style="font-size:12px; color:var(--text-muted); margin-top:6px;">A pessoa precisa já ter entrado no sistema pelo menos uma vez (estar em 👥 Usuários) para aparecer na lista.</div></div>"""


@router.post("/prestacao-contas/acesso/liberar")
async def pc_acesso_liberar(request: Request):
    global _PC_ACESSO_IDS
    prof = _ctx["get_prof"](request)
    ano = _pc_ano(request)
    if not _pc_e_gestao(prof):
        return _pc_redir(f"/prestacao-contas/config?ano={ano}", erro="Só a gestão pode liberar acesso.") if _pode_prestacao(prof) else RedirectResponse("/", status_code=303)
    form = await request.form()
    pid = str(form.get("professor_id") or "")
    if not pid.isdigit():
        return _pc_redir(f"/prestacao-contas/config?ano={ano}", erro="Escolha a pessoa.")
    conn = _pc_db()
    p = conn.execute("SELECT nome FROM professores WHERE id = ?", (int(pid),)).fetchone()
    if p:
        conn.execute("INSERT OR IGNORE INTO pc_acesso (professor_id, liberado_por) VALUES (?, ?)", (int(pid), prof["id"]))
        conn.commit()
    conn.close()
    _PC_ACESSO_IDS = None
    return _pc_redir(f"/prestacao-contas/config?ano={ano}", f"✅ Acesso liberado para {p['nome']}. A Prestação de Contas já aparece no menu dessa pessoa (se ela estiver com o sistema aberto, basta recarregar a página)." if p else "",
                     "" if p else "Usuário não encontrado.")


@router.post("/prestacao-contas/acesso/retirar")
async def pc_acesso_retirar(request: Request):
    global _PC_ACESSO_IDS
    prof = _ctx["get_prof"](request)
    ano = _pc_ano(request)
    if not _pc_e_gestao(prof):
        return _pc_redir(f"/prestacao-contas/config?ano={ano}", erro="Só a gestão pode retirar acesso.") if _pode_prestacao(prof) else RedirectResponse("/", status_code=303)
    form = await request.form()
    pid = str(form.get("professor_id") or "")
    conn = _pc_db()
    p = conn.execute("SELECT nome FROM professores WHERE id = ?", (int(pid),)).fetchone() if pid.isdigit() else None
    if pid.isdigit():
        conn.execute("DELETE FROM pc_acesso WHERE professor_id = ?", (int(pid),))
        conn.commit()
    conn.close()
    _PC_ACESSO_IDS = None
    return _pc_redir(f"/prestacao-contas/config?ano={ano}", f"🚫 Acesso retirado{(' de ' + p['nome']) if p else ''}.")


@router.get("/prestacao-contas/config", response_class=HTMLResponse)
def pc_config_tela(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    cfg = _pc_config(conn)
    modelos = {k: os.path.exists(os.path.join(PC_DIR, "modelos", f"{k}.xlsx")) for k in ("de", "rb", "td", "livro")}
    acesso_html = _pc_acesso_card(conn, ano) if _pc_e_gestao(prof) else ""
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
        for k, rot in (("de", "Demonstrativo de Execução (DE)"), ("rb", "Relação de Bens (RB)"), ("td", "Termo de Doação (TD)"),
                       ("livro", "Livro Caixa (modelo oficial, 12 abas — opcional: sem ele o sistema monta no mesmo formato)")))
    content = _pc_nav(ano, "config") + _pc_msg(request) + acesso_html + f"""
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
    if tipo not in ("de", "rb", "td", "livro"):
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
        _desc_conf = html.escape(f"{d['doc_tipo'] or 'NF'} {d['doc_numero'] or ''} — {d['fornecedor_nome'] or 'sem fornecedor'}".replace("'", " ").replace('"', " "), quote=True)
        linhas += f"""<tr><td style="text-align:center;"><input type="checkbox" name="ids" value="{d['id']}" class="pc-sel" style="width:auto;" onchange="pcSelConta()"></td>
            <td style="white-space:nowrap;">{rot_num}</td>
            <td><strong>{html.escape(d['fornecedor_nome'] or '—')}</strong><div style="font-size:11.5px; color:var(--text-muted);">{_pc_fmt_cnpj(d['fornecedor_cnpj'])} · {html.escape(d['especificacao'] or '')}</div></td>
            <td style="white-space:nowrap;">{html.escape(d['doc_tipo'] or 'NF')} {html.escape(d['doc_numero'] or '')}<div style="font-size:11.5px;">{_pc_br(d['doc_data'])}</div></td>
            <td style="white-space:nowrap;">{_pc_br(d['pag_data']) or '<span class="pc-erro">—</span>'}</td>
            <td style="font-size:12px;">{nomes_c}</td>
            <td class="dir" style="white-space:nowrap; text-align:right;">R$ {_pc_moeda(d['valor_total'])}<div style="font-size:11px; color:var(--text-muted);">C {_pc_moeda(c_tot)} · K {_pc_moeda(k_tot)}</div></td>
            <td>{sel}</td><td style="white-space:nowrap;"><a class="btn pc-mini" href="/prestacao-contas/despesas/{d['id']}?ano={ano}">✏️ Abrir</a>
              <button type="submit" class="btn pc-mini" style="color:var(--red);" title="Excluir esta despesa"
                formaction="/prestacao-contas/despesas/{d['id']}/excluir?volta={urllib.parse.quote(f'/prestacao-contas/despesas?ano={ano}&grupo={grupo}', safe='')}"
                onclick="return confirm('Excluir a despesa {_desc_conf} e todos os arquivos dela?\\n\\nNão dá para desfazer.');">🗑️</button></td></tr>"""
    conn.close()
    filtro = "".join(f'<a href="?ano={ano}&grupo={g}" class="btn pc-mini{" btn-primary" if g == grupo else ""}">{n}</a>' for g, n in [("", "Todas")] + list(PC_GRUPOS.items()))
    content = _pc_nav(ano, "despesas") + _pc_msg(request) + f"""
      <div style="display:flex; gap:6px; flex-wrap:wrap; margin-bottom:10px;">{filtro}</div>
      <form method="post" action="/prestacao-contas/despesas/excluir-lote?ano={ano}&grupo={grupo}" id="pc-lista-form">
      <div style="display:flex; gap:8px; align-items:center; margin-bottom:6px;">
        <button type="submit" class="btn pc-mini" id="pc-excluir-sel" style="color:var(--red);" disabled
          onclick="return confirm('Excluir as ' + document.querySelectorAll('.pc-sel:checked').length + ' despesa(s) marcada(s) e todos os arquivos delas?\\n\\nNão dá para desfazer.');">🗑️ Excluir selecionadas</button>
        <span id="pc-sel-n" style="font-size:12px; color:var(--text-muted);"></span></div>
      <div class="pc-card" style="padding:0; overflow-x:auto;"><table class="pc-tab"><thead><tr>
        <th style="width:30px; text-align:center;"><input type="checkbox" style="width:auto;" title="Marcar todas" onchange="document.querySelectorAll('.pc-sel').forEach(function(c){{ c.checked = this.checked; }}, this); pcSelConta();"></th>
        <th>Arquivo</th><th>Fornecedor</th><th>Documento</th><th>Pagamento</th><th>Conta</th><th style="text-align:right;">Valor</th><th>Situação</th><th></th></tr></thead>
      <tbody>{linhas or '<tr><td colspan="9" style="padding:18px; text-align:center; color:var(--text-muted);">Nenhuma despesa ainda — clique em ➕ Subir nota fiscal.</td></tr>'}</tbody></table></div>
      </form>
      <script>function pcSelConta() {{ var n = document.querySelectorAll('.pc-sel:checked').length;
        document.getElementById('pc-excluir-sel').disabled = !n; document.getElementById('pc-sel-n').textContent = n ? n + ' marcada(s)' : ''; }}</script>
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
        f_cad = _pc_fornecedor(conn, dados.get("fornecedor_cnpj"))
        if f_cad and f_cad["razao_social"] and (not dados.get("fornecedor_nome") or dados.get("nome_incerto")):
            dados["fornecedor_nome"] = f_cad["razao_social"]
            dados.setdefault("avisos", []).append("Nome do fornecedor preenchido pelo cadastro de fornecedores (o PDF não trazia).")
        if dados.get("fornecedor_nome") and not dados.get("nome_incerto"):
            _pc_fornecedor_salvar(conn, dados.get("fornecedor_cnpj"), razao_social=dados["fornecedor_nome"])
        elif dados.get("nome_incerto") and not f_cad:
            dados.setdefault("avisos", []).append("Confira o nome do fornecedor — o PDF não traz o nome num lugar padrão.")
        ref = dados.get("doc_data") or ""
        reaprov = [PC_CERTIDOES[t]["curto"] for t in PC_CERTIDOES if _pc_certidao_para(conn, dados.get("fornecedor_cnpj"), t, ref)[1] == "ok"]
        if reaprov:
            dados.setdefault("avisos", []).append(f"♻️ Certidões já guardadas deste fornecedor e reaproveitadas: {', '.join(reaprov)} — não precisa enviar de novo.")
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
        if cert and sit == "ok":
            st += f' · ♻️ já está no sistema (enviada em {_pc_br(str(cert["enviado_em"] or "")[:10])}) — não precisa enviar de novo'
        if cert:
            val = (f"válida de {_pc_br(cert['validade_ini'])} a {_pc_br(cert['validade_fim'])}" if cert["validade_fim"] else
                   (f"emitida em {_pc_br(cert['emissao'])}" if cert["emissao"] else ""))
            det = (f'<div style="font-size:12px;">{html.escape(cert["situacao"] or "")} · {val}'
                   f' · <a href="/prestacao-contas/certidao/{cert["id"]}/ver" target="_blank">ver PDF</a></div>')
        cards += f"""<div class="pc-cert {cls}"><div style="font-weight:700; font-size:13px;">{info['nome']}</div>
          <div style="font-size:12.5px; margin:2px 0 4px;">{st}</div>{det}
          <div style="display:flex; gap:6px; flex-wrap:wrap; margin-top:6px;">
            <button type="button" class="btn pc-mini" onclick="pcAbrirSite('{info['url']}', '{cnpj}', this)">🌐 Abrir site (CNPJ copiado)</button></div></div>"""
    tudo_ok = all(_pc_certidao_para(conn, cnpj, t, data_ref)[1] == "ok" for t in PC_CERTIDOES)
    if tudo_ok:
        cards = ('<div class="pc-ok" style="grid-column:1/-1; font-size:13.5px; font-weight:700;">♻️ As 3 certidões deste fornecedor já estão no sistema e valem para esta nota — '
                 f'não é preciso subir de novo (regra: válidas na data ou emitidas até {PC_CERT_DIAS} dias da data do pagamento).</div>') + cards
    return f"""<div class="pc-grid" style="grid-template-columns:repeat(auto-fill,minmax(250px,1fr));">{cards}</div>
      <form method="post" action="/prestacao-contas/certidoes?ano={ano}&volta={d['id']}" enctype="multipart/form-data"
            style="margin-top:10px; border:2px dashed #93c5fd; border-radius:8px; padding:10px 12px; display:flex; flex-wrap:wrap; gap:8px; align-items:center;">
        <strong style="font-size:13px;">📥 Enviar certidões baixadas</strong>
        <input type="file" name="arquivos" accept=".pdf" multiple required style="font-size:12.5px;">
        <input type="hidden" name="cnpj" value="{cnpj}">
        <button class="btn btn-primary pc-mini">Enviar e conferir</button>
        <span style="font-size:12px; color:var(--text-muted); flex-basis:100%;">Pode mandar as 3 de uma vez: o sistema descobre qual é qual pelo texto do PDF,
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
/* ao digitar/colar um CNPJ, busca o nome no cadastro de fornecedores da escola (se o campo do nome estiver vazio) */
var PC_PARES = {fornecedor_cnpj: 'fornecedor_nome', prop_b_cnpj: 'prop_b_nome', prop_c_cnpj: 'prop_c_nome'};
document.addEventListener('change', function(ev) {
  var alvo = PC_PARES[ev.target.name]; if (!alvo) return;
  var dig = ev.target.value.replace(/\\D/g, ''); if (dig.length !== 14 && dig.length !== 11) return;
  fetch('/prestacao-contas/fornecedor/' + dig).then(function(r) { return r.ok ? r.json() : null; }).then(function(f) {
    var campo = document.querySelector('[name=' + alvo + ']'); if (!f || !f.razao_social || !campo) return;
    if (!campo.value.trim()) { campo.value = f.razao_social; campo.style.background = '#ecfdf5'; campo.title = 'Preenchido pelo cadastro de fornecedores'; }
  });
});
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
    cfg_d = _pc_config(conn)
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
            + (f' <button class="btn pc-mini" form="pc-sob-{a["id"]}" title="Passar este arquivo para antes do anterior no PDF final">↑ subir</button>' if i > 0 else "")
            + f' <button class="btn pc-mini" style="color:var(--red);" form="pc-del-{a["id"]}" onclick="return confirm(\'Remover este arquivo?\');">remover</button></div>'
            for i, a in enumerate(lst))
        forms_del = "".join(f'<form id="pc-del-{a["id"]}" method="post" action="/prestacao-contas/arquivo/{a["id"]}/excluir"></form>'
                            f'<form id="pc-sob-{a["id"]}" method="post" action="/prestacao-contas/arquivo/{a["id"]}/subir"></form>' for a in lst)
        dica = ('<div style="font-size:11.5px; color:var(--text-muted); margin-top:3px;">Pode escolher <strong>2 arquivos de uma vez</strong> (ex.: a nota digitalizada e a folha da assinatura/atesto, '
                'segurando Ctrl ao clicar). Todos entram no PDF final, na ordem da lista — use ↑ subir para trocar.</div>') if slot == "nf" else ""
        ok = "✅" if lst else ("➖" if slot in ("justificativa", "tombamento", "outro") else "⏳")
        if slot == "nf" and not any((a["rotulo"] or "").startswith("Nota fiscal assinada") for a in lst):
            ok = "⏳"
        if _pc_tem_justificativa(d):
            if slot in ("orc_a", "orc_b", "orc_c") and not lst:
                ok, rotulo = "➖", rotulo + " — dispensado (há justificativa)"
            if slot == "justificativa" and not lst:
                ok = "⏳"
        return (f'<div class="pc-slot"><div class="rot">{ok} {html.escape(rotulo)}{itens_a}</div>'
                f'<form method="post" action="/prestacao-contas/despesas/{did}/arquivo" enctype="multipart/form-data"><input type="hidden" name="slot" value="{slot}">'
                f'<input type="file" name="arquivos" accept=".pdf,.jpg,.jpeg,.png" multiple required><button class="btn pc-mini">Enviar</button>{dica}</form>{forms_del}</div>')
    slots = "".join(slot_html(s, r) for s, r in PC_SLOTS_DESPESA)
    nerros = sum(1 for n, _ in pend if n == "erro")
    pend_html = ("".join(f'<li class="pc-{"erro" if n == "erro" else "aviso"}">{"❌" if n == "erro" else "⚠️"} {html.escape(t)}</li>' for n, t in pend)
                 or '<li class="pc-ok">✅ Tudo certo com esta despesa.</li>')
    # avisos gravados antes de 18/12/2026 ainda citavam a CRF do FGTS (não é mais exigida)
    avisos_leitura = [re.sub(r"CRF FGTS, |, CRF FGTS", "", x) for x in avisos_leitura]
    leitura = "".join(f'<li>{html.escape(a)}</li>' for a in avisos_leitura)
    content = _pc_nav(ano, "despesas") + _pc_msg(request) + f"""
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center; margin-bottom:10px;">
        <a href="/prestacao-contas/despesas?ano={ano}">← despesas</a>
        <strong style="font-size:17px;">{rot_num} — {html.escape(d['fornecedor_nome'] or 'Nova despesa')}</strong>
        <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/carimbo">🖨️ Identificação + atesto (verso da NF)</a>
        <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/consolidacao">🖨️ Consolidação de Pesquisa de Preço</a>
        <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/justificativa">🖨️ Justificativa (menos de 3 orçamentos)</a>
        <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/pdf">📄 Ver PDF final desta despesa</a>
        <form method="post" action="/prestacao-contas/despesas/{did}/excluir" style="display:inline; margin-left:auto;"
              onsubmit="return confirm('Excluir esta despesa e todos os arquivos dela?\\n\\nNão dá para desfazer.');">
          <button class="btn pc-mini" style="color:var(--red); border-color:#fca5a5;">🗑️ Excluir esta despesa</button></form></div>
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
        <label style="grid-column:1/-1;">Observações<textarea name="obs" rows="2">{html.escape(d['obs'] or '')}</textarea></label></div>
        <details style="margin-top:12px; border:1px dashed #f59e0b; border-radius:8px; padding:8px 12px;" {"open" if (d.get('just_texto') or d.get('just_motivo') or _pc_n_orcamentos(d) < 3) else ""}>
          <summary style="cursor:pointer; font-weight:700; font-size:13.5px;">📝 Não há 3 orçamentos? Justificativa formal (manual item 4)</summary>
          <p style="font-size:12.5px; margin:6px 0;">Escolha o motivo — o texto vem pronto com os dados da nota (dá para editar). Salve, clique em
          <strong>🖨️ Justificativa</strong>, imprima, assine, digitalize e envie no lugar “Justificativa” lá embaixo. Ela entra no PDF da despesa logo depois dos orçamentos.</p>
          <div class="pc-grid"><label>Motivo<select name="just_motivo" id="pc-just-motivo" onchange="pcJustSugerir(true)"><option value="">— escolher —</option>
            {"".join(f'<option value="{k}"{" selected" if d.get("just_motivo") == k else ""}>{html.escape(v[0])}</option>' for k, v in PC_JUST_MOTIVOS.items())}</select></label>
            <label>Data da justificativa<input type="date" name="just_data" value="{e(d.get('just_data') or d.get('consol_data') or '')}"></label>
            <label style="grid-column:1/-1;">Texto da justificativa<textarea name="just_texto" id="pc-just-texto" rows="7">{html.escape(d.get('just_texto') or '')}</textarea></label></div>
          <div style="margin-top:6px; display:flex; gap:8px; flex-wrap:wrap;"><button type="button" class="btn pc-mini" onclick="pcJustSugerir(false)">✍️ Usar o texto sugerido</button>
            <a class="btn pc-mini" target="_blank" href="/prestacao-contas/despesas/{did}/justificativa">🖨️ Justificativa (salve antes)</a></div>
          <script>var PC_JUST = {json.dumps({k: _pc_just_sugerida(d, _pc_nome_conta(next((c for c in contas if c["id"] == d["conta_id"]), None)) if d["conta_id"] else "PDDE", cfg_d, k) for k in PC_JUST_MOTIVOS}, ensure_ascii=False)};
          var pcJustUltimo = '';
          function pcJustSugerir(soSeVazio) {{
            var m = document.getElementById('pc-just-motivo').value || 'outro', t = document.getElementById('pc-just-texto');
            if (soSeVazio && t.value.trim() && t.value !== pcJustUltimo) return;
            t.value = PC_JUST[m]; pcJustUltimo = t.value;
          }}</script>
        </details></div>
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


@router.post("/prestacao-contas/despesas/excluir-lote")
async def pc_despesas_excluir_lote(request: Request):
    """Excluir várias despesas marcadas na lista."""
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or ""
    form = await request.form()
    ids = [int(x) for x in form.getlist("ids") if str(x).isdigit()]
    conn = _pc_db()
    n = sum(1 for did in ids if _pc_excluir_despesa(conn, did))
    conn.commit()
    conn.close()
    volta = f"/prestacao-contas/despesas?ano={ano}" + (f"&grupo={grupo}" if grupo in PC_GRUPOS else "")
    return _pc_redir(volta, f"🗑️ {n} despesa(s) excluída(s).") if n else _pc_redir(volta, erro="Nenhuma despesa marcada.")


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
                    prop_a_valor = ?, prop_b_nome = ?, prop_b_cnpj = ?, prop_b_valor = ?, prop_c_nome = ?, prop_c_cnpj = ?, prop_c_valor = ?, obs = ?, just_motivo = ?, just_texto = ?, just_data = ?,
                    atualizado_em = CURRENT_TIMESTAMP WHERE id = ?""",
                 (int(conta) if conta.isdigit() else None, g("doc_tipo")[:20] or "NF", g("doc_numero")[:30], _pc_data_iso(g("doc_data")),
                  g("fornecedor_nome")[:150].upper(), _pc_fmt_cnpj(g("fornecedor_cnpj")), _pc_dig(g("chave"))[:44] or None, g("especificacao")[:200],
                  int(ordem) if ordem.isdigit() else None, _pc_num(g("valor_total")), _pc_num(g("desconto")), g("pag_tipo")[:20], g("pag_numero")[:40],
                  _pc_data_iso(g("pag_data")), _pc_data_iso(g("consol_data")), _pc_num(pa) if pa else None, g("prop_b_nome")[:150].upper(),
                  _pc_fmt_cnpj(g("prop_b_cnpj")), _pc_num(g("prop_b_valor")) if g("prop_b_valor") else None, g("prop_c_nome")[:150].upper(),
                  _pc_fmt_cnpj(g("prop_c_cnpj")), _pc_num(g("prop_c_valor")) if g("prop_c_valor") else None, str(form.get("obs") or "")[:2000],
                  g("just_motivo")[:30] or None, str(form.get("just_texto") or "").strip()[:5000] or None, _pc_data_iso(g("just_data")) or None, did))
    nome_f = g("fornecedor_nome")
    if not nome_f:  # nome em branco: busca no cadastro pelo CNPJ
        f_cad = _pc_fornecedor(conn, g("fornecedor_cnpj"))
        if f_cad and f_cad["razao_social"]:
            conn.execute("UPDATE pc_despesa SET fornecedor_nome = ? WHERE id = ?", (f_cad["razao_social"], did))
    for cnpj_k, nome_k in (("fornecedor_cnpj", "fornecedor_nome"), ("prop_b_cnpj", "prop_b_nome"), ("prop_c_cnpj", "prop_c_nome")):
        if g(nome_k):
            _pc_fornecedor_salvar(conn, g(cnpj_k), razao_social=g(nome_k))
        elif _pc_fornecedor(conn, g(cnpj_k)) and nome_k != "fornecedor_nome":
            conn.execute(f"UPDATE pc_despesa SET {nome_k} = ? WHERE id = ?", (_pc_fornecedor(conn, g(cnpj_k))["razao_social"], did))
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


def _pc_excluir_despesa(conn, did: int):
    """Apaga a despesa, os itens, a composição e os arquivos dela (as certidões do fornecedor ficam — servem para outras notas)."""
    d = conn.execute("SELECT * FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    if not d:
        return None
    for a in conn.execute("SELECT caminho FROM pc_arquivo WHERE despesa_id = ?", (did,)).fetchall():
        try:
            os.remove(a["caminho"])
        except OSError:
            pass
    conn.execute("DELETE FROM pc_arquivo WHERE despesa_id = ?", (did,))
    conn.execute("DELETE FROM pc_item WHERE despesa_id = ?", (did,))
    conn.execute("DELETE FROM pc_rateio WHERE despesa_id = ?", (did,))
    conn.execute("DELETE FROM pc_despesa WHERE id = ?", (did,))
    return d


def _pc_volta_segura(v: str, padrao: str) -> str:
    v = urllib.parse.unquote(v or "")
    return v if v.startswith("/prestacao-contas") else padrao


@router.post("/prestacao-contas/despesas/{did}/excluir")
def pc_despesa_excluir(request: Request, did: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    d = _pc_excluir_despesa(conn, did)
    conn.commit()
    conn.close()
    ano = d["exercicio"] if d else date.today().year
    volta = _pc_volta_segura(request.query_params.get("volta"), f"/prestacao-contas/despesas?ano={ano}")
    if not d:
        return _pc_redir(volta, erro="Despesa não encontrada (já tinha sido excluída).")
    return _pc_redir(volta, f"🗑️ Despesa excluída: {d['doc_tipo'] or 'NF'} {d['doc_numero'] or ''} — {d['fornecedor_nome'] or 'sem fornecedor'}.")


@router.post("/prestacao-contas/despesas/{did}/arquivo")
async def pc_despesa_arquivo(request: Request, did: int):
    """Envia um ou VÁRIOS arquivos de uma vez para o mesmo documento da despesa (ex.: nota + folha de assinatura)."""
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    form = await request.form()
    slot = str(form.get("slot") or "")
    slots = dict(PC_SLOTS_DESPESA)
    if slot not in slots:
        return _pc_redir(f"/prestacao-contas/despesas/{did}", erro="Tipo de documento inválido.")
    ups = [x for x in form.getlist("arquivos") + form.getlist("arquivo") if hasattr(x, "read")]
    if not ups:
        return _pc_redir(f"/prestacao-contas/despesas/{did}", erro="Escolha o arquivo.")
    conn = _pc_db()
    d = conn.execute("SELECT exercicio FROM pc_despesa WHERE id = ?", (did,)).fetchone()
    if not d:
        conn.close()
        return RedirectResponse("/prestacao-contas/despesas", status_code=303)
    ok, erros, tot_pags = 0, [], 0
    for up in ups:
        dados = await up.read()
        caminho, pags, erro = _pc_salvar_upload(dados, up.filename, os.path.join(PC_DIR, str(d["exercicio"]), "despesas", str(did)))
        if erro:
            erros.append(f"{up.filename}: {erro}")
            continue
        rot = up.filename
        if slot == "nf":
            n_ass = conn.execute("SELECT COUNT(*) FROM pc_arquivo WHERE despesa_id = ? AND slot = 'nf' AND rotulo LIKE 'Nota fiscal assinada%'", (did,)).fetchone()[0]
            rot = "Nota fiscal assinada (frente e verso)" if n_ass == 0 else f"Nota fiscal assinada — parte {n_ass + 1} ({up.filename})"
        conn.execute("INSERT INTO pc_arquivo (exercicio, despesa_id, slot, rotulo, nome_original, caminho, paginas, tamanho, enviado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                     (d["exercicio"], did, slot, rot, up.filename, caminho, pags, len(dados), prof["id"]))
        ok += 1
        tot_pags += pags or 0
    conn.commit()
    conn.close()
    msg = (f"{ok} arquivo(s) enviado(s) ({tot_pags} pág.)." if ok > 1 else f"Arquivo enviado ({tot_pags} pág.).") if ok else ""
    return _pc_redir(f"/prestacao-contas/despesas/{did}", msg, " · ".join(erros))


@router.post("/prestacao-contas/arquivo/{aid}/subir")
def pc_arquivo_subir(request: Request, aid: int):
    """Troca o arquivo de lugar com o anterior do mesmo documento (muda a ordem no PDF final)."""
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    a = conn.execute("SELECT * FROM pc_arquivo WHERE id = ?", (aid,)).fetchone()
    volta = "/prestacao-contas"
    if a:
        if a["despesa_id"]:
            volta = f"/prestacao-contas/despesas/{a['despesa_id']}"
            lst = conn.execute("SELECT id, COALESCE(ordem, id) AS k FROM pc_arquivo WHERE despesa_id = ? AND slot = ? ORDER BY COALESCE(ordem, id), id",
                               (a["despesa_id"], a["slot"])).fetchall()
        else:
            volta = f"/prestacao-contas/documentos?ano={a['exercicio']}&grupo={a['grupo']}"
            lst = conn.execute("SELECT id, COALESCE(ordem, id) AS k FROM pc_arquivo WHERE despesa_id IS NULL AND exercicio = ? AND grupo = ? AND slot = ? "
                               "ORDER BY COALESCE(ordem, id), id", (a["exercicio"], a["grupo"], a["slot"])).fetchall()
        ids = [r["id"] for r in lst]
        chaves = sorted({r["k"] for r in lst})
        if len(chaves) < len(ids):  # chaves repetidas: renumera
            chaves = sorted(r["id"] for r in lst)
        i = ids.index(aid) if aid in ids else 0
        if i > 0:
            ids[i - 1], ids[i] = ids[i], ids[i - 1]
            for k, x in zip(chaves, ids):
                conn.execute("UPDATE pc_arquivo SET ordem = ? WHERE id = ?", (k, x))
            conn.commit()
    conn.close()
    return _pc_redir(volta, "Ordem alterada.")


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
        if info["tipo"] not in PC_CERTIDOES:  # ex.: CRF do FGTS, que não é mais exigida
            os.remove(caminho)
            problemas.append(f"{a.filename}: é a CRF do FGTS, que não é mais exigida — não precisa enviar (arquivo descartado).")
            continue
        cn = info["cnpj"] or cnpj_esp
        if cnpj_esp and cn:
            mesmo = cn[:8] == cnpj_esp[:8] if info["tipo"] in ("cnd", "cndt") else cn == cnpj_esp
            if not mesmo:
                os.remove(caminho)
                problemas.append(f"{a.filename}: é do CNPJ {_pc_fmt_cnpj(cn)}, não do fornecedor {_pc_fmt_cnpj(cnpj_esp)}.")
                continue
        if info["tipo"] == "cnpj":
            _pc_fornecedor_salvar(conn, cn, origem="cartao_cnpj", sobrescrever=True, situacao=info["situacao"], **_pc_parse_cartao_cnpj(t1 or t2))
        else:
            mn = re.search(r"(?:Nome|Razão Social|Razao Social)\s*:\s*(.+)", t1 or t2 or "")
            if mn:
                _pc_fornecedor_salvar(conn, cn, origem="certidao", razao_social=re.sub(r"\(MATRIZ E FILIAIS\)", "", mn.group(1)).strip())
        conn.execute("""INSERT INTO pc_certidao (cnpj, tipo, numero, emissao, validade_ini, validade_fim, situacao, resultado, nome_original, caminho, paginas, texto, enviado_por)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                     (cn, info["tipo"], info["numero"], info["emissao"] or None, info["validade_ini"] or None, info["validade_fim"] or None,
                      info["situacao"], info["resultado"], a.filename, caminho, pags, (t1 or t2)[:20000], prof["id"]))
        ok.append(f'{PC_CERTIDOES[info["tipo"]]["curto"]} ({info["situacao"] or "?"}{", até " + _pc_br(info["validade_fim"]) if info["validade_fim"] else ""})')
    conn.commit()
    conn.close()
    return _pc_redir(url, ("Certidões recebidas: " + "; ".join(ok)) if ok else "", " · ".join(problemas))


@router.get("/prestacao-contas/fornecedor/{cnpj}")
def pc_fornecedor_json(request: Request, cnpj: str):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return JSONResponse({}, status_code=403)
    conn = _pc_db()
    f = _pc_fornecedor(conn, cnpj)
    conn.close()
    if not f:
        return JSONResponse({}, status_code=404)
    return JSONResponse({k: f[k] for k in ["cnpj"] + PC_FORN_CAMPOS})


@router.get("/prestacao-contas/fornecedores", response_class=HTMLResponse)
def pc_fornecedores(request: Request):
    """Banco de fornecedores da escola (montado sozinho a partir das notas, orçamentos e certidões)."""
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    q = _pc_sem_acento(request.query_params.get("q") or "").lower().strip()
    conn = _pc_db()
    fornecedores = conn.execute("SELECT * FROM pc_fornecedor ORDER BY razao_social").fetchall()
    compras = {}
    for r in conn.execute("SELECT fornecedor_cnpj, COUNT(*) n, SUM(valor_total) t, MAX(doc_data) u FROM pc_despesa GROUP BY fornecedor_cnpj"):
        compras[_pc_dig(r["fornecedor_cnpj"])] = r
    hoje = date.today().isoformat()
    linhas = ""
    total = 0
    for f in fornecedores:
        alvo = _pc_sem_acento(" ".join(str(f[k] or "") for k in ("cnpj", "razao_social", "nome_fantasia", "municipio"))).lower()
        if q and q not in alvo and q not in _pc_dig(alvo):
            continue
        total += 1
        c = compras.get(f["cnpj"])
        certs = ""
        for t, info in PC_CERTIDOES.items():
            _, sit = _pc_certidao_para(conn, f["cnpj"], t, hoje)
            certs += f'<span title="{info["curto"]}" style="margin-right:3px;">{"✅" if sit == "ok" else ("⏳" if sit == "falta" else "⚠️")}</span>'
        linhas += f"""<tr><td style="white-space:nowrap;">{_pc_fmt_cnpj(f['cnpj'])}</td>
          <td><strong>{html.escape(f['razao_social'] or '—')}</strong>{f"<div style='font-size:11.5px; color:var(--text-muted);'>{html.escape(f['nome_fantasia'])}</div>" if f['nome_fantasia'] else ""}</td>
          <td style="font-size:12px;">{html.escape(" · ".join(x for x in [f['endereco'], f['bairro'], (f['municipio'] or '') + ("/" + f['uf'] if f['uf'] else "")] if x and x.strip("/")))}</td>
          <td style="font-size:12px;">{html.escape(" · ".join(x for x in [f['telefone'], f['email']] if x))}</td>
          <td style="text-align:center;">{c['n'] if c else 0}</td><td style="text-align:right; white-space:nowrap;">{("R$ " + _pc_moeda(c['t'])) if c else "—"}</td>
          <td style="white-space:nowrap;">{_pc_br(c['u']) if c else "—"}</td><td style="white-space:nowrap;">{certs}</td></tr>"""
    conn.close()
    content = _pc_nav(ano, "fornecedores") + f"""
      <form class="pc-card" style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;"><input type="hidden" name="ano" value="{ano}">
        <input name="q" value="{html.escape(request.query_params.get('q') or '', quote=True)}" placeholder="Buscar por nome, CNPJ ou cidade" class="pc-in" style="max-width:360px; margin:0;">
        <button class="btn pc-mini">🔎 Buscar</button>
        <span style="font-size:12.5px; color:var(--text-muted);">{total} fornecedor(es). O cadastro se monta sozinho com as notas, os orçamentos (proponentes B e C) e as certidões —
        o Cartão CNPJ traz endereço, telefone e e-mail. Certidões de hoje: ✅ válida · ⚠️ vencida · ⏳ nunca enviada.</span></form>
      <div class="pc-card" style="padding:0; overflow-x:auto;"><table class="pc-tab"><thead><tr><th>CNPJ</th><th>Razão social</th><th>Endereço</th><th>Contato</th>
        <th>Notas</th><th style="text-align:right;">Total comprado</th><th>Última compra</th><th>Certidões</th></tr></thead>
        <tbody>{linhas or '<tr><td colspan="8" style="padding:18px; text-align:center; color:var(--text-muted);">Nenhum fornecedor ainda.</td></tr>'}</tbody></table></div>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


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
    data = _pc_extenso(d["consol_data"], True) if d["consol_data"] else "____ DE ______________ DE ______"
    prog = "PROGRAMA DINHEIRO DIRETO NA ESCOLA - PDDE"
    c = d["contas"].get(d["conta_id"])
    if c and (c["grupo"] != "basico" or c["programa"]):
        prog = _pc_programa_titulo(c["grupo"], [c])
    corpo = f"""<div class="pg paisagem">
      <div class="cons-cab"><div class="org">FUNDO NACIONAL DE DESENVOLVIMENTO DA EDUCAÇÃO<br>DIRETORIA FINANCEIRA<br>
        COORDENAÇÃO-GERAL DE CONTABILIDADE E ACOMPANHAMENTO DE PRESTAÇÃO DE CONTAS<br>{e(prog)}</div>
        <div class="tit">CONSOLIDAÇÃO DE PESQUISAS DE PREÇOS</div></div>
      <table class="az"><tr class="faixa"><td colspan="2">BLOCO I - IDENTIFICAÇÃO DA UNIDADE EXECUTORA PRÓPRIA (UEx)</td></tr>
        <tr class="rot"><td style="width:60%;">01 - Razão Social</td><td>02 - CNPJ</td></tr>
        <tr class="val"><td>{e(cfg['uex_nome'])}</td><td>{e(cfg['uex_cnpj'])}</td></tr></table>
      <table class="az"><tr class="faixa"><td colspan="3">BLOCO II - IDENTIFICAÇÃO DOS PROPONENTES (Fornecedores de produtos ou prestadores de serviços)</td></tr>
        <tr class="rot">{"".join(f'<td style="width:33.3%;">03 - Razão Social do Proponente ({l})</td>' for l in "ABC")}</tr>
        <tr class="val">{"".join(f'<td>{e(n or "")}</td>' for n in (d["fornecedor_nome"], d["prop_b_nome"], d["prop_c_nome"]))}</tr>
        <tr class="rot">{"".join(f'<td>04 - CNPJ do Proponente ({l})</td>' for l in "ABC")}</tr>
        <tr class="val">{"".join(f'<td>{e(_pc_fmt_cnpj(x) or "")}</td>' for x in (d["fornecedor_cnpj"], d["prop_b_cnpj"], d["prop_c_cnpj"]))}</tr></table>
      <table class="az"><tr class="faixa"><td colspan="5">BLOCO III - PROPOSTAS (R$ 1,00)</td></tr>
        <tr class="rot"><td style="width:13%;">05 - Comprovante</td><td>06 - Descrição dos Produtos e Serviços</td><td style="width:14%;">07 - Valor Proponente (A)</td>
          <td style="width:14%;">08 - Valor Proponente (B)</td><td style="width:14%;">09 - Valor Proponente (C)</td></tr>
        <tr class="val" style="height:16mm;"><td>{e(d['doc_tipo'] or 'NF')} {e(d['doc_numero'] or '')}</td><td style="text-align:left; font-weight:400;">{e(desc)}</td>
          <td>{_pc_moeda(va)}</td><td>{_pc_moeda(d['prop_b_valor'], '')}</td><td>{_pc_moeda(d['prop_c_valor'], '')}</td></tr></table>
      <table class="az"><tr class="faixa"><td colspan="3">BLOCO IV - AUTENTICAÇÃO</td></tr>
        <tr class="rot"><td style="width:25%;">10 - Local e Data</td><td style="width:33%;">11 - Nome do Dirigente ou do Representante Legal da UEx</td>
          <td>12 - Assinatura do Dirigente ou do Representante Legal da UEx</td></tr>
        <tr class="val" style="height:14mm;"><td>{e(cfg['municipio'].upper())}, {data}</td><td>{e((cfg['presidente_nome'] or '').upper())}</td><td></td></tr></table></div>"""
    return _pc_pagina_doc("Consolidação de Pesquisa de Preço", corpo, paisagem=True)


# ---------- justificativa de ausência de orçamentos ----------
PC_JUST_MOTIVOS = {
    "fornecedor_unico": ("Fornecedor exclusivo / único no mercado",
                         "o produto/serviço adquirido é fornecido com exclusividade pela empresa {forn}, não existindo outros fornecedores aptos a apresentar proposta para o mesmo objeto"),
    "sem_fornecedores": ("Não há outros fornecedores na região",
                         "após consulta ao comércio de {municipio} e região, não foram localizados outros fornecedores do produto/serviço com as especificações necessárias à unidade escolar"),
    "sem_resposta": ("Os fornecedores consultados não enviaram orçamento",
                     "foram solicitados orçamentos a outros fornecedores, que não apresentaram proposta formal dentro do prazo necessário à aquisição"),
    "online": ("Compra em loja virtual (preço de vitrine)",
               "a aquisição foi realizada em loja virtual, com preço público de vitrine, tendo sido comparados, no momento da compra, os preços praticados em outros sítios eletrônicos para o mesmo produto"),
    "tarifa": ("Serviço com preço público ou tabelado",
               "trata-se de serviço com preço público/tabelado (concessionária, taxa ou tarifa), não havendo possibilidade de competição entre fornecedores"),
    "urgencia": ("Situação de urgência",
                 "a aquisição foi necessária em caráter de urgência, para não comprometer o funcionamento da unidade escolar e a segurança dos estudantes e servidores, não havendo tempo hábil para a obtenção de três orçamentos"),
    "outro": ("Outro motivo (escrever)", "________________________________________________"),
}
_PC_NUM_EXT = {1: "um", 2: "dois"}


def _pc_n_orcamentos(d) -> int:
    return 1 + (1 if (d.get("prop_b_nome") or "").strip() else 0) + (1 if (d.get("prop_c_nome") or "").strip() else 0)


def _pc_just_sugerida(d, conta_nome: str, cfg: dict, motivo: str) -> str:
    n = _pc_n_orcamentos(d)
    tmpl = PC_JUST_MOTIVOS.get(motivo, PC_JUST_MOTIVOS["outro"])[1]
    mot = tmpl.format(forn=d.get("fornecedor_nome") or "____", municipio=cfg.get("municipio") or "")
    objeto = (d.get("especificacao") or "").split("|")[-1].strip() or "materiais/serviços"
    return (f"Justificamos que, para a aquisição de {objeto.lower()}, documentada pela {d.get('doc_tipo') or 'NF'} nº {d.get('doc_numero') or '____'}"
            f", de {_pc_br(d.get('doc_data')) or '__/__/____'}, emitida por {d.get('fornecedor_nome') or '____'} (CNPJ {_pc_fmt_cnpj(d.get('fornecedor_cnpj'))}), "
            f"no valor de R$ {_pc_moeda(d.get('valor_total'))}, paga com recursos do {conta_nome}, "
            f"{'foi obtido apenas um orçamento' if n <= 1 else ('foram obtidos apenas dois orçamentos' if n == 2 else f'foram obtidos {n} orçamentos')}"
            f", pelo seguinte motivo: {mot}.\n\n"
            "Ressaltamos que o preço contratado é compatível com o praticado no mercado, atendendo ao princípio da economicidade, "
            "e que a escolha do fornecedor foi aprovada pelo Conselho Comunitário Escolar.")


@router.get("/prestacao-contas/despesas/{did}/justificativa", response_class=HTMLResponse)
def pc_doc_justificativa(request: Request, did: int):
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
    c = d["contas"].get(d["conta_id"])
    conta_nome = _pc_nome_conta(c) if c else "PDDE"
    texto = (d.get("just_texto") or "").strip() or _pc_just_sugerida(d, conta_nome, cfg, d.get("just_motivo") or "outro")
    paragrafos = "".join(f'<p style="text-indent:15mm; margin:0 0 4mm;">{e(p.strip())}</p>' for p in texto.split("\n") if p.strip())
    data = _pc_extenso(d.get("just_data") or d.get("consol_data") or "") or "____ de ______________ de ______"
    tes = cfg.get("cce_tesoureiro") or ""
    ass2 = (f'<div class="ass">Tesoureiro(a) do CCE<div style="height:18mm;"></div><div class="linha"></div><strong>{e(_pc_titulo(tes))}</strong></div>' if tes else "")
    corpo = f"""<div class="pg">{_pc_cab_cce(cfg)}
      <div class="centro" style="font-weight:700; font-size:14pt; margin-bottom:2mm;">JUSTIFICATIVA</div>
      <div class="centro" style="font-weight:700; font-size:10.5pt; margin-bottom:8mm;">Apresentação de menos de três orçamentos — {e(conta_nome)} / {d['exercicio']}</div>
      <table class="t" style="font-size:9.5pt; margin-bottom:8mm;">
        <tr><td style="width:24%;"><b>Documento</b></td><td>{e(d['doc_tipo'] or 'NF')} nº {e(d['doc_numero'] or '')} — emissão {_pc_br(d['doc_data'])}</td></tr>
        <tr><td><b>Fornecedor</b></td><td>{e(d['fornecedor_nome'] or '')} — CNPJ {e(_pc_fmt_cnpj(d['fornecedor_cnpj']))}</td></tr>
        <tr><td><b>Objeto</b></td><td>{e(d['especificacao'] or '')}</td></tr>
        <tr><td><b>Valor</b></td><td>R$ {_pc_moeda(d['valor_total'])}</td></tr>
        <tr><td><b>Orçamentos obtidos</b></td><td>{_pc_n_orcamentos(d)}</td></tr></table>
      <div class="txt" style="line-height:1.9;">{paragrafos}</div>
      <div class="centro" style="margin:12mm 0 4mm;">{e(cfg['municipio'])}, {data}.</div>
      <div style="display:flex; justify-content:space-around; gap:10mm; margin-top:8mm;">{_pc_ass_presidente(cfg)}{ass2}</div></div>"""
    return _pc_pagina_doc("Justificativa de orçamentos", corpo)


def _pc_doc_de(conn, ano, contas_sel, cfg, titulo_prog) -> str:
    """Demonstrativo da Execução da Receita e da Despesa — no desenho da planilha do FNDE (15 itens por página)."""
    e = html.escape
    t = _pc_totais_conta(conn, ano, contas_sel)
    linhas = t["linhas"]
    paginas = [linhas[i:i + 15] for i in range(0, len(linhas), 15)] or [[]]
    v = lambda k: _pc_moeda(t[k])
    out = ""
    n = 0
    for pag in paginas:
        itens = ""
        for l in pag:
            n += 1
            d = l["despesa"]
            itens += (f'<tr class="it"><td class="c">{n}</td><td>{e(d["fornecedor_nome"] or "")}</td><td class="c">{e(_pc_fmt_cnpj(d["fornecedor_cnpj"]))}</td>'
                      f'<td>{e(d["especificacao"] or "")}</td><td class="c">FNDE</td><td class="c">{l["natureza"]}</td><td class="c">{e(d["doc_tipo"] or "NF")}</td>'
                      f'<td class="c">{e(d["doc_numero"] or "")}</td><td class="c">{_pc_br(d["doc_data"])}</td><td class="c">{e(d["pag_numero"] or "-")}</td>'
                      f'<td class="c">{_pc_br(d["pag_data"])}</td><td style="text-align:right;">{_pc_moeda(l["valor"])}</td></tr>')
        itens += "".join('<tr class="it">' + "<td>&nbsp;</td>" * 12 + "</tr>" for _ in range(15 - len(pag)))
        out += f"""<div class="pg paisagem">{_pc_cab_fnde("DEMONSTRATIVO DA EXECUÇÃO DA RECEITA E DA DESPESA E DE PAGAMENTOS EFETUADOS")}
          <div class="blk">Bloco 1 - Identificação</div>
          <table class="fn"><tr><td colspan="3"><span class="l">01 - Programa / Ação</span><span class="v">{e(titulo_prog)}</span></td><td style="width:16%;"><span class="l">02 - Exercício</span><span class="v">{ano}</span></td></tr>
            <tr><td colspan="3"><span class="l">03 - Nome</span><span class="v">{e(cfg['uex_nome'])}</span></td><td><span class="l">04 - Número do CNPJ</span><span class="v">{e(cfg['uex_cnpj'])}</span></td></tr>
            <tr><td colspan="2"><span class="l">05 - Endereço</span><span class="v">{e(cfg['endereco'])}</span></td><td style="width:18%;"><span class="l">06 - Município</span><span class="v">{e(cfg['municipio'])}</span></td><td><span class="l">07 - UF</span><span class="v">{e(cfg['uf_extenso'])}</span></td></tr></table>
          <div class="blk">Bloco 2 - Síntese da Execução da Receita e da Despesa</div>
          <table class="fn"><tr><th colspan="2">08 - Saldo Reprogramado do Exercício Anterior</th><th colspan="2">09 - Valor Creditado pelo FNDE no Exercício</th><th colspan="2">10 - Recursos Próprios</th><th colspan="2">11 - Rendimento da Aplicação Financeira</th><th colspan="2">12 - Devolução de Recursos ao FNDE</th></tr>
            <tr>{"<th>Custeio</th><th>Capital</th>" * 5}</tr>
            <tr><td class="n">{v('saldo_ant_c')}</td><td class="n">{v('saldo_ant_k')}</td><td class="n">{v('credito_c')}</td><td class="n">{v('credito_k')}</td><td class="n">{v('proprios_c')}</td><td class="n">{v('proprios_k')}</td><td class="n">{v('rend_c')}</td><td class="n">{v('rend_k')}</td><td class="n">{v('devol_c')}</td><td class="n">{v('devol_k')}</td></tr>
            <tr><th colspan="2">13 - Valor Total da Receita</th><th colspan="2">14 - Valor da Despesa</th><th colspan="2">15 - Saldo a Reprogramar</th><th colspan="2">16 - Saldo Devolvido</th><th>17 - Período de Execução</th><th>18 - Nº de Escolas Atendidas</th></tr>
            <tr>{"<th>Custeio</th><th>Capital</th>" * 4}<th></th><th></th></tr>
            <tr><td class="n">{v('receita_c')}</td><td class="n">{v('receita_k')}</td><td class="n">{v('desp_c')}</td><td class="n">{v('desp_k')}</td><td class="n">{v('reprog_c')}</td><td class="n">{v('reprog_k')}</td><td class="n">{v('saldo_devolvido_c')}</td><td class="n">{v('saldo_devolvido_k')}</td>
              <td class="c" style="font-weight:700;">01/01/{ano} a 31/12/{ano}</td><td class="c" style="font-weight:700;">1</td></tr>
            <tr><td colspan="2" class="n" style="text-align:center;">{_pc_moeda(t['receita_c'] + t['receita_k'])}</td><td colspan="2" class="n" style="text-align:center;">{_pc_moeda(t['desp_c'] + t['desp_k'])}</td>
              <td colspan="2" class="c" style="font-size:7pt;">Saldo em 31/12/{ano}: <b>{_pc_moeda(t['saldo_extrato']) if t['saldo_extrato'] is not None else '—'}</b></td><td colspan="4"></td></tr></table>
          <div class="blk">Bloco 3 - Identificação</div>
          <table class="fn"><tr><th rowspan="2" style="width:3.5%;">19 - Item</th><th rowspan="2" style="width:19%;">20 - Nome do Favorecido</th><th rowspan="2" style="width:11%;">21 - CNPJ ou CPF</th><th rowspan="2">22 - Especificações dos Bens / Serviços</th>
              <th rowspan="2" style="width:5%;">23 - Origem</th><th rowspan="2" style="width:5.5%;">24 - Natureza da Despesa</th><th colspan="3">25 - Documento</th><th colspan="2">26 - Pagamento</th><th rowspan="2" style="width:8%;">27 - Valor da Despesa</th></tr>
            <tr><th style="width:3.5%;">Tipo</th><th style="width:6%;">Nº</th><th style="width:6.5%;">Data</th><th style="width:6.5%;">Nº Ch/OP</th><th style="width:6.5%;">Data</th></tr>
            {itens}
            <tr><td></td><td><b>TOTAL</b></td><td colspan="9"></td><td class="n">{_pc_moeda(sum(l['valor'] for l in pag))}</td></tr></table>
          <div class="blk">Bloco 4 - Identificação</div>
          <table class="fn"><tr><td style="width:34%; height:11mm; vertical-align:bottom; font-size:9pt;">{e(cfg['municipio'])}, 31 de dezembro de {ano}.</td>
            <td style="vertical-align:bottom; text-align:center;"><b style="font-size:9pt;">{e((cfg['presidente_nome'] or '').upper())}</b><span class="l">Presidente do CCE</span></td>
            <td style="width:30%; vertical-align:bottom; text-align:center;"><span class="l">Assinatura</span></td></tr></table></div>"""
    return out


def _pc_rol_linhas(texto: str) -> list:
    """Cada linha do Rol: 'Descrição ; Unidade ; Quantidade' (unidade e quantidade opcionais → '-')."""
    out = []
    for l in (texto or "").splitlines():
        if not l.strip():
            continue
        p = [x.strip() for x in l.split(";")]
        out.append((p[0], (p[1] if len(p) > 1 and p[1] else "-"), (p[2] if len(p) > 2 and p[2] else "-")))
    return out


@router.get("/prestacao-contas/doc/{tipo}", response_class=HTMLResponse)
def pc_doc(request: Request, tipo: str):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    if tipo == "ata":
        return pc_doc_ata(request)
    if tipo == "ata_alt":
        return pc_doc_ata_alt(request)
    ano = _pc_ano(request)
    grupo = request.query_params.get("grupo") or "basico"
    if grupo not in PC_GRUPOS:
        grupo = "basico"
    conn = _pc_db()
    cfg = _pc_config(conn)
    contas = _pc_contas(conn, ano, grupo)
    e = html.escape
    data31 = f"{cfg['municipio']}, 31 de dezembro de {ano}"
    prog_txt = {"basico": f"PDDE/{ano}", "qualidade": f"PDDE QUALIDADE/{ano}", "equidade": f"PDDE EQUIDADE/{ano}"}[grupo]
    progs = ", ".join(c["programa"] for c in contas if c["programa"])
    paisagem = False
    if tipo == "ca":
        corpo = f"""<div class="pg">{_pc_cab_cce(cfg)}
          <p style="margin:0 0 16mm;">Ao Exmo Sr. Prefeito Municipal</p>
          <p class="txt" style="margin:0;">Cumpre-nos apresentar a V.Exa. a necessária prestação de contas relativa aos recursos financeiros repassados pelo FUNDO NACIONAL DE
          DESENVOLVIMENTO DA EDUCAÇÃO/FNDE, através do Programa <b>DINHEIRO DIRETO NA ESCOLA – {e(prog_txt)}</b>{f" ({e(progs)})" if progs else ""} anexando para tanto, todos os comprovantes
          das receitas e despesas, neste período.</p>
          <p class="centro" style="margin:22mm 0 26mm;">{e(data31)}</p>
          {_pc_ass_presidente(cfg)}</div>"""
        titulo = "Carta de Apresentação"
    elif tipo == "pa":
        membros = [l.split(";") for l in (cfg["conselho_fiscal"] or "").splitlines() if l.strip()]
        linhas = "".join(f'<tr><td class="centro" style="border:none; border-right:1px solid #000; border-bottom:1px solid #000; width:7%; vertical-align:bottom;"><b>{n:02d}</b></td>'
                         f'<td class="centro" style="height:10mm;">{e(m[0].strip())}</td><td class="centro">{e(m[1].strip() if len(m) > 1 else "")}</td><td></td></tr>'
                         for n, m in enumerate(membros, 1)) or '<tr><td style="border:none;"></td><td colspan="3" class="centro" style="height:10mm;">(cadastre o Conselho Fiscal em Dados da UEx)</td></tr>'
        corpo = f"""<div class="pg">{_pc_cab_cce(cfg)}
          <div class="centro" style="font-weight:700; font-size:15pt; margin:-4mm 0 8mm;">PARECER</div>
          <p class="txt" style="text-indent:16mm; margin:0;">O <b>Conselho Comunitário Escolar da {e(_pc_titulo(cfg['escola_nome']))}</b> em reunião realizada na respectiva Unidade Educacional analisou toda a
          documentação relativa aos recursos financeiros repassados pelo Fundo Nacional de Desenvolvimento da Educação, através do <b>Programa Dinheiro Direto na Escola/{e(prog_txt)}</b>{f" ({e(progs)})" if progs else ""},
          e como não encontrou nenhuma irregularidade decidiu pela aprovação da presente prestação de contas.</p>
          <p class="centro" style="margin:6mm 0 22mm;">{e(data31)}</p>
          <div class="centro" style="font-weight:700; font-size:10pt; margin-bottom:5mm;">Conselho Fiscal Membros Efetivos</div>
          <table class="t" style="font-size:9.5pt;"><tr><td style="border:none; border-right:1px solid #000;"></td><th>NOME COMPLETO</th><th style="width:22%;">CPF</th><th style="width:27%;">ASSINATURA</th></tr>{linhas}</table></div>"""
        titulo = "Parecer do Conselho Fiscal"
    elif tipo == "rol":
        r = conn.execute("SELECT * FROM pc_rol WHERE exercicio = ? AND grupo = ?", (ano, grupo)).fetchone()
        itens = _pc_rol_linhas(r["especificacao"] if r else "")
        raz = (r["razoes"] if r else "") or ""
        ld = (r["local_data"] if r else "") or f"{cfg['municipio']}, ____ de ______________ de {ano}"
        linhas = "".join(f'<tr><td>{e(a)}</td><td class="c">{e(b)}</td><td class="c">{e(c)}</td></tr>' for a, b, c in itens)
        linhas += "".join('<tr><td>&nbsp;</td><td class="c"></td><td class="c"></td></tr>' for _ in range(max(0, 12 - len(itens))))
        esf = (cfg.get("esfera") or "").lower()
        marca = lambda k: f'<span class="chk">{"X" if esf.startswith(k) else ""}</span>'
        corpo = f"""<div class="pg"><img class="rol-logo" src="{PC_LOGO_ROL}" alt="FNDE — Programa Dinheiro Direto na Escola (PDDE) — Rol de Materiais, Bens e/ou Serviços Prioritários">
          <div class="rol-bt">Bloco 1 - Identificação da Escola</div>
          <div class="rol-cx"><div style="display:flex; gap:2mm;"><div style="width:28mm;"><span class="l">01 - Código Censo</span><div class="b">{e(cfg['codigo_censo'])}</div></div>
              <div style="flex:1;"><span class="l">02 - Nome</span><div class="b">{e(cfg['escola_nome'])}</div></div></div>
            <div style="display:flex; gap:2mm; margin-top:1.5mm;"><div style="width:12mm;"><span class="l">03 - UF</span><div class="b">{e(cfg['uf'])}</div></div>
              <div style="flex:1;"><span class="l">04 - Município</span><div class="b">{e(cfg['municipio'].upper())}</div></div>
              <div style="width:62mm;"><span class="l">05 - Esfera Administrativa</span><div style="font-size:8pt; padding-top:1mm;">{marca("munic")}Municipal {marca("estad")}Estadual {marca("distr")}Distrital</div></div></div></div>
          <div class="rol-bt">Bloco 2 - Especificação dos Materiais, Bens e/ou Serviços Prioritários</div>
          <div class="rol-cx"><table class="rol"><tr><td>06 - Descrição</td><td class="c">07 - Unidade</td><td class="c">08 - Quantidade</td></tr>{linhas}</table></div>
          <div class="rol-bt">Bloco 3 - Razões que Determinaram as Prioridades</div>
          <div class="rol-cx"><div class="b" style="min-height:42mm; font-size:9pt; white-space:pre-wrap; line-height:1.45; padding:3mm;">{e(raz)}</div></div>
          <div class="rol-bt">Bloco 4 - Responsabilização</div>
          <div class="rol-cx" style="display:flex; gap:2mm;"><div style="flex:1;"><span class="l">09 - Local e Data</span><div class="b" style="min-height:14mm; padding-top:4mm;">{e(ld)}</div></div>
            <div style="flex:1;"><span class="l">10 - Nome e Assinatura do(a) Diretor(a) da Escola</span><div class="b" style="min-height:14mm; font-size:8pt;">Nome: {e((cfg['diretor_nome'] or cfg['presidente_nome'] or '').upper())}<br><br>Assinatura: ______________________________________</div></div></div>
          <div style="font-family:'Times New Roman', Times, serif; font-weight:700; font-size:9pt; margin-top:3mm; line-height:1.4;">Este formulário deve ser preenchido em 2 (duas) vias, com a seguinte destinação:<br>
            1ª via – para arquivo na Prefeitura Municipal (PM), Secretaria Estadual ou Distrital de Educação (SEDUC) ou Unidade Executora Própria (UEx)<br>2ª via – para arquivo na escola beneficiada</div></div>"""
        titulo = "Rol de Materiais"
    elif tipo in ("rb", "td"):
        bens = _pc_bens(conn, ano, grupo)
        desc_bens = _pc_desconto_bens(conn, ano, grupo, bens)
        total = sum(b["item"]["vtotal"] or 0 for b in bens) - desc_bens
        pres = e((cfg['presidente_nome'] or '').upper()) + (f" - CPF: {e(cfg['presidente_cpf'])}" if cfg['presidente_cpf'] else "")
        if tipo == "rb":
            paisagem = True
            linhas = "".join(f'<tr class="it"><td class="c">{e(b["despesa"]["doc_tipo"] or "NF")}</td><td class="c">{e(b["despesa"]["doc_numero"] or "")}</td><td class="c">{_pc_br(b["despesa"]["doc_data"])}</td>'
                             f'<td>{e(b["item"]["descricao"] or "")}</td><td class="c">{_pc_qtd(b["item"]["qtd"])}</td><td style="text-align:right;">{_pc_moeda(b["item"]["vunit"])}</td><td style="text-align:right;">{_pc_moeda(b["item"]["vtotal"])}</td></tr>' for b in bens)
            linhas += "".join('<tr class="it">' + "<td>&nbsp;</td>" * 7 + "</tr>" for _ in range(max(0, 11 - len(bens))))
            corpo = f"""<div class="pg paisagem">{_pc_cab_fnde("RELAÇÃO DE BENS ADQUIRIDOS OU PRODUZIDOS")}
              <div class="blk">Bloco 1 - Identificação</div>
              <table class="fn"><tr><td colspan="2"><span class="l">01 - Programa - Ação</span><span class="v">{e(_pc_programa_titulo(grupo, contas).replace(" - PDDE", " / PDDE"))}</span></td><td style="width:22%;"><span class="l">02 - Exercício</span><span class="v">{ano}</span></td></tr>
                <tr><td colspan="2"><span class="l">03 - Nome</span><span class="v">{e(cfg['uex_nome'])}</span></td><td><span class="l">04 - Número do CNPJ</span><span class="v">{e(cfg['uex_cnpj'])}</span></td></tr>
                <tr><td><span class="l">05 - Endereço</span><span class="v">{e(cfg['endereco'])}</span></td><td style="width:22%;"><span class="l">06 - Município</span><span class="v">{e(cfg['municipio'])}</span></td><td><span class="l">07 - UF</span><span class="v">{e(cfg['uf'])}</span></td></tr></table>
              <div class="blk">Bloco 2 - Identificação dos Bens Adquiridos ou Produzidos</div>
              <table class="fn"><tr><th colspan="3">08 - DOCUMENTO</th><th rowspan="2">09 - ESPECIFICAÇÃO DOS BENS</th><th rowspan="2" style="width:9%;">10 - QUANTIDADE</th><th colspan="2">11 - VALOR ( R$ 1,00 )</th></tr>
                <tr><th style="width:5%;">TIPO</th><th style="width:8%;">NÚMERO</th><th style="width:8%;">DATA</th><th style="width:10%;">UNITÁRIO</th><th style="width:10%;">TOTAL</th></tr>
                {linhas}<tr><td colspan="6" style="text-align:right; font-weight:700;">DESCONTO</td><td class="n">{_pc_moeda(desc_bens) if desc_bens else ""}</td></tr>
                <tr><td colspan="6" style="font-weight:700;">12 - TOTAL</td><td class="n">{_pc_moeda(total)}</td></tr></table>
              <div class="blk">Bloco 3 - Autenticação</div>
              <table class="fn"><tr><td style="width:34%; height:12mm; vertical-align:bottom; font-size:9pt;">{e(cfg['municipio'])}, 31 de dezembro de {ano}.</td>
                <td style="vertical-align:bottom; text-align:center;"><b style="font-size:7.5pt;">{pres}</b><span class="l" style="font-size:8pt;">Presidente do CCE / APP</span></td>
                <td style="width:30%; vertical-align:bottom; text-align:center;"><div style="border-top:1px solid #000; margin:0 6mm;"></div><span class="l" style="font-size:8pt;">Assinatura</span></td></tr></table></div>"""
            titulo = "Relação de Bens"
        else:
            linhas = "".join(f'<tr class="it"><td class="c">{n}</td><td>{e(b["item"]["descricao"] or "")}</td><td class="c">{_pc_qtd(b["item"]["qtd"])}</td><td class="c">{e(b["despesa"]["doc_numero"] or "")}</td>'
                             f'<td class="c">{_pc_br(b["despesa"]["doc_data"])}</td><td style="text-align:right;">{_pc_moeda(b["item"]["vunit"])}</td><td style="text-align:right;">{_pc_moeda(b["item"]["vtotal"])}</td></tr>' for n, b in enumerate(bens, 1))
            linhas += "".join('<tr class="it">' + "<td>&nbsp;</td>" * 7 + "</tr>" for _ in range(max(0, 17 - len(bens))))
            data_td = request.query_params.get("data") or ""
            data_txt = (f"{cfg['municipio']}, {_pc_extenso(_pc_data_iso(data_td))}." if _pc_data_iso(data_td) else f"{cfg['municipio']}, ____ de ______________ de {ano}.")
            corpo = f"""<div class="pg"><div class="centro" style="font-size:8.5pt; margin-bottom:12mm;">TERMO DE DOAÇÃO</div>
              <p class="centro" style="font-size:9.5pt; line-height:1.4; margin:0 0 6mm;">Pelo presente intrumento o <b>Conselho Comunitário Escolar da {e(_pc_titulo(cfg['escola_nome']))}</b> faz, em conformidade com a legislação aplicável ao
              <b>Programa Dinheiro Direto na Escola - PDDE</b> e demais normas pertinentes à matéria, a doação do(s) bem(ns), conforme discriminado(s) abaixo, adquirido(s) ou produzido(s)
              com recursos do referido Programa, ao(à) SME/PMVR para que seja(m) tombado(s) e incorporado(s) ao seu patrimônio e destinado(s) à escola acima identificada, à qual cabe a
              responsabilidade pela guarda e conservação do(s) mesmo(s).</p>
              <table class="fn"><tr><th rowspan="2" style="width:6%; font-weight:700;">Nº. ORD</th><th rowspan="2" style="font-weight:700;">DESCRIÇÃO DO BEM</th><th rowspan="2" style="width:7%; font-weight:700;">QTDE.</th>
                  <th colspan="2" style="font-weight:700;">NOTA FISCAL</th><th colspan="2" style="font-weight:700;">VALOR</th></tr>
                <tr><th style="width:10%; font-weight:700;">Nº</th><th style="width:11%; font-weight:700;">DATA</th><th style="width:11%; font-weight:700;">UNITÁRIO</th><th style="width:11%; font-weight:700;">TOTAL</th></tr>
                {linhas}<tr><td colspan="6" style="text-align:right; font-weight:700;">DESCONTO</td><td class="n">{_pc_moeda(desc_bens) if desc_bens else ""}</td></tr>
                <tr><td colspan="6" style="font-weight:700;">12 - TOTAL</td><td class="n">{_pc_moeda(total)}</td></tr></table>
              <div class="blk" style="margin-top:3mm;">Bloco 4 - Identificação</div>
              <table class="fn"><tr><td style="width:36%; height:13mm; vertical-align:bottom; font-size:9pt;">{e(data_txt)}</td>
                <td style="vertical-align:bottom; text-align:center;"><b style="font-size:7pt;">{pres}</b><span class="l" style="font-size:8pt;">Presidente do CCE / APP</span></td>
                <td style="width:28%; vertical-align:bottom; text-align:center;"><div style="border-top:1px solid #000; margin:0 4mm;"></div><span class="l" style="font-size:8pt;">Assinatura</span></td></tr></table>
              <div class="no-print" style="position:static; background:none; color:#555; font-size:10px; padding:2mm 0;">A data do termo deve coincidir com a data de envio ao Patrimônio, dentro do ano de execução (manual 13.1).
                Para colocar a data: acrescente <code>&amp;data=dd/mm/aaaa</code> no endereço desta página.</div></div>"""
            titulo = "Termo de Doação"
    elif tipo == "de":
        conta = request.query_params.get("conta") or ""
        sel = [c for c in contas if str(c["id"]) == conta] if conta.isdigit() else contas
        if not sel:
            conn.close()
            return HTMLResponse("<p style='font-family:Arial; padding:20px;'>Cadastre as contas deste grupo primeiro.</p>")
        corpo = _pc_doc_de(conn, ano, sel, cfg, _pc_programa_titulo(grupo, sel))
        titulo, paisagem = "Demonstrativo de Execução", True
    else:
        conn.close()
        return HTMLResponse("Documento desconhecido.", status_code=404)
    conn.close()
    return _pc_pagina_doc(titulo, corpo, paisagem=paisagem)


def pc_doc_ata(request: Request):
    ano = _pc_ano(request)
    conn = _pc_db()
    cfg = _pc_config(conn)
    ata = conn.execute("SELECT * FROM pc_ata WHERE exercicio = ?", (ano,)).fetchone()
    vals = _pc_ata_valores(conn, ano)
    conn.close()
    e = html.escape
    m = lambda v: f"R$ {_pc_moeda(v)}"
    b = lambda s: f"{e(_pc_titulo(s))}" if s else "________________________"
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
        partes.append(f"No <b>PDDE Básico</b> iniciamos o ano com saldo de {m(v['saldo_ant_c'])} de custeio e {m(v['saldo_ant_k'])} de capital. Foram creditados nesta conta o valor de "
                      f"{m(v['credito_c'])} de custeio e {m(v['credito_k'])} de capital. Ao longo do exercício, foram debitados desta conta os valores de {m(v['desp_c'])} de custeio e "
                      f"{m(v['desp_k'])} de capital, destinados à aquisição de: {e(aq or '________________')}. Ficando reprogramado para o próximo ano o valor de {m(v['reprog_c'])} de custeio "
                      f"e {m(v['reprog_k'])} de capital, além dos rendimentos que serão inseridos após o fechamento do extrato do fundo de investimento do mês de dezembro.")
    if "qualidade" in vals:
        v = vals["qualidade"]
        aq = (ata["aquis_qualidade"] if ata and ata["aquis_qualidade"] else v["aquis_padrao"])
        progs = (ata["programas_qualidade"] if ata and ata["programas_qualidade"] else v["programas"])
        partes.append(f"No <b>PDDE Qualidade</b> o saldo inicial foi de {m(v['saldo_ant_c'])} de custeio e {m(v['saldo_ant_k'])} de capital. Foram creditados nesta conta o valor de "
                      f"{m(v['credito_c'])} de custeio e {m(v['credito_k'])} de capital referente ao programa {e(progs or '________________')}, até o presente momento. Ao longo do exercício, "
                      f"foram debitados desta conta os valores de {m(v['desp_c'])} de custeio e {m(v['desp_k'])} de capital para aquisição de: {e(aq or '________________')}. Ficando reprogramado "
                      f"para o próximo ano o valor de {m(v['reprog_c'])} de custeio e {m(v['reprog_k'])} de capital, além dos rendimentos que serão inseridos após o fechamento do extrato do "
                      f"fundo de investimento do mês de dezembro.")
    if "equidade" in vals:
        v = vals["equidade"]
        aq = (ata["aquis_equidade"] if ata and ata["aquis_equidade"] else v["aquis_padrao"])
        partes.append(f"No <b>PDDE Equidade</b> o saldo inicial foi de {m(v['saldo_ant_c'])} de custeio e {m(v['saldo_ant_k'])} de capital. Ao longo do exercício, foram debitados desta conta os "
                      f"valores de {m(v['desp_c'])} de custeio e {m(v['desp_k'])} de capital para aquisição de: {e(aq or '________________')}. Ficando reprogramado para o próximo ano o valor de "
                      f"{m(v['reprog_c'])} de custeio e {m(v['reprog_k'])} de capital, além dos rendimentos que serão inseridos após o fechamento do extrato do fundo de investimento do mês de dezembro.")
    nomes_prog = {"basico": "Programa Dinheiro Direto na Escola (PDDE)", "qualidade": "PDDE QUALIDADE", "equidade": "PDDE EQUIDADE"}
    progs_txt = ", ".join(nomes_prog[g] for g in vals) or "Programa Dinheiro Direto na Escola (PDDE)"
    if len(vals) > 1:
        progs_txt = ", ".join(nomes_prog[g] for g in list(vals)[:-1]) + " e " + nomes_prog[list(vals)[-1]]
    assinaturas = [(cfg['presidente_nome'], 'Presidente'), (cfg['cce_vice'], 'Vice-presidente'), (cfg['cce_tesoureiro'], 'Tesoureiro(a)'),
                   (cfg['cce_secretario'], 'Secretário(a)')] + [(x, 'Membro') for x in membros]
    corpo = f"""<div class="pg"><div class="ata centro" style="font-weight:700; font-size:12pt; text-align:center; margin:4mm 0 5mm;">ATA DE FECHAMENTO ANUAL – EXERCÍCIO DE {ano}</div>
      <div class="ata centro" style="font-weight:700; font-size:10pt; text-align:center; margin-bottom:5mm;">Programa Dinheiro Direto na Escola - PDDE e Ações Integradas</div>
      <div class="ata">Aos {dia} dias do mês de {mes} do ano de {an}, às {e(ata['hora']) if ata and ata['hora'] else '_____'} horas, reuniram-se nas dependências da
      {e(_pc_titulo(cfg['escola_nome']))}, situada à {e(_pc_titulo(cfg['endereco']))}, {e(cfg['municipio'])}/{e(cfg['uf'])}, os membros do Conselho Comunitário Escolar, a saber: {pessoas},
      para apresentação da prestação de contas dos recursos do {e(progs_txt)}, referentes ao exercício de {ano}. {" ".join(partes)}
      Após análise dos documentos apresentados – incluindo demonstrativos financeiros, notas fiscais, orçamentos, consolidação da pesquisa de preços, relação de bens, termos de doação,
      comprovantes de pagamento, extratos bancários, ata do Conselho Comunitário Escolar (que aprovou as aquisições e o plano de aplicação dos recursos) e relatório fotográfico, quando aplicável –
      o Conselho Comunitário Escolar manifestou concordância com as informações e aprovou o fechamento anual da prestação de contas dos recursos do PDDE e Ações Integradas, referentes ao
      exercício de {ano}. Nada mais havendo a tratar, a presente ata foi lavrada, lida e aprovada pelos membros presentes, sendo assinada por todos para que produza os efeitos legais.</div>
      <div class="ata-ass">{"".join(f'<div>{e(_pc_titulo(n)) if n else "&nbsp;"}<br><span style="font-size:9pt;">{f}</span></div>' for n, f in assinaturas)}</div></div>"""
    return _pc_pagina_doc("Ata de Fechamento Anual", corpo)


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
    for tipo in PC_CERTIDOES:  # Cartão CNPJ, CND Federal, CNDT (a CRF do FGTS não é mais exigida)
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
    _todos = _pc_arquivos(conn, exercicio=ano, grupo="todos")
    ata_arqs = _todos.get("ata", [])
    alt_arqs = _todos.get("ata_alt", [])
    tem_alt = any((d.get("rol_destino") or _pc_rol_sugestao(conn, d)[0]) == "ata" for d in _pc_despesas(conn, ano, grupo))
    rol = conn.execute("SELECT * FROM pc_rol WHERE exercicio = ? AND grupo = ?", (ano, grupo)).fetchone()
    ata = conn.execute("SELECT * FROM pc_ata WHERE exercicio = ?", (ano,)).fetchone()
    vals = _pc_ata_valores(conn, ano)
    desps = _pc_despesas(conn, ano, grupo)
    bens = _pc_bens(conn, ano, grupo)
    n_pend = sum(1 for d in desps if any(n == "erro" for n, _ in _pc_pendencias_despesa(conn, d)))
    conn.close()
    gera = {"ca": "ca", "pa": "pa", "rol": "rol", "rb": "rb", "td": "td", "ata": "ata"}

    def slot(slot, rot, ger=None, extra=""):
        lst = ata_arqs if slot == "ata" else (alt_arqs if slot == "ata_alt" else ga.get(slot, []))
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
    slots_html += slot("ext_cc", "8_ext_cc.pdf — Extrato da conta corrente (jan a 31/dez) — dá para montar sozinho na aba 🏦 Extrato da conta, subindo os extratos mensais")
    slots_html += slot("ext_fi", "9_ext_fi.pdf — Extrato do fundo de investimento (jan a 31/dez) — dá para montar sozinho na aba 📈 Rendimentos, subindo os extratos mensais")
    slots_html += slot("ata", "10_ata_fechamento_anual.pdf — Ata (uma só, vai em todas as contas)", f"/prestacao-contas/doc/ata?ano={ano}")
    if tem_alt or alt_arqs:
        slots_html += slot("ata_alt", "11_ata_alteracao_planejamento.pdf — Ata de alteração do planejamento (itens fora do Rol)", f"/prestacao-contas/doc/ata_alt?ano={ano}")
        slots_html += slot("outro", "12_…pdf — Demais documentos (cada um vira 12_nome, 13_nome…)")
    else:
        slots_html += slot("outro", "11_…pdf — Demais documentos (cada um vira 11_nome, 12_nome…)")
    abas = "".join(f'<a href="?ano={ano}&grupo={g}" class="btn{" btn-primary" if g == grupo else ""}">{n}</a>' for g, n in PC_GRUPOS.items())
    e = lambda v: html.escape(str(v or ""), quote=True)
    aq_pad = vals.get(grupo, {}).get("aquis_padrao", "")
    _vistos = []
    for l in (vals.get(grupo, {}).get('linhas') or []):
        x = (l['despesa']['especificacao'] or '').strip()
        if x and x not in _vistos:
            _vistos.append(x)
    itens_rol = "\n".join(f"{x} ; - ; -" for x in _vistos)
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
        <p style="font-size:12.5px; margin:0 0 6px; color:var(--text-muted);">É feito no início do ano (manual item 2). Itens do rol que não forem comprados devem ser justificados em ata.
        Para montar o Rol só com o que foi planejado e mandar o resto para a <strong>ata de alteração do planejamento</strong>, use a aba <a href="/prestacao-contas/planejamento?ano={ano}">🧭 Rol e planejamento</a>.</p>
        <div class="pc-grid"><label style="grid-column:1/-1;">Bloco 2 — Especificação dos materiais, bens e/ou serviços prioritários
          <span style="font-weight:400; font-size:12px; color:var(--text-muted);">— um item por linha, no formato <code>Descrição ; Unidade ; Quantidade</code> (unidade e quantidade podem ficar em branco: sai “-”, como no modelo)</span>
          <textarea name="especificacao" rows="8" id="pc-rol-esp" placeholder="Robótica | Item para acondicionamento de robôs ; - ; -">{html.escape(rol['especificacao'] if rol else '')}</textarea></label>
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
    validos = {s for s, _, _ in PC_SLOTS_GRUPO} | {"de_cons", "ata_alt"}
    if grupo not in PC_GRUPOS or not (slot in validos or re.match(r"^de_\d+$", slot)):
        return _pc_redir(f"/prestacao-contas/documentos?ano={ano}", erro="Documento inválido.")
    dados = await arquivo.read()
    caminho, pags, erro = _pc_salvar_upload(dados, arquivo.filename, os.path.join(PC_DIR, str(ano), "conta_" + grupo))
    if erro:
        return _pc_redir(f"/prestacao-contas/documentos?ano={ano}&grupo={grupo}", erro=erro)
    conn = _pc_db()
    conn.execute("INSERT INTO pc_arquivo (exercicio, grupo, slot, rotulo, nome_original, caminho, paginas, tamanho, enviado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                 (ano, "todos" if slot in ("ata", "ata_alt") else grupo, slot, arquivo.filename, arquivo.filename, caminho, pags, len(dados), prof["id"]))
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
    _todos = _pc_arquivos(conn, exercicio=ano, grupo="todos")
    ga["ata"] = _todos.get("ata", [])
    ga["ata_alt"] = _todos.get("ata_alt", [])
    tem_alt = any((d.get("rol_destino") or _pc_rol_sugestao(conn, d)[0]) == "ata" for d in _pc_despesas(conn, ano, grupo))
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
        prox = 11
        if tem_alt or ga.get("ata_alt"):
            put("11_ata_alteracao_planejamento", ga.get("ata_alt"), "Ata de alteração do planejamento (itens fora do Rol)")
            prox = 12
        for n, a in enumerate(ga.get("outro", []), prox):
            base = re.sub(r"[^a-z0-9]+", "_", _pc_sem_acento(os.path.splitext(a["nome_original"] or "documento")[0]).lower()).strip("_")[:40] or "documento"
            z.writestr(f"{n}_{base}.pdf", _pc_juntar_pdf([a["caminho"]]))
        z.writestr("PENDENCIAS.txt", (f"Prestação de contas {PC_GRUPOS[grupo]} {ano} — gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}\n\n"
                                      + ("\n".join(pend) if pend else "Nenhuma pendência encontrada.")).encode("utf-8"))
    conn.close()
    nome_zip = f"prestacao_contas_{grupo}_{ano}.zip"
    return StreamingResponse(BytesIO(buf.getvalue()), media_type="application/zip", headers={"Content-Disposition": f'attachment; filename="{nome_zip}"'})


# ---------- Rendimentos: extratos mensais do fundo de investimento (BB) ----------
_PC_MES_NOME = {_pc_sem_acento(m).upper(): i for i, m in enumerate(PC_MESES, 1)}
_PC_GRUPO_PALAVRA = {"basico": "BASICO", "qualidade": "QUALIDADE", "equidade": "EQUIDADE"}


def _pc_extrato_fi_ler(texto: str) -> dict:
    """Lê o 'Resumo do mês' do extrato 'Investimentos Fundos - Mensal' do Banco do Brasil."""
    t = _pc_sem_acento(texto)
    m = re.search(r"Mes/ano referencia\s*([A-Za-z]+)\s*/\s*(\d{4})", t, re.I)
    if not m or m.group(1).upper() not in _PC_MES_NOME:
        return {}
    out = {"mes": _PC_MES_NOME[m.group(1).upper()], "ano": int(m.group(2))}
    c = re.search(r"Conta\s+([0-9][0-9.\-xX]*\s*[^\n]*)", t)
    out["conta_txt"] = " ".join(c.group(1).split())[:80] if c else ""
    i = t.lower().find("resumo do mes")
    if i < 0:
        return {}
    r = t[i:]
    num = r"(-?\s?[\d.]+,\d{2})"
    campos = {"saldo_ant": r"Saldo anterior", "aplicacoes": r"Aplicac(?:oes|ao)\s*\(\+\)", "resgates": r"Resgates?\s*\(-\)",
              "bruto": r"Rendimento Bruto\s*\(\+\)", "ir": r"Imposto de Renda\s*\(-\)", "iof": r"IOF\s*\(-\)",
              "liquido": r"Rendimento Liquido", "saldo_atual": r"Saldo Atual\s*=?"}
    for k, rot in campos.items():
        x = re.search(rot + r"\s*" + num, r, re.I)
        if not x:
            if k in ("liquido", "saldo_atual"):
                return {}
            out[k] = 0.0
            continue
        out[k] = _pc_num(x.group(1).replace(" ", ""))
    return out


def _pc_extratos_fi(conn, ano, grupo) -> dict:
    return {r["mes"]: r for r in conn.execute("SELECT * FROM pc_extrato_fi WHERE exercicio = ? AND grupo = ? ORDER BY mes, id", (ano, grupo)).fetchall()}


def _pc_rend_sugestao(contas, total: float) -> list:
    """Divide o rendimento líquido entre as contas/programas do grupo e entre custeio/capital, proporcional à receita de cada um
    (saldo anterior + crédito + recursos próprios). Os centavos que sobram do arredondamento vão para a maior parcela."""
    bases = []
    for c in contas:
        for cat in ("c", "k"):
            bases.append([c, cat, max(0.0, (c[f"saldo_ant_{cat}"] or 0) + (c[f"credito_{cat}"] or 0) + (c[f"proprios_{cat}"] or 0)), 0.0])
    soma = sum(b[2] for b in bases)
    if not bases:
        return []
    if soma <= 0:
        bases[0][3] = round(total, 2)
    else:
        for b in bases:
            b[3] = round(total * b[2] / soma, 2)
        dif = round(total - sum(b[3] for b in bases), 2)
        if dif:
            max(bases, key=lambda b: b[2])[3] = round(max(bases, key=lambda b: b[2])[3] + dif, 2)
    return bases


@router.get("/prestacao-contas/rendimentos", response_class=HTMLResponse)
def pc_rendimentos(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    grupos = [g for g in PC_GRUPOS if g != "equidade" or _pc_contas(conn, ano, g)]
    cards = ""
    for g in grupos:
        ext = _pc_extratos_fi(conn, ano, g)
        contas = _pc_contas(conn, ano, g)
        fi_arqs = _pc_arquivos(conn, exercicio=ano, grupo=g).get("ext_fi", [])
        linhas, avisos = "", []
        tot = {k: 0.0 for k in ("aplicacoes", "resgates", "bruto", "ir", "iof", "liquido")}
        ant = None
        for mes in range(1, 13):
            r = ext.get(mes)
            if not r:
                linhas += (f'<tr style="color:var(--text-muted);"><td>{PC_MESES[mes - 1].capitalize()}</td>'
                           f'<td colspan="8" style="text-align:center;">⏳ falta o extrato deste mês</td><td></td></tr>')
                ant = None
                continue
            for k in tot:
                tot[k] += r[k] or 0
            quebra = ant is not None and abs((r["saldo_ant"] or 0) - (ant["saldo_atual"] or 0)) > 0.009
            if quebra:
                avisos.append(f"O saldo anterior de {PC_MESES[mes - 1]} (R$ {_pc_moeda(r['saldo_ant'])}) não bate com o saldo final de "
                              f"{PC_MESES[mes - 2]} (R$ {_pc_moeda(ant['saldo_atual'])}). Confira se os extratos são da mesma conta.")
            ant = r
            linhas += f"""<tr><td><strong>{PC_MESES[mes - 1].capitalize()}</strong></td>
              <td class="pc-n"{' style="color:var(--red); font-weight:700;"' if quebra else ''}>{_pc_moeda(r['saldo_ant'])}</td><td class="pc-n">{_pc_moeda(r['aplicacoes'])}</td>
              <td class="pc-n">{_pc_moeda(r['resgates'])}</td><td class="pc-n">{_pc_moeda(r['bruto'])}</td><td class="pc-n">{_pc_moeda(r['ir'])}</td>
              <td class="pc-n">{_pc_moeda(r['iof'])}</td><td class="pc-n" style="font-weight:700; color:#15803d;">{_pc_moeda(r['liquido'])}</td>
              <td class="pc-n">{_pc_moeda(r['saldo_atual'])}</td>
              <td style="white-space:nowrap;"><a class="btn pc-mini" target="_blank" href="/prestacao-contas/rendimentos/{r['id']}/pdf">📄</a>
                <form method="post" action="/prestacao-contas/rendimentos/{r['id']}/excluir?ano={ano}" style="display:inline;"
                  onsubmit="return confirm('Tirar o extrato de {PC_MESES[mes - 1]}?');"><button class="btn pc-mini" style="color:var(--red);">🗑️</button></form></td></tr>"""
        faltam = [PC_MESES[m - 1] for m in range(1, 13) if m not in ext]
        contas_txt = sorted({r["conta_txt"] for r in ext.values() if r["conta_txt"]})
        if len(contas_txt) > 1:
            avisos.append("Há extratos de contas diferentes: " + "; ".join(contas_txt) + ".")
        # sugestão de lançamento nos demonstrativos (campo 11 · Rendimento)
        sug = _pc_rend_sugestao(contas, round(tot["liquido"], 2)) if ext else []
        sug_html = ""
        if sug:
            linhas_sug = ""
            for c, cat, base, v in sug:
                atual = c[f"rend_{cat}"] or 0
                linhas_sug += f"""<tr><td>{html.escape(_pc_nome_conta(c))}</td><td>{'Custeio' if cat == 'c' else 'Capital'}</td>
                  <td class="pc-n">{_pc_moeda(base)}</td><td class="pc-n">{_pc_moeda(atual)}</td>
                  <td><input name="rend_{c['id']}_{cat}" value="{_pc_moeda(v)}" style="width:110px; text-align:right;" class="pc-rend-{g}" oninput="pcRendSoma('{g}')"></td></tr>"""
            sug_html = f"""<form method="post" action="/prestacao-contas/rendimentos/aplicar?ano={ano}&grupo={g}" style="margin-top:12px;">
              <h4 style="margin:0 0 4px;">Lançar nos demonstrativos (campo 11 · Rendimento)</h4>
              <div style="font-size:12px; color:var(--text-muted); margin-bottom:6px;">Sugestão: o rendimento líquido do ano dividido entre as contas e entre custeio/capital,
                na proporção da receita de cada um (saldo anterior + crédito + recursos próprios, da aba 🏦 Contas e saldos). Você pode mudar os valores antes de lançar —
                se a SME orientar outra divisão, siga a SME.</div>
              <table class="pc-tab"><thead><tr><th>Conta</th><th>Categoria</th><th class="pc-n">Receita (base)</th><th class="pc-n">Lançado hoje</th><th>Lançar</th></tr></thead>
              <tbody>{linhas_sug}</tbody></table>
              <div style="margin-top:6px; font-size:13px;">Soma a lançar: <strong id="pc-rend-soma-{g}">R$ {_pc_moeda(sum(x[3] for x in sug))}</strong>
                (rendimento líquido do ano: R$ {_pc_moeda(tot['liquido'])})
                <button class="btn btn-primary pc-mini" style="margin-left:8px;" onclick="return confirm('Gravar estes valores no campo 11 (Rendimento) dos demonstrativos?');">💾 Lançar nos demonstrativos</button></div></form>"""
        elif ext and not contas:
            sug_html = f'<div class="pc-aviso" style="margin-top:10px; font-size:12.5px;">Cadastre as contas do {PC_GRUPOS[g]} em <a href="/prestacao-contas/contas?ano={ano}">🏦 Contas e saldos</a> para lançar o rendimento.</div>'
        cards += f"""<div class="pc-card"><h3>{html.escape(PC_GRUPOS[g])}{' — <span style="font-weight:400; font-size:13px;">' + html.escape(contas_txt[0]) + '</span>' if len(contas_txt) == 1 else ''}</h3>
          <form method="post" enctype="multipart/form-data" action="/prestacao-contas/rendimentos/enviar?ano={ano}&grupo={g}" style="display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin-bottom:8px;">
            <input type="file" name="arquivos" accept=".pdf" multiple required style="width:auto;">
            <button class="btn btn-primary pc-mini">⬆️ Enviar extrato(s) do fundo</button>
            <span style="font-size:12px; color:var(--text-muted);">Pode mandar vários meses de uma vez (um PDF por mês ou um PDF com vários meses). Reenviar um mês substitui o anterior.</span></form>
          {''.join(f'<div class="pc-aviso" style="font-size:12.5px; margin-bottom:4px;">⚠️ {html.escape(a)}</div>' for a in avisos)}
          <div style="overflow-x:auto;"><table class="pc-tab"><thead><tr><th>Mês</th><th class="pc-n">Saldo anterior</th><th class="pc-n">Aplicações (+)</th><th class="pc-n">Resgates (−)</th>
            <th class="pc-n">Rend. bruto (+)</th><th class="pc-n">IR (−)</th><th class="pc-n">IOF (−)</th><th class="pc-n">Rend. líquido</th><th class="pc-n">Saldo final</th><th></th></tr></thead>
            <tbody>{linhas}</tbody>
            <tfoot><tr style="font-weight:700; background:#f0fdf4;"><td>Total {ano}</td><td></td><td class="pc-n">{_pc_moeda(tot['aplicacoes'])}</td><td class="pc-n">{_pc_moeda(tot['resgates'])}</td>
              <td class="pc-n">{_pc_moeda(tot['bruto'])}</td><td class="pc-n">{_pc_moeda(tot['ir'])}</td><td class="pc-n">{_pc_moeda(tot['iof'])}</td>
              <td class="pc-n" style="color:#15803d; font-size:15px;">{_pc_moeda(tot['liquido'])}</td><td class="pc-n">{_pc_moeda(ext[max(ext)]['saldo_atual']) if ext else ''}</td><td></td></tr></tfoot></table></div>
          <div style="font-size:13px; margin-top:8px;">📈 <strong>Rendimento líquido do ano: R$ {_pc_moeda(tot['liquido'])}</strong>
            (bruto R$ {_pc_moeda(tot['bruto'])} − IR R$ {_pc_moeda(tot['ir'])} − IOF R$ {_pc_moeda(tot['iof'])}) ·
            {f'<span class="pc-ok">✅ 12 meses</span>' if not faltam else f'<span class="pc-aviso">faltam {len(faltam)} mês(es): {", ".join(faltam)}</span>'}</div>
          <div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:8px;">
            {f'<a class="btn pc-mini" target="_blank" href="/prestacao-contas/rendimentos/unico?ano={ano}&grupo={g}">📄 Ver o PDF único (jan→dez)</a>' if ext else ''}
            {f"""<form method="post" action="/prestacao-contas/rendimentos/juntar?ano={ano}&grupo={g}" style="display:inline;"><button class="btn pc-mini btn-primary"
                onclick="return confirm({html.escape(json.dumps(('Ainda faltam: ' + ', '.join(faltam) + '. ') if faltam else ''), quote=True)} + 'Juntar os {len(ext)} extrato(s) num único 9_ext_fi.pdf e colocar em Documentos e ZIP?');">📎 Juntar em 1 PDF e colocar como 9_ext_fi.pdf</button></form>""" if ext else ''}
            {f'<span class="pc-ok" style="font-size:12.5px;">9_ext_fi.pdf em Documentos: {fi_arqs[-1]["paginas"] or "?"} pág.</span>' if fi_arqs else ''}</div>
          {sug_html}</div>"""
    conn.close()
    content = _pc_nav(ano, "rendimentos") + _pc_msg(request) + (_PC_SEM_PYPDF if not _pc_pypdf() else "") + f"""
      <style>.pc-n {{ text-align:right; white-space:nowrap; }}</style>
      <div class="pc-card" style="font-size:13px;">Suba aqui os extratos mensais do <strong>fundo de investimento</strong> (Banco do Brasil → Investimentos → Fundos → Extrato mensal), de janeiro a dezembro,
        de cada conta. O sistema lê o <strong>“Resumo do mês”</strong> de cada extrato, soma o <strong>rendimento</strong> do ano, confere se o saldo de um mês emenda no do outro
        e <strong>junta tudo em um único PDF</strong> (o <code>9_ext_fi.pdf</code> do manual).</div>
      {cards}
      <script>function pcRendSoma(g) {{ var s = 0; document.querySelectorAll('.pc-rend-' + g).forEach(function(i) {{
        var v = parseFloat(i.value.replace(/\\./g, '').replace(',', '.')); if (!isNaN(v)) s += v; }});
        document.getElementById('pc-rend-soma-' + g).textContent = 'R$ ' + s.toLocaleString('pt-BR', {{minimumFractionDigits: 2, maximumFractionDigits: 2}}); }}</script>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/rendimentos/enviar")
async def pc_rendimentos_enviar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    volta = f"/prestacao-contas/rendimentos?ano={ano}"
    if g not in PC_GRUPOS:
        return _pc_redir(volta, erro="Conta inválida.")
    pypdf = _pc_pypdf()
    if not pypdf:
        return _pc_redir(volta, erro="Falta instalar a biblioteca pypdf no servidor.")
    form = await request.form()
    pasta = os.path.join(PC_DIR, str(ano), "conta_" + g, "extrato_fi")
    os.makedirs(pasta, exist_ok=True)
    conn = _pc_db()
    ok, erros = [], []
    for up in form.getlist("arquivos"):
        if not hasattr(up, "read"):
            continue
        nome = up.filename or "extrato.pdf"
        dados = await up.read()
        try:
            rd = pypdf.PdfReader(BytesIO(dados))
            textos = [(p.extract_text() or "") for p in rd.pages]
        except Exception:
            erros.append(f"{nome}: não é um PDF válido.")
            continue
        # cada página com “Mês/ano referência” começa um mês; páginas sem ele continuam o mês anterior
        grupos_pag = []
        for i, t in enumerate(textos):
            if re.search(r"M[eê]s/ano refer[eê]ncia", t, re.I) or not grupos_pag:
                grupos_pag.append([i])
            else:
                grupos_pag[-1].append(i)
        achou = False
        for pags in grupos_pag:
            info = _pc_extrato_fi_ler("\n".join(textos[i] for i in pags))
            if not info:
                continue
            achou = True
            rot = f"{PC_MESES[info['mes'] - 1]}/{info['ano']}"
            if info["ano"] != ano:
                erros.append(f"{nome}: o extrato é de {rot}, mas o exercício aberto é {ano}.")
                continue
            ct = _pc_sem_acento(info["conta_txt"]).upper()
            outros = [p for k, p in _PC_GRUPO_PALAVRA.items() if k != g and p in ct]
            if outros and _PC_GRUPO_PALAVRA[g] not in ct:
                erros.append(f"{nome} ({rot}): a conta do extrato é “{info['conta_txt']}”, que não parece ser do {PC_GRUPOS[g]}. Envie no quadro certo.")
                continue
            w = pypdf.PdfWriter()
            for i in pags:
                w.add_page(rd.pages[i])
            destino = os.path.join(pasta, f"{info['mes']:02d}_{uuid.uuid4().hex[:6]}.pdf")
            with open(destino, "wb") as f:
                w.write(f)
            for velho in conn.execute("SELECT * FROM pc_extrato_fi WHERE exercicio = ? AND grupo = ? AND mes = ?", (ano, g, info["mes"])).fetchall():
                try:
                    os.remove(velho["caminho"])
                except OSError:
                    pass
            conn.execute("DELETE FROM pc_extrato_fi WHERE exercicio = ? AND grupo = ? AND mes = ?", (ano, g, info["mes"]))
            conn.execute("""INSERT INTO pc_extrato_fi (exercicio, grupo, mes, conta_txt, saldo_ant, aplicacoes, resgates, bruto, ir, iof, liquido, saldo_atual,
                            caminho, nome_original, paginas) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                         (ano, g, info["mes"], info["conta_txt"], info["saldo_ant"], info["aplicacoes"], info["resgates"], info["bruto"], info["ir"],
                          info["iof"], info["liquido"], info["saldo_atual"], destino, nome, len(pags)))
            ok.append(f"{rot} (rend. R$ {_pc_moeda(info['liquido'])})")
        if not achou:
            erros.append(f"{nome}: não encontrei o “Mês/ano referência” e o “Resumo do mês”. É o extrato mensal do fundo de investimento do BB? "
                         "(Se for foto/escaneado, baixe o PDF direto do site do banco.)")
    conn.commit()
    conn.close()
    msg = ("✅ Lido(s): " + "; ".join(ok) + ".") if ok else ""
    return _pc_redir(volta, msg, " ".join(erros)[:900])


@router.post("/prestacao-contas/rendimentos/{eid}/excluir")
def pc_rendimentos_excluir(request: Request, eid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    r = conn.execute("SELECT * FROM pc_extrato_fi WHERE id = ?", (eid,)).fetchone()
    if r:
        try:
            os.remove(r["caminho"])
        except OSError:
            pass
        conn.execute("DELETE FROM pc_extrato_fi WHERE id = ?", (eid,))
        conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/rendimentos?ano={ano}", "Extrato retirado." if r else "")


@router.get("/prestacao-contas/rendimentos/{eid}/pdf")
def pc_rendimentos_pdf(request: Request, eid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    r = conn.execute("SELECT * FROM pc_extrato_fi WHERE id = ?", (eid,)).fetchone()
    conn.close()
    if not r or not os.path.exists(r["caminho"]):
        return HTMLResponse("Arquivo não encontrado.", status_code=404)
    return FileResponse(r["caminho"], media_type="application/pdf", headers={"Content-Disposition": f'inline; filename="extrato_fi_{r["mes"]:02d}.pdf"'})


def _pc_extrato_fi_unico(conn, ano, g):
    ext = _pc_extratos_fi(conn, ano, g)
    return _pc_juntar_pdf([ext[m]["caminho"] for m in sorted(ext) if os.path.exists(ext[m]["caminho"])]) if ext else b""


@router.get("/prestacao-contas/rendimentos/unico")
def pc_rendimentos_unico(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof) or not _pc_pypdf():
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    conn = _pc_db()
    dados = _pc_extrato_fi_unico(conn, ano, g) if g in PC_GRUPOS else b""
    conn.close()
    if not dados:
        return HTMLResponse("Nenhum extrato enviado.", status_code=404)
    return StreamingResponse(BytesIO(dados), media_type="application/pdf", headers={"Content-Disposition": f'inline; filename="9_ext_fi_{g}_{ano}.pdf"'})


@router.post("/prestacao-contas/rendimentos/juntar")
def pc_rendimentos_juntar(request: Request):
    """Junta os extratos (jan→dez) e grava como o documento 9_ext_fi.pdf da conta (substitui o que havia)."""
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    volta = f"/prestacao-contas/rendimentos?ano={ano}"
    if g not in PC_GRUPOS or not _pc_pypdf():
        return _pc_redir(volta, erro="Não foi possível juntar.")
    conn = _pc_db()
    dados = _pc_extrato_fi_unico(conn, ano, g)
    if not dados:
        conn.close()
        return _pc_redir(volta, erro="Nenhum extrato enviado nesta conta.")
    pasta = os.path.join(PC_DIR, str(ano), "conta_" + g)
    os.makedirs(pasta, exist_ok=True)
    destino = os.path.join(pasta, f"9_ext_fi_{uuid.uuid4().hex[:6]}.pdf")
    with open(destino, "wb") as f:
        f.write(dados)
    pags = len(_pc_pypdf().PdfReader(destino).pages)
    for a in conn.execute("SELECT * FROM pc_arquivo WHERE exercicio = ? AND grupo = ? AND slot = 'ext_fi' AND despesa_id IS NULL", (ano, g)).fetchall():
        try:
            os.remove(a["caminho"])
        except OSError:
            pass
    conn.execute("DELETE FROM pc_arquivo WHERE exercicio = ? AND grupo = ? AND slot = 'ext_fi' AND despesa_id IS NULL", (ano, g))
    meses = len(_pc_extratos_fi(conn, ano, g))
    conn.execute("INSERT INTO pc_arquivo (exercicio, grupo, slot, rotulo, nome_original, caminho, paginas, tamanho, enviado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                 (ano, g, "ext_fi", f"Extratos do fundo — {meses} mês(es), juntados pelo sistema", "9_ext_fi.pdf", destino, pags, len(dados), prof["id"]))
    conn.commit()
    conn.close()
    return _pc_redir(volta, f"📎 {PC_GRUPOS[g]}: {meses} extrato(s) juntados em um único 9_ext_fi.pdf ({pags} pág.) — já está em Documentos e ZIP.")


@router.post("/prestacao-contas/rendimentos/aplicar")
async def pc_rendimentos_aplicar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    form = await request.form()
    conn = _pc_db()
    n = 0
    for c in _pc_contas(conn, ano, g):
        vals = {}
        for cat in ("c", "k"):
            k = f"rend_{c['id']}_{cat}"
            if k in form:
                vals[cat] = round(_pc_num(str(form.get(k) or "0")), 2)
        if vals:
            conn.execute("UPDATE pc_conta SET rend_c = ?, rend_k = ? WHERE id = ?", (vals.get("c", c["rend_c"] or 0), vals.get("k", c["rend_k"] or 0), c["id"]))
            n += 1
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/rendimentos?ano={ano}", f"Rendimento lançado em {n} demonstrativo(s) (campo 11). Confira em 🏦 Contas e saldos.")


# ---------- Rol × planejamento (o que estava no Rol e o que vai para a ata de alteração) ----------
PC_ROL_MOTIVOS = {  # motivo: (rótulo, texto padrão da ata — editável na tela)
    "eletrica": ("⚡ Problemas elétricos (ar-condicionado)",
                 "Durante o ano letivo, a Escola apresentou problemas na rede elétrica em decorrência dos aparelhos de ar-condicionado, o que comprometeu o "
                 "funcionamento adequado das instalações e a segurança de estudantes e profissionais. Para garantir o uso seguro dos equipamentos e a continuidade "
                 "das aulas, foi necessário adquirir materiais e/ou serviços de manutenção elétrica que não constavam do Rol de Materiais, o que exigiu a alteração "
                 "do planejamento da Escola."),
    "adolescencias": ("🧑‍🎓 Escola das Adolescências",
                      "Com a entrada da Escola no programa Escola das Adolescências, surgiram novas demandas pedagógicas e de organização dos espaços voltados aos "
                      "estudantes dos Anos Finais, que exigiram a aquisição de materiais para o desenvolvimento das ações do programa, não previstos no planejamento inicial."),
    "grafite": ("🎨 Oficina de grafite",
                "Diante do sucesso da oficina de grafite realizada com os estudantes, que promoveu o protagonismo juvenil, a expressão artística e o cuidado com o "
                "espaço escolar, a Escola adquiriu materiais para a realização e a continuidade dessa atividade."),
    "mural": ("🖼️ Mural de encerramento do ano letivo",
              "Para o encerramento do ano letivo, foram utilizados recursos na confecção de um mural produzido pelos estudantes juntamente com o profissional "
              "responsável, em homenagem à Escola, valorizando a identidade da comunidade escolar e dando continuidade ao trabalho iniciado na oficina de grafite."),
    "outro": ("✏️ Outro motivo", ""),
}
PC_ROL_RAZOES_PADRAO = ("As prioridades deste Rol de Materiais foram definidas a partir das necessidades da Escola para o ano letivo de {ano}: a manutenção dos "
                        "Chromebooks utilizados pelos estudantes nas atividades pedagógicas, a aquisição de impressora para a produção de materiais e avaliações, "
                        "e a compra de materiais de escritório para o funcionamento administrativo e pedagógico da Escola.")
# palavras que indicam cada destino (sem acento, minúsculas) — só para SUGERIR; quem decide é a escola na tela
_PC_ROL_PALAVRAS = [
    ("ata", "eletrica", ("eletric", "disjuntor", "fio ", "fios", "cabo flex", "cabo pp", "tomada", "quadro de distribuicao", "ar condicionado", "ar-condicionado", "split", "eletricista")),
    ("ata", "mural", ("mural",)),
    ("ata", "grafite", ("grafit", "spray", "graffiti")),
    ("ata", "adolescencia", ("adolescencia",)),
    ("rol", "", ("chromebook", "notebook", "informatica", "carregador", "teclado", "impressora", "toner", "cartucho", "escritorio", "papelaria",
                 "papel", "caneta", "grampeador", "grampo", "clips", "envelope", "sulfite", "pasta ", "fita adesiva", "post-it", "lapis", "borracha")),
]


def _pc_rol_sugestao(conn, d) -> tuple:
    """(destino, motivo) sugeridos pela descrição da despesa e dos itens. Destino: 'rol' ou 'ata'."""
    txt = " ".join([d.get("especificacao") or "", d.get("categoria") or ""] + [i["descricao"] or "" for i in _pc_itens(conn, d["id"])])
    txt = " " + _pc_sem_acento(txt).lower() + " "
    for destino, motivo, palavras in _PC_ROL_PALAVRAS:
        if any(p in txt for p in palavras):
            return destino, ("adolescencias" if motivo == "adolescencia" else motivo)
    return "ata", "outro"


def _pc_rol_classif(conn, d) -> dict:
    """Destino/motivo valendo para a despesa (o que a escola salvou ou, se não salvou, a sugestão)."""
    sug_dest, sug_mot = _pc_rol_sugestao(conn, d)
    dest = d.get("rol_destino") or sug_dest
    mot = d.get("rol_motivo") or (sug_mot if not d.get("rol_destino") else "") or "outro"
    if mot not in PC_ROL_MOTIVOS:
        mot = "outro"
    return {"destino": dest, "motivo": mot, "sugerido": not d.get("rol_destino")}


def _pc_valor_pago(d) -> float:
    return round(sum((p[1] or 0) + (p[2] or 0) for p in d.get("partes") or []), 2) or float(d.get("valor_total") or 0)


def _pc_rol_linhas_planejadas(conn, ano, grupo) -> list:
    """Linhas do Bloco 2 do Rol (formato 'Categoria | Item ; - ; -') só com as despesas marcadas como planejadas."""
    out = []
    for d in _pc_despesas(conn, ano, grupo):
        if _pc_rol_classif(conn, d)["destino"] != "rol" or _pc_valor_pago(d) <= 0:
            continue
        esp = (d.get("especificacao") or "").strip()
        cands = [esp] if esp else [i["descricao"].strip().capitalize() for i in _pc_itens(conn, d["id"]) if (i["descricao"] or "").strip()]
        for x in cands:
            if x and x not in out:
                out.append(x)
    return out


def _pc_pessoas_conselho(cfg) -> list:
    """Pessoas cadastradas em Dados da UEx, na ordem da ata: [(nome, função)]."""
    out = []
    for k, f in (("presidente_nome", "Presidente"), ("cce_vice", "Vice-presidente"), ("cce_tesoureiro", "Tesoureiro(a)"), ("cce_secretario", "Secretário(a)")):
        if (cfg.get(k) or "").strip():
            out.append((cfg[k].strip(), f))
    out += [(x.strip(), "Membro") for x in (cfg.get("cce_membros") or "").splitlines() if x.strip()]
    for l in (cfg.get("conselho_fiscal") or "").splitlines():
        nome = l.split(";")[0].strip()
        if nome and nome not in [o[0] for o in out]:
            out.append((nome, "Conselho Fiscal"))
    return out


def _pc_ata_alt_presentes(ata_r, cfg) -> list:
    """Quem participou da reunião de alteração do planejamento. Se ainda não foi escolhido: todo o CCE (como na ata de fechamento)."""
    try:
        lst = json.loads(ata_r["presentes"]) if ata_r and ata_r["presentes"] else None
    except (ValueError, KeyError, IndexError):
        lst = None
    if lst is None:
        return [p for p in _pc_pessoas_conselho(cfg) if p[1] != "Conselho Fiscal"]
    return [(str(x[0]), str(x[1])) for x in lst if x and str(x[0]).strip()]


def _pc_ata_alt_textos(conn, ano) -> tuple:
    r = conn.execute("SELECT * FROM pc_ata_alt WHERE exercicio = ?", (ano,)).fetchone()
    try:
        t = json.loads(r["textos"] or "{}") if r else {}
    except ValueError:
        t = {}
    return r, {k: (t.get(k) if t.get(k) is not None else v[1]) for k, v in PC_ROL_MOTIVOS.items()}


@router.get("/prestacao-contas/planejamento", response_class=HTMLResponse)
def pc_planejamento(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    desps = _pc_despesas(conn, ano)
    nums = _pc_numeros(conn, ano)
    ata_r, textos = _pc_ata_alt_textos(conn, ano)
    cfg = _pc_config(conn)
    pessoas = _pc_pessoas_conselho(cfg)
    presentes = _pc_ata_alt_presentes(ata_r, cfg)
    rol_prev = {g: _pc_rol_linhas_planejadas(conn, ano, g) for g in PC_GRUPOS if _pc_contas(conn, ano, g)}
    rol_salvo = {r["grupo"]: r for r in conn.execute("SELECT * FROM pc_rol WHERE exercicio = ?", (ano,)).fetchall()}
    classes = {d["id"]: _pc_rol_classif(conn, d) for d in desps}
    itens = {d["id"]: _pc_itens(conn, d["id"]) for d in desps}
    conn.close()
    e = lambda v: html.escape(str(v or ""), quote=True)
    curto = {"basico": "Básico", "qualidade": "Qualidade", "equidade": "Equidade"}
    tot_rol = sum(_pc_valor_pago(d) for d in desps if classes[d["id"]]["destino"] == "rol")
    por_mot = {}
    for d in desps:
        c = classes[d["id"]]
        if c["destino"] == "ata" and _pc_valor_pago(d) > 0:
            por_mot.setdefault(c["motivo"], []).append(d)
    n_sug = sum(1 for d in desps if classes[d["id"]]["sugerido"])
    linhas = ""
    for d in desps:
        c = classes[d["id"]]
        its = itens[d["id"]]
        its_txt = "; ".join((i["descricao"] or "")[:40] for i in its[:3]) + (f" (+{len(its) - 3})" if len(its) > 3 else "")
        mot_opts = "".join(f'<option value="{k}"{" selected" if k == c["motivo"] else ""}>{html.escape(v[0])}</option>' for k, v in PC_ROL_MOTIVOS.items())
        linhas += f"""<tr class="pc-pl-l" data-dest="{c['destino']}">
          <td style="white-space:nowrap; font-size:12px;">{html.escape(_pc_rotulo_numero(nums.get(d['id'], {})))}<br><span style="color:var(--text-muted);">{", ".join(curto[g] for g in sorted(d['grupos'])) or "sem conta"}</span></td>
          <td><strong>{html.escape(d['fornecedor_nome'] or 'sem fornecedor')}</strong><br><span style="font-size:12px; color:var(--text-muted);">{html.escape(d['doc_tipo'] or 'NF')} {html.escape(d['doc_numero'] or '')} · {_pc_br(d['doc_data'])}</span></td>
          <td style="font-size:12.5px;">{html.escape(d['especificacao'] or '—')}<br><span style="color:var(--text-muted); font-size:11.5px;">{html.escape(its_txt)}</span></td>
          <td style="text-align:right; white-space:nowrap;">R$ {_pc_moeda(_pc_valor_pago(d))}</td>
          <td><select name="dest_{d['id']}" onchange="this.closest('tr').dataset.dest = this.value;" style="min-width:150px;">
                <option value="rol"{" selected" if c['destino'] == 'rol' else ""}>📝 Planejado no Rol</option>
                <option value="ata"{" selected" if c['destino'] == 'ata' else ""}>🗒️ Ata de alteração</option></select>
              {'<div style="font-size:11px; color:#b45309;">sugestão — confira</div>' if c['sugerido'] else ''}</td>
          <td><select name="mot_{d['id']}" class="pc-pl-mot" style="min-width:200px;">{mot_opts}</select></td></tr>"""
    resumo_ata = "".join(f'<div>• {html.escape(PC_ROL_MOTIVOS[k][0])}: <strong>{len(v)}</strong> despesa(s) — R$ {_pc_moeda(sum(_pc_valor_pago(x) for x in v))}</div>'
                         for k, v in por_mot.items()) or "<div>Nenhuma despesa fora do Rol.</div>"
    rol_cards = ""
    for g, lst in rol_prev.items():
        r = rol_salvo.get(g)
        atual = [x[0] for x in _pc_rol_linhas(r["especificacao"] if r else "")]
        igual = atual == lst
        rol_cards += f"""<div class="pc-slot" style="align-items:flex-start;"><div class="rot"><strong>{html.escape(PC_GRUPOS[g])}</strong> — {len(lst)} linha(s) planejada(s)
            {'<span class="pc-ok">✅ o Rol salvo já está igual</span>' if igual and lst else ('<span class="pc-aviso">o Rol salvo está diferente — clique em montar</span>' if lst else '<span style="color:var(--text-muted);">(nenhuma despesa planejada nesta conta)</span>')}
            <div style="font-size:12px; color:var(--text-muted); margin-top:3px;">{"<br>".join(html.escape(x) for x in lst[:12])}{"<br>…" if len(lst) > 12 else ""}</div></div>
          <div style="display:flex; flex-direction:column; gap:4px;">
            {f'<form method="post" action="/prestacao-contas/planejamento/montar-rol?ano={ano}&grupo={g}"><button class="btn pc-mini btn-primary" onclick="return confirm({html.escape(json.dumps("Substituir o Bloco 2 do Rol do " + PC_GRUPOS[g] + " pelas linhas planejadas?"), quote=True)});">📝 Montar o Rol com estes itens</button></form>' if lst else ''}
            <a class="btn pc-mini" target="_blank" href="/prestacao-contas/doc/rol?ano={ano}&grupo={g}">🖨️ Ver o Rol</a>
            <a class="btn pc-mini" href="/prestacao-contas/documentos?ano={ano}&grupo={g}">✏️ Editar razões / data</a></div></div>"""
    mot_usados = [k for k in PC_ROL_MOTIVOS if k in por_mot]
    textos_html = "".join(f"""<label style="grid-column:1/-1;">{html.escape(PC_ROL_MOTIVOS[k][0])} — {len(por_mot.get(k, []))} despesa(s)
          <textarea name="texto_{k}" rows="4" placeholder="Escreva o motivo">{html.escape(textos[k])}</textarea></label>""" for k in mot_usados) or '<div style="font-size:13px;">Nenhuma despesa marcada para a ata.</div>'
    abertura_pad = ("Inicialmente, foram apresentados os itens priorizados no Rol de Materiais, Bens e Serviços Prioritários do exercício — manutenção dos Chromebooks, "
                    "aquisição de impressora e materiais de escritório —, cuja aquisição foi realizada conforme o planejado.")
    pes_opts = "".join(f'<option value="{e(json.dumps([n, f], ensure_ascii=False))}">{html.escape(n)} — {html.escape(f)}</option>' for n, f in pessoas)
    presentes_html = f"""<div style="grid-column:1/-1;"><div style="font-weight:600; font-size:13px; margin-bottom:4px;">👥 Quem participou da reunião
        <span style="font-weight:400; font-size:12px; color:var(--text-muted);">— entram no texto da ata (“a saber: …”) e nas linhas de assinatura, nesta ordem</span></div>
      <div id="pc-pres" style="display:flex; flex-direction:column; gap:4px; margin-bottom:6px;"></div>
      <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
        <select id="pc-pres-sel" style="width:auto; min-width:260px;"><option value="">— escolha uma pessoa do Conselho —</option>{pes_opts}</select>
        <button type="button" class="btn pc-mini" onclick="pcPresAddSel()">➕ Adicionar</button>
        <button type="button" class="btn pc-mini" onclick="pcPresTodos()">➕ Adicionar todo o CCE</button>
        <span style="color:var(--text-muted); font-size:12px;">ou outra pessoa:</span>
        <input id="pc-pres-nome" placeholder="Nome" style="width:200px;"><input id="pc-pres-func" placeholder="Função (ex.: Professor(a))" style="width:170px;">
        <button type="button" class="btn pc-mini" onclick="pcPresAddOutro()">➕ Adicionar</button></div>
      {'' if pessoas else '<div class="pc-aviso" style="font-size:12px; margin-top:4px;">Cadastre o Conselho em <a href="/prestacao-contas/config?ano=' + str(ano) + '">⚙️ Dados da UEx</a> para aparecer na lista.</div>'}
      <input type="hidden" name="presentes" id="pc-pres-json"></div>
    <script>
    var pcPres = {json.dumps([list(p) for p in presentes], ensure_ascii=False)};
    var pcPessoas = {json.dumps([list(p) for p in pessoas if p[1] != "Conselho Fiscal"], ensure_ascii=False)};
    function pcPresDesenha() {{
      var box = document.getElementById('pc-pres'); box.innerHTML = '';
      if (!pcPres.length) box.innerHTML = '<div style="font-size:12.5px; color:var(--red);">Ninguém adicionado ainda.</div>';
      pcPres.forEach(function(p, i) {{
        var d = document.createElement('div');
        d.style.cssText = 'display:flex; align-items:center; gap:6px; padding:4px 8px; border:1px solid var(--border); border-radius:6px; font-size:13px; background:#f8fafc;';
        d.innerHTML = '<span style="color:var(--text-muted); width:20px;">' + (i + 1) + '.</span><strong></strong><span style="color:var(--text-muted);"></span>'
          + '<span style="margin-left:auto; display:flex; gap:4px;">'
          + '<button type="button" class="btn pc-mini" title="Subir">↑</button><button type="button" class="btn pc-mini" title="Descer">↓</button>'
          + '<button type="button" class="btn pc-mini" style="color:var(--red);" title="Tirar">✕</button></span>';
        d.querySelector('strong').textContent = p[0]; d.querySelectorAll('span')[1].textContent = '— ' + p[1];
        var bs = d.querySelectorAll('button');
        bs[0].onclick = function() {{ if (i > 0) {{ var t = pcPres[i - 1]; pcPres[i - 1] = pcPres[i]; pcPres[i] = t; pcPresDesenha(); }} }};
        bs[1].onclick = function() {{ if (i < pcPres.length - 1) {{ var t = pcPres[i + 1]; pcPres[i + 1] = pcPres[i]; pcPres[i] = t; pcPresDesenha(); }} }};
        bs[2].onclick = function() {{ pcPres.splice(i, 1); pcPresDesenha(); }};
        box.appendChild(d);
      }});
      document.getElementById('pc-pres-json').value = JSON.stringify(pcPres);
    }}
    function pcPresTem(n) {{ return pcPres.some(function(p) {{ return p[0].toLowerCase() === n.toLowerCase(); }}); }}
    function pcPresAddSel() {{ var s = document.getElementById('pc-pres-sel'); if (!s.value) return;
      var p = JSON.parse(s.value); if (pcPresTem(p[0])) {{ alert(p[0] + ' já está na lista.'); return; }} pcPres.push(p); s.value = ''; pcPresDesenha(); }}
    function pcPresTodos() {{ pcPessoas.forEach(function(p) {{ if (!pcPresTem(p[0])) pcPres.push(p); }}); pcPresDesenha(); }}
    function pcPresAddOutro() {{ var n = document.getElementById('pc-pres-nome').value.trim(), f = document.getElementById('pc-pres-func').value.trim();
      if (!n) {{ alert('Escreva o nome.'); return; }} if (pcPresTem(n)) {{ alert(n + ' já está na lista.'); return; }}
      pcPres.push([n, f || 'Convidado(a)']); document.getElementById('pc-pres-nome').value = ''; document.getElementById('pc-pres-func').value = ''; pcPresDesenha(); }}
    document.addEventListener('DOMContentLoaded', pcPresDesenha);
    </script>"""
    content = _pc_nav(ano, "planejamento") + _pc_msg(request) + f"""<style>tr.pc-pl-l[data-dest="rol"] .pc-pl-mot {{ opacity:.3; pointer-events:none; }}
        tr.pc-pl-l[data-dest="rol"] td {{ background:#f0fdf4; }}</style>
      <div class="pc-card" style="font-size:13px;">O <strong>Rol de Materiais</strong> deve trazer o que foi <strong>planejado</strong> para o ano (manual item 2). Aqui você marca, para cada despesa,
        se ela estava <strong>📝 planejada no Rol</strong> (ex.: manutenção dos Chromebooks, impressora, material de escritório) ou se foi uma <strong>🗒️ alteração do planejamento</strong>,
        que vai explicada numa <strong>ata à parte</strong> do Conselho (problemas elétricos do ar-condicionado, Escola das Adolescências, oficina de grafite, mural de encerramento…).
        O sistema já deixa uma <span style="color:#b45309;">sugestão</span> pela descrição da nota — confira e clique em <strong>Salvar</strong>.</div>
      <div class="pc-grid" style="grid-template-columns:1fr 1fr; gap:12px;">
        <div class="pc-card"><h3>📝 No Rol (planejado)</h3><div style="font-size:13px;"><strong>{sum(1 for d in desps if classes[d['id']]['destino'] == 'rol')}</strong> despesa(s) — R$ {_pc_moeda(tot_rol)}</div></div>
        <div class="pc-card"><h3>🗒️ Na ata de alteração</h3><div style="font-size:13px; line-height:1.6;">{resumo_ata}</div></div></div>
      <form method="post" action="/prestacao-contas/planejamento/salvar?ano={ano}" class="pc-card"><h3>1️⃣ Classifique as despesas de {ano}</h3>
        {f'<div class="pc-aviso" style="font-size:12.5px; margin-bottom:6px;">{n_sug} despesa(s) ainda com sugestão automática (não salvas).</div>' if n_sug else ''}
        <div style="overflow-x:auto;"><table class="pc-tab"><thead><tr><th>Despesa</th><th>Fornecedor / documento</th><th>Especificação / itens</th><th style="text-align:right;">Valor</th><th>Destino</th><th>Motivo (se for para a ata)</th></tr></thead>
        <tbody>{linhas or '<tr><td colspan="6" style="padding:16px; text-align:center;">Nenhuma despesa neste exercício.</td></tr>'}</tbody></table></div>
        <div style="margin-top:10px;"><button class="btn btn-primary">💾 Salvar classificação</button></div></form>
      <div class="pc-card"><h3>2️⃣ Rol de Materiais — só com o planejado</h3>
        <p style="font-size:12.5px; margin:0 0 6px; color:var(--text-muted);">“Montar” troca o Bloco 2 do Rol de cada conta pelas linhas das despesas planejadas (no formato do seu modelo: <code>Categoria | Item</code>, unidade e quantidade “-”).
        Se as razões (Bloco 3) estiverem em branco, entra um texto sobre Chromebooks, impressora e material de escritório — dá para mudar em Documentos. A <strong>data (Bloco 4)</strong> não é preenchida: escreva a data real em que o Rol for assinado.</p>
        {rol_cards or '<div style="font-size:13px;">Cadastre as contas em “Contas e saldos”.</div>'}</div>
      <form method="post" action="/prestacao-contas/planejamento/ata?ano={ano}" class="pc-card"><h3>3️⃣ Ata de alteração do planejamento (uma só, vale para todas as contas)</h3>
        <p style="font-size:12.5px; margin:0 0 6px; color:var(--text-muted);">A ata lista, para cada motivo, as despesas marcadas acima (nota, fornecedor, especificação e valor). Os textos já vêm escritos — revise e ajuste com os fatos da Escola.
        Depois: 🖨️ imprimir → assinar → enviar em <strong>Documentos e ZIP</strong> (vira <code>11_ata_alteracao_planejamento.pdf</code> no ZIP das contas que têm despesas fora do Rol).</p>
        <div class="pc-grid"><label>Data da reunião<input type="date" name="data" value="{e(ata_r['data'] if ata_r else '')}"></label>
          <label>Hora<input name="hora" value="{e(ata_r['hora'] if ata_r else '')}" placeholder="14:00"></label>
          {presentes_html}
          <label style="grid-column:1/-1;">Abertura (o que estava no Rol)<textarea name="abertura" rows="3">{html.escape((ata_r['abertura'] if ata_r and ata_r['abertura'] is not None else abertura_pad))}</textarea></label>
          {textos_html}</div>
        <div style="margin-top:8px; display:flex; gap:8px;"><button class="btn btn-primary pc-mini">💾 Salvar textos da ata</button>
          <a class="btn pc-mini" target="_blank" href="/prestacao-contas/doc/ata_alt?ano={ano}">🖨️ Gerar a ata para imprimir</a></div></form>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/planejamento/salvar")
async def pc_planejamento_salvar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    conn = _pc_db()
    n = 0
    for k, v in form.items():
        m = re.match(r"^dest_(\d+)$", k)
        if not m or v not in ("rol", "ata"):
            continue
        did = int(m.group(1))
        mot = str(form.get(f"mot_{did}") or "outro")
        mot = mot if (v == "ata" and mot in PC_ROL_MOTIVOS) else ("" if v == "rol" else "outro")
        n += conn.execute("UPDATE pc_despesa SET rol_destino = ?, rol_motivo = ? WHERE id = ? AND exercicio = ?", (v, mot, did, ano)).rowcount
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/planejamento?ano={ano}", f"Classificação salva ({n} despesa(s)).")


@router.post("/prestacao-contas/planejamento/montar-rol")
def pc_planejamento_montar_rol(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    if g not in PC_GRUPOS:
        return _pc_redir(f"/prestacao-contas/planejamento?ano={ano}", erro="Conta inválida.")
    conn = _pc_db()
    lst = _pc_rol_linhas_planejadas(conn, ano, g)
    if not lst:
        conn.close()
        return _pc_redir(f"/prestacao-contas/planejamento?ano={ano}", erro=f"Nenhuma despesa planejada no {PC_GRUPOS[g]}.")
    esp = "\n".join(f"{x} ; - ; -" for x in lst)
    r = conn.execute("SELECT * FROM pc_rol WHERE exercicio = ? AND grupo = ?", (ano, g)).fetchone()
    raz = (r["razoes"] if r and (r["razoes"] or "").strip() else PC_ROL_RAZOES_PADRAO.format(ano=ano))
    conn.execute("""INSERT INTO pc_rol (exercicio, grupo, especificacao, razoes, local_data) VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(exercicio, grupo) DO UPDATE SET especificacao = excluded.especificacao, razoes = excluded.razoes""",
                 (ano, g, esp, raz, r["local_data"] if r else ""))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/planejamento?ano={ano}", f"Rol do {PC_GRUPOS[g]} montado com {len(lst)} linha(s).")


@router.post("/prestacao-contas/planejamento/ata")
async def pc_planejamento_ata(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    conn = _pc_db()
    _r, textos = _pc_ata_alt_textos(conn, ano)
    for k in PC_ROL_MOTIVOS:
        if f"texto_{k}" in form:
            textos[k] = str(form.get(f"texto_{k}") or "").strip()[:4000]
    try:
        pres = [[str(x[0]).strip()[:120], str(x[1] if len(x) > 1 else "").strip()[:60] or "Convidado(a)"]
                for x in json.loads(str(form.get("presentes") or "[]")) if isinstance(x, list) and x and str(x[0]).strip()][:40]
        pres_json = json.dumps(pres, ensure_ascii=False)
    except ValueError:
        pres_json = _r["presentes"] if _r else None
    conn.execute("""INSERT INTO pc_ata_alt (exercicio, data, hora, textos, abertura, presentes) VALUES (?, ?, ?, ?, ?, ?)
                    ON CONFLICT(exercicio) DO UPDATE SET data = excluded.data, hora = excluded.hora, textos = excluded.textos, abertura = excluded.abertura,
                    presentes = excluded.presentes""",
                 (ano, _pc_data_iso(str(form.get("data") or "")), str(form.get("hora") or "").strip()[:10], json.dumps(textos, ensure_ascii=False),
                  str(form.get("abertura") or "").strip()[:3000], pres_json))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/planejamento?ano={ano}", "Textos da ata salvos.")


def pc_doc_ata_alt(request: Request):
    """Ata do Conselho com a alteração do planejamento: as despesas fora do Rol, agrupadas por motivo."""
    ano = _pc_ano(request)
    conn = _pc_db()
    cfg = _pc_config(conn)
    ata_r, textos = _pc_ata_alt_textos(conn, ano)
    desps = _pc_despesas(conn, ano)
    por_mot = {}
    for d in desps:
        c = _pc_rol_classif(conn, d)
        if c["destino"] == "ata" and _pc_valor_pago(d) > 0:  # despesa sem valor (rascunho) não entra na ata
            por_mot.setdefault(c["motivo"], []).append(d)
    grupos_usados = []
    for lst in por_mot.values():
        for d in lst:
            for g in sorted(d["grupos"]):
                if g not in grupos_usados:
                    grupos_usados.append(g)
    conn.close()
    e = html.escape
    b = lambda s: f"{e(_pc_titulo(s))}" if s else "________________________"
    try:
        dd = date.fromisoformat(ata_r["data"] if ata_r else "")
        dia, mes, an = str(dd.day), PC_MESES[dd.month - 1], str(dd.year)
    except (TypeError, ValueError):
        dia, mes, an = "____", "__________", "______"
    presentes = _pc_ata_alt_presentes(ata_r, cfg)
    _fx = lambda f: f.replace("(a)", "")  # no texto: "Tesoureiro", "Secretário" (como no modelo da ata)
    pessoas = (", ".join(f"{b(n)} ({e(_fx(f))})" for n, f in presentes[:-1]) + (" e " if len(presentes) > 1 else "")
               + (f"{b(presentes[-1][0])} ({e(_fx(presentes[-1][1]))})" if presentes else "________________________"))
    nomes_prog = {"basico": "PDDE Básico", "qualidade": "PDDE Qualidade", "equidade": "PDDE Equidade"}
    gs = grupos_usados or list(PC_GRUPOS)
    progs_txt = nomes_prog[gs[0]] if len(gs) == 1 else ", ".join(nomes_prog[g] for g in gs[:-1]) + " e " + nomes_prog[gs[-1]]
    abertura = (ata_r["abertura"] if ata_r and ata_r["abertura"] is not None else
                "Inicialmente, foram apresentados os itens priorizados no Rol de Materiais, Bens e Serviços Prioritários do exercício — manutenção dos Chromebooks, "
                "aquisição de impressora e materiais de escritório —, cuja aquisição foi realizada conforme o planejado.")
    blocos, total = "", 0.0
    for n, k in enumerate([k for k in PC_ROL_MOTIVOS if k in por_mot], 1):
        lst = por_mot[k]
        sub = sum(_pc_valor_pago(d) for d in lst)
        total += sub
        itens = "; ".join(
            f"{e(d['doc_tipo'] or 'NF')} nº {e(d['doc_numero'] or 's/n')}, de {_pc_br(d['doc_data']) or '__/__/____'}, {e(d['fornecedor_nome'] or '')}"
            f"{' (' + e((d['especificacao'] or '').strip()) + ')' if (d['especificacao'] or '').strip() else ''}, no valor de R$ {_pc_moeda(_pc_valor_pago(d))}"
            f" ({', '.join(nomes_prog[g] for g in sorted(d['grupos'])) or 'conta não informada'})" for d in lst)
        titulo = PC_ROL_MOTIVOS[k][0].split(" ", 1)[1]
        blocos += (f'<div class="ata" style="margin-top:2.5mm; text-indent:10mm;"><b>{n}. {e(titulo)}.</b> {e(textos.get(k) or "________________________________________________")} '
                   f'Despesa(s) realizada(s): {itens}. Subtotal: R$ {_pc_moeda(sub)}.</div>')
    if not blocos:
        blocos = '<div class="ata" style="margin-top:2.5mm;">(Nenhuma despesa marcada como alteração do planejamento na aba “Rol e planejamento”.)</div>'
    assinaturas = presentes or [("", "Assinatura"), ("", "Assinatura")]
    corpo = f"""<div class="pg"><div class="ata centro" style="font-weight:700; font-size:12pt; text-align:center; margin:4mm 0 2mm;">ATA DE REUNIÃO DO CONSELHO COMUNITÁRIO ESCOLAR</div>
      <div class="ata centro" style="font-weight:700; font-size:11pt; text-align:center; margin-bottom:2mm;">ALTERAÇÃO DO PLANEJAMENTO DA APLICAÇÃO DOS RECURSOS – EXERCÍCIO DE {ano}</div>
      <div class="ata centro" style="font-weight:700; font-size:10pt; text-align:center; margin-bottom:5mm;">Programa Dinheiro Direto na Escola - PDDE e Ações Integradas</div>
      <div class="ata" style="text-indent:10mm;">Aos {dia} dias do mês de {mes} do ano de {an}, às {e(ata_r['hora']) if ata_r and ata_r['hora'] else '_____'} horas, reuniram-se nas dependências da
      {e(_pc_titulo(cfg['escola_nome']))}, situada à {e(_pc_titulo(cfg['endereco']))}, {e(cfg['municipio'])}/{e(cfg['uf'])}, {"os membros do Conselho Comunitário Escolar e demais presentes" if any(f in ("Convidado(a)",) or f not in ("Presidente", "Vice-presidente", "Tesoureiro(a)", "Secretário(a)", "Membro", "Conselho Fiscal") for _n, f in presentes) else "os membros do Conselho Comunitário Escolar"}, a saber: {pessoas},
      para deliberar sobre a alteração do planejamento da aplicação dos recursos do {e(progs_txt)} no exercício de {ano}, em relação ao Rol de Materiais, Bens e Serviços Prioritários.
      {e(abertura)} Em seguida, foi exposto que, no decorrer do ano letivo, surgiram necessidades não previstas no planejamento inicial, que exigiram a sua alteração, a saber:</div>
      {blocos}
      <div class="ata" style="margin-top:2.5mm; text-indent:10mm;">Após a exposição e a análise dos documentos, o Conselho Comunitário Escolar considerou que as despesas acima relacionadas são compatíveis com as
      finalidades do Programa e foram necessárias ao funcionamento da Escola e ao desenvolvimento das atividades pedagógicas, e aprovou a alteração do planejamento e a utilização dos
      recursos no valor total de R$ {_pc_moeda(total)}. Nada mais havendo a tratar, a presente ata foi lavrada, lida e aprovada pelos membros presentes, sendo assinada por todos para que
      produza os efeitos legais.</div>
      <div class="ata-ass">{"".join(f'<div>{e(_pc_titulo(n)) if n else "&nbsp;"}<br><span style="font-size:9pt;">{f}</span></div>' for n, f in assinaturas)}</div></div>"""
    return _pc_pagina_doc("Ata de Alteração do Planejamento", corpo)


# ---------- copiar para o Drive (planilhas da SME) ----------
def _pc_cel_limpa(v) -> str:
    """Valor seguro para colar no Google Planilhas: sem tabulação/quebra de linha, sem aspas
    (aspas no início desalinham as colunas) e sem =, + ou @ no começo (viraria fórmula)."""
    v = " ".join(str(v if v is not None else "").replace("\t", " ").split())
    v = v.replace('"', "”")
    while v[:1] in ("=", "+", "@"):
        v = v[1:].lstrip()
    return v


def _pc_tsv(celulas: list) -> str:
    return "\t".join(_pc_cel_limpa(c) for c in celulas)


def _pc_col_letra(n: int) -> str:
    """1 → A, 27 → AA."""
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


# Colunas de cada planilha da SME: (título, quantas colunas a célula mesclada ocupa, alinhamento).
PC_COLS_DE = [("19 Item", 1, "center"), ("20 Favorecido", 6, "left"), ("21 CNPJ/CPF", 3, "center"), ("22 Especificação", 7, "left"),
              ("23 Origem", 2, "center"), ("24 Natureza", 2, "center"), ("25 Tipo", 1, "center"), ("25 Nº", 2, "center"),
              ("25 Data", 2, "center"), ("26 Nº Ch/OP", 2, "center"), ("26 Data", 2, "center"), ("27 Valor", 3, "center")]
PC_COLS_RB = [("Tipo", 1, "center"), ("Nº", 1, "center"), ("Data", 1, "center"), ("Descrição", 2, "left"), ("Quant.", 1, "center"), ("Valor unit.", 1, "center")]
PC_COLS_TD = [("Item", 1, "center"), ("Descrição", 3, "left"), ("Quant.", 1, "center"), ("NF", 1, "center"), ("Data", 1, "center"), ("Valor unit.", 1, "center")]


def _pc_botoes_grade(rotulo: str, linhas: list, cols: list, cel_inicial: str, fonte_pt: int, aviso: str = "") -> str:
    """Botão que copia as linhas no formato de TABELA (o Google Planilhas entende as células mescladas)
    + plano B: copiar coluna por coluna (cola só na 1ª célula de cada mescla — nunca dá erro)."""
    linhas = [[_pc_cel_limpa(v) for v in l] for l in linhas]
    m = re.match(r"([A-Z]+)(\d+)", cel_inicial)
    col0 = sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(m.group(1))))
    lin0 = int(m.group(2))
    grade = json.dumps({"c": [c[1] for c in cols], "a": [c[2] for c in cols], "f": fonte_pt, "r": linhas}, ensure_ascii=False)
    btn = (f'<button type="button" class="btn pc-mini" style="font-weight:600;" onclick="pcCopiarGrade(this)" data-grade="{html.escape(grade, quote=True)}">'
           f'📋 {html.escape(rotulo)}</button>')
    col_btns, c = "", col0
    for i, (tit, span, _a) in enumerate(cols):
        txt = "\n".join(l[i] for l in linhas)
        col_btns += (f'<button type="button" class="btn pc-mini" style="margin:2px;" onclick="pcCopiar(this)" data-txt="{html.escape(txt, quote=True)}">'
                     f'{_pc_col_letra(c)}{lin0} · {html.escape(tit)}</button>')
        c += span
    return f"""<div style="margin:6px 0;">{btn} <span style="font-size:12px; color:var(--text-muted);">→ clique na célula <strong>{cel_inicial}</strong> da planilha e cole com <strong>Ctrl+V</strong>{aviso}</span>
      <details style="margin-top:4px; font-size:12.5px;"><summary style="cursor:pointer; color:var(--text-muted);">Deu erro ou colou torto? Copie coluna por coluna (mais lento, mas sempre funciona)</summary>
        <div style="margin:6px 0 2px;">Clique num botão, vá na planilha, clique na célula escrita no botão e cole (Ctrl+V). Repita para cada coluna.</div>{col_btns}</details></div>"""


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
        linhas_de, tab = [], ""
        for n, l in enumerate(t["linhas"], 1):
            d = l["despesa"]
            linhas_de.append([n, d["fornecedor_nome"] or "", _pc_fmt_cnpj(d["fornecedor_cnpj"]), d["especificacao"] or "", "FNDE", l["natureza"],
                              d["doc_tipo"] or "NF", d["doc_numero"] or "", _pc_br(d["doc_data"]), d["pag_numero"] or "-", _pc_br(d["pag_data"]), _pc_moeda(l["valor"])])
            tab += "<tr>" + "".join(f'<td class="pc-cp" title="clique para copiar">{html.escape(str(v))}</td>' for v in
                                    [n, d["fornecedor_nome"], _pc_fmt_cnpj(d["fornecedor_cnpj"]), d["especificacao"], "FNDE", l["natureza"], d["doc_tipo"] or "NF",
                                     d["doc_numero"], _pc_br(d["doc_data"]), d["pag_numero"] or "-", _pc_br(d["pag_data"]), _pc_moeda(l["valor"])]) + "</tr>"
        paginas = [linhas_de[i:i + 15] for i in range(0, len(linhas_de), 15)]
        botoes = "".join(_pc_botoes_grade(f"Copiar itens {i * 15 + 1}–{i * 15 + len(p)}", p, PC_COLS_DE, f"A{27 + i * 47}", 7,
                                          "" if len(paginas) == 1 else f" (página {i + 1} do demonstrativo)") for i, p in enumerate(paginas))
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
          A cópia já vai no formato de tabela, respeitando as células mescladas da planilha (Favorecido de B a G, CNPJ de H a J etc.).</div>{botoes or '<em>Sem despesas.</em>'}
          <div style="overflow-x:auto; margin-top:8px;"><table class="pc-tab"><thead><tr><th>19</th><th>20 Favorecido</th><th>21 CNPJ</th><th>22 Especificação</th><th>23</th><th>24</th><th>Tipo</th><th>Nº</th><th>Data</th><th>Ch/OP</th><th>Data</th><th>27 Valor</th></tr></thead><tbody>{tab}</tbody></table></div></div>"""
    bens = _pc_bens(conn, ano, grupo)
    desc_bens = _pc_desconto_bens(conn, ano, grupo, bens)
    conn.close()
    rb = [[b["despesa"]["doc_tipo"] or "NF", b["despesa"]["doc_numero"], _pc_br(b["despesa"]["doc_data"]),
           b["item"]["descricao"], _pc_qtd(b["item"]["qtd"]), _pc_moeda(b["item"]["vunit"])] for b in bens]
    td = [[n, b["item"]["descricao"], _pc_qtd(b["item"]["qtd"]), b["despesa"]["doc_numero"], _pc_br(b["despesa"]["doc_data"]), _pc_moeda(b["item"]["vunit"])]
          for n, b in enumerate(bens, 1)]
    abas = "".join(f'<a href="?ano={ano}&grupo={g}" class="btn{" btn-primary" if g == grupo else ""}">{n}</a>' for g, n in PC_GRUPOS.items())
    content = _pc_nav(ano, "drive") + f"""<div style="display:flex; gap:8px; flex-wrap:wrap; margin-bottom:12px;">{abas}</div>
      <div class="pc-card" style="font-size:13px; background:#fffbeb; border-color:#fcd34d;">⚠️ O manual (item 9.1) manda preencher as planilhas <strong>dentro do Drive</strong>, acessando pelo site
      <a href="https://pdde.smevr.com.br/home" target="_blank">pdde.smevr.com.br</a>. Aqui estão as linhas prontas para colar — <strong>não apague as fórmulas</strong> (colunas de TOTAL).
      Teste colando uma vez e confira; se a planilha estiver com outro layout, use a tabela abaixo (clique numa célula para copiar só aquele valor).</div>
      {blocos}
      <div class="pc-card"><h3>📗 Relação de Bens — {len(bens)} bem(ns)</h3>
        {_pc_botoes_grade("Copiar linhas", rb, PC_COLS_RB, "A20", 10, " — vai até a coluna G; o TOTAL (coluna H) é fórmula, não mexa") if rb else '<em>Sem bens.</em>'}
        {f'<div style="font-size:13px; margin-top:6px;">Linha <strong>DESCONTO</strong> (célula H31): <span class="pc-cp" style="cursor:pointer;"><strong>{_pc_moeda(desc_bens)}</strong></span></div>' if desc_bens else ''}</div>
      <div class="pc-card"><h3>📗 Termo de Doação — {len(bens)} bem(ns)</h3>
        {_pc_botoes_grade("Copiar linhas", td, PC_COLS_TD, "A11", 10, " — vai até a coluna H; o TOTAL é fórmula, não mexa") if td else '<em>Sem bens.</em>'}
        {f'<div style="font-size:13px; margin-top:6px;">Linha <strong>DESCONTO</strong> (célula I28): <span class="pc-cp" style="cursor:pointer;"><strong>{_pc_moeda(desc_bens)}</strong></span></div>' if desc_bens else ''}</div>
      <script>
      function pcOk(b) {{ if (b.dataset.o) return; b.dataset.o = b.innerHTML; b.innerHTML = '✓ Copiado! Agora cole na planilha';
        setTimeout(function() {{ b.innerHTML = b.dataset.o; delete b.dataset.o; }}, 2500); }}
      function pcCopiar(b) {{ var t = b.getAttribute('data-txt'); navigator.clipboard.writeText(t).then(function() {{ pcOk(b); }}, function() {{ alert('O navegador não deixou copiar. Tente de novo.'); }}); }}
      function pcEsc(v) {{ return String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }}
      // Copia em dois formatos: TABELA (com as células mescladas, que o Google Planilhas usa) e texto simples (reserva).
      function pcCopiarGrade(b) {{
        var g = JSON.parse(b.getAttribute('data-grade'));
        var h = '<table style="border-collapse:collapse; font-family:Arial; font-size:' + g.f + 'pt;"><tbody>', txt = [];
        g.r.forEach(function(lin) {{
          h += '<tr>'; var tl = [];
          lin.forEach(function(v, i) {{
            var s = g.c[i];
            h += '<td' + (s > 1 ? ' colspan="' + s + '"' : '') + ' style="border:1px solid #000000; text-align:' + g.a[i] + '; vertical-align:middle; font-family:Arial; font-size:' + g.f + 'pt;">' + pcEsc(v) + '</td>';
            tl.push(v); for (var k = 1; k < s; k++) tl.push('');
          }});
          h += '</tr>'; txt.push(tl.join('\\t'));
        }});
        h += '</tbody></table>';
        var plano = txt.join('\\n');
        var reserva = function() {{ navigator.clipboard.writeText(plano).then(function() {{ pcOk(b); }}); }};
        try {{
          if (window.ClipboardItem && navigator.clipboard.write) {{
            navigator.clipboard.write([new ClipboardItem({{'text/html': new Blob([h], {{type: 'text/html'}}), 'text/plain': new Blob([plano], {{type: 'text/plain'}})}})])
              .then(function() {{ pcOk(b); }}, reserva);
          }} else {{ reserva(); }}
        }} catch (e) {{ reserva(); }}
      }}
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


# ==========================================================================================
#  LIVRO CAIXA (21/12/2026)
#  - Programas do PDDE: montado sozinho com o que já está no sistema (saldo anterior, crédito do repasse,
#    rendimentos mês a mês, recursos próprios, devoluções e os pagamentos de cada despesa) + lançamentos avulsos.
#  - Recursos próprios (Cantina, eventos, passeios…): livros preenchidos na tela.
#  - Download no formato do modelo oficial (12 abas, uma por mês). Se o modelo for enviado em Dados da UEx → Modelos,
#    o sistema usa o próprio arquivo; senão monta uma cópia no mesmo formato.
# ==========================================================================================
import calendar as _pc_cal
import zipfile as _pc_zip
from copy import copy as _pc_copy

PC_LC_LINHAS = 22  # linhas de lançamento por mês no modelo (12 a 33)
PC_LC_SUGESTOES = ["Venda da cantina", "Compra de mercadorias para a cantina", "Arrecadação do evento", "Despesa do evento",
                   "Pagamento do passeio pelos responsáveis", "Pagamento do transporte do passeio", "Pagamento de ingressos do passeio",
                   "Depósito na conta", "Tarifa bancária", "Doação recebida"]


def _pc_lc_fim_mes(ano: int, mes: int) -> str:
    return f"{ano}-{mes:02d}-{_pc_cal.monthrange(ano, mes)[1]:02d}"


def _pc_lc_lanc_conta(conn, ano, c) -> tuple:
    """Lançamentos do Livro Caixa de um programa (conta do PDDE). Devolve (lançamentos, avisos)."""
    lancs, avisos = [], []
    nome = c["programa"] or PC_GRUPOS.get(c["grupo"], "PDDE")

    def add(data, hist, doc, nat, tipo, valor, auto=True, lid=None):
        v = round(float(valor or 0), 2)
        if abs(v) < 0.005:
            return
        if v < 0:
            v, tipo = -v, ("S" if tipo == "E" else "E")
        lancs.append({"data": data or "", "hist": hist, "doc": doc, "nat": nat, "tipo": tipo, "valor": v, "auto": auto, "id": lid})

    for campo_data, rot, doc, pares in (
            ("data_credito", f"Crédito do repasse — {nome}", "Extrato bancário", (("C", "credito_c"), ("K", "credito_k"))),
            ("data_proprios", "Recursos próprios depositados na conta", "Comprovante de depósito", (("C", "proprios_c"), ("K", "proprios_k"))),
            ("data_devol", "Devolução / estorno creditado na conta", "Extrato bancário",
             (("C", "devol_c"), ("K", "devol_k"), ("C", "saldo_devolvido_c"), ("K", "saldo_devolvido_k")))):
        tem = any((c[k] or 0) > 0.004 for _, k in pares)
        if not tem:
            continue
        dt = c[campo_data] or ""
        if not dt:
            avisos.append(f"Falta a data de “{rot}” — entrou em 01/01/{ano}. Informe a data abaixo.")
            dt = f"{ano}-01-01"
        for nat, k in pares:
            add(dt, rot, doc, nat, "E", c[k])
    # rendimentos: o total lançado no Demonstrativo (campo 11), distribuído pelos meses conforme os extratos do fundo
    tot = {"C": round(c["rend_c"] or 0, 2), "K": round(c["rend_k"] or 0, 2)}
    if tot["C"] or tot["K"]:
        ext = _pc_extratos_fi(conn, ano, c["grupo"])
        meses = [(m, ext[m]["liquido"] or 0) for m in sorted(ext) if abs(ext[m]["liquido"] or 0) > 0.004]
        soma = sum(v for _, v in meses)
        for nat in ("C", "K"):
            if not tot[nat]:
                continue
            if not meses or abs(soma) < 0.01:
                add(f"{ano}-12-31", "Rendimentos de aplicação financeira do exercício", "Extrato do fundo", nat, "E", tot[nat])
                continue
            vals = [round(tot[nat] * v / soma, 2) for _, v in meses]
            vals[-1] = round(vals[-1] + tot[nat] - sum(vals), 2)
            for (m, _), v in zip(meses, vals):
                add(_pc_lc_fim_mes(ano, m), f"Rendimentos de aplicação financeira — {PC_MESES[m - 1]}", "Extrato do fundo", nat, "E", v)
        if not meses:
            avisos.append("Rendimentos lançados em 31/12 (de uma vez). Para separar mês a mês, suba os extratos na aba 📈 Rendimentos.")
    # pagamentos das despesas
    for l in _pc_linhas_de(conn, ano, [c["id"]]):
        d = l["despesa"]
        dt = d["pag_data"] or d["doc_data"] or ""
        if not dt:
            avisos.append(f"A despesa {d['doc_tipo'] or 'NF'} {d['doc_numero'] or ''} ({d['fornecedor_nome'] or 'sem fornecedor'}) está sem data — ficou fora do livro.")
            continue
        hist = (d["especificacao"] or "Pagamento") + " — " + (d["fornecedor_nome"] or "")
        doc = f"{d['doc_tipo'] or 'NF'} {d['doc_numero'] or ''}".strip() + (f" / {d['pag_tipo'] or 'Pag.'} {d['pag_numero']}" if d["pag_numero"] else "")
        add(dt, hist, doc, l["natureza"], "S", l["valor"])
    for r in conn.execute("SELECT * FROM pc_livro_lanc WHERE conta_id = ? AND exercicio = ?", (c["id"], ano)).fetchall():
        add(r["data"], r["historico"], r["documento"], r["natureza"], r["tipo"], r["valor"], auto=False, lid=r["id"])
    return lancs, avisos


def _pc_lc_lanc_livro(conn, lv) -> list:
    out = []
    for r in conn.execute("SELECT * FROM pc_livro_lanc WHERE livro_id = ?", (lv["id"],)).fetchall():
        out.append({"data": r["data"] or "", "hist": r["historico"] or "", "doc": r["documento"] or "", "nat": r["natureza"] or "C",
                    "tipo": r["tipo"] or "E", "valor": round(r["valor"] or 0, 2), "auto": False, "id": r["id"]})
    return out


def _pc_lc_meses(ano, lancs, sc, sk) -> tuple:
    """Separa por mês e calcula os saldos (igual às fórmulas da planilha). Devolve (meses, fora_do_ano)."""
    fora = [l for l in lancs if not str(l["data"]).startswith(f"{ano}-")]
    meses, ic, ik = [], round(sc or 0, 2), round(sk or 0, 2)
    for m in range(1, 13):
        ls = sorted([l for l in lancs if str(l["data"])[:7] == f"{ano}-{m:02d}"], key=lambda l: (l["data"], 0 if l["tipo"] == "E" else 1, l["hist"]))
        soma = lambda nat, tipo: round(sum(l["valor"] for l in ls if l["nat"] == nat and l["tipo"] == tipo), 2)
        mm = {"mes": m, "ini_c": ic, "ini_k": ik, "lancs": ls, "ent_c": soma("C", "E"), "sai_c": soma("C", "S"), "ent_k": soma("K", "E"), "sai_k": soma("K", "S")}
        mm["fim_c"] = round(ic + mm["ent_c"] - mm["sai_c"], 2)
        mm["fim_k"] = round(ik + mm["ent_k"] - mm["sai_k"], 2)
        ic, ik = mm["fim_c"], mm["fim_k"]
        meses.append(mm)
    return meses, fora


# ---------- planilha (.xlsx) no formato do modelo oficial ----------
def _pc_lc_aba_nova(wb, nome_aba):
    """Monta uma aba igual à do modelo oficial (usada quando o modelo não foi enviado)."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    ws = wb.create_sheet(nome_aba)
    fino, medio = Side(style="thin"), Side(style="medium")
    fill = lambda cor: PatternFill("solid", fgColor=cor)
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col, w in (("A", 3.86), ("B", 9.57), ("C", 43.29), ("D", 19.43), ("E", 15.43), ("F", 14.71), ("G", 16.14), ("H", 13), ("I", 6.86),
                   ("J", 16.14), ("K", 13), ("L", 13)):
        ws.column_dimensions[col].width = w
    for r in range(1, 41):
        ws.row_dimensions[r].height = 18.75
    moeda = '_-[$R$-416]\\ * #,##0.00_-;\\-[$R$-416]\\ * #,##0.00_-;_-[$R$-416]\\ * "-"??_-;_-@'

    def cel(ref, v=None, b=False, sz=11, cor=None, borda=None, al=centro, fmt=None):
        c = ws[ref]
        if v is not None:
            c.value = v
        c.font = Font(name="Calibri", bold=b, size=sz)
        if cor:
            c.fill = fill(cor)
        if borda:
            c.border = borda
        c.alignment = al
        if fmt:
            c.number_format = fmt
        return c
    caixa = lambda e=fino, d=fino, t=fino, b=fino: Border(left=e, right=d, top=t, bottom=b)
    ws.merge_cells("C1:L1")
    cel("C1", "LIVRO CAIXA - CONSELHO COMUNITÁRIO ESCOLAR DA(o)", b=True, sz=18)
    for rng in ("B4:C5", "D4:H5", "I4:L5"):
        ws.merge_cells(rng)
        for row in ws[rng]:
            for c in row:
                c.border = caixa(medio, medio, medio, medio)
    cel("B4", "", b=True, sz=28)
    cel("D4", "", b=True, sz=28)
    cel("I4", "FOLHA:", b=True, sz=20, al=Alignment(horizontal="left", vertical="center"))
    for r, rot, cor in ((7, "SALDO ANTERIOR DE CUSTEIO", "C5E0B3"), (8, "SALDO ANTERIOR DE CAPITAL", "BDD6EE")):
        ws.merge_cells(f"B{r}:C{r}")
        cel(f"B{r}", rot, cor=cor, borda=caixa(medio, medio, medio, medio))
        ws[f"C{r}"].border = caixa(medio, medio, medio, medio)
        cel(f"D{r}", 0, b=True, sz=10, cor=cor, borda=caixa(medio, medio, medio, medio), fmt=moeda)
    ws.merge_cells("J9:L9")
    cel("J9", "SALDO FINAL", b=True, borda=caixa(medio, medio, medio, medio))
    for c in ("K9", "L9"):
        ws[c].border = caixa(medio, medio, medio, medio)
    ws.merge_cells("E10:F10")
    ws.merge_cells("G10:H10")
    cel("E10", "CUSTEIO", b=True, cor="C5E0B3", borda=caixa())
    cel("F10", borda=caixa())
    cel("G10", "CAPITAL", b=True, cor="BDD6EE", borda=caixa())
    cel("H10", borda=caixa())
    for ref, v, cor in (("J10", "SALDO CUSTEIO", "E2EFD9"), ("K10", "SALDO CAPITAL", "DEEAF6"), ("L10", "SALDO TOTAL", "F2F2F2")):
        cel(ref, v, b=True, cor=cor, borda=caixa(medio, medio, fino, fino))
    for ref, v, cor in (("B11", "DATA", None), ("C11", "MOVIMENTO DO MÊS", None), ("D11", "DOCUMENTO", None), ("E11", "ENTRADA", "C5E0B3"),
                        ("F11", "SAÍDA", "C5E0B3"), ("G11", "ENTRADA", "BDD6EE"), ("H11", "SAÍDA", "BDD6EE")):
        cel(ref, v, b=True, cor=cor, borda=caixa())
    cel("J11", "=D7+E35", b=True, cor="E2EFD9", borda=caixa(medio, medio, fino, medio), fmt='#,##0.00_ ;[Red]\\-#,##0.00\\ ')
    cel("K11", "=D8+G35", b=True, cor="DEEAF6", borda=caixa(medio, medio, fino, medio), fmt='#,##0.00_ ;[Red]\\-#,##0.00\\ ')
    cel("L11", "=J11+K11", b=True, cor="F2F2F2", borda=caixa(medio, medio, fino, medio), fmt='#,##0.00_ ;[Red]\\-#,##0.00\\ ')
    for r in range(12, 34):
        cel(f"B{r}", borda=caixa(), fmt="dd/mm/yy")
        cel(f"C{r}", borda=caixa(), al=Alignment(horizontal="left", vertical="center", wrap_text=True))
        cel(f"D{r}", borda=caixa())
        for col, cor in (("E", "E2EFD9"), ("F", "E2EFD9"), ("G", "DEEAF6"), ("H", "DEEAF6")):
            cel(f"{col}{r}", cor=cor, borda=caixa(), fmt=moeda)
    for col in "BCDEFGH":
        cel(f"{col}34", cor="E7E6E6", borda=caixa(), fmt=moeda if col in "EFGH" else None)
    ws["D34"].value = "TOTAL DO MÊS"
    for col in "EFGH":
        ws[f"{col}34"].value = f"=SUM({col}12:{col}33)"
    ws.merge_cells("E35:F35")
    ws.merge_cells("G35:H35")
    for col in "BCDEFGH":
        cel(f"{col}35", b=col in "DEG", borda=caixa(), fmt=moeda if col in "EFGH" else None)
    ws["D35"].value = "SALDO DO MÊS"
    ws["E35"].value = "=E34-F34"
    ws["G35"].value = "=G34-H34"
    for rng, txt in (("B37:C38", "________________________________________________"), ("D37:H38", "________________________________________________"),
                     ("I37:L38", "________________________________________________")):
        ws.merge_cells(rng)
        cel(rng.split(":")[0], txt, b=True)
    for rng, txt in (("B39:C39", "Assinatura do(a) Tesoureiro(a)"), ("D39:H39", "Parecer do Conselho Fiscal(a)"), ("I39:L39", "Assinatura do(a) Presidente")):
        ws.merge_cells(rng)
        cel(rng.split(":")[0], txt, b=True)
    ws.freeze_panes = "A12"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:L39"
    return ws


def _pc_lc_expandir(ws, extra: int):
    """Abre mais linhas no mês (quando há mais de 22 lançamentos) e corrige as fórmulas."""
    baixo = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges if m.min_row >= 34]
    for m in [m for m in list(ws.merged_cells.ranges) if m.min_row >= 34]:
        ws.unmerge_cells(str(m))
    ws.move_range(f"A34:L{max(ws.max_row, 40)}", rows=extra)
    for r in range(34, 34 + extra):
        ws.row_dimensions[r].height = ws.row_dimensions[33].height
        for col in "ABCDEFGHIJKL":
            src, dst = ws[f"{col}33"], ws[f"{col}{r}"]
            if src.has_style:
                dst._style = _pc_copy(src._style)
    for r1, c1, r2, c2 in baixo:
        ws.merge_cells(start_row=r1 + extra, start_column=c1, end_row=r2 + extra, end_column=c2)
    tot, ult = 34 + extra, 33 + extra
    for col in "EFGH":
        ws[f"{col}{tot}"] = f"=SUM({col}12:{col}{ult})"
    ws[f"E{tot + 1}"] = f"=E{tot}-F{tot}"
    ws[f"G{tot + 1}"] = f"=G{tot}-H{tot}"
    ws["J11"] = f"=D7+E{tot + 1}"
    ws["K11"] = f"=D8+G{tot + 1}"


def _pc_lc_xlsx(conn, ano, titulo, sc, sk, lancs) -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    cfg = _pc_config(conn)
    modelo = os.path.join(PC_DIR, "modelos", "livro.xlsx")
    abas = []
    if os.path.exists(modelo):
        try:
            wb = load_workbook(modelo)
            abas = wb.worksheets[:12]
        except Exception:
            abas = []
    if len(abas) < 12:
        wb = Workbook()
        wb.remove(wb.active)
        abas = [_pc_lc_aba_nova(wb, f"{m}_{PC_MESES[m - 1].upper()}") for m in range(1, 13)]
    meses, _fora = _pc_lc_meses(ano, lancs, sc, sk)
    uex = (cfg.get("uex_nome") or "").strip()
    cab = ("LIVRO CAIXA - " + uex.upper()) if uex else ("LIVRO CAIXA - CONSELHO COMUNITÁRIO ESCOLAR DA(o) " + (cfg.get("escola_nome") or "").upper()).strip()
    tam = 28 if len(titulo) <= 14 else (18 if len(titulo) <= 26 else 12)
    for i, ws in enumerate(abas):
        mm = meses[i]
        # limpa restos do modelo (fórmulas soltas com #REF! abaixo das assinaturas)
        for r in range(40, min(ws.max_row, 1000) + 1):
            for col in ("J", "K"):
                v = ws[f"{col}{r}"].value
                if isinstance(v, str) and v.startswith("="):
                    ws[f"{col}{r}"].value = None
        ws["C1"].value = cab
        ws["B4"].value = titulo
        ws["B4"].font = Font(name="Calibri", bold=True, size=tam)
        ws["B4"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws["D4"].value = f"{PC_MESES[i].capitalize()} de {ano}"
        ws["I4"].value = f"FOLHA: {i + 1:02d}"
        if i == 0:
            ws["D7"].value = round(sc or 0, 2)
            ws["D8"].value = round(sk or 0, 2)
        else:
            ant = abas[i - 1].title
            ws["D7"].value = f"='{ant}'!J11"
            ws["D8"].value = f"='{ant}'!K11"
        n = len(mm["lancs"])
        if n > PC_LC_LINHAS:
            _pc_lc_expandir(ws, n - PC_LC_LINHAS)
        ws.print_area = f"A1:L{39 + max(0, n - PC_LC_LINHAS)}"  # uma folha por mês, com as assinaturas
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        for r in range(12, 12 + max(n, PC_LC_LINHAS)):
            for col in "BCDEFGH":
                ws[f"{col}{r}"].value = None
        for k, l in enumerate(mm["lancs"]):
            r = 12 + k
            try:
                ws[f"B{r}"].value = datetime.strptime(l["data"], "%Y-%m-%d")
            except ValueError:
                ws[f"B{r}"].value = l["data"]
            ws[f"B{r}"].number_format = "dd/mm/yy"
            ws[f"C{r}"].value = l["hist"]
            ws[f"C{r}"].alignment = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
            ws[f"D{r}"].value = l["doc"]
            col = {("C", "E"): "E", ("C", "S"): "F", ("K", "E"): "G", ("K", "S"): "H"}[(l["nat"], l["tipo"])]
            ws[f"{col}{r}"].value = l["valor"]
    wb.active = 0
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


def _pc_lc_titulo_conta(c) -> str:
    base = PC_GRUPOS.get(c["grupo"], "PDDE").upper()
    return f"{base} — {c['programa'].upper()}" if c["programa"] else base


def _pc_lc_nome_arq(t: str, ano) -> str:
    return "LIVRO_CAIXA_" + re.sub(r"[^A-Za-z0-9]+", "_", _pc_sem_acento(t)).strip("_").upper()[:60] + f"_{ano}.xlsx"


# ---------- telas ----------
def _pc_lc_tabela_meses(ano, meses, editar_url=None, volta="") -> str:
    """Quadro mês a mês (com saldo corrido). editar_url: base para excluir/editar lançamentos manuais."""
    h = ""
    for mm in meses:
        if not mm["lancs"]:
            h += (f'<div style="font-size:12.5px; color:var(--text-muted); padding:4px 0; border-bottom:1px solid var(--border);">'
                  f'<strong>{PC_MESES[mm["mes"] - 1].capitalize()}</strong> — sem movimento · saldo: custeio R$ {_pc_moeda(mm["fim_c"])} · capital R$ {_pc_moeda(mm["fim_k"])}</div>')
            continue
        sc, sk = mm["ini_c"], mm["ini_k"]
        linhas = ""
        for l in mm["lancs"]:
            v = l["valor"] if l["tipo"] == "E" else -l["valor"]
            if l["nat"] == "C":
                sc = round(sc + v, 2)
            else:
                sk = round(sk + v, 2)
            cel = lambda nat, tipo: f'R$ {_pc_moeda(l["valor"])}' if (l["nat"], l["tipo"]) == (nat, tipo) else ""
            acoes = ""
            if not l["auto"] and editar_url:
                acoes = f"""<details style="display:inline;"><summary class="btn pc-mini" style="display:inline-block;">✏️</summary>
                  <form method="post" action="{editar_url}/{l['id']}/editar?{volta}" style="display:flex; gap:4px; flex-wrap:wrap; margin-top:4px; min-width:520px;">
                    <input type="date" name="data" value="{html.escape(l['data'])}" style="width:140px;"><input name="historico" value="{html.escape(l['hist'], quote=True)}" style="width:200px;">
                    <input name="documento" value="{html.escape(l['doc'] or '', quote=True)}" placeholder="Documento" style="width:110px;">
                    <select name="natureza" style="width:auto;"><option value="C"{' selected' if l['nat'] == 'C' else ''}>Custeio</option><option value="K"{' selected' if l['nat'] == 'K' else ''}>Capital</option></select>
                    <select name="tipo" style="width:auto;"><option value="E"{' selected' if l['tipo'] == 'E' else ''}>Entrada</option><option value="S"{' selected' if l['tipo'] == 'S' else ''}>Saída</option></select>
                    <input name="valor" value="{_pc_moeda(l['valor'], '')}" style="width:100px;"><button class="btn pc-mini btn-primary">💾</button></form></details>
                  <form method="post" action="{editar_url}/{l['id']}/excluir?{volta}" style="display:inline;" onsubmit="return confirm('Excluir este lançamento?');">
                    <button class="btn pc-mini" style="color:var(--red);">🗑️</button></form>"""
            elif l["auto"]:
                acoes = '<span title="Vem das informações do sistema" style="font-size:11px; color:var(--text-muted);">automático</span>'
            linhas += f"""<tr><td style="white-space:nowrap;">{_pc_br(l['data'])}</td><td>{html.escape(l['hist'])}</td><td style="font-size:12px;">{html.escape(l['doc'] or '')}</td>
              <td class="pc-n" style="background:#f0fdf4;">{cel('C', 'E')}</td><td class="pc-n" style="background:#f0fdf4;">{cel('C', 'S')}</td>
              <td class="pc-n" style="background:#eff6ff;">{cel('K', 'E')}</td><td class="pc-n" style="background:#eff6ff;">{cel('K', 'S')}</td>
              <td class="pc-n" style="font-size:12px; color:var(--text-muted);">{_pc_moeda(sc)} / {_pc_moeda(sk)}</td><td style="white-space:nowrap;">{acoes}</td></tr>"""
        h += f"""<div style="margin:12px 0 4px;"><strong style="font-size:14.5px;">{PC_MESES[mm['mes'] - 1].capitalize()}</strong>
            <span style="font-size:12.5px; color:var(--text-muted);"> · saldo anterior: custeio R$ {_pc_moeda(mm['ini_c'])} · capital R$ {_pc_moeda(mm['ini_k'])}
            {' · <span class="pc-aviso">' + str(len(mm['lancs'])) + ' lançamentos (o modelo tem 22 linhas — a planilha ganha linhas extras sozinha)</span>' if len(mm['lancs']) > PC_LC_LINHAS else ''}</span></div>
          <div style="overflow-x:auto;"><table class="pc-tab"><thead><tr><th>Data</th><th>Movimento do mês</th><th>Documento</th>
            <th class="pc-n">Custeio entrada</th><th class="pc-n">Custeio saída</th><th class="pc-n">Capital entrada</th><th class="pc-n">Capital saída</th>
            <th class="pc-n">Saldo C / K</th><th></th></tr></thead><tbody>{linhas}</tbody>
            <tfoot><tr style="font-weight:700; background:#f9fafb;"><td colspan="3">Total do mês · saldo final: custeio R$ {_pc_moeda(mm['fim_c'])} · capital R$ {_pc_moeda(mm['fim_k'])}</td>
              <td class="pc-n">{_pc_moeda(mm['ent_c'])}</td><td class="pc-n">{_pc_moeda(mm['sai_c'])}</td><td class="pc-n">{_pc_moeda(mm['ent_k'])}</td><td class="pc-n">{_pc_moeda(mm['sai_k'])}</td>
              <td></td><td></td></tr></tfoot></table></div>"""
    return h


def _pc_lc_form_lanc(acao: str, ano, so_custeio_padrao=True) -> str:
    sug = "".join(f'<option value="{html.escape(x, quote=True)}">' for x in PC_LC_SUGESTOES)
    return f"""<form method="post" action="{acao}" class="pc-grid" style="align-items:end; grid-template-columns:repeat(auto-fill,minmax(150px,1fr));">
        <label>Data<input type="date" name="data" required min="{ano}-01-01" max="{ano}-12-31"></label>
        <label style="grid-column:span 2;">Movimento (histórico)<input name="historico" list="pc-lc-sug" required maxlength="120" placeholder="Ex.: Venda da cantina"></label>
        <label>Documento<input name="documento" maxlength="60" placeholder="Nota, recibo…"></label>
        <label>Entrada ou saída<select name="tipo"><option value="E">⬆️ Entrada</option><option value="S">⬇️ Saída</option></select></label>
        <label>Categoria<select name="natureza"><option value="C"{' selected' if so_custeio_padrao else ''}>Custeio</option><option value="K">Capital</option></select></label>
        <label>Valor (R$)<input name="valor" required inputmode="decimal" placeholder="0,00"></label>
        <div><button class="btn btn-primary">➕ Lançar</button></div>
        <datalist id="pc-lc-sug">{sug}</datalist></form>"""


@router.get("/prestacao-contas/livro-caixa", response_class=HTMLResponse)
def pc_livro_caixa(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    contas = _pc_contas(conn, ano)
    linhas = ""
    for c in contas:
        lancs, avisos = _pc_lc_lanc_conta(conn, ano, c)
        meses, fora = _pc_lc_meses(ano, lancs, c["saldo_ant_c"], c["saldo_ant_k"])
        ent = sum(m["ent_c"] + m["ent_k"] for m in meses)
        sai = sum(m["sai_c"] + m["sai_k"] for m in meses)
        n_av = len(avisos) + len(fora)
        linhas += f"""<tr><td><strong>{html.escape(_pc_nome_conta(c))}</strong></td>
          <td class="pc-n">{_pc_moeda((c['saldo_ant_c'] or 0) + (c['saldo_ant_k'] or 0))}</td><td class="pc-n" style="color:#15803d;">{_pc_moeda(ent)}</td>
          <td class="pc-n" style="color:#b91c1c;">{_pc_moeda(sai)}</td><td class="pc-n"><strong>{_pc_moeda(meses[-1]['fim_c'] + meses[-1]['fim_k'])}</strong>
            <div style="font-size:11px; color:var(--text-muted);">C {_pc_moeda(meses[-1]['fim_c'])} · K {_pc_moeda(meses[-1]['fim_k'])}</div></td>
          <td>{len(lancs)}</td><td>{'<span class="pc-aviso">⚠️ ' + str(n_av) + '</span>' if n_av else '<span class="pc-ok">✅</span>'}</td>
          <td style="white-space:nowrap;"><a class="btn pc-mini" href="/prestacao-contas/livro-caixa/conta/{c['id']}?ano={ano}">👁️ Abrir</a>
            <a class="btn pc-mini btn-primary" href="/prestacao-contas/livro-caixa/xlsx?ano={ano}&conta={c['id']}">📗 Baixar</a></td></tr>"""
    livros = conn.execute("SELECT * FROM pc_livro WHERE exercicio = ? ORDER BY nome", (ano,)).fetchall()
    lin_l = ""
    for lv in livros:
        lancs = _pc_lc_lanc_livro(conn, lv)
        meses, _ = _pc_lc_meses(ano, lancs, lv["saldo_ant_c"], lv["saldo_ant_k"])
        ent = sum(m["ent_c"] + m["ent_k"] for m in meses)
        sai = sum(m["sai_c"] + m["sai_k"] for m in meses)
        lin_l += f"""<tr><td><strong>{html.escape(lv['nome'])}</strong></td><td class="pc-n">{_pc_moeda((lv['saldo_ant_c'] or 0) + (lv['saldo_ant_k'] or 0))}</td>
          <td class="pc-n" style="color:#15803d;">{_pc_moeda(ent)}</td><td class="pc-n" style="color:#b91c1c;">{_pc_moeda(sai)}</td>
          <td class="pc-n"><strong>{_pc_moeda(meses[-1]['fim_c'] + meses[-1]['fim_k'])}</strong></td><td>{len(lancs)}</td>
          <td style="white-space:nowrap;"><a class="btn pc-mini" href="/prestacao-contas/livro-caixa/livro/{lv['id']}?ano={ano}">✏️ Abrir e lançar</a>
            <a class="btn pc-mini btn-primary" href="/prestacao-contas/livro-caixa/xlsx?ano={ano}&livro={lv['id']}">📗 Baixar</a></td></tr>"""
    modelo_ok = os.path.exists(os.path.join(PC_DIR, "modelos", "livro.xlsx"))
    conn.close()
    sug_btns = "".join(f'<button class="btn pc-mini" name="nome" value="{x}">➕ {x}</button>' for x in ("Cantina da Escola", "Eventos", "Passeios"))
    content = _pc_nav(ano, "livro") + _pc_msg(request) + f"""<style>.pc-n {{ text-align:right; white-space:nowrap; }}</style>
      <div class="pc-card" style="font-size:13px;">O <strong>Livro Caixa</strong> sai no formato da planilha oficial: <strong>12 abas, uma por mês</strong>, com entradas e saídas de
        custeio e de capital e o saldo passando de um mês para o outro.
        {'Usando o <strong>modelo oficial</strong> enviado em Dados da UEx.' if modelo_ok else f'O sistema monta a planilha no mesmo formato do modelo oficial (se quiser usar o próprio arquivo, envie em <a href="/prestacao-contas/config?ano={ano}">⚙️ Dados da UEx → Modelos</a>).'}</div>
      <div class="pc-card"><h3>📒 Programas do PDDE — montados sozinhos</h3>
        <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 8px;">Entram: saldo anterior, crédito do repasse, rendimentos (mês a mês, pelos extratos da aba 📈 Rendimentos), recursos próprios,
          devoluções e o pagamento de cada despesa (pela data do pagamento). Em “Abrir” você informa as datas que faltam e pode lançar algo avulso.</p>
        <div style="overflow-x:auto;"><table class="pc-tab"><thead><tr><th>Programa</th><th class="pc-n">Saldo anterior</th><th class="pc-n">Entradas</th><th class="pc-n">Saídas</th>
          <th class="pc-n">Saldo em 31/12</th><th>Lançamentos</th><th>Avisos</th><th></th></tr></thead>
          <tbody>{linhas or f'<tr><td colspan="8" style="padding:14px; text-align:center;">Cadastre os programas em <a href="/prestacao-contas/contas?ano={ano}">🏦 Contas e saldos</a>.</td></tr>'}</tbody></table></div>
        {f'<div style="margin-top:8px;"><a class="btn" href="/prestacao-contas/livro-caixa/todos?ano={ano}">🗂️ Baixar todos os livros (ZIP)</a></div>' if contas or livros else ''}</div>
      <div class="pc-card"><h3>🏪 Recursos próprios — Cantina, eventos, passeios…</h3>
        <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 8px;">Livros preenchidos aqui no sistema, lançamento por lançamento. Crie um livro para cada origem (ou um só para tudo).</p>
        <div style="overflow-x:auto;"><table class="pc-tab"><thead><tr><th>Livro</th><th class="pc-n">Saldo anterior</th><th class="pc-n">Entradas</th><th class="pc-n">Saídas</th>
          <th class="pc-n">Saldo em 31/12</th><th>Lançamentos</th><th></th></tr></thead>
          <tbody>{lin_l or '<tr><td colspan="7" style="padding:14px; text-align:center; color:var(--text-muted);">Nenhum livro ainda — crie abaixo.</td></tr>'}</tbody></table></div>
        <form method="post" action="/prestacao-contas/livro-caixa/livro/novo?ano={ano}" style="display:flex; gap:6px; flex-wrap:wrap; align-items:center; margin-top:10px;">
          <strong style="font-size:13px;">Criar livro:</strong> {sug_btns}</form>
        <form method="post" action="/prestacao-contas/livro-caixa/livro/novo?ano={ano}" style="display:flex; gap:6px; align-items:center; margin-top:6px;">
          <input name="nome" placeholder="Outro nome (ex.: Festa Junina, Formatura do 9º ano)" maxlength="60" style="max-width:340px;" required>
          <button class="btn pc-mini">➕ Criar</button></form></div>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.get("/prestacao-contas/livro-caixa/conta/{cid}", response_class=HTMLResponse)
def pc_livro_caixa_conta(request: Request, cid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    c = conn.execute("SELECT * FROM pc_conta WHERE id = ?", (cid,)).fetchone()
    if not c:
        conn.close()
        return _pc_redir(f"/prestacao-contas/livro-caixa?ano={ano}", erro="Programa não encontrado.")
    ano = c["exercicio"]
    lancs, avisos = _pc_lc_lanc_conta(conn, ano, c)
    meses, fora = _pc_lc_meses(ano, lancs, c["saldo_ant_c"], c["saldo_ant_k"])
    conn.close()
    for l in fora:
        avisos.append(f"“{l['hist']}” ({_pc_br(l['data']) or 'sem data'}) está fora de {ano} — não entra no livro deste ano.")
    datas = ""
    for k, rot, tem in (("data_credito", "Data do crédito do repasse", (c["credito_c"] or 0) + (c["credito_k"] or 0)),
                        ("data_proprios", "Data do depósito de recursos próprios", (c["proprios_c"] or 0) + (c["proprios_k"] or 0)),
                        ("data_devol", "Data da devolução / estorno", sum((c[x] or 0) for x in ("devol_c", "devol_k", "saldo_devolvido_c", "saldo_devolvido_k")))):
        if tem > 0.004:
            datas += f'<label>{rot} (R$ {_pc_moeda(tem)})<input type="date" name="{k}" value="{html.escape(c[k] or "")}"></label>'
    content = _pc_nav(ano, "livro") + _pc_msg(request) + f"""<style>.pc-n {{ text-align:right; white-space:nowrap; }}</style>
      <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin-bottom:10px;">
        <a class="btn pc-mini" href="/prestacao-contas/livro-caixa?ano={ano}">← Livro Caixa</a>
        <h2 style="margin:0; font-size:19px;">📒 {html.escape(_pc_nome_conta(c))} — {ano}</h2>
        <a class="btn btn-primary" style="margin-left:auto;" href="/prestacao-contas/livro-caixa/xlsx?ano={ano}&conta={cid}">📗 Baixar Livro Caixa (.xlsx)</a></div>
      {''.join(f'<div class="pc-aviso" style="font-size:12.5px; margin-bottom:4px;">⚠️ {html.escape(a)}</div>' for a in avisos)}
      <div class="pc-card"><h3>📅 Datas das entradas</h3>
        <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 6px;">Os valores vêm de 🏦 Contas e saldos; aqui só a data em que entraram na conta (veja no extrato).</p>
        {f'<form method="post" action="/prestacao-contas/livro-caixa/conta/{cid}/datas?ano={ano}"><div class="pc-grid">{datas}</div><button class="btn btn-primary pc-mini" style="margin-top:8px;">💾 Salvar datas</button></form>' if datas else '<em style="font-size:13px;">Este programa não tem crédito, recursos próprios nem devolução lançados em Contas e saldos.</em>'}</div>
      <div class="pc-card"><h3>➕ Lançamento avulso</h3>
        <p style="font-size:12.5px; color:var(--text-muted); margin:0 0 6px;">Para algo que não está nas despesas nem em Contas e saldos (ex.: tarifa bancária, estorno). O resto entra sozinho.</p>
        {_pc_lc_form_lanc(f"/prestacao-contas/livro-caixa/lanc/novo?ano={ano}&conta={cid}", ano)}</div>
      <div class="pc-card"><h3>📆 Mês a mês</h3>{_pc_lc_tabela_meses(ano, meses, "/prestacao-contas/livro-caixa/lanc", f"ano={ano}&conta={cid}")}</div>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/livro-caixa/conta/{cid}/datas")
async def pc_livro_caixa_conta_datas(request: Request, cid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    conn = _pc_db()
    for k in ("data_credito", "data_proprios", "data_devol"):
        if k in form:
            conn.execute(f"UPDATE pc_conta SET {k} = ? WHERE id = ?", (_pc_data_iso(str(form.get(k) or "")) or None, cid))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/livro-caixa/conta/{cid}?ano={ano}", "Datas salvas.")


@router.post("/prestacao-contas/livro-caixa/livro/novo")
async def pc_livro_novo(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    nome = " ".join(str(form.get("nome") or "").split())[:60]
    if not nome:
        return _pc_redir(f"/prestacao-contas/livro-caixa?ano={ano}", erro="Dê um nome ao livro.")
    conn = _pc_db()
    if conn.execute("SELECT 1 FROM pc_livro WHERE exercicio = ? AND lower(nome) = lower(?)", (ano, nome)).fetchone():
        conn.close()
        return _pc_redir(f"/prestacao-contas/livro-caixa?ano={ano}", erro=f"Já existe o livro “{nome}” em {ano}.")
    # saldo anterior = saldo final do mesmo livro no ano anterior, se existir
    ant = conn.execute("SELECT * FROM pc_livro WHERE exercicio = ? AND lower(nome) = lower(?)", (ano - 1, nome)).fetchone()
    sc = sk = 0.0
    if ant:
        mm, _ = _pc_lc_meses(ano - 1, _pc_lc_lanc_livro(conn, ant), ant["saldo_ant_c"], ant["saldo_ant_k"])
        sc, sk = mm[-1]["fim_c"], mm[-1]["fim_k"]
    lid = conn.execute("INSERT INTO pc_livro (exercicio, nome, saldo_ant_c, saldo_ant_k) VALUES (?, ?, ?, ?)", (ano, nome, sc, sk)).lastrowid
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/livro-caixa/livro/{lid}?ano={ano}", f"Livro “{nome}” criado — agora é só lançar." + (" Saldo anterior trazido do ano passado." if ant else ""))


@router.get("/prestacao-contas/livro-caixa/livro/{lid}", response_class=HTMLResponse)
def pc_livro_ver(request: Request, lid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    lv = conn.execute("SELECT * FROM pc_livro WHERE id = ?", (lid,)).fetchone()
    if not lv:
        conn.close()
        return _pc_redir(f"/prestacao-contas/livro-caixa?ano={_pc_ano(request)}", erro="Livro não encontrado.")
    ano = lv["exercicio"]
    lancs = _pc_lc_lanc_livro(conn, lv)
    meses, fora = _pc_lc_meses(ano, lancs, lv["saldo_ant_c"], lv["saldo_ant_k"])
    conn.close()
    ent = sum(m["ent_c"] + m["ent_k"] for m in meses)
    sai = sum(m["sai_c"] + m["sai_k"] for m in meses)
    content = _pc_nav(ano, "livro") + _pc_msg(request) + f"""<style>.pc-n {{ text-align:right; white-space:nowrap; }}</style>
      <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin-bottom:10px;">
        <a class="btn pc-mini" href="/prestacao-contas/livro-caixa?ano={ano}">← Livro Caixa</a>
        <h2 style="margin:0; font-size:19px;">🏪 {html.escape(lv['nome'])} — {ano}</h2>
        <a class="btn btn-primary" style="margin-left:auto;" href="/prestacao-contas/livro-caixa/xlsx?ano={ano}&livro={lid}">📗 Baixar Livro Caixa (.xlsx)</a></div>
      {''.join(f'<div class="pc-aviso" style="font-size:12.5px;">⚠️ “{html.escape(l["hist"])}” ({_pc_br(l["data"])}) está fora de {ano}.</div>' for l in fora)}
      <div class="pc-grid" style="grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); margin-bottom:12px;">
        <div class="pc-card" style="margin:0;"><div style="font-size:12px; color:var(--text-muted);">Saldo anterior</div><strong style="font-size:20px;">R$ {_pc_moeda((lv['saldo_ant_c'] or 0) + (lv['saldo_ant_k'] or 0))}</strong></div>
        <div class="pc-card" style="margin:0;"><div style="font-size:12px; color:var(--text-muted);">Entradas no ano</div><strong style="font-size:20px; color:#15803d;">R$ {_pc_moeda(ent)}</strong></div>
        <div class="pc-card" style="margin:0;"><div style="font-size:12px; color:var(--text-muted);">Saídas no ano</div><strong style="font-size:20px; color:#b91c1c;">R$ {_pc_moeda(sai)}</strong></div>
        <div class="pc-card" style="margin:0;"><div style="font-size:12px; color:var(--text-muted);">Saldo em 31/12</div><strong style="font-size:20px;">R$ {_pc_moeda(meses[-1]['fim_c'] + meses[-1]['fim_k'])}</strong></div></div>
      <div class="pc-card"><h3>➕ Novo lançamento</h3>{_pc_lc_form_lanc(f"/prestacao-contas/livro-caixa/lanc/novo?ano={ano}&livro={lid}", ano)}</div>
      <div class="pc-card"><h3>📆 Mês a mês</h3>{_pc_lc_tabela_meses(ano, meses, "/prestacao-contas/livro-caixa/lanc", f"ano={ano}&livro={lid}") if lancs else '<em>Nenhum lançamento ainda.</em>'}</div>
      <details class="pc-card"><summary style="cursor:pointer; font-weight:700;">⚙️ Nome e saldo anterior (1º de janeiro)</summary>
        <form method="post" action="/prestacao-contas/livro-caixa/livro/{lid}/salvar?ano={ano}" class="pc-grid" style="margin-top:8px; align-items:end;">
          <label>Nome do livro<input name="nome" value="{html.escape(lv['nome'], quote=True)}" required maxlength="60"></label>
          <label>Saldo anterior — custeio (R$)<input name="saldo_ant_c" value="{_pc_moeda(lv['saldo_ant_c'], '')}" inputmode="decimal"></label>
          <label>Saldo anterior — capital (R$)<input name="saldo_ant_k" value="{_pc_moeda(lv['saldo_ant_k'], '')}" inputmode="decimal"></label>
          <div><button class="btn btn-primary pc-mini">💾 Salvar</button></div></form>
        <form method="post" action="/prestacao-contas/livro-caixa/livro/{lid}/excluir?ano={ano}" style="margin-top:10px;"
              onsubmit="return confirm('Excluir o livro {html.escape(lv['nome'], quote=True)} e TODOS os lançamentos dele?');">
          <button class="btn pc-mini" style="color:var(--red);">🗑️ Excluir este livro</button></form></details>"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/livro-caixa/livro/{lid}/salvar")
async def pc_livro_salvar(request: Request, lid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    form = await request.form()
    nome = " ".join(str(form.get("nome") or "").split())[:60] or "Recursos próprios"
    conn = _pc_db()
    conn.execute("UPDATE pc_livro SET nome = ?, saldo_ant_c = ?, saldo_ant_k = ? WHERE id = ?",
                 (nome, round(_pc_num(str(form.get("saldo_ant_c") or "0")), 2), round(_pc_num(str(form.get("saldo_ant_k") or "0")), 2), lid))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/livro-caixa/livro/{lid}?ano={ano}", "Livro salvo.")


@router.post("/prestacao-contas/livro-caixa/livro/{lid}/excluir")
def pc_livro_excluir(request: Request, lid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    conn.execute("DELETE FROM pc_livro_lanc WHERE livro_id = ?", (lid,))
    conn.execute("DELETE FROM pc_livro WHERE id = ?", (lid,))
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/livro-caixa?ano={ano}", "Livro excluído.")


def _pc_lc_volta(request) -> str:
    ano = _pc_ano(request)
    cid, lid = request.query_params.get("conta") or "", request.query_params.get("livro") or ""
    if request.query_params.get("volta") == "cc":
        return f"/prestacao-contas/extrato-cc?ano={ano}"
    if cid.isdigit():
        return f"/prestacao-contas/livro-caixa/conta/{cid}?ano={ano}"
    if lid.isdigit():
        return f"/prestacao-contas/livro-caixa/livro/{lid}?ano={ano}"
    return f"/prestacao-contas/livro-caixa?ano={ano}"


def _pc_lc_ler_form(form, ano) -> tuple:
    data = _pc_data_iso(str(form.get("data") or ""))
    valor = round(_pc_num(str(form.get("valor") or "0")), 2)
    hist = " ".join(str(form.get("historico") or "").split())[:120]
    if not data or not data.startswith(f"{ano}-"):
        return None, f"Informe uma data de {ano}."
    if valor <= 0:
        return None, "Informe um valor maior que zero."
    if not hist:
        return None, "Escreva o movimento (histórico)."
    return {"data": data, "historico": hist, "documento": str(form.get("documento") or "").strip()[:60],
            "natureza": "K" if form.get("natureza") == "K" else "C", "tipo": "S" if form.get("tipo") == "S" else "E", "valor": valor}, ""


@router.post("/prestacao-contas/livro-caixa/lanc/novo")
async def pc_lc_lanc_novo(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    volta = _pc_lc_volta(request)
    cid, lid = request.query_params.get("conta") or "", request.query_params.get("livro") or ""
    d, erro = _pc_lc_ler_form(await request.form(), ano)
    if erro:
        return _pc_redir(volta, erro=erro)
    conn = _pc_db()
    conn.execute("""INSERT INTO pc_livro_lanc (exercicio, conta_id, livro_id, data, historico, documento, natureza, tipo, valor, criado_por)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                 (ano, int(cid) if cid.isdigit() else None, int(lid) if lid.isdigit() else None, d["data"], d["historico"], d["documento"],
                  d["natureza"], d["tipo"], d["valor"], prof["id"]))
    conn.commit()
    conn.close()
    return _pc_redir(volta, f"Lançado: {d['historico']} — R$ {_pc_moeda(d['valor'])} ({'entrada' if d['tipo'] == 'E' else 'saída'}, {_pc_br(d['data'])}).")


@router.post("/prestacao-contas/livro-caixa/lanc/{xid}/editar")
async def pc_lc_lanc_editar(request: Request, xid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    volta = _pc_lc_volta(request)
    d, erro = _pc_lc_ler_form(await request.form(), ano)
    if erro:
        return _pc_redir(volta, erro=erro)
    conn = _pc_db()
    conn.execute("UPDATE pc_livro_lanc SET data = ?, historico = ?, documento = ?, natureza = ?, tipo = ?, valor = ? WHERE id = ?",
                 (d["data"], d["historico"], d["documento"], d["natureza"], d["tipo"], d["valor"], xid))
    conn.commit()
    conn.close()
    return _pc_redir(volta, "Lançamento alterado.")


@router.post("/prestacao-contas/livro-caixa/lanc/{xid}/excluir")
def pc_lc_lanc_excluir(request: Request, xid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    conn.execute("DELETE FROM pc_livro_lanc WHERE id = ?", (xid,))
    conn.commit()
    conn.close()
    return _pc_redir(_pc_lc_volta(request), "Lançamento excluído.")


def _pc_lc_arquivo(conn, ano, cid="", lid="") -> tuple:
    """(nome do arquivo, bytes) do livro de um programa (cid) ou de recursos próprios (lid)."""
    if str(cid).isdigit():
        c = conn.execute("SELECT * FROM pc_conta WHERE id = ?", (int(cid),)).fetchone()
        if not c:
            return "", b""
        lancs, _ = _pc_lc_lanc_conta(conn, c["exercicio"], c)
        t = _pc_lc_titulo_conta(c)
        return _pc_lc_nome_arq(t, c["exercicio"]), _pc_lc_xlsx(conn, c["exercicio"], t, c["saldo_ant_c"], c["saldo_ant_k"], lancs)
    if str(lid).isdigit():
        lv = conn.execute("SELECT * FROM pc_livro WHERE id = ?", (int(lid),)).fetchone()
        if not lv:
            return "", b""
        t = "RECURSOS PRÓPRIOS — " + lv["nome"].upper()
        return (_pc_lc_nome_arq(t, lv["exercicio"]),
                _pc_lc_xlsx(conn, lv["exercicio"], t, lv["saldo_ant_c"], lv["saldo_ant_k"], _pc_lc_lanc_livro(conn, lv)))
    return "", b""


@router.get("/prestacao-contas/livro-caixa/xlsx")
def pc_lc_xlsx(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    nome, dados = _pc_lc_arquivo(conn, _pc_ano(request), request.query_params.get("conta") or "", request.query_params.get("livro") or "")
    conn.close()
    if not dados:
        return _pc_redir(f"/prestacao-contas/livro-caixa?ano={_pc_ano(request)}", erro="Livro não encontrado.")
    return StreamingResponse(BytesIO(dados), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{nome}"'})


@router.get("/prestacao-contas/livro-caixa/todos")
def pc_lc_todos(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    buf = BytesIO()
    with _pc_zip.ZipFile(buf, "w", _pc_zip.ZIP_DEFLATED) as z:
        for c in _pc_contas(conn, ano):
            nome, dados = _pc_lc_arquivo(conn, ano, cid=c["id"])
            if dados:
                z.writestr(nome, dados)
        for lv in conn.execute("SELECT id FROM pc_livro WHERE exercicio = ?", (ano,)).fetchall():
            nome, dados = _pc_lc_arquivo(conn, ano, lid=lv["id"])
            if dados:
                z.writestr(nome, dados)
    conn.close()
    return StreamingResponse(BytesIO(buf.getvalue()), media_type="application/zip",
                             headers={"Content-Disposition": f'attachment; filename="LIVROS_CAIXA_{ano}.zip"'})


# ==========================================================================================
#  EXTRATO DA CONTA CORRENTE (21/12/2026)
#  Lê o "Extrato de conta corrente" do Banco do Brasil (PDF), separa o movimento interno com o fundo
#  (resgate/aplicação automática), confere os débitos com as despesas e os créditos com os repasses,
#  aplica as datas do banco e junta os meses no 8_ext_cc.pdf.
# ==========================================================================================
_PC_CC_LINHA = re.compile(r"^(\d{2}/\d{2}/\d{4})\s+(?:\d{4}\s+\d{5}\s+\d{3}\s+)?(.+?)\s+(?:([\d.]+)\s+)?(-?[\d.]+,\d{2})\s+([CD])(?:\s+-?[\d.]+,\d{2}\s+[CD])?\s*$")
_PC_CC_INTERNO = ("resgate autom", "aplicacao autom", "aplic autom", "bb rf", "invest. resgate", "rende facil", "aplicacao bb", "resgate bb")


def _pc_cc_ler(texto: str) -> dict:
    """Lançamentos do extrato de conta corrente do BB: [{data, hist, det, doc, valor, dc, interno}]."""
    t = texto or ""
    if "conta corrente" not in _pc_sem_acento(t).lower():
        return {}
    c = re.search(r"Conta corrente\s+([0-9][0-9.\-xX]*\s*[^\n]*)", t)
    out = {"conta_txt": " ".join(c.group(1).split())[:80] if c else "", "lancs": []}
    atual = None
    for linha in t.splitlines():
        l = linha.strip()
        if not l:
            continue
        m = _PC_CC_LINHA.match(l)
        if m:
            data, hist, doc, valor, dc = m.groups()
            hs = _pc_sem_acento(hist).lower()
            if "saldo anterior" in hs:
                atual = None
                continue
            if "s a l d o" in hs or hs.strip() == "saldo":
                break
            d, mm, a = data.split("/")
            atual = {"data": f"{a}-{mm}-{d}", "hist": " ".join(hist.split()), "det": "", "doc": doc or "", "valor": _pc_num(valor), "dc": dc}
            atual["interno"] = any(x in hs for x in _PC_CC_INTERNO)
            out["lancs"].append(atual)
        elif atual is not None and not re.match(r"^(Lan[cç]amentos|Dt\.|balancete|movimento)", l):
            atual["det"] = (atual["det"] + " " + l).strip()[:120]
            if any(x in _pc_sem_acento(l).lower() for x in _PC_CC_INTERNO):
                atual["interno"] = True
    # mês do extrato: pelo nome do mês (ou datas) no "Período do extrato"; senão pelas datas dos lançamentos
    tl = _pc_sem_acento(t).lower()
    nomes = [_pc_sem_acento(x) for x in PC_MESES]
    mp = re.search(r"periodo do\s*extrato\s*([^\n]*)", tl)
    mes = ano = None
    if mp:
        x = re.search(r"(" + "|".join(nomes) + r")\s*(?:de\s*|/\s*)?(\d{4})", mp.group(1))
        if x:
            mes, ano = nomes.index(x.group(1)) + 1, int(x.group(2))
        else:
            x = re.search(r"\d{2}/(\d{2})/(\d{4})", mp.group(1))
            if x:
                mes, ano = int(x.group(1)), int(x.group(2))
    if not mes and out["lancs"]:
        cont = {}
        for l in out["lancs"]:
            k = (int(l["data"][:4]), int(l["data"][5:7]))
            cont[k] = cont.get(k, 0) + 1
        ano, mes = max(cont, key=cont.get)
    if not mes:
        x = re.search(r"(\d{2})/(\d{2})/(\d{4})\s+(?:\d{4}\s+\d{5}\s+\d{3}\s+)?S A L D O", t)
        if x:
            mes, ano = int(x.group(2)), int(x.group(3))
    if not mes:
        return {}
    out["mes"], out["ano"] = mes, ano
    return out


def _pc_extratos_cc(conn, ano, grupo) -> dict:
    out = {}
    for r in conn.execute("SELECT * FROM pc_extrato_cc WHERE exercicio = ? AND grupo = ? ORDER BY mes, id", (ano, grupo)).fetchall():
        try:
            ls = json.loads(r["lancs"] or "[]")
        except ValueError:
            ls = []
        out[r["mes"]] = {"row": r, "lancs": ls}
    return out


def _pc_cc_num_conta(txt: str) -> str:
    m = re.match(r"\s*([0-9][0-9.]*-?[0-9xX]?)", txt or "")
    return re.sub(r"\D", "", m.group(1)) if m else ""


def _pc_cc_dias(a, b) -> int:
    try:
        return abs((date.fromisoformat(a) - date.fromisoformat(b)).days)
    except (TypeError, ValueError):
        return 999


def _pc_cc_conferir(conn, ano, g) -> dict:
    """Cruza o extrato com o sistema: pagamentos ↔ despesas e créditos ↔ repasses."""
    ext = _pc_extratos_cc(conn, ano, g)
    lancs = [dict(l, mes=m) for m, e in sorted(ext.items()) for l in e["lancs"]]
    contas = _pc_contas(conn, ano, g)
    ids = {c["id"] for c in contas}
    debitos = [l for l in lancs if l["dc"] == "D" and not l["interno"]]
    creditos = [l for l in lancs if l["dc"] == "C" and not l["interno"]]
    desps = []
    for d in _pc_despesas(conn, ano, g):
        v = round(sum((vc or 0) + (vk or 0) for cid, vc, vk in d["partes"] if cid in ids), 2)
        if v > 0.004:
            desps.append((d, v))
    usadas, pares, sem_desp = set(), [], []
    for l in sorted(debitos, key=lambda x: x["data"]):
        det = _pc_sem_acento(l["det"]).lower()
        cands = [(d, v) for d, v in desps if d["id"] not in usadas and abs(v - l["valor"]) <= 0.01]
        if not cands:
            sem_desp.append(l)
            continue

        def nota(dv, det=det, l=l):
            nome = _pc_sem_acento(dv[0]["fornecedor_nome"] or "").lower()
            bate = any(len(w) >= 4 and w in det for w in re.findall(r"[a-z]+", nome))
            return (0 if bate else 1, _pc_cc_dias(dv[0]["pag_data"] or dv[0]["doc_data"], l["data"]))
        d, v = min(cands, key=nota)
        usadas.add(d["id"])
        pares.append({"lanc": l, "desp": d, "valor": v, "ok": (d["pag_data"] or "") == l["data"]})
    meses_ext = set(ext)
    sem_debito = []
    for d, v in desps:
        dt = d["pag_data"] or d["doc_data"] or ""
        if d["id"] not in usadas and dt[:4] == str(ano) and int(dt[5:7]) in meses_ext:
            sem_debito.append((d, v))
    # créditos de repasse: o total do programa, ou custeio e capital creditados separados
    reps, cred_usados = [], set()
    for c in contas:
        alvos = [round((c["credito_c"] or 0) + (c["credito_k"] or 0), 2), round(c["credito_c"] or 0, 2), round(c["credito_k"] or 0, 2)]
        if alvos[0] <= 0.004:
            continue
        achou = None
        for i, l in enumerate(creditos):
            if i not in cred_usados and any(a > 0.004 and abs(l["valor"] - a) <= 0.01 for a in alvos):
                achou = (i, l)
                break
        if achou:
            cred_usados.add(achou[0])
        reps.append({"conta": c, "lanc": achou[1] if achou else None, "ok": bool(achou) and (c["data_credito"] or "") == achou[1]["data"]})
    outros_cred = [l for i, l in enumerate(creditos) if i not in cred_usados]
    ja = set()
    if ids:
        q = "SELECT data, valor FROM pc_livro_lanc WHERE conta_id IN (" + ",".join("?" * len(ids)) + ")"
        ja = {(r["data"], round(r["valor"] or 0, 2)) for r in conn.execute(q, tuple(ids)).fetchall()}
    return {"ext": ext, "pares": pares, "sem_desp": sem_desp, "sem_debito": sem_debito, "reps": reps, "outros_cred": outros_cred,
            "contas": contas, "ja": ja, "n_internos": sum(1 for l in lancs if l["interno"])}


def _pc_cc_tabela(cab: str, corpo: str) -> str:
    if not corpo:
        return ""
    return f'<div style="overflow-x:auto;"><table class="pc-tab"><thead><tr>{cab}</tr></thead><tbody>{corpo}</tbody></table></div>'


def _pc_cc_card(conn, ano, g) -> str:
    cf = _pc_cc_conferir(conn, ano, g)
    ext = cf["ext"]
    cc_arqs = _pc_arquivos(conn, exercicio=ano, grupo=g).get("ext_cc", [])
    contas_txt = sorted({e["row"]["conta_txt"] for e in ext.values() if e["row"]["conta_txt"]})
    meses = ""
    for m in range(1, 13):
        e = ext.get(m)
        if not e:
            meses += f'<span style="display:inline-block; margin:2px; padding:3px 8px; border-radius:999px; background:#f3f4f6; color:#6b7280; font-size:12px;">⏳ {PC_MESES[m - 1][:3]}</span>'
            continue
        n = sum(1 for l in e["lancs"] if not l["interno"])
        meses += (f'<span style="display:inline-flex; align-items:center; gap:3px; margin:2px; padding:3px 8px; border-radius:999px; background:#dcfce7; color:#14532d; font-size:12px;">'
                  f'✅ <a href="/prestacao-contas/extrato-cc/{e["row"]["id"]}/pdf" target="_blank" style="color:inherit;">{PC_MESES[m - 1][:3]}</a> · {n} lanç.'
                  f'<form method="post" action="/prestacao-contas/extrato-cc/{e["row"]["id"]}/excluir?ano={ano}" style="display:inline;" '
                  f'onsubmit="return confirm(\'Tirar o extrato de {PC_MESES[m - 1]}?\');">'
                  f'<button style="border:0; background:none; cursor:pointer; color:#b91c1c; padding:0 0 0 3px;" title="Tirar">✕</button></form></span>')
    divergentes = ([p for p in cf["pares"] if not p["ok"] or (not p["desp"]["pag_numero"] and p["lanc"]["doc"])]
                   + [r for r in cf["reps"] if r["lanc"] and not r["ok"]])
    lin_p = ""
    for p in cf["pares"]:
        l, d = p["lanc"], p["desp"]
        st = '<span class="pc-ok">✅ data confere</span>' if p["ok"] else f'<span class="pc-aviso">⚠️ no sistema: {_pc_br(d["pag_data"]) or "sem data"}</span>'
        if not d["pag_numero"] and l["doc"]:
            st += f'<div class="pc-aviso" style="font-size:11.5px;">⚠️ sem nº do pagamento (no banco: {html.escape(l["doc"])})</div>'
        lin_p += (f'<tr><td style="white-space:nowrap;">{_pc_br(l["data"])}</td><td>{html.escape(l["hist"])}'
                  f'<div style="font-size:11.5px; color:var(--text-muted);">{html.escape(l["det"])}</div></td>'
                  f'<td class="pc-n">R$ {_pc_moeda(l["valor"])}</td>'
                  f'<td><a href="/prestacao-contas/despesas/{d["id"]}?ano={ano}">{html.escape(d["doc_tipo"] or "NF")} {html.escape(d["doc_numero"] or "")}</a>'
                  f' — {html.escape(d["fornecedor_nome"] or "")}</td><td>{st}</td></tr>')
    lin_r = ""
    for r in cf["reps"]:
        c, l = r["conta"], r["lanc"]
        if r["ok"]:
            st = '<span class="pc-ok">✅ data confere</span>'
        elif l:
            st = f'<span class="pc-aviso">⚠️ no sistema: {_pc_br(c["data_credito"]) or "sem data"}</span>'
        else:
            st = '<span style="color:var(--text-muted);">não achei no extrato (falta o mês?)</span>'
        lin_r += (f'<tr><td style="white-space:nowrap;">{_pc_br(l["data"]) if l else "—"}</td><td>Crédito do repasse — {html.escape(_pc_nome_conta(c))}'
                  f'<div style="font-size:11.5px; color:var(--text-muted);">{html.escape((l["hist"] + " " + l["det"]) if l else "")}</div></td>'
                  f'<td class="pc-n">R$ {_pc_moeda((c["credito_c"] or 0) + (c["credito_k"] or 0))}</td><td>{st}</td></tr>')
    opts = "".join(f'<option value="{c["id"]}">{html.escape(_pc_nome_conta(c))}</option>' for c in cf["contas"])
    lin_s = ""
    for l in cf["sem_desp"]:
        if (l["data"], round(l["valor"], 2)) in cf["ja"]:
            acao = '<span class="pc-ok">✅ já está no Livro Caixa</span>'
        elif opts:
            hist = (l["hist"] + " — " + l["det"]).strip(" —")[:120]
            acao = (f'<form method="post" action="/prestacao-contas/livro-caixa/lanc/novo?ano={ano}&volta=cc" style="display:flex; gap:4px; flex-wrap:wrap;" '
                    f'onsubmit="this.action = this.action.split(\'&conta=\')[0] + \'&conta=\' + this.conta.value;">'
                    f'<input type="hidden" name="data" value="{l["data"]}"><input type="hidden" name="valor" value="{_pc_moeda(l["valor"], "")}">'
                    f'<input type="hidden" name="tipo" value="S"><input type="hidden" name="historico" value="{html.escape(hist, quote=True)}">'
                    f'<input type="hidden" name="documento" value="{html.escape(l["doc"], quote=True)}">'
                    f'<select name="conta" style="width:auto; font-size:12px;">{opts}</select>'
                    f'<select name="natureza" style="width:auto; font-size:12px;"><option value="C">Custeio</option><option value="K">Capital</option></select>'
                    f'<button class="btn pc-mini">➕ Lançar no Livro Caixa</button></form>')
        else:
            acao = ""
        lin_s += (f'<tr><td style="white-space:nowrap;">{_pc_br(l["data"])}</td><td>{html.escape(l["hist"])}'
                  f'<div style="font-size:11.5px; color:var(--text-muted);">{html.escape(l["det"])}</div></td>'
                  f'<td class="pc-n" style="color:#b91c1c;">R$ {_pc_moeda(l["valor"])}</td><td>{acao}'
                  f'<div style="font-size:11.5px; color:var(--text-muted);">Se é uma compra, cadastre a nota em Despesas (mesmo valor) — ela se liga ao extrato sozinha.</div></td></tr>')
    lin_n = ""
    for d, v in cf["sem_debito"]:
        lin_n += (f'<tr><td>{_pc_br(d["pag_data"] or d["doc_data"])}</td><td><a href="/prestacao-contas/despesas/{d["id"]}?ano={ano}">'
                  f'{html.escape(d["doc_tipo"] or "NF")} {html.escape(d["doc_numero"] or "")}</a> — {html.escape(d["fornecedor_nome"] or "")}</td>'
                  f'<td class="pc-n">R$ {_pc_moeda(v)}</td><td><span class="pc-aviso">não achei débito com esse valor no extrato do mês</span></td></tr>')
    conferencia = ""
    if ext:
        partes = ['<h4 style="margin:14px 0 4px;">💳 Pagamentos (débitos) × despesas — ' + str(len(cf["pares"])) + ' ligado(s)</h4>',
                  _pc_cc_tabela('<th>Data no banco</th><th>Lançamento</th><th class="pc-n">Valor</th><th>Despesa</th><th>Situação</th>', lin_p)
                  or '<em style="font-size:13px;">Nenhum débito ligado a despesa ainda.</em>']
        if lin_r:
            partes += ['<h4 style="margin:14px 0 4px;">💰 Créditos de repasse</h4>',
                       _pc_cc_tabela('<th>Data no banco</th><th>Repasse</th><th class="pc-n">Valor</th><th>Situação</th>', lin_r)]
        if lin_s:
            partes += ['<h4 style="margin:14px 0 4px; color:#b91c1c;">❓ Saíram da conta e não têm despesa cadastrada</h4>',
                       _pc_cc_tabela('<th>Data</th><th>Lançamento</th><th class="pc-n">Valor</th><th></th>', lin_s)]
        if lin_n:
            partes += ['<h4 style="margin:14px 0 4px; color:#b45309;">📄 Despesas sem débito no extrato</h4>',
                       _pc_cc_tabela('<th>Data no sistema</th><th>Despesa</th><th class="pc-n">Valor</th><th></th>', lin_n)]
        if cf["outros_cred"]:
            partes.append('<div style="font-size:12px; color:var(--text-muted); margin-top:6px;">Outros créditos no extrato (não são repasse cadastrado): '
                          + "; ".join(f'{_pc_br(l["data"])} {html.escape(l["hist"])} R$ {_pc_moeda(l["valor"])}' for l in cf["outros_cred"]) + ".</div>")
        partes.append(f'<div style="font-size:12px; color:var(--text-muted); margin-top:6px;">{cf["n_internos"]} movimento(s) interno(s) com o fundo '
                      '(resgate/aplicação automática) foram ignorados — não são entrada nem saída de verdade.</div>')
        if divergentes:
            partes.append(f'<form method="post" action="/prestacao-contas/extrato-cc/aplicar?ano={ano}&grupo={g}" style="margin-top:10px;" '
                          f'onsubmit="return confirm(\'Gravar no sistema as datas do banco ({len(divergentes)} item(ns))? Nas despesas sem número de pagamento, '
                          f'entra também o número do documento do banco.\');"><button class="btn btn-primary pc-mini">🔁 Usar os dados do banco (data e nº do pagamento) nos '
                          f'{len(divergentes)} item(ns) com ⚠️</button></form>')
        conferencia = "".join(partes)
    aviso_contas = ""
    if len(contas_txt) > 1:
        aviso_contas = f'<div class="pc-aviso" style="font-size:12.5px;">⚠️ Há extratos de contas diferentes neste quadro: {html.escape("; ".join(contas_txt))}</div>'
    titulo_conta = f' — <span style="font-weight:400; font-size:13px;">conta {html.escape(contas_txt[0])}</span>' if len(contas_txt) == 1 else ""
    botoes = ""
    if ext:
        botoes += f'<a class="btn pc-mini" target="_blank" href="/prestacao-contas/extrato-cc/unico?ano={ano}&grupo={g}">📄 Ver o PDF único (jan→dez)</a>'
        botoes += (f'<form method="post" action="/prestacao-contas/extrato-cc/juntar?ano={ano}&grupo={g}" style="display:inline;">'
                   f'<button class="btn pc-mini btn-primary" onclick="return confirm(\'Juntar os {len(ext)} extrato(s) num único 8_ext_cc.pdf e colocar em Documentos e ZIP?\');">'
                   f'📎 Juntar em 1 PDF e colocar como 8_ext_cc.pdf</button></form>')
    if cc_arqs:
        botoes += f'<span class="pc-ok" style="font-size:12.5px;">8_ext_cc.pdf em Documentos: {cc_arqs[-1]["paginas"] or "?"} pág.</span>'
    return f"""<div class="pc-card"><h3>{html.escape(PC_GRUPOS[g])}{titulo_conta}</h3>{aviso_contas}
      <form method="post" enctype="multipart/form-data" action="/prestacao-contas/extrato-cc/enviar?ano={ano}&grupo={g}" style="display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin-bottom:6px;">
        <input type="file" name="arquivos" accept=".pdf" multiple required style="width:auto;"><button class="btn btn-primary pc-mini">⬆️ Enviar extrato(s) da conta corrente</button>
        <span style="font-size:12px; color:var(--text-muted);">Um PDF por mês, vários de uma vez. Reenviar um mês substitui.</span></form>
      <div>{meses}</div><div style="display:flex; gap:8px; flex-wrap:wrap; margin-top:8px;">{botoes}</div>{conferencia}</div>"""


@router.get("/prestacao-contas/extrato-cc", response_class=HTMLResponse)
def pc_extrato_cc(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    conn = _pc_db()
    grupos = [g for g in PC_GRUPOS if g != "equidade" or _pc_contas(conn, ano, g)]
    cards = "".join(_pc_cc_card(conn, ano, g) for g in grupos)
    conn.close()
    content = _pc_nav(ano, "extrato") + _pc_msg(request) + (_PC_SEM_PYPDF if not _pc_pypdf() else "") + f"""
      <style>.pc-n {{ text-align:right; white-space:nowrap; }}</style>
      <div class="pc-card" style="font-size:13px;">Suba aqui os extratos mensais da <strong>conta corrente</strong> de cada conta do PDDE (Banco do Brasil → Extrato de conta corrente → PDF).
        O sistema lê cada lançamento, <strong>liga os pagamentos às despesas</strong> e os <strong>créditos aos repasses</strong>, mostra o que está com data diferente no sistema
        (e corrige com um clique), aponta o que saiu da conta sem nota cadastrada e <strong>junta os meses no 8_ext_cc.pdf</strong>. Assim o Livro Caixa e o Demonstrativo ficam com as datas do banco.</div>
      {cards}"""
    return HTMLResponse(_ctx["render_page"]("Prestação de Contas", content, active="prestacao-contas"))


@router.post("/prestacao-contas/extrato-cc/enviar")
async def pc_extrato_cc_enviar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    volta = f"/prestacao-contas/extrato-cc?ano={ano}"
    pypdf = _pc_pypdf()
    if g not in PC_GRUPOS or not pypdf:
        return _pc_redir(volta, erro="Não foi possível ler (conta inválida ou falta a biblioteca pypdf no servidor).")
    form = await request.form()
    pasta = os.path.join(PC_DIR, str(ano), "conta_" + g, "extrato_cc")
    os.makedirs(pasta, exist_ok=True)
    conn = _pc_db()
    # números de conta já usados em OUTROS quadros (para avisar se o extrato foi para o lugar errado)
    outras = {}
    for r in conn.execute("SELECT grupo, conta_txt FROM pc_extrato_cc WHERE exercicio = ? AND grupo != ?", (ano, g)).fetchall():
        outras[_pc_cc_num_conta(r["conta_txt"])] = r["grupo"]
    for r in conn.execute("SELECT grupo, conta_txt FROM pc_extrato_fi WHERE exercicio = ? AND grupo != ?", (ano, g)).fetchall():
        outras.setdefault(_pc_cc_num_conta(r["conta_txt"]), r["grupo"])
    outras.pop("", None)
    ok, erros = [], []
    for up in form.getlist("arquivos"):
        if not hasattr(up, "read"):
            continue
        nome = up.filename or "extrato.pdf"
        dados = await up.read()
        try:
            rd = pypdf.PdfReader(BytesIO(dados))
            texto = "\n".join((p.extract_text() or "") for p in rd.pages)
        except Exception:
            erros.append(f"{nome}: não é um PDF válido.")
            continue
        info = _pc_cc_ler(texto)
        if not info:
            erros.append(f"{nome}: não reconheci como extrato de conta corrente do BB (se for foto/escaneado, baixe o PDF direto do banco). "
                         "Se for o extrato do fundo de investimento, envie na aba 📈 Rendimentos.")
            continue
        rot = f"{PC_MESES[info['mes'] - 1]}/{info['ano']}"
        if info["ano"] != ano:
            erros.append(f"{nome}: o extrato é de {rot}, mas o exercício aberto é {ano}.")
            continue
        num = _pc_cc_num_conta(info["conta_txt"])
        if num and num in outras:
            erros.append(f"{nome}: a conta {info['conta_txt']} já está no quadro do {PC_GRUPOS[outras[num]]}. Envie no quadro certo.")
            continue
        destino = os.path.join(pasta, f"{info['mes']:02d}_{uuid.uuid4().hex[:6]}.pdf")
        with open(destino, "wb") as f:
            f.write(dados)
        for velho in conn.execute("SELECT caminho FROM pc_extrato_cc WHERE exercicio = ? AND grupo = ? AND mes = ?", (ano, g, info["mes"])).fetchall():
            try:
                os.remove(velho["caminho"])
            except OSError:
                pass
        conn.execute("DELETE FROM pc_extrato_cc WHERE exercicio = ? AND grupo = ? AND mes = ?", (ano, g, info["mes"]))
        conn.execute("INSERT INTO pc_extrato_cc (exercicio, grupo, mes, conta_txt, lancs, caminho, nome_original, paginas) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                     (ano, g, info["mes"], info["conta_txt"], json.dumps(info["lancs"], ensure_ascii=False), destino, nome, len(rd.pages)))
        n = sum(1 for l in info["lancs"] if not l["interno"])
        ok.append(f"{rot} ({n} lançamento(s))")
    conn.commit()
    conn.close()
    return _pc_redir(volta, ("✅ Lido(s): " + "; ".join(ok) + ".") if ok else "", " ".join(erros)[:900])


@router.post("/prestacao-contas/extrato-cc/{eid}/excluir")
def pc_extrato_cc_excluir(request: Request, eid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    r = conn.execute("SELECT * FROM pc_extrato_cc WHERE id = ?", (eid,)).fetchone()
    if r:
        try:
            os.remove(r["caminho"])
        except OSError:
            pass
        conn.execute("DELETE FROM pc_extrato_cc WHERE id = ?", (eid,))
        conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/extrato-cc?ano={_pc_ano(request)}", "Extrato retirado." if r else "")


@router.get("/prestacao-contas/extrato-cc/{eid}/pdf")
def pc_extrato_cc_pdf(request: Request, eid: int):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    conn = _pc_db()
    r = conn.execute("SELECT * FROM pc_extrato_cc WHERE id = ?", (eid,)).fetchone()
    conn.close()
    if not r or not os.path.exists(r["caminho"]):
        return HTMLResponse("Arquivo não encontrado.", status_code=404)
    return FileResponse(r["caminho"], media_type="application/pdf", headers={"Content-Disposition": f'inline; filename="extrato_cc_{r["mes"]:02d}.pdf"'})


def _pc_extrato_cc_unico(conn, ano, g) -> bytes:
    ext = _pc_extratos_cc(conn, ano, g)
    cams = [ext[m]["row"]["caminho"] for m in sorted(ext) if os.path.exists(ext[m]["row"]["caminho"])]
    return _pc_juntar_pdf(cams) if cams else b""


@router.get("/prestacao-contas/extrato-cc/unico")
def pc_extrato_cc_unico(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof) or not _pc_pypdf():
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    conn = _pc_db()
    dados = _pc_extrato_cc_unico(conn, ano, g) if g in PC_GRUPOS else b""
    conn.close()
    if not dados:
        return HTMLResponse("Nenhum extrato enviado.", status_code=404)
    return StreamingResponse(BytesIO(dados), media_type="application/pdf", headers={"Content-Disposition": f'inline; filename="8_ext_cc_{g}_{ano}.pdf"'})


@router.post("/prestacao-contas/extrato-cc/juntar")
def pc_extrato_cc_juntar(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    volta = f"/prestacao-contas/extrato-cc?ano={ano}"
    if g not in PC_GRUPOS or not _pc_pypdf():
        return _pc_redir(volta, erro="Não foi possível juntar.")
    conn = _pc_db()
    dados = _pc_extrato_cc_unico(conn, ano, g)
    if not dados:
        conn.close()
        return _pc_redir(volta, erro="Nenhum extrato enviado nesta conta.")
    pasta = os.path.join(PC_DIR, str(ano), "conta_" + g)
    os.makedirs(pasta, exist_ok=True)
    destino = os.path.join(pasta, f"8_ext_cc_{uuid.uuid4().hex[:6]}.pdf")
    with open(destino, "wb") as f:
        f.write(dados)
    pags = len(_pc_pypdf().PdfReader(destino).pages)
    for a in conn.execute("SELECT caminho FROM pc_arquivo WHERE exercicio = ? AND grupo = ? AND slot = 'ext_cc' AND despesa_id IS NULL", (ano, g)).fetchall():
        try:
            os.remove(a["caminho"])
        except OSError:
            pass
    conn.execute("DELETE FROM pc_arquivo WHERE exercicio = ? AND grupo = ? AND slot = 'ext_cc' AND despesa_id IS NULL", (ano, g))
    meses = len(_pc_extratos_cc(conn, ano, g))
    conn.execute("INSERT INTO pc_arquivo (exercicio, grupo, slot, rotulo, nome_original, caminho, paginas, tamanho, enviado_por) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                 (ano, g, "ext_cc", f"Extratos da conta corrente — {meses} mês(es), juntados pelo sistema", "8_ext_cc.pdf", destino, pags, len(dados), prof["id"]))
    conn.commit()
    conn.close()
    return _pc_redir(volta, f"📎 {PC_GRUPOS[g]}: {meses} extrato(s) juntados em um único 8_ext_cc.pdf ({pags} pág.) — já está em Documentos e ZIP.")


@router.post("/prestacao-contas/extrato-cc/aplicar")
def pc_extrato_cc_aplicar(request: Request):
    """Grava as datas do banco: data do pagamento das despesas ligadas e data do crédito dos repasses."""
    prof = _ctx["get_prof"](request)
    if not _pode_prestacao(prof):
        return RedirectResponse("/", status_code=303)
    ano = _pc_ano(request)
    g = request.query_params.get("grupo") or ""
    conn = _pc_db()
    cf = _pc_cc_conferir(conn, ano, g) if g in PC_GRUPOS else {"pares": [], "reps": []}
    nd = nc = 0
    for p in cf["pares"]:
        d, l = p["desp"], p["lanc"]
        if p["ok"] and (d["pag_numero"] or not l["doc"]):
            continue
        h = l["hist"].lower()
        tipo = "Pix" if "pix" in h else ("Cheque" if "cheque" in h else ("TED" if "ted" in h.split() else None))
        conn.execute("UPDATE pc_despesa SET pag_data = ?, pag_numero = COALESCE(NULLIF(pag_numero, ''), ?), pag_tipo = COALESCE(NULLIF(pag_tipo, ''), ?) WHERE id = ?",
                     (l["data"], l["doc"] or None, tipo, d["id"]))
        nd += 1
    for r in cf["reps"]:
        if r["lanc"] and not r["ok"]:
            conn.execute("UPDATE pc_conta SET data_credito = ? WHERE id = ?", (r["lanc"]["data"], r["conta"]["id"]))
            nc += 1
    conn.commit()
    conn.close()
    return _pc_redir(f"/prestacao-contas/extrato-cc?ano={ano}", f"🔁 Datas do banco gravadas: {nd} despesa(s) e {nc} repasse(s). O Livro Caixa já usa as datas novas.")
"""
Bolão da Mega da Virada da escola — módulo separado do main.py (18/12/2026).

Como funciona:
- Página PÚBLICA (sem login): /bolao — a pessoa faz o PIX, preenche nome, telefone e número de cotas
  e anexa o comprovante (foto ou PDF). Recebe um número de participação e um link para acompanhar.
- Tela da GESTÃO (com login): /gestao-bolao — configura o bolão (valor da cota, chave PIX, prazo,
  data do sorteio), confere os comprovantes, confirma ou recusa cada participação, lança quem pagou
  em dinheiro, calcula o rateio do prêmio
  e baixa a planilha (.xlsx) com os apostadores. Os jogos são feitos pela organização (automáticos):
  as pessoas não escolhem números.

O main.py importa este arquivo, libera /bolao e /bolao/publico/... como rotas públicas e, no final,
chama bolao.registrar(app, ...). Este arquivo NÃO importa o main.py.
Comprovantes ficam no servidor em dados_bolao/ (fora do GitHub e fora de /static).
"""
from __future__ import annotations

import html
import json
import os
import re
import secrets
import time
import urllib.parse
from datetime import datetime
from io import BytesIO

from fastapi import APIRouter, Request
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse, StreamingResponse

router = APIRouter()
_ctx: dict = {}

BL_DIR = "dados_bolao"
BL_TIPOS = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp",
            ".heic": "image/heic", ".heif": "image/heif", ".pdf": "application/pdf"}
BL_MAX_BYTES = 10 * 1024 * 1024
BL_STATUS = {"pendente": ("⏳", "Aguardando conferência", "#b45309", "#fffbeb"),
             "confirmada": ("✅", "Confirmada", "#15803d", "#f0fdf4"),
             "recusada": ("❌", "Recusada", "#b91c1c", "#fef2f2")}
_BL_TABELAS_OK = False
_BL_ENVIOS: dict = {}  # ip -> [timestamps] (limite simples contra envio em massa)


def registrar(app, get_db, render_page, get_current_professor):
    """Chamada uma única vez, no final do main.py."""
    _ctx["get_db"] = get_db
    _ctx["render_page"] = render_page
    _ctx["get_prof"] = get_current_professor
    app.include_router(router)


def itens_menu(professor, nav_item) -> str:
    if not _pode_bolao(professor):
        return ""
    return '<div class="sidebar-section">Confraternização</div>' + nav_item("/gestao-bolao", "bolao", "🍀", "Bolão da Mega da Virada")


def _pode_bolao(prof) -> bool:
    return bool(prof and (prof.get("is_admin") or prof.get("is_gestor") or prof.get("papel") == "gestao"))


def _agora() -> datetime:
    """Hora de Brasília (o servidor pode estar em UTC)."""
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("America/Sao_Paulo")).replace(tzinfo=None)
    except Exception:
        return datetime.now()


def _db():
    global _BL_TABELAS_OK
    conn = _ctx["get_db"]()
    if not _BL_TABELAS_OK:
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS bolao (
                id INTEGER PRIMARY KEY AUTOINCREMENT, titulo TEXT, concurso TEXT, valor_cota REAL DEFAULT 10,
                chave_pix TEXT, favorecido TEXT, banco TEXT, prazo TEXT, sorteio TEXT, max_cotas INTEGER DEFAULT 10,
                mensagem TEXT, aberto INTEGER DEFAULT 1, lista_publica INTEGER DEFAULT 1, jogos TEXT, premio REAL,
                criado_em TEXT DEFAULT CURRENT_TIMESTAMP);
            CREATE TABLE IF NOT EXISTS bolao_aposta (
                id INTEGER PRIMARY KEY AUTOINCREMENT, bolao_id INTEGER, numero INTEGER, token TEXT UNIQUE,
                nome TEXT, telefone TEXT, cotas INTEGER DEFAULT 1, valor REAL, comp_caminho TEXT, comp_nome TEXT,
                status TEXT DEFAULT 'pendente', obs TEXT, canal TEXT DEFAULT 'online', ip TEXT,
                criado_em TEXT, atualizado_em TEXT, atualizado_por INTEGER);
        """)
        if not conn.execute("SELECT 1 FROM bolao LIMIT 1").fetchone():
            conn.execute("""INSERT INTO bolao (titulo, concurso, valor_cota, prazo, sorteio, mensagem) VALUES (?, ?, ?, ?, ?, ?)""",
                         ("Bolão da Mega da Virada do Walmir", "Mega da Virada 2026", 10.0, "2026-12-30T18:00", "2026-12-31T20:00",
                          "Os jogos serão feitos pela organização. Quanto mais gente, mais jogos! Boa sorte a todos! 🍀"))
        conn.commit()
        _BL_TABELAS_OK = True
    return conn


def _bolao_atual(conn, bid=None):
    if bid:
        r = conn.execute("SELECT * FROM bolao WHERE id = ?", (bid,)).fetchone()
        if r:
            return r
    return conn.execute("SELECT * FROM bolao ORDER BY id DESC LIMIT 1").fetchone()


def _moeda(v) -> str:
    s = f"{float(v or 0):,.2f}"
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def _num(s) -> float:
    s = str(s or "").strip().replace("R$", "").replace(" ", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _tel_fmt(t: str) -> str:
    d = re.sub(r"\D", "", t or "")
    if len(d) == 11:
        return f"({d[:2]}) {d[2:7]}-{d[7:]}"
    if len(d) == 10:
        return f"({d[:2]}) {d[2:6]}-{d[6:]}"
    return t or ""


def _dt(iso: str):
    try:
        return datetime.fromisoformat((iso or "").strip())
    except ValueError:
        return None


def _dt_br(iso: str) -> str:
    d = _dt(iso)
    return d.strftime("%d/%m/%Y às %Hh%M").replace("h00", "h") if d else "—"


def _aberto(b) -> bool:
    if not b or not b["aberto"]:
        return False
    p = _dt(b["prazo"])
    return not (p and _agora() > p)


def _nome_curto(nome: str) -> str:
    """'Maria Aparecida da Silva' → 'Maria S.' (a lista pública não mostra nome completo nem telefone)."""
    partes = [p for p in (nome or "").split() if p.lower() not in ("da", "de", "do", "das", "dos", "e")]
    if not partes:
        return "—"
    return partes[0].capitalize() + (f" {partes[-1][0].upper()}." if len(partes) > 1 else "")


def _totais(conn, bid) -> dict:
    t = {"pessoas": 0, "cotas": 0, "valor": 0.0, "pend_pessoas": 0, "pend_cotas": 0, "recusadas": 0}
    for r in conn.execute("SELECT status, cotas, valor FROM bolao_aposta WHERE bolao_id = ?", (bid,)).fetchall():
        if r["status"] == "confirmada":
            t["pessoas"] += 1
            t["cotas"] += r["cotas"] or 0
            t["valor"] += r["valor"] or 0
        elif r["status"] == "pendente":
            t["pend_pessoas"] += 1
            t["pend_cotas"] += r["cotas"] or 0
        else:
            t["recusadas"] += 1
    return t


def _salvar_arquivo(dados: bytes, nome: str, sub: str) -> tuple:
    ext = os.path.splitext(nome or "")[1].lower()
    if ext not in BL_TIPOS:
        if dados[:5] == b"%PDF-":
            ext = ".pdf"
        elif dados[:3] == b"\xff\xd8\xff":
            ext = ".jpg"
        elif dados[:8] == b"\x89PNG\r\n\x1a\n":
            ext = ".png"
        else:
            return "", "Envie uma foto (JPG, PNG) ou um PDF do comprovante."
    if len(dados) > BL_MAX_BYTES:
        return "", "Arquivo muito grande (máximo 10 MB). Tente uma foto menor ou um print da tela."
    if len(dados) < 200:
        return "", "O arquivo parece vazio. Tente de novo."
    pasta = os.path.join(BL_DIR, sub)
    os.makedirs(pasta, exist_ok=True)
    caminho = os.path.join(pasta, secrets.token_hex(8) + ext)
    with open(caminho, "wb") as f:
        f.write(dados)
    return caminho, ""


# ==========================================================================================
#  PÁGINA PÚBLICA
# ==========================================================================================
_BL_CSS = """
<style>
* { box-sizing:border-box; }
body { margin:0; font-family:-apple-system,'Segoe UI',Roboto,Arial,sans-serif; color:#1f2937;
  background-color:#064e3b; background-image:radial-gradient(circle at 20% 0%, #10b981 0, transparent 45%), radial-gradient(circle at 100% 30%, #047857 0, transparent 50%);
  background-attachment:fixed; min-height:100vh; }
.bl-topo { text-align:center; color:#fff; padding:26px 16px 70px; position:relative; overflow:hidden; }
.bl-topo h1 { margin:6px 0 4px; font-size:30px; letter-spacing:-.5px; text-shadow:0 2px 10px rgba(0,0,0,.25); }
.bl-topo h1 span { color:#fcd34d; }
.bl-topo p { margin:0; opacity:.92; font-size:15px; }
.bl-topo img { height:52px; background:#fff; border-radius:12px; padding:4px; }
.bl-voa { position:absolute; border-radius:50%; background:radial-gradient(circle at 35% 30%, #fff 0, #fde68a 35%, #f59e0b 100%);
  color:#78350f; font-weight:800; display:flex; align-items:center; justify-content:center; opacity:.85; animation:bl-flutua 6s ease-in-out infinite; }
@keyframes bl-flutua { 0%,100% { transform:translateY(0) rotate(0); } 50% { transform:translateY(-14px) rotate(12deg); } }
.bl-wrap { max-width:720px; margin:-50px auto 30px; padding:0 12px; position:relative; }
.bl-card { background:#fff; border-radius:18px; padding:20px; margin-bottom:14px; box-shadow:0 10px 30px rgba(0,0,0,.15); }
.bl-card h2 { margin:0 0 10px; font-size:19px; color:#065f46; }
.bl-cont { display:flex; gap:8px; justify-content:center; }
.bl-cont div { background:#ecfdf5; border:2px solid #a7f3d0; border-radius:14px; padding:8px 4px; min-width:70px; text-align:center; }
.bl-cont b { display:block; font-size:28px; color:#065f46; font-variant-numeric:tabular-nums; }
.bl-cont small { font-size:11px; color:#047857; text-transform:uppercase; letter-spacing:.5px; }
.bl-placar { display:grid; grid-template-columns:repeat(3,1fr); gap:8px; margin-top:12px; text-align:center; }
.bl-placar div { background:#fffbeb; border-radius:12px; padding:10px 4px; }
.bl-placar b { display:block; font-size:22px; color:#92400e; }
.bl-placar small { font-size:12px; color:#78350f; }
.bl-passo { display:flex; gap:12px; align-items:flex-start; margin:12px 0; }
.bl-passo .n { flex:0 0 34px; height:34px; border-radius:50%; background:#059669; color:#fff; font-weight:800; display:flex; align-items:center; justify-content:center; font-size:17px; }
.bl-pix { background:#f0fdf4; border:2px dashed #34d399; border-radius:12px; padding:12px; margin-top:6px; }
.bl-pix code { font-size:17px; font-weight:700; color:#065f46; word-break:break-all; }
.bl-btn { display:inline-flex; align-items:center; justify-content:center; gap:6px; border:0; border-radius:12px; padding:12px 18px; font-size:16px; font-weight:700;
  cursor:pointer; text-decoration:none; font-family:inherit; background:#059669; color:#fff; }
.bl-btn.ouro { background:linear-gradient(135deg,#f59e0b,#d97706); color:#fff; font-size:19px; padding:16px; width:100%; box-shadow:0 6px 16px rgba(217,119,6,.35); }
.bl-btn.claro { background:#ecfdf5; color:#065f46; padding:8px 12px; font-size:14px; }
.bl-campo { margin-bottom:14px; }
.bl-campo label { display:block; font-weight:700; margin-bottom:5px; font-size:15px; }
.bl-campo input[type=text], .bl-campo input[type=tel] { width:100%; font-size:17px; padding:12px; border:2px solid #d1d5db; border-radius:12px; font-family:inherit; }
.bl-campo input:focus { outline:none; border-color:#10b981; box-shadow:0 0 0 3px rgba(16,185,129,.2); }
.bl-ajuda { font-size:12.5px; color:#6b7280; margin-top:4px; }
.bl-cotas { display:flex; align-items:center; gap:10px; }
.bl-cotas button { width:48px; height:48px; border-radius:50%; border:2px solid #10b981; background:#fff; color:#065f46; font-size:26px; font-weight:800; cursor:pointer; }
.bl-cotas output { font-size:34px; font-weight:800; min-width:50px; text-align:center; color:#065f46; }
.bl-arq { display:block; border:2px dashed #9ca3af; border-radius:14px; padding:18px; text-align:center; cursor:pointer; background:#f9fafb; font-weight:600; }
.bl-arq.ok { border-color:#10b981; background:#ecfdf5; color:#065f46; }
.bl-arq input { display:none; }
.bl-erro { background:#fef2f2; border:1px solid #fca5a5; color:#7f1d1d; border-radius:12px; padding:12px; margin-bottom:12px; font-weight:600; }
.bl-lista { display:flex; flex-wrap:wrap; gap:6px; }
.bl-lista span { background:#f3f4f6; border-radius:999px; padding:5px 11px; font-size:13.5px; }
.bl-lista span.ok { background:#dcfce7; color:#14532d; }
.bl-rodape { text-align:center; color:#d1fae5; font-size:12px; margin:10px 0 30px; }
.bl-confete { position:fixed; top:-20px; width:10px; height:14px; z-index:9; animation:bl-cai linear forwards; }
@keyframes bl-cai { to { transform:translateY(110vh) rotate(720deg); } }
</style>"""


def _pagina_publica(titulo: str, corpo: str, script: str = "") -> HTMLResponse:
    bolas = "".join(f'<div class="bl-voa" style="left:{x}%; top:{y}px; width:{s}px; height:{s}px; font-size:{s * .4:.0f}px; animation-delay:{d}s;">{n:02d}</div>'
                    for x, y, s, d, n in ((4, 18, 42, 0, 7), (88, 30, 50, 1.2, 13), (14, 110, 30, 2, 31), (78, 118, 34, .6, 42), (94, 150, 26, 1.8, 60), (2, 160, 28, 2.6, 25)))
    return HTMLResponse(f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(titulo)}</title><meta name="robots" content="noindex">{_BL_CSS}</head><body>
<div class="bl-topo">{bolas}<img src="/static/imagens/logo_walmir.png" alt="" onerror="this.style.display='none'">
  <h1>🍀 Bolão da <span>Mega da Virada</span></h1><p>E.M. Walmir de Freitas Monteiro · todo mundo junto atrás dos milhões!</p></div>
<div class="bl-wrap">{corpo}</div>
<div class="bl-rodape">Bolão organizado pela equipe da E.M. Walmir de Freitas Monteiro · os comprovantes são vistos só pela organização</div>
{script}</body></html>""")


def _contagem_html(b) -> str:
    s = _dt(b["sorteio"])
    if not s:
        return ""
    return f"""<div class="bl-card" style="text-align:center;"><div style="font-weight:700; color:#065f46; margin-bottom:8px;">⏰ Falta pouco para o sorteio — {html.escape(_dt_br(b['sorteio']))}</div>
      <div class="bl-cont" id="bl-cont" data-alvo="{html.escape(b['sorteio'])}"><div><b id="bl-d">0</b><small>dias</small></div><div><b id="bl-h">0</b><small>horas</small></div>
      <div><b id="bl-m">0</b><small>min</small></div><div><b id="bl-s">0</b><small>seg</small></div></div></div>"""


_BL_JS_CONT = """<script>
(function(){ var c = document.getElementById('bl-cont'); if (!c) return; var p = c.dataset.alvo.split(/[-T:]/);
  var alvo = new Date(+p[0], +p[1] - 1, +p[2], +(p[3] || 0), +(p[4] || 0));
  function t() { var r = Math.max(0, alvo - new Date()); var d = Math.floor(r / 864e5), h = Math.floor(r / 36e5) % 24, m = Math.floor(r / 6e4) % 60, s = Math.floor(r / 1e3) % 60;
    document.getElementById('bl-d').textContent = d; document.getElementById('bl-h').textContent = h;
    document.getElementById('bl-m').textContent = ('0' + m).slice(-2); document.getElementById('bl-s').textContent = ('0' + s).slice(-2); }
  t(); setInterval(t, 1000); })();
function blConfete(n) { var cores = ['#f59e0b','#10b981','#fcd34d','#34d399','#fff','#ef4444'];
  for (var i = 0; i < (n || 90); i++) { var e = document.createElement('div'); e.className = 'bl-confete';
    e.style.left = Math.random() * 100 + 'vw'; e.style.background = cores[i % cores.length];
    e.style.animationDuration = (2.5 + Math.random() * 2.5) + 's'; e.style.animationDelay = (Math.random() * .8) + 's';
    document.body.appendChild(e); setTimeout(function(x){ return function(){ x.remove(); }; }(e), 6000); } }
</script>"""


def _publico_html(conn, b, d=None, erro="") -> HTMLResponse:
    d = d or {}
    t = _totais(conn, b["id"])
    e = lambda v: html.escape(str(v or ""), quote=True)
    placar = f"""<div class="bl-placar"><div><b>{t['pessoas']}</b><small>participantes confirmados</small></div>
        <div><b>{t['cotas']}</b><small>cotas confirmadas</small></div><div><b>{_moeda(t['valor'])}</b><small>no bolão</small></div></div>"""
    lista = ""
    if b["lista_publica"]:
        rs = conn.execute("SELECT nome, cotas, status FROM bolao_aposta WHERE bolao_id = ? AND status != 'recusada' ORDER BY numero", (b["id"],)).fetchall()
        if rs:
            itens = ""
            for r in rs:
                ok = r["status"] == "confirmada"
                cotas_txt = f" · {r['cotas']} cotas" if (r["cotas"] or 1) > 1 else ""
                itens += f'<span class="{"ok" if ok else ""}">{"✅" if ok else "⏳"} {html.escape(_nome_curto(r["nome"]))}{cotas_txt}</span>'
            lista = f"""<div class="bl-card"><h2>🙌 Quem já está no bolão</h2><div class="bl-lista">{itens}</div>
              <div class="bl-ajuda" style="margin-top:8px;">✅ comprovante conferido · ⏳ aguardando conferência da organização</div></div>"""
    if not _aberto(b):
        corpo = f"""<div class="bl-card" style="text-align:center;"><div style="font-size:46px;">🔒</div><h2>As participações estão encerradas</h2>
          <p>{e(b['titulo'])} — {e(b['concurso'])}. Agora é torcer! 🤞</p>{placar}</div>
          {_contagem_html(b)}{lista}"""
        return _pagina_publica(b["titulo"] or "Bolão", corpo, _BL_JS_CONT)
    pix = ""
    if b["chave_pix"]:
        pix = f"""<div class="bl-pix">Chave PIX: <code id="bl-chave">{e(b['chave_pix'])}</code>
            <button type="button" class="bl-btn claro" style="margin-left:6px;" onclick="navigator.clipboard.writeText(document.getElementById('bl-chave').textContent).then(function(){{ this.textContent = '✓ Copiada!'; }}.bind(this))">📋 Copiar chave</button>
            {f'<div style="font-size:13.5px; margin-top:6px;">Em nome de: <strong>{e(b["favorecido"])}</strong>{(" · " + e(b["banco"])) if b["banco"] else ""}</div>' if b['favorecido'] else ''}</div>"""
    cotas = max(1, min(int(d.get("cotas") or 1), b["max_cotas"] or 10))
    corpo = f"""
      {f'<div class="bl-erro">⚠️ {html.escape(erro)}</div>' if erro else ''}
      <div class="bl-card"><h2>{e(b['titulo'])}</h2>
        <div style="font-size:15px;">🎯 <strong>{e(b['concurso'])}</strong> · 💰 cota de <strong>{_moeda(b['valor_cota'])}</strong> · 📅 participações até <strong>{e(_dt_br(b['prazo']))}</strong></div>
        {f'<p style="margin:10px 0 0; font-size:15px;">{e(b["mensagem"])}</p>' if b['mensagem'] else ''}
        {placar}</div>
      {_contagem_html(b)}
      <div class="bl-card"><h2>📝 Como participar</h2>
        <div class="bl-passo"><div class="n">1</div><div><strong>Faça o PIX</strong> de <strong>{_moeda(b['valor_cota'])} por cota</strong> (pode comprar mais de uma cota).{pix}</div></div>
        <div class="bl-passo"><div class="n">2</div><div><strong>Tire um print</strong> (ou foto) do comprovante do PIX.</div></div>
        <div class="bl-passo"><div class="n">3</div><div><strong>Preencha aqui embaixo</strong> e mande o comprovante. Pronto, você está no bolão! 🎉</div></div>
        <div style="background:#fffbeb; border-radius:12px; padding:10px 12px; font-size:14px; margin-top:6px;">🎲 <strong>Não precisa escolher números:</strong> os jogos são feitos pela organização, no automático.</div></div>
      <form class="bl-card" method="post" action="/bolao/publico/enviar" enctype="multipart/form-data" id="bl-form" onsubmit="return blEnviar();">
        <h2>🍀 Quero participar</h2>
        <div class="bl-campo"><label>Seu nome completo</label><input type="text" name="nome" required minlength="5" maxlength="100" value="{e(d.get('nome'))}" autocomplete="name"></div>
        <div class="bl-campo"><label>Telefone / WhatsApp</label><input type="tel" name="telefone" required inputmode="tel" maxlength="20" placeholder="(24) 99999-9999" value="{e(d.get('telefone'))}" oninput="blTel(this)" autocomplete="tel">
          <div class="bl-ajuda">Para a organização avisar você sobre o resultado.</div></div>
        <div class="bl-campo"><label>Quantas cotas?</label>
          <div class="bl-cotas"><button type="button" onclick="blCota(-1)">−</button><output id="bl-n">{cotas}</output><button type="button" onclick="blCota(1)">+</button>
            <div style="font-size:15px;">= <strong id="bl-total" style="font-size:20px; color:#065f46;">{_moeda(cotas * (b['valor_cota'] or 0))}</strong></div></div>
          <input type="hidden" name="cotas" id="bl-cotas" value="{cotas}"><div class="bl-ajuda">O valor do PIX deve ser igual ao total.</div></div>
        <div class="bl-campo"><label>Comprovante do PIX</label>
          <label class="bl-arq" id="bl-arq-l">📎 Toque aqui para anexar a foto ou o PDF do comprovante<input type="file" name="comprovante" id="bl-arq" accept="image/*,.pdf" required onchange="blArq(this)"></label></div>
        <input type="text" name="site" value="" style="display:none;" tabindex="-1" autocomplete="off">
        <button class="bl-btn ouro" id="bl-ok">🍀 Entrar no bolão!</button>
        <div class="bl-ajuda" style="text-align:center; margin-top:8px;">Seu telefone e o comprovante ficam só com a organização.</div></form>
      {lista}"""
    script = _BL_JS_CONT + f"""<script>
var blValor = {float(b['valor_cota'] or 0)}, blMax = {int(b['max_cotas'] or 10)};
function blCota(x) {{ var i = document.getElementById('bl-cotas'), n = Math.max(1, Math.min(blMax, (+i.value) + x)); i.value = n;
  document.getElementById('bl-n').textContent = n;
  document.getElementById('bl-total').textContent = (n * blValor).toLocaleString('pt-BR', {{style: 'currency', currency: 'BRL'}}); }}
function blTel(i) {{ var d = i.value.replace(/\\D/g, '').slice(0, 11), s = d;
  if (d.length > 2) s = '(' + d.slice(0, 2) + ') ' + d.slice(2);
  if (d.length > 7) s = '(' + d.slice(0, 2) + ') ' + d.slice(2, d.length - 4) + '-' + d.slice(-4);
  i.value = s; }}
function blArq(i) {{ var l = document.getElementById('bl-arq-l'), f = i.files[0]; if (!f) return;
  if (f.size > {BL_MAX_BYTES}) {{ alert('Arquivo muito grande (máximo 10 MB). Mande um print da tela.'); i.value = ''; return; }}
  l.firstChild.textContent = '✅ ' + f.name + ' (toque para trocar)'; l.classList.add('ok'); }}
function blEnviar() {{ if (document.getElementById('bl-form').telefone.value.replace(/\\D/g, '').length < 10) {{ alert('Confira o telefone com DDD.'); return false; }}
  var b = document.getElementById('bl-ok'); b.disabled = true; b.textContent = '⏳ Enviando…'; return true; }}
</script>"""
    return _pagina_publica(b["titulo"] or "Bolão", corpo, script)


@router.get("/bolao", response_class=HTMLResponse)
def bolao_publico(request: Request):
    conn = _db()
    b = _bolao_atual(conn)
    r = _publico_html(conn, b)
    conn.close()
    return r


@router.post("/bolao/publico/enviar", response_class=HTMLResponse)
async def bolao_publico_enviar(request: Request):
    form = await request.form()
    conn = _db()
    b = _bolao_atual(conn)
    d = {"nome": " ".join(str(form.get("nome") or "").split())[:100], "telefone": str(form.get("telefone") or "").strip()[:20],
         "cotas": str(form.get("cotas") or "1")}
    if str(form.get("site") or ""):  # campo escondido: robô preenche, pessoa não
        conn.close()
        return RedirectResponse("/bolao", status_code=303)
    if not _aberto(b):
        r = _publico_html(conn, b)
        conn.close()
        return r
    ip = (request.headers.get("x-forwarded-for") or (request.client.host if request.client else "") or "").split(",")[0].strip()
    agora = time.time()
    lista = [x for x in _BL_ENVIOS.get(ip, []) if agora - x < 600]
    erro = ""
    tel = re.sub(r"\D", "", d["telefone"])
    if len(d["nome"]) < 5 or len(d["nome"].split()) < 2:
        erro = "Escreva seu nome e sobrenome."
    elif len(tel) not in (10, 11):
        erro = "Confira o telefone com DDD (ex.: (24) 99999-9999)."
    elif len(lista) >= 8:
        erro = "Muitos envios deste aparelho em pouco tempo. Espere alguns minutos e tente de novo."
    up = form.get("comprovante")
    dados = await up.read() if (not erro and hasattr(up, "read")) else b""
    if not erro and not dados:
        erro = "Anexe o comprovante do PIX (foto ou PDF)."
    caminho = ""
    if not erro:
        caminho, erro = _salvar_arquivo(dados, getattr(up, "filename", "") or "", f"bolao_{b['id']}")
    if erro:
        r = _publico_html(conn, b, d, erro)
        conn.close()
        return r
    try:
        cotas = max(1, min(int(d["cotas"]), b["max_cotas"] or 10))
    except ValueError:
        cotas = 1
    numero = (conn.execute("SELECT MAX(numero) FROM bolao_aposta WHERE bolao_id = ?", (b["id"],)).fetchone()[0] or 0) + 1
    token = secrets.token_urlsafe(16)
    conn.execute("""INSERT INTO bolao_aposta (bolao_id, numero, token, nome, telefone, cotas, valor, comp_caminho, comp_nome, status, canal, ip, criado_em)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'pendente', 'online', ?, ?)""",
                 (b["id"], numero, token, d["nome"], _tel_fmt(tel), cotas, round(cotas * (b["valor_cota"] or 0), 2), caminho,
                  getattr(up, "filename", "") or "", ip, _agora().strftime("%Y-%m-%d %H:%M:%S")))
    conn.commit()
    conn.close()
    lista.append(agora)
    _BL_ENVIOS[ip] = lista
    return RedirectResponse(f"/bolao/publico/minha/{token}?novo=1", status_code=303)


@router.get("/bolao/publico/minha/{token}", response_class=HTMLResponse)
def bolao_publico_minha(request: Request, token: str):
    conn = _db()
    a = conn.execute("SELECT * FROM bolao_aposta WHERE token = ?", (token,)).fetchone() if re.fullmatch(r"[A-Za-z0-9_-]{16,40}", token or "") else None
    if not a:
        conn.close()
        return _pagina_publica("Bolão", '<div class="bl-card"><h2>Participação não encontrada</h2><p><a href="/bolao">Voltar ao bolão</a></p></div>')
    b = _bolao_atual(conn, a["bolao_id"])
    conn.close()
    ic, rot, cor, fundo = BL_STATUS.get(a["status"], BL_STATUS["pendente"])
    novo = request.query_params.get("novo") == "1"
    corpo = f"""<div class="bl-card" style="text-align:center;">
        <div style="font-size:54px;">{'🎉' if novo else '🍀'}</div>
        <h2 style="font-size:24px;">{'Você está no bolão!' if novo else 'Sua participação'}</h2>
        <p style="font-size:16px; margin:4px 0 12px;">{html.escape(a['nome'])}</p>
        <div style="display:inline-block; background:#064e3b; color:#fcd34d; border-radius:14px; padding:10px 22px; font-size:15px;">Participação nº
          <b style="display:block; font-size:40px; color:#fff;">{a['numero']:03d}</b></div>
        <p style="font-size:16px;"><strong>{a['cotas']}</strong> cota(s) · <strong>{_moeda(a['valor'])}</strong></p>
        <div style="display:inline-block; background:{fundo}; color:{cor}; border-radius:999px; padding:8px 16px; font-weight:700;">{ic} {rot}</div>
        {'<p class="bl-ajuda" style="font-size:14px;">A organização vai conferir o comprovante. Guarde este link (ou tire um print) para acompanhar.</p>' if a['status'] == 'pendente' else ''}
        {f'<p style="font-size:14px;">{html.escape(a["obs"])}</p>' if a['obs'] and a['status'] == 'recusada' else ''}
        <div style="display:flex; gap:8px; justify-content:center; flex-wrap:wrap; margin-top:10px;">
          <button type="button" class="bl-btn claro" onclick="navigator.clipboard.writeText(location.href.split('?')[0]).then(function(){{ alert('Link copiado!'); }})">🔗 Copiar meu link</button>
          <a class="bl-btn claro" href="/bolao">🍀 Ver o bolão</a></div></div>
      {_contagem_html(b) if b else ''}"""
    return _pagina_publica("Minha participação · Bolão", corpo, _BL_JS_CONT + ("<script>blConfete(120);</script>" if novo else ""))


# ==========================================================================================
#  GESTÃO
# ==========================================================================================
def _gate(request):
    prof = _ctx["get_prof"](request)
    return prof if _pode_bolao(prof) else None


def _redir(url: str, msg: str = "", erro: str = "") -> RedirectResponse:
    sep = "&" if "?" in url else "?"
    if msg:
        url += sep + "msg=" + urllib.parse.quote(msg)
        sep = "&"
    if erro:
        url += sep + "erro=" + urllib.parse.quote(erro)
    return RedirectResponse(url, status_code=303)


_BL_G_CSS = """<style>
.blg-cards { display:grid; grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); gap:10px; margin-bottom:14px; }
.blg-cards div { background:#fff; border:1px solid var(--border,#e5e7eb); border-radius:12px; padding:12px; }
.blg-cards b { display:block; font-size:24px; color:#065f46; }
.blg-cards small { color:var(--text-muted,#6b7280); font-size:12.5px; }
.blg-card { background:#fff; border:1px solid var(--border,#e5e7eb); border-radius:12px; padding:16px; margin-bottom:14px; }
.blg-card h3 { margin:0 0 10px; font-size:16px; }
.blg-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(220px,1fr)); gap:10px; }
.blg-grid label { font-size:13px; font-weight:600; display:flex; flex-direction:column; gap:4px; }
.blg-tab { width:100%; border-collapse:collapse; font-size:13.5px; }
.blg-tab th { text-align:left; font-size:12px; text-transform:uppercase; color:var(--text-muted,#6b7280); padding:8px; border-bottom:2px solid var(--border,#e5e7eb); background:#f9fafb; }
.blg-tab td { padding:8px; border-bottom:1px solid var(--border,#e5e7eb); vertical-align:middle; }
.blg-st { display:inline-block; border-radius:999px; padding:3px 10px; font-size:12px; font-weight:700; white-space:nowrap; }
.blg-mini { padding:4px 9px !important; font-size:12.5px !important; }
</style>"""


@router.get("/gestao-bolao", response_class=HTMLResponse)
def gestao_bolao(request: Request):
    prof = _gate(request)
    if not prof:
        return RedirectResponse("/", status_code=303)
    conn = _db()
    bid = request.query_params.get("b")
    b = _bolao_atual(conn, int(bid) if (bid or "").isdigit() else None)
    todos = conn.execute("SELECT id, titulo, concurso FROM bolao ORDER BY id DESC").fetchall()
    filtro = request.query_params.get("st") or ""
    aps = conn.execute("SELECT * FROM bolao_aposta WHERE bolao_id = ? ORDER BY numero", (b["id"],)).fetchall()
    t = _totais(conn, b["id"])
    conn.close()
    e = lambda v: html.escape(str(v or ""), quote=True)
    base = str(request.base_url).rstrip("/")
    link = base + "/bolao"
    msg, err = request.query_params.get("msg") or "", request.query_params.get("erro") or ""
    avisos = (f'<div style="background:#f0fdf4; border:1px solid #86efac; color:#14532d; padding:10px 14px; border-radius:8px; margin-bottom:12px;">{html.escape(msg)}</div>' if msg else "") + \
             (f'<div style="background:#fef2f2; border:1px solid #fca5a5; color:#991b1b; padding:10px 14px; border-radius:8px; margin-bottom:12px;">{html.escape(err)}</div>' if err else "")
    linhas = ""
    for a in aps:
        if filtro and a["status"] != filtro:
            continue
        ic, rot, cor, fundo = BL_STATUS.get(a["status"], BL_STATUS["pendente"])
        tel = re.sub(r"\D", "", a["telefone"] or "")
        wa = f"https://wa.me/55{tel}" if len(tel) in (10, 11) else ""
        comp = (f'<a class="btn blg-mini" target="_blank" href="/gestao-bolao/comprovante/{a["id"]}">👁️ Ver</a>' if a["comp_caminho"] else
                f'<span style="font-size:12px; color:var(--text-muted);">{"💵 em mãos" if a["canal"] == "manual" else "—"}</span>')
        bt = lambda st, txt, c="": (f'<form method="post" action="/gestao-bolao/aposta/{a["id"]}/status?b={b["id"]}&st={filtro}" style="display:inline;">'
                                    f'<input type="hidden" name="status" value="{st}"><button class="btn blg-mini" style="{c}">{txt}</button></form>')
        acoes = ""
        if a["status"] != "confirmada":
            acoes += bt("confirmada", "✅ Confirmar", "color:#15803d;")
        if a["status"] != "recusada":
            acoes += (f'<form method="post" action="/gestao-bolao/aposta/{a["id"]}/status?b={b["id"]}&st={filtro}" style="display:inline;" '
                      f'onsubmit="var m = prompt(\'Motivo da recusa (aparece para a pessoa no link dela):\', \'Comprovante não confere com o valor das cotas.\'); if (m === null) return false; this.obs.value = m; return true;">'
                      f'<input type="hidden" name="status" value="recusada"><input type="hidden" name="obs"><button class="btn blg-mini" style="color:#b91c1c;">❌ Recusar</button></form>')
        if a["status"] != "pendente":
            acoes += bt("pendente", "↩️")
        linhas += f"""<tr style="background:{fundo if a['status'] != 'pendente' else '#fff'};">
          <td style="font-weight:700;">{a['numero']:03d}</td>
          <td><strong>{e(a['nome'])}</strong>{f'<div style="font-size:12px; color:var(--text-muted);">{e(a["obs"])}</div>' if a['obs'] else ''}</td>
          <td style="white-space:nowrap;">{e(a['telefone'])}{f' <a href="{wa}" target="_blank" title="Abrir no WhatsApp" style="text-decoration:none;">💬</a>' if wa else ''}</td>
          <td><form method="post" action="/gestao-bolao/aposta/{a['id']}/cotas?b={b['id']}&st={filtro}" style="display:flex; gap:4px; align-items:center;">
              <input type="number" name="cotas" value="{a['cotas']}" min="1" max="999" style="width:64px;" onchange="this.form.submit()"></form></td>
          <td style="white-space:nowrap;">{_moeda(a['valor'])}</td>
          <td style="font-size:12px; white-space:nowrap;">{e((a['criado_em'] or '')[8:10] + '/' + (a['criado_em'] or '')[5:7] + ' ' + (a['criado_em'] or '')[11:16])}</td>
          <td>{comp}</td>
          <td><span class="blg-st" style="background:{fundo}; color:{cor};">{ic} {rot}</span></td>
          <td style="white-space:nowrap;">{acoes}
            <form method="post" action="/gestao-bolao/aposta/{a['id']}/excluir?b={b['id']}&st={filtro}" style="display:inline;" onsubmit="return confirm('Excluir a participação de {e(a['nome']).replace(chr(39), ' ')}?');">
              <button class="btn blg-mini" title="Excluir" style="color:#b91c1c;">🗑️</button></form></td></tr>"""
    filtros = "".join(f'<a class="btn blg-mini{" btn-primary" if filtro == k else ""}" href="/gestao-bolao?b={b["id"]}&st={k}">{r}</a>'
                      for k, r in (("", "Todas"), ("pendente", "⏳ Aguardando"), ("confirmada", "✅ Confirmadas"), ("recusada", "❌ Recusadas")))
    sel_bolao = "".join(f'<option value="{x["id"]}"{" selected" if x["id"] == b["id"] else ""}>{e(x["titulo"])} — {e(x["concurso"])}</option>' for x in todos)
    texto_wpp = (f"🍀 *{b['titulo']}* 🍀\n{b['concurso']} — cota de {_moeda(b['valor_cota'])}\n"
                 f"Participe até {_dt_br(b['prazo'])}: faça o PIX, preencha seu nome e telefone e mande o comprovante aqui 👉 {link}")
    confirmados = [a for a in aps if a["status"] == "confirmada"]
    rateio_dados = json.dumps([[f"{a['numero']:03d}", a["nome"], a["cotas"]] for a in confirmados], ensure_ascii=False)
    content = _BL_G_CSS + f"""
      <div class="page-header"><h1>🍀 Bolão da Mega da Virada</h1>
        <p class="subtitle">Página pública para as pessoas entrarem no bolão, conferência dos comprovantes e planilha dos apostadores.</p></div>
      {avisos}
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center; margin-bottom:12px;">
        <select onchange="location.href='/gestao-bolao?b=' + this.value" style="width:auto;">{sel_bolao}</select>
        <a class="btn" target="_blank" href="/bolao">👀 Abrir a página pública</a>
        <a class="btn btn-primary" href="/gestao-bolao/planilha?b={b['id']}">⬇️ Baixar planilha (.xlsx)</a>
        <form method="post" action="/gestao-bolao/novo" style="margin-left:auto;" onsubmit="return confirm('Criar um bolão novo? (o atual fica guardado e a página pública passa a mostrar o novo)');">
          <button class="btn">➕ Novo bolão</button></form></div>
      <div class="blg-card" style="background:#ecfdf5; border-color:#a7f3d0;"><h3>📣 Divulgar</h3>
        <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;"><code style="font-size:15px; background:#fff; padding:6px 10px; border-radius:8px;">{e(link)}</code>
          <button type="button" class="btn blg-mini" onclick="navigator.clipboard.writeText({e(json.dumps(link))}); this.textContent = '✓ Copiado';">📋 Copiar link</button>
          <button type="button" class="btn blg-mini" onclick="navigator.clipboard.writeText({e(json.dumps(texto_wpp))}); this.textContent = '✓ Mensagem copiada';">💬 Copiar mensagem para o WhatsApp</button>
          <a class="btn blg-mini" target="_blank" href="https://wa.me/?text={e(urllib.parse.quote(texto_wpp))}">📲 Enviar pelo WhatsApp</a>
          <span style="font-size:13px;">Situação: {'<strong style="color:#15803d;">🟢 recebendo participações</strong>' if _aberto(b) else '<strong style="color:#b91c1c;">🔴 encerrado</strong>'}</span></div></div>
      <div class="blg-cards">
        <div><b>{t['pessoas']}</b><small>participantes confirmados</small></div>
        <div><b>{t['cotas']}</b><small>cotas confirmadas</small></div>
        <div><b>{_moeda(t['valor'])}</b><small>arrecadado (confirmado)</small></div>
        <div style="background:#fffbeb;"><b style="color:#b45309;">{t['pend_pessoas']}</b><small>aguardando conferência ({t['pend_cotas']} cota(s))</small></div>
        <div><b style="color:#b91c1c;">{t['recusadas']}</b><small>recusadas</small></div></div>
      <div class="blg-card"><h3>🧾 Participações</h3>
        <div style="display:flex; gap:6px; flex-wrap:wrap; margin-bottom:8px;">{filtros}</div>
        <div style="overflow-x:auto;"><table class="blg-tab"><thead><tr><th>Nº</th><th>Nome</th><th>Telefone</th><th>Cotas</th><th>Valor</th><th>Enviado</th><th>Comprovante</th><th>Situação</th><th></th></tr></thead>
        <tbody>{linhas or '<tr><td colspan="9" style="text-align:center; padding:18px; color:var(--text-muted);">Nenhuma participação ainda — divulgue o link! 🍀</td></tr>'}</tbody></table></div>
        <details style="margin-top:12px;"><summary style="cursor:pointer; font-weight:600;">💵 Lançar participação de quem pagou em mãos</summary>
          <form method="post" action="/gestao-bolao/aposta/manual?b={b['id']}" class="blg-grid" style="margin-top:8px; align-items:end;">
            <label>Nome<input name="nome" required></label><label>Telefone<input name="telefone" placeholder="(24) 99999-9999"></label>
            <label>Cotas<input type="number" name="cotas" value="1" min="1" max="999"></label><label>Observação<input name="obs" placeholder="Pago em dinheiro"></label>
            <div><button class="btn btn-primary">➕ Lançar (já confirmada)</button></div></form></details></div>
      <div class="blg-card"><h3>🏆 Rateio do prêmio</h3>
        <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;"><span>Se o bolão ganhar</span>
          <input id="blg-premio" placeholder="valor do prêmio, ex.: 50.000,00" value="{_moeda(b['premio'])[3:] if b['premio'] else ''}" style="width:220px;" oninput="blgRateio()">
          <span style="font-size:12.5px; color:var(--text-muted);">→ cada pessoa recebe na proporção das cotas confirmadas ({t['cotas']} no total).</span></div>
        <div id="blg-rateio" style="margin-top:8px;"></div></div>
      <details class="blg-card"><summary style="cursor:pointer; font-weight:700;">⚙️ Configurar o bolão (valor da cota, PIX, prazo, sorteio)</summary>
        <form method="post" action="/gestao-bolao/salvar?b={b['id']}" style="margin-top:10px;"><div class="blg-grid">
          <label>Título<input name="titulo" value="{e(b['titulo'])}" required></label>
          <label>Concurso<input name="concurso" value="{e(b['concurso'])}"></label>
          <label>Valor da cota (R$)<input name="valor_cota" value="{_moeda(b['valor_cota'])[3:]}" required></label>
          <label>Máximo de cotas por pessoa<input type="number" name="max_cotas" value="{b['max_cotas'] or 10}" min="1" max="999"></label>
          <label>Chave PIX<input name="chave_pix" value="{e(b['chave_pix'])}" placeholder="celular, e-mail, CPF ou chave aleatória"></label>
          <label>Em nome de (quem recebe o PIX)<input name="favorecido" value="{e(b['favorecido'])}"></label>
          <label>Banco<input name="banco" value="{e(b['banco'])}"></label>
          <label>Participações até<input type="datetime-local" name="prazo" value="{e((b['prazo'] or '')[:16])}"></label>
          <label>Sorteio em<input type="datetime-local" name="sorteio" value="{e((b['sorteio'] or '')[:16])}"></label>
          <label style="grid-column:1/-1;">Mensagem na página<input name="mensagem" value="{e(b['mensagem'])}"></label>
          <label style="flex-direction:row; align-items:center; gap:6px;"><input type="checkbox" name="aberto" value="1" style="width:auto;"{' checked' if b['aberto'] else ''}> Recebendo participações</label>
          <label style="flex-direction:row; align-items:center; gap:6px;"><input type="checkbox" name="lista_publica" value="1" style="width:auto;"{' checked' if b['lista_publica'] else ''}> Mostrar na página a lista de quem está no bolão (só o primeiro nome + inicial)</label>
          </div><button class="btn btn-primary" style="margin-top:10px;">💾 Salvar configuração</button></form></details>
      <script>
      var blgPessoas = {rateio_dados}, blgTot = {t['cotas']};
      function blgRateio() {{
        var v = parseFloat((document.getElementById('blg-premio').value || '').replace(/[^0-9,]/g, '').replace(',', '.')), box = document.getElementById('blg-rateio');
        if (!v || !blgTot) {{ box.innerHTML = ''; return; }}
        var f = function(x) {{ return x.toLocaleString('pt-BR', {{style: 'currency', currency: 'BRL'}}); }};
        var h = '<div style="margin-bottom:6px;">Cada cota vale <strong>' + f(v / blgTot) + '</strong>.</div><table class="blg-tab"><thead><tr><th>Nº</th><th>Nome</th><th>Cotas</th><th>%</th><th>Recebe</th></tr></thead><tbody>';
        blgPessoas.forEach(function(p) {{ var div = document.createElement('div'); div.textContent = p[1];
          h += '<tr><td>' + p[0] + '</td><td>' + div.innerHTML + '</td><td>' + p[2] + '</td><td>' + (100 * p[2] / blgTot).toFixed(2).replace('.', ',') + '%</td><td><strong>' + f(v * p[2] / blgTot) + '</strong></td></tr>'; }});
        box.innerHTML = h + '</tbody></table>'; }}
      blgRateio();
      </script>"""
    return HTMLResponse(_ctx["render_page"]("Bolão da Mega da Virada", content, active="bolao", professor=prof))


@router.post("/gestao-bolao/salvar")
async def gestao_bolao_salvar(request: Request):
    prof = _gate(request)
    if not prof:
        return RedirectResponse("/", status_code=303)
    f = await request.form()
    bid = int(request.query_params.get("b") or 0)
    vc = round(_num(f.get("valor_cota")), 2)
    if vc <= 0:
        return _redir(f"/gestao-bolao?b={bid}", erro="Informe o valor da cota.")
    try:
        mx = max(1, min(999, int(f.get("max_cotas") or 10)))
    except ValueError:
        mx = 10
    conn = _db()
    conn.execute("""UPDATE bolao SET titulo = ?, concurso = ?, valor_cota = ?, max_cotas = ?, chave_pix = ?, favorecido = ?, banco = ?, prazo = ?, sorteio = ?,
                    mensagem = ?, aberto = ?, lista_publica = ? WHERE id = ?""",
                 (str(f.get("titulo") or "Bolão").strip()[:120], str(f.get("concurso") or "").strip()[:120], vc, mx, str(f.get("chave_pix") or "").strip()[:120],
                  str(f.get("favorecido") or "").strip()[:120], str(f.get("banco") or "").strip()[:60], str(f.get("prazo") or "").strip()[:16],
                  str(f.get("sorteio") or "").strip()[:16], str(f.get("mensagem") or "").strip()[:400], 1 if f.get("aberto") else 0,
                  1 if f.get("lista_publica") else 0, bid))
    # participações ainda não confirmadas acompanham o novo valor da cota
    conn.execute("UPDATE bolao_aposta SET valor = ROUND(cotas * ?, 2) WHERE bolao_id = ? AND status = 'pendente'", (vc, bid))
    conn.commit()
    conn.close()
    return _redir(f"/gestao-bolao?b={bid}", "Configuração salva.")


@router.post("/gestao-bolao/novo")
def gestao_bolao_novo(request: Request):
    if not _gate(request):
        return RedirectResponse("/", status_code=303)
    conn = _db()
    a = _bolao_atual(conn)
    cur = conn.execute("""INSERT INTO bolao (titulo, concurso, valor_cota, chave_pix, favorecido, banco, max_cotas, mensagem, aberto, lista_publica)
                          VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, ?)""",
                       ("Novo bolão", "", a["valor_cota"] if a else 10, a["chave_pix"] if a else "", a["favorecido"] if a else "", a["banco"] if a else "",
                        a["max_cotas"] if a else 10, "", a["lista_publica"] if a else 1))
    conn.commit()
    nid = cur.lastrowid
    conn.close()
    return _redir(f"/gestao-bolao?b={nid}", "Bolão novo criado — ajuste título, concurso, prazo e sorteio em ⚙️ Configurar.")


@router.post("/gestao-bolao/aposta/manual")
async def gestao_bolao_manual(request: Request):
    prof = _gate(request)
    if not prof:
        return RedirectResponse("/", status_code=303)
    f = await request.form()
    bid = int(request.query_params.get("b") or 0)
    nome = " ".join(str(f.get("nome") or "").split())[:100]
    if len(nome) < 2:
        return _redir(f"/gestao-bolao?b={bid}", erro="Informe o nome.")
    conn = _db()
    b = _bolao_atual(conn, bid)
    try:
        cotas = max(1, min(999, int(f.get("cotas") or 1)))
    except ValueError:
        cotas = 1
    numero = (conn.execute("SELECT MAX(numero) FROM bolao_aposta WHERE bolao_id = ?", (b["id"],)).fetchone()[0] or 0) + 1
    agora = _agora().strftime("%Y-%m-%d %H:%M:%S")
    conn.execute("""INSERT INTO bolao_aposta (bolao_id, numero, token, nome, telefone, cotas, valor, status, obs, canal, criado_em, atualizado_em, atualizado_por)
                    VALUES (?, ?, ?, ?, ?, ?, ?, 'confirmada', ?, 'manual', ?, ?, ?)""",
                 (b["id"], numero, secrets.token_urlsafe(16), nome, _tel_fmt(str(f.get("telefone") or "")), cotas, round(cotas * (b["valor_cota"] or 0), 2),
                  str(f.get("obs") or "Pago em mãos").strip()[:200], agora, agora, prof["id"]))
    conn.commit()
    conn.close()
    return _redir(f"/gestao-bolao?b={bid}", f"Participação nº {numero:03d} lançada para {nome}.")


@router.post("/gestao-bolao/aposta/{aid}/status")
async def gestao_bolao_status(request: Request, aid: int):
    prof = _gate(request)
    if not prof:
        return RedirectResponse("/", status_code=303)
    f = await request.form()
    st = str(f.get("status") or "")
    bid, filtro = request.query_params.get("b") or "", request.query_params.get("st") or ""
    if st not in BL_STATUS:
        return _redir(f"/gestao-bolao?b={bid}&st={filtro}", erro="Situação inválida.")
    conn = _db()
    if st == "recusada":
        conn.execute("UPDATE bolao_aposta SET status = ?, obs = ?, atualizado_em = ?, atualizado_por = ? WHERE id = ?",
                     (st, str(f.get("obs") or "").strip()[:200], _agora().strftime("%Y-%m-%d %H:%M:%S"), prof["id"], aid))
    else:
        conn.execute("UPDATE bolao_aposta SET status = ?, atualizado_em = ?, atualizado_por = ? WHERE id = ?",
                     (st, _agora().strftime("%Y-%m-%d %H:%M:%S"), prof["id"], aid))
    conn.commit()
    conn.close()
    return _redir(f"/gestao-bolao?b={bid}&st={filtro}", BL_STATUS[st][0] + " " + BL_STATUS[st][1] + ".")


@router.post("/gestao-bolao/aposta/{aid}/cotas")
async def gestao_bolao_cotas(request: Request, aid: int):
    prof = _gate(request)
    if not prof:
        return RedirectResponse("/", status_code=303)
    f = await request.form()
    bid, filtro = request.query_params.get("b") or "", request.query_params.get("st") or ""
    try:
        cotas = max(1, min(999, int(f.get("cotas") or 1)))
    except ValueError:
        return _redir(f"/gestao-bolao?b={bid}&st={filtro}", erro="Número de cotas inválido.")
    conn = _db()
    a = conn.execute("SELECT bolao_id FROM bolao_aposta WHERE id = ?", (aid,)).fetchone()
    if a:
        b = _bolao_atual(conn, a["bolao_id"])
        conn.execute("UPDATE bolao_aposta SET cotas = ?, valor = ?, atualizado_em = ?, atualizado_por = ? WHERE id = ?",
                     (cotas, round(cotas * (b["valor_cota"] or 0), 2), _agora().strftime("%Y-%m-%d %H:%M:%S"), prof["id"], aid))
        conn.commit()
    conn.close()
    return _redir(f"/gestao-bolao?b={bid}&st={filtro}", "Cotas atualizadas.")


@router.post("/gestao-bolao/aposta/{aid}/excluir")
def gestao_bolao_excluir(request: Request, aid: int):
    if not _gate(request):
        return RedirectResponse("/", status_code=303)
    bid, filtro = request.query_params.get("b") or "", request.query_params.get("st") or ""
    conn = _db()
    a = conn.execute("SELECT * FROM bolao_aposta WHERE id = ?", (aid,)).fetchone()
    if a:
        if a["comp_caminho"]:
            try:
                os.remove(a["comp_caminho"])
            except OSError:
                pass
        conn.execute("DELETE FROM bolao_aposta WHERE id = ?", (aid,))
        conn.commit()
    conn.close()
    return _redir(f"/gestao-bolao?b={bid}&st={filtro}", f"Participação de {a['nome']} excluída." if a else "")


@router.get("/gestao-bolao/comprovante/{aid}")
def gestao_bolao_comprovante(request: Request, aid: int):
    if not _gate(request):
        return RedirectResponse("/", status_code=303)
    conn = _db()
    a = conn.execute("SELECT * FROM bolao_aposta WHERE id = ?", (aid,)).fetchone()
    conn.close()
    if not a or not a["comp_caminho"] or not os.path.exists(a["comp_caminho"]):
        return HTMLResponse("Comprovante não encontrado.", status_code=404)
    ext = os.path.splitext(a["comp_caminho"])[1].lower()
    return FileResponse(a["comp_caminho"], media_type=BL_TIPOS.get(ext, "application/octet-stream"),
                        headers={"Content-Disposition": f'inline; filename="comprovante_{a["numero"]:03d}{ext}"'})


@router.get("/gestao-bolao/planilha")
def gestao_bolao_planilha(request: Request):
    if not _gate(request):
        return RedirectResponse("/", status_code=303)
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    conn = _db()
    bid = request.query_params.get("b")
    b = _bolao_atual(conn, int(bid) if (bid or "").isdigit() else None)
    aps = conn.execute("SELECT * FROM bolao_aposta WHERE bolao_id = ? ORDER BY numero", (b["id"],)).fetchall()
    t = _totais(conn, b["id"])
    conn.close()
    base = str(request.base_url).rstrip("/")
    wb = Workbook()
    ws = wb.active
    ws.title = "Apostadores"
    cab = ["Nº", "Nome", "Telefone", "Cotas", "Valor (R$)", "Situação", "Enviado em", "Forma", "Observação", "% do prêmio", "Comprovante"]
    ws.append(cab)
    verde = PatternFill("solid", fgColor="065F46")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = verde
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    n = len(aps)
    for i, a in enumerate(aps, 2):
        try:
            enviado = datetime.strptime(a["criado_em"] or "", "%Y-%m-%d %H:%M:%S")
        except ValueError:
            enviado = a["criado_em"] or ""
        ws.append([a["numero"], a["nome"], a["telefone"], a["cotas"], a["valor"], BL_STATUS.get(a["status"], BL_STATUS["pendente"])[1], enviado,
                   "Em mãos" if a["canal"] == "manual" else "PIX (online)", a["obs"] or "",
                   f'=IF(F{i}="Confirmada",D{i}/SUMIF($F$2:$F${n + 1},"Confirmada",$D$2:$D${n + 1}),0)',
                   "Abrir" if a["comp_caminho"] else ""])
        ws.cell(i, 5).number_format = '"R$" #,##0.00'
        ws.cell(i, 7).number_format = "dd/mm/yyyy hh:mm"
        ws.cell(i, 10).number_format = "0.00%"
        if a["comp_caminho"]:
            ws.cell(i, 11).hyperlink = f"{base}/gestao-bolao/comprovante/{a['id']}"
            ws.cell(i, 11).font = Font(color="0563C1", underline="single")
        cor = {"confirmada": "F0FDF4", "recusada": "FEF2F2"}.get(a["status"])
        if cor:
            for c in ws[i]:
                c.fill = PatternFill("solid", fgColor=cor)
    tl = n + 2
    ws.cell(tl, 2, "TOTAL CONFIRMADO").font = Font(bold=True)
    ws.cell(tl, 4, f'=SUMIF(F2:F{n + 1},"Confirmada",D2:D{n + 1})').font = Font(bold=True)
    ws.cell(tl, 5, f'=SUMIF(F2:F{n + 1},"Confirmada",E2:E{n + 1})').font = Font(bold=True)
    ws.cell(tl, 5).number_format = '"R$" #,##0.00'
    for col, w in zip(range(1, 12), (6, 36, 17, 8, 13, 24, 17, 13, 32, 11, 13)):
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:K{max(n + 1, 1)}"
    r = wb.create_sheet("Resumo")
    for linha in (("Bolão", b["titulo"]), ("Concurso", b["concurso"]), ("Valor da cota", b["valor_cota"]), ("Participações até", _dt_br(b["prazo"])),
                  ("Sorteio", _dt_br(b["sorteio"])), ("Participantes confirmados", t["pessoas"]), ("Cotas confirmadas", t["cotas"]),
                  ("Arrecadado (confirmado)", t["valor"]), ("Aguardando conferência", f"{t['pend_pessoas']} pessoa(s) / {t['pend_cotas']} cota(s)"),
                  ("Recusadas", t["recusadas"]), ("Planilha gerada em", _agora().strftime("%d/%m/%Y %H:%M"))):
        r.append(list(linha))
    for row in (3, 8):
        r.cell(row, 2).number_format = '"R$" #,##0.00'
    for c in r["A"]:
        c.font = Font(bold=True)
    r.column_dimensions["A"].width = 28
    r.column_dimensions["B"].width = 50
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    nome = re.sub(r"[^A-Za-z0-9_-]+", "_", (b["concurso"] or b["titulo"] or "bolao"))[:40]
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="bolao_{nome}.xlsx"'})
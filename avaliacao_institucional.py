"""
AVALIAÇÃO INSTITUCIONAL 2027 — módulo do Sistema Pedagógico do Walmir
E.M. Walmir de Freitas Monteiro

Arquivo separado do main.py, no mesmo padrão de horarios.py e prestacao_contas.py.

Telas:
  - /responder/avaliacao-institucional/{codigo} ... questionário da equipe (sem login)
  - /avaliacao-institucional ...................... painel da gestão (abrir, encerrar, link, resultados)
  - /avaliacao-institucional/exportar ............. planilha Excel com os resultados

Como o anonimato é protegido:
  - O questionário não usa login e não grava nome, e-mail, data, hora nem aparelho.
  - Cada resposta recebe um código sorteado, então a ordem de envio não fica guardada.
  - As respostas escritas ficam em outra tabela, sem ligação com a função da pessoa.
  - Os resultados só aparecem com a coleta encerrada, e médias de grupos com menos de
    5 respostas não são mostradas.
"""

from __future__ import annotations

import base64
import html
import json
import re
import secrets
from io import BytesIO

from fastapi import APIRouter, Request
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse

router = APIRouter()

# Funções emprestadas do main.py (preenchidas em registrar()).
_ctx: dict = {}

ANO = 2027
MINIMO = 5  # grupo com menos respostas que isso não aparece
CAMINHO_PUBLICO = "/responder/avaliacao-institucional"

FUNCOES = {
    "prof": "Professor(a)",
    "func": "Funcionário(a): secretaria, limpeza, cozinha, biblioteca, cuidador(a), agente escolar ou apoio",
    "gest": "Direção, supervisão ou orientação",
}

# ==========================================
#  PERGUNTAS
# ==========================================
# Cada frase: (número, indicador da Secretaria, texto, nota de 2025 ou None)
# ATENÇÃO: depois que a coleta começar, não mude nem reordene as frases.

DIMENSOES = [
    ("Políticas pedagógicas", [
        (1, "Planejamento", "Os projetos deste ano mudaram o dia a dia da escola, e não só a data do evento.", None),
        (2, "Currículo e práticas de ERER", "O trabalho sobre relações étnico-raciais aconteceu ao longo do ano, e não só em novembro.", None),
        (3, "Currículo e práticas de ERER", "A cultura e a história negra e indígena aparecem nos murais, livros e espaços da escola.", None),
        (4, "Rotina organizacional", "A rotina da escola aproveita bem o tempo e os espaços.", None),
        (5, "Formação e desenvolvimento", "As formações deste ano responderam às necessidades do meu trabalho.", None),
        (6, "Formação em ERER", "As formações deste ano sobre relações étnico-raciais mudaram a minha forma de agir no trabalho.", None),
        (7, "Formação em educação inclusiva", "Recebi formação ou orientação para trabalhar com estudantes com deficiência e neurodivergentes.", None),
    ]),
    ("Clima organizacional", [
        (8, "Relações interpessoais", "A direção comunica as decisões de forma clara e transparente.", 4),
        (9, "Relações interpessoais", "Os colegas se ajudam (professores e funcionários).", 3),
        (10, "Relações interpessoais", "Estudantes, famílias e profissionais se tratam com respeito.", None),
        (11, "Confiança", "Eu me sinto parte importante das conquistas da escola.", 2),
        (12, "Confiança", "Quem chega para trabalhar na escola é bem recebido.", 5),
        (13, "Confiança", "Meu trabalho é reconhecido.", None),
        (14, "Confiança", "Eu me sinto seguro(a) para dar a minha opinião.", None),
        (15, "Confiança", "A escola cuida do bem-estar emocional da equipe.", None),
        (16, "Resolução de conflitos", "Os problemas entre colegas são resolvidos com diálogo, sem fofoca.", 3),
        (17, "Resolução de conflitos", "Nos conflitos entre estudantes, a escola conversa, acolhe e acompanha o caso depois.", None),
        (18, "Gestão de pessoas", "Quando falta um profissional, a escola se organiza sem prejudicar os estudantes.", None),
        (19, "Tecnologias de suporte", "A internet e os equipamentos funcionam nos lugares em que preciso deles.", None),
        (20, "Tecnologias de suporte", "A escola orienta sobre privacidade, uso de imagens e cyberbullying.", None),
        (21, "Pertencimento e clima racial", "Pessoas negras e indígenas são respeitadas e acolhidas na escola.", None),
        (22, "Pertencimento e clima racial", "As religiões de matriz africana são tratadas com o mesmo respeito que as outras.", None),
        (23, "Ocorrências raciais, bullying e cyberbullying", "Casos de racismo, capacitismo e bullying são registrados e tratados, e não minimizados.", None),
        (24, "Ocorrências raciais, bullying e cyberbullying", "Eu me sinto preparado(a) para agir diante de uma situação de racismo na escola.", None),
    ]),
    ("Infraestrutura", [
        (25, "Acessibilidade", "Pessoas com deficiência conseguem circular e usar os espaços da escola com autonomia.", None),
        (26, "Manutenção", "Os espaços da escola estão limpos, conservados e seguros.", None),
        (27, "Manutenção", "Quando algo quebra, o conserto é feito em tempo razoável.", None),
        (28, "Condições físicas do ambiente", "Os espaços são adequados ao número de pessoas e às atividades da escola.", None),
        (29, "Condições físicas do ambiente", "Tenho os materiais de que preciso para trabalhar.", None),
        (30, "Condições físicas do ambiente", "Tenho um lugar adequado para descansar e fazer as refeições.", None),
    ]),
    ("Política de gestão", [
        (31, "Parcerias", "As parcerias da escola (saúde, cultura, esporte, assistência social) ajudam o nosso trabalho.", None),
        (32, "Satisfação com a gestão", "As famílias participam das decisões e das ações da escola.", None),
        (33, "Satisfação com a gestão", "Os estudantes têm espaço para dar opinião e participar das decisões.", None),
        (34, "Satisfação com a gestão", "Sei a quem procurar e fico sabendo com antecedência do que vai acontecer na escola.", None),
        (35, "Declaração de raça/cor", "A escola explica às famílias por que é importante declarar a raça/cor na matrícula.", None),
        (36, "Recursos financeiros", "Sei como o dinheiro da escola é usado e posso opinar sobre as prioridades.", None),
        (37, "Atualização do PPP", "Conheço o Projeto Político-Pedagógico, e ele combina com o que fazemos na escola.", None),
    ]),
    ("Garantia de aprendizagem", [
        (38, "Promoção no nível adequado", "Os estudantes com dificuldade receberam apoio neste ano.", None),
        (39, "Distorção idade-série e abandono", "A escola acompanha os estudantes com atraso escolar ou em risco de abandonar.", None),
        (40, "Busca ativa", "Quando um estudante começa a faltar, a escola age rápido.", None),
        (41, "Equidade de insumos e atendimento", "Os estudantes da Educação Especial têm materiais adaptados e bom atendimento.", None),
        (42, "Hiato racial de aprendizagem", "A escola acompanha e enfrenta diferenças de aprendizagem entre estudantes negros, indígenas e brancos.", None),
    ]),
]

FRASES_PROFESSORES = [
    (43, "Planejamento", "O planejamento do trimestre (Documento Norteador) tem objetivos claros e me ajuda a dar aula.", None),
    (44, "Planejamento", "Consigo planejar e trocar experiências com colegas da minha disciplina.", None),
    (45, "Planejamento", "Nas minhas aulas do dia a dia, os estudantes escolhem, investigam e produzem, e não só nos projetos.", None),
    (46, "Currículo e práticas de ERER", "Uso autores, conhecimentos e histórias negras e indígenas na minha disciplina ao longo do ano.", None),
    (47, "Rotina organizacional", "Consigo usar a maior parte do tempo de aula para ensinar.", None),
    (48, "Tecnologias de suporte", "Uso os Chromebooks, a TV e outros recursos digitais com objetivo pedagógico.", None),
    (49, "Promoção no nível adequado", "Uso os resultados das avaliações para mudar minhas aulas ao longo do trimestre.", None),
    (50, "Promoção no nível adequado", "O que decidimos no Conselho de Classe vira ação na prática.", None),
]

FRASES_FUNCIONARIOS = [
    (51, "Gestão de pessoas", "Sei claramente quais são as minhas tarefas.", None),
    (52, "Gestão de pessoas", "Sou convidado(a) a participar das formações e dos projetos da escola.", None),
    (53, "Confiança", "Minha opinião é ouvida quando se decide algo que afeta o meu trabalho.", None),
    (54, "Resolução de conflitos", "Recebo orientação para lidar com conflitos entre estudantes.", None),
]

PERGUNTA_ACOES = "De quais ações de 2026 você participou, organizando, ajudando ou assistindo?"
ACOES = [
    "Formação em letramento racial (Escola das Adolescências)",
    "Formação sobre educação inclusiva, na escola ou fora dela",
    "Oficinas de Jongo, Estamparia ou Grafite",
    "Curso Direitos Humanos na Escola",
    "Clube do livro",
    "Dia da Matemática: Saberes Decoloniais",
    "Sábado letivo sobre Walmir de Freitas Monteiro e a Greve de 1988",
    "Semana Pedagógica: Cultura Digital",
    "Clubes e torneios de robótica",
    "Não participei de nenhuma",
]

PERGUNTA_PLANO = "O plano feito em 2025 previa estas melhorias. Quais você viu acontecer em 2026?"
PLANO_2025 = [
    "Comunicados mais curtos e organizados",
    "Calendário interno mensal divulgado",
    "Organograma: quem cuida de quê",
    "Melhorias na sala dos professores e na copa",
    "Rodas de conversa com a equipe",
    "Mediação de conflitos",
    "Reconhecimento do trabalho dos profissionais",
    "Menos papel e mais registro digital",
    "Mais planejamento coletivo",
    "Mais formações, inclusive sobre relações étnico-raciais",
    "Melhoria do sinal da internet",
    "Mais participação dos estudantes",
    "Não vi nenhuma",
]

ABERTAS = [
    "O que funcionou bem em 2026 e precisa continuar?",
    "Qual é o problema mais urgente para resolver em 2027?",
    "Que ideia simples a própria escola consegue colocar em prática em 2027?",
]


# (chave, título, quem responde, frases) na ordem em que aparecem no questionário
SECOES = [(f"d{i}", titulo, "todos", frases) for i, (titulo, frases) in enumerate(DIMENSOES)] + [
    ("prof", "Só para professores", "prof", FRASES_PROFESSORES),
    ("func", "Só para funcionários", "func", FRASES_FUNCIONARIOS),
]
NUMEROS_GERAIS = {n for _, frases in DIMENSOES for n, *_ in frases}
NUMEROS_POR_FUNCAO = {
    "prof": NUMEROS_GERAIS | {f[0] for f in FRASES_PROFESSORES},
    "func": NUMEROS_GERAIS | {f[0] for f in FRASES_FUNCIONARIOS},
    "gest": NUMEROS_GERAIS,
}


# ==========================================
#  LIGAÇÃO COM O main.py
# ==========================================

def registrar(app, get_db, render_page, get_current_professor):
    """Chamada uma única vez, no final do main.py."""
    _ctx["get_db"] = get_db
    _ctx["render_page"] = render_page
    _ctx["get_prof"] = get_current_professor
    _criar_tabelas()
    antes = len(app.router.routes)
    app.include_router(router)
    # O main.py já tem rotas em /responder/... para as provas dos alunos. As deste módulo
    # vão para o começo da lista, para não serem confundidas com o código de uma prova.
    novas = app.router.routes[antes:]
    del app.router.routes[antes:]
    app.router.routes[0:0] = novas


def itens_menu(professor, nav_item) -> str:
    """Item do menu lateral (só para a gestão)."""
    if not _eh_gestao(professor):
        return ""
    return ('<div class="sidebar-section">Avaliação Institucional</div>'
            + nav_item("/avaliacao-institucional", "avaliacao-institucional", "🧭", "Avaliação Institucional"))


def _eh_gestao(prof) -> bool:
    return bool(prof and (prof.get("is_admin") or prof.get("is_gestor")))


def _criar_tabelas():
    conn = _ctx["get_db"]()
    conn.execute("""CREATE TABLE IF NOT EXISTS ai_avaliacao (
        ano INTEGER PRIMARY KEY, codigo TEXT NOT NULL, aberta INTEGER NOT NULL DEFAULT 0)""")
    # WITHOUT ROWID + código sorteado: a ordem em que as pessoas responderam não fica guardada.
    conn.execute("""CREATE TABLE IF NOT EXISTS ai_resposta (
        id TEXT PRIMARY KEY, ano INTEGER NOT NULL, funcao TEXT NOT NULL,
        notas TEXT NOT NULL, acoes TEXT NOT NULL, plano TEXT NOT NULL) WITHOUT ROWID""")
    conn.execute("""CREATE TABLE IF NOT EXISTS ai_aberta (
        id TEXT PRIMARY KEY, ano INTEGER NOT NULL, pergunta INTEGER NOT NULL, texto TEXT NOT NULL) WITHOUT ROWID""")
    conn.execute("INSERT OR IGNORE INTO ai_avaliacao (ano, codigo, aberta) VALUES (?, ?, 0)",
                 (ANO, secrets.token_hex(4)))
    conn.commit()
    conn.close()


def _avaliacao(conn):
    return conn.execute("SELECT * FROM ai_avaliacao WHERE ano = ?", (ANO,)).fetchone()


# ==========================================
#  QUESTIONÁRIO DA EQUIPE (sem login)
# ==========================================

CSS_PUBLICO = """
*{box-sizing:border-box} body{margin:0;background:#f3f5f9;color:#1e293b;font:17px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
main{max-width:720px;margin:0 auto;padding:20px 16px 48px} h1{font-size:25px;line-height:1.25;margin:4px 0 12px} h2{font-size:20px;margin:0 0 4px}
.cartao{background:#fff;border:1px solid #dbe1ea;border-radius:12px;padding:18px;margin:0 0 16px} .cartao p{margin:0 0 10px}
.peq{color:#526077;font-size:15px} fieldset{border:0;border-top:1px solid #e5e9f0;margin:0;padding:14px 0;min-width:0} fieldset.primeiro{border-top:0}
legend{padding:0;margin:0 0 10px;font-weight:600;float:left;width:100%} legend+*{clear:both}
.notas{display:grid;grid-template-columns:repeat(5,1fr);gap:8px} .notas label{position:relative;display:block}
.notas input{position:absolute;opacity:0;inset:0;width:100%;height:100%;margin:0;cursor:pointer}
.notas span{display:block;text-align:center;padding:11px 0;border:1.5px solid #b6c0d0;border-radius:9px;font-weight:600;background:#fff}
.notas input:checked+span{background:#2549c9;border-color:#2549c9;color:#fff} .notas input:focus-visible+span{outline:3px solid #f59e0b;outline-offset:2px}
.pontas{display:flex;justify-content:space-between;color:#526077;font-size:14px;margin-top:5px}
.op{display:flex;gap:10px;align-items:flex-start;padding:9px 0;cursor:pointer} .op input{width:21px;height:21px;margin:2px 0 0;flex:none;accent-color:#2549c9}
textarea{width:100%;min-height:96px;border:1.5px solid #b6c0d0;border-radius:9px;padding:10px;font:inherit}
.limpar{background:none;border:0;color:#2549c9;font:inherit;font-size:14px;padding:4px 0;text-decoration:underline;cursor:pointer}
.botao{display:block;width:100%;text-align:center;background:#2549c9;color:#fff;border:0;border-radius:10px;padding:15px;font:inherit;font-weight:700;cursor:pointer;text-decoration:none}
.botao[disabled]{opacity:.6} [hidden]{display:none!important}
"""


def _pagina_publica(titulo: str, corpo: str, status: int = 200) -> HTMLResponse:
    return HTMLResponse(f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex"><title>{html.escape(titulo)}</title><style>{CSS_PUBLICO}</style></head>
<body><main>{corpo}</main></body></html>""", status_code=status,
                        headers={"Cache-Control": "no-store", "Referrer-Policy": "no-referrer"})


def _aviso(titulo: str, texto: str, extra: str = "", status: int = 200) -> HTMLResponse:
    return _pagina_publica(titulo, f'<div class="cartao"><h1>{html.escape(titulo)}</h1><p>{html.escape(texto)}</p>{extra}</div>', status)


def _html_frase(n: int, texto: str) -> str:
    botoes = "".join(
        f'<label><input type="radio" name="q{n}" value="{v}" aria-label="Nota {v}"><span>{v}</span></label>' for v in range(1, 6))
    return (f'<fieldset><legend>{n}. {html.escape(texto)}</legend><div class="notas">{botoes}</div>'
            f'<div class="pontas"><span>Discordo</span><span>Concordo</span></div>'
            f'<button type="button" class="limpar" hidden>Limpar resposta</button></fieldset>')


def _html_caixas(nome: str, titulo: str, opcoes: list) -> str:
    itens = "".join(f'<label class="op"><input type="checkbox" name="{nome}" value="{i}"><span>{html.escape(o)}</span></label>'
                    for i, o in enumerate(opcoes))
    return f'<fieldset class="primeiro"><legend>{html.escape(titulo)}</legend><div>{itens}</div></fieldset>'


JS_PUBLICO = """
(function(){
  var f=document.getElementById('f');
  function ajusta(){
    var m=f.querySelector('input[name=funcao]:checked');
    ['prof','func'].forEach(function(k){
      var s=document.getElementById('sec-'+k), ver=!!m&&m.value===k;
      s.hidden=!ver; s.querySelectorAll('input').forEach(function(i){i.disabled=!ver;});
    });
  }
  f.addEventListener('change',function(e){
    if(e.target.name==='funcao') ajusta();
    if(e.target.closest('.notas')) e.target.closest('fieldset').querySelector('.limpar').hidden=false;
    if(e.target.type==='checkbox'&&e.target.checked){
      var cx=[].slice.call(f.querySelectorAll('input[name='+e.target.name+']')), nenhuma=cx[cx.length-1];
      cx.forEach(function(c){ if(e.target===nenhuma?c!==nenhuma:c===nenhuma) c.checked=false; });
    }
  });
  f.addEventListener('click',function(e){
    if(!e.target.classList.contains('limpar')) return;
    e.target.closest('fieldset').querySelectorAll('input').forEach(function(i){i.checked=false;}); e.target.hidden=true;
  });
  f.addEventListener('submit',function(){var b=document.getElementById('enviar');b.disabled=true;b.textContent='Enviando...';});
  window.addEventListener('pageshow',function(){var b=document.getElementById('enviar');b.disabled=false;b.textContent='Enviar minhas respostas';ajusta();
    f.querySelectorAll('.notas input:checked').forEach(function(i){i.closest('fieldset').querySelector('.limpar').hidden=false;});});
  ajusta();
})();
"""


@router.get(CAMINHO_PUBLICO + "/{codigo}", response_class=HTMLResponse)
def ai_questionario(request: Request, codigo: str, outra: str = ""):
    conn = _ctx["get_db"]()
    av = _avaliacao(conn)
    conn.close()
    if not av or not secrets.compare_digest(codigo.encode(), av["codigo"].encode()):
        return _aviso("Link não encontrado", "Confira o link com a direção da escola.", status=404)
    if not av["aberta"]:
        return _aviso("Avaliação fechada", "O questionário não está recebendo respostas agora. Fale com a direção da escola.")
    if request.cookies.get(f"ai_{ANO}") and outra != "1":
        return _aviso("Resposta já enviada neste aparelho",
                      "Cada pessoa responde uma vez só. Se o aparelho é compartilhado e você ainda não respondeu, toque no botão.",
                      f'<a class="botao" href="{CAMINHO_PUBLICO}/{av["codigo"]}?outra=1">Ainda não respondi</a>')

    funcoes = "".join(f'<label class="op"><input type="radio" name="funcao" value="{k}" required><span>{html.escape(v)}</span></label>'
                      for k, v in FUNCOES.items())
    partes = []
    for chave, titulo, _, frases in SECOES:
        partes.append(f'<section class="cartao" id="sec-{chave}"><h2>{html.escape(titulo)}</h2>'
                      + "".join(_html_frase(f[0], f[2]) for f in frases) + "</section>")
    abertas = "".join(f'<fieldset{" class=primeiro" if i == 0 else ""}><legend id="lab{i}">{html.escape(t)}</legend>'
                      f'<textarea name="aberta{i}" maxlength="2000" aria-labelledby="lab{i}"></textarea></fieldset>'
                      for i, t in enumerate(ABERTAS))
    corpo = f"""
    <h1>Avaliação Institucional {ANO}</h1>
    <div class="cartao">
      <p>E.M. Walmir de Freitas Monteiro. Leva cerca de 15 minutos.</p>
      <p>O questionário não pede nem grava seu nome. Avalie situações, e não pessoas: não escreva nomes de colegas nem de estudantes.</p>
      <p class="peq">Dê uma nota de 1 a 5 para cada frase: 1 = discordo totalmente, 5 = concordo totalmente. Se não souber, deixe em branco.
      Responda até o fim antes de fechar a página, porque o preenchimento parcial não fica salvo.</p>
    </div>
    <form id="f" method="post" autocomplete="off">
      <input type="hidden" name="envio" value="{secrets.token_hex(16)}">
      <section class="cartao"><fieldset class="primeiro"><legend>Qual é a sua função na escola?</legend><div>{funcoes}</div></fieldset></section>
      {''.join(partes)}
      <section class="cartao">{_html_caixas("acao", PERGUNTA_ACOES, ACOES)}</section>
      <section class="cartao">{_html_caixas("plano", PERGUNTA_PLANO, PLANO_2025)}</section>
      <section class="cartao"><h2>Com as suas palavras</h2>{abertas}</section>
      <button class="botao" id="enviar" type="submit">Enviar minhas respostas</button>
    </form><script>{JS_PUBLICO}</script>"""
    return _pagina_publica(f"Avaliação Institucional {ANO}", corpo)


def _marcadas(form, nome: str, opcoes: list) -> list:
    """Índices válidos marcados. 'Nenhuma' (última opção) só vale sozinha."""
    marc = sorted({int(v) for v in form.getlist(nome) if str(v).isdecimal() and len(str(v)) < 4 and int(v) < len(opcoes)})
    ultima = len(opcoes) - 1
    return [m for m in marc if m != ultima] if len(marc) > 1 else marc


@router.post(CAMINHO_PUBLICO + "/{codigo}", response_class=HTMLResponse)
async def ai_receber(request: Request, codigo: str):
    form = await request.form()
    funcao = str(form.get("funcao") or "")
    envio = str(form.get("envio") or "")
    conn = _ctx["get_db"]()
    try:
        av = _avaliacao(conn)
        if not av or not secrets.compare_digest(codigo.encode(), av["codigo"].encode()):
            return _aviso("Link não encontrado", "Confira o link com a direção da escola.", status=404)
        if not av["aberta"]:
            return _aviso("Avaliação fechada", "O prazo terminou antes do envio, e sua resposta não foi gravada. Fale com a direção da escola.", status=403)
        if funcao not in FUNCOES or not re.fullmatch(r"[0-9a-f]{32}", envio):
            return _aviso("Falta escolher a sua função", "Volte para a página anterior, marque a sua função na escola e envie de novo.", status=400)
        notas = {}
        for n in sorted(NUMEROS_POR_FUNCAO[funcao]):
            v = str(form.get(f"q{n}") or "")
            if v in ("1", "2", "3", "4", "5"):
                notas[str(n)] = int(v)
        acoes, plano = _marcadas(form, "acao", ACOES), _marcadas(form, "plano", PLANO_2025)
        textos = [(i, str(form.get(f"aberta{i}") or "").strip()[:2000]) for i in range(len(ABERTAS))]
        textos = [(i, t) for i, t in textos if t]
        if not (notas or acoes or plano or textos):
            return _aviso("Nenhuma resposta marcada", "Volte para a página anterior e responda pelo menos uma pergunta.", status=400)
        # INSERT OR IGNORE: se a pessoa tocar duas vezes em "Enviar", só a primeira vale.
        cur = conn.execute("INSERT OR IGNORE INTO ai_resposta (id, ano, funcao, notas, acoes, plano) VALUES (?, ?, ?, ?, ?, ?)",
                           (envio, ANO, funcao, json.dumps(notas), json.dumps(acoes), json.dumps(plano)))
        if cur.rowcount == 1:
            for i, t in textos:
                conn.execute("INSERT INTO ai_aberta (id, ano, pergunta, texto) VALUES (?, ?, ?, ?)", (secrets.token_hex(16), ANO, i, t))
        conn.commit()
    finally:
        conn.close()
    resp = _aviso("Obrigado!", "Sua resposta foi registrada. A próxima etapa é a conversa em grupo.")
    resp.set_cookie(f"ai_{ANO}", "1", max_age=60 * 60 * 24 * 90, path=CAMINHO_PUBLICO, httponly=True, samesite="lax")
    return resp


# ==========================================
#  CÁLCULO DOS RESULTADOS
# ==========================================

def _media(respostas: list, numeros: list):
    """Média das notas; None quando menos de MINIMO pessoas responderam."""
    notas, pessoas = [], 0
    for r in respostas:
        ns = [r["notas"][str(n)] for n in numeros if str(n) in r["notas"]]
        pessoas += bool(ns)
        notas += ns
    return round(sum(notas) / len(notas) + 1e-9, 1) if pessoas >= MINIMO else None


def _situacao(m) -> str:
    if m is None:
        return "Menos de 5 respostas"
    return "Ponto forte" if m >= 4 else "Atenção" if m >= 3 else "Prioridade"


def _resultados(conn) -> dict:
    resp = [{"funcao": r["funcao"], "notas": json.loads(r["notas"]), "acoes": json.loads(r["acoes"]), "plano": json.loads(r["plano"])}
            for r in conn.execute("SELECT * FROM ai_resposta WHERE ano = ?", (ANO,)).fetchall()]
    por = {k: [r for r in resp if r["funcao"] == k] for k in FUNCOES}
    todas = [(titulo, quem, f) for _, titulo, quem, frases in SECOES for f in frases]
    indicadores = []
    for dim, frases in DIMENSOES:
        for ind in dict.fromkeys(f[1] for f in frases):
            nums = [f[0] for _, _, f in todas if f[1] == ind]
            indicadores.append({"dim": dim, "ind": ind, "nums": nums, "media": _media(resp, nums)})
    linhas = []
    for titulo, quem, (n, ind, texto, n2025) in todas:
        m = _media(resp, [n])
        linhas.append({"sec": titulo, "n": n, "ind": ind, "texto": texto, "media": m, "n2025": n2025,
                       "prof": _media(por["prof"], [n]) if quem != "func" else "", "func": _media(por["func"], [n]) if quem != "prof" else "",
                       "dif": round(m - n2025, 1) if m is not None and n2025 is not None else None})
    total = len(resp)

    def conta(campo, opcoes):
        return [(o, sum(i in r[campo] for r in resp), round(100 * sum(i in r[campo] for r in resp) / total) if total else 0)
                for i, o in enumerate(opcoes)]

    abertas = [[a["texto"] for a in conn.execute("SELECT texto FROM ai_aberta WHERE ano = ? AND pergunta = ? ORDER BY id", (ANO, i)).fetchall()]
               for i in range(len(ABERTAS))]

    # ---- Dados extras para a análise visual (22/12/2026). Só leitura: nada é gravado nem apagado. ----
    # Distribuição das notas de cada frase (quantas pessoas deram 1, 2, 3, 4 e 5), só com MINIMO ou mais respostas.
    todos_nums = [f[0] for _, _, f in todas]
    dist = {}
    for n in todos_nums:
        c = [0, 0, 0, 0, 0]
        for r in resp:
            v = r["notas"].get(str(n))
            if v in (1, 2, 3, 4, 5):
                c[v - 1] += 1
        dist[n] = c if sum(c) >= MINIMO else None
    # Média de cada dimensão, no geral e por função (cada grupo só aparece com MINIMO ou mais pessoas).
    dims = []
    for dim, _ in DIMENSOES:
        nums = [n for i in indicadores if i["dim"] == dim for n in i["nums"]]
        dims.append({"dim": dim, "media": _media(resp, nums),
                     **{k: _media(por[k], nums) for k in FUNCOES}})
    notas_todas = [v for r in resp for v in r["notas"].values()]
    concorda = round(100 * sum(v >= 4 for v in notas_todas) / len(notas_todas)) if notas_todas and total >= MINIMO else None
    return {"total": total, "indicadores": indicadores, "linhas": linhas,
            "acoes": conta("acoes", ACOES), "plano": conta("plano", PLANO_2025), "abertas": abertas,
            "dist": dist, "dims": dims, "geral": _media(resp, todos_nums), "concorda": concorda,
            "por_funcao": {k: len(v) for k, v in por.items()}}


# ==========================================
#  PAINEL DA GESTÃO
# ==========================================

CSS_PAINEL = """<style>
.ai-c{background:var(--card-bg,#fff);border:1px solid var(--border,#dbe1ea);border-radius:12px;padding:18px;margin:0 0 16px;overflow-x:auto}
.ai-c h2{font-size:18px;margin:0 0 4px} .ai-c .ai-sub{color:var(--text-muted,#526077);font-size:13.5px;margin:0 0 14px}
.ai-t{width:100%;border-collapse:collapse;font-size:14.5px}
.ai-t th,.ai-t td{padding:8px 10px;border-bottom:1px solid #e5e9f0;text-align:left;vertical-align:top} .ai-t .num{text-align:right;white-space:nowrap}
.ai-s{display:inline-block;padding:2px 9px;border-radius:99px;font-size:12.5px;font-weight:600;white-space:nowrap;background:#e8ecf2;color:#475569}
.ai-s.f{background:#dcfce7;color:#14532d} .ai-s.a{background:#fef3c7;color:#713f12} .ai-s.p{background:#fee2e2;color:#7f1d1d}
.ai-b{display:inline-block;background:#2549c9;color:#fff!important;border:0;border-radius:8px;padding:10px 16px;font:inherit;font-weight:600;cursor:pointer;text-decoration:none}
.ai-b.v{background:#b42318} .ai-b.s{background:#fff;color:#2549c9!important;border:1.5px solid #2549c9}
.ai-l{width:100%;padding:10px;border:1px solid #b6c0d0;border-radius:8px;font:inherit;margin:0 0 10px;box-sizing:border-box}
.ai-q{white-space:pre-wrap;border-left:3px solid #9db8f2;background:var(--bg-subtle,#f6f8fc);border-radius:0 8px 8px 0;padding:8px 12px;margin:0 0 8px;overflow-wrap:anywhere;font-size:14.5px}
/* análise visual (22/12/2026) */
.ai-nav{display:flex;flex-wrap:wrap;gap:6px;margin:0 0 16px} .ai-nav a{font-size:13px;padding:5px 11px;border-radius:99px;background:#eef2fb;color:#1e3a8a;text-decoration:none;font-weight:600}
.ai-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px;margin:0 0 16px}
.ai-k{background:var(--card-bg,#fff);border:1px solid var(--border,#dbe1ea);border-radius:12px;padding:14px 16px}
.ai-k small{display:block;color:var(--text-muted,#526077);font-size:13px;font-weight:600} .ai-k b{display:block;font-size:32px;line-height:1.15;margin:4px 0 6px}
.ai-k span{font-size:13px;color:var(--text-muted,#526077)}
.ai-pilha{display:flex;gap:2px;height:12px;border-radius:6px;overflow:hidden;margin:4px 0 6px} .ai-pilha i{display:block;height:100%}
.ai-lin{display:grid;grid-template-columns:minmax(150px,1.2fr) minmax(140px,2fr) 40px 100px;gap:6px 12px;align-items:center;padding:7px 0;border-bottom:1px solid #eef1f6}
.ai-lin:last-child{border-bottom:0} .ai-lin .num{text-align:right;font-weight:700;font-variant-numeric:tabular-nums}
.ai-lin .ai-gr{grid-column:2/-1;font-size:12.5px;color:var(--text-muted,#526077);margin-top:-2px}
.ai-rg{position:relative;height:16px;border-radius:8px;background:#eef1f6}
.ai-rg::after{content:"";position:absolute;inset:-3px 0;pointer-events:none;background:linear-gradient(to right,transparent calc(50% - 1px),rgba(15,23,42,.35) calc(50% - 1px),rgba(15,23,42,.35) 50%,transparent 50%,transparent calc(75% - 1px),rgba(15,23,42,.35) calc(75% - 1px),rgba(15,23,42,.35) 75%,transparent 75%)}
.ai-rg i{display:block;height:100%;border-radius:8px;min-width:6px} .ai-rg.fina{height:9px} .ai-rg.vz{background:repeating-linear-gradient(45deg,#eef1f6 0 6px,#f8fafc 6px 12px)}
.ai-eixo{display:grid;grid-template-columns:minmax(150px,1.2fr) minmax(140px,2fr) 40px 100px;gap:0 12px;font-size:11.5px;color:var(--text-muted,#526077)}
.ai-eixo div{position:relative;height:30px} .ai-eixo em{position:absolute;top:2px;transform:translateX(-50%);font-style:normal;white-space:nowrap;text-align:center;line-height:1.25}
.ai-dim{font-size:13px;font-weight:700;color:#1e3a8a;text-transform:uppercase;letter-spacing:.03em;margin:14px 0 2px} .ai-dim:first-of-type{margin-top:0}
.ai-2col{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:16px}
.ai-fr{display:grid;grid-template-columns:minmax(180px,1fr) minmax(170px,1.15fr) 62px;gap:4px 12px;align-items:center;padding:8px 0;border-bottom:1px solid #eef1f6;font-size:14px}
.ai-fr:last-child{border-bottom:0} .ai-fr .num{text-align:right;font-weight:700;font-variant-numeric:tabular-nums} .ai-fr .num small{display:block;font-weight:500;font-size:11px;color:var(--text-muted,#526077)}
.ai-lk{display:flex;gap:2px;height:22px;border-radius:6px;overflow:hidden} .ai-lk i{display:flex;align-items:center;justify-content:center;font-style:normal;font-size:11px;font-weight:700;height:100%;min-width:2px}
.ai-lk.vz{background:repeating-linear-gradient(45deg,#eef1f6 0 6px,#f8fafc 6px 12px);font-size:12px;color:#64748b;align-items:center;padding:0 8px}
.ai-leg{display:flex;flex-wrap:wrap;gap:6px 14px;font-size:12.5px;color:var(--text-muted,#526077);margin:0 0 10px} .ai-leg span{display:inline-flex;align-items:center;gap:5px}
.ai-leg i{display:inline-block;width:13px;height:13px;border-radius:3px}
.ai-top{display:flex;gap:10px;align-items:flex-start;padding:9px 0;border-bottom:1px solid #eef1f6;font-size:14px} .ai-top:last-child{border-bottom:0} .ai-top>div{flex:1;min-width:0}
.ai-top b{flex:none;min-width:44px;text-align:center;border-radius:8px;padding:5px 0;color:#fff;font-variant-numeric:tabular-nums}
.ai-cmp{display:grid;grid-template-columns:minmax(180px,1.3fr) minmax(150px,1.6fr) 70px;gap:4px 12px;align-items:center;padding:9px 0;border-bottom:1px solid #eef1f6;font-size:14px}
.ai-cmp:last-child{border-bottom:0} .ai-cmp .bars{display:grid;gap:4px} .ai-cmp .bars>div{display:grid;grid-template-columns:36px 1fr 30px;gap:6px;align-items:center;font-size:12px;color:var(--text-muted,#526077)}
.ai-delta{font-weight:700;text-align:right;white-space:nowrap} .ai-delta.up{color:#15803d} .ai-delta.dn{color:#b42318} .ai-delta.eq{color:#64748b}
.ai-hb{display:grid;grid-template-columns:minmax(170px,1.3fr) minmax(120px,2fr) 92px;gap:4px 12px;align-items:center;padding:6px 0;font-size:14px}
.ai-hb .tr{height:14px;border-radius:7px;background:#eef1f6} .ai-hb .tr i{display:block;height:100%;border-radius:7px;background:#2549c9;min-width:3px}
.ai-hb .num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap} .ai-hb.nenhuma{color:var(--text-muted,#526077)} .ai-hb.nenhuma .tr i{background:#94a3b8}
.ai-cont{display:inline-block;background:#eef2fb;color:#1e3a8a;border-radius:99px;font-size:12.5px;font-weight:700;padding:2px 10px;margin-left:6px;vertical-align:middle}
details.ai-c summary{cursor:pointer;font-weight:700;font-size:16px} .ai-so-imp{display:none;color:#475569;font-size:13px;margin:-6px 0 14px}
@media screen and (max-width:760px){
  .ai-ex-t{display:none}
  .ai-lin,.ai-eixo{grid-template-columns:1fr 40px 96px} .ai-lin>:first-child{grid-column:1/-1;font-weight:600} .ai-lin .ai-gr{grid-column:1/-1}
  .ai-eixo>:first-child{display:none} .ai-eixo>div:nth-child(2){grid-column:1}
  .ai-fr,.ai-cmp{grid-template-columns:1fr 62px} .ai-fr>:first-child,.ai-cmp>:first-child{grid-column:1/-1}
  .ai-hb{grid-template-columns:1fr 88px} .ai-hb>:first-child{grid-column:1/-1}
}
@media print{
  @page{size:A4;margin:12mm}
  body{-webkit-print-color-adjust:exact;print-color-adjust:exact}
  .sidebar,.mobile-topbar,.mobile-backdrop,.no-print{display:none!important}
  .main{margin:0!important;padding:0!important;max-width:none!important}
  .ai-so-imp{display:block!important} .ai-c,.ai-k{break-inside:avoid;box-shadow:none} .ai-c.longo{break-inside:auto} .ai-fr,.ai-lin,.ai-top,.ai-cmp{break-inside:avoid}
}
</style>"""


def _num(v) -> str:
    return "" if v == "" else "–" if v is None else f"{v:.1f}".replace(".", ",")


def _selo(m) -> str:
    s = _situacao(m)
    return f'<span class="ai-s {dict(zip(("Ponto forte", "Atenção", "Prioridade"), "fap")).get(s, "")}">{s}</span>'


def _qr(url: str) -> str:
    """QR Code do link, se a biblioteca qrcode estiver instalada. Sem ela, só não aparece."""
    try:
        import qrcode
        buf = BytesIO()
        qrcode.make(url).save(buf, format="PNG")
        return (f'<p><img alt="QR Code do questionário" width="190" height="190" '
                f'src="data:image/png;base64,{base64.b64encode(buf.getvalue()).decode()}"></p>')
    except Exception:
        return ""


# ---- Peças da análise visual (22/12/2026) ----
COR_SIT = {"Ponto forte": "#15803d", "Atenção": "#d97706", "Prioridade": "#dc2626"}
# Escala de concordância: vermelho (discordo) — cinza (meio) — azul (concordo). Cor do texto dentro de cada faixa.
LIKERT = [("#b42318", "#ffffff"), ("#f4a8a0", "#3b0a06"), ("#e2e6ec", "#334155"), ("#9db8f2", "#0b1f5c"), ("#2549c9", "#ffffff")]
LIKERT_NOMES = ["1 · Discordo totalmente", "2", "3", "4", "5 · Concordo totalmente"]


def _regua(m, cls: str = "") -> str:
    """Barra de 1 a 5, na cor da situação. As linhas finas marcam 3 (Atenção) e 4 (Ponto forte)."""
    if m is None:
        return f'<div class="ai-rg {cls} vz" title="Menos de {MINIMO} respostas"></div>'
    s = _situacao(m)
    return f'<div class="ai-rg {cls}" title="{s}: média {_num(m)} de 5"><i style="width:{(m - 1) / 4 * 100:.1f}%;background:{COR_SIT[s]}"></i></div>'


def _eixo() -> str:
    marcas = [(1, "1"), (2, "2"), (3, '3<span class="ai-ex-t"><br>Atenção</span>'), (4, '4<span class="ai-ex-t"><br>Ponto forte</span>'), (5, "5")]
    em = "".join(f'<em style="left:{(v - 1) * 25}%">{t}</em>' for v, t in marcas)
    return f'<div class="ai-eixo" aria-hidden="true"><div></div><div>{em}</div><div></div><div></div></div>'


def _likert(c) -> str:
    if not c:
        return f'<div class="ai-lk vz">menos de {MINIMO} respostas</div>'
    tot = sum(c)
    partes = ""
    for i, q in enumerate(c):
        if not q:
            continue
        p = 100 * q / tot
        fundo, tinta = LIKERT[i]
        rot = f"{round(p)}%" if p >= 9 else ""
        partes += f'<i style="width:{p:.2f}%;background:{fundo};color:{tinta}" title="Nota {i + 1}: {q} pessoa(s), {round(p)}%">{rot}</i>'
    return f'<div class="ai-lk" role="img" aria-label="Notas 1 a 5: {", ".join(map(str, c))} pessoas">{partes}</div>'


def _pct_concorda(c):
    return round(100 * (c[3] + c[4]) / sum(c)) if c else None


def _html_resultados(r: dict) -> str:
    if r["total"] < MINIMO:
        return f'<div class="ai-c"><h2>Resultados</h2><p>Os resultados aparecem a partir de {MINIMO} respostas.</p></div>'
    e = html.escape
    pf = r["por_funcao"]
    n_sit = {s: sum(_situacao(i["media"]) == s for i in r["indicadores"]) for s in COR_SIT}
    n_ind = sum(n_sit.values()) or 1
    pilha_ind = "".join(f'<i style="width:{100 * n / n_ind:.1f}%;background:{COR_SIT[s]}" title="{s}: {n}"></i>' for s, n in n_sit.items() if n)
    nomes_func = {"prof": "Professores", "func": "Funcionários", "gest": "Direção, supervisão e orientação"}
    curto_func = {"prof": "Prof.", "func": "Func.", "gest": "Gestão"}

    # 1) Resumo em números
    resumo = f"""
    <div class="ai-kpis" id="ai-resumo">
      <div class="ai-k"><small>Respostas</small><b>{r["total"]}</b>
        <span>{" · ".join(f"{nomes_func[k]}: {pf[k]}" for k in FUNCOES)}</span></div>
      <div class="ai-k"><small>Média geral (de 1 a 5)</small><b style="color:{COR_SIT[_situacao(r["geral"])] if r["geral"] is not None else "inherit"}">{_num(r["geral"])}</b>
        {_selo(r["geral"])}</div>
      <div class="ai-k"><small>Notas 4 ou 5 (concordam)</small><b>{r["concorda"] if r["concorda"] is not None else "–"}%</b>
        <span>de todas as notas dadas nas 54 frases</span></div>
      <div class="ai-k"><small>Indicadores da Secretaria ({sum(n_sit.values())})</small>
        <div class="ai-pilha" role="img" aria-label="{n_sit["Ponto forte"]} pontos fortes, {n_sit["Atenção"]} em atenção, {n_sit["Prioridade"]} prioridades">{pilha_ind}</div>
        <span>🟢 {n_sit["Ponto forte"]} ponto(s) forte(s) · 🟡 {n_sit["Atenção"]} atenção · 🔴 {n_sit["Prioridade"]} prioridade(s)</span></div>
    </div>"""

    # 2) Panorama por dimensão (geral + por função)
    lin_dim = ""
    for d in r["dims"]:
        grupos = " · ".join(f"{curto_func[k]} {_num(d[k])}" for k in FUNCOES)
        lin_dim += (f'<div class="ai-lin"><div>{e(d["dim"])}</div>{_regua(d["media"])}<div class="num">{_num(d["media"])}</div><div>{_selo(d["media"])}</div>'
                    f'<div class="ai-gr">{grupos}</div></div>')
    dimensoes = f"""
    <div class="ai-c" id="ai-dim"><h2>Panorama por dimensão</h2>
      <p class="ai-sub">Média de todas as frases de cada dimensão. Abaixo de cada barra, a média de cada grupo
      (o traço – aparece quando o grupo tem menos de {MINIMO} pessoas).</p>
      {lin_dim}{_eixo()}</div>"""

    # 3) Indicadores da Secretaria, agrupados por dimensão
    lin_ind, dim_atual = "", None
    for i in r["indicadores"]:
        if i["dim"] != dim_atual:
            dim_atual = i["dim"]
            lin_ind += f'<div class="ai-dim">{e(dim_atual)}</div>'
        lin_ind += (f'<div class="ai-lin"><div>{e(i["ind"])} <span style="color:var(--text-muted,#64748b);font-size:12px;">(frases {", ".join(map(str, i["nums"]))})</span></div>'
                    f'{_regua(i["media"])}<div class="num">{_num(i["media"])}</div><div>{_selo(i["media"])}</div></div>')
    indicadores = f"""
    <div class="ai-c longo" id="ai-ind"><h2>Os {len(r["indicadores"])} indicadores da Secretaria</h2>
      <p class="ai-sub">🟢 Ponto forte: 4 ou mais · 🟡 Atenção: de 3 a 3,9 · 🔴 Prioridade: abaixo de 3.</p>
      {lin_ind}{_eixo()}</div>"""

    # 4) Destaques: as 5 frases mais altas e as 5 mais baixas
    com_media = [x for x in r["linhas"] if x["media"] is not None]

    def top(lista):
        return "".join(f'<div class="ai-top"><b style="background:{COR_SIT[_situacao(x["media"])]}">{_num(x["media"])}</b>'
                       f'<div><div>{x["n"]}. {e(x["texto"])}</div><div style="margin-top:6px">{_likert(r["dist"].get(x["n"]))}</div></div></div>'
                       for x in lista)
    melhores = sorted(com_media, key=lambda x: (-x["media"], x["n"]))[:5]
    piores = sorted(com_media, key=lambda x: (x["media"], x["n"]))[:5]
    destaques = f"""
    <div class="ai-2col" id="ai-dest">
      <div class="ai-c"><h2>✅ As 5 frases mais bem avaliadas</h2><p class="ai-sub">O que a equipe reconhece como forte.</p>{top(melhores)}</div>
      <div class="ai-c"><h2>⚠️ As 5 frases com as notas mais baixas</h2><p class="ai-sub">Ponto de partida para o plano de 2027.</p>{top(piores)}</div>
    </div>"""

    # 5) Comparação com 2025
    cmp_html = ""
    for x in [x for x in r["linhas"] if x["n2025"] is not None]:
        a, b = x["n2025"], x["media"]
        if x["dif"] is None:
            delta = '<div class="ai-delta eq">–</div>'
        else:
            cls, seta = ("up", "▲") if x["dif"] > 0 else ("dn", "▼") if x["dif"] < 0 else ("eq", "=")
            delta = f'<div class="ai-delta {cls}">{seta} {_num(abs(x["dif"])) if x["dif"] else ""}</div>'
        barra_2025 = f'<div class="ai-rg fina"><i style="width:{(a - 1) / 4 * 100:.1f}%;background:#94a3b8"></i></div>'
        cmp_html += (f'<div class="ai-cmp"><div>{x["n"]}. {e(x["texto"])}</div><div class="bars">'
                     f'<div><span>2025</span>{barra_2025}<span>{_num(float(a))}</span></div>'
                     f'<div><span>{ANO}</span>{_regua(b, "fina")}<span>{_num(b)}</span></div></div>{delta}</div>')
    comparacao = f"""
    <div class="ai-c" id="ai-2025"><h2>O que mudou desde 2025</h2>
      <p class="ai-sub">Frases que também estavam na avaliação de 2025. Barra cinza: 2025. Barra colorida: {ANO}.</p>{cmp_html}</div>""" if cmp_html else ""

    # 6) Frase a frase: como a equipe distribuiu as notas
    leg = "".join(f'<span><i style="background:{LIKERT[i][0]}"></i>{t}</span>' for i, t in enumerate(LIKERT_NOMES))
    fr_html = ""
    for _, titulo, _, frases in SECOES:
        fr_html += f'<div class="ai-dim" style="margin-top:16px">{e(titulo)}</div>'
        for f in frases:
            c = r["dist"].get(f[0])
            pc = _pct_concorda(c)
            fr_html += (f'<div class="ai-fr"><div>{f[0]}. {e(f[2])}</div>{_likert(c)}'
                        f'<div class="num">{"–" if pc is None else str(pc) + "%"}<small>{"" if c is None else str(sum(c)) + " resp."}</small></div></div>')
    frases = f"""
    <div class="ai-c longo" id="ai-frases"><h2>Frase a frase: como a equipe deu as notas</h2>
      <p class="ai-sub">Cada barra mostra quantas pessoas deram cada nota. À direita, quantos deram 4 ou 5 (concordam)
      e quantas pessoas responderam à frase (quem deixou em branco não entra).</p>
      <div class="ai-leg">{leg}</div>{fr_html}</div>"""

    # 7) Ações de 2026 e melhorias previstas em 2025
    def barras(dados):
        ult = len(dados) - 1
        ordem = sorted(range(ult), key=lambda i: -dados[i][1]) + [ult]
        return "".join(f'<div class="ai-hb{" nenhuma" if i == ult else ""}"><div>{e(dados[i][0])}</div>'
                       f'<div class="tr"><i style="width:{dados[i][2]}%"></i></div><div class="num"><b>{dados[i][1]}</b> ({dados[i][2]}%)</div></div>'
                       for i in ordem)
    acoes = f"""
    <div class="ai-2col" id="ai-acoes">
      <div class="ai-c"><h2>Participação nas ações de 2026</h2><p class="ai-sub">Pessoas que marcaram cada ação (% de todas as respostas).</p>{barras(r["acoes"])}</div>
      <div class="ai-c"><h2>Melhorias de 2025 que a equipe viu acontecer</h2><p class="ai-sub">Pessoas que viram cada melhoria prevista no plano de 2025.</p>{barras(r["plano"])}</div>
    </div>"""

    # 8) Respostas escritas
    ab = "".join(f'<div class="ai-c longo"><h2>{e(t)}<span class="ai-cont">{len(r["abertas"][i])}</span></h2>'
                 + ("".join(f'<p class="ai-q">{e(x)}</p>' for x in r["abertas"][i]) or "<p>Nenhuma resposta.</p>") + "</div>"
                 for i, t in enumerate(ABERTAS))

    # 9) Tabelas com todos os números (as mesmas de antes), recolhidas
    ind = "".join(f'<tr><td>{e(i["dim"])}</td><td>{e(i["ind"])}</td><td class="num">{_num(i["media"])}</td><td>{_selo(i["media"])}</td>'
                  f'<td>{", ".join(map(str, i["nums"]))}</td></tr>' for i in r["indicadores"])
    lin = ""
    for x in r["linhas"]:
        dif = "" if x["dif"] is None else f'{x["dif"]:+.1f}'.replace(".", ",")
        lin += (f'<tr><td class="num">{x["n"]}</td><td>{e(x["texto"])}</td><td class="num">{_num(x["media"])}</td><td class="num">{_num(x["prof"])}</td>'
                f'<td class="num">{_num(x["func"])}</td><td class="num">{"" if x["n2025"] is None else x["n2025"]}</td><td class="num">{dif}</td></tr>')
    tabelas = f"""
    <details class="ai-c no-print" id="ai-tabelas"><summary>📋 Tabelas com todos os números</summary>
      <h2 style="margin-top:14px">Por indicador da Secretaria</h2>
      <table class="ai-t"><thead><tr><th>Dimensão</th><th>Indicador</th><th class="num">Média</th><th>Situação</th><th>Frases</th></tr></thead><tbody>{ind}</tbody></table>
      <h2 style="margin-top:18px">Por frase</h2><p>O traço (–) indica menos de {MINIMO} respostas.</p>
      <table class="ai-t"><thead><tr><th class="num">Nº</th><th>Frase</th><th class="num">Média geral</th><th class="num">Professores</th><th class="num">Funcionários</th>
      <th class="num">2025</th><th class="num">Mudança</th></tr></thead><tbody>{lin}</tbody></table></details>"""

    nav = "".join(f'<a href="#{a}">{t}</a>' for a, t in (
        ("ai-resumo", "Resumo"), ("ai-dim", "Dimensões"), ("ai-ind", "Indicadores"), ("ai-dest", "Destaques"),
        ("ai-2025", "Comparação com 2025"), ("ai-frases", "Frase a frase"), ("ai-acoes", "Ações e melhorias"),
        ("ai-escritas", "Respostas escritas"), ("ai-tabelas", "Tabelas")) if a != "ai-2025" or comparacao)
    return (f'<nav class="ai-nav no-print" aria-label="Partes da análise">{nav}</nav>'
            + resumo + dimensoes + indicadores + destaques + comparacao + frases + acoes
            + f'<div id="ai-escritas">{ab}</div>' + tabelas)


@router.get("/avaliacao-institucional", response_class=HTMLResponse)
def ai_painel(request: Request, msg: str = ""):
    if not _eh_gestao(_ctx["get_prof"](request)):
        return RedirectResponse("/", status_code=303)
    conn = _ctx["get_db"]()
    av = _avaliacao(conn)
    total = conn.execute("SELECT COUNT(*) AS n FROM ai_resposta WHERE ano = ?", (ANO,)).fetchone()["n"]
    res = _resultados(conn) if not av["aberta"] and total else None
    conn.close()
    host = request.headers.get("host") or request.url.netloc
    esquema = request.headers.get("x-forwarded-proto", request.url.scheme).split(",")[0].strip()
    if not re.match(r"(localhost|127\.0\.0\.1)(:|$)", host):
        esquema = "https"
    link = f"{esquema}://{host}{CAMINHO_PUBLICO}/{av['codigo']}"
    avisos = {"aberta": "Avaliação aberta. Já pode enviar o link.", "encerrada": "Avaliação encerrada. Os resultados estão abaixo.",
              "apagada": "Todas as respostas foram apagadas.", "palavra": "Nada foi apagado: a palavra APAGAR não foi digitada."}
    aviso = f'<div class="ai-c" role="status"><strong>{avisos[msg]}</strong></div>' if msg in avisos else ""
    if av["aberta"]:
        acao = f"""<p>Situação: <strong>aberta</strong>. Respostas recebidas: <strong>{total}</strong>.</p>
        <label for="ai-link">Link para enviar à equipe</label><input class="ai-l" id="ai-link" readonly value="{html.escape(link)}" onclick="this.select()">
        {_qr(link)}
        <p>Os resultados aparecem depois de encerrar, para proteger o anonimato.</p>
        <form method="post" action="/avaliacao-institucional/encerrar"><button class="ai-b v">Encerrar e ver resultados</button></form>"""
    else:
        acao = f"""<p>Situação: <strong>fechada</strong>. Respostas recebidas: <strong>{total}</strong>.</p>
        <form method="post" action="/avaliacao-institucional/abrir"><button class="ai-b">{"Reabrir" if total else "Abrir"} avaliação</button></form>"""
    from datetime import datetime
    so_impressao = (f'<p class="ai-so-imp">E.M. Walmir de Freitas Monteiro · Resultados com {total} respostas · '
                    f'relatório impresso em {datetime.now().strftime("%d/%m/%Y")}</p>')
    corpo = f'{CSS_PAINEL}<h1>Avaliação Institucional {ANO}</h1>{so_impressao}{aviso}<div class="ai-c no-print">{acao}</div>'
    if res:
        if total >= MINIMO:
            corpo += ('<p class="no-print" style="display:flex;flex-wrap:wrap;gap:8px;">'
                      '<a class="ai-b" href="/avaliacao-institucional/exportar">📥 Baixar resultados em Excel</a>'
                      '<button type="button" class="ai-b s" onclick="window.print()">🖨️ Imprimir ou salvar em PDF</button></p>')
        # "Apagar" fica recolhido e com aviso reforçado, para não ser usado por engano depois da coleta real (22/12/2026).
        corpo += _html_resultados(res) + f"""
        <details class="ai-c no-print"><summary style="color:#b42318;">⚠️ Apagar todas as respostas (só para limpar testes)</summary>
        <p style="margin-top:12px;"><strong>Atenção:</strong> as {total} respostas gravadas serão apagadas para sempre, e não dá para desfazer.
        Se esta já é a coleta de verdade, <strong>não use este botão</strong>. Se precisar, baixe o Excel antes.</p>
        <form method="post" action="/avaliacao-institucional/apagar"><label for="ai-ap">Digite APAGAR para confirmar</label>
        <input class="ai-l" id="ai-ap" name="palavra" autocomplete="off"><button class="ai-b v">Apagar respostas</button></form></details>"""
    return HTMLResponse(_ctx["render_page"]("Avaliação Institucional", corpo, active="avaliacao-institucional"))


def _mudar_situacao(request: Request, aberta: int):
    if not _eh_gestao(_ctx["get_prof"](request)):
        return RedirectResponse("/", status_code=303)
    conn = _ctx["get_db"]()
    conn.execute("UPDATE ai_avaliacao SET aberta = ? WHERE ano = ?", (aberta, ANO))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/avaliacao-institucional?msg={'aberta' if aberta else 'encerrada'}", status_code=303)


@router.post("/avaliacao-institucional/abrir")
def ai_abrir(request: Request):
    return _mudar_situacao(request, 1)


@router.post("/avaliacao-institucional/encerrar")
def ai_encerrar(request: Request):
    return _mudar_situacao(request, 0)


@router.post("/avaliacao-institucional/apagar")
async def ai_apagar(request: Request):
    if not _eh_gestao(_ctx["get_prof"](request)):
        return RedirectResponse("/", status_code=303)
    form = await request.form()
    if str(form.get("palavra") or "").strip() != "APAGAR":
        return RedirectResponse("/avaliacao-institucional?msg=palavra", status_code=303)
    conn = _ctx["get_db"]()
    apagou = not _avaliacao(conn)["aberta"]
    if apagou:
        conn.execute("DELETE FROM ai_resposta WHERE ano = ?", (ANO,))
        conn.execute("DELETE FROM ai_aberta WHERE ano = ?", (ANO,))
        conn.commit()
    conn.close()
    return RedirectResponse("/avaliacao-institucional" + ("?msg=apagada" if apagou else ""), status_code=303)


@router.get("/avaliacao-institucional/exportar")
def ai_exportar(request: Request):
    if not _eh_gestao(_ctx["get_prof"](request)):
        return RedirectResponse("/", status_code=303)
    conn = _ctx["get_db"]()
    av = _avaliacao(conn)
    r = _resultados(conn)
    conn.close()
    if av["aberta"] or r["total"] < MINIMO:
        return RedirectResponse("/avaliacao-institucional", status_code=303)
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    wb = Workbook()

    def aba(nome, cab, linhas, larguras):
        ws = wb.create_sheet(nome)
        for i, linha in enumerate([cab] + linhas, 1):
            for j, v in enumerate(linha, 1):
                c = ws.cell(row=i, column=j)
                if isinstance(v, str):
                    c.value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", v)
                    c.data_type = "s"  # texto que começa com "=" não vira fórmula
                else:
                    c.value = v
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.font = Font(bold=i == 1)
        for j, w in enumerate(larguras):
            ws.column_dimensions["ABCDEFGHIJ"[j]].width = w
        ws.freeze_panes = "A2"

    wb.remove(wb.active)
    vazio = "Menos de 5 respostas"
    aba("Por indicador", ["Dimensão", "Indicador", "Média", "Situação", "Frases"],
        [[i["dim"], i["ind"], i["media"], _situacao(i["media"]), ", ".join(map(str, i["nums"]))] for i in r["indicadores"]], [26, 42, 10, 22, 18])
    aba("Por frase", ["Nº", "Parte", "Indicador", "Frase", "Média geral", "Professores", "Funcionários", "Nota de 2025", "Mudança"],
        [[x["n"], x["sec"], x["ind"], x["texto"]] + [vazio if x[k] is None else x[k] for k in ("media", "prof", "func")] + [x["n2025"], x["dif"]]
         for x in r["linhas"]], [6, 26, 32, 70, 14, 14, 14, 13, 11])
    aba("Ações e melhorias", ["Pergunta", "Opção", "Pessoas", "% das respostas"],
        [["Ações de 2026", *a] for a in r["acoes"]] + [["Melhorias previstas em 2025", *a] for a in r["plano"]], [30, 65, 10, 16])
    aba("Respostas escritas", ["Pergunta", "Resposta"], [[ABERTAS[i], t] for i, ts in enumerate(r["abertas"]) for t in ts], [45, 100])
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="avaliacao_institucional_{ANO}.xlsx"'})
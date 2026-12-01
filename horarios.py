"""
Módulo de Horários Escolares — Sistema Pedagógico do Walmir
===========================================================

Fase 1, primeira entrega (01/11/2026): COLETA DE DISPONIBILIDADE dos professores,
substituindo o Google Forms "Disponibilidade de horário".

Este arquivo fica SEPARADO do main.py de propósito (decisão de Felipe, 01/11/2026):
assim o código do horário não aumenta o main.py, que já passa de 28 mil linhas.
O main.py só precisa de uma linha no final para ligar este módulo:

    horarios.registrar(app, get_db=get_db, render_page=render_page,
                       get_current_professor=get_current_professor)

O que tem aqui:
  - Tabelas próprias, todas com prefixo horario_ (criadas sozinhas ao iniciar).
  - /horarios/disponibilidade ............ formulário do professor (com as diretrizes
                                            da escola conferidas na hora).
  - /horarios/disponibilidade/painel ..... painel da gestão: quem respondeu, quem está
                                            pendente, disponibilidade por turno, editar,
                                            excluir, dispensar, período da coleta.
  - /horarios/disponibilidade/exportar ... planilha Excel no mesmo formato do Forms.
  - /horarios/configuracao ............... (2ª entrega) tempos, componentes e matriz,
                                            turmas e turnos, quem dá cada aula, professor
                                            de Educação Digital por turno e relatório de
                                            viabilidade (confere se a conta fecha).
  - /horarios/geracao .................... (Fase 2) gerador automático com OR-Tools, versões,
                                            visualização por turma/professor/Laboratório,
                                            impressão e Excel. Requer: pip install ortools

Lições do sistema aplicadas aqui (ver histórico do main.py):
  - Gravação sempre com INSERT ... ON CONFLICT DO UPDATE (nunca "buscar-ou-inserir").
  - Nenhuma função de "mesclar" rodando a cada reinício.
  - Exclusões feitas explicitamente no código (o SQLite desta app não faz CASCADE).
  - Rotas específicas declaradas antes das genéricas.
"""

from __future__ import annotations

import html
import time as _time
from datetime import datetime, date, timedelta, timezone
from io import BytesIO
from typing import Optional

from fastapi import APIRouter, Request
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse

router = APIRouter()

# Funções emprestadas do main.py (preenchidas em registrar()). Assim este arquivo não
# precisa importar o main.py — evita importação circular.
_ctx: dict = {}


def registrar(app, get_db, render_page, get_current_professor):
    """Chamada uma única vez, no final do main.py."""
    _ctx["get_db"] = get_db
    _ctx["render_page"] = render_page
    _ctx["get_prof"] = get_current_professor
    _criar_tabelas()
    _marcar_geracoes_interrompidas()
    app.include_router(router)


# ==========================================
#  CONSTANTES
# ==========================================

# Brasil não tem mais horário de verão (desde 2019): UTC-3 fixo é seguro e não depende
# do fuso configurado na VM (que costuma ser UTC).
FUSO_BR = timezone(timedelta(hours=-3))

DIAS = [("seg", "Segunda"), ("ter", "Terça"), ("qua", "Quarta"), ("qui", "Quinta"), ("sex", "Sexta")]
TURNOS = [("m", "Manhã"), ("t", "Tarde")]
# Uma coluna por turno no banco: seg_m, ter_m, ..., sex_t (10 colunas). Fica fácil para
# o gerador de horário consultar depois ("quem está disponível quinta à tarde?").
CAMPOS_TURNO = [f"{d}_{t}" for t, _ in TURNOS for d, _ in DIAS]

SITUACOES = ["Matrícula", "REDA", "Dupla Regência"]
# Mesma lista do Google Forms de 2026 + Educação Digital (os professores de ED também
# precisam informar disponibilidade, e o Forms antigo não tinha essa opção).
DISCIPLINAS = ["Português", "Matemática", "História", "Ciências", "Geografia",
               "Arte", "Educação Física", "Inglês", "Educação Digital"]

TURNOS_MINIMOS = 5        # diretriz 4: só a matrícula = 5 turnos
TURNOS_MAX_DUPLA = 8      # diretriz 5: com dupla regência, até 8 turnos
TEMPOS_DUPLA_MAX = 12     # até 12 aulas de dupla regência

# Disponibilidade por BLOCO (01/11/2026): cada turno tem 3 blocos geminados; o professor marca
# cada bloco como Matrícula (M) ou Dupla regência (D). Resolve quem entra mais tarde/sai mais cedo.
CELULAS = [(d, k, b) for d, _ in DIAS for k, _ in TURNOS for b in (1, 2, 3)]   # 30 blocos na semana
BLOCOS_MIN_MATRICULA = TURNOS_MINIMOS * 3     # diretriz 4 em blocos: 15
BLOCOS_MAX_DUPLA = TURNOS_MAX_DUPLA * 3       # diretriz 5 em blocos: 24
DUPLA_BLOCOS_MAX = TEMPOS_DUPLA_MAX // 2      # 1 bloco = 2 aulas … 6 blocos = 12 aulas
MATRICULA_BLOCOS = 6                          # a matrícula = 6 blocos (12 aulas) por semana

# Coleta criada automaticamente na primeira vez que o módulo roda (só se ainda não
# existir nenhuma coleta). Datas combinadas com Felipe em 01/11/2026.
COLETA_INICIAL = {"ano_letivo": 2027, "data_inicio": "2026-11-03", "data_fim": "2026-11-15"}


# ==========================================
#  BANCO DE DADOS
# ==========================================

def _db():
    return _ctx["get_db"]()


def _criar_tabelas():
    colunas_turno = ",\n            ".join(f"{c} INTEGER NOT NULL DEFAULT 0" for c in CAMPOS_TURNO)
    conn = _db()
    conn.executescript(f"""
        CREATE TABLE IF NOT EXISTS horario_coletas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL UNIQUE,
            data_inicio TEXT NOT NULL,
            data_fim TEXT NOT NULL,
            encerrada INTEGER NOT NULL DEFAULT 0,
            criada_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS horario_disponibilidade (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            coleta_id INTEGER NOT NULL,
            professor_id INTEGER NOT NULL,
            situacao TEXT NOT NULL,
            disciplina TEXT NOT NULL,
            dupla_interesse INTEGER NOT NULL DEFAULT 0,
            dupla_tempos INTEGER NOT NULL DEFAULT 0,
            {colunas_turno},
            observacoes TEXT,
            blocos TEXT,
            criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            atualizado_por INTEGER,
            UNIQUE(coleta_id, professor_id)
        );
        -- Cópia de segurança da resposta ORIGINAL do professor (12/11/2026): é gravada só
        -- quando o PRÓPRIO professor envia o formulário (ou quando vem da importação do
        -- Forms). Quando a gestão ajusta a disponibilidade, esta cópia NÃO muda — dá para
        -- comparar e restaurar a original a qualquer momento.
        CREATE TABLE IF NOT EXISTS horario_disponibilidade_original (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            coleta_id INTEGER NOT NULL,
            professor_id INTEGER NOT NULL,
            dados TEXT NOT NULL,
            origem TEXT,
            salvo_em TEXT,
            UNIQUE(coleta_id, professor_id)
        );
        -- Professores incluídos MANUALMENTE pela gestão na coleta (quem não é "docente
        -- ativo" no sistema: professor novo sem conta, gestor que também dá aula etc.).
        CREATE TABLE IF NOT EXISTS horario_coleta_inclusoes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            coleta_id INTEGER NOT NULL,
            professor_id INTEGER NOT NULL,
            criado_por INTEGER,
            criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(coleta_id, professor_id)
        );
        CREATE TABLE IF NOT EXISTS horario_coleta_dispensas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            coleta_id INTEGER NOT NULL,
            professor_id INTEGER NOT NULL,
            criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(coleta_id, professor_id)
        );

        -- ===== Configuração do horário (Fase 1, 2ª entrega) — tudo por ano letivo =====
        -- Os 3 blocos geminados de cada turno (1º-2º, 3º-4º, 5º-6º tempos) e seus horários
        -- de relógio (só para impressão; o gerador trabalha com bloco 1, 2 e 3).
        CREATE TABLE IF NOT EXISTS horario_blocos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL,
            turno TEXT NOT NULL,
            bloco INTEGER NOT NULL,
            inicio TEXT,
            fim TEXT,
            UNIQUE(ano_letivo, turno, bloco)
        );
        -- Componentes do horário e a matriz curricular (tempos por semana). O horário usa
        -- componentes que o boletim não usa (Produção de Texto, Álgebra, Geometria), por
        -- isso cada um aponta para a disciplina do boletim e para a disciplina da coleta.
        CREATE TABLE IF NOT EXISTS horario_componentes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL,
            nome TEXT NOT NULL,
            tempos_semana INTEGER NOT NULL DEFAULT 2,
            disciplina_boletim TEXT,
            area_coleta TEXT,
            ed_anos TEXT NOT NULL DEFAULT '',
            ordem INTEGER NOT NULL DEFAULT 0,
            UNIQUE(ano_letivo, nome)
        );
        CREATE TABLE IF NOT EXISTS horario_turmas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL,
            nome TEXT NOT NULL,
            ano_escolaridade INTEGER NOT NULL,
            turno TEXT NOT NULL,
            UNIQUE(ano_letivo, nome)
        );
        -- Quem dá cada componente em cada turma.
        CREATE TABLE IF NOT EXISTS horario_atribuicoes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            turma_id INTEGER NOT NULL,
            componente_id INTEGER NOT NULL,
            professor_id INTEGER NOT NULL,
            atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(turma_id, componente_id)
        );
        -- Um professor de Educação Digital por turno.
        CREATE TABLE IF NOT EXISTS horario_ed_professores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL,
            turno TEXT NOT NULL,
            professor_id INTEGER NOT NULL,
            UNIQUE(ano_letivo, turno)
        );
        -- Cada horário gerado vira uma VERSÃO; as aulas guardam também os nomes (fotografia do
        -- momento da geração), para a versão continuar legível se algo mudar depois.
        CREATE TABLE IF NOT EXISTS horario_versoes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL,
            criada_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            criada_por INTEGER,
            status TEXT NOT NULL DEFAULT 'gerando',
            modo TEXT,
            resultado TEXT,
            limite_segundos INTEGER,
            tempo REAL,
            indicadores TEXT,
            pares_ed TEXT,
            fora TEXT,
            ed_anos TEXT,
            mensagem TEXT,
            sugestoes TEXT,
            turno TEXT,
            base_versao_id INTEGER,
            publicada INTEGER NOT NULL DEFAULT 0
        );
        -- Horário final do ano: qual versão vale para a manhã e qual vale para a tarde.
        CREATE TABLE IF NOT EXISTS horario_final (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL UNIQUE,
            versao_m INTEGER,
            versao_t INTEGER,
            atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS horario_aulas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            versao_id INTEGER NOT NULL,
            turma_id INTEGER,
            componente_id INTEGER,
            professor_id INTEGER,
            turno TEXT NOT NULL,
            dia INTEGER NOT NULL,
            bloco INTEGER NOT NULL,
            turma_nome TEXT,
            componente_nome TEXT,
            professor_nome TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_horario_aulas_versao ON horario_aulas(versao_id);
        -- Opções gerais do horário por ano (ex.: se o planejamento ocupa blocos no horário).
        CREATE TABLE IF NOT EXISTS horario_parametros (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ano_letivo INTEGER NOT NULL,
            chave TEXT NOT NULL,
            valor TEXT,
            UNIQUE(ano_letivo, chave)
        );
    """)
    # Colunas acrescentadas depois da primeira versão das tabelas (só adiciona se faltar).
    colunas_disp = {r["name"] for r in conn.execute("PRAGMA table_info(horario_disponibilidade)").fetchall()}
    if "blocos" not in colunas_disp:
        conn.execute("ALTER TABLE horario_disponibilidade ADD COLUMN blocos TEXT")
    colunas_versoes = {r["name"] for r in conn.execute("PRAGMA table_info(horario_versoes)").fetchall()}
    if "sugestoes" not in colunas_versoes:
        conn.execute("ALTER TABLE horario_versoes ADD COLUMN sugestoes TEXT")
    if "turno" not in colunas_versoes:
        conn.execute("ALTER TABLE horario_versoes ADD COLUMN turno TEXT")
    if "base_versao_id" not in colunas_versoes:
        conn.execute("ALTER TABLE horario_versoes ADD COLUMN base_versao_id INTEGER")
    # Nome dado pela gestão e proteção contra exclusão (Felipe, 01/12/2026): versão concluída
    # fica protegida até uma versão mais nova ser marcada como melhor que ela.
    if "nome" not in colunas_versoes:
        conn.execute("ALTER TABLE horario_versoes ADD COLUMN nome TEXT")
    if "protegida" not in colunas_versoes:
        conn.execute("ALTER TABLE horario_versoes ADD COLUMN protegida INTEGER NOT NULL DEFAULT 0")
    if "substituida_por" not in colunas_versoes:
        conn.execute("ALTER TABLE horario_versoes ADD COLUMN substituida_por INTEGER")
    if "substituida_em" not in colunas_versoes:
        conn.execute("ALTER TABLE horario_versoes ADD COLUMN substituida_em TIMESTAMP")
    # Cópia original das respostas que já existiam antes desta função (12/11/2026): guarda
    # agora as que foram salvas pelo PRÓPRIO professor. As que a gestão já tinha alterado
    # antes desta atualização não têm como recuperar a versão anterior.
    sem_original = conn.execute("""
        SELECT hd.* FROM horario_disponibilidade hd
        LEFT JOIN horario_disponibilidade_original o ON o.coleta_id = hd.coleta_id AND o.professor_id = hd.professor_id
        WHERE o.id IS NULL AND (hd.atualizado_por IS NULL OR hd.atualizado_por = hd.professor_id)""").fetchall()
    for r in sem_original:
        _guardar_original(conn, r, "professor")
    # Primeira coleta (2027): só cria se a tabela estiver vazia. INSERT OR IGNORE garante
    # que dois processos iniciando juntos não criem duas.
    total = conn.execute("SELECT COUNT(*) AS c FROM horario_coletas").fetchone()["c"]
    if total == 0:
        conn.execute(
            "INSERT OR IGNORE INTO horario_coletas (ano_letivo, data_inicio, data_fim) VALUES (?, ?, ?)",
            (COLETA_INICIAL["ano_letivo"], COLETA_INICIAL["data_inicio"], COLETA_INICIAL["data_fim"]),
        )
    conn.commit()
    conn.close()


# ==========================================
#  AUXILIARES
# ==========================================

def _e(texto) -> str:
    """Escapa texto digitado por usuário antes de colocar no HTML."""
    return html.escape("" if texto is None else str(texto))


def _hoje() -> date:
    return datetime.now(FUSO_BR).date()


def _data_br(iso: Optional[str]) -> str:
    try:
        return datetime.strptime(str(iso)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except (ValueError, TypeError):
        return "—"


def _data_br_curta(iso: Optional[str]) -> str:
    try:
        return datetime.strptime(str(iso)[:10], "%Y-%m-%d").strftime("%d/%m")
    except (ValueError, TypeError):
        return "—"


def _ts_br(ts: Optional[str]) -> str:
    """CURRENT_TIMESTAMP do SQLite vem em UTC; mostra no horário de Brasília."""
    if not ts:
        return "—"
    try:
        dt = datetime.strptime(str(ts)[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc)
        return dt.astimezone(FUSO_BR).strftime("%d/%m/%Y %H:%M")
    except ValueError:
        return str(ts)


def _eh_gestao(prof: Optional[dict]) -> bool:
    return bool(prof and (prof.get("is_admin") or prof.get("is_gestor") or prof.get("papel") == "gestao"))


def _pode_responder(prof: Optional[dict]) -> bool:
    # Apoio Educacional e Orientação Educacional não dão aula (e o middleware do main.py
    # já os redireciona); todo o resto pode responder.
    if not prof:
        return False
    if _eh_gestao(prof):
        return True
    return prof.get("papel") not in ("apoio", "orientacao")


def _status_coleta(coleta) -> str:
    """'agendada' (ainda não começou), 'aberta' ou 'encerrada'."""
    if coleta is None:
        return "inexistente"
    if coleta["encerrada"]:
        return "encerrada"
    hoje = _hoje()
    try:
        inicio = datetime.strptime(coleta["data_inicio"], "%Y-%m-%d").date()
        fim = datetime.strptime(coleta["data_fim"], "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return "encerrada"
    if hoje < inicio:
        return "agendada"
    if hoje > fim:
        return "encerrada"
    return "aberta"


def _coleta_atual(conn):
    """A coleta mais recente (maior ano letivo)."""
    return conn.execute("SELECT * FROM horario_coletas ORDER BY ano_letivo DESC LIMIT 1").fetchone()


def _coleta_por_id(conn, coleta_id) -> Optional[dict]:
    try:
        cid = int(coleta_id)
    except (TypeError, ValueError):
        return None
    return conn.execute("SELECT * FROM horario_coletas WHERE id = ?", (cid,)).fetchone()


def _blocos_de(resp) -> dict:
    """Disponibilidade por BLOCO: {(dia, turno, bloco): 0 vazio | 1 matrícula | 2 dupla regência}.
    Respostas antigas (marcadas por turno) viram o turno inteiro de matrícula."""
    if not resp:
        return {c: 0 for c in CELULAS}
    r = dict(resp)
    cod = r.get("blocos") or ""
    if len(cod) == len(CELULAS):
        return {c: (int(ch) if ch in "012" else 0) for c, ch in zip(CELULAS, cod)}
    return {(d, k, b): (1 if r.get(f"{d}_{k}") else 0) for (d, k, b) in CELULAS}


def _codigo_blocos(estado: dict) -> str:
    return "".join(str(int(estado.get(c, 0) or 0)) for c in CELULAS)


def _turnos_marcados(resp) -> list:
    e = _blocos_de(resp)
    return [f"{d}_{k}" for k, _ in TURNOS for d, _ in DIAS if any(e[(d, k, b)] for b in (1, 2, 3))]


def _dias_do_turno(resp, turno: str) -> list:
    """Dias do turno com algum bloco marcado; quando é parcial, diz quais blocos (ex.: 'Quinta (1º, 2º)')."""
    e = _blocos_de(resp)
    saida = []
    for d, nome in DIAS:
        bs = [b for b in (1, 2, 3) if e[(d, turno, b)]]
        if bs:
            saida.append(nome if len(bs) == 3 else f'{nome} ({", ".join(f"{b}º" for b in bs)})')
    return saida


def _contar_blocos(resp) -> tuple:
    e = _blocos_de(resp)
    return sum(1 for v in e.values() if v == 1), sum(1 for v in e.values() if v == 2)


def _avaliar_diretrizes(dados: dict) -> list:
    """Confere as diretrizes da escola (texto do Forms), agora contadas em BLOCOS
    (1 turno = 3 blocos), e devolve a lista de avisos. Não bloqueia sozinho."""
    e = _blocos_de(dados)
    marcados = [c for c, v in e.items() if v]
    n_mat = sum(1 for v in e.values() if v == 1)
    avisos = []
    if marcados and not any(c[0] in ("seg", "sex") for c in marcados):
        avisos.append("Nenhum bloco na segunda ou na sexta-feira (diretriz 1: é obrigatório ter ao menos um).")
    if marcados and not any(c[0] in ("ter", "qua", "qui") for c in marcados):
        avisos.append("Nenhum bloco na terça, quarta ou quinta-feira (diretriz 2: o planejamento é cumprido nesses dias).")
    if marcados and n_mat < BLOCOS_MIN_MATRICULA:
        avisos.append(f"Apenas {n_mat} bloco(s) de matrícula — a diretriz 4 pede {BLOCOS_MIN_MATRICULA} blocos (5 turnos).")
    if dados.get("dupla_interesse") and len(marcados) > BLOCOS_MAX_DUPLA:
        avisos.append(f"{len(marcados)} blocos marcados — com dupla regência, a diretriz 5 pede até {BLOCOS_MAX_DUPLA} blocos (8 turnos).")
    return avisos


def _ler_formulario(form) -> dict:
    dados = {
        "situacao": (form.get("situacao") or "").strip(),
        "disciplina": (form.get("disciplina") or "").strip(),
        "dupla_interesse": 1 if form.get("dupla_interesse") == "sim" else 0,
        "observacoes": (form.get("observacoes") or "").strip(),
        "_dupla_resposta": form.get("dupla_interesse") or "",
    }
    try:
        dupla_blocos = int(form.get("dupla_blocos") or 0)
    except ValueError:
        dupla_blocos = -1
    if not dados["dupla_interesse"]:
        dupla_blocos = 0
    dados["dupla_tempos"] = dupla_blocos * 2 if dupla_blocos > 0 else (0 if dupla_blocos == 0 else -1)
    estado = {}
    for (d, k, b) in CELULAS:
        v = str(form.get(f"b_{d}_{k}{b}") or "0")
        v = int(v) if v in ("0", "1", "2") else 0
        if v == 2 and not dados["dupla_interesse"]:
            v = 1          # sem dupla regência, bloco "dupla" vira matrícula (não perde a marcação)
        estado[(d, k, b)] = v
    dados["blocos"] = _codigo_blocos(estado)
    for k, _ in TURNOS:
        for d, _ in DIAS:
            dados[f"{d}_{k}"] = 1 if any(estado[(d, k, b)] for b in (1, 2, 3)) else 0
    return dados


def _validar(dados: dict, exigir_justificativa: bool) -> list:
    """Erros que impedem salvar. Quando a disponibilidade foge das diretrizes, o
    professor precisa explicar o motivo em Observações (a gestão pode salvar sem isso)."""
    erros = []
    if dados["situacao"] not in SITUACOES:
        erros.append("Escolha a situação funcional.")
    if dados["disciplina"] not in DISCIPLINAS:
        erros.append("Escolha a disciplina.")
    n_mat, n_dup = _contar_blocos(dados)
    pedidos = (dados.get("dupla_tempos") or 0) // 2
    if dados["_dupla_resposta"] not in ("sim", "nao"):
        erros.append("Responda se tem interesse em dupla regência.")
    elif dados["dupla_interesse"] and not (1 <= pedidos <= DUPLA_BLOCOS_MAX):
        erros.append("Você marcou interesse em dupla regência: escolha quantos blocos (de 1 bloco = 2 aulas até 6 blocos = 12 aulas).")
    elif dados["dupla_interesse"] and exigir_justificativa and n_dup < pedidos:
        erros.append(f"Você pediu {pedidos} bloco(s) de dupla regência: marque no quadro pelo menos {pedidos} bloco(s) como Dupla "
                     f"(roxo) — hoje há {n_dup}.")
    if not (n_mat + n_dup):
        erros.append("Marque pelo menos um bloco no quadro de disponibilidade.")
    elif exigir_justificativa and _avaliar_diretrizes(dados) and not dados["observacoes"]:
        erros.append("Sua disponibilidade não segue todas as diretrizes (veja os avisos em laranja). "
                     "Para enviar assim, explique o motivo em Observações gerais.")
    return erros


COLUNAS_ORIGINAL = ["situacao", "disciplina", "dupla_interesse", "dupla_tempos"] + CAMPOS_TURNO + ["blocos", "observacoes", "atualizado_em"]
ORIGEM_ORIGINAL = {"professor": "enviada pelo professor", "forms": "importada do Google Forms"}


def _guardar_original(conn, row, origem: str = "professor"):
    """Grava/atualiza a cópia ORIGINAL (a resposta do próprio professor)."""
    import json as _js
    r = dict(row)
    dados = {c: r.get(c) for c in COLUNAS_ORIGINAL}
    conn.execute("""INSERT INTO horario_disponibilidade_original (coleta_id, professor_id, dados, origem, salvo_em)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(coleta_id, professor_id) DO UPDATE SET dados = excluded.dados, origem = excluded.origem,
                        salvo_em = excluded.salvo_em""",
                 (r["coleta_id"], r["professor_id"], _js.dumps(dados, ensure_ascii=False), origem,
                  r.get("atualizado_em") or datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")))


def _originais(conn, coleta_id: int) -> dict:
    """{professor_id: dict com as colunas da resposta original + '_origem' e '_salvo_em'}."""
    import json as _js
    saida = {}
    for o in conn.execute("SELECT * FROM horario_disponibilidade_original WHERE coleta_id = ?", (coleta_id,)).fetchall():
        try:
            d = _js.loads(o["dados"])
        except (ValueError, TypeError):
            continue
        d["_origem"], d["_salvo_em"] = o["origem"], o["salvo_em"]
        saida[o["professor_id"]] = d
    return saida


def _difere_da_original(resp, orig) -> bool:
    """A disponibilidade atual (usada pelo gerador) é diferente da original do professor?"""
    if not orig:
        return False
    if not resp:
        return True
    r = dict(resp)
    if _blocos_de(r) != _blocos_de(orig):
        return True
    for c in ("situacao", "disciplina", "dupla_interesse", "dupla_tempos"):
        if (r.get(c) or 0) != (orig.get(c) or 0):
            return True
    return (r.get("observacoes") or "").strip() != (orig.get("observacoes") or "").strip()


def _salvar(conn, coleta_id: int, professor_id: int, dados: dict, atualizado_por: int,
            original: Optional[bool] = None, origem: str = "professor"):
    """Grava (ou atualiza) a resposta. A disponibilidade por bloco fica na coluna 'blocos'; as
    colunas por turno são recalculadas a partir dela (um turno conta se tiver algum bloco).
    original: grava também a cópia ORIGINAL. Padrão: só quando quem salva é o próprio
    professor (a gestão ajustando NÃO mexe na original)."""
    dados = dict(dados)
    estado = _blocos_de(dados)
    dados["blocos"] = _codigo_blocos(estado)
    for k, _ in TURNOS:
        for d, _ in DIAS:
            dados[f"{d}_{k}"] = 1 if any(estado[(d, k, b)] for b in (1, 2, 3)) else 0
    colunas = ["situacao", "disciplina", "dupla_interesse", "dupla_tempos"] + CAMPOS_TURNO + ["blocos", "observacoes"]
    valores = [dados.get(c) for c in colunas]
    lista_cols = ", ".join(colunas)
    marcadores = ", ".join("?" for _ in colunas)
    atualiza = ", ".join(f"{c} = excluded.{c}" for c in colunas)
    conn.execute(
        f"""INSERT INTO horario_disponibilidade (coleta_id, professor_id, {lista_cols}, atualizado_por)
            VALUES (?, ?, {marcadores}, ?)
            ON CONFLICT(coleta_id, professor_id) DO UPDATE SET
                {atualiza}, atualizado_por = excluded.atualizado_por, atualizado_em = CURRENT_TIMESTAMP""",
        [coleta_id, professor_id] + valores + [atualizado_por],
    )
    if original is None:
        original = (atualizado_por == professor_id)
    if original:
        row = conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ? AND professor_id = ?",
                           (coleta_id, professor_id)).fetchone()
        if row:
            _guardar_original(conn, row, origem)


def _pagina(request: Request, titulo: str, conteudo: str, ativo: str) -> HTMLResponse:
    return HTMLResponse(_ctx["render_page"](titulo, conteudo, active=ativo))


def _acesso_negado(request: Request, mensagem: str) -> HTMLResponse:
    conteudo = f"""
        <div class="page-header"><h1>🔒 Acesso restrito</h1></div>
        <div style="background:var(--red-bg); color:var(--red); border:1px solid var(--red); padding:16px; border-radius:6px;">{mensagem}</div>
    """
    return HTMLResponse(_ctx["render_page"]("Acesso restrito", conteudo), status_code=403)


def _horas_padrao(ano: int) -> dict:
    """Horário de início de cada bloco (da configuração do ano, ou o padrão da escola)."""
    try:
        conn = _db()
        horas = {(r["turno"], r["bloco"]): (r["inicio"] or "") for r in
                 conn.execute("SELECT turno, bloco, inicio FROM horario_blocos WHERE ano_letivo = ?", (ano,)).fetchall()}
        conn.close()
    except Exception:
        horas = {}
    return {chave: (horas.get(chave) or BLOCOS_PADRAO[chave]) for chave in BLOCOS_PADRAO}


# ==========================================
#  PEDAÇOS DE TELA REAPROVEITADOS
# ==========================================

def _diretrizes_html(coleta) -> str:
    return f"""
    <div class="card" style="padding:14px 16px; margin-bottom:16px; border-left:4px solid var(--purple, #7c3aed);">
        <div style="font-weight:700; margin-bottom:6px;">📌 Diretrizes para a disponibilidade de horário {coleta["ano_letivo"]}</div>
        <ol style="margin:0; padding-left:20px; font-size:13px; line-height:1.6;">
            <li>É obrigatório fornecer blocos disponíveis na <strong>segunda ou sexta-feira</strong>.</li>
            <li>O planejamento será cumprido obrigatoriamente <strong>terça, quarta ou quinta-feira</strong>.</li>
            <li>Preferencialmente disponibilizar o <strong>turno inteiro</strong> (os 3 blocos). Se você entra mais tarde ou sai mais cedo, marque só os blocos possíveis e explique nas observações gerais.</li>
            <li>Todos os docentes deverão disponibilizar, em caso de somente a matrícula, <strong>5 turnos </strong> de trabalho.</li>
            <li>Caso tenha interesse em dupla regência, disponibilizar <strong>até 8 turnos (24 blocos)</strong>, marcando em <span style="color:#7c3aed; font-weight:700;">roxo</span> onde deseja a dupla.</li>
            <li><strong>Atenção:</strong> no próximo ano haverá realocação de turmas, com maior número de estudantes no <strong>turno da tarde</strong> — ajustes na disponibilidade deverão ser realizados.</li>
        </ol>
    </div>"""


def _mini_quadro(resp) -> str:
    """Quadrinho 2×5 (manhã/tarde × dias) para listas: ✓ = turno inteiro, número = blocos (turno parcial);
    verde = matrícula, roxo = tem dupla regência."""
    e = _blocos_de(resp)
    cab = "".join(f'<th style="padding:1px 4px; font-weight:600; font-size:10px; color:var(--text-muted);">{nome[:3]}</th>' for _, nome in DIAS)
    linhas = ""
    for t, nome_t in TURNOS:
        celulas = ""
        for d, _ in DIAS:
            vs = [e[(d, t, b)] for b in (1, 2, 3)]
            n = sum(1 for v in vs if v)
            if not n:
                cor, txt = "background:var(--bg-subtle, #f1f5f9); color:var(--text-muted);", "·"
            else:
                base = "#7c3aed" if 2 in vs else "#16a34a"
                cor = f"background:{base}; color:white;" if n == 3 else f"background:{base}22; color:{base}; font-weight:700;"
                txt = "✓" if n == 3 else str(n)
            celulas += f'<td style="{cor} text-align:center; padding:1px 4px; font-size:10px; border-radius:3px;" title="{n} de 3 blocos">{txt}</td>'
        linhas += f'<tr><td style="font-size:10px; color:var(--text-muted); padding-right:4px;">{nome_t[0]}</td>{celulas}</tr>'
    return f'<table style="border-collapse:separate; border-spacing:2px;"><tr><td></td>{cab}</tr>{linhas}</table>'


def _grade_blocos_html(estado: dict, horas: dict, editavel: bool = True, dupla: bool = False, compacta: bool = False,
                       destaque: Optional[set] = None, prefixo: str = "b", rotulos: Optional[dict] = None,
                       pendentes: Optional[set] = None) -> str:
    """Quadro dia × bloco (manhã 1º-3º, tarde 1º-3º). Editável: cada clique alterna
    vazio → Matrícula (verde) → Dupla regência (roxo, se houver dupla) → vazio.
    destaque: blocos {(dia, turno, bloco)} com contorno laranja (o bloco da sugestão).
    rotulos: texto dentro do bloco (ex.: a turma em que o professor tem aula na versão).
    pendentes: blocos com aula fora da disponibilidade (contorno vermelho)."""
    destaque, rotulos, pendentes = destaque or set(), rotulos or {}, pendentes or set()
    cls_tab = "hd-grade" + (" hd-mini" if compacta else "")
    cab = '<th></th><th></th>' + "".join(
        f'<th>{(nome[:3] if compacta else f"<span class=hd-dl>{nome}</span><span class=hd-dc>{nome[:3]}</span>")}'
        + (f'<div class="hd-atalhos"><button type="button" onclick="hdTurno(this)" data-dia="{d}" data-turno="m" title="Manhã inteira">☀️</button>'
           f'<button type="button" onclick="hdTurno(this)" data-dia="{d}" data-turno="t" title="Tarde inteira">🌇</button></div>' if editavel and not compacta else "")
        + '</th>' for d, nome in DIAS)
    linhas = ""
    for k, nome_k in TURNOS:
        for b in (1, 2, 3):
            rot = f'<td class="hd-turno" rowspan="3">{nome_k[0] if compacta else nome_k}</td>' if b == 1 else ""
            hora = horas.get((k, b), "") if horas else ""
            cel = ""
            for d, nome_d in DIAS:
                c = (d, k, b)
                v = int(estado.get(c, 0) or 0)
                txt_rot = rotulos.get(c, "")
                marca = _e(txt_rot) if txt_rot else ["", "M", "D"][v]
                extra = (" hd-destaque" if c in destaque else "") + (" hd-pend" if c in pendentes else "") + (" hd-temrot" if txt_rot else "")
                titulo = f"{nome_d} — {nome_k}, {b}º bloco" + (f" ({hora})" if hora else "") + (f" · aula: {txt_rot}" if txt_rot else "")
                attr_rot = f' data-rot="{_e(txt_rot)}"' if txt_rot else ""
                if editavel:
                    cel += (f'<td class="hd-bl v{v}{extra}" data-dia="{d}" data-turno="{k}"{attr_rot} onclick="hdCiclo(this)" title="{titulo}">'
                            f'<input type="hidden" name="{prefixo}_{d}_{k}{b}" value="{v}"><span>{marca}</span></td>')
                else:
                    cel += f'<td class="hd-bl v{v} hd-ro{extra}" title="{titulo}"><span>{marca}</span></td>'
            sep = ' class="hd-sep"' if (k == "t" and b == 1) else ""
            linhas += f'<tr{sep}>{rot}<td class="hd-hora">{_e(hora) or str(b) + "º"}</td>{cel}</tr>'
    return (f'<div class="hd-rolagem"><table class="{cls_tab}" data-dupla="{1 if dupla else 0}"><tr>{cab}</tr>{linhas}</table></div>')


def _resumo_resposta_html(resp, horas: Optional[dict] = None) -> str:
    n_mat, n_dup = _contar_blocos(resp)
    dupla = f'Sim — {resp["dupla_tempos"] // 2} bloco(s) ({resp["dupla_tempos"]} aulas)' if resp["dupla_interesse"] else "Não"
    obs = _e(resp["observacoes"]) or '<span style="color:var(--text-muted);">—</span>'
    avisos = _avaliar_diretrizes(dict(resp))
    avisos_html = ""
    if avisos:
        avisos_html = '<div style="margin-top:10px; font-size:12px; color:#b45309;">' + "".join(f"⚠️ {_e(a)}<br>" for a in avisos) + "</div>"
    return f"""
    {_CSS_FORM}
    <div style="display:flex; flex-wrap:wrap; gap:24px; align-items:flex-start;">
        <div style="font-size:13px; line-height:1.8;">
            <div><strong>Situação funcional:</strong> {_e(resp["situacao"])}</div>
            <div><strong>Disciplina:</strong> {_e(resp["disciplina"])}</div>
            <div><strong>Interesse em dupla regência:</strong> {dupla}</div>
            <div><strong>Blocos disponíveis:</strong> {n_mat} de matrícula{f" + {n_dup} de dupla regência" if n_dup else ""}</div>
            <div><strong>Última atualização:</strong> {_ts_br(resp["atualizado_em"])}</div>
        </div>
        <div>{_grade_blocos_html(_blocos_de(resp), horas or BLOCOS_PADRAO, editavel=False, compacta=True)}</div>
    </div>
    <div style="margin-top:10px; font-size:13px;"><strong>Observações gerais:</strong> {obs}</div>
    {avisos_html}"""


_CSS_FORM = """
<style>
.hd-grade { border-collapse: separate; border-spacing: 4px; margin: 4px 0 8px; }
.hd-grade th { font-size: 12px; font-weight: 600; color: var(--text-muted); padding: 2px 4px; text-align: center; }
.hd-grade td.hd-turno { font-size: 12px; font-weight: 700; padding-right: 4px; writing-mode: vertical-rl; transform: rotate(180deg); text-align: center; color: var(--text-muted); }
.hd-grade td.hd-hora { font-size: 11px; color: var(--text-muted); padding-right: 4px; white-space: nowrap; text-align: right; }
.hd-grade tr.hd-sep td { border-top: 6px solid transparent; }
.hd-bl { width: 66px; height: 30px; border: 2px solid var(--border, #cbd5e1); border-radius: 7px; cursor: pointer; text-align: center;
    font-weight: 800; font-size: 12px; color: transparent; user-select: none; transition: background .1s, border-color .1s; }
.hd-bl:hover { border-color: #16a34a; }
.hd-bl.v1 { background: #16a34a; border-color: #16a34a; color: white; }
.hd-bl.v2 { background: #7c3aed; border-color: #7c3aed; color: white; }
.hd-bl.hd-ro { cursor: default; }
.hd-bl.hd-destaque { outline: 3px solid #f59e0b; outline-offset: 1px; }
.hd-bl.hd-pend { box-shadow: inset 0 0 0 3px #ef4444; }
.hd-bl.v0.hd-temrot { color: #b91c1c; background: #fef2f2; }
.hd-mini .hd-bl { width: 24px; height: 18px; font-size: 9px; border-width: 1px; border-radius: 4px; }
.hd-mini { border-spacing: 2px; } .hd-mini th { font-size: 10px; } .hd-mini td.hd-hora { font-size: 9px; } .hd-mini td.hd-turno { font-size: 10px; }
.hd-atalhos { display: flex; gap: 2px; justify-content: center; margin-top: 2px; }
.hd-atalhos button { border: 1px solid var(--border, #cbd5e1); background: transparent; border-radius: 4px; font-size: 11px; padding: 0 3px; cursor: pointer; }
.hd-legenda { display: flex; gap: 14px; flex-wrap: wrap; font-size: 12px; margin: 2px 0 6px; }
.hd-legenda i { display: inline-block; width: 14px; height: 12px; border-radius: 3px; vertical-align: -1px; margin-right: 4px; }
.hd-rolagem { max-width: 100%; overflow-x: auto; }
.hd-dc { display: none; }
@media (max-width: 560px) {
  .hd-grade:not(.hd-mini) { border-spacing: 3px; }
  .hd-grade:not(.hd-mini) .hd-bl { width: 44px; height: 32px; }
  .hd-grade:not(.hd-mini) td.hd-turno { font-size: 10px; padding-right: 0; }
  .hd-grade:not(.hd-mini) td.hd-hora { font-size: 10px; padding-right: 2px; }
  .hd-dl { display: none; } .hd-dc { display: inline; }
}
.hd-avisos { font-size: 13px; color: #b45309; background: #fffbeb; border: 1px solid #fcd34d;
    border-radius: 6px; padding: 8px 12px; margin: 8px 0; display: none; }
.hd-erros { background: var(--red-bg, #fef2f2); color: var(--red, #b91c1c); border: 1px solid var(--red, #b91c1c);
    padding: 10px 14px; border-radius: 6px; margin-bottom: 14px; font-size: 13px; }
.hd-campo { margin-bottom: 14px; }
.hd-campo > span { display: block; font-weight: 600; font-size: 13px; margin-bottom: 4px; }
.hd-radio { display: inline-flex; align-items: center; gap: 6px; margin-right: 18px; font-weight: 400; cursor: pointer; }
.hd-radio input { width: auto; margin: 0; }
</style>
<script>
function hdValor(td) { return parseInt(td.querySelector('input').value || '0', 10); }
function hdSet(td, v) {
  td.querySelector('input').value = v;
  td.classList.remove('v0', 'v1', 'v2'); td.classList.add('v' + v);
  td.querySelector('span').textContent = td.dataset.rot || ['', 'M', 'D'][v];
}
function hdAvisa(el) { el.dispatchEvent(new Event('change', {bubbles: true})); }
function hdCiclo(td) {
  var tab = td.closest('table'), dupla = tab.getAttribute('data-dupla') === '1', v = hdValor(td);
  v = (v === 0) ? 1 : ((v === 1 && dupla) ? 2 : 0);
  hdSet(td, v); hdAvisa(tab);
}
function hdTurno(btn) {
  var tab = btn.closest('table');
  var tds = tab.querySelectorAll('td.hd-bl[data-dia="' + btn.dataset.dia + '"][data-turno="' + btn.dataset.turno + '"]');
  var todos = Array.prototype.every.call(tds, function (t) { return hdValor(t) > 0; });
  tds.forEach(function (t) { hdSet(t, todos ? 0 : 1); });
  hdAvisa(tab);
}
</script>
"""

_JS_FORM = """
<script>
(function () {
  var form = document.getElementById('hd-form');
  if (!form) return;
  var MIN = %(min)d, MAX_DUPLA = %(max_dupla)d;
  var tab = form.querySelector('table.hd-grade');
  var contador = document.getElementById('hd-contador');
  var avisos = document.getElementById('hd-avisos');
  var obsMarca = document.getElementById('hd-obs-marca');
  var qtd = form.querySelector('select[name=dupla_blocos]');
  var legDupla = document.getElementById('hd-leg-dupla');
  function duplaSim() { var r = form.querySelector('input[name=dupla_interesse]:checked'); return r && r.value === 'sim'; }
  function atualizar() {
    var dupla = duplaSim();
    tab.setAttribute('data-dupla', dupla ? '1' : '0');
    if (legDupla) legDupla.style.display = dupla ? '' : 'none';
    var cel = tab.querySelectorAll('td.hd-bl'), mat = 0, dup = 0, seq = false, tqq = false;
    cel.forEach(function (td) {
      var v = parseInt(td.querySelector('input').value || '0', 10);
      if (v === 2 && !dupla) { hdSet(td, 1); v = 1; }
      if (v === 1) mat++; if (v === 2) dup++;
      if (v > 0) { var d = td.dataset.dia; if (d === 'seg' || d === 'sex') seq = true; else tqq = true; }
    });
    var pedidos = dupla && qtd ? parseInt(qtd.value || '0', 10) : 0;
    contador.innerHTML = 'Matrícula: <strong>' + mat + '</strong> bloco(s)' + (dupla ? ' · Dupla regência: <strong>' + dup + '</strong> bloco(s) marcados (pedidos: ' + pedidos + ')' : '');
    var lista = [], tot = mat + dup;
    if (tot) {
      if (!seq) lista.push('Nenhum bloco na segunda ou na sexta-feira (diretriz 1).');
      if (!tqq) lista.push('Nenhum bloco na terça, quarta ou quinta-feira (diretriz 2 — planejamento).');
      if (mat < MIN) lista.push('Apenas ' + mat + ' bloco(s) de matrícula — a diretriz 4 pede ' + MIN + ' (5 turnos).');
      if (dupla && tot > MAX_DUPLA) lista.push(tot + ' blocos — com dupla regência, a diretriz 5 pede até ' + MAX_DUPLA + ' (8 turnos).');
    }
    var erroDupla = (dupla && pedidos > 0 && dup < pedidos) ?
      '<div style="color:#b91c1c; font-weight:600; margin-top:6px;">❗ Você pediu ' + pedidos + ' bloco(s) de dupla: marque pelo menos ' + pedidos +
      ' bloco(s) em roxo (clique duas vezes no bloco).</div>' : '';
    if (lista.length || erroDupla) {
      avisos.innerHTML = lista.map(function (a) { return '⚠️ ' + a; }).join('<br>') +
        (lista.length ? '<br><strong>Você pode enviar mesmo assim, desde que explique o motivo em Observações gerais.</strong>' : '') + erroDupla;
      avisos.style.display = 'block';
      if (obsMarca) obsMarca.style.display = lista.length ? 'inline' : 'none';
    } else {
      avisos.style.display = 'none';
      if (obsMarca) obsMarca.style.display = 'none';
    }
    if (qtd) { if (dupla) { qtd.disabled = false; } else { qtd.value = '0'; qtd.disabled = true; } }
  }
  form.addEventListener('change', atualizar);
  atualizar();
})();
</script>
"""


def _form_html(action: str, coleta, dados: Optional[dict], erros: list, nome_alvo: str,
               modo_gestao: bool, texto_botao: str, horas: Optional[dict] = None) -> str:
    d = dados or {}

    def sel(valor, atual):
        return " selected" if valor == atual else ""

    opts_sit = '<option value="">Escolha…</option>' + "".join(
        f'<option{sel(s, d.get("situacao"))}>{s}</option>' for s in SITUACOES)
    opts_disc = '<option value="">Escolha…</option>' + "".join(
        f'<option{sel(x, d.get("disciplina"))}>{x}</option>' for x in DISCIPLINAS)
    dupla_resp = d.get("_dupla_resposta") or ("sim" if d.get("dupla_interesse") else ("nao" if dados else ""))
    blocos_atual = max(0, int(d.get("dupla_tempos") or 0) // 2)
    opts_dupla = '<option value="0">0</option>' + "".join(
        f'<option value="{i}"{" selected" if i == blocos_atual else ""}>{i} bloco{"s" if i > 1 else ""} — {2 * i} aulas</option>'
        for i in range(1, DUPLA_BLOCOS_MAX + 1))
    grade = _grade_blocos_html(_blocos_de(d) if dados else {}, horas or (_horas_padrao(coleta["ano_letivo"]) if coleta else BLOCOS_PADRAO),
                               editavel=True, dupla=(dupla_resp == "sim"))

    erros_html = ""
    if erros:
        erros_html = '<div class="hd-erros">' + "".join(f"• {_e(x)}<br>" for x in erros) + "</div>"

    aviso_gestao = ""
    if modo_gestao:
        aviso_gestao = ('<div class="tip" style="margin-bottom:14px;">Você está preenchendo como <strong>gestão</strong>. '
                        'Os avisos das diretrizes aparecem, mas não impedem salvar.</div>')

    return f"""
    {_CSS_FORM}
    {erros_html}
    {aviso_gestao}
    <form id="hd-form" method="post" action="{action}" class="card" style="padding:18px 20px;">
        <div class="hd-campo"><span>1. Nome</span>
            <div style="font-size:15px;">{_e(nome_alvo)}</div>
            <div style="font-size:11px; color:var(--text-muted);">Vem do seu cadastro no sistema.</div>
        </div>
        <label class="hd-campo"><span>2. Situação funcional *</span>
            <select name="situacao" required style="max-width:320px;">{opts_sit}</select>
        </label>
        <label class="hd-campo"><span>3. Disciplina *</span>
            <select name="disciplina" required style="max-width:320px;">{opts_disc}</select>
        </label>
        <div class="hd-campo"><span>4. Possui interesse em dupla regência? *</span>
            <label class="hd-radio"><input type="radio" name="dupla_interesse" value="sim" required{" checked" if dupla_resp == "sim" else ""}> Sim</label>
            <label class="hd-radio"><input type="radio" name="dupla_interesse" value="nao" required{" checked" if dupla_resp == "nao" else ""}> Não</label>
        </div>
        <label class="hd-campo"><span>5. Quantos blocos de dupla regência você deseja? (1 bloco = 2 aulas; sem interesse, fica 0)</span>
            <select name="dupla_blocos" style="max-width:220px;">{opts_dupla}</select>
        </label>
        <div class="hd-campo"><span>6. Marque no quadro os blocos de aula em que você está disponível para a Escola *</span>
            <div class="hd-legenda">
                <span><i style="background:#16a34a;"></i><strong>M</strong> = matrícula (1 clique)</span>
                <span id="hd-leg-dupla"><i style="background:#7c3aed;"></i><strong>D</strong> = dupla regência (2 cliques)</span>
                <span><i style="border:2px solid #cbd5e1;"></i>vazio = indisponível</span>
                <span>☀️ 🌇 = marcar o turno inteiro do dia</span>
            </div>
            {grade}
            <div id="hd-contador" style="font-size:13px;"></div>
            <div id="hd-avisos" class="hd-avisos"></div>
        </div>
        <label class="hd-campo"><span>7. Observações gerais <span id="hd-obs-marca" style="display:none; color:#b45309;">(obrigatório explicar o motivo)</span></span>
            <textarea name="observacoes" rows="4" placeholder="Ex.: na quinta só posso a partir do 2º bloco; preferência por 6º e 9º anos…">{_e(d.get("observacoes"))}</textarea>
        </label>
        <div class="page-actions" style="margin-top:6px;">
            <button type="submit" class="btn btn-primary">{texto_botao}</button>
        </div>
    </form>
    {_JS_FORM % {"min": BLOCOS_MIN_MATRICULA, "max_dupla": BLOCOS_MAX_DUPLA}}
    """


# ==========================================
#  TELA DO PROFESSOR
# ==========================================

@router.get("/horarios/disponibilidade", response_class=HTMLResponse)
def disponibilidade_professor(request: Request, salvo: str = ""):
    prof = _ctx["get_prof"](request)
    if not _pode_responder(prof):
        return _acesso_negado(request, "Esta área é para os professores informarem a disponibilidade de horário.")
    conn = _db()
    coleta = _coleta_atual(conn)
    resp = None
    if coleta:
        resp = conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ? AND professor_id = ?",
                            (coleta["id"], prof["id"])).fetchone()
    conn.close()
    return _render_tela_professor(request, prof, coleta, resp, dados_form=None, erros=[], salvo=(salvo == "1"))


def _render_tela_professor(request, prof, coleta, resp, dados_form, erros, salvo):
    gestao = _eh_gestao(prof)
    link_painel = ('<a href="/horarios/disponibilidade/painel" class="btn" style="margin-left:8px;">📊 Painel da gestão</a>'
                   if gestao else "")
    if not coleta:
        conteudo = f"""
            <div class="page-header"><h1>🗓️ Disponibilidade de horário</h1></div>
            <div class="empty">Nenhuma coleta de disponibilidade foi criada ainda. {link_painel}</div>"""
        return _pagina(request, "Disponibilidade de horário", conteudo, "horarios-disponibilidade")

    status = _status_coleta(coleta)
    periodo = f'de {_data_br(coleta["data_inicio"])} a {_data_br(coleta["data_fim"])}'
    cabecalho = f"""
        <div class="page-header">
            <h1>🗓️ Disponibilidade de horário {coleta["ano_letivo"]}</h1>
            <p class="subtitle">Coleta {periodo}. Suas respostas são usadas para gerar o horário escolar de {coleta["ano_letivo"]}. {link_painel}</p>
        </div>"""

    msg_salvo = ""
    if salvo:
        msg_salvo = ('<div style="background:#ecfdf5; color:#047857; border:1px solid #10b981; padding:12px 14px; '
                     'border-radius:6px; margin-bottom:14px; font-size:14px;">✅ <strong>Disponibilidade salva!</strong> '
                     f'Você pode voltar e alterar até {_data_br(coleta["data_fim"])}.</div>')

    pode_editar = status == "aberta" or (gestao and status == "agendada")

    if pode_editar:
        aviso_previa = ""
        if status == "agendada":
            aviso_previa = (f'<div class="tip" style="margin-bottom:14px;">👀 <strong>Prévia da gestão:</strong> a coleta só abre para os '
                            f'professores em {_data_br(coleta["data_inicio"])}. Você pode testar o formulário agora — '
                            'depois, exclua a resposta de teste no painel.</div>')
        if dados_form is None and resp is not None:
            dados_form = dict(resp)
        texto_botao = "💾 Atualizar minha disponibilidade" if resp else "📨 Enviar minha disponibilidade"
        ja_respondeu = ""
        if resp and not salvo:
            ja_respondeu = (f'<div class="tip" style="margin-bottom:14px;">Você já respondeu em {_ts_br(resp["atualizado_em"])}. '
                            'Se precisar, altere abaixo e clique em atualizar.</div>')
        conteudo = (cabecalho + msg_salvo + aviso_previa + ja_respondeu + _diretrizes_html(coleta) +
                    _form_html("/horarios/disponibilidade", coleta, dados_form, erros, prof["nome"], False, texto_botao))
        return _pagina(request, "Disponibilidade de horário", conteudo, "horarios-disponibilidade")

    if status == "agendada":
        corpo = (f'<div class="card" style="padding:18px;"><p style="font-size:15px; margin:0;">⏳ A coleta abre em '
                 f'<strong>{_data_br(coleta["data_inicio"])}</strong> e vai até <strong>{_data_br(coleta["data_fim"])}</strong>.</p>'
                 '<p style="font-size:13px; color:var(--text-muted); margin:8px 0 0;">Leia as diretrizes abaixo enquanto isso.</p></div>'
                 + _diretrizes_html(coleta))
    else:  # encerrada
        if resp:
            corpo = (msg_salvo + '<div class="card" style="padding:18px;"><p style="margin:0 0 12px; font-size:14px;">🔒 O prazo da coleta terminou. '
                     'Esta é a disponibilidade que você enviou (para alterar, fale com a gestão):</p>'
                     + _resumo_resposta_html(resp) + "</div>")
        else:
            corpo = ('<div class="card" style="padding:18px;"><p style="margin:0; font-size:14px;">🔒 O prazo da coleta terminou e não '
                     'encontramos resposta sua. <strong>Procure a gestão</strong> para informar sua disponibilidade.</p></div>')
    return _pagina(request, "Disponibilidade de horário", cabecalho + corpo, "horarios-disponibilidade")


@router.post("/horarios/disponibilidade", response_class=HTMLResponse)
async def salvar_disponibilidade_professor(request: Request):
    prof = _ctx["get_prof"](request)
    if not _pode_responder(prof):
        return _acesso_negado(request, "Esta área é para os professores informarem a disponibilidade de horário.")
    form = await request.form()
    conn = _db()
    coleta = _coleta_atual(conn)
    status = _status_coleta(coleta)
    gestao = _eh_gestao(prof)
    if not coleta or not (status == "aberta" or (gestao and status == "agendada")):
        conn.close()
        return RedirectResponse("/horarios/disponibilidade", status_code=303)
    dados = _ler_formulario(form)
    erros = _validar(dados, exigir_justificativa=True)
    if erros:
        resp = conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ? AND professor_id = ?",
                            (coleta["id"], prof["id"])).fetchone()
        conn.close()
        return _render_tela_professor(request, prof, coleta, resp, dados_form=dados, erros=erros, salvo=False)
    _salvar(conn, coleta["id"], prof["id"], dados, atualizado_por=prof["id"])
    # Se a gestão tinha dispensado este professor, a resposta dele passa a valer.
    conn.execute("DELETE FROM horario_coleta_dispensas WHERE coleta_id = ? AND professor_id = ?", (coleta["id"], prof["id"]))
    conn.commit()
    conn.close()
    return RedirectResponse("/horarios/disponibilidade?salvo=1", status_code=303)


# ==========================================
#  PAINEL DA GESTÃO
# ==========================================

def _dados_painel(conn, coleta) -> dict:
    respostas = conn.execute("""
        SELECT hd.*, p.nome AS professor_nome, p.email AS professor_email,
               pa.nome AS atualizado_por_nome
        FROM horario_disponibilidade hd
        JOIN professores p ON p.id = hd.professor_id
        LEFT JOIN professores pa ON pa.id = hd.atualizado_por
        WHERE hd.coleta_id = ?
        ORDER BY p.nome COLLATE NOCASE
    """, (coleta["id"],)).fetchall()
    respondidos_ids = {r["professor_id"] for r in respostas}
    dispensados = conn.execute("""
        SELECT p.id, p.nome, p.email FROM horario_coleta_dispensas d
        JOIN professores p ON p.id = d.professor_id
        WHERE d.coleta_id = ? ORDER BY p.nome COLLATE NOCASE
    """, (coleta["id"],)).fetchall()
    dispensados_ids = {d["id"] for d in dispensados}
    # Quem deveria responder: todo docente ativo (papel "docente") + quem a gestão incluiu
    # manualmente nesta coleta (12/11/2026).
    docentes = conn.execute("""
        SELECT id, nome, email, 0 AS incluido FROM professores
        WHERE COALESCE(status, 'ativo') = 'ativo' AND papel = 'docente'
        ORDER BY nome COLLATE NOCASE
    """).fetchall()
    incluidos = conn.execute("""
        SELECT p.id, p.nome, p.email, 1 AS incluido FROM horario_coleta_inclusoes i
        JOIN professores p ON p.id = i.professor_id
        WHERE i.coleta_id = ? ORDER BY p.nome COLLATE NOCASE
    """, (coleta["id"],)).fetchall()
    incluidos_ids = {p["id"] for p in incluidos}
    esperados = {p["id"]: p for p in docentes}
    for p in incluidos:
        esperados[p["id"]] = p
    pendentes = sorted((p for p in esperados.values() if p["id"] not in respondidos_ids and p["id"] not in dispensados_ids),
                       key=lambda p: (p["nome"] or "").lower())
    contagem = {c: sum(1 for r in respostas if r[c]) for c in CAMPOS_TURNO}
    originais = _originais(conn, coleta["id"])
    return {"respostas": respostas, "pendentes": pendentes, "dispensados": dispensados, "contagem": contagem,
            "originais": originais, "incluidos_ids": incluidos_ids}


@router.get("/horarios/disponibilidade/painel", response_class=HTMLResponse)
def painel_disponibilidade(request: Request, coleta_id: str = "", msg: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão acessa o painel de disponibilidade.")
    conn = _db()
    coletas = conn.execute("SELECT * FROM horario_coletas ORDER BY ano_letivo DESC").fetchall()
    coleta = _coleta_por_id(conn, coleta_id) if coleta_id else (coletas[0] if coletas else None)
    if not coleta:
        conn.close()
        conteudo = f"""
            <div class="page-header"><h1>📊 Painel de disponibilidade</h1></div>
            <div class="empty">Nenhuma coleta criada.</div>
            {_form_nova_coleta_html()}"""
        return _pagina(request, "Painel de disponibilidade", conteudo, "horarios-painel")
    dp = _dados_painel(conn, coleta)
    conn.close()

    cid = coleta["id"]
    status = _status_coleta(coleta)
    rotulo_status = {
        "aberta": ('<span style="background:#dcfce7; color:#166534; padding:2px 10px; border-radius:12px; font-weight:600;">● Aberta</span>'),
        "agendada": ('<span style="background:#e0e7ff; color:#3730a3; padding:2px 10px; border-radius:12px; font-weight:600;">⏳ Agendada</span>'),
        "encerrada": ('<span style="background:#f1f5f9; color:#475569; padding:2px 10px; border-radius:12px; font-weight:600;">🔒 Encerrada</span>'),
    }[status]

    respondidos = len(dp["respostas"])
    pendentes = len(dp["pendentes"])
    esperado = respondidos + pendentes
    pct = int(round(100 * respondidos / esperado)) if esperado else 0

    seletor = ""
    if len(coletas) > 1:
        opts = "".join(f'<option value="{c["id"]}"{" selected" if c["id"] == cid else ""}>Coleta {c["ano_letivo"]}</option>' for c in coletas)
        seletor = (f'<form method="get" style="display:inline-block; margin-left:10px;">'
                   f'<select name="coleta_id" onchange="this.form.submit();" style="width:auto;">{opts}</select></form>')

    msgs = {
        "periodo": "Período da coleta atualizado.",
        "encerrada": "Coleta encerrada. Os professores não conseguem mais enviar ou alterar respostas.",
        "reaberta": "Coleta reaberta.",
        "excluida": "Resposta excluída.",
        "dispensado": "Professor dispensado desta coleta.",
        "reincluido": "Professor voltou para a lista de pendentes.",
        "salva": "Disponibilidade salva.",
        "criada": "Nova coleta criada.",
        "erro_datas": "Datas inválidas: confira se o fim não é antes do início.",
        "erro_ano": "Já existe uma coleta para esse ano letivo.",
        "incluido": "Professor incluído na coleta. Preencha a disponibilidade dele(a) abaixo.",
        "erro_incluir": "Para incluir, escolha um usuário da lista OU digite o nome do professor novo.",
        "erro_email": "E-mail inválido para o professor novo.",
        "restaurada": "Disponibilidade original do professor restaurada.",
        "restauradas": "Disponibilidades originais restauradas.",
        "sem_original": "Este professor não tem resposta original guardada.",
    }
    msg_html = ""
    if msg in msgs:
        erro = msg.startswith("erro")
        cor = "background:var(--red-bg,#fef2f2); color:var(--red,#b91c1c); border:1px solid var(--red,#b91c1c);" if erro else \
              "background:#ecfdf5; color:#047857; border:1px solid #10b981;"
        msg_html = f'<div style="{cor} padding:10px 14px; border-radius:6px; margin-bottom:14px; font-size:13px;">{msgs[msg]}</div>'

    # Botão encerrar / reabrir
    if coleta["encerrada"]:
        botao_estado = (f'<form method="post" action="/horarios/coletas/{cid}/reabrir" style="display:inline;">'
                        '<button class="btn" type="submit">🔓 Reabrir coleta</button></form>')
    elif status != "encerrada":
        botao_estado = (f'<form method="post" action="/horarios/coletas/{cid}/encerrar" style="display:inline;" '
                        'onsubmit="return confirm(\'Encerrar a coleta agora? Os professores não poderão mais enviar nem alterar.\');">'
                        '<button class="btn" type="submit" style="color:var(--red); border-color:var(--red);">🔒 Encerrar agora</button></form>')
    else:
        botao_estado = '<span style="font-size:12px; color:var(--text-muted);">Para reabrir, aumente a data de fim.</span>'

    cabecalho = f"""
        <div class="page-header">
            <h1>📊 Painel de disponibilidade — {coleta["ano_letivo"]} {seletor}</h1>
            <p class="subtitle">{rotulo_status} &nbsp; Coleta de {_data_br(coleta["data_inicio"])} a {_data_br(coleta["data_fim"])}</p>
        </div>
        {msg_html}
        <div class="card" style="padding:14px 16px; margin-bottom:16px;">
            <div style="display:flex; flex-wrap:wrap; gap:18px; align-items:center; justify-content:space-between;">
                <div style="flex:1 1 260px;">
                    <div style="font-size:28px; font-weight:800;">{respondidos} <span style="font-size:15px; font-weight:500; color:var(--text-muted);">de {esperado} responderam</span></div>
                    <div style="height:10px; background:var(--bg-subtle,#e2e8f0); border-radius:6px; overflow:hidden; margin-top:6px;">
                        <div style="height:100%; width:{pct}%; background:#16a34a;"></div>
                    </div>
                    <div style="font-size:12px; color:var(--text-muted); margin-top:4px;">{pendentes} pendente(s) · {len(dp["dispensados"])} dispensado(s)</div>
                </div>
                <div style="display:flex; flex-wrap:wrap; gap:8px;">
                    <a href="/horarios/disponibilidade/exportar?coleta_id={cid}" class="btn btn-primary">📥 Exportar Excel</a>
                    <a href="/horarios/disponibilidade" class="btn">📝 Ver o formulário</a>
                    <a href="/horarios/configuracao?ano={coleta["ano_letivo"]}" class="btn">⚙️ Configuração do horário</a>
                    {botao_estado}
                </div>
            </div>
            <details style="margin-top:12px;">
                <summary style="cursor:pointer; font-size:13px; font-weight:600;">✏️ Alterar período da coleta</summary>
                <form method="post" action="/horarios/coletas/{cid}/periodo" style="display:flex; flex-wrap:wrap; gap:10px; align-items:flex-end; margin-top:10px;">
                    <label style="margin:0;">Início<input type="date" name="data_inicio" value="{_e(coleta["data_inicio"])}" required></label>
                    <label style="margin:0;">Fim<input type="date" name="data_fim" value="{_e(coleta["data_fim"])}" required></label>
                    <button type="submit" class="btn">Salvar período</button>
                </form>
            </details>
        </div>"""

    # Disponibilidade por turno — mostra onde falta gente (ex.: tarde, com a realocação de turmas)
    maior = max(dp["contagem"].values()) if dp["contagem"] else 0
    cab = "".join(f'<th style="padding:6px 10px;">{nome}</th>' for _, nome in DIAS)
    linhas_turno = ""
    for t, nome_t in TURNOS:
        tds = ""
        for d, _ in DIAS:
            v = dp["contagem"][f"{d}_{t}"]
            intensidade = (v / maior) if maior else 0
            fundo = f"rgba(22,163,74,{0.10 + 0.55 * intensidade:.2f})" if v else "transparent"
            tds += f'<td style="padding:8px 10px; text-align:center; font-weight:700; font-size:15px; background:{fundo}; border-radius:4px;">{v}</td>'
        linhas_turno += f'<tr><td style="padding:6px 10px; font-weight:600;">{nome_t}</td>{tds}</tr>'
    quadro_turnos = f"""
        <div class="card" style="padding:14px 16px; margin-bottom:16px;">
            <h2 style="margin:0 0 4px; font-size:15px;">Professores disponíveis por turno</h2>
            <p style="margin:0 0 8px; font-size:12px; color:var(--text-muted);">Quantos dos {respondidos} que responderam marcaram cada turno.</p>
            <div style="overflow-x:auto;"><table style="border-collapse:separate; border-spacing:4px;"><tr><th></th>{cab}</tr>{linhas_turno}</table></div>
        </div>"""

    # Respondidos
    linhas_resp = ""
    for r in dp["respostas"]:
        n_mat, n_dup = _contar_blocos(r)
        n = f'{n_mat}' + (f' <span style="color:#7c3aed;">+{n_dup}D</span>' if n_dup else "")
        avisos = _avaliar_diretrizes(dict(r))
        alerta = (f'<span title="{_e(" ".join(avisos))}" style="color:#b45309; font-weight:600; cursor:help;">⚠️ {len(avisos)}</span>'
                  if avisos else '<span style="color:#16a34a;">✓</span>')
        dupla = f'Sim ({r["dupla_tempos"] // 2} bl.)' if r["dupla_interesse"] else "Não"
        por_gestao = ""
        if r["atualizado_por"] and r["atualizado_por"] != r["professor_id"]:
            por_gestao = f'<div style="font-size:10px; color:var(--text-muted);">por {_e(r["atualizado_por_nome"] or "gestão")}</div>'
        obs_txt = (r["observacoes"] or "").strip()
        if len(obs_txt) > 110:
            # Observação longa: mostra o começo e um "ver tudo" que abre o texto inteiro,
            # para a tabela não ficar com linhas gigantes.
            obs = (f'{_e(obs_txt[:110].rstrip())}… <details style="display:inline;"><summary style="display:inline; cursor:pointer; '
                   f'color:#2563eb; font-size:11px;">ver tudo</summary><div style="margin-top:4px;">{_e(obs_txt)}</div></details>')
        else:
            obs = _e(obs_txt)
        linhas_resp += f"""<tr style="border-top:1px solid var(--border);">
            <td style="padding:8px;"><strong>{_e(r["professor_nome"])}</strong></td>
            <td style="padding:8px;">{_e(r["situacao"])}</td>
            <td style="padding:8px;">{_e(r["disciplina"])}</td>
            <td style="padding:8px; text-align:center;">{dupla}</td>
            <td style="padding:8px;">{_mini_quadro(r)}</td>
            <td style="padding:8px; text-align:center; font-weight:700;">{n}</td>
            <td style="padding:8px; text-align:center;">{alerta}</td>
            <td style="padding:8px; font-size:12px; max-width:260px;">{obs or '<span style="color:var(--text-muted);">—</span>'}</td>
            <td style="padding:8px; font-size:11px; white-space:nowrap;">{_ts_br(r["atualizado_em"])}{por_gestao}</td>
            <td style="padding:8px; font-size:11px;">{_celula_original_html(r, dp["originais"].get(r["professor_id"]), cid)}</td>
            <td style="padding:8px; white-space:nowrap;">
                <a href="/horarios/disponibilidade/professor/{r["professor_id"]}?coleta_id={cid}" class="btn" style="padding:2px 8px; font-size:11px;" title="Editar">✏️</a>
                <form method="post" action="/horarios/disponibilidade/professor/{r["professor_id"]}/excluir?coleta_id={cid}" style="display:inline;"
                      onsubmit="return confirm('Excluir esta resposta? O professor volta para a lista de pendentes.');">
                    <button type="submit" class="btn" style="padding:2px 8px; font-size:11px; color:var(--red);" title="Excluir">🗑️</button>
                </form>
            </td>
        </tr>"""
    if not linhas_resp:
        linhas_resp = '<tr><td colspan="11" style="padding:16px; text-align:center; color:var(--text-muted);">Ninguém respondeu ainda.</td></tr>'
    tabela_resp = f"""
        <div class="card" style="padding:14px 16px; margin-bottom:16px;">
            <h2 style="margin:0 0 8px; font-size:15px;">✅ Responderam ({respondidos})</h2>
            <p style="margin:0 0 8px; font-size:12px; color:var(--text-muted);">⚠️ = disponibilidade fora de alguma diretriz (passe o mouse para ver qual). O professor precisou justificar nas observações.</p>
            <div style="overflow-x:auto;">
            <table style="width:100%; border-collapse:collapse; font-size:13px;">
                <thead><tr style="background:var(--bg-subtle);">
                    <th style="padding:8px; text-align:left;">Professor</th><th style="padding:8px; text-align:left;">Situação</th>
                    <th style="padding:8px; text-align:left;">Disciplina</th><th style="padding:8px;">Dupla</th>
                    <th style="padding:8px; text-align:left;">Disponibilidade</th><th style="padding:8px;" title="Blocos de matrícula (+ blocos de dupla regência)">Blocos</th>
                    <th style="padding:8px;">Diretrizes</th><th style="padding:8px; text-align:left;">Observações</th>
                    <th style="padding:8px; text-align:left;">Atualizado</th>
                    <th style="padding:8px; text-align:left;" title="Resposta original do professor (cópia de segurança)">Original</th><th style="padding:8px;"></th>
                </tr></thead>
                <tbody>{linhas_resp}</tbody>
            </table>
            </div>
        </div>"""

    # Pendentes
    linhas_pend = ""
    for p in dp["pendentes"]:
        selo_incl = (' <span style="font-size:10px; background:#e0e7ff; color:#3730a3; padding:1px 6px; border-radius:8px;">incluído pela gestão</span>'
                     if p["incluido"] else "")
        email_txt = "" if str(p["email"] or "").endswith("@horario.local") else _e(p["email"])
        btn_rest = ""
        if p["id"] in dp["originais"]:
            btn_rest = (f'<form method="post" action="/horarios/disponibilidade/professor/{p["id"]}/restaurar-original?coleta_id={cid}" style="display:inline;" '
                        f'onsubmit="return confirm(\'Restaurar a resposta original deste professor?\');">'
                        f'<button type="submit" class="btn" style="padding:2px 8px; font-size:11px;">↩️ Restaurar resposta original</button></form> ')
        linhas_pend += f"""<tr style="border-top:1px solid var(--border);">
            <td style="padding:8px;">{_e(p["nome"])}{selo_incl}</td>
            <td style="padding:8px; font-size:12px; color:var(--text-muted);">{email_txt}</td>
            <td style="padding:8px; white-space:nowrap;">
                {btn_rest}<a href="/horarios/disponibilidade/professor/{p["id"]}?coleta_id={cid}" class="btn" style="padding:2px 8px; font-size:11px;">📝 Preencher por ele(a)</a>
                <form method="post" action="/horarios/disponibilidade/professor/{p["id"]}/dispensar?coleta_id={cid}" style="display:inline;">
                    <button type="submit" class="btn" style="padding:2px 8px; font-size:11px;" title="Não precisa responder (ex.: não estará na escola no próximo ano)">Dispensar</button>
                </form>
            </td>
        </tr>"""
    if not linhas_pend:
        linhas_pend = '<tr><td colspan="3" style="padding:14px; text-align:center; color:var(--text-muted);">Nenhum pendente. 🎉</td></tr>'
    tabela_pend = f"""
        <div class="card" style="padding:14px 16px; margin-bottom:16px;">
            <h2 style="margin:0 0 4px; font-size:15px;">⏳ Pendentes ({pendentes})</h2>
            <p style="margin:0 0 8px; font-size:12px; color:var(--text-muted);">Docentes ativos no sistema (e os incluídos pela gestão) que ainda não responderam. "Dispensar" tira da lista quem não precisa responder.</p>
            <div style="overflow-x:auto;">
            <table style="width:100%; border-collapse:collapse; font-size:13px;"><tbody>{linhas_pend}</tbody></table>
            </div>
        </div>"""

    tabela_disp = ""
    if dp["dispensados"]:
        linhas_disp = "".join(f"""<tr style="border-top:1px solid var(--border);">
            <td style="padding:8px;">{_e(d["nome"])}</td>
            <td style="padding:8px;"><form method="post" action="/horarios/disponibilidade/professor/{d["id"]}/reincluir?coleta_id={cid}" style="display:inline;">
                <button type="submit" class="btn" style="padding:2px 8px; font-size:11px;">↩️ Voltar para pendentes</button></form></td>
        </tr>""" for d in dp["dispensados"])
        tabela_disp = f"""
        <details class="card" style="padding:14px 16px; margin-bottom:16px;">
            <summary style="cursor:pointer; font-weight:600;">Dispensados ({len(dp["dispensados"])})</summary>
            <table style="width:100%; border-collapse:collapse; font-size:13px; margin-top:8px;"><tbody>{linhas_disp}</tbody></table>
        </details>"""

    conteudo = (cabecalho + _card_seguranca_html(dp, coleta, status) + quadro_turnos + tabela_resp + tabela_pend
                + _form_incluir_professor_html(_opcoes_incluir(coleta, dp), cid) + tabela_disp + _form_nova_coleta_html())
    return _pagina(request, "Painel de disponibilidade", conteudo, "horarios-painel")


# ---------- cópia de segurança (original do professor) e inclusão manual — 12/11/2026 ----------

def _celula_original_html(resp, orig, coleta_id: int) -> str:
    """Coluna 'Original' do painel: igual / ajustada pela gestão (ver e restaurar) / sem original."""
    if not orig:
        return '<span style="color:var(--text-muted);" title="Preenchida pela gestão: não há resposta do professor guardada.">— sem original</span>'
    if not _difere_da_original(resp, orig):
        return '<span style="color:#16a34a;" title="A disponibilidade atual é exatamente a que o professor enviou.">✓ igual à original</span>'
    pid = dict(resp)["professor_id"]
    n_mat, n_dup = _contar_blocos(orig)
    return (f'<span style="color:#b45309; font-weight:600;">✏️ ajustada</span>'
            f'<details style="margin-top:2px;"><summary style="cursor:pointer; color:#2563eb;">ver original</summary>'
            f'<div style="margin-top:4px;">{_mini_quadro(orig)}'
            f'<div style="color:var(--text-muted); margin:2px 0 4px;">{n_mat} bl. matrícula{f" + {n_dup}D" if n_dup else ""} · '
            f'{ORIGEM_ORIGINAL.get(orig.get("_origem"), "original")} em {_ts_br(orig.get("_salvo_em"))}</div>'
            f'<form method="post" action="/horarios/disponibilidade/professor/{pid}/restaurar-original?coleta_id={coleta_id}" '
            f'onsubmit="return confirm(\'Voltar a disponibilidade deste professor para a ORIGINAL que ele enviou? Os ajustes da gestão neste professor serão desfeitos.\');">'
            f'<button type="submit" class="btn" style="padding:2px 8px; font-size:11px;">↩️ Restaurar original</button></form></div></details>')


def _card_seguranca_html(dp: dict, coleta, status: str) -> str:
    """Explica a cópia de segurança e oferece 'restaurar todas'."""
    resp_por = {r["professor_id"]: r for r in dp["respostas"]}
    alterados = [pid for pid, o in dp["originais"].items() if _difere_da_original(resp_por.get(pid), o)]
    sem_original = sum(1 for r in dp["respostas"] if r["professor_id"] not in dp["originais"])
    aviso_aberta = ""
    if status == "aberta":
        aviso_aberta = ('<div style="margin-top:8px; padding:8px 10px; background:#fff7ed; border:1px solid #fdba74; border-radius:6px; color:#9a3412;">'
                        '⚠️ A coleta ainda está <strong>aberta</strong>: se um professor reenviar o formulário, a resposta nova dele '
                        'substitui os ajustes que a gestão fez nele. Quando todos tiverem respondido, <strong>encerre a coleta</strong> '
                        'antes de começar a ajustar.</div>')
    botao = ""
    if alterados:
        botao = (f'<form method="post" action="/horarios/coletas/{coleta["id"]}/restaurar-originais" style="display:inline;" '
                 f'onsubmit="return confirm(\'Restaurar a disponibilidade ORIGINAL de {len(alterados)} professor(es)? Todos os ajustes da gestão nesses professores serão desfeitos.\');">'
                 f'<button type="submit" class="btn" style="padding:3px 10px; font-size:12px;">↩️ Restaurar todas as originais ({len(alterados)})</button></form>')
    return f"""
        <div class="card" style="padding:12px 16px; margin-bottom:16px; font-size:13px;">
            <div style="display:flex; flex-wrap:wrap; gap:10px; align-items:center; justify-content:space-between;">
                <div>🛡️ <strong>Resposta original guardada.</strong> O que cada professor enviou fica salvo à parte. Os ajustes da gestão
                (aqui ou no painel do gerador) mudam só a disponibilidade usada pelo gerador. A original não muda e pode ser restaurada.
                <div style="font-size:12px; color:var(--text-muted); margin-top:2px;">{len(dp["originais"])} original(is) guardada(s) ·
                <strong>{len(alterados)}</strong> ajustada(s) pela gestão{f" · {sem_original} preenchida(s) pela gestão (sem original)" if sem_original else ""}</div></div>
                {botao}
            </div>
            {aviso_aberta}
        </div>"""


def _opcoes_incluir(coleta, dp: dict) -> list:
    """Usuários do sistema que NÃO estão na lista da coleta (para incluir manualmente)."""
    conn = _db()
    ja = {r["professor_id"] for r in dp["respostas"]} | {p["id"] for p in dp["pendentes"]} | {d["id"] for d in dp["dispensados"]}
    linhas = conn.execute("""SELECT id, nome, email, papel, COALESCE(status, 'ativo') AS status FROM professores
                             WHERE email NOT LIKE '%@ensaio.local' ORDER BY nome COLLATE NOCASE""").fetchall()
    conn.close()
    return [r for r in linhas if r["id"] not in ja]


def _form_incluir_professor_html(opcoes: list, coleta_id: int) -> str:
    rot_papel = {"docente": "docente", "gestao": "gestão", "apoio": "apoio", "orientacao": "orientação"}
    ops = "".join(
        f'<option value="{r["id"]}">{_e(r["nome"])}'
        f'{" — " + _e(r["email"]) if r["email"] and not str(r["email"]).endswith("@horario.local") else ""}'
        f' ({rot_papel.get(r["papel"] or "", r["papel"] or "sem papel")}{", " + _e(r["status"]) if r["status"] != "ativo" else ""})</option>'
        for r in opcoes)
    return f"""
        <details class="card" style="padding:14px 16px; margin-bottom:16px;">
            <summary style="cursor:pointer; font-weight:600;">➕ Incluir professor manualmente na coleta</summary>
            <p style="font-size:12px; color:var(--text-muted); margin:8px 0;">Para quem não aparece na lista: professor novo que ainda não tem acesso ao
            sistema, gestor ou outro usuário que também dá aula etc. Depois de incluir, abre o formulário para você preencher a disponibilidade dele(a).</p>
            <form method="post" action="/horarios/coletas/{coleta_id}/incluir-professor" style="display:flex; flex-direction:column; gap:10px; max-width:560px;">
                <label style="margin:0;">Usuário que já existe no sistema
                    <select name="professor_id" style="width:100%;"><option value="">— escolher —</option>{ops}</select>
                </label>
                <div style="font-size:12px; font-weight:600; color:var(--text-muted);">— ou — professor novo (ainda sem acesso ao sistema)</div>
                <label style="margin:0;">Nome completo<input type="text" name="nome" placeholder="Ex.: Maria da Silva Souza"></label>
                <label style="margin:0;">E-mail institucional (opcional)<input type="email" name="email" placeholder="nome@smevr.com.br">
                    <span style="font-size:11px; color:var(--text-muted);">Com e-mail: quando ele(a) entrar no sistema com esse e-mail, já cai neste cadastro
                    (aprovar em Usuários). Sem e-mail: cadastro só para o horário, sem acesso ao sistema.</span></label>
                <div><button type="submit" class="btn btn-primary">➕ Incluir e preencher disponibilidade</button></div>
            </form>
        </details>"""


@router.post("/horarios/coletas/{coleta_id}/incluir-professor")
async def gestao_incluir_professor(request: Request, coleta_id: int):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão inclui professores na coleta.")
    form = await request.form()
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id)
    if not coleta:
        conn.close()
        return RedirectResponse("/horarios/disponibilidade/painel", status_code=303)
    painel = f"/horarios/disponibilidade/painel?coleta_id={coleta_id}"
    pid = None
    escolhido = str(form.get("professor_id") or "").strip()
    nome = " ".join(str(form.get("nome") or "").split())
    email = str(form.get("email") or "").strip().lower()
    if escolhido.isdigit():
        row = conn.execute("SELECT id FROM professores WHERE id = ?", (int(escolhido),)).fetchone()
        pid = row["id"] if row else None
    elif nome:
        if email:
            if "@" not in email or " " in email or len(email) > 200:
                conn.close()
                return RedirectResponse(painel + "&msg=erro_email", status_code=303)
            row = conn.execute("SELECT id FROM professores WHERE lower(email) = ?", (email,)).fetchone()
            if row:
                pid = row["id"]              # já existia com esse e-mail: usa o cadastro existente
            else:
                pid = conn.execute("INSERT INTO professores (email, nome, is_admin, is_gestor, status, papel) VALUES (?, ?, 0, 0, 'pendente', 'docente')",
                                   (email, nome)).lastrowid
        else:
            slug = "".join(c for c in _norm(nome).replace(" ", ".") if c.isalnum() or c == ".")[:40] or "professor"
            email_fict = f"sem-login.{_uuid.uuid4().hex[:6]}.{slug}@horario.local"
            pid = conn.execute("INSERT INTO professores (email, nome, is_admin, is_gestor, status, papel) VALUES (?, ?, 0, 0, 'bloqueado', 'docente')",
                               (email_fict, nome)).lastrowid
    if not pid:
        conn.close()
        return RedirectResponse(painel + "&msg=erro_incluir", status_code=303)
    conn.execute("INSERT OR IGNORE INTO horario_coleta_inclusoes (coleta_id, professor_id, criado_por) VALUES (?, ?, ?)",
                 (coleta_id, pid, prof["id"]))
    conn.execute("DELETE FROM horario_coleta_dispensas WHERE coleta_id = ? AND professor_id = ?", (coleta_id, pid))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/professor/{pid}?coleta_id={coleta_id}&incluido=1", status_code=303)


def _restaurar_original(conn, coleta_id: int, professor_id: int) -> bool:
    orig = _originais(conn, coleta_id).get(professor_id)
    if not orig:
        return False
    dados = {c: orig.get(c) for c in COLUNAS_ORIGINAL if c != "atualizado_em"}
    # Volta exatamente o que o professor enviou; registra como dele (não é ajuste da gestão).
    _salvar(conn, coleta_id, professor_id, dados, atualizado_por=professor_id, original=False)
    if orig.get("atualizado_em"):
        conn.execute("UPDATE horario_disponibilidade SET atualizado_em = ? WHERE coleta_id = ? AND professor_id = ?",
                     (orig["atualizado_em"], coleta_id, professor_id))
    conn.execute("DELETE FROM horario_coleta_dispensas WHERE coleta_id = ? AND professor_id = ?", (coleta_id, professor_id))
    return True


@router.post("/horarios/disponibilidade/professor/{professor_id}/restaurar-original")
def gestao_restaurar_original(request: Request, professor_id: int, coleta_id: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão pode restaurar respostas.")
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id)
    ok = bool(coleta) and _restaurar_original(conn, coleta["id"], professor_id)
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg={'restaurada' if ok else 'sem_original'}", status_code=303)


@router.post("/horarios/coletas/{coleta_id}/restaurar-originais")
def gestao_restaurar_todas(request: Request, coleta_id: int):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão pode restaurar respostas.")
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id)
    if coleta:
        atuais = {r["professor_id"]: r for r in conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ?", (coleta_id,)).fetchall()}
        for pid, orig in _originais(conn, coleta_id).items():
            if _difere_da_original(atuais.get(pid), orig):
                _restaurar_original(conn, coleta_id, pid)
        conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=restauradas", status_code=303)


def _form_nova_coleta_html() -> str:
    ano_sugerido = _hoje().year + 1
    return f"""
        <details class="card" style="padding:14px 16px; margin-bottom:16px;">
            <summary style="cursor:pointer; font-weight:600;">➕ Criar coleta para outro ano letivo</summary>
            <form method="post" action="/horarios/coletas/nova" style="display:flex; flex-wrap:wrap; gap:10px; align-items:flex-end; margin-top:10px;">
                <label style="margin:0;">Ano letivo<input type="number" name="ano_letivo" value="{ano_sugerido}" min="2025" max="2100" required style="width:110px;"></label>
                <label style="margin:0;">Início<input type="date" name="data_inicio" required></label>
                <label style="margin:0;">Fim<input type="date" name="data_fim" required></label>
                <button type="submit" class="btn">Criar coleta</button>
            </form>
        </details>"""


# ---------- gestão: preencher/editar a resposta de um professor ----------

@router.get("/horarios/disponibilidade/professor/{professor_id}", response_class=HTMLResponse)
def gestao_form_professor(request: Request, professor_id: int, coleta_id: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão pode editar a disponibilidade de outro professor.")
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id) or _coleta_atual(conn)
    alvo = conn.execute("SELECT id, nome FROM professores WHERE id = ?", (professor_id,)).fetchone()
    if not coleta or not alvo:
        conn.close()
        return RedirectResponse("/horarios/disponibilidade/painel", status_code=303)
    resp = conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ? AND professor_id = ?",
                        (coleta["id"], professor_id)).fetchone()
    conn.close()
    return _render_form_gestao(request, coleta, alvo, dict(resp) if resp else None, [],
                               incluido=bool(request.query_params.get("incluido")))


def _caixa_original_html(coleta, alvo, dados) -> str:
    """No formulário da gestão: mostra a resposta ORIGINAL do professor, se for diferente."""
    conn = _db()
    orig = _originais(conn, coleta["id"]).get(alvo["id"])
    conn.close()
    if not orig:
        return ""
    if dados and not _difere_da_original(dados, orig):
        return ('<div style="margin-bottom:12px; font-size:12px; color:#16a34a;">🛡️ Esta é exatamente a resposta que o professor enviou. '
                'Se você mudar e salvar, a original continua guardada e pode ser restaurada no painel.</div>')
    n_mat, n_dup = _contar_blocos(orig)
    return f"""
        <div class="card" style="padding:10px 14px; margin-bottom:14px; font-size:13px; border-left:4px solid #f59e0b;">
            <strong>🛡️ Resposta original do professor</strong> ({ORIGEM_ORIGINAL.get(orig.get("_origem"), "original")} em {_ts_br(orig.get("_salvo_em"))}):
            a disponibilidade abaixo já foi ajustada pela gestão.
            <div style="display:flex; flex-wrap:wrap; gap:14px; align-items:center; margin-top:6px;">
                {_mini_quadro(orig)}
                <div style="font-size:12px; color:var(--text-muted);">{n_mat} bl. matrícula{f" + {n_dup} dupla" if n_dup else ""} ·
                    situação: {_e(orig.get("situacao"))} · {_e(orig.get("disciplina"))}</div>
                <form method="post" action="/horarios/disponibilidade/professor/{alvo["id"]}/restaurar-original?coleta_id={coleta["id"]}"
                      onsubmit="return confirm('Voltar para a resposta ORIGINAL do professor? Os ajustes da gestão serão desfeitos.');">
                    <button type="submit" class="btn" style="padding:3px 10px; font-size:12px;">↩️ Restaurar a original</button></form>
            </div>
        </div>"""


def _render_form_gestao(request, coleta, alvo, dados, erros, incluido: bool = False):
    aviso_incl = ('<div style="background:#ecfdf5; color:#047857; border:1px solid #10b981; padding:10px 14px; border-radius:6px; margin-bottom:14px; font-size:13px;">'
                  'Professor incluído na coleta. Preencha a disponibilidade e salve. Ele(a) passa a aparecer no painel e pode receber aulas na configuração do horário.</div>'
                  if incluido else "")
    conteudo = f"""
        <div class="page-header">
            <h1>✏️ Disponibilidade de {_e(alvo["nome"])}</h1>
            <p class="subtitle">Coleta {coleta["ano_letivo"]} · <a href="/horarios/disponibilidade/painel?coleta_id={coleta["id"]}">← voltar ao painel</a></p>
        </div>
        {aviso_incl}{_caixa_original_html(coleta, alvo, dados)}
        {_form_html(f'/horarios/disponibilidade/professor/{alvo["id"]}?coleta_id={coleta["id"]}', coleta, dados, erros,
                    alvo["nome"], True, "💾 Salvar disponibilidade")}"""
    return _pagina(request, "Editar disponibilidade", conteudo, "horarios-painel")


@router.post("/horarios/disponibilidade/professor/{professor_id}/excluir")
def gestao_excluir_resposta(request: Request, professor_id: int, coleta_id: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão pode excluir respostas.")
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id)
    if coleta:
        conn.execute("DELETE FROM horario_disponibilidade WHERE coleta_id = ? AND professor_id = ?", (coleta["id"], professor_id))
        conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=excluida", status_code=303)


@router.post("/horarios/disponibilidade/professor/{professor_id}/dispensar")
def gestao_dispensar(request: Request, professor_id: int, coleta_id: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão pode dispensar professores da coleta.")
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id)
    if coleta:
        conn.execute("INSERT OR IGNORE INTO horario_coleta_dispensas (coleta_id, professor_id) VALUES (?, ?)", (coleta["id"], professor_id))
        conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=dispensado", status_code=303)


@router.post("/horarios/disponibilidade/professor/{professor_id}/reincluir")
def gestao_reincluir(request: Request, professor_id: int, coleta_id: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão pode alterar a lista da coleta.")
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id)
    if coleta:
        conn.execute("DELETE FROM horario_coleta_dispensas WHERE coleta_id = ? AND professor_id = ?", (coleta["id"], professor_id))
        conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=reincluido", status_code=303)


# Rota genérica de salvar fica DEPOIS das específicas (/excluir, /dispensar, /reincluir).
@router.post("/horarios/disponibilidade/professor/{professor_id}", response_class=HTMLResponse)
async def gestao_salvar_professor(request: Request, professor_id: int, coleta_id: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão pode editar a disponibilidade de outro professor.")
    form = await request.form()
    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id)
    alvo = conn.execute("SELECT id, nome FROM professores WHERE id = ?", (professor_id,)).fetchone()
    if not coleta or not alvo:
        conn.close()
        return RedirectResponse("/horarios/disponibilidade/painel", status_code=303)
    dados = _ler_formulario(form)
    erros = _validar(dados, exigir_justificativa=False)
    if erros:
        conn.close()
        return _render_form_gestao(request, coleta, alvo, dados, erros)
    _salvar(conn, coleta["id"], professor_id, dados, atualizado_por=prof["id"])
    conn.execute("DELETE FROM horario_coleta_dispensas WHERE coleta_id = ? AND professor_id = ?", (coleta["id"], professor_id))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta['id']}&msg=salva", status_code=303)


# ---------- gestão: período, encerrar, reabrir, nova coleta ----------

def _datas_validas(inicio: str, fim: str) -> bool:
    try:
        return datetime.strptime(inicio, "%Y-%m-%d") <= datetime.strptime(fim, "%Y-%m-%d")
    except (ValueError, TypeError):
        return False


@router.post("/horarios/coletas/nova")
async def gestao_nova_coleta(request: Request):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão cria coletas.")
    form = await request.form()
    inicio, fim = (form.get("data_inicio") or "").strip(), (form.get("data_fim") or "").strip()
    try:
        ano = int(form.get("ano_letivo") or 0)
    except ValueError:
        ano = 0
    if not _datas_validas(inicio, fim) or ano < 2000:
        return RedirectResponse("/horarios/disponibilidade/painel?msg=erro_datas", status_code=303)
    conn = _db()
    cur = conn.execute("INSERT OR IGNORE INTO horario_coletas (ano_letivo, data_inicio, data_fim) VALUES (?, ?, ?)", (ano, inicio, fim))
    conn.commit()
    criou = cur.rowcount > 0
    nova = conn.execute("SELECT id FROM horario_coletas WHERE ano_letivo = ?", (ano,)).fetchone()
    conn.close()
    if not criou:
        return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={nova['id']}&msg=erro_ano", status_code=303)
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={nova['id']}&msg=criada", status_code=303)


@router.post("/horarios/coletas/{coleta_id}/periodo")
async def gestao_periodo(request: Request, coleta_id: int):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão altera o período da coleta.")
    form = await request.form()
    inicio, fim = (form.get("data_inicio") or "").strip(), (form.get("data_fim") or "").strip()
    if not _datas_validas(inicio, fim):
        return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=erro_datas", status_code=303)
    conn = _db()
    conn.execute("UPDATE horario_coletas SET data_inicio = ?, data_fim = ? WHERE id = ?", (inicio, fim, coleta_id))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=periodo", status_code=303)


@router.post("/horarios/coletas/{coleta_id}/encerrar")
def gestao_encerrar(request: Request, coleta_id: int):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão encerra a coleta.")
    conn = _db()
    conn.execute("UPDATE horario_coletas SET encerrada = 1 WHERE id = ?", (coleta_id,))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=encerrada", status_code=303)


@router.post("/horarios/coletas/{coleta_id}/reabrir")
def gestao_reabrir(request: Request, coleta_id: int):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão reabre a coleta.")
    conn = _db()
    conn.execute("UPDATE horario_coletas SET encerrada = 0 WHERE id = ?", (coleta_id,))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/disponibilidade/painel?coleta_id={coleta_id}&msg=reaberta", status_code=303)


# ---------- exportação Excel ----------

@router.get("/horarios/disponibilidade/exportar")
def exportar_disponibilidade(request: Request, coleta_id: str = ""):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return _acesso_negado(request, "Apenas a gestão exporta as respostas.")
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    conn = _db()
    coleta = _coleta_por_id(conn, coleta_id) or _coleta_atual(conn)
    if not coleta:
        conn.close()
        return RedirectResponse("/horarios/disponibilidade/painel", status_code=303)
    dp = _dados_painel(conn, coleta)
    conn.close()

    wb = Workbook()
    negrito = Font(bold=True, color="FFFFFF")
    fundo = PatternFill("solid", fgColor="2563EB")

    ws = wb.active
    ws.title = "Respostas"
    # Mesmas colunas da planilha do Google Forms, mais algumas úteis.
    cab = ["Última atualização", "Nome", "E-mail", "Situação funcional", "Disciplina",
           "Possui interesse em dupla regência?", "Quantos blocos de dupla? (aulas)",
           "Disponibilidade [Manhã]", "Disponibilidade [Tarde]", "Total de turnos",
           "Blocos de matrícula", "Blocos de dupla regência",
           "Fora das diretrizes", "Observações gerais", "Preenchido por"]
    ws.append(cab)
    for r in dp["respostas"]:
        por = "" if (not r["atualizado_por"] or r["atualizado_por"] == r["professor_id"]) else (r["atualizado_por_nome"] or "gestão")
        ws.append([
            _ts_br(r["atualizado_em"]), r["professor_nome"], r["professor_email"], r["situacao"], r["disciplina"],
            "Sim" if r["dupla_interesse"] else "Não",
            (f'{r["dupla_tempos"] // 2} ({r["dupla_tempos"]} aulas)' if r["dupla_interesse"] else 0),
            ", ".join(_dias_do_turno(r, "m")), ", ".join(_dias_do_turno(r, "t")), len(_turnos_marcados(r)),
            *_contar_blocos(r),
            " | ".join(_avaliar_diretrizes(dict(r))), r["observacoes"] or "", por,
        ])
    larguras = [18, 34, 30, 18, 18, 14, 14, 34, 34, 10, 12, 12, 50, 60, 22]
    for i, w in enumerate(larguras, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for c in ws[1]:
        c.font, c.fill = negrito, fundo
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.freeze_panes = "C2"

    ws2 = wb.create_sheet("Por turno")
    ws2.append(["Turno"] + [nome for _, nome in DIAS])
    for t, nome_t in TURNOS:
        ws2.append([nome_t] + [dp["contagem"][f"{d}_{t}"] for d, _ in DIAS])
    for c in ws2[1]:
        c.font, c.fill = negrito, fundo

    # Disponibilidade por bloco: uma linha por professor, uma coluna por bloco (M = matrícula, D = dupla)
    ws4 = wb.create_sheet("Por bloco")
    ws4.append(["Nome"] + [f"{nome[:3]} {nome_k[0]}{b}º" for d, nome in DIAS for k, nome_k in TURNOS for b in (1, 2, 3)])
    verde, roxo = PatternFill("solid", fgColor="BBF7D0"), PatternFill("solid", fgColor="DDD6FE")
    for r in dp["respostas"]:
        e = _blocos_de(r)
        ws4.append([r["professor_nome"]] + [["", "M", "D"][e[c]] for c in CELULAS])
        for j, c in enumerate(CELULAS, start=2):
            if e[c]:
                ws4.cell(ws4.max_row, j).fill = verde if e[c] == 1 else roxo
                ws4.cell(ws4.max_row, j).alignment = Alignment(horizontal="center")
    ws4.column_dimensions["A"].width = 34
    for j in range(2, len(CELULAS) + 2):
        ws4.column_dimensions[ws4.cell(1, j).column_letter].width = 7
    for c in ws4[1]:
        c.font, c.fill = negrito, fundo
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    ws4.freeze_panes = "B2"

    # Originais: o que cada professor ENVIOU (cópia de segurança), para comparar com "Por bloco".
    ws5 = wb.create_sheet("Originais (professores)")
    ws5.append(["Nome", "Situação", "Enviada em"] + [f"{nome[:3]} {nome_k[0]}{b}º" for d, nome in DIAS for k, nome_k in TURNOS for b in (1, 2, 3)])
    resp_por = {r["professor_id"]: r for r in dp["respostas"]}
    conn = _db()
    nomes_p = {r["id"]: r["nome"] for r in conn.execute("SELECT id, nome FROM professores").fetchall()}
    conn.close()
    for pid_o, orig in sorted(dp["originais"].items(), key=lambda kv: (nomes_p.get(kv[0]) or "").lower()):
        e = _blocos_de(orig)
        sit = "ajustada pela gestão" if _difere_da_original(resp_por.get(pid_o), orig) else "igual à atual"
        ws5.append([nomes_p.get(pid_o, "?"), sit, _ts_br(orig.get("_salvo_em"))] + [["", "M", "D"][e[c]] for c in CELULAS])
        for j, c in enumerate(CELULAS, start=4):
            if e[c]:
                ws5.cell(ws5.max_row, j).fill = verde if e[c] == 1 else roxo
                ws5.cell(ws5.max_row, j).alignment = Alignment(horizontal="center")
    ws5.column_dimensions["A"].width = 34
    ws5.column_dimensions["B"].width = 20
    ws5.column_dimensions["C"].width = 17
    for j in range(4, len(CELULAS) + 4):
        ws5.column_dimensions[ws5.cell(1, j).column_letter].width = 7
    for c in ws5[1]:
        c.font, c.fill = negrito, fundo
        c.alignment = Alignment(wrap_text=True, horizontal="center")
    ws5.freeze_panes = "D2"

    ws3 = wb.create_sheet("Pendentes")
    ws3.append(["Nome", "E-mail"])
    for p in dp["pendentes"]:
        ws3.append([p["nome"], p["email"]])
    ws3.column_dimensions["A"].width = 36
    ws3.column_dimensions["B"].width = 34
    for c in ws3[1]:
        c.font, c.fill = negrito, fundo

    saida = BytesIO()
    wb.save(saida)
    saida.seek(0)
    nome_arq = f"disponibilidade_horario_{coleta['ano_letivo']}.xlsx"
    return StreamingResponse(
        saida, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{nome_arq}"'},
    )


# ==========================================
#  CONFIGURAÇÃO DO HORÁRIO (Fase 1, 2ª entrega — 01/11/2026)
# ==========================================
# Tudo o que o gerador vai precisar, por ano letivo:
#   tempos (3 blocos geminados por turno) · componentes e matriz · turmas e turnos ·
#   quem dá cada componente em cada turma · professor de Educação Digital por turno.
# E o relatório de viabilidade, que confere se a conta fecha ANTES de gerar.

NOME_TURNO = {"m": "Manhã", "t": "Tarde"}
BLOCOS_POR_TURNO = 3          # 6 tempos por turno = 3 blocos geminados
BLOCOS_SEMANA = 15            # 5 dias × 3 blocos
BLOCOS_PLANEJAMENTO = 2       # 4 tempos de planejamento = 2 blocos
DIAS_PLANEJAMENTO = ("ter", "qua", "qui")

# Início de cada bloco, conforme o horário de 2026 do Urânia (o fim fica em branco
# até a gestão preencher — só aparece na impressão).
BLOCOS_PADRAO = {("m", 1): "07:00", ("m", 2): "08:30", ("m", 3): "10:20",
                 ("t", 1): "13:00", ("t", 2): "14:30", ("t", 3): "16:20"}

# Matriz curricular da escola (Felipe, 01/11/2026). Colunas: nome, tempos por semana,
# disciplina no boletim, disciplina na coleta de disponibilidade, anos com Educação Digital.
MATRIZ_PADRAO = [
    ("Língua Portuguesa", 4, "Português", "Português", "6,7"),
    ("Produção de Texto", 2, "Português", "Português", ""),
    ("Álgebra", 4, "Matemática", "Matemática", "8,9"),
    ("Geometria", 2, "Matemática", "Matemática", ""),
    ("História", 4, "História", "História", ""),
    ("Geografia", 4, "Geografia", "Geografia", ""),
    ("Ciências", 4, "Ciências", "Ciências", ""),
    ("Educação Física", 2, "Ed. Física", "Educação Física", ""),
    ("Inglês", 2, "Inglês", "Inglês", ""),
    ("Arte", 2, "Arte", "Arte", ""),
]

# As três formas de dividir os anos em dois pares para a Educação Digital quinzenal.
PARES_ED = [((6, 7), (8, 9)), ((6, 8), (7, 9)), ((6, 9), (7, 8))]


def _ano_config(conn, ano: str = "") -> int:
    """Ano letivo das telas de configuração: o da URL, senão o da coleta mais recente."""
    if str(ano).strip().isdigit():
        return int(ano)
    coleta = _coleta_atual(conn)
    return coleta["ano_letivo"] if coleta else _hoje().year + 1


def _garantir_config(conn, ano: int):
    """Na primeira vez que a gestão abre a configuração de um ano, cria os blocos e a
    matriz padrão. Só cria o que ainda não existe — nunca altera nem mescla nada."""
    tem_blocos = conn.execute("SELECT COUNT(*) AS c FROM horario_blocos WHERE ano_letivo = ?", (ano,)).fetchone()["c"]
    if not tem_blocos:
        for (turno, bloco), inicio in BLOCOS_PADRAO.items():
            conn.execute("INSERT OR IGNORE INTO horario_blocos (ano_letivo, turno, bloco, inicio, fim) VALUES (?, ?, ?, ?, '')",
                         (ano, turno, bloco, inicio))
    tem_comp = conn.execute("SELECT COUNT(*) AS c FROM horario_componentes WHERE ano_letivo = ?", (ano,)).fetchone()["c"]
    if not tem_comp:
        for ordem, (nome, tempos, disc_bol, area, ed) in enumerate(MATRIZ_PADRAO, start=1):
            conn.execute("""INSERT OR IGNORE INTO horario_componentes
                            (ano_letivo, nome, tempos_semana, disciplina_boletim, area_coleta, ed_anos, ordem)
                            VALUES (?, ?, ?, ?, ?, ?, ?)""", (ano, nome, tempos, disc_bol, area, ed, ordem))
    conn.commit()


# Planejamento fora do quadro de aulas: a escola cadastra à mão, quase sempre no
# contraturno (Felipe, 01/11/2026). A opção continua na aba Tempos, desmarcada.
PARAMETROS_PADRAO = {"planejamento_no_horario": "0"}


def _parametro(conn, ano: int, chave: str) -> str:
    r = conn.execute("SELECT valor FROM horario_parametros WHERE ano_letivo = ? AND chave = ?", (ano, chave)).fetchone()
    return r["valor"] if r and r["valor"] is not None else PARAMETROS_PADRAO.get(chave, "")


def _definir_parametro(conn, ano: int, chave: str, valor: str):
    conn.execute("""INSERT INTO horario_parametros (ano_letivo, chave, valor) VALUES (?, ?, ?)
                    ON CONFLICT(ano_letivo, chave) DO UPDATE SET valor = excluded.valor""", (ano, chave, valor))


def _componentes(conn, ano: int) -> list:
    return conn.execute("SELECT * FROM horario_componentes WHERE ano_letivo = ? ORDER BY ordem, id", (ano,)).fetchall()


def _turmas(conn, ano: int) -> list:
    return conn.execute("SELECT * FROM horario_turmas WHERE ano_letivo = ? ORDER BY turno, nome", (ano,)).fetchall()


def _atribuicoes(conn, ano: int) -> dict:
    linhas = conn.execute("""
        SELECT a.turma_id, a.componente_id, a.professor_id FROM horario_atribuicoes a
        JOIN horario_turmas t ON t.id = a.turma_id WHERE t.ano_letivo = ?""", (ano,)).fetchall()
    return {(r["turma_id"], r["componente_id"]): r["professor_id"] for r in linhas}


def _ed_professores(conn, ano: int) -> dict:
    linhas = conn.execute("SELECT turno, professor_id FROM horario_ed_professores WHERE ano_letivo = ?", (ano,)).fetchall()
    return {r["turno"]: r["professor_id"] for r in linhas}


def _coleta_do_ano(conn, ano: int):
    return conn.execute("SELECT * FROM horario_coletas WHERE ano_letivo = ?", (ano,)).fetchone()


def _disponibilidades(conn, ano: int) -> dict:
    coleta = _coleta_do_ano(conn, ano)
    if not coleta:
        return {}
    linhas = conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ?", (coleta["id"],)).fetchall()
    return {r["professor_id"]: r for r in linhas}


def _professores_opcoes(conn, ano: int) -> list:
    """Professores que podem receber aulas: docentes ativos, quem respondeu a coleta do
    ano e quem já tem aula atribuída. Cada um com a disciplina informada na coleta."""
    disp = _disponibilidades(conn, ano)
    ids_extra = set(disp.keys()) | set(_atribuicoes(conn, ano).values()) | set(_ed_professores(conn, ano).values())
    coleta_ano = _coleta_do_ano(conn, ano)
    if coleta_ano:     # incluídos manualmente na coleta (12/11/2026), mesmo antes de preencher
        ids_extra |= {r["professor_id"] for r in conn.execute(
            "SELECT professor_id FROM horario_coleta_inclusoes WHERE coleta_id = ?", (coleta_ano["id"],)).fetchall()}
    linhas = conn.execute("""SELECT id, nome FROM professores
                             WHERE (COALESCE(status, 'ativo') = 'ativo' AND papel = 'docente')""").fetchall()
    profs = {r["id"]: r["nome"] for r in linhas}
    if ids_extra:
        marcadores = ",".join("?" for _ in ids_extra)
        for r in conn.execute(f"SELECT id, nome FROM professores WHERE id IN ({marcadores})", list(ids_extra)).fetchall():
            profs[r["id"]] = r["nome"]
    saida = [{"id": pid, "nome": nome, "area": (disp[pid]["disciplina"] if pid in disp else "")} for pid, nome in profs.items()]
    return sorted(saida, key=lambda p: (p["nome"] or "").lower())


def _pl(n: int, singular: str, plural: str) -> str:
    return f"{n} {singular if n == 1 else plural}"


def _nomes_curtos(profs: list) -> dict:
    """Nome + último sobrenome para caber na grade (ex.: "Eriwelton Lopes Ferraz" → "Eriwelton Ferraz").
    Se dois professores ficariam com o mesmo nome curto, os dois aparecem com o nome completo."""
    curto = {}
    for p in profs:
        partes = (p["nome"] or "").split()
        curto[p["id"]] = f"{partes[0]} {partes[-1]}" if len(partes) > 2 else (p["nome"] or "")
    contagem = {}
    for v in curto.values():
        contagem[v] = contagem.get(v, 0) + 1
    return {pid: (v if contagem[v] == 1 else next(p["nome"] for p in profs if p["id"] == pid)) for pid, v in curto.items()}


def _anos_ed(componente) -> set:
    return {int(x) for x in (componente["ed_anos"] or "").split(",") if x.strip().isdigit()}


def _blocos_comp(componente) -> int:
    return int(componente["tempos_semana"] or 0) // 2


def _abas_config(ativa: str, ano: int) -> str:
    abas = [
        ("resumo", "📋 Resumo", "/horarios/configuracao"),
        ("tempos", "⏰ Tempos", "/horarios/configuracao/tempos"),
        ("componentes", "📚 Componentes e matriz", "/horarios/configuracao/componentes"),
        ("turmas", "👥 Turmas", "/horarios/configuracao/turmas"),
        ("atribuicoes", "🔗 Quem dá cada aula", "/horarios/configuracao/atribuicoes"),
        ("viabilidade", "🔎 Viabilidade", "/horarios/configuracao/viabilidade"),
        ("geracao", "🚀 Gerar horário", "/horarios/geracao"),
        ("final", "📋 Horário final", "/horarios/final"),
        ("importar", "📥 Importar ensaio", "/horarios/importar"),
    ]
    links = ""
    for chave, rotulo, href in abas:
        estilo = ("background:#0f766e; color:white; border-color:#0f766e;" if chave == ativa else "")
        links += f'<a href="{href}?ano={ano}" class="btn" style="margin:0 6px 6px 0; {estilo}">{rotulo}</a>'
    # Seletor de ano letivo (aparece quando existe mais de um ano com dados — ex.: um ensaio)
    seletor = ""
    try:
        conn = _db()
        anos = sorted({r[0] for r in conn.execute("SELECT ano_letivo FROM horario_turmas UNION SELECT ano_letivo FROM horario_coletas "
                                                    "UNION SELECT ano_letivo FROM horario_versoes").fetchall()} | {ano}, reverse=True)
        conn.close()
        if len(anos) > 1:
            opts = "".join(f'<option value="{a}"{" selected" if a == ano else ""}>{a}</option>' for a in anos)
            seletor = (f'<label style="margin:0 0 6px auto; display:flex; gap:6px; align-items:center; font-size:13px;">Ano letivo'
                       f'<select style="width:100px;" onchange="location.href=location.pathname + \'?ano=\' + this.value">{opts}</select></label>')
    except Exception:
        seletor = ""
    return f'<div style="display:flex; flex-wrap:wrap; align-items:center; margin-bottom:16px;">{links}{seletor}</div>'


def _cabecalho_config(titulo: str, subtitulo: str, ativa: str, ano: int, msg_html: str = "") -> str:
    return f"""
        <div class="page-header">
            <h1>{titulo} <span style="font-size:15px; color:var(--text-muted); font-weight:500;">· Horário {ano}</span></h1>
            <p class="subtitle">{subtitulo}</p>
        </div>
        {_abas_config(ativa, ano)}
        {msg_html}"""


def _msg_box(texto: str, erro: bool = False) -> str:
    if not texto:
        return ""
    cor = ("background:var(--red-bg,#fef2f2); color:var(--red,#b91c1c); border:1px solid var(--red,#b91c1c);" if erro
           else "background:#ecfdf5; color:#047857; border:1px solid #10b981;")
    return f'<div style="{cor} padding:10px 14px; border-radius:6px; margin-bottom:14px; font-size:13px;">{texto}</div>'


def _exige_gestao(request: Request):
    prof = _ctx["get_prof"](request)
    if not _eh_gestao(prof):
        return None, _acesso_negado(request, "Apenas a gestão acessa a configuração do horário.")
    return prof, None


# ---------- Resumo (página central) ----------

@router.get("/horarios/configuracao", response_class=HTMLResponse)
def config_resumo(request: Request, ano: str = "", msg: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    comps = _componentes(conn, ano_i)
    turmas = _turmas(conn, ano_i)
    atrib = _atribuicoes(conn, ano_i)
    ed = _ed_professores(conn, ano_i)
    disp = _disponibilidades(conn, ano_i)
    analise = _analisar_viabilidade(conn, ano_i)
    conn.close()

    soma_tempos = sum(int(c["tempos_semana"] or 0) for c in comps)
    celulas = len(turmas) * len(comps)
    preenchidas = sum(1 for t in turmas for c in comps if (t["id"], c["id"]) in atrib)
    n_m = sum(1 for t in turmas if t["turno"] == "m")
    n_t = len(turmas) - n_m

    def item(ok, titulo, detalhe, href):
        icone = "✅" if ok is True else ("❌" if ok == "erro" else ("⚠️" if ok is None else "⬜"))
        return (f'<a href="{href}?ano={ano_i}" class="card" style="display:flex; gap:14px; align-items:center; padding:14px 16px; '
                f'margin-bottom:10px; text-decoration:none; color:inherit;"><span style="font-size:22px;">{icone}</span>'
                f'<span><strong>{titulo}</strong><br><span style="font-size:13px; color:var(--text-muted);">{detalhe}</span></span></a>')

    problemas = analise["n_erros"]
    lista = (
        item(len(disp) > 0 or None, "1. Disponibilidade dos professores", f"{len(disp)} resposta(s) na coleta de {ano_i}.", "/horarios/disponibilidade/painel")
        + item(True, "2. Tempos", "3 blocos geminados por turno (1º-2º, 3º-4º, 5º-6º tempos).", "/horarios/configuracao/tempos")
        + item(soma_tempos == BLOCOS_SEMANA * 2 or None, "3. Componentes e matriz",
               f"{len(comps)} componentes, {soma_tempos} tempos por semana" + ("" if soma_tempos == 30 else " — o esperado é 30"), "/horarios/configuracao/componentes")
        + item(bool(turmas) or False, "4. Turmas", f"{len(turmas)} turma(s): {n_m} de manhã, {n_t} à tarde." if turmas else "Nenhuma turma cadastrada ainda.", "/horarios/configuracao/turmas")
        + item((celulas > 0 and preenchidas == celulas and len(ed) == len({t["turno"] for t in turmas})) or (None if preenchidas else False),
               "5. Quem dá cada aula", f"{preenchidas} de {celulas} aulas com professor · Educação Digital: "
               + (", ".join(f"{NOME_TURNO[k]} ✓" for k in sorted(ed)) or "nenhum professor definido"), "/horarios/configuracao/atribuicoes")
        + item((True if problemas == 0 else "erro") if turmas else False, "6. Viabilidade",
               ("Nenhum impedimento encontrado." if problemas == 0 else f"{problemas} impedimento(s) para resolver antes de gerar.") if turmas else "Aparece depois de cadastrar turmas e aulas.",
               "/horarios/configuracao/viabilidade")
    )
    msg_box = _msg_box("✅ Ensaio importado. Confira a viabilidade, defina o professor de Educação Digital de cada turno em “Quem dá cada aula” "
                       "(o horário do Urânia não mostra) e gere o horário. O horário do Urânia ficou guardado como versão, para comparar." if msg == "importado" else "")
    conteudo = _cabecalho_config("⚙️ Configuração do horário", "Preencha na ordem. Quando tudo estiver ✅, o horário poderá ser gerado.", "resumo", ano_i, msg_box) + f"""
        {lista}
        <a href="/horarios/geracao?ano={ano_i}" class="card" style="display:flex; gap:14px; align-items:center; padding:14px 16px; margin-top:6px;
           text-decoration:none; color:white; background:linear-gradient(135deg,#0f766e,#0891b2); border:none;">
            <span style="font-size:22px;">🚀</span>
            <span><strong>7. Gerar o horário</strong><br><span style="font-size:13px; opacity:.9;">Monta o horário automaticamente e mostra o que impede, se não fechar.</span></span>
        </a>"""
    return _pagina(request, "Configuração do horário", conteudo, "horarios-config")


# ---------- Tempos ----------

@router.get("/horarios/configuracao/tempos", response_class=HTMLResponse)
def config_tempos(request: Request, ano: str = "", msg: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    blocos = {(r["turno"], r["bloco"]): r for r in conn.execute("SELECT * FROM horario_blocos WHERE ano_letivo = ?", (ano_i,)).fetchall()}
    plan_no_horario = _parametro(conn, ano_i, "planejamento_no_horario") == "1"
    conn.close()
    linhas = ""
    for turno in ("m", "t"):
        for b in range(1, BLOCOS_POR_TURNO + 1):
            r = blocos.get((turno, b))
            ini = _e(r["inicio"]) if r else ""
            fim = _e(r["fim"]) if r else ""
            linhas += f"""<tr style="border-top:1px solid var(--border);">
                <td style="padding:8px; font-weight:600;">{NOME_TURNO[turno]}</td>
                <td style="padding:8px;">{b}º bloco <span style="color:var(--text-muted); font-size:12px;">({2*b-1}º e {2*b}º tempos)</span></td>
                <td style="padding:8px;"><input type="time" name="ini_{turno}_{b}" value="{ini}" style="width:130px;"></td>
                <td style="padding:8px;"><input type="time" name="fim_{turno}_{b}" value="{fim}" style="width:130px;"></td>
            </tr>"""
    conteudo = _cabecalho_config("⏰ Tempos", "Cada turno tem 6 tempos, sempre em pares geminados: 3 blocos por dia, 15 por semana. Os horários de relógio só aparecem na impressão.",
                                 "tempos", ano_i, _msg_box("Tempos salvos." if msg == "ok" else "")) + f"""
        <form method="post" action="/horarios/configuracao/tempos?ano={ano_i}" class="card" style="padding:14px 16px;">
            <table style="border-collapse:collapse; font-size:13px;">
                <thead><tr style="background:var(--bg-subtle);"><th style="padding:8px; text-align:left;">Turno</th><th style="padding:8px; text-align:left;">Bloco</th>
                <th style="padding:8px; text-align:left;">Início</th><th style="padding:8px; text-align:left;">Fim</th></tr></thead>
                <tbody>{linhas}</tbody>
            </table>
            <div style="margin-top:16px; padding-top:14px; border-top:1px solid var(--border);">
                <label style="display:flex; gap:8px; align-items:flex-start; font-size:13px; cursor:pointer;">
                    <input type="checkbox" name="planejamento_no_horario" value="1"{" checked" if plan_no_horario else ""} style="width:auto; margin-top:3px;">
                    <span><strong>O planejamento ocupa lugar no horário.</strong> Reservar, para cada professor, 4 tempos de planejamento (2 blocos)
                    dentro dos turnos que ele marcou, em terça, quarta ou quinta.<br>
                    <span style="color:var(--text-muted);">Desmarque se o planejamento é cumprido fora dos turnos de aula informados na coleta.</span></span>
                </label>
            </div>
            <div class="page-actions" style="margin-top:12px;"><button type="submit" class="btn btn-primary">💾 Salvar</button></div>
        </form>"""
    return _pagina(request, "Tempos do horário", conteudo, "horarios-config")


@router.post("/horarios/configuracao/tempos")
async def config_tempos_salvar(request: Request, ano: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    conn = _db()
    ano_i = _ano_config(conn, ano)
    for turno in ("m", "t"):
        for b in range(1, BLOCOS_POR_TURNO + 1):
            ini = (form.get(f"ini_{turno}_{b}") or "").strip()[:5]
            fim = (form.get(f"fim_{turno}_{b}") or "").strip()[:5]
            conn.execute("""INSERT INTO horario_blocos (ano_letivo, turno, bloco, inicio, fim) VALUES (?, ?, ?, ?, ?)
                            ON CONFLICT(ano_letivo, turno, bloco) DO UPDATE SET inicio = excluded.inicio, fim = excluded.fim""",
                         (ano_i, turno, b, ini, fim))
    _definir_parametro(conn, ano_i, "planejamento_no_horario", "1" if form.get("planejamento_no_horario") else "0")
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/configuracao/tempos?ano={ano_i}&msg=ok", status_code=303)


# ---------- Componentes e matriz ----------

@router.get("/horarios/configuracao/componentes", response_class=HTMLResponse)
def config_componentes(request: Request, ano: str = "", msg: str = "", erro: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    comps = _componentes(conn, ano_i)
    conn.close()
    return _render_componentes(request, ano_i, comps, msg, erro)


def _render_componentes(request, ano_i, comps, msg, erro):
    soma = sum(int(c["tempos_semana"] or 0) for c in comps)
    opts_area = lambda atual: "".join(f'<option{" selected" if a == atual else ""}>{a}</option>' for a in DISCIPLINAS if a != "Educação Digital")
    linhas = ""
    for c in comps:
        anos_ed = _anos_ed(c)
        tempos_opts = "".join(f'<option value="{t}"{" selected" if t == int(c["tempos_semana"] or 0) else ""}>{t}</option>' for t in (2, 4, 6, 8))
        caixas_ed = "".join(
            f'<label style="display:inline-flex; gap:3px; align-items:center; margin-right:8px; font-weight:400;">'
            f'<input type="checkbox" name="ed_{c["id"]}_{a}" value="1"{" checked" if a in anos_ed else ""} style="width:auto; margin:0;">{a}º</label>'
            for a in (6, 7, 8, 9))
        linhas += f"""<tr style="border-top:1px solid var(--border);">
            <td style="padding:6px;"><input type="number" name="ordem_{c["id"]}" value="{c["ordem"]}" style="width:60px;"></td>
            <td style="padding:6px;"><input type="text" name="nome_{c["id"]}" value="{_e(c["nome"])}" required style="min-width:160px;"></td>
            <td style="padding:6px;"><select name="tempos_{c["id"]}" style="width:80px;">{tempos_opts}</select></td>
            <td style="padding:6px;"><select name="area_{c["id"]}">{opts_area(c["area_coleta"])}</select></td>
            <td style="padding:6px;"><input type="text" name="bol_{c["id"]}" value="{_e(c["disciplina_boletim"])}" style="width:130px;"></td>
            <td style="padding:6px; white-space:nowrap;">{caixas_ed}</td>
            <td style="padding:6px; text-align:center;"><input type="checkbox" name="excluir_{c["id"]}" value="1" style="width:auto;" title="Excluir este componente"></td>
        </tr>"""
    aviso_soma = ("" if soma == 30 else
                  f'<div class="hd-avisos" style="display:block;">⚠️ A matriz soma {soma} tempos por semana. Cada turma tem 30 tempos (15 blocos) — confira.</div>')
    conteudo = _cabecalho_config(
        "📚 Componentes e matriz", "Componentes que aparecem no horário e quantos tempos semanais cada um tem (vale para 6º a 9º ano).",
        "componentes", ano_i, _msg_box("Matriz salva." if msg == "ok" else "") + _msg_box(_e(erro), erro=True)) + f"""
        {_CSS_FORM}
        <form method="post" action="/horarios/configuracao/componentes?ano={ano_i}" class="card" style="padding:14px 16px;">
            <div style="font-size:15px; margin-bottom:8px;">Total: <strong>{soma} tempos</strong> por semana ({soma // 2} blocos geminados)</div>
            {aviso_soma}
            <div style="overflow-x:auto;">
            <table style="width:100%; border-collapse:collapse; font-size:13px;">
                <thead><tr style="background:var(--bg-subtle);">
                    <th style="padding:6px; text-align:left;">Ordem</th><th style="padding:6px; text-align:left;">Componente</th>
                    <th style="padding:6px; text-align:left;">Tempos/semana</th>
                    <th style="padding:6px; text-align:left;" title="Usada para sugerir professores pela resposta da coleta">Disciplina na coleta</th>
                    <th style="padding:6px; text-align:left;">Disciplina no boletim</th>
                    <th style="padding:6px; text-align:left;" title="Anos em que este componente acontece junto com a Educação Digital (turma dividida, metade no Laboratório)">Educação Digital junto, nos anos</th>
                    <th style="padding:6px;">Excluir</th>
                </tr></thead>
                <tbody>{linhas}
                <tr style="border-top:2px solid var(--border); background:var(--bg-subtle);">
                    <td style="padding:6px; font-size:12px; color:var(--text-muted);">Novo:</td>
                    <td style="padding:6px;"><input type="text" name="novo_nome" placeholder="(opcional) nome do novo componente"></td>
                    <td style="padding:6px;"><select name="novo_tempos" style="width:80px;"><option>2</option><option>4</option><option>6</option></select></td>
                    <td style="padding:6px;"><select name="novo_area">{opts_area("")}</select></td>
                    <td style="padding:6px;"><input type="text" name="novo_bol" style="width:130px;"></td>
                    <td colspan="2"></td>
                </tr>
                </tbody>
            </table>
            </div>
            <p style="font-size:12px; color:var(--text-muted); margin:10px 0 0;">Tempos sempre em número par (aulas geminadas). Excluir um componente apaga também quem estava atribuído a ele nas turmas.</p>
            <div class="page-actions" style="margin-top:12px;"><button type="submit" class="btn btn-primary">💾 Salvar matriz</button></div>
        </form>"""
    return _pagina(request, "Componentes e matriz", conteudo, "horarios-config")


@router.post("/horarios/configuracao/componentes")
async def config_componentes_salvar(request: Request, ano: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    conn = _db()
    ano_i = _ano_config(conn, ano)
    comps = _componentes(conn, ano_i)
    nomes_vistos = set()
    erros = []
    mudancas = []
    for c in comps:
        cid = c["id"]
        if form.get(f"excluir_{cid}"):
            mudancas.append(("excluir", cid, None))
            continue
        nome = (form.get(f"nome_{cid}") or "").strip()
        try:
            tempos = int(form.get(f"tempos_{cid}") or 0)
            ordem = int(form.get(f"ordem_{cid}") or 0)
        except ValueError:
            tempos, ordem = 0, 0
        if not nome:
            erros.append("Todo componente precisa de nome.")
        elif nome.lower() in nomes_vistos:
            erros.append(f"Nome repetido: {nome}.")
        nomes_vistos.add(nome.lower())
        if tempos not in (2, 4, 6, 8):
            erros.append(f"{nome}: tempos por semana precisa ser par (2, 4, 6 ou 8).")
        anos_ed = ",".join(str(a) for a in (6, 7, 8, 9) if form.get(f"ed_{cid}_{a}"))
        mudancas.append(("atualizar", cid, (nome, tempos, (form.get(f"area_{cid}") or "").strip(),
                                           (form.get(f"bol_{cid}") or "").strip(), anos_ed, ordem)))
    novo_nome = (form.get("novo_nome") or "").strip()
    if novo_nome:
        if novo_nome.lower() in nomes_vistos:
            erros.append(f"Já existe um componente chamado {novo_nome}.")
        try:
            novo_tempos = int(form.get("novo_tempos") or 2)
        except ValueError:
            novo_tempos = 2
    if erros:
        conn.close()
        return RedirectResponse(f"/horarios/configuracao/componentes?ano={ano_i}&erro=" + _url(" ".join(dict.fromkeys(erros))), status_code=303)
    for tipo, cid, valores in mudancas:
        if tipo == "excluir":
            # Sem CASCADE nesta app: apaga as atribuições do componente explicitamente.
            conn.execute("DELETE FROM horario_atribuicoes WHERE componente_id = ?", (cid,))
            conn.execute("DELETE FROM horario_componentes WHERE id = ?", (cid,))
        else:
            nome, tempos, area, bol, anos_ed, ordem = valores
            conn.execute("""UPDATE horario_componentes SET nome = ?, tempos_semana = ?, area_coleta = ?, disciplina_boletim = ?,
                            ed_anos = ?, ordem = ? WHERE id = ?""", (nome, tempos, area, bol, anos_ed, ordem, cid))
    if novo_nome:
        prox = conn.execute("SELECT COALESCE(MAX(ordem), 0) + 1 AS o FROM horario_componentes WHERE ano_letivo = ?", (ano_i,)).fetchone()["o"]
        conn.execute("""INSERT OR IGNORE INTO horario_componentes (ano_letivo, nome, tempos_semana, disciplina_boletim, area_coleta, ed_anos, ordem)
                        VALUES (?, ?, ?, ?, ?, '', ?)""",
                     (ano_i, novo_nome, novo_tempos, (form.get("novo_bol") or "").strip(), (form.get("novo_area") or "").strip(), prox))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/configuracao/componentes?ano={ano_i}&msg=ok", status_code=303)


def _url(texto: str) -> str:
    from urllib.parse import quote
    return quote(texto)


# ---------- Turmas ----------

@router.get("/horarios/configuracao/turmas", response_class=HTMLResponse)
def config_turmas(request: Request, ano: str = "", msg: str = "", erro: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    turmas = _turmas(conn, ano_i)
    conn.close()
    linhas = ""
    for t in turmas:
        anos_opts = "".join(f'<option value="{a}"{" selected" if a == t["ano_escolaridade"] else ""}>{a}º ano</option>' for a in (6, 7, 8, 9))
        turno_opts = "".join(f'<option value="{k}"{" selected" if k == t["turno"] else ""}>{v}</option>' for k, v in NOME_TURNO.items())
        linhas += f"""<tr style="border-top:1px solid var(--border);">
            <td style="padding:6px 8px; font-weight:700; font-size:14px;">{_e(t["nome"])}</td>
            <td style="padding:6px 8px;"><select name="ano_{t["id"]}" style="width:110px;">{anos_opts}</select></td>
            <td style="padding:6px 8px;"><select name="turno_{t["id"]}" style="width:110px;">{turno_opts}</select></td>
            <td style="padding:6px 8px; text-align:center;"><input type="checkbox" name="excluir_{t["id"]}" value="1" style="width:auto;"></td>
        </tr>"""
    n_m = sum(1 for t in turmas if t["turno"] == "m")
    tabela = ""
    if turmas:
        tabela = f"""
        <form method="post" action="/horarios/configuracao/turmas/salvar?ano={ano_i}" class="card" style="padding:14px 16px; margin-bottom:16px;"
              onsubmit="if(document.querySelector('input[name^=excluir_]:checked')) return confirm('Excluir as turmas marcadas? Quem estava atribuído a elas também é apagado.'); return true;">
            <h2 style="margin:0 0 8px; font-size:15px;">Turmas de {ano_i} — {len(turmas)} ({n_m} de manhã, {len(turmas) - n_m} à tarde)</h2>
            <table style="border-collapse:collapse; font-size:13px;">
                <thead><tr style="background:var(--bg-subtle);"><th style="padding:6px 8px; text-align:left;">Turma</th>
                <th style="padding:6px 8px; text-align:left;">Ano</th><th style="padding:6px 8px; text-align:left;">Turno</th><th style="padding:6px 8px;">Excluir</th></tr></thead>
                <tbody>{linhas}</tbody>
            </table>
            <div class="page-actions" style="margin-top:12px;"><button type="submit" class="btn btn-primary">💾 Salvar alterações</button></div>
        </form>"""
    msgs = {"ok": "Turmas salvas.", "add": "Turmas adicionadas."}
    conteudo = _cabecalho_config("👥 Turmas", "Turmas que terão horário neste ano letivo e o turno de cada uma. As turmas mudam de turno a cada ano — confira sempre.",
                                 "turmas", ano_i, _msg_box(_e(msgs.get(msg, msg)) if msg else "") + _msg_box(_e(erro), erro=True)) + f"""
        {tabela}
        <form method="post" action="/horarios/configuracao/turmas/adicionar?ano={ano_i}" class="card" style="padding:14px 16px;">
            <h2 style="margin:0 0 4px; font-size:15px;">➕ Adicionar turmas</h2>
            <p style="margin:0 0 10px; font-size:12px; color:var(--text-muted);">Digite os nomes separados por espaço ou vírgula (ex.: <code>601 602 701 702</code>). O ano sai do primeiro número (601 → 6º ano).</p>
            <div style="display:flex; flex-wrap:wrap; gap:10px; align-items:flex-end;">
                <label style="margin:0; flex:1 1 320px;">Turmas<input type="text" name="nomes" required placeholder="601 602 701 702 801 802 901"></label>
                <label style="margin:0;">Turno<select name="turno" style="width:130px;"><option value="m">Manhã</option><option value="t">Tarde</option></select></label>
                <button type="submit" class="btn btn-primary">Adicionar</button>
            </div>
        </form>"""
    return _pagina(request, "Turmas do horário", conteudo, "horarios-config")


@router.post("/horarios/configuracao/turmas/adicionar")
async def config_turmas_adicionar(request: Request, ano: str = ""):
    import re as _re
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    conn = _db()
    ano_i = _ano_config(conn, ano)
    turno = form.get("turno") if form.get("turno") in NOME_TURNO else "m"
    nomes = [n.strip() for n in _re.split(r"[\s,;]+", form.get("nomes") or "") if n.strip()]
    invalidos, repetidos, novos = [], [], 0
    for nome in nomes:
        if not _re.fullmatch(r"[0-9A-Za-z]{1,10}", nome) or nome[0] not in "6789":
            invalidos.append(nome)
            continue
        cur = conn.execute("INSERT OR IGNORE INTO horario_turmas (ano_letivo, nome, ano_escolaridade, turno) VALUES (?, ?, ?, ?)",
                           (ano_i, nome, int(nome[0]), turno))
        if cur.rowcount:
            novos += 1
        else:
            repetidos.append(nome)
    conn.commit()
    conn.close()
    msg = f"{novos} turma(s) adicionada(s)."
    if repetidos:
        msg += f" Já existiam: {', '.join(repetidos)}."
    url = f"/horarios/configuracao/turmas?ano={ano_i}&msg={_url(msg)}"
    if invalidos:
        url += "&erro=" + _url(f"Não reconhecidas (o nome deve começar com 6, 7, 8 ou 9): {', '.join(invalidos)}.")
    return RedirectResponse(url, status_code=303)


@router.post("/horarios/configuracao/turmas/salvar")
async def config_turmas_salvar(request: Request, ano: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    conn = _db()
    ano_i = _ano_config(conn, ano)
    for t in _turmas(conn, ano_i):
        if form.get(f"excluir_{t['id']}"):
            conn.execute("DELETE FROM horario_atribuicoes WHERE turma_id = ?", (t["id"],))
            conn.execute("DELETE FROM horario_turmas WHERE id = ?", (t["id"],))
            continue
        try:
            ano_esc = int(form.get(f"ano_{t['id']}") or t["ano_escolaridade"])
        except ValueError:
            ano_esc = t["ano_escolaridade"]
        turno = form.get(f"turno_{t['id']}") if form.get(f"turno_{t['id']}") in NOME_TURNO else t["turno"]
        if ano_esc in (6, 7, 8, 9):
            conn.execute("UPDATE horario_turmas SET ano_escolaridade = ?, turno = ? WHERE id = ?", (ano_esc, turno, t["id"]))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/configuracao/turmas?ano={ano_i}&msg=ok", status_code=303)


# ---------- Quem dá cada aula (atribuições) ----------

_JS_ATRIB = """
<script>
(function () {
  var TODOS = %(todos)s;
  document.querySelectorAll('select.hd-prof').forEach(function (s) {
    s.addEventListener('change', function () {
      if (s.value !== '__outro__') return;
      var atual = '';
      s.innerHTML = '<option value="">—</option>' + TODOS.map(function (p) {
        return '<option value="' + p.id + '">' + p.nome + (p.area ? ' (' + p.area + ')' : '') + '</option>';
      }).join('');
      s.value = atual;
      s.focus();
    });
  });
})();
</script>
"""


def _select_prof(nome_campo: str, atual: Optional[int], sugeridos: list, todos_por_id: dict) -> str:
    """Select com os professores da disciplina primeiro; 'outro professor…' abre a lista toda."""
    ids = [p["id"] for p in sugeridos]
    if atual and atual not in ids and atual in todos_por_id:
        sugeridos = [todos_por_id[atual]] + sugeridos
    opts = '<option value="">—</option>' + "".join(
        f'<option value="{p["id"]}"{" selected" if p["id"] == atual else ""} title="{_e(p["nome"])}">{_e(p.get("curto") or p["nome"])}</option>'
        for p in sugeridos)
    opts += '<option value="__outro__">outro professor…</option>'
    cor = "" if atual else "border-color:#f59e0b;"
    return f'<select name="{nome_campo}" class="hd-prof" style="min-width:150px; font-size:12px; padding:4px; {cor}">{opts}</select>'


@router.get("/horarios/configuracao/atribuicoes", response_class=HTMLResponse)
def config_atribuicoes(request: Request, ano: str = "", msg: str = "", volta: str = ""):
    import json as _json
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    comps = _componentes(conn, ano_i)
    turmas = _turmas(conn, ano_i)
    atrib = _atribuicoes(conn, ano_i)
    ed = _ed_professores(conn, ano_i)
    profs = _professores_opcoes(conn, ano_i)
    conn.close()
    curtos = _nomes_curtos(profs)
    for p in profs:
        p["curto"] = curtos[p["id"]]
    por_id = {p["id"]: p for p in profs}
    volta_i = _volta_id(volta)

    if not turmas:
        conteudo = _cabecalho_config("🔗 Quem dá cada aula", "", "atribuicoes", ano_i) + \
            f'<div class="empty">Cadastre as turmas primeiro. <a href="/horarios/configuracao/turmas?ano={ano_i}">Ir para Turmas →</a></div>'
        return _pagina(request, "Quem dá cada aula", conteudo, "horarios-config")

    def sugeridos(area):
        da_area = [p for p in profs if p["area"] == area]
        return da_area

    # Educação Digital: um professor por turno
    turnos_usados = [k for k in ("m", "t") if any(t["turno"] == k for t in turmas)]
    bloco_ed = "".join(
        f'<label style="margin:0 18px 0 0; display:inline-block;">{NOME_TURNO[k]}<br>{_select_prof(f"ed_{k}", ed.get(k), sugeridos("Educação Digital"), por_id)}</label>'
        for k in turnos_usados)

    tabelas = ""
    for k in turnos_usados:
        cab = "".join(f'<th style="padding:6px; text-align:left; font-size:12px; white-space:nowrap;">{_e(c["nome"])}<br>'
                      f'<span style="font-weight:400; color:var(--text-muted);">{c["tempos_semana"]} tempos'
                      f'{" · com ED " + ",".join(str(a) + "º" for a in sorted(_anos_ed(c))) if _anos_ed(c) else ""}</span></th>' for c in comps)
        linhas = ""
        for t in [t for t in turmas if t["turno"] == k]:
            celulas = "".join(
                '<td style="padding:4px;">' + _select_prof("a_%d_%d" % (t["id"], c["id"]), atrib.get((t["id"], c["id"])),
                                                           sugeridos(c["area_coleta"]), por_id) + '</td>'
                for c in comps)
            linhas += (f'<tr style="border-top:1px solid var(--border);"><td style="padding:6px; font-weight:700; position:sticky; left:0; '
                       f'background:var(--bg, #fff);">{_e(t["nome"])}</td>{celulas}</tr>')
        tabelas += f"""
            <h2 style="margin:18px 0 8px; font-size:15px;">{NOME_TURNO[k]}</h2>
            <div style="overflow-x:auto; border:1px solid var(--border); border-radius:8px;">
            <table style="border-collapse:collapse; font-size:13px;">
                <thead><tr style="background:var(--bg-subtle);"><th style="padding:6px; text-align:left; position:sticky; left:0; background:var(--bg-subtle);">Turma</th>{cab}</tr></thead>
                <tbody>{linhas}</tbody>
            </table></div>"""

    todos_json = _json.dumps([{"id": p["id"], "nome": p["nome"], "area": p["area"]} for p in profs], ensure_ascii=False).replace("</", "<\\/")
    vazias = sum(1 for t in turmas for c in comps if (t["id"], c["id"]) not in atrib)
    conteudo = _cabecalho_config(
        "🔗 Quem dá cada aula", "Para cada turma, escolha o professor de cada componente. A lista mostra primeiro quem informou aquela disciplina na coleta; "
        "“outro professor…” abre a lista completa.", "atribuicoes", ano_i,
        _msg_box("Atribuições salvas." if msg == "ok" else "") + _aviso_volta_versao(volta_i, ano_i)) + f"""
        <form method="post" action="/horarios/configuracao/atribuicoes?ano={ano_i}{f'&amp;volta={volta_i}' if volta_i else ''}">
            <div class="card" style="padding:14px 16px;">
                <h2 style="margin:0 0 4px; font-size:15px;">💻 Professor de Educação Digital por turno</h2>
                <p style="margin:0 0 10px; font-size:12px; color:var(--text-muted);">Acompanha os blocos de Língua Portuguesa (6º/7º) e Álgebra (8º/9º), com a turma dividida e metade no Laboratório — quinzenal.</p>
                {bloco_ed}
            </div>
            <p style="font-size:12px; color:var(--text-muted); margin:12px 0 0;">{vazias} aula(s) ainda sem professor (contorno laranja).</p>
            {tabelas}
            <div class="page-actions" style="margin-top:14px; position:sticky; bottom:0; background:var(--bg, #fff); padding:10px 0;">
                <button type="submit" class="btn btn-primary">💾 Salvar atribuições</button>
                {f'<button type="submit" name="ir" value="versao" class="btn btn-primary" style="background:#0f766e; border-color:#0f766e;">💾 Salvar e voltar à versão #{volta_i}</button>' if volta_i else ''}
                <a href="/horarios/configuracao/viabilidade?ano={ano_i}{f'&amp;volta={volta_i}' if volta_i else ''}" class="btn">🔎 Ver viabilidade</a>
            </div>
        </form>
        {_JS_ATRIB % {"todos": todos_json}}"""
    return _pagina(request, "Quem dá cada aula", conteudo, "horarios-config")


@router.post("/horarios/configuracao/atribuicoes")
async def config_atribuicoes_salvar(request: Request, ano: str = "", volta: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    conn = _db()
    ano_i = _ano_config(conn, ano)
    validos = {r["id"] for r in conn.execute("SELECT id FROM professores").fetchall()}

    def pid(valor):
        v = (valor or "").strip()
        return int(v) if v.isdigit() and int(v) in validos else None

    for t in _turmas(conn, ano_i):
        for c in _componentes(conn, ano_i):
            campo = f"a_{t['id']}_{c['id']}"
            if campo not in form:
                continue
            p = pid(form.get(campo))
            if p:
                conn.execute("""INSERT INTO horario_atribuicoes (turma_id, componente_id, professor_id) VALUES (?, ?, ?)
                                ON CONFLICT(turma_id, componente_id) DO UPDATE SET professor_id = excluded.professor_id,
                                atualizado_em = CURRENT_TIMESTAMP""", (t["id"], c["id"], p))
            else:
                conn.execute("DELETE FROM horario_atribuicoes WHERE turma_id = ? AND componente_id = ?", (t["id"], c["id"]))
    for k in NOME_TURNO:
        campo = f"ed_{k}"
        if campo not in form:
            continue
        p = pid(form.get(campo))
        if p:
            conn.execute("""INSERT INTO horario_ed_professores (ano_letivo, turno, professor_id) VALUES (?, ?, ?)
                            ON CONFLICT(ano_letivo, turno) DO UPDATE SET professor_id = excluded.professor_id""", (ano_i, k, p))
        else:
            conn.execute("DELETE FROM horario_ed_professores WHERE ano_letivo = ? AND turno = ?", (ano_i, k))
    conn.commit()
    conn.close()
    volta_i = _volta_id(volta)
    if volta_i and form.get("ir") == "versao":
        return RedirectResponse(f"/horarios/geracao/versao/{volta_i}?msg=atrib", status_code=303)
    return RedirectResponse(f"/horarios/configuracao/atribuicoes?ano={ano_i}&msg=ok" + (f"&volta={volta_i}" if volta_i else ""), status_code=303)


# ---------- Viabilidade ----------

def _analisar_viabilidade(conn, ano: int) -> dict:
    """Confere, antes de gerar, se a conta fecha. Devolve listas de problemas por área.
    'erro' = impede o horário de existir; 'aviso' = vale olhar, mas não impede."""
    comps = _componentes(conn, ano)
    turmas = _turmas(conn, ano)
    atrib = _atribuicoes(conn, ano)
    ed = _ed_professores(conn, ano)
    disp = _disponibilidades(conn, ano)
    nomes = {r["id"]: r["nome"] for r in conn.execute("SELECT id, nome FROM professores").fetchall()}
    comp_por_id = {c["id"]: c for c in comps}
    turma_por_id = {t["id"]: t for t in turmas}
    plan = _parametro(conn, ano, "planejamento_no_horario") == "1"
    blocos_plan = BLOCOS_PLANEJAMENTO if plan else 0

    blocos_disp = {pid: _blocos_de(r) for pid, r in disp.items()}

    def dias_disp(pid, turno):
        """Dias do turno com pelo menos um bloco disponível."""
        e = blocos_disp.get(pid)
        return [d for d, _ in DIAS if any(e[(d, turno, b)] for b in (1, 2, 3))] if e else []

    def cap_turno(pid, turno):
        """Quantos blocos disponíveis o professor tem no turno (matrícula + dupla)."""
        e = blocos_disp.get(pid)
        return sum(1 for d, _ in DIAS for b in (1, 2, 3) if e[(d, turno, b)]) if e else 0

    gerais = []
    soma_blocos = sum(_blocos_comp(c) for c in comps)
    if comps and soma_blocos != BLOCOS_SEMANA:
        gerais.append(("erro", f"A matriz soma {soma_blocos * 2} tempos por semana; cada turma tem exatamente {BLOCOS_SEMANA * 2}."))

    # --- turmas sem professor ---
    turmas_prob = []
    for t in turmas:
        faltando = [c["nome"] for c in comps if (t["id"], c["id"]) not in atrib]
        if faltando:
            turmas_prob.append({"turma": t["nome"], "turno": t["turno"], "faltando": faltando})

    # --- Educação Digital por turno ---
    ed_turnos = []
    for k in ("m", "t"):
        do_turno = [t for t in turmas if t["turno"] == k]
        if not do_turno:
            continue
        carga_ano = {a: 0 for a in (6, 7, 8, 9)}
        for t in do_turno:
            carga_ano[t["ano_escolaridade"]] += sum(_blocos_comp(c) for c in comps if t["ano_escolaridade"] in _anos_ed(c))
        opcoes = []
        for par_a, par_b in PARES_ED:
            ca, cb = sum(carga_ano[a] for a in par_a), sum(carga_ano[a] for a in par_b)
            opcoes.append({"par_a": par_a, "par_b": par_b, "carga_a": ca, "carga_b": cb, "maior": max(ca, cb),
                           "cabe": max(ca, cb) <= BLOCOS_SEMANA})
        melhor = min(opcoes, key=lambda o: o["maior"])
        prof_ed = ed.get(k)
        problemas = []
        if not any(o["cabe"] for o in opcoes):
            problemas.append(("erro", f"Nenhuma divisão em pares cabe no Laboratório: o menor par precisa de {melhor['maior']} blocos e a semana tem {BLOCOS_SEMANA}."))
        total_ed = sum(carga_ano.values())
        if total_ed and not prof_ed:
            problemas.append(("erro", "Falta definir o professor de Educação Digital deste turno."))
        elif prof_ed:
            cap_ed = cap_turno(prof_ed, k)
            if prof_ed not in disp:
                problemas.append(("erro", f"{nomes.get(prof_ed, '?')} (Educação Digital) não respondeu a coleta de disponibilidade."))
            elif cap_ed < melhor["maior"]:
                problemas.append(("erro", f"{nomes.get(prof_ed, '?')} (Educação Digital) tem {_pl(cap_ed, 'bloco disponível', 'blocos disponíveis')} aqui, "
                                          f"mas o par mais cheio precisa de {melhor['maior']}."))
        ed_turnos.append({"turno": k, "carga_ano": carga_ano, "opcoes": opcoes, "melhor": melhor,
                          "prof": prof_ed, "prof_nome": nomes.get(prof_ed, ""), "problemas": problemas})

    # --- professores: carga × disponibilidade ---
    carga = {}  # pid -> {"m": blocos, "t": blocos, "aulas": [(turma, comp, blocos, turno)]}
    for (tid, cid), pid in atrib.items():
        t, c = turma_por_id.get(tid), comp_por_id.get(cid)
        if not t or not c:
            continue
        dados = carga.setdefault(pid, {"m": 0, "t": 0, "aulas": [], "ed": {"m": 0, "t": 0}})
        b = _blocos_comp(c)
        dados[t["turno"]] += b
        dados["aulas"].append((t["nome"], c["nome"], b, t["turno"]))
    for item_ed in ed_turnos:
        if item_ed["prof"]:
            dados = carga.setdefault(item_ed["prof"], {"m": 0, "t": 0, "aulas": [], "ed": {"m": 0, "t": 0}})
            dados["ed"][item_ed["turno"]] = item_ed["melhor"]["maior"]
            dados[item_ed["turno"]] += item_ed["melhor"]["maior"]

    profs_linhas = []
    for pid, dados in carga.items():
        r = disp.get(pid)
        dm, dt = dias_disp(pid, "m"), dias_disp(pid, "t")
        cap_m, cap_t = cap_turno(pid, "m"), cap_turno(pid, "t")
        problemas = []
        if not r:
            problemas.append(("erro", "Não respondeu a coleta de disponibilidade."))
        else:
            if dados["m"] > cap_m:
                problemas.append(("erro", f"Manhã: {_pl(dados['m'], 'bloco', 'blocos')} de aula, mas só {_pl(cap_m, 'bloco disponível', 'blocos disponíveis')}."))
            if dados["t"] > cap_t:
                problemas.append(("erro", f"Tarde: {_pl(dados['t'], 'bloco', 'blocos')} de aula, mas só {_pl(cap_t, 'bloco disponível', 'blocos disponíveis')}."))
            total, cap = dados["m"] + dados["t"], cap_m + cap_t
            if plan and total <= cap and total + blocos_plan > cap:
                problemas.append(("erro", f"Sem espaço para os 4 tempos de planejamento: {total} blocos de aula para {cap} disponíveis."))
            if plan and not any(blocos_disp[pid][(d, t, b)] for d in DIAS_PLANEJAMENTO for t in ("m", "t") for b in (1, 2, 3)):
                problemas.append(("erro", "Nenhum turno na terça, quarta ou quinta para o planejamento."))
            for turma_nome, comp_nome, b, turno in dados["aulas"]:
                dias = dm if turno == "m" else dt
                if b > len(dias) and b <= (cap_m if turno == "m" else cap_t):
                    problemas.append(("erro", f"{comp_nome} na {turma_nome} tem {b} blocos (no máximo um por dia), mas o professor só tem "
                                              f"{_pl(len(dias), 'dia disponível', 'dias disponíveis')} de {NOME_TURNO[turno].lower()}."))
            sobra = cap - total - blocos_plan
            if not problemas and sobra == 0:
                problemas.append(("aviso", "Disponibilidade exata: nenhum bloco de folga — o gerador terá pouca margem com este professor."))
        profs_linhas.append({"id": pid, "nome": nomes.get(pid, f"#{pid}"), "area": r["disciplina"] if r else "",
                             "m": dados["m"], "t": dados["t"], "dm": cap_m, "dt": cap_t, "aulas": dados["aulas"],
                             "ed": dados["ed"], "problemas": problemas})
    profs_linhas.sort(key=lambda p: (0 if any(x[0] == "erro" for x in p["problemas"]) else (1 if p["problemas"] else 2), p["nome"].lower()))

    sem_aula = sorted([nomes.get(pid, "?") for pid in disp if pid not in carga], key=str.lower)

    n_erros = (sum(1 for g in gerais if g[0] == "erro") + len(turmas_prob)
               + sum(1 for e in ed_turnos for p in e["problemas"] if p[0] == "erro")
               + sum(1 for p in profs_linhas for x in p["problemas"] if x[0] == "erro"))
    return {"gerais": gerais, "turmas": turmas_prob, "ed": ed_turnos, "professores": profs_linhas,
            "sem_aula": sem_aula, "n_erros": n_erros, "n_turmas": len(turmas), "planejamento_no_horario": plan}


@router.get("/horarios/configuracao/viabilidade", response_class=HTMLResponse)
def config_viabilidade(request: Request, ano: str = "", volta: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    an = _analisar_viabilidade(conn, ano_i)
    conn.close()

    def lista_prob(probs):
        return "".join(
            f'<div style="font-size:12px; color:{"var(--red,#b91c1c)" if tipo == "erro" else "#b45309"};">{"❌" if tipo == "erro" else "⚠️"} {_e(txt)}</div>'
            for tipo, txt in probs)

    if not an["n_turmas"]:
        conteudo = _cabecalho_config("🔎 Viabilidade", "", "viabilidade", ano_i) + \
            f'<div class="empty">Cadastre as turmas e as atribuições primeiro. <a href="/horarios/configuracao/turmas?ano={ano_i}">Ir para Turmas →</a></div>'
        return _pagina(request, "Viabilidade", conteudo, "horarios-config")

    if an["n_erros"] == 0:
        topo = ('<div style="background:#ecfdf5; color:#047857; border:1px solid #10b981; padding:14px 16px; border-radius:8px; margin-bottom:16px; font-size:15px;">'
                '✅ <strong>Nenhum impedimento encontrado.</strong> A conta fecha: dá para seguir para a geração do horário.</div>')
    else:
        topo = (f'<div style="background:var(--red-bg,#fef2f2); color:var(--red,#b91c1c); border:1px solid var(--red,#b91c1c); padding:14px 16px; '
                f'border-radius:8px; margin-bottom:16px; font-size:15px;">❌ <strong>{an["n_erros"]} impedimento(s)</strong> — com eles, nenhum horário consegue '
                'respeitar todas as regras. Resolva ajustando atribuições ou a disponibilidade (pelo painel da coleta).</div>')
    topo += lista_prob(an["gerais"])

    # Educação Digital
    blocos_ed = ""
    for e in an["ed"]:
        linhas_op = ""
        for o in e["opcoes"]:
            eh_melhor = o is e["melhor"]
            pa = " + ".join(f"{a}º" for a in o["par_a"])
            pb = " + ".join(f"{a}º" for a in o["par_b"])
            linhas_op += (f'<tr style="border-top:1px solid var(--border); {"background:#ecfdf5;" if eh_melhor and o["cabe"] else ""}">'
                          f'<td style="padding:6px 8px;">Semana 1: <strong>{pa}</strong> · Semana 2: <strong>{pb}</strong></td>'
                          f'<td style="padding:6px 8px; text-align:center;">{o["carga_a"]} e {o["carga_b"]}</td>'
                          f'<td style="padding:6px 8px; text-align:center;">{"✅ cabe" if o["cabe"] else "❌ não cabe"}{" · melhor" if eh_melhor and o["cabe"] else ""}</td></tr>')
        cargas = " · ".join(f"{a}º: {e['carga_ano'][a]}" for a in (6, 7, 8, 9) if e["carga_ano"][a])
        blocos_ed += f"""
            <div style="flex:1 1 380px;">
                <h3 style="margin:0 0 4px; font-size:14px;">{NOME_TURNO[e["turno"]]} — professor: {_e(e["prof_nome"]) or '<span style="color:var(--red);">não definido</span>'}
                    {f'<button type="button" class="btn" style="padding:2px 8px; font-size:11px; margin-left:6px;" onclick="vbAbrir({e["prof"]})">✏️ Ajustar disponibilidade</button>' if e["prof"] else ""}</h3>
                <p style="margin:0 0 6px; font-size:12px; color:var(--text-muted);">Blocos com Educação Digital por ano: {cargas or "nenhum"}</p>
                <table style="width:100%; border-collapse:collapse; font-size:12px;">
                    <thead><tr style="background:var(--bg-subtle);"><th style="padding:6px 8px; text-align:left;">Divisão em pares</th>
                    <th style="padding:6px 8px;">Blocos por par (máx. {BLOCOS_SEMANA})</th><th style="padding:6px 8px;">Laboratório</th></tr></thead>
                    <tbody>{linhas_op}</tbody>
                </table>
                <div style="margin-top:6px;">{lista_prob(e["problemas"])}</div>
            </div>"""
    card_ed = f"""
        <div class="card" style="padding:14px 16px; margin-bottom:16px;">
            <h2 style="margin:0 0 4px; font-size:15px;">💻 Educação Digital e Laboratório</h2>
            <p style="margin:0 0 10px; font-size:12px; color:var(--text-muted);">Quinzenal: cada par de anos usa o Laboratório numa semana, uma turma por bloco. O gerador escolhe a divisão que fecha melhor.</p>
            <div style="display:flex; flex-wrap:wrap; gap:20px;">{blocos_ed}</div>
        </div>"""

    # Turmas incompletas
    card_turmas = ""
    if an["turmas"]:
        linhas_t = "".join(f'<tr style="border-top:1px solid var(--border);"><td style="padding:6px 8px; font-weight:700;">{_e(x["turma"])}</td>'
                           f'<td style="padding:6px 8px;">{NOME_TURNO[x["turno"]]}</td><td style="padding:6px 8px; font-size:12px;">{_e(", ".join(x["faltando"]))}</td></tr>'
                           for x in an["turmas"])
        card_turmas = f"""
        <div class="card" style="padding:14px 16px; margin-bottom:16px;">
            <h2 style="margin:0 0 8px; font-size:15px;">❌ Turmas com aulas sem professor ({len(an["turmas"])})</h2>
            <table style="border-collapse:collapse; font-size:13px;"><thead><tr style="background:var(--bg-subtle);"><th style="padding:6px 8px; text-align:left;">Turma</th>
            <th style="padding:6px 8px; text-align:left;">Turno</th><th style="padding:6px 8px; text-align:left;">Sem professor</th></tr></thead><tbody>{linhas_t}</tbody></table>
            <div style="margin-top:10px;"><a href="/horarios/configuracao/atribuicoes?ano={ano_i}" class="btn">🔗 Completar atribuições</a></div>
        </div>"""

    # Professores
    linhas_p = ""
    for p in an["professores"]:
        status = ("❌" if any(x[0] == "erro" for x in p["problemas"]) else ("⚠️" if p["problemas"] else "✅"))
        resumo_aulas = ", ".join(f"{c} {t}" for t, c, b, tu in sorted(p["aulas"]))
        if p["ed"]["m"] or p["ed"]["t"]:
            resumo_aulas = (resumo_aulas + ", " if resumo_aulas else "") + "Educação Digital " + " e ".join(NOME_TURNO[k].lower() for k in ("m", "t") if p["ed"][k])

        def cel(blocos, cap):
            if not blocos and not cap:
                return '<span style="color:var(--text-muted);">—</span>'
            cor = "color:var(--red,#b91c1c); font-weight:700;" if blocos > cap else ""
            return f'<span style="{cor}">{blocos}</span> <span style="color:var(--text-muted); font-size:11px;">/ {cap}</span>'
        tem_erro = any(x[0] == "erro" for x in p["problemas"])
        botao = (f'<button type="button" class="btn{" btn-primary" if tem_erro else ""}" style="padding:2px 8px; font-size:11px; margin-top:4px;" '
                 f'onclick="vbAbrir({p["id"]})" title="Abrir o quadro de disponibilidade deste professor e corrigir aqui mesmo">✏️ Ajustar disponibilidade</button>')
        linhas_p += f"""<tr id="vb-prof-{p["id"]}" style="border-top:1px solid var(--border); vertical-align:top;">
            <td style="padding:6px 8px; text-align:center; font-size:16px;">{status}</td>
            <td style="padding:6px 8px;"><strong style="cursor:pointer;" onclick="vbAbrir({p["id"]})">{_e(p["nome"])}</strong><div style="font-size:11px; color:var(--text-muted);">{_e(p["area"])}</div>{botao}</td>
            <td style="padding:6px 8px; text-align:center; white-space:nowrap;">{cel(p["m"], p["dm"])}</td>
            <td style="padding:6px 8px; text-align:center; white-space:nowrap;">{cel(p["t"], p["dt"])}</td>
            <td style="padding:6px 8px; font-size:12px; max-width:320px;">{_e(resumo_aulas)}{lista_prob(p["problemas"])}</td>
        </tr>"""
    n_prof_erro = sum(1 for p in an["professores"] if any(x[0] == "erro" for x in p["problemas"]))
    card_prof = f"""
        <div class="card" style="padding:14px 16px; margin-bottom:16px;">
            <h2 style="margin:0 0 4px; font-size:15px;">👩‍🏫 Professores — aulas × disponibilidade ({len(an["professores"])}, {n_prof_erro} com impedimento)</h2>
            <p style="margin:0 0 8px; font-size:12px; color:var(--text-muted);">Em cada turno: <strong>blocos de aula</strong> / blocos disponíveis marcados na coleta (matrícula + dupla regência).
            {"Os 4 tempos de planejamento (2 blocos) precisam caber na sobra, em terça, quarta ou quinta." if an["planejamento_no_horario"] else "Planejamento fora do horário (opção na aba Tempos): não entra na conta."}</p>
            <div style="overflow-x:auto;">
            <table style="width:100%; border-collapse:collapse; font-size:13px;">
                <thead><tr style="background:var(--bg-subtle);"><th style="padding:6px 8px;"></th><th style="padding:6px 8px; text-align:left;">Professor</th>
                <th style="padding:6px 8px;">Manhã</th><th style="padding:6px 8px;">Tarde</th><th style="padding:6px 8px; text-align:left;">Aulas e observações</th></tr></thead>
                <tbody>{linhas_p or '<tr><td colspan="5" style="padding:14px; text-align:center; color:var(--text-muted);">Nenhuma aula atribuída ainda.</td></tr>'}</tbody>
            </table></div>
        </div>"""

    card_sem = ""
    if an["sem_aula"]:
        card_sem = f"""
        <details class="card" style="padding:14px 16px; margin-bottom:16px;">
            <summary style="cursor:pointer; font-weight:600;">Responderam a coleta mas não têm aula atribuída ({len(an["sem_aula"])})</summary>
            <p style="font-size:13px; margin:8px 0 0;">{_e(", ".join(an["sem_aula"]))}</p>
        </details>"""

    conteudo = (_cabecalho_config("🔎 Viabilidade", "Confere se a conta fecha antes de gerar. Não monta o horário — só aponta o que certamente impediria um horário de existir.",
                                  "viabilidade", ano_i, _aviso_volta_versao(_volta_id(volta), ano_i)) + topo + card_turmas + card_ed + card_prof + card_sem
                + _viabilidade_editor_html(an, ano_i))
    return _pagina(request, "Viabilidade do horário", conteudo, "horarios-config")


def _viabilidade_editor_html(an: dict, ano: int) -> str:
    """Janela para corrigir a disponibilidade direto da tela de Viabilidade (01/12/2026, pedido
    de Felipe): mostra o que o professor precisa, o quadro de blocos editável (o mesmo do
    painel do gerador) e confere AO VIVO, a cada clique, se a conta já fecha. Ao fechar
    depois de salvar, a viabilidade é recalculada e a tela volta para o mesmo professor."""
    import json as _js
    dados = {}
    for p in an["professores"]:
        dados[p["id"]] = {"nome": p["nome"], "m": p["m"], "t": p["t"],
                          "aulas": [[t, c, b, tu] for t, c, b, tu in p["aulas"]],
                          "ed": p["ed"], "problemas": [txt for tipo, txt in p["problemas"] if tipo == "erro"]}
    plan = bool(an["planejamento_no_horario"])
    js_dados = _js.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    return (_CSS_FORM + _CSS_PAINEL_DISP + """
    <style>
      .vb-need { display:grid; grid-template-columns:repeat(auto-fit, minmax(220px, 1fr)); gap:10px; margin-bottom:10px; }
      .vb-box { border:1px solid var(--border, #e2e8f0); border-radius:8px; padding:8px 12px; font-size:13px; background:var(--bg-subtle, #f8fafc); }
      .vb-box h4 { margin:0 0 4px; font-size:12px; text-transform:uppercase; letter-spacing:.4px; color:var(--text-muted); }
      .vb-ok { color:#15803d; font-weight:700; } .vb-erro { color:#b91c1c; font-weight:700; }
      #vb-status { font-size:14px; padding:8px 12px; border-radius:8px; margin-bottom:10px; }
      tr.vb-alterado td { background:#f0fdf4; }
      /* o CSS geral do sistema estica tabelas e pinta a linha sob o mouse — no quadro não */
      #vb-corpo table.hd-grade { width:auto !important; border-collapse:separate !important; display:table !important; white-space:normal !important; }
      #vb-corpo .hd-grade th, #vb-corpo .hd-grade td { border-bottom:none !important; padding:0 2px; background:transparent; text-transform:none; letter-spacing:0; }
      #vb-corpo .hd-grade tr:hover td { background:transparent; }
      #vb-corpo .hd-grade tr:hover td.hd-bl.v0 { background:transparent; }
      #vb-corpo .hd-grade tr:hover td.hd-bl.v1, #vb-corpo .hd-grade td.hd-bl.v1 { background:#16a34a !important; }
      #vb-corpo .hd-grade tr:hover td.hd-bl.v2, #vb-corpo .hd-grade td.hd-bl.v2 { background:#7c3aed !important; }
      #vb-corpo .hp-prof .hd-mini .hd-bl { width:60px; height:30px; font-size:12px; }
    </style>
    <dialog id="vb-disp" class="hs-disp">
        <div class="hs-cab" style="display:flex; justify-content:space-between; align-items:center; padding:12px 18px; border-bottom:1px solid var(--border, #e2e8f0);">
            <strong id="vb-titulo">Disponibilidade</strong>
            <button type="button" class="btn" onclick="vbFechar()">Fechar ✕</button></div>
        <div style="padding:12px 18px;">
            <div id="vb-status"></div>
            <div class="vb-need" id="vb-need"></div>
            <div id="vb-corpo">Carregando…</div>
        </div>
        <div class="hs-rodape"><button type="button" class="btn btn-primary" onclick="vbFechar()">✔ Fechar e recalcular a viabilidade</button>
            <span class="hs-alterou" id="vb-alterou">✅ Disponibilidade salva — ao fechar, a viabilidade é recalculada.</span>
            <span style="font-size:12px; color:var(--text-muted);">A resposta original do professor continua guardada (dá para restaurar no Painel de disponibilidade).</span></div>
    </dialog>
    <script>
    var VB = __DADOS__, VB_PLAN = __PLAN__, VB_ANO = __ANO__, vbAtual = null, vbSalvou = false;
    var VB_DIAS = ['seg','ter','qua','qui','sex'], VB_NOMEDIA = {seg:'seg', ter:'ter', qua:'qua', qui:'qui', sex:'sex'};
    function vbEsc(t) { return String(t == null ? '' : t).replace(/[&<>"]/g, function (c) { return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }
    function vbAbrir(pid) {
      vbAtual = pid; var d = document.getElementById('vb-disp'), p = VB[pid] || {nome: 'Professor', m: 0, t: 0, aulas: [], ed: {m:0, t:0}, problemas: []};
      document.getElementById('vb-titulo').textContent = 'Disponibilidade — ' + p.nome;
      document.getElementById('vb-corpo').innerHTML = 'Carregando o quadro de disponibilidade…';
      document.getElementById('vb-need').innerHTML = ''; document.getElementById('vb-status').innerHTML = '';
      if (d.showModal) d.showModal(); else d.setAttribute('open', '');
      fetch('/horarios/disponibilidade/quadro/' + pid + '?ano=' + VB_ANO, {credentials: 'same-origin'})
        .then(function (r) { return r.text(); }).then(function (h) {
          var corpo = document.getElementById('vb-corpo'); corpo.innerHTML = h;
          corpo.querySelectorAll('form.hp-form').forEach(function (f) {
            f.addEventListener('submit', function (ev) { ev.preventDefault(); vbSalvar(f); });
            f.addEventListener('change', function () { f.closest('.hp-prof').classList.add('hp-mudou'); vbConfere(); });
            f.addEventListener('click', function () { setTimeout(vbConfere, 0); });
          });
          vbConfere();
        });
    }
    function vbGrade() {
      // {turno: {dias: Set, blocos: n, tqq: bool}} a partir do quadro (0 vazio, 1 matrícula, 2 dupla)
      var r = {m: {dias: {}, blocos: 0}, t: {dias: {}, blocos: 0}, tqq: false};
      document.querySelectorAll('#vb-corpo input[name^="b_"]').forEach(function (i) {
        var m = i.name.match(/^b_(seg|ter|qua|qui|sex)_(m|t)([123])$/); if (!m) return;
        if (parseInt(i.value || '0', 10) > 0) {
          r[m[2]].blocos++; r[m[2]].dias[m[1]] = true;
          if (m[1] === 'ter' || m[1] === 'qua' || m[1] === 'qui') r.tqq = true;
        }
      });
      return r;
    }
    function vbConfere() {
      var p = VB[vbAtual]; if (!p) return;
      var g = vbGrade(), erros = [], nomes = {m: 'Manhã', t: 'Tarde'};
      var html = '';
      ['m', 't'].forEach(function (k) {
        if (!p[k] && !g[k].blocos) return;
        var dias = Object.keys(g[k].dias).length, ok = g[k].blocos >= p[k];
        if (!ok) erros.push(nomes[k] + ': faltam ' + (p[k] - g[k].blocos) + ' bloco(s) disponível(is).');
        var itens = p.aulas.filter(function (a) { return a[3] === k; }).map(function (a) {
          var okd = a[2] <= dias;
          if (!okd && ok) erros.push(a[1] + ' na ' + a[0] + ' precisa de ' + a[2] + ' dias diferentes de ' + nomes[k].toLowerCase() + ' (tem ' + dias + ').');
          return '<div>' + (okd ? '✅' : '❌') + ' ' + vbEsc(a[1]) + ' · ' + vbEsc(a[0]) + ' — ' + a[2] + ' bloco(s), 1 por dia</div>';
        }).join('');
        if (p.ed && p.ed[k]) itens += '<div>💻 Educação Digital — ' + p.ed[k] + ' bloco(s)</div>';
        html += '<div class="vb-box"><h4>' + nomes[k] + '</h4>'
              + '<div>Aulas: <strong>' + p[k] + '</strong> bloco(s) · marcados: <span class="' + (ok ? 'vb-ok' : 'vb-erro') + '">' + g[k].blocos + '</span> · em ' + dias + ' dia(s)</div>'
              + '<div style="font-size:12px; margin-top:4px;">' + itens + '</div></div>';
      });
      if (VB_PLAN) {
        var tot = p.m + p.t, cap = g.m.blocos + g.t.blocos;
        var okp = (tot + 2 <= cap) && g.tqq;
        if (tot <= cap && tot + 2 > cap) erros.push('Sem espaço para os 2 blocos de planejamento (precisa de ' + (tot + 2) + ' blocos marcados no total; tem ' + cap + ').');
        if (!g.tqq) erros.push('Marque pelo menos um bloco na terça, quarta ou quinta (planejamento).');
        html += '<div class="vb-box"><h4>Planejamento</h4><div>' + (okp ? '✅' : '❌') + ' 2 blocos de folga + algum bloco ter/qua/qui</div>'
              + '<div style="font-size:12px;">Total marcado: ' + cap + ' · aulas + planejamento: ' + (tot + 2) + '</div></div>';
      }
      document.getElementById('vb-need').innerHTML = html;
      var st = document.getElementById('vb-status');
      if (erros.length) {
        st.style.cssText = 'background:#fef2f2; color:#991b1b; border:1px solid #fca5a5;';
        st.innerHTML = '❌ <strong>Ainda não fecha:</strong><ul style="margin:4px 0 0 18px;">' + erros.map(function (e) { return '<li>' + vbEsc(e) + '</li>'; }).join('') + '</ul>'
                     + '<div style="font-size:12px; margin-top:4px;">Clique nos blocos do quadro (verde = disponível) e depois em 💾 Salvar.</div>';
      } else {
        st.style.cssText = 'background:#ecfdf5; color:#065f46; border:1px solid #6ee7b7;';
        st.innerHTML = '✅ <strong>Com esta disponibilidade a conta deste professor fecha.</strong> ' +
                       (document.querySelector('#vb-corpo .hp-prof.hp-mudou') ? 'Clique em <strong>💾 Salvar</strong> para gravar.' : '');
      }
    }
    function vbSalvar(f) {
      var msg = f.querySelector('.hp-msg'); msg.textContent = 'Salvando…';
      fetch(f.action, {method: 'POST', body: new FormData(f), credentials: 'same-origin'})
        .then(function (r) { return r.json(); }).then(function (j) {
          msg.innerHTML = j.ok ? '✅ ' + j.mensagem : '❌ ' + j.mensagem;
          if (j.ok) {
            vbSalvou = true; f.closest('.hp-prof').classList.remove('hp-mudou'); f.closest('.hp-prof').classList.add('hp-salvo');
            document.getElementById('vb-alterou').style.display = 'inline';
            var tr = document.getElementById('vb-prof-' + vbAtual); if (tr) tr.classList.add('vb-alterado');
            vbConfere();
          }
        }).catch(function () { msg.textContent = '❌ Não consegui salvar. Tente de novo.'; });
    }
    function vbFechar() {
      var pend = document.querySelector('#vb-corpo .hp-prof.hp-mudou');
      if (pend && !confirm('Há mudanças no quadro que NÃO foram salvas. Fechar mesmo assim?')) return;
      document.getElementById('vb-disp').close();
      if (vbSalvou) {
        var q = new URLSearchParams(location.search); q.set('voltar', vbAtual + '-' + Date.now());
        location.href = location.pathname + '?' + q.toString() + '#vb-prof-' + vbAtual;
      }
    }
    document.getElementById('vb-disp').addEventListener('cancel', function (ev) { ev.preventDefault(); vbFechar(); });
    (function () { var m = location.hash.match(/^#vb-prof-(\\d+)$/); if (m) { var tr = document.getElementById('vb-prof-' + m[1]); if (tr) { tr.classList.add('vb-alterado'); tr.scrollIntoView({block: 'center'}); } } })();
    </script>""").replace("__DADOS__", js_dados).replace("__PLAN__", "true" if plan else "false").replace("__ANO__", str(int(ano)))


# ==========================================
#  GERADOR AUTOMÁTICO (Fase 2 — 01/11/2026)
# ==========================================
# Usa o OR-Tools (biblioteca gratuita do Google, "CP-SAT") para montar o horário inteiro.
# Como funciona, em palavras simples:
#   - Para cada turma, cada componente e cada lugar da semana (dia × bloco) existe uma
#     pergunta de sim/não: "este componente acontece aqui?".
#   - As REGRAS OBRIGATÓRIAS viram restrições que o resolvedor nunca quebra.
#   - As REGRAS DESEJÁVEIS viram "multas"; o resolvedor procura o horário com a menor soma.
# Se a disponibilidade informada não permite nenhum horário, roda de novo com a
# disponibilidade "flexível" (multa altíssima para cada aula fora dela) e mostra
# exatamente quais turnos fariam o horário fechar — é o diagnóstico.

DIAS_SEMANA = [d for d, _ in DIAS]           # seg, ter, qua, qui, sex
NOME_DIA = dict(DIAS)

# Pesos das multas (quanto maior, mais o gerador evita). Ajustáveis no futuro.
PESOS_PADRAO = {
    "janela": 10,                   # professor com bloco vago entre duas aulas no mesmo turno
    "turno_usado": 4,               # cada turno em que o professor vem à escola (incentiva turnos cheios)
    "dia_usado": 6,                 # cada DIA em que o professor vem: quem trabalha nos dois turnos
                                    # fica o dia inteiro (manhã e tarde no mesmo dia) — Felipe, 01/11/2026
    "dupla_extra": 30,              # aula num bloco marcado como "Dupla" além do que cabe na dupla regência
}
# Componente em dias consecutivos é normal na escola: não entra como multa (Felipe, 01/11/2026).


def _ortools_disponivel() -> bool:
    try:
        from ortools.sat.python import cp_model  # noqa: F401
        return True
    except ImportError:
        return False


def _dados_geracao(conn, ano: int) -> dict:
    """Junta tudo o que o gerador precisa, num formato simples (sem objetos do banco)."""
    comps = {c["id"]: {"nome": c["nome"], "blocos": _blocos_comp(c), "ed_anos": _anos_ed(c)} for c in _componentes(conn, ano)}
    turmas = {t["id"]: {"nome": t["nome"], "ano": t["ano_escolaridade"], "turno": t["turno"]} for t in _turmas(conn, ano)}
    atrib = _atribuicoes(conn, ano)
    disp_rows = _disponibilidades(conn, ano)
    # disp[pid] = {(dia, turno, bloco): 1 matrícula | 2 dupla regência} — só os blocos disponíveis
    disp = {pid: {c: v for c, v in _blocos_de(r).items() if v} for pid, r in disp_rows.items()}
    dupla = {pid: (int(r["dupla_tempos"] or 0) // 2 if r["dupla_interesse"] else 0) for pid, r in disp_rows.items()}
    nomes = {r["id"]: r["nome"] for r in conn.execute("SELECT id, nome FROM professores").fetchall()}
    return {"ano": ano, "comps": comps, "turmas": turmas, "atrib": atrib, "ed": _ed_professores(conn, ano),
            "disp": disp, "dupla": dupla, "nomes": nomes}


def _resolver_horario(dados: dict, limite_segundos: int = 60, flexivel: bool = False, pesos: Optional[dict] = None,
                      sementes: int = 0, progresso=None, tempo_sugestoes: int = 45,
                      turnos: tuple = ("m", "t"), fixas: Optional[list] = None, controle: Optional[dict] = None,
                      paciencia: Optional[int] = None) -> dict:
    """Monta e resolve o modelo. Devolve um dicionário com status, aulas, indicadores e — no
    modo flexível — as pendências (aulas fora da disponibilidade) e as sugestões para cada uma.
    `progresso`, se informado, é chamado durante a busca com os números ao vivo.
    `turnos`: quais turnos gerar agora. `fixas`: aulas de uma versão já pronta do OUTRO turno,
    que entram travadas (não mudam) — servem para conectar os dias do professor ("dia inteiro").
    `controle`: dicionário compartilhado com a tela — controle["parar"] = True interrompe a busca
    (o botão Parar) e devolve o melhor horário encontrado até ali.
    `paciencia`: segundos sem melhora para encerrar sozinho (economiza processamento)."""
    from ortools.sat.python import cp_model
    p = dict(PESOS_PADRAO, **(pesos or {}))
    comps, atrib, disp, ed = dados["comps"], dados["atrib"], dados["disp"], dados["ed"]
    fixas = [a for a in (fixas or []) if a["turno"] not in turnos and a["turma_id"] in dados["turmas"]]
    tids_fixas = {a["turma_id"] for a in fixas}
    turmas = {tid: t for tid, t in dados["turmas"].items() if t["turno"] in turnos or tid in tids_fixas}
    livres = {tid for tid, t in turmas.items() if t["turno"] in turnos}
    ed = {k: v for k, v in ed.items() if k in turnos}
    D, B = range(len(DIAS_SEMANA)), range(BLOCOS_POR_TURNO)
    m = cp_model.CpModel()
    avisar = progresso or (lambda info: None)

    def disponivel(pid, d, k, b):
        # b = 0..2 (1º a 3º bloco). Professor sem resposta: tratado como disponível (a viabilidade já avisa).
        return pid not in disp or (DIAS_SEMANA[d], k, b + 1) in disp[pid]

    def eh_dupla(pid, d, k, b):
        return pid in disp and disp[pid].get((DIAS_SEMANA[d], k, b + 1)) == 2

    x = {}
    for tid, t in turmas.items():
        for cid, c in comps.items():
            if c["blocos"] <= 0:
                continue
            for d in D:
                for b in B:
                    x[tid, cid, d, b] = m.NewBoolVar(f"x_{tid}_{cid}_{d}_{b}")

    # Aulas do outro turno (versão já pronta): entram travadas exatamente como estão.
    marcadas = {(a["turma_id"], a["componente_id"], a["dia"], a["bloco"] - 1) for a in fixas}
    prof_fixa = {(a["turma_id"], a["componente_id"]): a["professor_id"] for a in fixas}
    for (tid, cid, d, b), v in x.items():
        if tid in tids_fixas:
            m.Add(v == (1 if (tid, cid, d, b) in marcadas else 0))

    # Pendências possíveis (só no modo flexível): (professor, dia, turno) -> [(variável, tid, cid, bloco)]
    grupos_fora = {}

    for tid, t in turmas.items():
        if tid in tids_fixas:
            continue                                # turno já pronto: as aulas estão travadas acima
        cids = [cid for cid in comps if comps[cid]["blocos"] > 0]
        for d in D:
            for b in B:
                m.AddExactlyOne(x[tid, cid, d, b] for cid in cids)          # 1 componente por bloco
        for cid in cids:
            m.Add(sum(x[tid, cid, d, b] for d in D for b in B) == comps[cid]["blocos"])   # matriz
            for d in D:
                m.Add(sum(x[tid, cid, d, b] for b in B) <= 1)               # no máximo 1 bloco por dia

    # Professor: nunca em duas turmas no mesmo bloco; só onde está disponível.
    por_prof = {}
    for (tid, cid), pid in atrib.items():
        if tid in livres and cid in comps and comps[cid]["blocos"] > 0:
            por_prof.setdefault(pid, []).append((tid, cid))
    for (tid, cid), pid in prof_fixa.items():
        if pid and cid in comps:
            por_prof.setdefault(pid, []).append((tid, cid))
    ocup = {}   # (pid, turno, d, b) -> lista de variáveis
    for pid, aulas in por_prof.items():
        for tid, cid in aulas:
            k = turmas[tid]["turno"]
            for d in D:
                for b in B:
                    ocup.setdefault((pid, k, d, b), []).append(x[tid, cid, d, b])
                if tid in tids_fixas:
                    continue                        # turno já pronto: não reavalia disponibilidade
                for b in B:
                    if not disponivel(pid, d, k, b):
                        if flexivel:
                            grupos_fora.setdefault((pid, d, k), []).append((x[tid, cid, d, b], tid, cid, b + 1))
                        else:
                            m.Add(x[tid, cid, d, b] == 0)
    for vs in ocup.values():
        if len(vs) > 1:
            m.AddAtMostOne(vs)

    # Educação Digital quinzenal: em cada turno, escolher uma das 3 divisões em pares; dentro
    # de um par, no máximo uma turma com ED por bloco (Laboratório). Professor de ED disponível.
    escolha_par = {}
    for k in turnos:
        tids_k = [tid for tid, t in turmas.items() if t["turno"] == k]
        ed_occ = {}
        for tid in tids_k:
            cids_ed = [cid for cid, c in comps.items() if turmas[tid]["ano"] in c["ed_anos"] and c["blocos"] > 0]
            if cids_ed:
                for d in D:
                    for b in B:
                        ed_occ[tid, d, b] = sum(x[tid, cid, d, b] for cid in cids_ed)
        if not ed_occ:
            continue
        pid_ed = ed.get(k)
        if pid_ed:
            for d in D:
                for b in B:
                    if disponivel(pid_ed, d, k, b):
                        continue
                    for tid in tids_k:
                        if (tid, d, b) in ed_occ:
                            if flexivel:
                                v = m.NewBoolVar(f"edfora_{tid}_{d}_{b}")
                                m.Add(ed_occ[tid, d, b] <= v)
                                grupos_fora.setdefault((pid_ed, d, k), []).append((v, tid, None, b + 1))
                            else:
                                m.Add(ed_occ[tid, d, b] == 0)
        z = [m.NewBoolVar(f"par_{k}_{j}") for j in range(len(PARES_ED))]
        m.AddExactlyOne(z)
        escolha_par[k] = z
        for j, (pa, pb) in enumerate(PARES_ED):
            for par in (pa, pb):
                tids_par = [tid for tid in tids_k if turmas[tid]["ano"] in par]
                for d in D:
                    for b in B:
                        termos = [ed_occ[tid, d, b] for tid in tids_par if (tid, d, b) in ed_occ]
                        if len(termos) > 1:
                            m.Add(sum(termos) <= 1).OnlyEnforceIf(z[j])

    # ----- multas (regras desejáveis) -----
    # (Componente em dias seguidos NÃO é multado: na escola isso é normal — Felipe, 01/11/2026.)
    n_janelas, n_turnos, n_dias = [], [], []
    usado_por_dia = {}
    for (pid, k, d) in sorted({(pp, kk, dd) for (pp, kk, dd, _b) in ocup}):
        o = [sum(ocup.get((pid, k, d, b), [])) for b in B]
        usado = m.NewBoolVar(f"u_{pid}_{k}_{d}")
        for b in B:
            if ocup.get((pid, k, d, b)):
                m.Add(o[b] <= usado)
        n_turnos.append(usado)
        usado_por_dia.setdefault((pid, d), []).append(usado)
        janela = m.NewBoolVar(f"j_{pid}_{k}_{d}")
        m.Add(janela >= o[0] + o[2] - o[1] - 1)     # aula no 1º e no 3º bloco, vago no 2º
        n_janelas.append(janela)
    for (pid, d), usados in usado_por_dia.items():
        dia = m.NewBoolVar(f"dia_{pid}_{d}")
        for u in usados:
            m.Add(u <= dia)
        n_dias.append(dia)
    # Dupla regência: os blocos marcados como "Dupla" (roxo) recebem no máximo as aulas que
    # passam da matrícula (6 blocos) e no máximo o que o professor pediu. Passar disso é
    # permitido (para não travar o horário), mas com multa alta.
    n_dupla_extra = []
    carga_prof = {}
    for pid, aulas_p in por_prof.items():
        carga_prof[pid] = sum(comps[cid]["blocos"] for _t, cid in aulas_p)
    ed_carga = {}
    for (pid, k, d, b), vs in ocup.items():
        if not eh_dupla(pid, d, k, b):
            continue
        ed_carga.setdefault(pid, []).extend(vs)
    for pid, vs in ed_carga.items():
        permitido = min(dados.get("dupla", {}).get(pid, 0), max(0, carga_prof.get(pid, 0) - MATRICULA_BLOCOS))
        if len(vs) <= permitido:
            continue
        extra = m.NewIntVar(0, len(vs), f"dupla_extra_{pid}")
        m.Add(extra >= sum(vs) - permitido)
        n_dupla_extra.append(extra)
    qualidade = (p["janela"] * sum(n_janelas) + p["turno_usado"] * sum(n_turnos) + p["dia_usado"] * sum(n_dias)
                 + p["dupla_extra"] * sum(n_dupla_extra))

    def novo_solver(segundos):
        sv = cp_model.CpSolver()
        sv.parameters.max_time_in_seconds = max(1.0, float(segundos))
        sv.parameters.num_search_workers = 2      # a VM é pequena (2 vCPUs)
        sv.parameters.random_seed = sementes
        return sv

    todas_fora = [v for g in grupos_fora.values() for v, *_ in g]
    soma_fora = sum(todas_fora) if todas_fora else 0
    # "Este turno do professor está sendo usado fora da disponibilidade?" — um sim/não por turno,
    # usado na análise das sugestões (para testar uma alternativa de cada vez).
    ativa_grupo = {}
    for chave, itens in grupos_fora.items():
        a = m.NewBoolVar(f"g_{chave[0]}_{chave[1]}_{chave[2]}")
        for v, *_ in itens:
            m.Add(v <= a)
        ativa_grupo[chave] = a

    def grupos_ativos(valor):
        """Pendências de uma solução: {(pid, d, k): [(tid, cid, bloco), ...]}"""
        ativos = {}
        for chave, itens in grupos_fora.items():
            for v, tid, cid, b in itens:
                if valor(v):
                    ativos.setdefault(chave, []).append((tid, cid, b))
        return ativos

    controle = controle if controle is not None else {}
    if paciencia is None:
        paciencia = max(10, min(30, int(limite_segundos) // 4))
    OK = (cp_model.OPTIMAL, cp_model.FEASIBLE)

    def resolver(modelo, sv, etapa=None):
        """Roda a busca com: números ao vivo, o botão Parar e a parada automática quando o
        horário deixa de melhorar por `paciencia` segundos (economiza processamento)."""
        estado = {"melhora": _time.time(), "obj": None}

        class _AoVivo(cp_model.CpSolverSolutionCallback):
            def on_solution_callback(self):
                obj = self.ObjectiveValue()
                if estado["obj"] is None or obj < estado["obj"] - 1e-6:
                    estado["obj"], estado["melhora"] = obj, _time.time()
                if etapa and grupos_fora:
                    try:
                        ativos_ = grupos_ativos(self.Value)
                        avisar({"etapa": etapa, "pendencias": sum(len(v) for v in ativos_.values()),
                                "pendencias_lista": _descrever_pendencias(ativos_, dados), "sugestoes": len(ativos_)})
                    except Exception:
                        pass

        if controle.get("parar"):
            return cp_model.UNKNOWN
        controle["solver"] = sv
        fim = _threading.Event()

        def vigia():
            while not fim.wait(0.5):
                if controle.get("parar"):
                    sv.stop_search()
                    return
                if paciencia and estado["obj"] is not None and _time.time() - estado["melhora"] > paciencia:
                    controle["parou_sozinho"] = True
                    sv.stop_search()
                    return

        _threading.Thread(target=vigia, daemon=True).start()
        try:
            return sv.Solve(modelo, _AoVivo())
        finally:
            fim.set()
            controle["solver"] = None

    tempo_total = 0.0
    if todas_fora:
        # Modo flexível em duas etapas: 1ª) o MENOR número possível de aulas fora da
        # disponibilidade; 2ª) com esse número travado, o horário de melhor qualidade.
        m.Minimize(soma_fora)
        sv1 = novo_solver(limite_segundos * 0.4)
        st1 = resolver(m, sv1, "Reduzindo as pendências…")
        tempo_total += sv1.WallTime()
        if controle.get("parar") and st1 in OK:
            solver, status = sv1, st1             # parou: fica com o melhor encontrado até aqui
        else:
            mq = m.clone()
            if st1 in OK:
                minimo = int(round(sv1.ObjectiveValue()))
                mq.Add(soma_fora <= minimo)
                for v in x.values():
                    mq.AddHint(v, sv1.Value(v))
            mq.Minimize(qualidade)
            controle.pop("parou_sozinho", None)    # vale o que acontecer nesta etapa final
            solver = novo_solver(max(1.0, limite_segundos - tempo_total))
            status = resolver(mq, solver, "Melhorando a qualidade do horário…")
            tempo_total += solver.WallTime()
            if status not in OK and st1 in OK:
                solver, status = sv1, st1
    else:
        m.Minimize(qualidade)
        solver = novo_solver(limite_segundos)
        status = resolver(m, solver)
        tempo_total += solver.WallTime()
    nome_status = {cp_model.OPTIMAL: "otimo", cp_model.FEASIBLE: "viavel", cp_model.INFEASIBLE: "impossivel",
                   cp_model.MODEL_INVALID: "invalido"}.get(status, "sem_solucao")
    saida = {"status": nome_status, "tempo": round(tempo_total, 1), "flexivel": flexivel,
             "interrompida": bool(controle.get("parar")), "parou_sozinho": bool(controle.get("parou_sozinho"))}
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return saida

    aulas = []
    for (tid, cid, d, b), v in x.items():
        if tid in livres and solver.Value(v):
            aulas.append({"turma_id": tid, "componente_id": cid, "professor_id": atrib.get((tid, cid)),
                          "dia": d, "bloco": b + 1, "turno": turmas[tid]["turno"]})
    pares = {}
    for k, z in escolha_par.items():
        j = next(i for i, v in enumerate(z) if solver.Value(v))
        pares[k] = [list(PARES_ED[j][0]), list(PARES_ED[j][1])]
    ativos = grupos_ativos(solver.Value)
    fora_lista = [{"professor_id": pid, "dia": d, "turno": k, "blocos": sorted({b for _, _, b in itens})}
                  for (pid, d, k), itens in ativos.items()]

    # ----- sugestões para cada pendência (estilo Urânia) -----
    # Para cada pendência, pergunta: "se este professor NÃO puder mesmo neste turno, existe
    # UM outro turno (de qualquer professor) que, liberado sozinho, resolve — mantendo as
    # demais pendências como estão?". Cada resposta é uma alternativa independente:
    #   mesmo total de pendências → "ajudará muito"; com mais aulas fora → "ajudará um pouco".
    sugestoes = []
    if ativos:
        total = sum(len(v) for v in ativos.values())
        chaves = sorted(ativos, key=lambda c: (dados["nomes"].get(c[0], ""), c[1], c[2]))
        prazo = _time.time() + tempo_sugestoes
        dica = {v.Index(): solver.Value(v) for v in x.values()}
        for i, chave in enumerate(chaves, start=1):
            pid, d, k = chave
            item = {"n": i, "professor_id": pid, "professor_nome": dados["nomes"].get(pid, "?"), "dia": d, "turno": k,
                    "blocos": sorted({b for _, _, b in ativos[chave]}),
                    "aulas": _rotulos_aulas(ativos[chave], dados), "sem_resposta": pid not in disp,
                    "muito": [], "pouco": [], "analisada": False}
            avisar({"etapa": f"Analisando sugestões ({i} de {len(chaves)})…", "pendencias": total,
                    "pendencias_lista": _descrever_pendencias(ativos, dados), "sugestoes": len(chaves)})
            ja_testadas = []
            for _tentativa in range(3):            # até 3 alternativas por pendência
                restante = prazo - _time.time()
                if restante < 1.0 or controle.get("parar"):
                    break
                mt = m.clone()
                for v, *_ in grupos_fora[chave]:
                    mt.Add(v == 0)
                novas = [ativa_grupo[c] for c in grupos_fora if c not in ativos]
                if novas:
                    mt.Add(sum(novas) <= 1)          # só UM turno novo liberado
                for c in ja_testadas:
                    mt.Add(ativa_grupo[c] == 0)
                mt.Minimize(soma_fora)
                for v in x.values():
                    mt.AddHint(v, dica[v.Index()])
                svt = novo_solver(min(3.0, max(1.0, restante / max(1, len(chaves) - i + 1))))
                controle["solver"] = svt
                stt = svt.Solve(mt)
                controle["solver"] = None
                if stt not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                    break
                novos = grupos_ativos(svt.Value)
                alternativa = next((c for c in novos if c not in ativos), None)
                if alternativa is None:
                    break
                novo_total = int(round(svt.ObjectiveValue()))
                destino = "muito" if novo_total <= total else "pouco"
                pa, da, ka = alternativa
                item[destino].append({"professor_id": pa, "professor_nome": dados["nomes"].get(pa, "?"), "dia": da, "turno": ka,
                                      "blocos": sorted({b for _, _, b in novos[alternativa]})})
                ja_testadas.append(alternativa)
            item["analisada"] = not controle.get("parar")
            sugestoes.append(item)

    saida.update({
        "aulas": aulas, "pares_ed": pares, "fora": fora_lista, "sugestoes": sugestoes,
        "indicadores": {"janelas": int(sum(solver.Value(v) for v in n_janelas)),
                        "turnos_usados": int(sum(solver.Value(v) for v in n_turnos)),
                        "dupla_fora": int(sum(solver.Value(v) for v in n_dupla_extra)),
                        **_indicador_dia_inteiro(aulas + fixas),
                        "fora_disponibilidade": len(fora_lista),
                        "pendencias": sum(len(v) for v in ativos.values()),
                        "sugestoes": sum(1 + len(s["muito"]) + len(s["pouco"]) for s in sugestoes)},
        "objetivo": int(solver.ObjectiveValue()),
    })
    return saida


def _indicador_dia_inteiro(aulas: list) -> dict:
    """Para quem dá aula nos dois turnos: em quantos dias ficou manhã + tarde (dia inteiro),
    comparado com o máximo possível (o menor entre seus turnos de manhã e de tarde)."""
    turnos_prof = {}
    for a in aulas:
        if a.get("professor_id"):
            turnos_prof.setdefault(a["professor_id"], set()).add((a["dia"], a["turno"]))
    inteiros = possiveis = profs = 0
    for pid, tt in turnos_prof.items():
        manhas = {d for d, k in tt if k == "m"}
        tardes = {d for d, k in tt if k == "t"}
        if manhas and tardes:
            profs += 1
            inteiros += len(manhas & tardes)
            possiveis += min(len(manhas), len(tardes))
    return {"dias_inteiros": inteiros, "dias_inteiros_possiveis": possiveis, "profs_dois_turnos": profs}


def _rotulos_aulas(itens, dados) -> list:
    """[(tid, cid, bloco)] -> ['Ciências 703', ...] (cid None = Educação Digital)."""
    rot = []
    for tid, cid, _ in itens:
        nome = dados["comps"][cid]["nome"] if cid in dados["comps"] else "Educação Digital"
        txt = f'{nome} {dados["turmas"][tid]["nome"]}'
        if txt not in rot:
            rot.append(txt)
    return rot


def _descrever_pendencias(ativos, dados) -> list:
    return [{"professor_id": pid, "professor_nome": dados["nomes"].get(pid, "?"), "dia": d, "turno": k,
             "blocos": sorted({b for _, _, b in itens}), "aulas": _rotulos_aulas(itens, dados)}
            for (pid, d, k), itens in sorted(ativos.items(), key=lambda c: (dados["nomes"].get(c[0][0], ""), c[0][1]))]


# ---------- versões geradas: execução em segundo plano ----------

import threading as _threading
import json as _json
import time as _time

_TRAVA_GERACAO = _threading.Lock()     # um horário por vez (a VM é pequena)
_GERACOES = {}                          # versao_id -> {"inicio": t, "limite": s, "etapa": texto}


def _marcar_geracoes_interrompidas():
    """Se o sistema reiniciou no meio de uma geração, a versão fica marcada como erro
    (em vez de 'gerando' para sempre). Só muda o status — não mexe em nenhum outro dado."""
    conn = _db()
    conn.execute("""UPDATE horario_versoes SET status = 'erro',
                    mensagem = 'Interrompida: o sistema reiniciou durante a geração. Gere de novo.'
                    WHERE status = 'gerando'""")
    conn.commit()
    conn.close()


def _pre_requisitos_geracao(conn, ano: int) -> list:
    """O que impede de começar a gerar (diferente da viabilidade: aqui é o mínimo)."""
    erros = []
    if not _ortools_disponivel():
        erros.append("O OR-Tools não está instalado no servidor. Na VM, rode: pip install ortools (dentro da venv do sistema) e reinicie o serviço.")
    comps = _componentes(conn, ano)
    turmas = _turmas(conn, ano)
    if not turmas:
        erros.append("Nenhuma turma cadastrada.")
    soma = sum(_blocos_comp(c) for c in comps)
    if comps and soma != BLOCOS_SEMANA:
        erros.append(f"A matriz soma {soma * 2} tempos; precisa somar {BLOCOS_SEMANA * 2}.")
    atrib = _atribuicoes(conn, ano)
    faltando = sum(1 for t in turmas for c in comps if _blocos_comp(c) > 0 and (t["id"], c["id"]) not in atrib)
    if faltando:
        erros.append(f"{faltando} aula(s) ainda sem professor em “Quem dá cada aula”.")
    return erros


ROTULO_TURNO_VERSAO = {"m": "Manhã", "t": "Tarde", "mt": "Manhã e tarde"}


def _aulas_da_versao(conn, versao_id, turno: str) -> list:
    """Aulas de uma versão, só do turno pedido ('m' ou 't'), como dicionários simples."""
    if not versao_id:
        return []
    return [dict(r) for r in conn.execute("SELECT * FROM horario_aulas WHERE versao_id = ? AND turno = ?", (versao_id, turno)).fetchall()]


def _versao_concluida(v) -> bool:
    """Versão gerada sem nenhuma pendência (todas as aulas dentro da disponibilidade)."""
    try:
        fora = _json.loads(v["fora"] or "[]")
    except (ValueError, TypeError):
        fora = []
    return v["status"] == "pronta" and (v["modo"] or "") != "importado" and not fora


def _versao_protegida(v) -> bool:
    """Protegida = não pode ser excluída. Toda versão concluída nasce protegida; a gestão também
    pode proteger qualquer outra. A proteção só sai quando uma versão mais nova é marcada como
    melhor que ela (fica 'substituída')."""
    if v["status"] != "pronta" or v["substituida_por"]:
        return False
    return bool(v["protegida"]) or _versao_concluida(v)


def _nome_versao(v) -> str:
    return (v["nome"] or "").strip() if "nome" in v.keys() else ""


def _rotulo_versao(v) -> str:
    """'#22 — Manhã definitiva' (ou só '#22' se não tiver nome). Texto puro (escape ao usar)."""
    nome = _nome_versao(v)
    return f'#{v["id"]}' + (f" — {nome}" if nome else "")


def _versao_no_final(conn, versao_id: int) -> bool:
    return bool(conn.execute("SELECT 1 FROM horario_final WHERE versao_m = ? OR versao_t = ?", (versao_id, versao_id)).fetchone())


def _versoes_com_turno(conn, ano: int, turno: str) -> list:
    """Versões prontas que contêm o turno ('m' ou 't')."""
    return conn.execute("""SELECT * FROM horario_versoes WHERE ano_letivo = ? AND status = 'pronta'
                           AND (COALESCE(turno, 'mt') = ? OR COALESCE(turno, 'mt') = 'mt') ORDER BY id DESC""", (ano, turno)).fetchall()


def _executar_geracao(versao_id: int, ano: int, limite: int, turno: str = "mt", base_id: Optional[int] = None):
    """Roda em segundo plano (thread). Tenta primeiro respeitando 100% da disponibilidade;
    se não existir horário assim, roda o modo flexível (diagnóstico).
    turno: 'm', 't' ou 'mt'. base_id: versão já pronta do OUTRO turno, que entra travada para
    conectar os dias dos professores que trabalham nos dois turnos ("dia inteiro")."""
    turnos = tuple(turno)
    controle = _GERACOES.setdefault(versao_id, {"inicio": _time.time(), "limite": limite, "etapa": "Aguardando a geração anterior terminar…"})
    with _TRAVA_GERACAO:
        conn = _db()
        try:
            if controle.get("parar"):
                conn.execute("UPDATE horario_versoes SET status = 'erro', mensagem = ? WHERE id = ?",
                             ("Cancelada antes de começar.", versao_id))
                conn.commit()
                return
            dados = _dados_geracao(conn, ano)
            outro = "t" if turno == "m" else ("m" if turno == "t" else None)
            fixas = _aulas_da_versao(conn, base_id, outro) if (base_id and outro) else []
            controle.update({"inicio": _time.time(), "limite": limite, "etapa": "Procurando um horário que respeite toda a disponibilidade…"})
            r = _resolver_horario(dados, limite_segundos=limite, flexivel=False, turnos=turnos, fixas=fixas, controle=controle)
            if r["status"] not in ("otimo", "viavel") and not controle.get("parar"):
                controle.update({"inicio": _time.time(), "limite": limite, "flexivel": True,
                                 "etapa": "Não existe horário dentro da disponibilidade informada. Procurando o horário com o menor número de aulas fora dela…"})

                def ao_vivo(info):
                    if controle.get("parar"):
                        info = {k: v for k, v in info.items() if k != "etapa"}
                    controle.update(info)
                r = _resolver_horario(dados, limite_segundos=limite, flexivel=True, progresso=ao_vivo,
                                      tempo_sugestoes=max(15, min(60, limite // 2)), turnos=turnos, fixas=fixas, controle=controle)
            if r["status"] not in ("otimo", "viavel"):
                msg = ("Interrompida antes de o gerador encontrar um horário completo. Ajuste a disponibilidade, se quiser, e gere de novo."
                       if controle.get("parar") else
                       "Nenhum horário encontrado, nem com a disponibilidade flexível. Confira a viabilidade "
                       "(matriz, turmas, Educação Digital) ou tente com mais tempo.")
                conn.execute("UPDATE horario_versoes SET status = 'erro', resultado = ?, mensagem = ? WHERE id = ?",
                             (r["status"], msg, versao_id))
                conn.commit()
                return
            turmas = dados["turmas"]
            comps = dados["comps"]
            for a in r["aulas"]:
                conn.execute("""INSERT INTO horario_aulas (versao_id, turma_id, componente_id, professor_id, turno, dia, bloco,
                                turma_nome, componente_nome, professor_nome) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                             (versao_id, a["turma_id"], a["componente_id"], a["professor_id"], a["turno"], a["dia"], a["bloco"],
                              turmas[a["turma_id"]]["nome"], comps[a["componente_id"]]["nome"], dados["nomes"].get(a["professor_id"], "")))
            ed_info = {k: {"pares": v, "professor_id": dados["ed"].get(k), "professor_nome": dados["nomes"].get(dados["ed"].get(k), "")}
                       for k, v in r["pares_ed"].items()}
            fora = [dict(f, professor_nome=dados["nomes"].get(f["professor_id"], "")) for f in r["fora"]]
            # Quem tem aula mas não respondeu a coleta foi tratado como disponível em tudo — registrar para avisar.
            tids_turno = {tid for tid, t in dados["turmas"].items() if t["turno"] in turnos}
            com_aula = {pid for (tid, _c), pid in dados["atrib"].items() if tid in tids_turno} | \
                       {pid for k, pid in dados["ed"].items() if pid and k in turnos}
            r["indicadores"]["sem_resposta"] = sorted((dados["nomes"].get(p, "?") for p in com_aula if p not in dados["disp"]), key=str.lower)
            if r.get("interrompida"):
                mensagem = "Interrompida por você: este é o melhor horário encontrado até a parada."
                if r.get("fora"):
                    mensagem += " As sugestões podem estar incompletas."
            elif r.get("parou_sozinho"):
                mensagem = "Concluída antes do tempo limite: o horário parou de melhorar, então o gerador encerrou para economizar processamento."
            else:
                mensagem = ""
            conn.execute("UPDATE horario_versoes SET turno = ?, base_versao_id = ?, mensagem = ? WHERE id = ?",
                         (turno, base_id, mensagem, versao_id))
            conn.execute("""UPDATE horario_versoes SET status = 'pronta', modo = ?, resultado = ?, tempo = ?, indicadores = ?,
                            pares_ed = ?, fora = ?, ed_anos = ?, sugestoes = ? WHERE id = ?""",
                         ("flexivel" if r["flexivel"] else "estrito", r["status"], r["tempo"], _json.dumps(r["indicadores"]),
                          _json.dumps(ed_info), _json.dumps(fora, ensure_ascii=False),
                          _json.dumps({cid: sorted(c["ed_anos"]) for cid, c in comps.items() if c["ed_anos"]}),
                          _json.dumps(r.get("sugestoes", []), ensure_ascii=False), versao_id))
            conn.commit()
        except Exception as erro:  # registra o erro na versão em vez de sumir em silêncio
            print(f"[horarios] geração {versao_id} falhou: {erro}")
            conn.execute("UPDATE horario_versoes SET status = 'erro', mensagem = ? WHERE id = ?", (f"Erro inesperado: {erro}", versao_id))
            conn.commit()
        finally:
            _GERACOES.pop(versao_id, None)
            conn.close()


# ---------- tela: gerar e listar versões ----------

@router.get("/horarios/geracao", response_class=HTMLResponse)
def geracao_inicio(request: Request, ano: str = "", msg: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    pre = _pre_requisitos_geracao(conn, ano_i)
    analise = _analisar_viabilidade(conn, ano_i)
    versoes = conn.execute("""SELECT v.*, p.nome AS autor FROM horario_versoes v LEFT JOIN professores p ON p.id = v.criada_por
                              WHERE v.ano_letivo = ? ORDER BY v.id DESC""", (ano_i,)).fetchall()
    conn.close()

    if pre:
        bloco_gerar = ('<div class="hd-erros"><strong>Antes de gerar:</strong><br>' + "".join(f"• {_e(x)}<br>" for x in pre) + "</div>")
    else:
        aviso_viab = ""
        if analise["n_erros"]:
            aviso_viab = (f'<div class="hd-avisos" style="display:block;">⚠️ A viabilidade aponta <strong>{analise["n_erros"]} impedimento(s)</strong>. '
                          'Dá para gerar mesmo assim: o gerador vai montar o horário com o menor número possível de aulas fora da '
                          f'disponibilidade e mostrar quais são. <a href="/horarios/configuracao/viabilidade?ano={ano_i}">Ver viabilidade</a></div>')
        ocupado = _TRAVA_GERACAO.locked()

        def opcoes_base(turno_base):
            conn2 = _db()
            vs = _versoes_com_turno(conn2, ano_i, turno_base)
            conn2.close()
            ops = '<option value="">não conectar</option>'
            for i, vv in enumerate(vs):
                ii = _json.loads(vv["indicadores"] or "{}")
                pend = "sem pendências" if vv["modo"] == "estrito" else f'{ii.get("pendencias", "?")} pendência(s)'
                ops += (f'<option value="{vv["id"]}"{" selected" if i == 0 else ""}>{_e(_rotulo_versao(vv))} — '
                        f'{ROTULO_TURNO_VERSAO.get(vv["turno"] or "mt")} — {pend}{" · 🔒" if _versao_protegida(vv) else ""}</option>')
            return ops
        opts_base_m = opcoes_base("m")
        opts_base_t = opcoes_base("t")
        bloco_gerar = f"""
            {aviso_viab}
            <form method="post" action="/horarios/geracao/gerar?ano={ano_i}" style="display:flex; flex-wrap:wrap; gap:12px; align-items:flex-end;">
                <label style="margin:0;">Turno
                    <select name="turno" id="hg-turno" style="width:190px;" onchange="hgTurno()">
                        <option value="m">Só a manhã</option>
                        <option value="t">Só a tarde</option>
                        <option value="mt">Manhã e tarde juntas</option>
                    </select>
                </label>
                <label style="margin:0;" id="hg-base-m">Conectar com a manhã da versão
                    <select name="base_m" style="width:230px;">{opts_base_m}</select>
                </label>
                <label style="margin:0;" id="hg-base-t">Conectar com a tarde da versão
                    <select name="base_t" style="width:230px;">{opts_base_t}</select>
                </label>
                <label style="margin:0;">Tempo de busca
                    <select name="limite" style="width:200px;">
                        <option value="60">1 minuto (rascunho)</option>
                        <option value="120" selected>2 minutos</option>
                        <option value="300">5 minutos (melhor qualidade)</option>
                    </select>
                </label>
                <button type="submit" class="btn btn-primary" {"disabled" if ocupado else ""}>🚀 Gerar horário</button>
                {'<span style="font-size:12px; color:var(--text-muted);">Já existe uma geração em andamento — aguarde terminar.</span>' if ocupado else ""}
            </form>
            <script>
            function hgTurno() {{
              var t = document.getElementById('hg-turno').value;
              document.getElementById('hg-base-m').style.display = (t === 't') ? '' : 'none';
              document.getElementById('hg-base-t').style.display = (t === 'm') ? '' : 'none';
            }}
            hgTurno();
            </script>
            <div class="tip" style="margin-top:12px; font-size:12px;">💡 <strong>Como você faz no Urânia:</strong> gere primeiro <strong>só a manhã</strong>; depois gere
            <strong>só a tarde conectada à manhã escolhida</strong>. A manhã fica travada e o gerador coloca a tarde de quem trabalha nos dois turnos
            nos mesmos dias da manhã, para o professor ficar o dia inteiro — sem você precisar mexer na disponibilidade.
            No fim, escolha a manhã e a tarde em <a href="/horarios/final?ano={ano_i}">Horário final</a>.</div>
            <p style="font-size:12px; color:var(--text-muted); margin:10px 0 0;">Mais tempo = horário melhor (menos janelas e turnos picados). Se a disponibilidade não
            permitir nenhum horário, o gerador roda uma segunda busca de diagnóstico e depois analisa as sugestões para cada pendência —
            o tempo total pode passar do dobro. Você acompanha as pendências ao vivo.</p>"""

    linhas = ""
    for v in versoes:
        ind = _json.loads(v["indicadores"]) if v["indicadores"] else {}
        if v["status"] == "pronta":
            if v["modo"] == "importado":
                situacao = f'📥 Importado do Urânia · {ind.get("fora_disponibilidade", 0)} turno(s) fora do formulário'
            elif v["modo"] == "estrito":
                situacao = "✅ Dentro da disponibilidade"
            else:
                situacao = f'⚠️ {ind.get("pendencias", ind.get("fora_disponibilidade", "?"))} pendência(s) · {ind.get("sugestoes", "?")} sugestões'
            qual = f'{ind.get("janelas", "—")} janelas · {ind.get("turnos_usados", "—")} turnos de presença'
        elif v["status"] == "gerando":
            situacao, qual = "⏳ Gerando…", ""
        else:
            situacao, qual = "❌ Erro", _e(v["mensagem"] or "")
        turno_txt = ROTULO_TURNO_VERSAO.get(v["turno"] or "mt")
        if v["base_versao_id"]:
            turno_txt += f'<div style="font-size:11px; color:var(--text-muted);">conectada à #{v["base_versao_id"]}</div>'
        nome_v = _nome_versao(v)
        if _versao_protegida(v):
            selo = ('<div style="font-size:11px; color:#15803d; font-weight:700;" title="Não pode ser excluída até uma versão mais nova '
                    'ser marcada como melhor que ela">🔒 protegida</div>')
            excluir_html = ('<span class="btn" style="padding:3px 8px; font-size:12px; opacity:.55; cursor:not-allowed;" '
                            'title="Versão protegida: só pode ser excluída depois que uma versão mais nova for marcada como melhor que ela">🔒</span>')
        else:
            selo = (f'<div style="font-size:11px; color:var(--text-muted);">↪️ substituída pela #{v["substituida_por"]}</div>'
                    if v["substituida_por"] else "")
            excluir_html = (f'<form method="post" action="/horarios/geracao/versao/{v["id"]}/excluir" style="display:inline;" '
                            f'onsubmit="return confirm(\'Excluir esta versão do horário?\');">'
                            f'<button type="submit" class="btn" style="padding:3px 8px; font-size:12px; color:var(--red);">🗑️</button></form>')
        linhas += f"""<tr style="border-top:1px solid var(--border);">
            <td style="padding:8px;"><strong>#{v["id"]}</strong>{f'<div style="font-size:13px; font-weight:600; color:#0f766e;">{_e(nome_v)}</div>' if nome_v else ""}{selo}</td>
            <td style="padding:8px; font-size:13px;">{turno_txt}</td>
            <td style="padding:8px; font-size:12px; white-space:nowrap;">{_ts_br(v["criada_em"])}<div style="color:var(--text-muted);">{_e(v["autor"] or "")}</div></td>
            <td style="padding:8px;">{situacao}</td>
            <td style="padding:8px; font-size:12px;">{qual}</td>
            <td style="padding:8px; white-space:nowrap;">
                <a href="/horarios/geracao/versao/{v["id"]}" class="btn" style="padding:3px 10px; font-size:12px;">Abrir</a>
                {excluir_html}
            </td>
        </tr>"""
    tabela = (f"""<table style="width:100%; border-collapse:collapse; font-size:13px;">
        <thead><tr style="background:var(--bg-subtle);"><th style="padding:8px; text-align:left;">Versão</th><th style="padding:8px; text-align:left;">Turno</th><th style="padding:8px; text-align:left;">Gerada em</th>
        <th style="padding:8px; text-align:left;">Situação</th><th style="padding:8px; text-align:left;">Qualidade</th><th style="padding:8px;"></th></tr></thead>
        <tbody>{linhas}</tbody></table>""" if linhas else '<p style="color:var(--text-muted); font-size:13px;">Nenhuma versão gerada ainda.</p>')

    msgs = {"excluida": "Versão excluída.", "ocupado": "Já existe uma geração em andamento. Aguarde terminar.",
            "protegida": "🔒 Essa versão está protegida e não foi excluída. Para liberar, abra uma versão mais nova e marque que ela é melhor.",
            "nofinal": "📌 Essa versão está escolhida no Horário final e não foi excluída. Troque a escolha no Horário final antes."}
    conteudo = _cabecalho_config("🚀 Gerar horário", "Monta o horário inteiro automaticamente, respeitando as regras da escola. Cada geração vira uma versão — dá para comparar e escolher.",
                                 "geracao", ano_i, _msg_box(msgs.get(msg, ""), erro=(msg in ("ocupado", "protegida", "nofinal")))) + f"""
        {_CSS_FORM}
        <div class="card" style="padding:16px; margin-bottom:16px;">{bloco_gerar}</div>
        <div class="card" style="padding:16px;"><h2 style="margin:0 0 10px; font-size:15px;">Versões geradas</h2>{tabela}</div>"""
    return _pagina(request, "Gerar horário", conteudo, "horarios-geracao")


@router.post("/horarios/geracao/gerar")
async def geracao_gerar(request: Request, ano: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    try:
        limite = int(form.get("limite") or 120)
    except ValueError:
        limite = 120
    limite = max(10, min(limite, 600))
    conn = _db()
    ano_i = _ano_config(conn, ano)
    if _pre_requisitos_geracao(conn, ano_i):
        conn.close()
        return RedirectResponse(f"/horarios/geracao?ano={ano_i}", status_code=303)
    if _TRAVA_GERACAO.locked():
        conn.close()
        return RedirectResponse(f"/horarios/geracao?ano={ano_i}&msg=ocupado", status_code=303)
    turno = form.get("turno") if form.get("turno") in ("m", "t", "mt") else "mt"
    base_id = None
    campo_base = {"m": "base_t", "t": "base_m"}.get(turno)
    if campo_base and str(form.get(campo_base) or "").isdigit():
        outro = "t" if turno == "m" else "m"
        base = conn.execute("""SELECT id FROM horario_versoes WHERE id = ? AND ano_letivo = ? AND status = 'pronta'
                               AND COALESCE(turno, 'mt') IN (?, 'mt')""", (int(form.get(campo_base)), ano_i, outro)).fetchone()
        base_id = base["id"] if base else None
    cur = conn.execute("""INSERT INTO horario_versoes (ano_letivo, criada_por, status, limite_segundos, turno, base_versao_id)
                          VALUES (?, ?, 'gerando', ?, ?, ?)""", (ano_i, prof["id"], limite, turno, base_id))
    versao_id = cur.lastrowid
    conn.commit()
    conn.close()
    _GERACOES[versao_id] = {"inicio": _time.time(), "limite": limite, "etapa": "Preparando os dados…"}
    _threading.Thread(target=_executar_geracao, args=(versao_id, ano_i, limite, turno, base_id), daemon=True).start()
    return RedirectResponse(f"/horarios/geracao/versao/{versao_id}", status_code=303)


def _pedir_parada(versao_id: int) -> bool:
    """Pede para a geração em andamento parar (o gerador salva o melhor horário até ali)."""
    est = _GERACOES.get(versao_id)
    if not est:
        return False
    est["parar"] = True
    est["etapa"] = "Parando… salvando o melhor horário encontrado até agora."
    sv = est.get("solver")
    if sv is not None:
        try:
            sv.stop_search()
        except Exception:
            pass
    return True


@router.post("/horarios/geracao/versao/{versao_id}/parar")
def geracao_parar(request: Request, versao_id: int):
    from fastapi.responses import JSONResponse
    prof, negado = _exige_gestao(request)
    if negado:
        return JSONResponse({"ok": False, "mensagem": "Acesso restrito à gestão."}, status_code=403)
    if _pedir_parada(versao_id):
        return JSONResponse({"ok": True, "mensagem": "Parando… o melhor horário encontrado até agora será salvo."})
    return JSONResponse({"ok": False, "mensagem": "Esta geração já terminou."})


@router.post("/horarios/geracao/versao/{versao_id}/gerar-de-novo")
def geracao_gerar_de_novo(request: Request, versao_id: int):
    """Gera outra versão com as mesmas escolhas (turno, versão conectada, tempo), lendo a
    disponibilidade como está agora. Se esta versão ainda está gerando, para ela antes."""
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    v = conn.execute("SELECT * FROM horario_versoes WHERE id = ?", (versao_id,)).fetchone()
    if not v or v["modo"] == "importado":
        conn.close()
        return RedirectResponse("/horarios/geracao", status_code=303)
    ano_i = v["ano_letivo"]
    if _pre_requisitos_geracao(conn, ano_i):
        conn.close()
        return RedirectResponse(f"/horarios/geracao?ano={ano_i}", status_code=303)
    outras = [vid for vid, est in list(_GERACOES.items()) if vid != versao_id and not est.get("parar")]
    if outras:
        conn.close()
        return RedirectResponse(f"/horarios/geracao?ano={ano_i}&msg=ocupado", status_code=303)
    if v["status"] == "gerando":
        _pedir_parada(versao_id)
    turno = (v["turno"] or "mt") if v["turno"] in ("m", "t", "mt") else "mt"
    base_id = None
    if v["base_versao_id"]:
        base = conn.execute("SELECT id FROM horario_versoes WHERE id = ? AND status = 'pronta'", (v["base_versao_id"],)).fetchone()
        base_id = base["id"] if base else None
    limite = max(10, min(int(v["limite_segundos"] or 120), 600))
    cur = conn.execute("""INSERT INTO horario_versoes (ano_letivo, criada_por, status, limite_segundos, turno, base_versao_id)
                          VALUES (?, ?, 'gerando', ?, ?, ?)""", (ano_i, prof["id"], limite, turno, base_id))
    novo_id = cur.lastrowid
    conn.commit()
    conn.close()
    _GERACOES[novo_id] = {"inicio": _time.time(), "limite": limite,
                          "etapa": "Aguardando a geração anterior parar…" if _TRAVA_GERACAO.locked() else "Preparando os dados…"}
    _threading.Thread(target=_executar_geracao, args=(novo_id, ano_i, limite, turno, base_id), daemon=True).start()
    return RedirectResponse(f"/horarios/geracao/versao/{novo_id}", status_code=303)


@router.post("/horarios/geracao/versao/{versao_id}/excluir")
def geracao_excluir(request: Request, versao_id: int):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    v = conn.execute("SELECT * FROM horario_versoes WHERE id = ?", (versao_id,)).fetchone()
    if v and _versao_protegida(v):
        conn.close()
        return RedirectResponse(f"/horarios/geracao?ano={v['ano_letivo']}&msg=protegida", status_code=303)
    if v and _versao_no_final(conn, versao_id):
        conn.close()
        return RedirectResponse(f"/horarios/geracao?ano={v['ano_letivo']}&msg=nofinal", status_code=303)
    if v and v["status"] != "gerando":
        conn.execute("DELETE FROM horario_aulas WHERE versao_id = ?", (versao_id,))   # sem CASCADE: apaga as aulas antes
        conn.execute("UPDATE horario_final SET versao_m = NULL WHERE versao_m = ?", (versao_id,))
        conn.execute("UPDATE horario_final SET versao_t = NULL WHERE versao_t = ?", (versao_id,))
        conn.execute("DELETE FROM horario_versoes WHERE id = ?", (versao_id,))
        conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/geracao?ano={v['ano_letivo'] if v else ''}&msg=excluida", status_code=303)


@router.post("/horarios/geracao/versao/{versao_id}/renomear")
async def geracao_renomear(request: Request, versao_id: int):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    nome = " ".join(str(form.get("nome") or "").split())[:80]
    conn = _db()
    v = conn.execute("SELECT id FROM horario_versoes WHERE id = ?", (versao_id,)).fetchone()
    if v:
        conn.execute("UPDATE horario_versoes SET nome = ? WHERE id = ?", (nome or None, versao_id))
        conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/geracao/versao/{versao_id}?msg=renomeada", status_code=303)


@router.post("/horarios/geracao/versao/{versao_id}/proteger")
def geracao_proteger(request: Request, versao_id: int):
    """Protege à mão uma versão que não está concluída (ex.: a melhor até agora, com 1 pendência)."""
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    conn.execute("UPDATE horario_versoes SET protegida = 1, substituida_por = NULL, substituida_em = NULL WHERE id = ? AND status = 'pronta'",
                 (versao_id,))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/geracao/versao/{versao_id}?msg=protegida", status_code=303)


@router.post("/horarios/geracao/versao/{versao_id}/desproteger")
def geracao_desproteger(request: Request, versao_id: int):
    """Tira a proteção posta à mão. Versão concluída não sai daqui: só quando outra for marcada como melhor."""
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    v = conn.execute("SELECT * FROM horario_versoes WHERE id = ?", (versao_id,)).fetchone()
    if v and not _versao_concluida(v):
        conn.execute("UPDATE horario_versoes SET protegida = 0 WHERE id = ?", (versao_id,))
        conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/geracao/versao/{versao_id}?msg=desprotegida", status_code=303)


@router.post("/horarios/geracao/versao/{versao_id}/melhor")
async def geracao_marcar_melhor(request: Request, versao_id: int):
    """Esta versão (mais nova) é melhor que a anterior escolhida: a anterior perde a proteção
    (fica 'substituída' e pode ser excluída) e esta passa a ser protegida."""
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    ant = str(form.get("anterior") or "").strip()
    conn = _db()
    nova = conn.execute("SELECT * FROM horario_versoes WHERE id = ?", (versao_id,)).fetchone()
    velha = conn.execute("SELECT * FROM horario_versoes WHERE id = ?", (int(ant),)).fetchone() if ant.isdigit() else None
    if not (nova and velha and nova["status"] == "pronta" and velha["id"] < nova["id"]
            and velha["ano_letivo"] == nova["ano_letivo"] and _versao_protegida(velha)):
        conn.close()
        return RedirectResponse(f"/horarios/geracao/versao/{versao_id}?msg=melhor_erro", status_code=303)
    conn.execute("UPDATE horario_versoes SET substituida_por = ?, substituida_em = CURRENT_TIMESTAMP, protegida = 0 WHERE id = ?",
                 (versao_id, velha["id"]))
    conn.execute("UPDATE horario_versoes SET protegida = 1, substituida_por = NULL, substituida_em = NULL WHERE id = ?", (versao_id,))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/geracao/versao/{versao_id}?msg=melhor&ant={velha['id']}", status_code=303)


@router.post("/horarios/geracao/versao/{versao_id}/desfazer-substituicao")
def geracao_desfazer_substituicao(request: Request, versao_id: int):
    """Marcou como melhor por engano: a versão antiga volta a ficar protegida."""
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    conn.execute("UPDATE horario_versoes SET substituida_por = NULL, substituida_em = NULL, protegida = 1 WHERE id = ? AND status = 'pronta'",
                 (versao_id,))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/geracao/versao/{versao_id}?msg=restaurada", status_code=303)


def _cartao_nome_protecao_html(conn, v) -> str:
    """Na tela da versão: nome da versão, situação da proteção e 'esta é melhor que a #N'."""
    vid = v["id"]
    nome = _nome_versao(v)
    form_nome = f"""
        <form method="post" action="/horarios/geracao/versao/{vid}/renomear" style="display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin:0;">
            <label style="margin:0; font-size:13px; font-weight:600;">🏷️ Nome da versão</label>
            <input type="text" name="nome" value="{_e(nome)}" maxlength="80" placeholder="Ex.: Manhã definitiva, Tarde com troca da Ana…"
                   style="max-width:360px; margin:0;">
            <button type="submit" class="btn" style="margin:0;">💾 Renomear</button>
        </form>"""
    if v["status"] != "pronta":
        return f'<div class="card hg-nao-imprimir" style="padding:12px 16px; margin-bottom:14px;">{form_nome}</div>'

    if _versao_protegida(v):
        motivo = "concluída, sem pendências" if _versao_concluida(v) else "protegida por você"
        situacao = (f'<div style="font-size:13px;"><strong style="color:#15803d;">🔒 Versão protegida</strong> ({motivo}) — '
                    'não pode ser excluída. Ela só é liberada quando você gerar uma versão nova e marcar, na versão nova, que ela é melhor que esta.</div>')
        if not _versao_concluida(v):
            situacao += (f'<form method="post" action="/horarios/geracao/versao/{vid}/desproteger" style="margin:6px 0 0;">'
                         '<button type="submit" class="btn" style="font-size:12px; padding:3px 10px;">🔓 Tirar a proteção</button></form>')
    elif v["substituida_por"]:
        situacao = (f'<div style="font-size:13px;"><strong style="color:#b45309;">↪️ Substituída</strong> — em {_ts_br(v["substituida_em"])} você marcou que a '
                    f'<a href="/horarios/geracao/versao/{v["substituida_por"]}">versão #{v["substituida_por"]}</a> é melhor que esta. '
                    'Agora ela pode ser excluída na lista de versões.</div>'
                    f'<form method="post" action="/horarios/geracao/versao/{vid}/desfazer-substituicao" style="margin:6px 0 0;">'
                    '<button type="submit" class="btn" style="font-size:12px; padding:3px 10px;">↩️ Desfazer (proteger esta versão de novo)</button></form>')
    else:
        situacao = ('<div style="font-size:13px;">🔓 <strong>Sem proteção</strong> — pode ser excluída na lista de versões.</div>'
                    f'<form method="post" action="/horarios/geracao/versao/{vid}/proteger" style="margin:6px 0 0;">'
                    '<button type="submit" class="btn" style="font-size:12px; padding:3px 10px;" '
                    'title="Use para guardar a melhor versão até agora, mesmo com pendências">🔒 Proteger esta versão</button></form>')

    # versões anteriores protegidas que esta pode substituir
    anteriores = [a for a in conn.execute("""SELECT * FROM horario_versoes WHERE ano_letivo = ? AND id < ? AND status = 'pronta'
                                             ORDER BY id DESC""", (v["ano_letivo"], vid)).fetchall() if _versao_protegida(a)]
    melhor = ""
    if anteriores:
        turno_v = v["turno"] or "mt"
        ops = "".join(
            f'<option value="{a["id"]}"{" selected" if i == 0 else ""}>{_e(_rotulo_versao(a))} — {ROTULO_TURNO_VERSAO.get(a["turno"] or "mt")}'
            f'{"" if (a["turno"] or "mt") == turno_v else " (outro turno)"}</option>'
            for i, a in enumerate(sorted(anteriores, key=lambda a: (0 if (a["turno"] or "mt") == turno_v else 1, -a["id"]))))
        melhor = f"""
        <form method="post" action="/horarios/geracao/versao/{vid}/melhor" style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;
              margin:10px 0 0; padding-top:10px; border-top:1px dashed var(--border, #e2e8f0);"
              onsubmit="return confirm('Confirmar que esta versão (#{vid}) é melhor que a escolhida? A anterior perde a proteção e passa a poder ser excluída.');">
            <span style="font-size:13px;">🏆 <strong>Esta versão é melhor que</strong></span>
            <select name="anterior" style="max-width:380px; margin:0;">{ops}</select>
            <button type="submit" class="btn btn-primary" style="margin:0;">✔️ Marcar como melhor</button>
            <span style="font-size:12px; color:var(--text-muted); flex-basis:100%;">A anterior fica marcada como “substituída” e só então pode ser excluída;
            esta passa a ser a protegida.</span>
        </form>"""
    return f"""
        <div class="card hg-nao-imprimir" style="padding:12px 16px; margin-bottom:14px;">
            {form_nome}
            <div style="margin-top:10px;">{situacao}</div>
            {melhor}
        </div>"""



# ---------- pendências e sugestões (apresentação no estilo do Urânia) ----------

def _quando(dia: int, turno: str, blocos: list, horas: dict) -> str:
    nome = NOME_DIA[DIAS_SEMANA[dia]] + "-feira"
    bl = ", ".join(f"{b}º" + (f" ({horas[(turno, b)]})" if horas.get((turno, b)) else "") for b in blocos)
    return f'{nome} à {"manhã" if turno == "m" else "tarde"}' + (f" — {bl} bloco" + ("s" if len(blocos) > 1 else "") if blocos else "")


def _linha_clicavel(pid, dia, turno, texto_html: str) -> str:
    """Linha de sugestão: um clique abre a disponibilidade do professor (como no Urânia)."""
    if not pid:
        return f'<div class="hs-item">{texto_html}</div>'
    return (f'<div class="hs-item hs-clicavel" onclick="hsDisp({int(pid)}, {int(dia)}, \'{turno}\', this)" '
            f'title="Clique para abrir a disponibilidade deste professor e alterar">{texto_html} <span class="hs-editar">✏️</span></div>')


def _html_sugestoes(sugestoes: list, horas: dict, ao_vivo: bool = False) -> str:
    """Texto da caixa de sugestões. Cada pendência = aulas que só couberam num turno que o
    professor marcou como indisponível."""
    if not sugestoes:
        return '<p>Nenhuma pendência. 🎉</p>'
    partes = []
    for s in sugestoes:
        nome = _e(s["professor_nome"])
        motivo = "não respondeu a coleta" if s.get("sem_resposta") else "marcou como indisponível"
        linhas = [f'<div class="hs-titulo">ANÁLISE DA PENDÊNCIA {s.get("n", "")}</div>',
                  f'<div class="hs-pend">{_e(", ".join(s.get("aulas", [])))} · {nome} — só coube em {_e(_quando(s["dia"], s["turno"], s.get("blocos", []), horas))}.</div>',
                  '<div class="hs-nivel">Ajudará muitíssimo na eliminação da pendência se....</div>',
                  _linha_clicavel(s.get("professor_id"), s["dia"], s["turno"],
                                  f'• {nome} deixar disponível {_e(_quando(s["dia"], s["turno"], s.get("blocos", []), horas))} ({motivo})')]
        if s.get("muito"):
            linhas.append('<div class="hs-nivel">Ajudará muito na eliminação da pendência se....</div>')
            linhas += [_linha_clicavel(a.get("professor_id"), a["dia"], a["turno"],
                                       f'• {_e(a["professor_nome"])} deixar disponível {_e(_quando(a["dia"], a["turno"], a.get("blocos", []), horas))} '
                                       f'(marcou como indisponível)') for a in s["muito"]]
        if s.get("pouco"):
            linhas.append('<div class="hs-nivel">Ajudará um pouco na eliminação da pendência se....</div>')
            linhas += [_linha_clicavel(a.get("professor_id"), a["dia"], a["turno"],
                                       f'• {_e(a["professor_nome"])} deixar disponível {_e(_quando(a["dia"], a["turno"], a.get("blocos", []), horas))} '
                                       f'(marcou como indisponível)') for a in s["pouco"]]
        if not ao_vivo:
            linhas.append('<div class="hs-nivel">Se nenhuma sugestão acima for viável, verifique se é possível....</div>')
            if any(a.startswith("Educação Digital") for a in s.get("aulas", [])):
                linhas.append('<div class="hs-item">• Trocar o professor de Educação Digital deste turno, ou rever a disponibilidade dele</div>')
            else:
                for a in s.get("aulas", [])[:3]:
                    linhas.append(f'<div class="hs-item">• Atribuir {_e(a)} a outro professor em “Quem dá cada aula”</div>')
            linhas.append(f'<div class="hs-item">• Conferir as observações de {nome} na coleta (pode haver turno parcial combinado)</div>')
            if s.get("analisada") and not s.get("muito") and not s.get("pouco"):
                linhas.append('<div class="hs-obs">O gerador não encontrou outro turno que resolva esta pendência sem criar outras.</div>')
        partes.append('<div class="hs-bloco">' + "".join(linhas) + "</div>")
    return "".join(partes)


_CSS_SUGESTOES = """
<style>
.hs-painel { display:flex; flex-wrap:wrap; gap:28px; align-items:center; justify-content:center; padding:18px; }
.hs-cont { text-align:center; cursor:pointer; background:none; border:none; font-family:inherit; color:inherit; padding:4px 10px; border-radius:8px; }
.hs-cont:hover { background: var(--bg-subtle, #f1f5f9); }
.hs-cont b { display:block; font-size:13px; text-transform:uppercase; letter-spacing:.5px; color:var(--text-muted); }
.hs-cont span { font-family: ui-monospace, Menlo, Consolas, monospace; font-size:34px; font-weight:700; }
.hs-roda { width:56px; height:56px; border-radius:50%; position:relative; overflow:hidden; animation: hs-gira 1.6s linear infinite; }
.hs-roda i { position:absolute; width:50%; height:50%; }
.hs-roda i:nth-child(1) { left:0; top:0; background:#b5cf3c; } .hs-roda i:nth-child(2) { right:0; top:0; background:#4c9a48; }
.hs-roda i:nth-child(3) { left:0; bottom:0; background:#7cc24a; } .hs-roda i:nth-child(4) { right:0; bottom:0; background:#e5e7eb; }
.hs-roda.parada { animation:none; }
@keyframes hs-gira { to { transform: rotate(360deg); } }
dialog.hs-caixa { width:min(920px, 94vw); max-height:86vh; border:none; border-radius:10px; padding:0; box-shadow:0 20px 60px rgba(0,0,0,.35); }
dialog.hs-caixa::backdrop { background: rgba(15,23,42,.45); }
.hs-cab { background:#16a34a; color:white; padding:12px 18px; font-weight:700; font-size:15px; display:flex; justify-content:space-between; align-items:center; position:sticky; top:0; }
.hs-cab button { background:white; color:#166534; border:none; border-radius:6px; padding:4px 12px; font-weight:700; cursor:pointer; }
.hs-corpo { padding:14px 22px 20px; font-family: ui-monospace, Menlo, Consolas, monospace; font-size:13px; line-height:1.55; color:#0f172a; background:#fafafa; }
.hs-bloco { margin-bottom:18px; padding-bottom:12px; border-bottom:1px dashed #cbd5e1; }
.hs-titulo { display:inline-block; border:1px solid #64748b; padding:2px 14px; margin:6px 0 8px; font-weight:700; }
.hs-pend { margin-bottom:6px; } .hs-nivel { margin-top:8px; font-weight:700; } .hs-item { padding-left:12px; } .hs-obs { margin-top:6px; color:#64748b; }
.hs-clicavel { cursor:pointer; border-radius:4px; } .hs-clicavel:hover { background:#dcfce7; } .hs-editar { font-size:11px; opacity:.6; }
.hs-clicavel.hs-feito { color:#15803d; } .hs-clicavel.hs-feito::after { content:"  ✓ disponibilidade alterada"; font-weight:700; }
</style>
"""


def _botao_gerar_de_novo(versao_id: int, gerando: bool = False, classe: str = "btn btn-primary", estilo: str = "") -> str:
    """Botão que gera de novo com as mesmas escolhas (turno, versão conectada e tempo),
    lendo a disponibilidade como está agora. Durante a geração, para a atual antes."""
    texto = "⏹🔄 Parar e gerar de novo" if gerando else "🔄 Gerar horário de novo"
    dica = ("Para esta geração e começa outra com a disponibilidade atual" if gerando
            else "Gera outra versão com a disponibilidade atual (mesmo turno, mesma conexão e mesmo tempo)")
    return (f'<form method="post" action="/horarios/geracao/versao/{versao_id}/gerar-de-novo" style="display:inline; margin:0;">'
            f'<button type="submit" class="{classe}" style="{estilo}" title="{dica}">{texto}</button></form>')


def _volta_id(volta) -> int:
    """Número da versão de onde a gestão veio (parâmetro ?volta=N), ou 0."""
    v = str(volta or "").strip()
    return int(v) if v.isdigit() else 0


def _aviso_volta_versao(volta: int, ano: int = 0) -> str:
    """Faixa no topo de Atribuições/Viabilidade quando a gestão chegou pela tela de uma versão."""
    if not volta:
        return ""
    return (f'<div style="display:flex; gap:10px; align-items:center; flex-wrap:wrap; background:#eff6ff; border:1px solid #93c5fd; '
            f'color:#1e3a8a; padding:10px 14px; border-radius:8px; margin-bottom:14px; font-size:13px;">'
            f'<span>↩️ Você veio da <strong>versão #{volta}</strong> do horário. Faça as trocas, salve e volte para gerar de novo.</span>'
            f'<span style="flex:1;"></span>'
            f'<a href="/horarios/geracao/versao/{volta}" class="btn" style="margin:0;">↩️ Voltar à versão #{volta}</a></div>')


def _barra_ajustes_html(versao_id: int, ano: int) -> str:
    """Barra da tela da versão: ajustar disponibilidade, trocar professores e gerar de novo
    sem sair da tela (pedido do Felipe, 12/2026)."""
    return f"""
        <div class="card hg-nao-imprimir" style="padding:12px 16px; margin-bottom:14px; border:1px solid #93c5fd; background:#f8fbff;">
            <div style="font-weight:700; font-size:14px; margin-bottom:2px;">🛠️ Ajustar e gerar de novo</div>
            <div style="font-size:12px; color:var(--text-muted); margin-bottom:10px;">
                Mexa na disponibilidade (abre aqui mesmo, por cima do horário) ou troque quem dá cada aula; depois clique em
                <strong>Gerar horário de novo</strong> — o gerador lê tudo como estiver no momento.</div>
            <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
                <button type="button" class="btn" onclick="hsDisp(0, '', '')"
                    title="Abre o painel com a disponibilidade de todos os professores para editar">✏️ Disponibilidade dos professores</button>
                <a href="/horarios/configuracao/atribuicoes?ano={ano}&amp;volta={versao_id}" class="btn"
                    title="Trocar o professor de uma turma/componente (com botão para voltar a esta versão)">🔗 Quem dá cada aula</a>
                <a href="/horarios/configuracao/viabilidade?ano={ano}&amp;volta={versao_id}" class="btn"
                    title="Confere se a conta fecha com os ajustes feitos">🔎 Viabilidade</a>
                {_botao_gerar_de_novo(versao_id)}
            </div>
        </div>"""


_CSS_PAINEL_DISP = """
<style>
dialog.hs-disp { width:min(1240px, 97vw); max-height:92vh; overflow:auto; border:none; border-radius:10px; padding:0; box-shadow:0 20px 60px rgba(0,0,0,.4); }
dialog.hs-disp::backdrop { background: rgba(15,23,42,.35); }
.hs-rodape { position:sticky; bottom:0; background:var(--bg, #fff); border-top:1px solid var(--border, #e2e8f0); padding:10px 18px;
    display:flex; gap:10px; align-items:center; flex-wrap:wrap; }
.hs-rodape .hs-alterou { font-size:13px; color:#15803d; font-weight:600; display:none; }
.hp-lista { display:grid; grid-template-columns:repeat(auto-fill, minmax(300px, 1fr)); gap:10px; }
.hp-prof { border:1px solid var(--border, #e2e8f0); border-radius:8px; padding:8px 10px; background:var(--bg, #fff); }
.hp-prof.hp-foco { border:2px solid #f59e0b; box-shadow:0 0 0 3px #fde68a; grid-column:1 / -1; }
.hp-prof.hp-tem-pend { border-color:#fca5a5; }
.hp-prof.hp-salvo { background:#f0fdf4; }
.hp-cab { font-size:13px; margin-bottom:2px; }
.hp-info { font-size:11px; color:var(--text-muted); }
.hp-obs { font-size:11px; color:#475569; background:#f8fafc; border-radius:4px; padding:2px 6px; margin-top:2px; }
.hp-selo { font-size:11px; color:#b91c1c; font-weight:700; margin-left:4px; }
.hp-mudou-aviso { display:none; font-size:11px; color:#b45309; font-weight:700; margin-left:6px; }
.hp-prof.hp-mudou .hp-mudou-aviso { display:inline; }
.hp-acoes { display:flex; gap:8px; align-items:center; margin-top:2px; }
.hp-msg { font-size:12px; }
.hp-filtros { display:flex; gap:12px; align-items:center; flex-wrap:wrap; margin:6px 0 10px; font-size:13px; }
.hp-filtros input[type=search] { max-width:260px; margin:0; }
.hp-filtros label { display:inline-flex; gap:6px; align-items:center; margin:0; font-weight:400; }
.hp-filtros input[type=checkbox] { width:auto; margin:0; }
.hp-legenda { display:flex; gap:12px; flex-wrap:wrap; font-size:11px; color:var(--text-muted); margin-bottom:4px; }
.hp-legenda i { display:inline-block; width:12px; height:10px; border-radius:2px; vertical-align:-1px; margin-right:3px; }
.hp-dica { font-size:13px; margin-bottom:6px; }
.hp-prof .hd-mini .hd-bl { width:40px; height:22px; font-size:10px; font-weight:700; }
.hp-prof.hp-foco .hd-mini .hd-bl { width:56px; height:26px; font-size:11px; }
/* o CSS geral do sistema estica tabelas e pinta a linha sob o mouse — no quadro da janela não */
dialog.hs-disp table.hd-grade { width:auto !important; border-collapse:separate !important; display:table !important; white-space:normal !important; }
dialog.hs-disp .hd-grade th, dialog.hs-disp .hd-grade td { border-bottom:none !important; padding:0 2px; background:transparent; text-transform:none; letter-spacing:0; }
dialog.hs-disp .hd-grade tr:hover td { background:transparent; }
dialog.hs-disp .hd-grade tr:hover td.hd-bl.v1, dialog.hs-disp .hd-grade td.hd-bl.v1 { background:#16a34a !important; }
dialog.hs-disp .hd-grade tr:hover td.hd-bl.v2, dialog.hs-disp .hd-grade td.hd-bl.v2 { background:#7c3aed !important; }
</style>
"""


def _caixa_sugestoes_html(titulo: str, conteudo_html: str, ano: int = 0, versao_id: int = 0, gerando: bool = False) -> str:
    rodape_caixa = (f'<div class="hs-rodape">{_botao_gerar_de_novo(versao_id, gerando)}'
                    f'<span style="font-size:12px; color:var(--text-muted);">Clique numa linha com ✏️ para abrir o painel de disponibilidade dos professores.</span></div>'
                    if versao_id else "")
    return f"""
    {_CSS_PAINEL_DISP}
    <dialog id="hs-caixa" class="hs-caixa">
        <div class="hs-cab"><span>{_e(titulo)}</span><button type="button" onclick="document.getElementById('hs-caixa').close()">Fechar ✕</button></div>
        <div class="hs-corpo" id="hs-corpo">{conteudo_html}</div>
        {rodape_caixa}
    </dialog>
    <dialog id="hs-disp" class="hs-disp">
        <div class="hs-cab"><span>Disponibilidade dos professores — {ano}</span><button type="button" onclick="document.getElementById('hs-disp').close()">Fechar ✕</button></div>
        <div id="hs-disp-corpo" style="padding:12px 18px;">Carregando…</div>
        <div class="hs-rodape">{_botao_gerar_de_novo(versao_id, gerando) if versao_id else ""}
            <span class="hs-alterou" id="hs-alterou">✅ Disponibilidade alterada — gere de novo para o gerador usar o novo cenário.</span></div>
    </dialog>
    <script>
    var hsLinhaAtual = null, hsFoco = null;
    function hsDisp(pid, dia, turno, linha) {{
      hsLinhaAtual = linha || null; hsFoco = pid;
      var d = document.getElementById('hs-disp'), corpo = document.getElementById('hs-disp-corpo');
      corpo.innerHTML = 'Carregando o painel de todos os professores…';
      if (d.showModal) d.showModal(); else d.setAttribute('open', '');
      fetch('/horarios/disponibilidade/quadro-geral?ano={ano}&versao={versao_id}&foco=' + pid + '&dia=' + dia + '&turno=' + turno, {{credentials: 'same-origin'}})
        .then(function (r) {{ return r.text(); }}).then(function (h) {{ corpo.innerHTML = h; hsLigaPainel(corpo); corpo.scrollTop = 0; }});
    }}
    function hpSalvar(f) {{
      var card = f.closest('.hp-prof'), msg = f.querySelector('.hp-msg');
      msg.textContent = 'Salvando…';
      return fetch(f.action, {{method: 'POST', body: new FormData(f), credentials: 'same-origin'}})
        .then(function (r) {{ return r.json(); }}).then(function (j) {{
          msg.innerHTML = j.ok ? '✅ ' + j.mensagem : '❌ ' + j.mensagem;
          if (j.ok) {{
            card.classList.remove('hp-mudou'); card.classList.add('hp-salvo');
            document.getElementById('hs-alterou').style.display = 'inline';
            if (hsLinhaAtual && String(card.dataset.pid) === String(hsFoco)) hsLinhaAtual.classList.add('hs-feito');
          }}
        }}).catch(function () {{ msg.textContent = '❌ Não consegui salvar. Tente de novo.'; }});
    }}
    function hsLigaPainel(corpo) {{
      corpo.querySelectorAll('form.hp-form').forEach(function (f) {{
        f.addEventListener('submit', function (ev) {{ ev.preventDefault(); hpSalvar(f); }});
        f.addEventListener('change', function () {{ f.closest('.hp-prof').classList.add('hp-mudou'); }});
      }});
    }}
    function hpFiltra(el) {{
      var corpo = el.closest('#hs-disp-corpo') || document;
      var termo = (corpo.querySelector('.hp-busca') || {{value: ''}}).value.normalize('NFD').replace(/[\\u0300-\\u036f]/g, '').toLowerCase().trim();
      var soPend = (corpo.querySelector('.hp-so-pend') || {{}}).checked;
      corpo.querySelectorAll('.hp-prof').forEach(function (c) {{
        var ok = (!termo || c.dataset.nome.indexOf(termo) >= 0) && (!soPend || c.dataset.pend === '1' || c.classList.contains('hp-foco'));
        c.style.display = ok ? '' : 'none';
      }});
    }}
    function hpSalvarTodos(btn) {{
      var corpo = btn.closest('#hs-disp-corpo');
      corpo.querySelectorAll('.hp-prof.hp-mudou form.hp-form').forEach(function (f) {{ hpSalvar(f); }});
    }}
    </script>"""


@router.get("/horarios/geracao/versao/{versao_id}/status")
def geracao_status(request: Request, versao_id: int):
    """Números ao vivo para a tela de progresso (consultado a cada 2 segundos)."""
    from fastapi.responses import JSONResponse
    prof, negado = _exige_gestao(request)
    if negado:
        return JSONResponse({"erro": "acesso"}, status_code=403)
    conn = _db()
    v = conn.execute("SELECT status, ano_letivo, limite_segundos FROM horario_versoes WHERE id = ?", (versao_id,)).fetchone()
    horas = _horas_blocos(conn, v["ano_letivo"]) if v else {}
    conn.close()
    if not v:
        return JSONResponse({"status": "inexistente"})
    info = dict(_GERACOES.get(versao_id, {}))
    lista = info.get("pendencias_lista") or []
    sugest = [dict(x, n=i, muito=[], pouco=[]) for i, x in enumerate(lista, start=1)]
    return JSONResponse({
        "status": v["status"], "etapa": info.get("etapa", ""),
        "decorrido": int(_time.time() - info.get("inicio", _time.time())), "limite": info.get("limite", v["limite_segundos"] or 0),
        "flexivel": bool(info.get("flexivel")), "pendencias": info.get("pendencias"), "sugestoes": info.get("sugestoes"),
        "parando": bool(info.get("parar")),
        "html": _html_sugestoes(sugest, horas, ao_vivo=True) if sugest else "",
    })




# ---------- janela de disponibilidade (clique numa sugestão) ----------

def _coleta_para_ano(conn, ano: int):
    """Coleta do ano; se não existir (ex.: ano de teste montado à mão), cria uma já encerrada."""
    c = _coleta_do_ano(conn, ano)
    if not c:
        hoje = _hoje().isoformat()
        conn.execute("INSERT OR IGNORE INTO horario_coletas (ano_letivo, data_inicio, data_fim, encerrada) VALUES (?, ?, ?, 1)", (ano, hoje, hoje))
        conn.commit()
        c = _coleta_do_ano(conn, ano)
    return c


def _pendencias_da_versao(conn, versao_id) -> dict:
    """{professor_id: {(dia, turno, bloco), ...}} das aulas fora da disponibilidade numa versão
    (pronta: lista salva; gerando: a lista ao vivo)."""
    if not str(versao_id).isdigit():
        return {}
    vid = int(versao_id)
    lista = (_GERACOES.get(vid) or {}).get("pendencias_lista")
    if lista is None:
        v = conn.execute("SELECT fora FROM horario_versoes WHERE id = ?", (vid,)).fetchone()
        lista = _json.loads(v["fora"] or "[]") if v else []
    saida = {}
    for f in lista:
        for b in (f.get("blocos") or (1, 2, 3)):
            saida.setdefault(f["professor_id"], set()).add((DIAS_SEMANA[f["dia"]], f["turno"], b))
    return saida


def _cartao_professor_html(alvo, resp, ano: int, horas: dict, rotulos: dict, pendentes: set,
                           destaque: set, foco: bool, orig: Optional[dict] = None) -> str:
    """Um professor no painel de disponibilidade: quadro de blocos editável (com as turmas da
    versão escritas dentro dos blocos) e botão de salvar."""
    pid = alvo["id"]
    dupla = bool(resp and resp["dupla_interesse"])
    if resp:
        n_mat, n_dup = _contar_blocos(resp)
        marcou = f", marcou {n_dup}" if resp["blocos"] else " (resposta antiga, por turno)"
        info = (f'{_e(resp["disciplina"])} · {n_mat} bl. matrícula' + (f' · <span style="color:#7c3aed;">dupla: pediu {resp["dupla_tempos"] // 2} bl.{marcou}</span>' if dupla else ""))
        obs = (resp["observacoes"] or "").strip()
        obs_html = (f'<div class="hp-obs" title="{_e(obs)}">📝 {_e(obs[:140])}{"…" if len(obs) > 140 else ""}</div>' if obs else "")
    else:
        info = '<span style="color:#b45309;">sem resposta na coleta — ao salvar, a gestão cadastra</span>'
        obs_html = ""
    if orig and _difere_da_original(resp, orig):
        info += (' · <span style="color:#b45309;" title="A resposta que o professor enviou está guardada; '
                 'restaure pelo Painel de disponibilidade.">✏️ ajustada pela gestão (original guardada)</span>')
    n_pend = len(pendentes)
    selo = f'<span class="hp-selo">⚠️ {n_pend} pendência{"s" if n_pend != 1 else ""}</span>' if n_pend else ""
    grade = _grade_blocos_html(_blocos_de(resp) if resp else {}, horas, editavel=True, dupla=dupla, compacta=True,
                               destaque=destaque, rotulos=rotulos, pendentes=pendentes)
    classes = "hp-prof" + (" hp-foco" if foco else "") + (" hp-tem-pend" if n_pend else "")
    return f"""
    <div class="{classes}" id="hp-{pid}" data-nome="{_e(_norm(alvo["nome"]))}" data-pend="{1 if n_pend else 0}" data-pid="{pid}">
      <form class="hp-form" method="post" action="/horarios/disponibilidade/quadro/{pid}?ano={ano}">
        <div class="hp-cab"><strong>{_e(alvo["nome"])}</strong> {selo}<span class="hp-mudou-aviso">● não salvo</span>
            <div class="hp-info">{info}</div>{obs_html}</div>
        {grade}
        <div class="hp-acoes"><button type="submit" class="btn btn-primary" style="padding:3px 10px; font-size:12px;">💾 Salvar</button>
            <span class="hp-msg"></span></div>
      </form>
    </div>"""


def _painel_disponibilidade_html(conn, ano: int, versao: str, foco: Optional[int], dia: str, turno: str,
                                 so_foco: bool = False) -> str:
    """Painel com a disponibilidade de TODOS os professores que têm aula no ano (o da sugestão
    aparece primeiro, destacado). Mudar outro professor às vezes resolve a pendência."""
    coleta = _coleta_do_ano(conn, ano)
    resp_por, orig_por = {}, {}
    if coleta:
        resp_por = {r["professor_id"]: r for r in conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ?", (coleta["id"],)).fetchall()}
        orig_por = _originais(conn, coleta["id"])
    ids = set(_atribuicoes(conn, ano).values()) | {p for p in _ed_professores(conn, ano).values() if p}
    if foco:
        ids.add(foco)
    if so_foco:
        ids = {foco} if foco else set()
    ids.discard(None)
    if not ids:
        return '<p>Nenhum professor com aula atribuída neste ano.</p>'
    profs = conn.execute(f"SELECT id, nome FROM professores WHERE id IN ({','.join('?' * len(ids))})", list(ids)).fetchall()
    horas = _horas_blocos(conn, ano)
    # turmas de cada professor na versão (e na versão do outro turno conectada)
    rotulos = {}
    if str(versao).isdigit():
        vv = conn.execute("SELECT base_versao_id FROM horario_versoes WHERE id = ?", (int(versao),)).fetchone()
        vids = [int(versao)] + ([vv["base_versao_id"]] if vv and vv["base_versao_id"] else [])
        for a in conn.execute(f"SELECT professor_id, turno, dia, bloco, turma_nome FROM horario_aulas WHERE versao_id IN ({','.join('?' * len(vids))})", vids).fetchall():
            rotulos.setdefault(a["professor_id"], {})[(DIAS_SEMANA[a["dia"]], a["turno"], a["bloco"])] = a["turma_nome"] or ""
    pend = _pendencias_da_versao(conn, versao)
    sug = (DIAS_SEMANA[int(dia)], turno) if str(dia).isdigit() and int(dia) < len(DIAS_SEMANA) and turno in ("m", "t") else None
    ordem = sorted(profs, key=lambda p: (0 if p["id"] == foco else (1 if pend.get(p["id"]) else 2), _norm(p["nome"])))
    cartoes = ""
    for p in ordem:
        pid = p["id"]
        destaque = set()
        if pid == foco and sug:
            destaque = {(sug[0], sug[1], b) for b in (1, 2, 3)}
            blocos_sug = {c for c in pend.get(pid, set()) if c[0] == sug[0] and c[1] == sug[1]}
            destaque = blocos_sug or destaque
        cartoes += _cartao_professor_html(p, resp_por.get(pid), ano, horas, rotulos.get(pid, {}), pend.get(pid, set()), destaque, pid == foco,
                                          orig=orig_por.get(pid))
    n_pend_prof = sum(1 for p in profs if pend.get(p["id"]))
    dica_foco = ""
    if foco and sug:
        nome_foco = next((p["nome"] for p in profs if p["id"] == foco), "")
        dica_foco = (f'<div class="hp-dica">Sugestão: <strong>{_e(nome_foco)}</strong> — {_e(NOME_DIA[sug[0]])}-feira à {"manhã" if sug[1] == "m" else "tarde"} '
                     f'(contorno <span style="color:#d97706; font-weight:700;">laranja</span>).</div>')
    filtros = "" if so_foco else f"""
        <div class="hp-filtros">
            <input type="search" class="hp-busca" placeholder="🔎 Procurar professor…" oninput="hpFiltra(this)">
            <label><input type="checkbox" class="hp-so-pend" onchange="hpFiltra(this)"> Só quem tem pendência ({n_pend_prof})</label>
            <button type="button" class="btn" style="padding:3px 10px; font-size:12px;" onclick="hpSalvarTodos(this)">💾 Salvar todos os alterados</button>
        </div>"""
    return f"""
        {dica_foco}
        <div class="hp-legenda">
            <span><i style="background:#16a34a;"></i>matrícula</span><span><i style="background:#7c3aed;"></i>dupla regência</span>
            <span><i style="border:2px solid #cbd5e1;"></i>indisponível</span>
            <span><i style="box-shadow:inset 0 0 0 3px #ef4444;"></i>aula fora da disponibilidade (pendência)</span>
            <span>Número no bloco = turma em que ele(a) tem aula nesta versão. Clique no bloco para mudar.</span>
        </div>
        {filtros}
        <div class="hp-lista">{cartoes}</div>
        <p style="font-size:11px; color:var(--text-muted); margin:10px 0 0;">As mudanças valem para a coleta de {ano} (fica registrado que foi a gestão).
        A resposta original de cada professor continua guardada e pode ser restaurada no Painel de disponibilidade.
        Depois de ajustar, clique em <strong>Gerar horário de novo</strong> para o gerador usar a nova disponibilidade.</p>"""


@router.get("/horarios/disponibilidade/quadro-geral", response_class=HTMLResponse)
def quadro_disponibilidade_geral(request: Request, ano: str = "", versao: str = "", foco: str = "", dia: str = "", turno: str = ""):
    """Pedaço de tela (aberto na janela das sugestões): disponibilidade de todos os professores."""
    prof, negado = _exige_gestao(request)
    if negado:
        return HTMLResponse("<p>Acesso restrito à gestão.</p>", status_code=403)
    conn = _db()
    ano_i = _ano_config(conn, ano)
    html = _painel_disponibilidade_html(conn, ano_i, versao, int(foco) if str(foco).isdigit() else None, dia, turno)
    conn.close()
    return HTMLResponse(html)


@router.get("/horarios/disponibilidade/quadro/{professor_id}", response_class=HTMLResponse)
def quadro_disponibilidade(request: Request, professor_id: int, ano: str = "", versao: str = "", dia: str = "", turno: str = ""):
    """Pedaço de tela com um professor só (o painel geral usa o mesmo cartão)."""
    prof, negado = _exige_gestao(request)
    if negado:
        return HTMLResponse("<p>Acesso restrito à gestão.</p>", status_code=403)
    conn = _db()
    ano_i = _ano_config(conn, ano)
    if not conn.execute("SELECT 1 FROM professores WHERE id = ?", (professor_id,)).fetchone():
        conn.close()
        return HTMLResponse("<p>Professor não encontrado.</p>")
    html = _painel_disponibilidade_html(conn, ano_i, versao, professor_id, dia, turno, so_foco=True)
    conn.close()
    return HTMLResponse(html)


@router.post("/horarios/disponibilidade/quadro/{professor_id}")
async def quadro_disponibilidade_salvar(request: Request, professor_id: int, ano: str = ""):
    from fastapi.responses import JSONResponse
    prof, negado = _exige_gestao(request)
    if negado:
        return JSONResponse({"ok": False, "mensagem": "Acesso restrito à gestão."}, status_code=403)
    form = await request.form()
    conn = _db()
    ano_i = _ano_config(conn, ano)
    if not conn.execute("SELECT 1 FROM professores WHERE id = ?", (professor_id,)).fetchone():
        conn.close()
        return JSONResponse({"ok": False, "mensagem": "Professor não encontrado."})
    coleta = _coleta_para_ano(conn, ano_i)
    resp = conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ? AND professor_id = ?", (coleta["id"], professor_id)).fetchone()
    if any(str(k).startswith("b_") for k in form.keys()):
        estado = {}
        for (d, k, b) in CELULAS:
            v = str(form.get(f"b_{d}_{k}{b}") or "0")
            estado[(d, k, b)] = int(v) if v in ("0", "1", "2") else 0
    else:   # formato antigo (por turno): o turno marcado vira os 3 blocos de matrícula
        estado = {(d, k, b): (1 if form.get(f"{d}_{k}") else 0) for (d, k, b) in CELULAS}
    if not (resp and resp["dupla_interesse"]):
        estado = {c: (1 if v == 2 else v) for c, v in estado.items()}
    n = sum(1 for v in estado.values() if v)
    if not n:
        conn.close()
        return JSONResponse({"ok": False, "mensagem": "Marque pelo menos um bloco."})
    if resp:
        dados = dict(resp)
    else:
        # sem resposta: cria com o básico (disciplina pela primeira aula atribuída, se houver)
        area = conn.execute("""SELECT c.area_coleta FROM horario_atribuicoes a JOIN horario_componentes c ON c.id = a.componente_id
                               JOIN horario_turmas t ON t.id = a.turma_id WHERE a.professor_id = ? AND t.ano_letivo = ? LIMIT 1""",
                            (professor_id, ano_i)).fetchone()
        dados = {"situacao": "Matrícula", "disciplina": (area["area_coleta"] if area else "") or "", "dupla_interesse": 0, "dupla_tempos": 0,
                 "observacoes": "Disponibilidade cadastrada pela gestão no gerador de horário."}
    dados["blocos"] = _codigo_blocos(estado)
    _salvar(conn, coleta["id"], professor_id, dados, atualizado_por=prof["id"])
    conn.commit()
    conn.close()
    return JSONResponse({"ok": True, "n": n, "mensagem": f"Salvo ({n} bloco{'s' if n != 1 else ''})."})


# ---------- tela: ver uma versão ----------

_CSS_GRADE = """
<style>
.hg-grade { border-collapse: collapse; width: 100%; font-size: 11px; table-layout: fixed; }
.hg-grade th { background: var(--bg-subtle, #f1f5f9); padding: 4px; font-size: 11px; }
.hg-grade td { border: 1px solid var(--border, #e2e8f0); padding: 4px 5px; vertical-align: top; height: 34px; }
.hg-grade td.hg-hora { width: 52px; font-weight: 600; color: var(--text-muted); text-align: center; vertical-align: middle; }
.hg-comp { font-weight: 700; font-size: 11.5px; line-height: 1.2; }
.hg-prof { color: var(--text-muted); font-size: 10.5px; }
.hg-ed { color: #0f766e; font-size: 10px; font-weight: 600; }
.hg-fora { background: #fef2f2 !important; outline: 2px solid #ef4444; outline-offset: -2px; }
.hg-base { opacity: .45; background: repeating-linear-gradient(45deg, transparent 0 6px, rgba(100,116,139,.08) 6px 12px); }
.hg-so-imprimir { display: none; }
.hg-cartoes { display: grid; grid-template-columns: repeat(auto-fill, minmax(420px, 1fr)); gap: 14px; }
.hg-cartao { border: 1px solid var(--border, #e2e8f0); border-radius: 8px; padding: 10px; break-inside: avoid; background: var(--bg, #fff); }
.hg-cartao h3 { margin: 0 0 6px; font-size: 14px; display:flex; flex-wrap:wrap; align-items:center; gap:6px; }
.hg-edita { margin-left:auto; font-size:12px; font-weight:600; padding:3px 9px; border-radius:6px; cursor:pointer;
    border:1px solid #93c5fd; background:#eff6ff; color:#1d4ed8; font-family:inherit; }
.hg-edita:hover { background:#dbeafe; }
@media print {
  .sidebar, .mobile-topbar, .hg-nao-imprimir, .page-actions { display: none !important; }
  .hg-so-imprimir { display: block !important; }
  .page-header { display: none !important; }
  .main { padding: 0 !important; }
  .hg-cartoes { grid-template-columns: 1fr 1fr; gap: 8px; }
  .hg-cartao { page-break-inside: avoid; }
}
@media (max-width: 560px) { .hg-cartoes { grid-template-columns: 1fr; } }
</style>
"""


def _horas_blocos(conn, ano: int) -> dict:
    return {(r["turno"], r["bloco"]): (r["inicio"] or "") for r in conn.execute("SELECT * FROM horario_blocos WHERE ano_letivo = ?", (ano,)).fetchall()}


def _curto(nome: str) -> str:
    partes = (nome or "").split()
    return f"{partes[0]} {partes[-1]}" if len(partes) > 2 else (nome or "")


def _conjunto_fora(fora: list) -> set:
    """{(professor, dia, turno, bloco)} das aulas fora da disponibilidade. Versões antigas
    (sem a lista de blocos) marcam o turno inteiro."""
    saida = set()
    for f in fora:
        for b in (f.get("blocos") or (1, 2, 3)):
            saida.add((f["professor_id"], f["dia"], f["turno"], b))
    return saida


def _render_corpo_horario(aulas, ed_info: dict, ed_anos: dict, fora_set: set, horas: dict, turmas_db: dict,
                          ver: str, base_aulas=(), editar: bool = False) -> str:
    """Grades por turma, por professor ou do Laboratório. Usada pela versão e pelo horário final.
    editar=True (tela da versão): cada professor ganha o botão ✏️ que abre a disponibilidade dele."""
    ano_da_turma = {}
    for a in list(aulas) + list(base_aulas):
        t = turmas_db.get(a["turma_id"])
        ano_da_turma[a["turma_id"]] = t["ano_escolaridade"] if t else (int(str(a["turma_nome"])[0]) if str(a["turma_nome"])[:1].isdigit() else 0)

    def tem_ed(a):
        return ano_da_turma.get(a["turma_id"]) in ed_anos.get(a["componente_id"], set())

    pares_txt = " · ".join(
        f'{NOME_TURNO[k]}: semana 1 {"+".join(str(a) + "º" for a in info["pares"][0])}, semana 2 {"+".join(str(a) + "º" for a in info["pares"][1])}'
        for k, info in sorted(ed_info.items()))

    def grade(celulas, turno):
        """celulas[(dia, bloco)] = html. Grade 3 blocos × 5 dias."""
        cab = "".join(f"<th>{NOME_DIA[d][:3]}</th>" for d in DIAS_SEMANA)
        linhas = ""
        for b in range(1, BLOCOS_POR_TURNO + 1):
            tds = "".join(celulas.get((di, b), '<td></td>') for di in range(len(DIAS_SEMANA)))
            linhas += f'<tr><td class="hg-hora">{_e(horas.get((turno, b), "")) or str(b) + "º"}</td>{tds}</tr>'
        return f'<table class="hg-grade"><tr><th style="width:52px;"></th>{cab}</tr>{linhas}</table>'

    corpo = ""
    if ver == "professores":
        por_prof = {}
        for a in aulas:
            por_prof.setdefault((a["professor_nome"], a["professor_id"]), []).append(a)
        # Turno conectado (versão base): mostra esmaecido, para ver o "dia inteiro" do professor.
        ids_aqui = {pid for _, pid in por_prof}
        for a in base_aulas:
            if a["professor_id"] in ids_aqui:
                por_prof.setdefault((a["professor_nome"], a["professor_id"]), []).append(dict(a, _base=True))
        ed_por_prof = {}   # professor de ED: em cada bloco, até 2 turmas (uma por semana da quinzena)
        for k, info in ed_info.items():
            if info.get("professor_id"):
                chave_p = (info["professor_nome"], info["professor_id"])
                por_prof.setdefault(chave_p, [])
                for a in aulas:
                    if a["turno"] == k and tem_ed(a):
                        semana = 1 if ano_da_turma.get(a["turma_id"]) in info["pares"][0] else 2
                        ed_por_prof.setdefault(chave_p, {}).setdefault((k, a["dia"], a["bloco"]), []).append((semana, a["turma_nome"]))
        cartoes = ""
        for (nome, pid), lista in sorted(por_prof.items(), key=lambda x: (x[0][0] or "").lower()):
            eds = ed_por_prof.get((nome, pid), {})
            turnos = sorted({a["turno"] for a in lista} | {k for k, _, _ in eds}, key=lambda k: 0 if k == "m" else 1)
            grades = ""
            for k in turnos:
                cel = {}
                for a in [a for a in lista if a["turno"] == k]:
                    if dict(a).get("_base"):
                        classe = ' class="hg-base" title="Turno já gerado (versão conectada)"'
                    else:
                        classe = ' class="hg-fora"' if (pid, a["dia"], k, a["bloco"]) in fora_set else ""
                    cel[(a["dia"], a["bloco"])] = f'<td{classe}><div class="hg-comp">{_e(a["turma_nome"])}</div><div class="hg-prof">{_e(a["componente_nome"])}</div></td>'
                for (kk, d, b), turmas_ed in eds.items():
                    if kk != k:
                        continue
                    classe = ' class="hg-fora"' if (pid, d, k, b) in fora_set else ""
                    txt = "<br>".join(f"S{sem}: {_e(tn)}" for sem, tn in sorted(turmas_ed))
                    cel[(d, b)] = f'<td{classe}><div class="hg-comp">💻 {txt}</div></td>'
                grades += f'<div style="font-size:11px; font-weight:700; margin:6px 0 2px;">{NOME_TURNO[k]}</div>' + grade(cel, k)
            n_blocos = len({(a["turno"], a["dia"], a["bloco"]) for a in lista} | set(eds.keys()))
            inteiros = _indicador_dia_inteiro([dict(a) for a in lista])
            n_blocos = f"{n_blocos} blocos"
            if inteiros["profs_dois_turnos"]:
                n_blocos += f' · dia inteiro em {inteiros["dias_inteiros"]} de {inteiros["dias_inteiros_possiveis"]} possível(is)'
            botao = (f'<button type="button" class="hg-nao-imprimir hg-edita" onclick="hsDisp({int(pid)}, \'\', \'\')" '
                     f'title="Abrir a disponibilidade de {_e(nome)} para ajustar">✏️ Disponibilidade</button>'
                     if editar and pid else "")
            cartoes += f'<div class="hg-cartao"><h3>{_e(nome)} <span style="font-weight:400; font-size:12px; color:var(--text-muted);">· {n_blocos}</span>{botao}</h3>{grades}</div>'
        corpo = f'<div class="hg-cartoes">{cartoes}</div>'
    elif ver == "laboratorio":
        blocos_lab = ""
        for k, info in sorted(ed_info.items(), key=lambda x: 0 if x[0] == "m" else 1):
            for semana, par in ((1, info["pares"][0]), (2, info["pares"][1])):
                cel = {}
                for a in aulas:
                    if a["turno"] == k and tem_ed(a) and ano_da_turma.get(a["turma_id"]) in par:
                        cel[(a["dia"], a["bloco"])] = f'<td><div class="hg-comp">{_e(a["turma_nome"])}</div><div class="hg-prof">{_e(a["componente_nome"])}</div></td>'
                titulo = f'{NOME_TURNO[k]} — semana {semana}: {" e ".join(str(a) + "º" for a in par)} ano'
                blocos_lab += (f'<div class="hg-cartao"><h3>{titulo}</h3><div style="font-size:11px; color:var(--text-muted); margin-bottom:4px;">'
                               f'Professor(a): {_e(info.get("professor_nome") or "—")} · {len(cel)} blocos</div>{grade(cel, k)}</div>')
        corpo = (f'<p style="font-size:12px; color:var(--text-muted);" class="hg-nao-imprimir">O Laboratório recebe uma turma por bloco. A cada semana, um par de anos. '
                 f'Divisão escolhida pelo gerador — {_e(pares_txt) or "sem Educação Digital"}.</p><div class="hg-cartoes">{blocos_lab}</div>')
    else:
        por_turma = {}
        for a in aulas:
            por_turma.setdefault((a["turno"], a["turma_nome"]), []).append(a)
        cartoes = ""
        for (k, nome), lista in sorted(por_turma.items(), key=lambda x: (0 if x[0][0] == "m" else 1, x[0][1])):
            cel = {}
            for a in lista:
                classe = ' class="hg-fora"' if (a["professor_id"], a["dia"], k, a["bloco"]) in fora_set else ""
                ed_txt = '<div class="hg-ed">💻 + Educação Digital</div>' if tem_ed(a) else ""
                cel[(a["dia"], a["bloco"])] = (f'<td{classe}><div class="hg-comp">{_e(a["componente_nome"])}</div>'
                                               f'<div class="hg-prof">{_e(_curto(a["professor_nome"]))}</div>{ed_txt}</td>')
            cartoes += f'<div class="hg-cartao"><h3>Turma {_e(nome)} <span style="font-weight:400; font-size:12px; color:var(--text-muted);">· {NOME_TURNO[k]}</span></h3>{grade(cel, k)}</div>'
        corpo = f'<div class="hg-cartoes">{cartoes}</div>'

    return corpo


@router.get("/horarios/geracao/versao/{versao_id}", response_class=HTMLResponse)
def geracao_versao(request: Request, versao_id: int, ver: str = "turmas", msg: str = "", ant: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    v = conn.execute("SELECT * FROM horario_versoes WHERE id = ?", (versao_id,)).fetchone()
    if not v:
        conn.close()
        return RedirectResponse("/horarios/geracao", status_code=303)
    ano_i = v["ano_letivo"]

    if v["status"] == "gerando":
        conn.close()
        conteudo = _cabecalho_config(f"⏳ Gerando o horário (versão #{versao_id})", "Pode sair desta página: a geração continua e a versão aparece na lista quando terminar.",
                                     "geracao", ano_i) + _CSS_FORM + _CSS_SUGESTOES + f"""
            <div class="card" style="padding:18px; text-align:center;">
                <div class="hs-painel">
                    <button type="button" class="hs-cont" onclick="hsAbrir()" title="Clique para ver as pendências">
                        <b>Pendências</b><span id="hs-pend">--</span></button>
                    <div class="hs-roda" id="hs-roda"><i></i><i></i><i></i><i></i></div>
                    <button type="button" class="hs-cont" onclick="hsAbrir()" title="Clique para ver as sugestões">
                        <b>Sugestões</b><span id="hs-sug">--</span></button>
                </div>
                <div id="hs-etapa" style="font-size:14px; margin:4px 0 10px;">Preparando…</div>
                <div style="height:10px; background:var(--bg-subtle,#e2e8f0); border-radius:6px; overflow:hidden; max-width:520px; margin:0 auto;">
                    <div id="hs-barra" style="height:100%; width:0%; background:#16a34a; transition:width 1s;"></div></div>
                <div id="hs-tempo" style="font-size:12px; color:var(--text-muted); margin-top:6px;"></div>
                <div style="display:flex; gap:10px; justify-content:center; flex-wrap:wrap; margin-top:12px;">
                    <button type="button" class="btn" onclick="hsAbrir()">🔍 Ver pendências e sugestões</button>
                    <button type="button" class="btn" id="hs-parar" onclick="hsParar()" style="border-color:#b91c1c; color:#b91c1c;"
                        title="Interrompe a busca e salva o melhor horário encontrado até agora">⏹ Parar</button>
                </div>
                <div style="font-size:12px; color:var(--text-muted); margin-top:8px;">O gerador para sozinho quando o horário deixa de melhorar (economiza processamento).</div>
            </div>
            {_caixa_sugestoes_html(f"Sugestões para pendências — Horário {ano_i} — versão #{versao_id}", '<p>Ainda não há pendências: o gerador está procurando um horário que respeite toda a disponibilidade.</p>', ano_i, versao_id, gerando=True)}
            <script>
            function hsAbrir() {{ var d = document.getElementById('hs-caixa'); if (d.showModal) d.showModal(); else d.setAttribute('open', ''); }}
            function hsParar() {{
              var b = document.getElementById('hs-parar'); b.disabled = true; b.textContent = '⏳ Parando…';
              fetch('/horarios/geracao/versao/{versao_id}/parar', {{method: 'POST', credentials: 'same-origin'}})
                .then(function (r) {{ return r.json(); }}).then(function (j) {{ document.getElementById('hs-etapa').textContent = j.mensagem; }});
            }}
            function hsPad(n) {{ return (n === null || n === undefined) ? '--' : String(n).padStart(2, '0'); }}
            function hsAtualiza() {{
              fetch('/horarios/geracao/versao/{versao_id}/status', {{credentials: 'same-origin'}}).then(function (r) {{ return r.json(); }}).then(function (j) {{
                if (j.status !== 'gerando') {{ location.reload(); return; }}
                if (j.parando) {{ var b = document.getElementById('hs-parar'); b.disabled = true; b.textContent = '⏳ Parando…'; document.getElementById('hs-roda').classList.add('parada'); }}
                document.getElementById('hs-etapa').textContent = j.etapa || 'Gerando…';
                document.getElementById('hs-pend').textContent = j.flexivel ? hsPad(j.pendencias) : '00';
                document.getElementById('hs-sug').textContent = j.flexivel ? hsPad(j.sugestoes) : '00';
                var pct = Math.min(99, Math.round(100 * j.decorrido / Math.max(1, j.limite)));
                document.getElementById('hs-barra').style.width = pct + '%';
                document.getElementById('hs-tempo').textContent = j.decorrido + 's de até ' + j.limite + 's nesta etapa';
                if (j.html) document.getElementById('hs-corpo').innerHTML = j.html;
              }}).catch(function () {{}}).finally(function () {{ setTimeout(hsAtualiza, 2000); }});
            }}
            hsAtualiza();
            </script>"""
        return _pagina(request, "Gerando horário", conteudo, "horarios-geracao")

    if v["status"] == "erro":
        cartao_nome = _cartao_nome_protecao_html(conn, v)
        conn.close()
        interrompida = (v["mensagem"] or "").startswith(("Interrompida", "Cancelada"))
        conteudo = _cabecalho_config(f"{'⏹' if interrompida else '❌'} Versão {_e(_rotulo_versao(v))}", "", "geracao", ano_i) + \
            _msg_box("Nome da versão salvo." if msg == "renomeada" else "") + cartao_nome + \
            _msg_box(_e(v["mensagem"] or "Erro."), erro=not interrompida) + \
            _msg_box("✅ Atribuições salvas. Clique em <strong>Gerar horário de novo</strong> para o gerador usar as trocas." if msg == "atrib" else "") + \
            _CSS_FORM + _CSS_SUGESTOES + _barra_ajustes_html(versao_id, ano_i) + \
            f'<div style="display:flex; gap:10px; flex-wrap:wrap;"><a href="/horarios/geracao?ano={ano_i}" class="btn">← Voltar às versões</a></div>' + \
            _caixa_sugestoes_html(f"Horário {ano_i} — versão #{versao_id}", "", ano_i, versao_id)
        return _pagina(request, "Versão do horário", conteudo, "horarios-geracao")

    aulas = conn.execute("SELECT * FROM horario_aulas WHERE versao_id = ? ORDER BY turma_nome, dia, bloco", (versao_id,)).fetchall()
    base_id = v["base_versao_id"] if "base_versao_id" in v.keys() else None
    turno_v = (v["turno"] if "turno" in v.keys() else None) or "mt"
    base_aulas = conn.execute("SELECT * FROM horario_aulas WHERE versao_id = ? AND turno NOT IN (%s)" % ",".join("?" * len(turno_v)),
                              (base_id, *list(turno_v))).fetchall() if base_id else []
    horas = _horas_blocos(conn, ano_i)
    turmas_db = {t["id"]: t for t in _turmas(conn, ano_i)}
    cartao_nome = _cartao_nome_protecao_html(conn, v)
    conn.close()
    ind = _json.loads(v["indicadores"] or "{}")
    ant_id = int(ant) if str(ant).isdigit() else 0
    msgs_v = {
        "renomeada": ("🏷️ Nome da versão salvo.", False),
        "protegida": ("🔒 Versão protegida: ela não pode ser excluída até você marcar uma versão mais nova como melhor.", False),
        "desprotegida": ("🔓 Proteção retirada.", False),
        "restaurada": ("↩️ Pronto: esta versão voltou a ficar protegida.", False),
        "melhor_erro": ("Não foi possível marcar: escolha uma versão anterior que esteja protegida.", True),
        "melhor": (f"🏆 Esta versão agora é a protegida. A versão #{ant_id} foi liberada (ficou como “substituída”)."
                   + (f' <form method="post" action="/horarios/geracao/versao/{ant_id}/excluir" style="display:inline; margin-left:8px;" '
                      f'onsubmit="return confirm(\'Excluir a versão #{ant_id}? Não dá para desfazer.\');">'
                      f'<button type="submit" class="btn" style="padding:2px 10px; font-size:12px; color:var(--red);">🗑️ Excluir a #{ant_id} agora</button></form>'
                      if ant_id else ""), False),
    }
    msg_v = _msg_box(*msgs_v[msg]) if msg in msgs_v else ""
    ed_info = _json.loads(v["pares_ed"] or "{}")
    fora = _json.loads(v["fora"] or "[]")
    ed_anos = {int(k): set(vv) for k, vv in _json.loads(v["ed_anos"] or "{}").items()}
    fora_set = _conjunto_fora(fora)
    ano_da_turma = {}
    for a in aulas:
        t = turmas_db.get(a["turma_id"])
        ano_da_turma[a["turma_id"]] = t["ano_escolaridade"] if t else int(str(a["turma_nome"])[0]) if str(a["turma_nome"])[:1].isdigit() else 0

    def tem_ed(a):
        return ano_da_turma.get(a["turma_id"]) in ed_anos.get(a["componente_id"], set())

    # ---- topo: indicadores ----
    def card(valor, rotulo, cor="inherit"):
        return (f'<div class="card" style="padding:10px 14px; flex:1 1 150px;"><div style="font-size:24px; font-weight:800; color:{cor};">{valor}</div>'
                f'<div style="font-size:12px; color:var(--text-muted);">{rotulo}</div></div>')
    n_fora = ind.get("fora_disponibilidade", 0)
    cards = (card("✅" if (v["modo"] == "estrito" or not n_fora) else n_fora, "dentro da disponibilidade" if (v["modo"] == "estrito" or not n_fora) else "turnos fora da disponibilidade",
                  "#16a34a" if (v["modo"] == "estrito" or not n_fora) else "#b91c1c")
             + card(ind.get("janelas", 0), "janelas de professor")
             + card(ind.get("turnos_usados", 0), "turnos de presença (somando todos os professores)"))
    if ind.get("profs_dois_turnos"):
        cards += card(f'{ind.get("dias_inteiros", 0)}<span style="font-size:14px; color:var(--text-muted);"> de {ind.get("dias_inteiros_possiveis", 0)}</span>',
                      f'dias inteiros (manhã + tarde no mesmo dia) dos {ind["profs_dois_turnos"]} professores que trabalham nos dois turnos')
    pares_txt = " · ".join(
        f'{NOME_TURNO[k]}: semana 1 {"+".join(str(a) + "º" for a in info["pares"][0])}, semana 2 {"+".join(str(a) + "º" for a in info["pares"][1])}'
        for k, info in sorted(ed_info.items()))
    bloco_fora = ""
    sugestoes = _json.loads(v["sugestoes"] or "[]") if "sugestoes" in v.keys() else []
    if v["modo"] == "importado":
        itens_fora = "".join(f'<li>{_e(f["professor_nome"])} — {_e(_quando(f["dia"], f["turno"], [], horas))}</li>'
                             for f in sorted(fora, key=lambda f: (f["professor_nome"], f["dia"])))
        bloco_fora = (f'<div class="hd-avisos" style="display:block; margin-bottom:14px;">📥 <strong>Horário importado do Urânia</strong> — serve para comparar com as versões do gerador. '
                      + (f'Comparado com o formulário, {len(fora)} turno(s) têm aula fora do que o professor marcou (provavelmente combinados depois):'
                         f'<ul style="margin:6px 0 0 18px; padding:0; columns:2;">{itens_fora}</ul>' if fora else "Todas as aulas estão dentro da disponibilidade do formulário.")
                      + '</div>')
    elif fora:
        n_pend = ind.get("pendencias", len(fora))
        n_sug = ind.get("sugestoes", len(sugestoes))
        bloco_fora = _CSS_SUGESTOES + f"""
            <div class="card" style="padding:6px 16px 14px; margin-bottom:14px; border:2px solid #fcd34d;">
                <div class="hs-painel" style="padding:10px;">
                    <button type="button" class="hs-cont" onclick="hsAbrir()"><b>Pendências</b><span>{n_pend:02d}</span></button>
                    <div class="hs-roda parada"><i></i><i></i><i></i><i></i></div>
                    <button type="button" class="hs-cont" onclick="hsAbrir()"><b>Sugestões</b><span>{n_sug:02d}</span></button>
                </div>
                <div style="font-size:13px; text-align:center;">
                    <strong>⚠️ Não existe horário dentro da disponibilidade informada.</strong> Este é o horário com o menor número de pendências
                    (aulas em blocos que o professor marcou como indisponíveis) — elas aparecem com contorno vermelho.<br>
                    {f'<div style="margin-top:6px; color:#b45309;">⏹ {_e(v["mensagem"])}</div>' if (v["mensagem"] or "").startswith("Interrompida") else ""}
                    <div style="display:flex; gap:10px; justify-content:center; flex-wrap:wrap; margin-top:10px;">
                        <button type="button" class="btn btn-primary" onclick="hsAbrir()">🔍 Ver pendências e sugestões</button>
                        {_botao_gerar_de_novo(versao_id, classe="btn")}
                    </div>
                    <span style="font-size:12px; color:var(--text-muted); display:block; margin-top:6px;">Clique numa sugestão para abrir o painel de
                    disponibilidade de todos os professores, ajuste e clique em <strong>Gerar horário de novo</strong>.</span>
                </div>
            </div>
            {_caixa_sugestoes_html(f"Sugestões para pendências — Horário {ano_i} — versão #{versao_id}", _html_sugestoes(sugestoes, horas) if sugestoes else
               "".join(f'<div class="hs-item">• {_e(f["professor_nome"])} deixar disponível {_e(_quando(f["dia"], f["turno"], [], horas))}</div>' for f in fora), ano_i, versao_id)}
            <script>function hsAbrir() {{ var d = document.getElementById('hs-caixa'); if (d.showModal) d.showModal(); else d.setAttribute('open', ''); }}</script>"""

    else:
        # 0 pendências e 0 sugestões: horário concluído (Felipe, 01/11/2026)
        obs_fim = _e(v["mensagem"]) if v["mensagem"] else "Todas as aulas estão dentro da disponibilidade informada pelos professores."
        bloco_fora = _CSS_SUGESTOES + f"""
            <div class="card" style="padding:6px 16px 14px; margin-bottom:14px; border:2px solid #16a34a;">
                <div class="hs-painel" style="padding:10px;">
                    <div class="hs-cont"><b>Pendências</b><span>00</span></div>
                    <div class="hs-roda parada"><i></i><i></i><i></i><i></i></div>
                    <div class="hs-cont"><b>Sugestões</b><span>00</span></div>
                </div>
                <div style="text-align:center;">
                    <div style="font-size:20px; font-weight:800; color:#15803d;">✅ Horário concluído!</div>
                    <div style="font-size:13px; color:var(--text-muted); margin-top:4px;">{obs_fim}</div>
                    <div style="margin-top:10px;">{_botao_gerar_de_novo(versao_id, classe="btn")}</div>
                </div>
            </div>
            {_caixa_sugestoes_html(f"Horário {ano_i} — versão #{versao_id}", "", ano_i, versao_id)}"""

    abas = "".join(
        f'<a href="/horarios/geracao/versao/{versao_id}?ver={k}" class="btn" style="margin:0 6px 6px 0; {"background:#0f766e; color:white; border-color:#0f766e;" if ver == k else ""}">{r}</a>'
        for k, r in (("turmas", "👥 Por turma"), ("professores", "👩‍🏫 Por professor"), ("laboratorio", "💻 Laboratório")))

    pode_ajustar = v["modo"] != "importado"
    corpo = _render_corpo_horario(aulas, ed_info, ed_anos, fora_set, horas, turmas_db, ver, base_aulas, editar=pode_ajustar)
    if pode_ajustar:
        bloco_fora = (_msg_box("✅ Atribuições salvas. Clique em <strong>Gerar horário de novo</strong> para o gerador usar as trocas." if msg == "atrib" else "")
                      + bloco_fora + _barra_ajustes_html(versao_id, ano_i))

    if ind.get("sem_resposta"):
        bloco_fora += (f'<div class="hd-avisos" style="display:block; margin-bottom:14px;">ℹ️ Sem resposta na coleta (considerados disponíveis em todos os turnos): '
                       f'<strong>{_e(", ".join(ind["sem_resposta"]))}</strong>. Confira o horário deles antes de usar.</div>')
    modo_txt = {"estrito": "respeitando toda a disponibilidade", "importado": "importado do Urânia"}.get(v["modo"], "modo diagnóstico (disponibilidade flexível)")
    conteudo = (_CSS_FORM + _CSS_GRADE + f"""
        <div class="page-header">
            <h1>🗓️ Horário {ano_i} — versão #{versao_id}{f' <span style="color:#0f766e;">“{_e(_nome_versao(v))}”</span>' if _nome_versao(v) else ""} <span style="font-size:16px; color:var(--text-muted); font-weight:500;">· {ROTULO_TURNO_VERSAO.get(turno_v)}{f" (conectada à #{base_id})" if base_id else ""}</span></h1>
            <p class="subtitle">Gerado em {_ts_br(v["criada_em"])} em {v["tempo"] or "?"}s, {modo_txt}. Educação Digital — {_e(pares_txt) or "—"}.</p>
        </div>
        <div class="hg-nao-imprimir">
            {msg_v}
            {cartao_nome}
            <div style="display:flex; flex-wrap:wrap; gap:10px; margin-bottom:14px;">{cards}</div>
            {bloco_fora}
            <div style="display:flex; flex-wrap:wrap; align-items:center; margin-bottom:10px;">{abas}
                <span style="flex:1;"></span>
                <a href="/horarios/geracao/versao/{versao_id}/exportar" class="btn" style="margin:0 6px 6px 0;">📥 Excel</a>
                <button type="button" class="btn" style="margin:0 6px 6px 0;" onclick="window.print()">🖨️ Imprimir</button>
                <a href="/horarios/geracao?ano={ano_i}" class="btn" style="margin:0 0 6px 0;">← Versões</a>
            </div>
        </div>
        {corpo}""")
    return _pagina(request, f"Horário {ano_i} — versão {_rotulo_versao(v)}", conteudo, "horarios-geracao")


@router.get("/horarios/geracao/versao/{versao_id}/exportar")
def geracao_exportar(request: Request, versao_id: int):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    conn = _db()
    v = conn.execute("SELECT * FROM horario_versoes WHERE id = ? AND status = 'pronta'", (versao_id,)).fetchone()
    if not v:
        conn.close()
        return RedirectResponse("/horarios/geracao", status_code=303)
    aulas = conn.execute("SELECT * FROM horario_aulas WHERE versao_id = ?", (versao_id,)).fetchall()
    horas = _horas_blocos(conn, v["ano_letivo"])
    conn.close()
    return _excel_horario(aulas, horas, f'horario_{v["ano_letivo"]}_versao_{versao_id}.xlsx')


def _excel_horario(aulas, horas: dict, nome_arquivo: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    wb = Workbook()
    negrito = Font(bold=True, color="FFFFFF")
    fundo = PatternFill("solid", fgColor="0F766E")
    fina = Side(style="thin", color="CBD5E1")
    borda = Border(left=fina, right=fina, top=fina, bottom=fina)
    quebra = Alignment(wrap_text=True, vertical="top")

    def aba_grade(titulo, grupos, texto_celula):
        ws = wb.create_sheet(titulo)
        linha = 1
        for (k, nome), lista in grupos:
            ws.cell(linha, 1, f"{nome} — {NOME_TURNO[k]}").font = Font(bold=True, size=12)
            linha += 1
            ws.cell(linha, 1, "")
            for i, d in enumerate(DIAS_SEMANA):
                c = ws.cell(linha, i + 2, NOME_DIA[d]); c.font, c.fill = negrito, fundo
            linha += 1
            for b in range(1, BLOCOS_POR_TURNO + 1):
                ws.cell(linha, 1, horas.get((k, b), "") or f"{b}º bloco").font = Font(bold=True)
                for i in range(len(DIAS_SEMANA)):
                    txt = "\n".join(texto_celula(a) for a in lista if a["dia"] == i and a["bloco"] == b)
                    c = ws.cell(linha, i + 2, txt); c.alignment, c.border = quebra, borda
                ws.row_dimensions[linha].height = 32
                linha += 1
            linha += 1
        ws.column_dimensions["A"].width = 12
        for i in range(len(DIAS_SEMANA)):
            ws.column_dimensions[chr(66 + i)].width = 26

    por_turma = {}
    for a in aulas:
        por_turma.setdefault((a["turno"], a["turma_nome"]), []).append(a)
    aba_grade("Por turma", sorted(por_turma.items(), key=lambda x: (0 if x[0][0] == "m" else 1, x[0][1])),
              lambda a: f'{a["componente_nome"]} ({_curto(a["professor_nome"])})')
    por_prof = {}
    for a in aulas:
        por_prof.setdefault(a["professor_nome"], []).append(a)
    grupos_prof = []
    for nome, lista in sorted(por_prof.items(), key=lambda x: (x[0] or "").lower()):
        for k in ("m", "t"):
            sub = [a for a in lista if a["turno"] == k]
            if sub:
                grupos_prof.append(((k, nome), sub))
    aba_grade("Por professor", grupos_prof, lambda a: f'{a["turma_nome"]} — {a["componente_nome"]}')
    ws = wb.create_sheet("Lista")
    ws.append(["Turma", "Turno", "Dia", "Bloco", "Componente", "Professor"])
    for a in sorted(aulas, key=lambda a: (a["turma_nome"], a["dia"], a["bloco"])):
        ws.append([a["turma_nome"], NOME_TURNO[a["turno"]], NOME_DIA[DIAS_SEMANA[a["dia"]]], a["bloco"], a["componente_nome"], a["professor_nome"]])
    for c in ws[1]:
        c.font, c.fill = negrito, fundo
    del wb["Sheet"]
    saida = BytesIO()
    wb.save(saida)
    saida.seek(0)
    return StreamingResponse(saida, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f'attachment; filename="{nome_arquivo}"'})




# ---------- horário final: uma versão para a manhã + uma para a tarde ----------

def _dados_final(conn, ano: int) -> dict:
    """Junta as aulas da manhã e da tarde escolhidas no horário final."""
    f = conn.execute("SELECT * FROM horario_final WHERE ano_letivo = ?", (ano,)).fetchone()
    vm = conn.execute("SELECT * FROM horario_versoes WHERE id = ? AND status = 'pronta'", (f["versao_m"],)).fetchone() if f and f["versao_m"] else None
    vt = conn.execute("SELECT * FROM horario_versoes WHERE id = ? AND status = 'pronta'", (f["versao_t"],)).fetchone() if f and f["versao_t"] else None
    aulas, ed_info, ed_anos, fora = [], {}, {}, []
    for v, k in ((vm, "m"), (vt, "t")):
        if not v:
            continue
        aulas += _aulas_da_versao(conn, v["id"], k)
        info = _json.loads(v["pares_ed"] or "{}")
        if k in info:
            ed_info[k] = info[k]
        for cid, anos in _json.loads(v["ed_anos"] or "{}").items():
            ed_anos.setdefault(int(cid), set()).update(anos)
        fora += [x for x in _json.loads(v["fora"] or "[]") if x.get("turno") == k]
    return {"vm": vm, "vt": vt, "aulas": aulas, "ed_info": ed_info, "ed_anos": ed_anos, "fora": fora}


@router.get("/horarios/final", response_class=HTMLResponse)
def horario_final(request: Request, ano: str = "", ver: str = "turmas", msg: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    _garantir_config(conn, ano_i)
    df = _dados_final(conn, ano_i)
    horas = _horas_blocos(conn, ano_i)
    turmas_db = {t["id"]: t for t in _turmas(conn, ano_i)}
    vers_m, vers_t = _versoes_com_turno(conn, ano_i, "m"), _versoes_com_turno(conn, ano_i, "t")
    conn.close()

    def opcoes(versoes, atual):
        ops = '<option value="">— escolha —</option>'
        for vv in versoes:
            ii = _json.loads(vv["indicadores"] or "{}")
            pend = "sem pendências" if vv["modo"] == "estrito" else f'{ii.get("pendencias", "?")} pendência(s)'
            con = f' · conectada à #{vv["base_versao_id"]}' if vv["base_versao_id"] else ""
            ops += (f'<option value="{vv["id"]}"{" selected" if atual == vv["id"] else ""}>{_e(_rotulo_versao(vv))} — '
                    f'{ROTULO_TURNO_VERSAO.get(vv["turno"] or "mt")} — {pend}{con}{" · 🔒" if _versao_protegida(vv) else ""}</option>')
        return ops
    form = f"""
        <form method="post" action="/horarios/final?ano={ano_i}" class="card hg-nao-imprimir" style="padding:14px 16px; margin-bottom:14px;
              display:flex; flex-wrap:wrap; gap:12px; align-items:flex-end;">
            <label style="margin:0;">☀️ Manhã<select name="versao_m" style="width:300px;">{opcoes(vers_m, df["vm"]["id"] if df["vm"] else None)}</select></label>
            <label style="margin:0;">🌇 Tarde<select name="versao_t" style="width:300px;">{opcoes(vers_t, df["vt"]["id"] if df["vt"] else None)}</select></label>
            <button type="submit" class="btn btn-primary">💾 Definir horário final</button>
        </form>"""
    cab = _cabecalho_config("📋 Horário final", "A versão da manhã e a versão da tarde que valem para o ano. É este horário que será impresso e, na próxima etapa, publicado para os professores.",
                            "final", ano_i, _msg_box("Horário final atualizado." if msg == "ok" else ""))
    if not df["aulas"]:
        conteudo = _CSS_FORM + _CSS_GRADE + cab + form + '<div class="empty">Escolha as versões da manhã e da tarde acima (gere-as em “Gerar horário”).</div>'
        return _pagina(request, "Horário final", conteudo, "horarios-final")

    ind = _indicador_dia_inteiro(df["aulas"])
    n_pend = sum(1 for _ in df["fora"])
    def card(valor, rotulo, cor="inherit"):
        return (f'<div class="card" style="padding:10px 14px; flex:1 1 150px;"><div style="font-size:24px; font-weight:800; color:{cor};">{valor}</div>'
                f'<div style="font-size:12px; color:var(--text-muted);">{rotulo}</div></div>')
    cards = (card("☀️ #" + str(df["vm"]["id"]) if df["vm"] else "—", "versão da manhã")
             + card("🌇 #" + str(df["vt"]["id"]) if df["vt"] else "—", "versão da tarde")
             + card(n_pend if n_pend else "✅", "turnos fora da disponibilidade" if n_pend else "dentro da disponibilidade", "#b91c1c" if n_pend else "#16a34a"))
    if ind["profs_dois_turnos"]:
        cards += card(f'{ind["dias_inteiros"]}<span style="font-size:14px; color:var(--text-muted);"> de {ind["dias_inteiros_possiveis"]}</span>',
                      f'dias inteiros dos {ind["profs_dois_turnos"]} professores que trabalham nos dois turnos')
    aviso_con = ""
    if df["vm"] and df["vt"] and df["vt"]["base_versao_id"] != df["vm"]["id"] and df["vm"]["base_versao_id"] != df["vt"]["id"] and df["vm"]["id"] != df["vt"]["id"]:
        aviso_con = ('<div class="hd-avisos" style="display:block; margin-bottom:14px;">ℹ️ A tarde escolhida não foi gerada conectada a esta manhã — '
                     'os dias de quem trabalha nos dois turnos podem não coincidir. Para conectar, gere a tarde escolhendo esta manhã em “Gerar horário”.</div>')
    fora_set = _conjunto_fora(df["fora"])
    abas = "".join(
        f'<a href="/horarios/final?ano={ano_i}&ver={k}" class="btn" style="margin:0 6px 6px 0; {"background:#0f766e; color:white; border-color:#0f766e;" if ver == k else ""}">{r}</a>'
        for k, r in (("turmas", "👥 Por turma"), ("professores", "👩‍🏫 Por professor"), ("laboratorio", "💻 Laboratório")))
    corpo = _render_corpo_horario(df["aulas"], df["ed_info"], df["ed_anos"], fora_set, horas, turmas_db, ver)
    conteudo = (_CSS_FORM + _CSS_GRADE + cab + form + f"""
        <div class="hg-nao-imprimir">
            <div style="display:flex; flex-wrap:wrap; gap:10px; margin-bottom:14px;">{cards}</div>
            {aviso_con}
            <div style="display:flex; flex-wrap:wrap; align-items:center; margin-bottom:10px;">{abas}
                <span style="flex:1;"></span>
                <a href="/horarios/final/exportar?ano={ano_i}" class="btn" style="margin:0 6px 6px 0;">📥 Excel</a>
                <button type="button" class="btn" style="margin:0 6px 6px 0;" onclick="window.print()">🖨️ Imprimir</button>
            </div>
        </div>
        <h2 class="hg-so-imprimir" style="margin:0 0 8px;">Horário {ano_i}</h2>
        {corpo}""")
    return _pagina(request, f"Horário final {ano_i}", conteudo, "horarios-final")


@router.post("/horarios/final")
async def horario_final_salvar(request: Request, ano: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    conn = _db()
    ano_i = _ano_config(conn, ano)

    def valida(campo, turno):
        v = str(form.get(campo) or "")
        if not v.isdigit():
            return None
        r = conn.execute("""SELECT id FROM horario_versoes WHERE id = ? AND ano_letivo = ? AND status = 'pronta'
                            AND COALESCE(turno, 'mt') IN (?, 'mt')""", (int(v), ano_i, turno)).fetchone()
        return r["id"] if r else None
    vm, vt = valida("versao_m", "m"), valida("versao_t", "t")
    conn.execute("""INSERT INTO horario_final (ano_letivo, versao_m, versao_t) VALUES (?, ?, ?)
                    ON CONFLICT(ano_letivo) DO UPDATE SET versao_m = excluded.versao_m, versao_t = excluded.versao_t,
                    atualizado_em = CURRENT_TIMESTAMP""", (ano_i, vm, vt))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/horarios/final?ano={ano_i}&msg=ok", status_code=303)


@router.get("/horarios/final/exportar")
def horario_final_exportar(request: Request, ano: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    ano_i = _ano_config(conn, ano)
    df = _dados_final(conn, ano_i)
    horas = _horas_blocos(conn, ano_i)
    conn.close()
    if not df["aulas"]:
        return RedirectResponse(f"/horarios/final?ano={ano_i}", status_code=303)
    return _excel_horario(df["aulas"], horas, f"horario_final_{ano_i}.xlsx")



# ==========================================
#  IMPORTAÇÃO DE ENSAIO (01/11/2026)
# ==========================================
# Carrega um ano antigo (ex.: 2025) para testar o gerador com dados reais, direto no sistema:
#   1) respostas do Google Forms (planilha exportada);
#   2) horário do Urânia exportado para Excel ("Cópia de Horário - Alunos - Manhã/Tarde"),
#      que diz quais turmas existem, de que turno são e quem dá cada aula.
# Tudo fica no ano letivo escolhido (separado do ano da coleta atual). Professores que não
# têm conta no sistema viram "usuários de ensaio" BLOQUEADOS (não fazem login) e somem
# quando o ensaio é apagado.

import os as _os
import uuid as _uuid
import unicodedata as _unicodedata

PASTA_IMPORTACAO = "tmp_importacoes_horario"

# Nomes de componentes como aparecem no Urânia → nome no sistema.
ALIAS_COMPONENTES = {
    "lingua portuguesa": "Língua Portuguesa", "portugues": "Língua Portuguesa",
    "producao textual": "Produção de Texto", "producao de texto": "Produção de Texto",
    "matematica": "Álgebra", "algebra": "Álgebra", "geometria": "Geometria",
    "historia": "História", "geografia": "Geografia", "ciencias": "Ciências",
    "educacao fisica": "Educação Física", "ed. fisica": "Educação Física", "ingles": "Inglês", "arte": "Arte",
}


def _norm(texto) -> str:
    t = _unicodedata.normalize("NFD", str(texto or "").strip().lower())
    t = "".join(c for c in t if _unicodedata.category(c) != "Mn")
    return " ".join(t.split())


def _quase_igual(a: str, b: str) -> bool:
    """Iguais, ou diferem em uma letra (Willians/Wilians, Neiliane/Nelliane)."""
    if a == b:
        return True
    if abs(len(a) - len(b)) > 1 or min(len(a), len(b)) < 4:
        return False
    if len(a) == len(b):
        return sum(x != y for x, y in zip(a, b)) == 1
    curto, longo = (a, b) if len(a) < len(b) else (b, a)
    return any(longo[:i] + longo[i + 1:] == curto for i in range(len(longo)))


def _ler_respostas_forms(conteudo: bytes) -> list:
    """Planilha de respostas do Forms → uma resposta por pessoa (a mais recente)."""
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(conteudo), data_only=True, read_only=True)
    ws = wb.worksheets[0]
    linhas = list(ws.iter_rows(values_only=True))
    if not linhas:
        return []
    cab = [_norm(c) for c in linhas[0]]

    def col(*trechos):
        for i, c in enumerate(cab):
            if all(t in c for t in trechos):
                return i
        return None
    i_nome, i_email, i_sit = col("nome"), col("e-mail"), col("situacao")
    i_disc, i_dupla, i_tempos = col("disciplina"), col("dupla regencia"), col("quantos tempos")
    i_m, i_t, i_obs, i_ts = col("[manha]"), col("[tarde]"), col("observa"), col("carimbo")
    if i_nome is None or (i_m is None and i_t is None):
        raise ValueError("Não reconheci a planilha do formulário (faltam as colunas Nome e Manhã/Tarde).")
    mapa_dia = {"segunda": "seg", "terca": "ter", "quarta": "qua", "quinta": "qui", "sexta": "sex"}
    por_pessoa = {}
    for r in linhas[1:]:
        nome = str(r[i_nome] or "").strip() if i_nome is not None else ""
        if not nome:
            continue
        email = str(r[i_email] or "").strip().lower() if i_email is not None else ""
        resp = {"nome": " ".join(nome.split()), "email": email,
                "situacao": str(r[i_sit] or "").strip() if i_sit is not None else "",
                "disciplina": str(r[i_disc] or "").strip() if i_disc is not None else "",
                "dupla": 1 if i_dupla is not None and _norm(r[i_dupla]) == "sim" else 0,
                "tempos": 0, "observacoes": str(r[i_obs] or "").strip() if i_obs is not None else "",
                "ts": str(r[i_ts] or "") if i_ts is not None else ""}
        try:
            resp["tempos"] = int(float(r[i_tempos] or 0)) if i_tempos is not None else 0
        except (TypeError, ValueError):
            resp["tempos"] = 0
        for c in CAMPOS_TURNO:
            resp[c] = 0
        for i_col, k in ((i_m, "m"), (i_t, "t")):
            if i_col is None:
                continue
            for parte in str(r[i_col] or "").split(","):
                d = mapa_dia.get(_norm(parte))
                if d:
                    resp[f"{d}_{k}"] = 1
        chave = email or _norm(nome)
        if chave not in por_pessoa or resp["ts"] >= por_pessoa[chave]["ts"]:
            resp["chave"] = chave
            por_pessoa[chave] = resp
    return sorted(por_pessoa.values(), key=lambda x: _norm(x["nome"]))


def _ler_horario_urania_xlsx(conteudo: bytes, turno: str, nomes_componentes: dict) -> tuple:
    """Excel 'Cópia de Horário - Alunos' (1ª aba): blocos 'Turma 601' com 3 horários × 5 dias;
    em cada horário, uma linha com o professor e a de baixo com o componente."""
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(conteudo), data_only=True)
    ws = wb.worksheets[0]
    linhas = list(ws.iter_rows(values_only=True))
    turmas, aulas, desconhecidos = [], [], set()
    turma, horarios_turma = None, []
    for idx, r in enumerate(linhas):
        a = r[0] if r else None
        if isinstance(a, str) and _norm(a).startswith("turma"):
            turma = a.split()[-1].strip()
            if turma not in [t["nome"] for t in turmas]:
                turmas.append({"nome": turma, "turno": turno,
                               "ano": int(turma[0]) if turma[:1] in "6789" else 0})
            horarios_turma = []
            continue
        if turma and a is not None and hasattr(a, "hour"):
            horarios_turma.append(a)
            bloco = len(horarios_turma)
            if bloco > BLOCOS_POR_TURNO:
                continue
            baixo = linhas[idx + 1] if idx + 1 < len(linhas) else ()
            for j in range(1, 6):
                prof = str(r[j]).strip() if j < len(r) and r[j] else ""
                comp_txt = str(baixo[j]).strip() if j < len(baixo) and baixo[j] else ""
                if not prof and not comp_txt:
                    continue
                nome_comp = ALIAS_COMPONENTES.get(_norm(comp_txt)) or nomes_componentes.get(_norm(comp_txt))
                if not nome_comp:
                    desconhecidos.add(comp_txt or "(vazio)")
                    continue
                aulas.append({"turma": turma, "turno": turno, "dia": j - 1, "bloco": bloco,
                              "prof": " ".join(prof.split()), "componente": nome_comp})
    return turmas, aulas, sorted(desconhecidos)


def _casar_curto_resposta(curto: str, areas: set, respostas: list) -> Optional[str]:
    toks = _norm(curto).split()
    if not toks:
        return None
    cands = []
    for r in respostas:
        tn = _norm(r["nome"]).split()
        if not tn or not _quase_igual(toks[0], tn[0]):
            continue
        if all(any(_quase_igual(t, x) or x.startswith(t) for x in tn[1:]) for t in toks[1:]):
            cands.append(r)
    if len(cands) > 1 and areas:
        por_area = [r for r in cands if r["disciplina"] in areas]
        cands = por_area or cands
    if len(cands) > 1:   # mesma pessoa respondendo com e-mails diferentes: fica com a mais completa
        nomes = {_norm(r["nome"]) for r in cands}
        if len(nomes) == 1:
            cands = [max(cands, key=lambda r: r["ts"])]
    return cands[0]["chave"] if len(cands) == 1 else None


def _casar_usuario(nome: str, email: str, usuarios: list) -> Optional[int]:
    if email:
        for u in usuarios:
            if (u["email"] or "").lower() == email:
                return u["id"]
    n = _norm(nome)
    iguais = [u for u in usuarios if _norm(u["nome"]) == n]
    if len(iguais) == 1:
        return iguais[0]["id"]
    partes = n.split()
    if len(partes) >= 2:
        pl = [u for u in usuarios if _norm(u["nome"]).split()[:1] == partes[:1] and _norm(u["nome"]).split()[-1:] == partes[-1:]]
        if len(pl) == 1:
            return pl[0]["id"]
    return None


def _usuarios_sistema(conn) -> list:
    return [dict(r) for r in conn.execute(
        "SELECT id, nome, email, COALESCE(status, 'ativo') AS status FROM professores ORDER BY nome COLLATE NOCASE").fetchall()]


@router.get("/horarios/importar", response_class=HTMLResponse)
def importar_inicio(request: Request, ano: str = "", msg: str = "", erro: str = ""):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    conn = _db()
    atual = _coleta_atual(conn)
    ano_atual = atual["ano_letivo"] if atual else None
    ano_sug = int(ano) if str(ano).isdigit() else ((ano_atual or _hoje().year + 1) - 2)
    anos_com_dados = sorted({r[0] for r in conn.execute(
        "SELECT ano_letivo FROM horario_turmas UNION SELECT ano_letivo FROM horario_coletas UNION SELECT ano_letivo FROM horario_versoes").fetchall()})
    conn.close()
    msgs = {"apagado": "Dados do ano de ensaio apagados.", "importado": "Ensaio importado com sucesso."}
    apagar = ""
    anos_apagaveis = [a for a in anos_com_dados if a != ano_atual]
    if anos_apagaveis:
        opts = "".join(f"<option>{a}</option>" for a in anos_apagaveis)
        apagar = f"""
        <details class="card" style="padding:14px 16px; margin-top:16px;">
            <summary style="cursor:pointer; font-weight:600; color:var(--red);">🗑️ Apagar um ano de ensaio</summary>
            <form method="post" action="/horarios/importar/apagar" style="margin-top:10px;"
                  onsubmit="return confirm('Apagar TODOS os dados do horário deste ano (coleta, turmas, atribuições, versões) e os usuários de ensaio criados para ele?');">
                <p style="font-size:13px; margin:0 0 8px;">Apaga coleta, turmas, atribuições, versões e horário final do ano escolhido, e os usuários de ensaio
                (bloqueados) criados na importação. Não mexe em nada fora do módulo de horários. O ano da coleta atual ({ano_atual or "—"}) não pode ser apagado por aqui.</p>
                <div style="display:flex; flex-wrap:wrap; gap:10px; align-items:flex-end;">
                    <label style="margin:0;">Ano<select name="ano" style="width:110px;">{opts}</select></label>
                    <label style="margin:0;">Para confirmar, digite APAGAR<input type="text" name="confirmacao" required style="width:160px;"></label>
                    <button type="submit" class="btn" style="color:var(--red); border-color:var(--red);">Apagar</button>
                </div>
            </form>
        </details>"""
    conteudo = _cabecalho_config("📥 Importar ensaio", "Carregue um ano antigo (disponibilidade do Forms + horário do Urânia em Excel) para testar o gerador com dados reais. "
                                 "Fica num ano letivo separado — a coleta atual não é afetada.", "importar", ano_sug,
                                 _msg_box(msgs.get(msg, "")) + _msg_box(_e(erro), erro=True)) + f"""
        <form method="post" action="/horarios/importar/previa" enctype="multipart/form-data" class="card" style="padding:16px;">
            <div style="display:flex; flex-wrap:wrap; gap:14px; align-items:flex-end;">
                <label style="margin:0;">Ano letivo do ensaio
                    <input type="number" name="ano" value="{ano_sug}" min="2000" max="2100" required style="width:120px;"></label>
            </div>
            <label style="margin-top:14px;">1. Respostas do formulário de disponibilidade (planilha .xlsx exportada do Google Forms)
                <input type="file" name="forms" accept=".xlsx" required></label>
            <label style="margin-top:10px;">2. Horário da MANHÃ exportado do Urânia (.xlsx — "Cópia de Horário - Alunos - Manhã")
                <input type="file" name="manha" accept=".xlsx"></label>
            <label style="margin-top:10px;">3. Horário da TARDE exportado do Urânia (.xlsx)
                <input type="file" name="tarde" accept=".xlsx"></label>
            <p style="font-size:12px; color:var(--text-muted); margin:10px 0 0;">Nada é gravado agora: o próximo passo mostra uma prévia para você conferir
            a correspondência dos nomes (o Urânia usa apelidos, o formulário usa o nome completo) antes de confirmar.</p>
            <div class="page-actions" style="margin-top:12px;"><button type="submit" class="btn btn-primary">Ler arquivos e ver prévia →</button></div>
        </form>
        {apagar}"""
    return _pagina(request, "Importar ensaio", conteudo, "horarios-config")


@router.post("/horarios/importar/previa", response_class=HTMLResponse)
async def importar_previa(request: Request):
    import json as _js
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    try:
        ano = int(form.get("ano") or 0)
    except ValueError:
        ano = 0
    conn = _db()
    atual = _coleta_atual(conn)
    if ano < 2000 or (atual and ano == atual["ano_letivo"]):
        conn.close()
        return RedirectResponse("/horarios/importar?erro=" + _url("Escolha um ano letivo de ensaio diferente do ano da coleta atual."), status_code=303)
    _garantir_config(conn, ano)
    comps = _componentes(conn, ano)
    nomes_comp = {_norm(c["nome"]): c["nome"] for c in comps}
    area_comp = {c["nome"]: c["area_coleta"] for c in comps}
    usuarios = _usuarios_sistema(conn)
    conn.close()

    async def ler(campo):
        f = form.get(campo)
        if f is None or not hasattr(f, "read"):
            return b""
        return await f.read()
    try:
        respostas = _ler_respostas_forms(await ler("forms"))
        turmas, aulas, desconhecidos = [], [], []
        for campo, k in (("manha", "m"), ("tarde", "t")):
            dados = await ler(campo)
            if dados:
                t, a, d = _ler_horario_urania_xlsx(dados, k, nomes_comp)
                turmas += t
                aulas += a
                desconhecidos += d
    except Exception as erro:
        return RedirectResponse("/horarios/importar?erro=" + _url(f"Não consegui ler os arquivos: {erro}"), status_code=303)
    if not respostas and not aulas:
        return RedirectResponse("/horarios/importar?erro=" + _url("Nenhum dado encontrado nos arquivos."), status_code=303)

    # Pessoas do horário (nome curto) → resposta do formulário → usuário do sistema
    por_curto = {}
    for a in aulas:
        if a["prof"]:
            por_curto.setdefault(a["prof"], []).append(a)
    resp_por_chave = {r["chave"]: r for r in respostas}
    pessoas = []
    usadas = set()
    for i, (curto, lista) in enumerate(sorted(por_curto.items(), key=lambda x: _norm(x[0])), start=1):
        areas = {area_comp.get(a["componente"]) for a in lista}
        chave = _casar_curto_resposta(curto, areas, respostas)
        resp = resp_por_chave.get(chave)
        usuario = _casar_usuario(resp["nome"] if resp else curto, resp["email"] if resp else "", usuarios) if (resp or len(curto.split()) > 1) else None
        if chave:
            usadas.add(chave)
        comps_txt = sorted({a["componente"] for a in lista})
        pessoas.append({"id": f"h{i}", "curto": curto, "resposta": chave, "usuario": usuario,
                        "n_aulas": len(lista), "componentes": comps_txt})
    for j, r in enumerate([r for r in respostas if r["chave"] not in usadas], start=1):
        pessoas.append({"id": f"f{j}", "curto": None, "resposta": r["chave"], "usuario": _casar_usuario(r["nome"], r["email"], usuarios),
                        "n_aulas": 0, "componentes": []})

    _os.makedirs(PASTA_IMPORTACAO, exist_ok=True)
    token = _uuid.uuid4().hex
    with open(_os.path.join(PASTA_IMPORTACAO, f"{token}.json"), "w", encoding="utf-8") as fh:
        _js.dump({"ano": ano, "respostas": respostas, "turmas": turmas, "aulas": aulas, "pessoas": pessoas}, fh, ensure_ascii=False)

    def opts_resp(atual_ch):
        o = '<option value="">— sem resposta no formulário —</option>'
        for r in respostas:
            o += f'<option value="{_e(r["chave"])}"{" selected" if r["chave"] == atual_ch else ""}>{_e(r["nome"])} ({_e(r["disciplina"])})</option>'
        return o

    def opts_user(atual_u, permite_ignorar):
        o = ('<option value="">— não importar —</option>' if permite_ignorar else "")
        o += f'<option value="novo"{" selected" if atual_u is None and not permite_ignorar else ""}>➕ criar usuário de ensaio (bloqueado)</option>'
        for u in usuarios:
            o += f'<option value="{u["id"]}"{" selected" if u["id"] == atual_u else ""}>{_e(u["nome"])} — {_e(u["email"])}</option>'
        return o

    linhas_h, linhas_f = "", ""
    n_sem_resp = n_novos = 0
    for p_ in pessoas:
        if p_["curto"]:
            alerta = "" if p_["resposta"] else ' style="background:#fffbeb;"'
            n_sem_resp += 0 if p_["resposta"] else 1
            n_novos += 1 if p_["usuario"] is None else 0
            linhas_h += f"""<tr{alerta} style="border-top:1px solid var(--border);">
                <td style="padding:6px 8px; font-weight:700;">{_e(p_["curto"])}</td>
                <td style="padding:6px 8px; font-size:12px;">{p_["n_aulas"]} aulas · {_e(", ".join(p_["componentes"]))}</td>
                <td style="padding:6px 8px;"><select name="resp_{p_["id"]}" style="font-size:12px; max-width:300px;">{opts_resp(p_["resposta"])}</select></td>
                <td style="padding:6px 8px;"><select name="user_{p_["id"]}" style="font-size:12px; max-width:300px;">{opts_user(p_["usuario"], False)}</select></td>
            </tr>"""
        else:
            r = resp_por_chave[p_["resposta"]]
            linhas_f += f"""<tr style="border-top:1px solid var(--border);">
                <td style="padding:6px 8px;">{_e(r["nome"])} <span style="color:var(--text-muted); font-size:11px;">({_e(r["disciplina"])})</span></td>
                <td style="padding:6px 8px;"><select name="user_{p_["id"]}" style="font-size:12px; max-width:320px;">{opts_user(p_["usuario"], True)}</select></td>
            </tr>"""
    n_m = sum(1 for t in turmas if t["turno"] == "m")
    aviso_desc = ""
    if desconhecidos:
        aviso_desc = (f'<div class="hd-avisos" style="display:block;">⚠️ Componentes não reconhecidos (essas aulas serão ignoradas): '
                      f'{_e(", ".join(sorted(set(desconhecidos))))}</div>')
    conteudo = _CSS_FORM + _cabecalho_config(f"📥 Prévia da importação — ano {ano}", "Confira a correspondência dos nomes e confirme. Nada foi gravado ainda.", "importar", ano) + f"""
        <div class="card" style="padding:14px 16px; margin-bottom:14px; font-size:14px;">
            <strong>{len(turmas)}</strong> turmas ({n_m} de manhã, {len(turmas) - n_m} à tarde) · <strong>{len(aulas)}</strong> aulas no horário ·
            <strong>{len(respostas)}</strong> respostas no formulário (uma por pessoa, a mais recente) ·
            <strong>{len(por_curto)}</strong> professores no horário, {n_sem_resp} sem resposta reconhecida · {n_novos} sem usuário no sistema
        </div>
        {aviso_desc}
        <form method="post" action="/horarios/importar/confirmar">
            <input type="hidden" name="token" value="{token}">
            <div class="card" style="padding:14px 16px; margin-bottom:14px;">
                <h2 style="margin:0 0 4px; font-size:15px;">Professores do horário</h2>
                <p style="margin:0 0 8px; font-size:12px; color:var(--text-muted);">O Urânia usa apelidos. Confira a resposta do formulário e o usuário do sistema de cada um.
                Linhas em amarelo: não achei a resposta — escolha na lista, ou deixe sem resposta (o gerador considera o professor disponível em tudo).
                Quem não tem usuário vira <strong>usuário de ensaio bloqueado</strong> (não faz login; é apagado junto com o ensaio).</p>
                <div style="overflow-x:auto;"><table style="width:100%; border-collapse:collapse; font-size:13px;">
                    <thead><tr style="background:var(--bg-subtle);"><th style="padding:6px 8px; text-align:left;">No horário</th><th style="padding:6px 8px; text-align:left;">Aulas</th>
                    <th style="padding:6px 8px; text-align:left;">Resposta no formulário</th><th style="padding:6px 8px; text-align:left;">Usuário no sistema</th></tr></thead>
                    <tbody>{linhas_h or '<tr><td colspan="4" style="padding:10px;">Nenhum horário enviado.</td></tr>'}</tbody></table></div>
            </div>
            <details class="card" style="padding:14px 16px; margin-bottom:14px;">
                <summary style="cursor:pointer; font-weight:600;">Responderam o formulário mas não aparecem no horário ({len(linhas_f) and linhas_f.count("<tr")})</summary>
                <p style="font-size:12px; color:var(--text-muted);">Só entram na coleta do ensaio se você escolher um usuário.</p>
                <table style="width:100%; border-collapse:collapse; font-size:13px;"><tbody>{linhas_f}</tbody></table>
            </details>
            <label style="display:flex; gap:8px; align-items:center; font-size:13px; margin-bottom:12px;">
                <input type="checkbox" name="importar_versao" value="1" checked style="width:auto;">
                Guardar também o horário do Urânia como uma versão — para comparar com o que o gerador fizer</label>
            <div class="page-actions"><button type="submit" class="btn btn-primary">✅ Confirmar importação</button>
                <a href="/horarios/importar" class="btn">Cancelar</a></div>
        </form>"""
    return _pagina(request, "Prévia da importação", conteudo, "horarios-config")


def _indicadores_de_aulas(aulas: list, disp: dict) -> tuple:
    """Indicadores de um horário pronto (ex.: o do Urânia), no mesmo padrão do gerador."""
    ocup = {}
    for a in aulas:
        if a.get("professor_id"):
            ocup.setdefault((a["professor_id"], a["turno"], a["dia"]), set()).add(a["bloco"])
    janelas = sum(1 for bs in ocup.values() if 1 in bs and 3 in bs and 2 not in bs)
    fora, n_pend = {}, 0
    for a in aulas:
        pid = a.get("professor_id")
        if pid in disp and (DIAS_SEMANA[a["dia"]], a["turno"], a["bloco"]) not in disp[pid]:
            fora.setdefault((pid, a["dia"], a["turno"]), set()).add(a["bloco"])
            n_pend += 1
    ind = {"janelas": janelas, "turnos_usados": len(ocup), "fora_disponibilidade": len(fora), "pendencias": n_pend, "sugestoes": 0,
           **_indicador_dia_inteiro(aulas)}
    return ind, [{"professor_id": p, "dia": d, "turno": k, "blocos": sorted(bs)} for (p, d, k), bs in fora.items()]


@router.post("/horarios/importar/confirmar")
async def importar_confirmar(request: Request):
    import json as _js
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    token = "".join(c for c in str(form.get("token") or "") if c in "0123456789abcdef")
    caminho = _os.path.join(PASTA_IMPORTACAO, f"{token}.json")
    if not token or not _os.path.exists(caminho):
        return RedirectResponse("/horarios/importar?erro=" + _url("A prévia expirou. Envie os arquivos de novo."), status_code=303)
    with open(caminho, encoding="utf-8") as fh:
        dados = _js.load(fh)
    ano = dados["ano"]
    resp_por_chave = {r["chave"]: r for r in dados["respostas"]}
    conn = _db()
    atual = _coleta_atual(conn)
    if atual and ano == atual["ano_letivo"]:
        conn.close()
        return RedirectResponse("/horarios/importar?erro=" + _url("Não é possível importar ensaio no ano da coleta atual."), status_code=303)
    validos = {r["id"] for r in conn.execute("SELECT id FROM professores").fetchall()}
    _garantir_config(conn, ano)

    # coleta do ensaio (já encerrada)
    datas = sorted(r["ts"][:10] for r in dados["respostas"] if r.get("ts"))
    conn.execute("INSERT OR IGNORE INTO horario_coletas (ano_letivo, data_inicio, data_fim, encerrada) VALUES (?, ?, ?, 1)",
                 (ano, datas[0] if datas else f"{ano - 1}-11-01", datas[-1] if datas else f"{ano - 1}-11-15"))
    coleta_id = conn.execute("SELECT id FROM horario_coletas WHERE ano_letivo = ?", (ano,)).fetchone()["id"]

    criados = 0

    def criar_usuario(nome):
        nonlocal criados
        criados += 1
        slug = "".join(c for c in _norm(nome).replace(" ", ".") if c.isalnum() or c == ".")[:40] or "professor"
        email = f"ensaio{ano}.{_uuid.uuid4().hex[:6]}.{slug}@ensaio.local"
        cur = conn.execute("INSERT INTO professores (email, nome, is_admin, is_gestor, status, papel) VALUES (?, ?, 0, 0, 'bloqueado', 'docente')",
                           (email, nome))
        return cur.lastrowid

    usuario_do_curto = {}
    for p_ in dados["pessoas"]:
        escolha_resp = form.get(f"resp_{p_['id']}") if p_["curto"] else p_["resposta"]
        resp = resp_por_chave.get(escolha_resp or "")
        escolha_user = str(form.get(f"user_{p_['id']}") or "")
        if escolha_user == "":
            continue                                   # "não importar"
        if escolha_user == "novo":
            pid = criar_usuario(resp["nome"] if resp else p_["curto"])
            validos.add(pid)
        elif escolha_user.isdigit() and int(escolha_user) in validos:
            pid = int(escolha_user)
        else:
            continue
        if p_["curto"]:
            usuario_do_curto[p_["curto"]] = pid
        if resp:
            d = {"situacao": resp["situacao"] or "Matrícula", "disciplina": resp["disciplina"] or "", "dupla_interesse": resp["dupla"],
                 "dupla_tempos": resp["tempos"] if resp["dupla"] else 0, "observacoes": resp["observacoes"]}
            for c in CAMPOS_TURNO:
                d[c] = resp.get(c, 0)
            _salvar(conn, coleta_id, pid, d, atualizado_por=prof["id"], original=True, origem="forms")

    # turmas e atribuições (professor mais frequente de cada componente na turma)
    for t in dados["turmas"]:
        if t["ano"] in (6, 7, 8, 9):
            conn.execute("INSERT OR IGNORE INTO horario_turmas (ano_letivo, nome, ano_escolaridade, turno) VALUES (?, ?, ?, ?)",
                         (ano, t["nome"], t["ano"], t["turno"]))
    tid = {r["nome"]: r["id"] for r in conn.execute("SELECT id, nome FROM horario_turmas WHERE ano_letivo = ?", (ano,)).fetchall()}
    cid = {c["nome"]: c["id"] for c in _componentes(conn, ano)}
    contagem = {}
    for a in dados["aulas"]:
        pid = usuario_do_curto.get(a["prof"])
        if pid and a["turma"] in tid and a["componente"] in cid:
            chave = (tid[a["turma"]], cid[a["componente"]])
            contagem.setdefault(chave, {}).setdefault(pid, 0)
            contagem[chave][pid] += 1
    for (t_id, c_id), votos in contagem.items():
        pid = max(votos, key=votos.get)
        conn.execute("""INSERT INTO horario_atribuicoes (turma_id, componente_id, professor_id) VALUES (?, ?, ?)
                        ON CONFLICT(turma_id, componente_id) DO UPDATE SET professor_id = excluded.professor_id""", (t_id, c_id, pid))

    # o horário do Urânia como versão, para comparar
    if form.get("importar_versao") and dados["aulas"]:
        nomes = {r["id"]: r["nome"] for r in conn.execute("SELECT id, nome FROM professores").fetchall()}
        aulas_v = [{"turma_id": tid.get(a["turma"]), "componente_id": cid.get(a["componente"]), "professor_id": usuario_do_curto.get(a["prof"]),
                    "turno": a["turno"], "dia": a["dia"], "bloco": a["bloco"], "turma_nome": a["turma"], "componente_nome": a["componente"],
                    "professor_nome": nomes.get(usuario_do_curto.get(a["prof"]), a["prof"])}
                   for a in dados["aulas"] if a["turma"] in tid and a["componente"] in cid]
        disp = {r["professor_id"]: {c for c, v in _blocos_de(r).items() if v}
                for r in conn.execute("SELECT * FROM horario_disponibilidade WHERE coleta_id = ?", (coleta_id,)).fetchall()}
        ind, fora = _indicadores_de_aulas(aulas_v, disp)
        fora = [dict(f, professor_nome=nomes.get(f["professor_id"], "")) for f in fora]
        ed_anos = {c["id"]: sorted(_anos_ed(c)) for c in _componentes(conn, ano) if _anos_ed(c)}
        cur = conn.execute("""INSERT INTO horario_versoes (ano_letivo, criada_por, status, modo, resultado, tempo, indicadores, pares_ed, fora,
                              ed_anos, sugestoes, turno, mensagem) VALUES (?, ?, 'pronta', 'importado', 'importado', 0, ?, '{}', ?, ?, '[]', 'mt', ?)""",
                           (ano, prof["id"], _js.dumps(ind), _js.dumps(fora, ensure_ascii=False), _js.dumps(ed_anos), "Horário importado do Urânia"))
        vid = cur.lastrowid
        for a in aulas_v:
            conn.execute("""INSERT INTO horario_aulas (versao_id, turma_id, componente_id, professor_id, turno, dia, bloco,
                            turma_nome, componente_nome, professor_nome) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                         (vid, a["turma_id"], a["componente_id"], a["professor_id"], a["turno"], a["dia"], a["bloco"],
                          a["turma_nome"], a["componente_nome"], a["professor_nome"]))
    conn.commit()
    conn.close()
    try:
        _os.remove(caminho)
    except OSError:
        pass
    return RedirectResponse(f"/horarios/configuracao?ano={ano}&msg=importado", status_code=303)


@router.post("/horarios/importar/apagar")
async def importar_apagar(request: Request):
    prof, negado = _exige_gestao(request)
    if negado:
        return negado
    form = await request.form()
    try:
        ano = int(form.get("ano") or 0)
    except ValueError:
        ano = 0
    if str(form.get("confirmacao") or "").strip().upper() != "APAGAR":
        return RedirectResponse("/horarios/importar?erro=" + _url("Para apagar, digite APAGAR no campo de confirmação."), status_code=303)
    conn = _db()
    atual = _coleta_atual(conn)
    if not ano or (atual and ano == atual["ano_letivo"]):
        conn.close()
        return RedirectResponse("/horarios/importar?erro=" + _url("O ano da coleta atual não pode ser apagado por aqui."), status_code=303)
    # Sem CASCADE nesta app: apaga cada tabela explicitamente, dos "filhos" para os "pais".
    for (cid,) in conn.execute("SELECT id FROM horario_coletas WHERE ano_letivo = ?", (ano,)).fetchall():
        conn.execute("DELETE FROM horario_disponibilidade WHERE coleta_id = ?", (cid,))
        conn.execute("DELETE FROM horario_coleta_dispensas WHERE coleta_id = ?", (cid,))
    conn.execute("DELETE FROM horario_coletas WHERE ano_letivo = ?", (ano,))
    for (vid,) in conn.execute("SELECT id FROM horario_versoes WHERE ano_letivo = ?", (ano,)).fetchall():
        conn.execute("DELETE FROM horario_aulas WHERE versao_id = ?", (vid,))
    conn.execute("DELETE FROM horario_versoes WHERE ano_letivo = ?", (ano,))
    for (tid,) in conn.execute("SELECT id FROM horario_turmas WHERE ano_letivo = ?", (ano,)).fetchall():
        conn.execute("DELETE FROM horario_atribuicoes WHERE turma_id = ?", (tid,))
    for tabela in ("horario_turmas", "horario_componentes", "horario_blocos", "horario_ed_professores", "horario_parametros", "horario_final"):
        conn.execute(f"DELETE FROM {tabela} WHERE ano_letivo = ?", (ano,))
    # usuários de ensaio deste ano (bloqueados, e-mail @ensaio.local) — só se não estiverem em uso em outro ano
    for (pid,) in conn.execute("SELECT id FROM professores WHERE email LIKE ? AND COALESCE(status, '') = 'bloqueado'", (f"ensaio{ano}.%@ensaio.local",)).fetchall():
        em_uso = conn.execute("""SELECT 1 FROM horario_disponibilidade WHERE professor_id = ? UNION SELECT 1 FROM horario_atribuicoes WHERE professor_id = ?
                                 UNION SELECT 1 FROM horario_aulas WHERE professor_id = ? LIMIT 1""", (pid, pid, pid)).fetchone()
        if not em_uso:
            conn.execute("DELETE FROM professores WHERE id = ?", (pid,))
    conn.commit()
    conn.close()
    return RedirectResponse("/horarios/importar?msg=apagado", status_code=303)


# ==========================================
#  PEÇAS PARA O MAIN.PY (menu e tela inicial)
# ==========================================

def itens_menu(prof: Optional[dict], nav_item) -> str:
    """Seção 'Horário Escolar' do menu lateral."""
    if not _pode_responder(prof):
        return ""
    itens = nav_item("/horarios/disponibilidade", "horarios-disponibilidade", "🗓️", "Minha disponibilidade")
    if _eh_gestao(prof):
        itens += nav_item("/horarios/disponibilidade/painel", "horarios-painel", "📊", "Painel de disponibilidade")
        itens += nav_item("/horarios/configuracao", "horarios-config", "⚙️", "Configuração do horário")
        itens += nav_item("/horarios/geracao", "horarios-geracao", "🚀", "Gerar horário")
        itens += nav_item("/horarios/final", "horarios-final", "📋", "Horário final")
    return '<div class="sidebar-section">Horário Escolar</div>' + itens


def grupo_atalhos(prof: Optional[dict]):
    """Grupo de atalhos para a tela inicial (mesmo formato dos outros grupos)."""
    if not _pode_responder(prof):
        return None
    return ("Horário Escolar", "#0f766e", [
        ("🗓️", "Minha disponibilidade", "/horarios/disponibilidade", True),
        ("📊", "Painel de disponibilidade", "/horarios/disponibilidade/painel", _eh_gestao(prof)),
        ("⚙️", "Configuração do horário", "/horarios/configuracao", _eh_gestao(prof)),
        ("🚀", "Gerar horário", "/horarios/geracao", _eh_gestao(prof)),
        ("📋", "Horário final", "/horarios/final", _eh_gestao(prof)),
    ])


def card_tela_inicial(prof: Optional[dict]) -> str:
    """Faixa no topo da tela inicial enquanto a coleta está aberta. Nunca deve derrubar
    a tela inicial: qualquer erro aqui só faz a faixa não aparecer."""
    try:
        if not _pode_responder(prof):
            return ""
        conn = _db()
        coleta = _coleta_atual(conn)
        status = _status_coleta(coleta)
        gestao = _eh_gestao(prof)
        if status not in ("aberta", "agendada") or (status == "agendada" and not gestao):
            conn.close()
            return ""
        estilo = ("display:flex; flex-wrap:wrap; gap:12px; align-items:center; justify-content:space-between; "
                  "padding:14px 18px; border-radius:10px; margin-bottom:16px; color:white; "
                  "background:linear-gradient(135deg,#0f766e,#0891b2);")
        if gestao:
            dp = _dados_painel(conn, coleta)
            conn.close()
            resp, pend = len(dp["respostas"]), len(dp["pendentes"])
            quando = (f'abre em {_data_br_curta(coleta["data_inicio"])}' if status == "agendada"
                      else f'prazo até {_data_br_curta(coleta["data_fim"])}')
            return (f'<div style="{estilo}"><div><div style="font-weight:700; font-size:15px;">🗓️ Disponibilidade de horário {coleta["ano_letivo"]}</div>'
                    f'<div style="font-size:13px; opacity:.9;">{resp} responderam · {pend} pendente(s) · {quando}</div></div>'
                    '<a href="/horarios/disponibilidade/painel" class="btn" style="background:white; color:#0f766e; border:none; font-weight:700;">Abrir painel →</a></div>')
        ja = conn.execute("SELECT atualizado_em FROM horario_disponibilidade WHERE coleta_id = ? AND professor_id = ?",
                          (coleta["id"], prof["id"])).fetchone()
        conn.close()
        if ja:
            return (f'<div style="{estilo} background:linear-gradient(135deg,#15803d,#16a34a);"><div>'
                    f'<div style="font-weight:700; font-size:15px;">✅ Disponibilidade de horário {coleta["ano_letivo"]} enviada</div>'
                    f'<div style="font-size:13px; opacity:.9;">Você pode alterar até {_data_br_curta(coleta["data_fim"])}.</div></div>'
                    '<a href="/horarios/disponibilidade" class="btn" style="background:white; color:#15803d; border:none; font-weight:700;">Revisar</a></div>')
        return (f'<div style="{estilo}"><div><div style="font-weight:700; font-size:15px;">🗓️ Informe sua disponibilidade de horário {coleta["ano_letivo"]}</div>'
                f'<div style="font-size:13px; opacity:.9;">Prazo até {_data_br(coleta["data_fim"])} · leva 2 minutos</div></div>'
                '<a href="/horarios/disponibilidade" class="btn" style="background:white; color:#0f766e; border:none; font-weight:700;">Responder agora →</a></div>')
    except Exception as erro:  # pragma: no cover - proteção da tela inicial
        print(f"[horarios] card da tela inicial falhou: {erro}")
        return ""
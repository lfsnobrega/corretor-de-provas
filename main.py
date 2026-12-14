from fastapi import FastAPI, Form, UploadFile, File, Request, Depends, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse, JSONResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from typing import Optional, List
from datetime import datetime, date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side  # Adicionado estilos
from openpyxl.utils import get_column_letter                           # Adicionado utilitário
from itsdangerous import URLSafeTimedSerializer, BadSignature, SignatureExpired
import sqlite3
import os
import re
import uuid
import shutil
import asyncio
import time
import math
from collections import deque
import qrcode
import base64
import html
import secrets
import hashlib
import json
import urllib.parse
import unicodedata
import horarios  # Módulo de Horários Escolares (arquivo separado, 01/11/2026)
import prestacao_contas  # Módulo Prestação de Contas PDDE (arquivo separado, 11/12/2026)

app = FastAPI()

DATABASE = "database.db"
UPLOAD_DIR = "static/imagens"

os.makedirs(UPLOAD_DIR, exist_ok=True)
app.mount("/static", StaticFiles(directory="static"), name="static")

RACAS = ["Branca", "Preta", "Parda", "Amarela", "Indígena"]
ANOS = ["6º ano", "7º ano", "8º ano", "9º ano"]

# Tipos de questão suportados. Cada um vira um fluxo de cadastro/resposta diferente.
TIPOS_QUESTAO = {
    "multipla_escolha": {"label": "Múltipla escolha (A/B/C/D)", "icone": "🔘"},
    "discursiva":       {"label": "Discursiva (resposta livre)", "icone": "📝"},
    "vf":               {"label": "Verdadeiro ou Falso (afirmações)", "icone": "✓✗"},
    "associacao":       {"label": "Associação de colunas", "icone": "↔"},
}

# Limites pra cartão impresso (mantém legibilidade)
VF_MAX_AFIRMACOES = 5      # até 5 afirmações por questão V/F
ASSOC_MAX_PARES = 5         # até 5×5 (5 itens × 5 letras) na associação

# === Autenticação ===
# Variáveis de ambiente esperadas em produção. Em dev, defaults permitem testar.
GOOGLE_CLIENT_ID = os.environ.get("GOOGLE_CLIENT_ID", "")
GOOGLE_CLIENT_SECRET = os.environ.get("GOOGLE_CLIENT_SECRET", "")
SESSION_SECRET_KEY = os.environ.get("SESSION_SECRET_KEY", "dev-key-CHANGE-IN-PRODUCTION-" + secrets.token_hex(8))
BASE_URL = os.environ.get("BASE_URL", "http://localhost:8000")
ALLOWED_EMAIL_DOMAIN = os.environ.get("ALLOWED_EMAIL_DOMAIN", "smevr.com.br")
# Modo dev: se não tem credenciais OAuth, libera login fake só com email
DEV_MODE = (os.environ.get("DEV_MODE", "1") == "1") and not GOOGLE_CLIENT_ID
SESSION_COOKIE = "corretor_session"
SESSION_MAX_AGE = 60 * 60 * 24 * 30  # 30 dias

_session_serializer = URLSafeTimedSerializer(SESSION_SECRET_KEY, salt="session-v1")


GOOGLE_DRIVE_FOLDER_ID = os.environ.get("GOOGLE_DRIVE_FOLDER_ID", "")
# Pasta separada pros atestados médicos de ALUNOS (já compartilhada com a conta de
# serviço da VM, confirmado por Felipe em 27/08/2026) — pode ser sobrescrita por
# variável de ambiente se a pasta mudar no futuro.
GOOGLE_DRIVE_FOLDER_ID_ALUNOS = os.environ.get("GOOGLE_DRIVE_FOLDER_ID_ALUNOS", "1uLJrM4BiCiGnBkLHPI1f5SuknK24f9sL")
GOOGLE_DRIVE_CREDENTIALS_JSON = os.environ.get("GOOGLE_DRIVE_CREDENTIALS_JSON", "")

# Carômetro — link do Canva por turma (27/08/2026). Chave é o "nome" da turma como
# cadastrado no sistema (ex: "601"), valor é o link de edição do Canva.
CAROMETRO_LINKS = {
    "601": "https://www.canva.com/design/DAHEN-ksHO8/9Ykhjf1LGyyPnZZl1MdXig/edit",
    "602": "https://www.canva.com/design/DAHEOcTmzFg/zfv-NRhcFJGNJ34LzNXYCw/edit",
    "603": "https://www.canva.com/design/DAHFEfYfRyc/cspiSRDtFhyPB9mNlYRciQ/edit",
    "604": "https://www.canva.com/design/DAHFEjXeXe4/F48EAv74k1MQcTJYei4etA/edit",
    "605": "https://www.canva.com/design/DAHFEtGHDZ8/eO-56qic40iGCwmDJP7MSA/edit",
    "701": "https://www.canva.com/design/DAHEUIxdAs4/z_prhoP1-IlXYoGHfne-eg/edit",
    "702": "https://www.canva.com/design/DAHEaeggrrk/Eqdi8aLJoZMiOv28atmkRw/edit",
    "703": "https://www.canva.com/design/DAHIUidV7KU/vfEeF87Yy31MAZpRsF9vIw/edit",
    "704": "https://www.canva.com/design/DAHFEzqBCFM/3gD1U23C9X76eeA9uaA5hQ/edit",
    "705": "https://www.canva.com/design/DAHFE2T_vNo/jdNRTyK_kcQmc_qBYV0r6Q/edit",
    "706": "https://www.canva.com/design/DAHFKEgR98A/mTY7EfaRYobnaevCHW9R-Q/edit",
    "801": "https://www.canva.com/design/DAHIuXourb0/aFZN75HuC2k4W0I0U9y2Sw/edit",
    "802": "https://www.canva.com/design/DAHEau91N0w/j9-dj3Xyqr9Lyvi3pYlbAg/edit",
    "803": "https://www.canva.com/design/DAHE4GBygM4/zBZjLgRg1Bagvk3yNSQplg/edit",
    "804": "https://www.canva.com/design/DAHFKHbOhG8/dOUjrABAI9syhR51-pLHXA/edit",
    "805": "https://www.canva.com/design/DAHFKIhCLT4/3AMLtREHd0TOb3FACiufJQ/edit",
    "806": "https://www.canva.com/design/DAHFKSTLDtw/ReXpbS2WNRdQkh3-070d_A/edit",
    "901": "https://www.canva.com/design/DAHE4AwrbtA/DdoUEWVqY458entcNtcFaQ/edit",
    "902": "https://www.canva.com/design/DAHE4OalXbE/DFNYtX9dYX6a7UsVzyM1DQ/edit",
    "903": "https://www.canva.com/design/DAHE4DxyszI/0R8spuPXuwRmZBsMu4Vt-A/edit",
    "904": "https://www.canva.com/design/DAHFEVSy02A/Uhsae-hV4zkHRiI3Vg5OPQ/edit",
    "905": "https://www.canva.com/design/DAHFKbtUt_Q/Y9gnyo1QrSiKU40UnQEvSQ/edit",
    "906": "https://www.canva.com/design/DAHFKqjvA7g/nDlp_bUFmU6miVmYWvv2qA/edit",
}


# Tipos de ocorrência disciplinar (Orientação Educacional) — 28/08/2026. Lista fechada
# pra estatística fazer sentido; ajustável depois se a escola usar outra categorização.
TIPOS_OCORRENCIA = {
    "indisciplina_sala": "Indisciplina em sala de aula",
    "uso_celular": "Uso indevido de celular",
    "desrespeito_colega": "Desrespeito a colega",
    "desrespeito_funcionario": "Desrespeito a professor/funcionário",
    "agressao_fisica": "Agressão física",
    "agressao_verbal": "Agressão verbal",
    "dano_patrimonio": "Dano ao patrimônio escolar",
    "atraso_recorrente": "Atraso recorrente",
    "evasao_sala": "Evasão/fuga da sala",
    "outro": "Outro",
}

# Tipos de ocorrência em que existe uma SEGUNDA pessoa (aluno) diretamente envolvida —
# o formulário abre um campo extra pro nome dela (02/09/2026, a pedido).
TIPOS_COM_OUTRO_ALUNO = {"agressao_fisica"}

# Natureza do ato (Art. 74 do Regimento — "Do Regime Disciplinar Aplicado ao Corpo
# Discente", documento anexado por Felipe em 02/09/2026) e as medidas educativas
# disciplinares correspondentes (Art. 80), pra manter o registro alinhado ao regimento.
NATUREZA_ATO = {
    "leve": "Leve (Art. 75)",
    "medio": "Médio (Art. 76)",
    "grave": "Grave (Art. 77)",
    "infracional": "Ato infracional (Art. 78/79)",
}
# Cargos possíveis de um profissional da escola — usado no documento de
# Ocorrência/Atendimento, mostrado junto com o nome de quem assina (12/09/2026, a
# pedido de Felipe). Lista exata que ele passou.
CARGOS_PROFISSIONAIS = [
    "Diretor Geral", "Diretor Adjunto", "Supervisor Educacional", "Orientador Educacional",
    "Cuidador", "Docente", "Agente Escolar", "Auxiliar de Biblioteca",
]

MEDIDAS_DISCIPLINARES = {
    "leve": [
        "Advertência verbal",
        "Advertência por escrito",
        "Repreensão, com encaminhamento à diretoria/coordenação",
        "Suspensão das atividades recreativas",
    ],
    "medio": [
        "Advertência por escrito",
        "Repreensão, com encaminhamento à diretoria/coordenação",
        "Suspensão temporária de participação em programas extracurriculares",
        "Suspensão das aulas por 1 dia letivo (em domicílio, com atividades pedagógicas)",
        "Suspensão das aulas por 2 dias letivos (em domicílio, com atividades pedagógicas)",
        "Suspensão das aulas por 3 dias letivos (em domicílio, com atividades pedagógicas)",
        "Mudança de turma",
    ],
    "grave": [
        "Repreensão, com encaminhamento à diretoria/coordenação",
        "Suspensão das aulas por 2 dias letivos (em domicílio, com atividades pedagógicas)",
        "Suspensão das aulas por 3 dias letivos (em domicílio, com atividades pedagógicas)",
        "Mudança de turno",
    ],
    "infracional": [
        "Encaminhamento ao Conselho Tutelar (até 12 anos incompletos)",
        "Registro de Boletim de Ocorrência (12 a 17 anos, com comunicação ao Conselho Tutelar)",
        "Registro de Boletim de Ocorrência (a partir de 18 anos)",
        "Suspensão das aulas por 2 dias letivos (em domicílio, com atividades pedagógicas)",
        "Suspensão das aulas por 3 dias letivos (em domicílio, com atividades pedagógicas)",
        "Transferência para outra unidade escolar (via Conselho de Classe extraordinário)",
    ],
}

# Motivos de saída da escola (06/09/2026) — usado quando um aluno sai de vez (transfere
# pra outra escola, muda de cidade, evade etc.), sem excluir o cadastro nem o histórico.
MOTIVOS_SAIDA_ALUNO = [
    "Transferência para outra escola",
    "Mudança de cidade/estado",
    "Evasão escolar",
    "Falecimento",
    "Outro",
]


TIPOS_AFASTAMENTO = {
    "atestado_medico": "Atestado médico",
    "permissao_ausencia": "Permissão de ausência",
    "abono_1_3": "Abono 1/3",
    "abono_2_3": "Abono 2/3",
    "folga_tre": "Folga TRE",
    "abono_integral": "Abono Integral",
    "declaracao_comparecimento": "Declaração de comparecimento",
    "hora_extra": "Hora extra",
    "compensacao_horas": "Compensação de horas",
}
# Tipos que precisam de horário específico (não é o dia inteiro) — 26/08/2026, ampliado
# em 02/09/2026 pra Hora extra e Compensação de horas (precisam do intervalo de horas).
TIPOS_COM_HORARIO = {"permissao_ausencia", "declaracao_comparecimento", "hora_extra", "compensacao_horas"}


def _fmt_data_br(data_iso: str) -> str:
    """Converte data ISO (AAAA-MM-DD, como fica salva no banco) pro formato brasileiro
    DD/MM/AAAA, só pra exibição — os campos <input type=date> continuam recebendo ISO
    normalmente, essa função é só pra texto mostrado na tela (28/08/2026)."""
    if not data_iso:
        return "—"
    try:
        return date.fromisoformat(data_iso).strftime("%d/%m/%Y")
    except (ValueError, TypeError):
        return data_iso


def _extrair_matricula(email: str) -> str:
    """Extrai a matrícula do e-mail de cadastro do profissional. Formato usado na rede:
    nome.MATRICULA@smevr.com.br — pega o último trecho separado por ponto, se for só
    dígitos. Se não achar (email fora do padrão), retorna '—' (25/08/2026)."""
    if not email or "@" not in email:
        return "—"
    local = email.split("@")[0]
    partes = local.split(".")
    ultima = partes[-1] if partes else ""
    return ultima if ultima.isdigit() else "—"


def _matricula_professor(prof_row) -> str:
    """Matrícula de exibição pra relatórios: prioriza o campo explícito 'matricula'
    (obrigatório pra contas locais sem e-mail institucional) e só cai pra extração do
    e-mail se esse campo estiver vazio — 27/08/2026."""
    matricula_explicita = prof_row["matricula"] if "matricula" in prof_row.keys() else None
    if matricula_explicita:
        return matricula_explicita
    return _extrair_matricula(prof_row["email"])


def _hash_senha(senha: str, salt: Optional[str] = None) -> tuple:
    """Gera hash de senha com PBKDF2-SHA256 (biblioteca padrão do Python, sem dependência
    nova) — 100.000 iterações, salt aleatório de 16 bytes. Retorna (hash_hex, salt_hex).
    Se salt for passado, reusa (pra verificar uma senha existente) — 27/08/2026."""
    if salt is None:
        salt = secrets.token_hex(16)
    hash_bytes = hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), bytes.fromhex(salt), 100_000)
    return hash_bytes.hex(), salt


def _verificar_senha(senha: str, hash_salvo: str, salt: str) -> bool:
    hash_calculado, _ = _hash_senha(senha, salt)
    return secrets.compare_digest(hash_calculado, hash_salvo or "")


def _gerar_senha_temporaria(tamanho: int = 8) -> str:
    """Gera senha provisória legível (sem caracteres ambíguos tipo 0/O, 1/l) — 27/08/2026."""
    alfabeto = "abcdefghjkmnpqrstuvwxyzABCDEFGHJKMNPQRSTUVWXYZ23456789"
    return "".join(secrets.choice(alfabeto) for _ in range(tamanho))


# Referencial Curricular de Arte — extraído do documento oficial enviado por Felipe em
# 04/09/2026 (RF_Arte.pdf). Cada bloco: ano + trimestre + unidade temática + objetos de
# conhecimento (texto livre, um item por linha) + códigos de habilidades BNCC (ligados à
# tabela habilidades_bncc que já existe no sistema).
REFERENCIAL_CURRICULAR_ARTE = [
    {"ano": "6º ano", "trimestre": 1, "unidade": "Arte", "objetos":
        "O que é Arte?\nElementos das Artes Visuais: Ponto; Linha; Cores e suas Classificações em primárias e secundárias, quentes, frias e neutras\nFigurativo e Abstrato\nArte da Pré-História\nArte Indígena",
        "habilidades": ["EF69AR01", "EF69AR02", "EF69AR04", "EF69AR05", "EF69AR06", "EF69AR08", "EF69AR33"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Dança e Música", "objetos":
        "Dança e sua origem\nDança de origem Indígena\nMovimento da Dança: Espaço – Fluência; Peso – Tempo\nMúsica Popular e Música Erudita\nElementos Musicais: Intensidade; Melodia; Harmonia; Ritmo\nSurgimento da MPB – Chorinho",
        "habilidades": ["EF69AR10", "EF69AR11", "EF69AR13", "EF69AR14", "EF69AR16", "EF69AR17", "EF69AR18", "EF69AR19", "EF69AR20", "EF69AR31", "EF69AR34"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Teatro", "objetos":
        "Teatro e sua origem\nHistória do Teatro no Brasil\nElementos do Teatro: Plateia; Personagens (Protagonista, Antagonista, Coadjuvante); Figurino - Maquiagem - Cenário",
        "habilidades": ["EF69AR24", "EF69AR25", "EF69AR26", "EF69AR34"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "Arte", "objetos":
        "O que é Arte?\nElementos de Linguagem das Artes Visuais\nCultura afro e sua influência\nArte Popular e Arte Erudita\nMovimentos Artísticos: Arte Bizantina, Arte Românica, Arte Gótica",
        "habilidades": ["EF69AR01", "EF69AR02", "EF69AR03", "EF69AR04", "EF69AR06", "EF69AR07", "EF69AR08", "EF69AR31", "EF69AR34"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Dança e Música", "objetos":
        "Dança e sua origem\nDança Clássica e Dança Moderna\nMúsica Popular e Música Erudita\nElementos Musicais: Intensidade – Melodia – Harmonia – Ritmo\nSagrado no Canto e Surgimento das Notas Musicais\nMPB – Músicas Regionais",
        "habilidades": ["EF69AR09", "EF69AR10", "EF69AR13", "EF69AR15", "EF69AR16", "EF69AR17", "EF69AR18", "EF69AR19", "EF69AR20", "EF69AR21", "EF69AR22", "EF69AR31", "EF69AR34"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Artes Visuais, Teatro e Artes Integradas", "objetos":
        "Movimento Artístico – Renascimento\nArtistas Renascentistas\nTeatro e sua origem\nHistória do Teatro no Brasil\nElementos do Teatro: Plateia, Personagem (Protagonista, Antagonista, Coadjuvante), Figurino, Maquiagem, Cenário\nAs Máscaras no teatro Grego e Romano\nTeatro Renascentista: A Commedia dell'Arte e as Máscaras\nPersonagens",
        "habilidades": ["EF69AR01", "EF69AR02", "EF69AR24", "EF69AR25", "EF69AR26", "EF69AR30", "EF69AR32", "EF69AR33"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "Arte", "objetos":
        "Movimentos Artísticos: Arte Barroca, Barroco no Brasil, Neoclássico, Missão Artística Francesa\nElementos de Linguagens Visuais: Ponto/Linha; Suporte/Volume; Espaço/Movimento; Simetria/Assimetria; Luz/Sombra\nMonocromia e Policromia",
        "habilidades": ["EF69AR01", "EF69AR02", "EF69AR04", "EF69AR05", "EF69AR06", "EF69AR07", "EF69AR31"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Dança e Música", "objetos":
        "Dança Contemporânea\nGrupos de Dança Nacionais e Internacionais\nDança - Flash Mobs\nInfluência Afro na MPB\nInstrumentos musicais de origem afro\nMúsica – Samba\nPersonalidades Negras de destaque na cultura brasileira",
        "habilidades": ["EF69AR09", "EF69AR10", "EF69AR12", "EF69AR13", "EF69AR14", "EF69AR15", "EF69AR17", "EF69AR18", "EF69AR19", "EF69AR21", "EF69AR31", "EF69AR34", "EF69AR35"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Teatro e Artes Integradas", "objetos":
        "Surgimento do Teatro (Grécia/Roma)\nTeatro Moderno\nTeatro Contemporâneo\nTeatro no Brasil na Atualidade\nA diversidade das técnicas formadas: Formas animadas\nComo e por que se faz teatro\nPara quem e onde se faz teatro\nTexto Teatral",
        "habilidades": ["EF69AR24", "EF69AR25", "EF69AR27", "EF69AR28", "EF69AR30", "EF69AR33", "EF69AR34"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "Arte", "objetos":
        "Movimentos Artísticos: Impressionismo, Expressionismo, Cubismo, Surrealismo, Pop Arte\nArte Moderna no Brasil (Semana de Arte Moderna)\nArtistas Modernistas Brasileiros\nArte Pós-Moderna\nArtes digitais",
        "habilidades": ["EF69AR01", "EF69AR02", "EF69AR03", "EF69AR05", "EF69AR06", "EF69AR07", "EF69AR08"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Dança e Música", "objetos":
        "Dança Clássica, Moderna e Contemporânea\nDança de Rua (Street Dance)\nRock e Rock Nacional\nMúsica Popular Brasileira: Bossa Nova\nHip Hop - Cultura de Rua - Rap - Funk",
        "habilidades": ["EF69AR09", "EF69AR10", "EF69AR12", "EF69AR13", "EF69AR14", "EF69AR15", "EF69AR16", "EF69AR17", "EF69AR18", "EF69AR19", "EF69AR23", "EF69AR31", "EF69AR32", "EF69AR34"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Teatro e Artes Integradas", "objetos":
        "Gêneros Teatrais: Comédia, Tragédia, Tragicomédia (Sátira)\nTeatro Contemporâneo\nTeatro Musical",
        "habilidades": ["EF69AR24", "EF69AR25", "EF69AR26", "EF69AR27", "EF69AR28", "EF69AR29", "EF69AR35"]},
]

# Referencial Curricular de Educação Física — extraído de RF_Educação_Física.pdf
# (enviado por Felipe em 04/09/2026). Quando duas unidades "Esporte" apareciam no mesmo
# trimestre com objetos diferentes (ex: Invasão + Técnico Combinatório), foram unificadas
# numa linha só, já que compartilhavam exatamente as mesmas habilidades BNCC.
REFERENCIAL_CURRICULAR_EDUCACAO_FISICA = [
    {"ano": "6º ano", "trimestre": 1, "unidade": "Esporte", "objetos":
        "Esporte de Marca: Atletismo (corridas de velocidade, revezamento, saltos)",
        "habilidades": ["EF67EF03", "EF67EF04"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Brincadeiras e Jogos", "objetos":
        "Jogos Eletrônicos: Games, brincadeiras e jogos eletrônicos adaptados",
        "habilidades": ["EF67EF01"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Ginástica", "objetos":
        "Ginástica de Condicionamento Físico: Valências físicas e Funcional",
        "habilidades": ["EF67EF08", "EF67EF10"]},

    {"ano": "6º ano", "trimestre": 2, "unidade": "Esporte", "objetos":
        "Esporte de Invasão: Futsal e Handebol\nEsporte Técnico Combinatório: Artística, rítmica, acrobática e circense",
        "habilidades": ["EF67EF03", "EF67EF04"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Danças", "objetos":
        "Danças Urbanas: Funk",
        "habilidades": ["EF67EF11"]},

    {"ano": "6º ano", "trimestre": 3, "unidade": "Práticas Corporais de Aventura", "objetos":
        "PCA Urbanas: Skate, Parkour e Slackline",
        "habilidades": ["EF67EF18", "EF67EF19"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Lutas", "objetos":
        "Lutas do Brasil: Capoeira e Huka Huka",
        "habilidades": ["EF67EF14", "EF67EF16"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Esporte de Precisão", "objetos":
        "Esporte de Precisão: Boliche, zarabatana, elástico de dedo",
        "habilidades": ["EF67EF03", "EF67EF04"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "Esporte", "objetos":
        "Esporte de Marca (Revisão do ano anterior, corridas de resistência, arremesso e lançamentos): Corrida de rua",
        "habilidades": ["EF67EF03", "EF67EF05", "EF67EF06", "EF67EF07"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Brincadeiras e Jogos", "objetos":
        "Jogos Eletrônicos: Games",
        "habilidades": ["EF67EF01", "EF67EF02"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Ginástica", "objetos":
        "Ginástica de Condicionamento Físico: Funcional",
        "habilidades": ["EF67EF08", "EF67EF09", "EF67EF10"]},

    {"ano": "7º ano", "trimestre": 2, "unidade": "Esporte", "objetos":
        "Esporte de Invasão: Futsal e Handebol\nEsporte Técnico Combinatório: Artística, rítmica, acrobática e circense",
        "habilidades": ["EF67EF05", "EF67EF06", "EF67EF07"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Danças", "objetos":
        "Danças Urbanas: Funk, break, vogue, popping, house dance",
        "habilidades": ["EF67EF11", "EF67EF12", "EF67EF13"]},

    {"ano": "7º ano", "trimestre": 3, "unidade": "Práticas Corporais de Aventura", "objetos":
        "PCA Urbanas: Skate, Parkour e Slackline",
        "habilidades": ["EF67EF20", "EF67EF21"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Lutas", "objetos":
        "Lutas do Brasil: Capoeira, Marajoara, Jiu Jitsu brasileiro",
        "habilidades": ["EF67EF14", "EF67EF15", "EF67EF17"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Esporte de Precisão", "objetos":
        "Esporte de Precisão: Dardo e Golfe",
        "habilidades": ["EF67EF05", "EF67EF06", "EF67EF07"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "Esporte", "objetos":
        "Esporte de Rede e Parede: Voleibol e Badminton",
        "habilidades": ["EF89EF02", "EF89EF04", "EF89EF06"]},
    {"ano": "8º ano", "trimestre": 1, "unidade": "Ginástica", "objetos":
        "Ginástica de Condicionamento Físico: Localizada e crossfit\nGinástica de Consciência Corporal: Yoga e alongamento",
        "habilidades": ["EF89EF07", "EF89EF10"]},

    {"ano": "8º ano", "trimestre": 2, "unidade": "Esporte", "objetos":
        "Esporte Taco ou Campo: Softbol e taco",
        "habilidades": ["EF89EF02", "EF89EF04", "EF89EF06"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Práticas Corporais de Aventura", "objetos":
        "PCA de Natureza: Slackline, escalada horizontal e vertical",
        "habilidades": ["EF89EF19", "EF89EF20", "EF89EF21"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Dança", "objetos":
        "Dança de Salão: Forró",
        "habilidades": ["EF89EF12", "EF89EF13"]},

    {"ano": "8º ano", "trimestre": 3, "unidade": "Esporte", "objetos":
        "Esporte de Invasão: Basquete e Futsal\nEsporte de Combate: Esgrima, Boxe",
        "habilidades": ["EF89EF02", "EF89EF04", "EF89EF06"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Lutas", "objetos":
        "Lutas do Mundo: Karatê e taekwondo",
        "habilidades": ["EF89EF16", "EF89EF18"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "Esporte", "objetos":
        "Esporte de Rede e Parede: Voleibol, Tênis de quadra, Futvolei",
        "habilidades": ["EF89EF01", "EF89EF02", "EF89EF03", "EF89EF05"]},
    {"ano": "9º ano", "trimestre": 1, "unidade": "Ginástica", "objetos":
        "Ginástica de Condicionamento Físico: Crossfit e musculação\nGinástica de Consciência Corporal: Yoga, Pilates, Mindfulness",
        "habilidades": ["EF89EF08", "EF89EF09", "EF89EF10"]},

    {"ano": "9º ano", "trimestre": 2, "unidade": "Esporte", "objetos":
        "Esporte Taco ou Campo: Beisebol, taco, críquete",
        "habilidades": ["EF89EF01", "EF89EF03", "EF89EF05", "EF89EF06"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Práticas Corporais de Aventura", "objetos":
        "PCA de Natureza: Slackline, trekking e campismo",
        "habilidades": ["EF89EF19", "EF89EF20", "EF89EF21"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Dança", "objetos":
        "Dança de Salão: Forró, valsa, bolero, tango, samba de gafieira",
        "habilidades": ["EF89EF12", "EF89EF13", "EF89EF14", "EF89EF15"]},

    {"ano": "9º ano", "trimestre": 3, "unidade": "Esporte", "objetos":
        "Esporte de Invasão: Basquete, Futsal e/ou futebol de campo\nEsporte de Combate: Boxe e judô",
        "habilidades": ["EF89EF01", "EF89EF02", "EF89EF03", "EF89EF05"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Lutas", "objetos":
        "Lutas do Mundo: Taekwondo, Muay Thay e Jiu Jitsu",
        "habilidades": ["EF89EF16", "EF89EF17", "EF89EF18"]},
]

# Referencial Curricular de Ciências — extraído de RF_Ciências.pdf (04/09/2026). Alguns
# trimestres do PDF combinavam 2 unidades temáticas no mesmo bloco (ex: 6º 1º tri tinha
# "Matéria e Energia" e "Vida e evolução" juntos) — foram separados em linhas distintas,
# uma por unidade, seguindo o mesmo padrão das outras disciplinas.
REFERENCIAL_CURRICULAR_CIENCIAS = [
    {"ano": "6º ano", "trimestre": 1, "unidade": "Matéria e Energia", "objetos":
        "Misturas homogêneas e heterogêneas\nTransformações químicas\nSeparação de materiais\nMateriais sintéticos",
        "habilidades": ["EF06CI01", "EF06CI02", "EF06CI03", "EF06CI04"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Vida e Evolução", "objetos":
        "Célula como unidade da vida",
        "habilidades": ["EF06CI05"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Vida e Evolução", "objetos":
        "Célula como unidade da vida\nInteração entre os sistemas locomotor e nervoso\nLentes corretivas",
        "habilidades": ["EF06CI06", "EF06CI07", "EF06CI08", "EF06CI09", "EF06CI10"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Terra e Universo", "objetos":
        "Forma, estrutura e movimentos da Terra",
        "habilidades": ["EF06CI11", "EF06CI12", "EF06CI13", "EF06CI14"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "Terra e Universo", "objetos":
        "Composição do ar\nEfeito estufa\nCamada de ozônio\nFenômenos naturais (vulcões, terremotos e tsunamis)\nPlacas tectônicas e deriva continental",
        "habilidades": ["EF07CI12", "EF07CI13", "EF07CI14", "EF07CI15", "EF07CI16"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Vida e Evolução", "objetos":
        "Diversidade de ecossistemas\nFenômenos naturais e impactos ambientais\nProgramas e indicadores de saúde pública",
        "habilidades": ["EF07CI07", "EF07CI08", "EF07CI09", "EF07CI10"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Matéria e Energia", "objetos":
        "Máquinas simples\nFormas de propagação do calor\nEquilíbrio termodinâmico e vida na Terra\nHistória dos combustíveis e das máquinas térmicas",
        "habilidades": ["EF07CI01", "EF07CI02", "EF07CI03", "EF07CI04", "EF07CI05", "EF07CI06"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "Matéria e Energia", "objetos":
        "Fontes e tipos de energia\nTransformação de energia\nCálculo de consumo de energia elétrica\nCircuitos elétricos\nUso consciente de energia elétrica",
        "habilidades": ["EF08CI01", "EF08CI02", "EF08CI03", "EF08CI04", "EF08CI05", "EF08CI06"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Vida e Evolução", "objetos":
        "Mecanismos reprodutivos\nSexualidade",
        "habilidades": ["EF08CI07", "EF08CI08", "EF08CI09", "EF08CI10", "EF08CI11"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Terra e Universo", "objetos":
        "Sistema Sol, Terra e Lua\nClima",
        "habilidades": ["EF08CI12", "EF08CI13", "EF08CI14", "EF08CI15", "EF08CI16"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "Vida e Evolução", "objetos":
        "Hereditariedade\nIdeias evolucionistas\nPreservação da biodiversidade",
        "habilidades": ["EF09CI08", "EF09CI09", "EF09CI10", "EF09CI11", "EF09CI12", "EF09CI13"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Matéria e Energia", "objetos":
        "Aspectos quantitativos das transformações químicas\nEstrutura da matéria\nRadiações e suas aplicações na saúde",
        "habilidades": ["EF09CI01", "EF09CI03", "EF09CI01VR", "EF09CI02", "EF09CI06", "EF09CI07", "EF09CI08VR", "EF09CI04", "EF09CI05"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Matéria e Energia", "objetos":
        "Dinâmica\nCinemática",
        "habilidades": ["EF09CI03VR", "EF09CI04VR", "EF09CI05VR", "EF09CI06VR", "EF09CI07VR"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Terra e Universo", "objetos":
        "Composição, estrutura e localização do Sistema Solar no Universo\nAstronomia e cultura\nVida humana fora da Terra\nOrdem de grandeza astronômica\nEvolução estelar",
        "habilidades": ["EF09CI14", "EF09CI15", "EF09CI16", "EF09CI17"]},
]

# Referencial Curricular de História — extraído de RF_História.pdf (04/09/2026). O
# documento original usa "Eixo Temático" em vez de "Unidade Temática" — mapeado no mesmo
# campo unidade_tematica. Vários trimestres tinham eixos entrelaçados/repetidos na mesma
# página; consolidados em blocos por eixo, preservando todas as habilidades citadas.
REFERENCIAL_CURRICULAR_HISTORIA = [
    {"ano": "6º ano", "trimestre": 1, "unidade": "História: tempo, espaço e formas de registros", "objetos":
        "A questão do tempo, sincronias e diacronias: reflexões sobre o sentido das cronologias\nFormas de registro da história e da produção do conhecimento histórico\nAs origens da humanidade, seus deslocamentos e os processos de sedentarização",
        "habilidades": ["EF06HI01", "EF06HI02", "EF06HI03", "EF06HI04", "EF06HI05", "EF06HI06"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "A invenção do mundo clássico e o contraponto com outras sociedades", "objetos":
        "Povos da Antiguidade na África (egípcios), no Oriente Médio (mesopotâmicos) e nas Américas (pré-colombianos)\nOs povos indígenas originários do atual território brasileiro e seus hábitos culturais e sociais\nO Ocidente Clássico: aspectos da cultura na Grécia e em Roma",
        "habilidades": ["EF06HI07", "EF06HI08", "EF06HI09"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Lógicas de organização política", "objetos":
        "As noções de cidadania e política na Grécia e em Roma",
        "habilidades": ["EF06HI10"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Lógicas de organização política", "objetos":
        "As noções de cidadania e política na Grécia e em Roma\nDomínios e expansão das culturas grega e romana\nSignificados do conceito de 'império' e as lógicas de conquista, conflito e negociação\nAs diferentes formas de organização política na África: reinos, impérios, cidades-estados e sociedades linhageiras ou aldeias\nA passagem do mundo antigo para o mundo medieval\nA fragmentação do poder político na Idade Média\nO Mediterrâneo como espaço de interação entre as sociedades da Europa, da África e do Oriente Médio",
        "habilidades": ["EF06HI11", "EF06HI12", "EF06HI13", "EF06HI14", "EF06HI15"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Trabalho e formas de organização social e cultural", "objetos":
        "Senhores medievais e servos no mundo antigo e no mundo medieval\nEscravidão e trabalho livre em diferentes temporalidades e espaços (Roma Antiga, Europa medieval e África)\nLógicas comerciais na Antiguidade romana e no mundo medieval\nO papel da religião cristã, dos mosteiros e da cultura na Idade Média",
        "habilidades": ["EF06HI16", "EF06HI17", "EF06HI18"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "O mundo moderno e a conexão entre sociedades africanas, americanas e europeias", "objetos":
        "Saberes dos povos africanos e pré-colombianos expressos na cultura material e imaterial\nA construção da ideia de modernidade e seus impactos na concepção de História\nA ideia de 'Novo Mundo' ante o Mundo Antigo: permanências e rupturas de saberes e práticas na emergência do mundo moderno",
        "habilidades": ["EF07HI01", "EF07HI02", "EF07HI03"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "A organização do poder e as dinâmicas do mundo colonial americano", "objetos":
        "A formação e o funcionamento das monarquias europeias: a lógica da centralização política e os conflitos na Europa",
        "habilidades": ["EF07HI07"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Lógicas comerciais e mercantis da modernidade", "objetos":
        "As lógicas mercantis e o domínio europeu sobre os mares e o contraponto oriental",
        "habilidades": ["EF07HI13"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Humanismos, Renascimentos e o Novo Mundo", "objetos":
        "Humanismos: uma nova visão de ser humano e de mundo\nRenascimentos artísticos e culturais",
        "habilidades": ["EF07HI04"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Humanismos, Renascimentos e o Novo Mundo", "objetos":
        "As Reformas religiosas: a cristandade fragmentada\nAs descobertas científicas e a expansão marítima",
        "habilidades": ["EF07HI05", "EF07HI06"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "A organização do poder e as dinâmicas do mundo colonial americano", "objetos":
        "A conquista da América e as formas de organização política dos indígenas e europeus: conflitos, dominação e conciliação\nA estruturação dos vice-reinos nas Américas\nResistências indígenas, invasões e expansão na América portuguesa",
        "habilidades": ["EF07HI08", "EF07HI09", "EF07HI01-VR1", "EF07HI10"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "A organização do poder e as dinâmicas do mundo colonial americano", "objetos":
        "A estruturação dos vice-reinos nas Américas\nResistências indígenas, invasões e expansão na América portuguesa",
        "habilidades": ["EF07HI11", "EF07HI12"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Lógicas comerciais e mercantis da modernidade", "objetos":
        "As lógicas internas das sociedades africanas\nAs formas de organização das sociedades ameríndias\nA escravidão moderna e o tráfico de escravizados\nA emergência do capitalismo",
        "habilidades": ["EF07HI14", "EF07HI15", "EF07HI16", "EF07HI17"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "O mundo contemporâneo: o Antigo Regime em crise", "objetos":
        "As revoluções inglesas e os princípios do liberalismo\nA questão do iluminismo e da ilustração\nRevolução Industrial e seus impactos na produção e circulação de povos, produtos e culturas\nRevolução Francesa e seus desdobramentos\nRebeliões na América portuguesa: as conjurações mineira e baiana",
        "habilidades": ["EF08HI01", "EF08HI02", "EF08HI03", "EF08HI04", "EF08HI05"]},
    {"ano": "8º ano", "trimestre": 1, "unidade": "Os processos de independência nas Américas", "objetos":
        "A revolução dos escravizados em São Domingo e seus múltiplos significados: o caso do Haiti\nIndependência dos Estados Unidos da América\nIndependências na América espanhola\nOs caminhos até a independência do Brasil",
        "habilidades": ["EF08HI06", "EF08HI07", "EF08HI09", "EF08HI10", "EF08HI11"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Os processos de independência nas Américas", "objetos":
        "Independência dos Estados Unidos da América\nIndependências na América espanhola\nOs caminhos até a independência do Brasil\nA tutela da população indígena, a escravidão dos negros e a tutela dos egressos da escravidão",
        "habilidades": ["EF08HI08", "EF08HI12", "EF08HI13", "EF08HI14"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "O Brasil no século XIX", "objetos":
        "Brasil: Primeiro Reinado\nO Período Regencial e as contestações ao poder central\nO Brasil do Segundo Reinado: política e economia\nA Lei de Terras e seus desdobramentos na política do Segundo Reinado\nTerritórios e fronteiras: a Guerra do Paraguai\nO escravismo no Brasil do século XIX: plantations, revoltas de escravizados, abolicionismo e políticas migratórias no Brasil Imperial",
        "habilidades": ["EF08HI15", "EF08HI16", "EF08HI17", "EF08HI18", "EF08HI-VR1", "EF08HI19"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "O Brasil no século XIX", "objetos":
        "O escravismo no Brasil do século XIX: consequências da escravidão nas Américas\nPolíticas de extermínio do indígena durante o Império\nA produção do imaginário nacional brasileiro: cultura popular, representações visuais, letras e o Romantismo no Brasil",
        "habilidades": ["EF08HI20", "EF08HI-VR2", "EF08HI21", "EF08HI22"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Configurações do mundo no século XIX", "objetos":
        "Nacionalismo, revoluções e as novas nações europeias\nUma nova ordem econômica: as demandas do capitalismo industrial e o lugar das economias africanas e asiáticas nas dinâmicas globais\nOs Estados Unidos da América e a América Latina no século XIX\nO imperialismo europeu e a partilha da África e da Ásia\nPensamento e cultura no século XIX: darwinismo e racismo\nO discurso civilizatório nas Américas e a resistência dos povos indígenas",
        "habilidades": ["EF08HI23", "EF08HI24", "EF08HI25", "EF08HI26", "EF08HI27"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "O nascimento da República no Brasil e os processos históricos até a metade do século XX", "objetos":
        "Experiências republicanas e práticas autoritárias\nA Proclamação da República e seus primeiros desdobramentos\nA questão da inserção dos negros no período republicano pós-abolição\nOs movimentos sociais e a imprensa negra\nA cultura afro-brasileira como elemento de resistência e superação das discriminações\nPrimeira República e suas características\nContestações e dinâmicas da vida cultural no Brasil entre 1900 e 1930\nO período varguista e suas contradições\nA emergência da vida urbana e a segregação espacial\nO trabalhismo e seu protagonismo político\nAnarquismo e protagonismo feminino",
        "habilidades": ["EF09HI01", "EF09HI02", "EF09HI03", "EF09HI04", "EF09HI05", "EF09HI06", "EF09HI08", "EF09HI09"]},
    {"ano": "9º ano", "trimestre": 1, "unidade": "Totalitarismos e conflitos mundiais", "objetos":
        "O colonialismo na África\nAs guerras mundiais, a crise do colonialismo e o advento dos nacionalismos africanos e asiáticos\nO mundo em conflito: a Primeira Guerra Mundial\nA questão da Palestina\nA Revolução Russa\nA crise capitalista de 1929\nA emergência do fascismo e do nazismo\nA Segunda Guerra Mundial\nJudeus e outras vítimas do holocausto\nA Organização das Nações Unidas (ONU) e a questão dos Direitos Humanos",
        "habilidades": ["EF09HI14", "EF09HI10", "EF09HI13", "EF09HI15"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Totalitarismos e conflitos mundiais", "objetos":
        "A Organização das Nações Unidas (ONU) e a questão dos Direitos Humanos\nA Guerra Fria: confrontos de dois modelos políticos\nA Revolução Chinesa e as tensões entre China e Rússia\nA Revolução Cubana e as tensões entre Estados Unidos da América e Cuba",
        "habilidades": ["EF09HI16", "EF09HI28"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Modernização, ditadura civil-militar e redemocratização: o Brasil após 1946", "objetos":
        "O Brasil da era JK e o ideal de uma nação moderna: a urbanização e seus desdobramentos\nOs anos 1960: revolução cultural?\nA ditadura civil-militar e os processos de resistência\nAs questões indígena e negra e a ditadura",
        "habilidades": ["EF09HI17", "EF09HI18", "EF09HI19", "EF09HI20", "EF09HI21"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "O nascimento da República no Brasil e os processos históricos até a metade do século XX", "objetos":
        "A questão indígena durante a República (até 1964)",
        "habilidades": ["EF09HI07"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "A história recente", "objetos":
        "As experiências ditatoriais na América Latina\nO processo de redemocratização\nA Constituição de 1988 e a emancipação das cidadanias (analfabetos, indígenas, negros, jovens etc.)",
        "habilidades": ["EF09HI29", "EF09HI30", "EF09HI22", "EF09HI23"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "A história recente", "objetos":
        "A história recente do Brasil: transformações políticas, econômicas, sociais e culturais de 1989 aos dias atuais\nOs protagonismos da sociedade civil\nA questão da violência contra populações marginalizadas\nO Brasil e suas relações internacionais na era da globalização\nOs processos de descolonização na África e na Ásia\nO fim da Guerra Fria e o processo de globalização\nPolíticas econômicas na América Latina\nOs conflitos do século XXI e a questão do terrorismo\nPluralidades e diversidades identitárias na atualidade\nAs pautas dos povos indígenas no século XXI",
        "habilidades": ["EF09HI24", "EF09HI25", "EF09HI26", "EF09HI27", "EF09HI-VR1", "EF09HI31", "EF09HI32", "EF09HI33", "EF09HI34", "EF09HI35", "EF09HI36"]},
]

# Referencial Curricular de Geografia — extraído de RF_Geografia.pdf (04/09/2026).
# NORMALIZAÇÃO: o PDF original tinha alguns códigos com erro de digitação (ex:
# "EF06GEO2", "EF06GEO8", "EF06GEO9", "EF06GEO11") — corrigidos pro padrão oficial BNCC
# (EF06GE02, EF06GE08, EF06GE09, EF06GE11), inclusive confirmado por descrição idêntica
# repetida no próprio documento (EF06GEO11 e EF06GE11 tinham exatamente o mesmo texto).
REFERENCIAL_CURRICULAR_GEOGRAFIA = [
    {"ano": "6º ano", "trimestre": 1, "unidade": "O sujeito e seu lugar no mundo", "objetos":
        "Conceitos geográficos: Lugar, Paisagem, Espaço geográfico, Território, Região",
        "habilidades": ["EF06GE01", "EF06GE02"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Natureza, ambientes e qualidade de vida", "objetos":
        "Localização e orientação no espaço: pontos cardeais, coordenadas geográficas (paralelos/latitude, meridianos/longitude), movimentos da Terra (fusos horários)\nInterações das sociedades com a natureza e a biodiversidade",
        "habilidades": ["EF06GE11"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Conexões e escalas", "objetos":
        "Os movimentos do planeta e a circulação atmosférica\nA Terra: placas tectônicas, formação do relevo, agentes internos e externos, ação humana sobre o relevo",
        "habilidades": ["EF06GE03", "EF06GE05"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Formas de representação e pensamento espacial", "objetos":
        "Alfabetização Cartográfica: importância dos mapas, escalas, legendas, convenções cartográficas, análise de mapas, técnicas modernas",
        "habilidades": ["EF06GE08", "EF06GE09"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Conexões e escalas", "objetos":
        "Hidrosfera: Oceanos e Mares (salinidade, marés, correntes marítimas, tipos de mares); Águas Continentais (rios, bacias hidrográficas, aproveitamento econômico)\nAtmosfera: Clima e Tempo (previsão, fatores climáticos, zonas climáticas)",
        "habilidades": ["EF06GE04", "EF06GE03"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Natureza, ambientes e qualidade de vida", "objetos":
        "Consumo de recursos hídricos e uso das bacias hidrográficas no Brasil e no mundo\nA interferência humana na atmosfera: potencialização do efeito estufa e aquecimento global",
        "habilidades": ["EF06GE12", "EF06GE13"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Conexões e escalas", "objetos":
        "Biomas terrestres",
        "habilidades": ["EF06GE05"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Natureza, ambientes e qualidade de vida", "objetos":
        "A degradação ambiental resultante das atividades econômicas (queimadas, desmatamentos etc.)",
        "habilidades": ["EF06GE10", "EF06GE11"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Mundo do trabalho", "objetos":
        "Formas de apropriação e organização do espaço: extrativismo, agricultura, pecuária, indústria, comércio, turismo\nO trabalho humano transformando a natureza e o espaço",
        "habilidades": ["EF06GE06", "EF06GE07"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "Conexões e escalas", "objetos":
        "O Brasil e o Mundo: Localização, Extensão, Fusos Horários, formação do território brasileiro",
        "habilidades": ["EF07GE02", "EF07GE03"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Formas de representação e pensamento espacial", "objetos":
        "O Brasil e suas paisagens: regiões brasileiras (IBGE), diferenças entre regiões, regiões geoeconômicas, desigualdades socioespaciais e fluxos migratórios regionais e extrarregionais",
        "habilidades": ["EF07GE10", "EF07GE0VR"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Mundo do trabalho", "objetos":
        "A População brasileira: formação, indicadores populacionais, crescimento, diversidade étnico-cultural, distribuição e fluxos migratórios",
        "habilidades": ["EF07GE04", "EF07GE02"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Natureza, ambientes e qualidade de vida", "objetos":
        "Aspectos físicos do Brasil: relevo geral, climas do Brasil (áreas de predomínio, características, influência), vegetação (primitiva e atual)",
        "habilidades": ["EF07GE11", "EF07GE12"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Conexões e escalas", "objetos":
        "Hidrografia: potencial hídrico do país, principais bacias, degradação dos recursos hídricos, importância para populações ribeirinhas (Rio Paraíba do Sul e problemas socioambientais)",
        "habilidades": ["EF06GE04", "EF07GE0VR"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Conexões e escalas", "objetos":
        "A urbanização do espaço brasileiro: transformações nas paisagens das cidades, problemas urbanos (moradia, transporte, emprego, escolas)",
        "habilidades": ["EF07GE02"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Mundo do trabalho", "objetos":
        "A Geografia no Campo: atividades agropecuárias, degradação dos ecossistemas (desmatamento, queimadas), remanescentes quilombolas, reforma agrária, reservas indígenas\nA dinâmica da economia brasileira: atividades industriais, comércio, transportes e comunicações",
        "habilidades": ["EF06GE06", "EF06GE10", "EF07GE07", "EF07GE08"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "Conexões e escalas", "objetos":
        "Geopolítica e relações internacionais: Estado, Nação, Território, País, organizações internacionais (FMI, ONU, Banco Mundial); Guerra Fria\nDiferentes formas de regionalização: Primeiro/Segundo/Terceiro Mundo, desenvolvidos/subdesenvolvidos/em desenvolvimento, os BRICS",
        "habilidades": ["EF08GE05", "EF08GE06", "EF08GE09"]},
    {"ano": "8º ano", "trimestre": 1, "unidade": "O sujeito e seu lugar no mundo", "objetos":
        "População Mundial\nMigrações",
        "habilidades": ["EF08GE03", "EF08GE01", "EF08GE0VR"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Natureza, ambientes e qualidade de vida", "objetos":
        "Continente americano: divisões (América do Norte/Central/Sul, América Latina e Anglo-Saxônica)\nAspectos humanos do continente americano: povos nativos, herança cultural dos nativos e africanos, dominação europeia e formas de resistência",
        "habilidades": ["EF08GE23", "EF08GE20"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Mundo do trabalho", "objetos":
        "Aspectos físicos do continente americano: relevo, clima, hidrografia, vegetação",
        "habilidades": ["EF08GE15"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Conexões e escalas", "objetos":
        "Os processos de colonização\nAspectos econômicos do continente americano (extrativismo, atividades agropecuárias, indústria, comércio, comunicações)\nO domínio dos EUA na América Latina (político, econômico, tecnológico, cultural)\nConflito comercial entre EUA e China\nA integração regional no continente americano e o papel do Brasil",
        "habilidades": ["EF08GE08", "EF08GE07"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Natureza, ambientes e qualidade de vida", "objetos":
        "África: aspectos físicos (relevo, clima, hidrografia, vegetação)\nA descolonização e suas consequências: guerras civis, o Apartheid na África do Sul, aspectos econômicos e a questão ambiental",
        "habilidades": ["EF08GEVR", "EF08GE20"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Conexões e escalas", "objetos":
        "A África Pré-Colonial\nA colonização da África no século XIX: a partilha e a desestruturação das sociedades africanas",
        "habilidades": ["EF08GE05"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "Conexões e escalas", "objetos":
        "Socialismo e Capitalismo e suas características\nA Nova Ordem Mundial: fim da Guerra Fria, crise da URSS, mundo multipolar, revolução técnico-científica-informacional, globalização e a nova DIT",
        "habilidades": ["EF09GE06", "EF09GE05"]},
    {"ano": "9º ano", "trimestre": 1, "unidade": "Formas de representação e pensamento espacial", "objetos":
        "A Nova Ordem Mundial: principais fluxos da globalização, diferentes níveis de integração econômica",
        "habilidades": ["EF09GE14"]},
    {"ano": "9º ano", "trimestre": 1, "unidade": "Mundo do trabalho", "objetos":
        "Impactos do processo de industrialização na produção e circulação de produtos e culturas na Europa, Ásia e Oceania\nMudanças técnicas e científicas decorrentes da industrialização e as transformações no trabalho",
        "habilidades": ["EF09GE10", "EF09GE11"]},
    {"ano": "9º ano", "trimestre": 1, "unidade": "Natureza, ambientes e qualidade de vida", "objetos":
        "Europa: aspectos físicos (relevo, clima, hidrografia, vegetação) e determinantes histórico-geográficos da divisão Europa/Ásia",
        "habilidades": ["EF09GE07", "EF09GE16", "EF09GE17"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "O sujeito e seu lugar no mundo", "objetos":
        "Conflitos étnicos\nAspectos econômicos: formação e ampliação dos blocos econômicos, características da União Europeia, desenvolvimento econômico e degradação ambiental\nO Leste Europeu\nRússia",
        "habilidades": ["EF09GE01"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Conexões e escalas", "objetos":
        "Transformações territoriais na Europa, Ásia e Oceania: fronteiras, tensões, conflitos e múltiplas regionalidades\nCaracterísticas de países europeus, asiáticos e da Oceania\nÁsia: aspectos físicos e econômicos",
        "habilidades": ["EF09GE08", "EF09GE09", "EF09GE07"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Conexões e escalas", "objetos":
        "Países e regiões de destaque por peculiaridades socioeconômicas e políticas: China, Oriente Médio, Japão, Tigres Asiáticos, Índia",
        "habilidades": ["EF09GE08", "EF09GE09"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "O sujeito e seu lugar no mundo", "objetos":
        "Oceania: diferenças de paisagens e modos de viver de diferentes povos na Europa, Ásia e Oceania",
        "habilidades": ["EF09GE04", "EF09GE10"]},
]



# Referencial Curricular de Matemática — extraído de RF__Matematica.pdf (enviado por
# Felipe em 04/09/2026). O PDF trata as unidades temáticas de Matemática (Números,
# Álgebra, Geometria, Grandezas e medidas, Probabilidade e Estatística) em dois blocos
# separados por ano (Álgebra e Geometria), então quando a mesma unidade temática se
# repetia no mesmo ano/trimestre com objetos de conhecimento diferentes, os objetos
# foram unificados numa única linha (um por parágrafo), somando as habilidades BNCC
# de todos eles — mesmo padrão já usado nas outras disciplinas.
REFERENCIAL_CURRICULAR_MATEMATICA = [
    # ---------- 6º ANO ----------
    {"ano": "6º ano", "trimestre": 1, "unidade": "Números", "objetos":
        "Sistema de numeração decimal; características, leitura, escrita e comparação de números naturais e de números racionais representados na forma decimal.\n"
        "Operações (adição, subtração, multiplicação, divisão e potenciação) com números naturais. Raiz quadrada de números naturais. Divisão euclidiana.\n"
        "Aproximação de números para múltiplos de potências de 10.\n"
        "Fluxograma para determinar a paridade de um número natural. Múltiplos e divisores de um número natural. Números primos e compostos.\n"
        "Frações: significados (parte/todo, quociente), equivalência, comparação, adição e subtração; cálculo da fração de um número natural.",
        "habilidades": ["EF06MA01", "EF06MA02", "EF06MA03", "EF06MA12", "EF06MA04", "EF06MA05", "EF06MA06",
                        "EF06MA07", "EF06MA08", "EF06MA09", "EF06MA10"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Grandezas e medidas", "objetos":
        "Ângulos: noção, usos e medida",
        "habilidades": ["EF06MA25", "EF06MA26", "EF06MA27"]},
    {"ano": "6º ano", "trimestre": 1, "unidade": "Geometria", "objetos":
        "Polígonos: classificações quanto ao número de vértices, às medidas de lados e ângulos e ao paralelismo e perpendicularismo dos lados\n"
        "Construção de retas paralelas e perpendiculares, fazendo uso de réguas, esquadros e softwares",
        "habilidades": ["EF06MA18", "EF06MA19", "EF06MA20", "EF06MA22", "EF06MA23"]},

    {"ano": "6º ano", "trimestre": 2, "unidade": "Números", "objetos":
        "Operações (adição, subtração, multiplicação, divisão e potenciação) com números racionais. Raiz quadrada de números racionais positivos.\n"
        "Cálculo de porcentagens por meio de estratégias diversas, sem fazer uso da \"regra de três\"",
        "habilidades": ["EF06MA11", "EF06MA13"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Probabilidade e Estatística", "objetos":
        "Cálculo de probabilidade como a razão entre o número de resultados favoráveis e o total de resultados possíveis em um espaço amostral equiprovável\n"
        "Cálculo de probabilidade por meio de muitas repetições de um experimento (frequências de ocorrências e probabilidade frequentista)",
        "habilidades": ["EF06MA30"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Álgebra", "objetos":
        "Problemas que tratam da partição de um todo em duas partes desiguais, envolvendo razões entre as partes e entre uma das partes e o todo",
        "habilidades": ["EF06MA15"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Geometria", "objetos":
        "Plano cartesiano: associação dos vértices de um polígono a pares ordenados\n"
        "Construção de figuras semelhantes: ampliação e redução de figuras planas em malhas quadriculadas",
        "habilidades": ["EF06MA16", "EF06MA21"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Grandezas e medidas", "objetos":
        "Perímetro de um quadrado como grandeza proporcional à medida do lado\n"
        "Plantas baixas e vistas aéreas",
        "habilidades": ["EF06MA29", "EF06MA28"]},

    {"ano": "6º ano", "trimestre": 3, "unidade": "Álgebra", "objetos":
        "Propriedades da Igualdade",
        "habilidades": ["EF06MA14"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Probabilidade e Estatística", "objetos":
        "Leitura e interpretação de tabelas e gráficos (de colunas ou barras simples ou múltiplas) referentes a variáveis categóricas e variáveis numéricas\n"
        "Coleta de dados, organização e registro. Construção de diferentes tipos de gráficos para representá-los e interpretação das informações\n"
        "Diferentes tipos de representação de informações: gráficos e fluxogramas",
        "habilidades": ["EF06MA31", "EF06MA32", "EF06MA33", "EF06MA34"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Grandezas e medidas", "objetos":
        "Problemas sobre medidas envolvendo grandezas como comprimento, massa, tempo, temperatura, área, capacidade e volume.",
        "habilidades": ["EF06MA24"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Geometria", "objetos":
        "Prismas e pirâmides: planificações e relações entre seus elementos (vértices, faces e arestas)",
        "habilidades": ["EF06MA17"]},

    # ---------- 7º ANO ----------
    {"ano": "7º ano", "trimestre": 1, "unidade": "Números", "objetos":
        "Múltiplos e divisores de um número natural\n"
        "Números inteiros: usos, história, ordenação, associação com pontos da reta numérica e operações\n"
        "Fração e seus significados: como parte de inteiros, resultado da divisão, razão e operador.\n"
        "Números racionais na representação fracionária e na decimal: usos, ordenação e associação com pontos da reta numérica e operações.\n"
        "Cálculo de porcentagens e de acréscimos e decréscimos simples",
        "habilidades": ["EF07MA01", "EF07MA03", "EF07MA04", "EF07MA05", "EF07MA06", "EF07MA07", "EF07MA08",
                        "EF07MA09", "EF07MA10", "EF07MA11", "EF07MA12", "EF07MA02"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Geometria", "objetos":
        "Transformações geométricas de polígonos no plano cartesiano: multiplicação das coordenadas por um número inteiro e obtenção de simétricos em relação aos eixos e à origem\n"
        "Simetrias de translação, rotação e reflexão\n"
        "Relações entre os ângulos formados por retas paralelas intersectadas por uma transversal",
        "habilidades": ["EF07MA19", "EF07MA20", "EF07MA21", "EF07MA23"]},
    {"ano": "7º ano", "trimestre": 1, "unidade": "Grandezas e medidas", "objetos":
        "A circunferência como lugar geométrico",
        "habilidades": ["EF07MA22"]},

    {"ano": "7º ano", "trimestre": 2, "unidade": "Álgebra", "objetos":
        "Linguagem algébrica: variável e incógnita\n"
        "Equivalência de expressões algébricas: identificação da regularidade de uma sequência numérica\n"
        "Equações polinomiais do 1o grau\n"
        "Problemas envolvendo grandezas diretamente proporcionais e grandezas inversamente proporcionais",
        "habilidades": ["EF07MA13", "EF07MA14", "EF07MA15", "EF07MA16", "EF07MA18", "EF07MA17"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Geometria", "objetos":
        "Triângulos: construção, condição de existência e soma das medidas dos ângulos internos.\n"
        "Polígonos regulares: quadrado e triângulo equilátero",
        "habilidades": ["EF07MA24", "EF07MA25", "EF07MA26", "EF07MA27", "EF07MA28"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Grandezas e medidas", "objetos":
        "Problemas envolvendo medições\n"
        "Cálculo de volume de blocos retangulares, utilizando unidades de medida convencionais mais usuais",
        "habilidades": ["EF07MA29", "EF07MA30"]},

    {"ano": "7º ano", "trimestre": 3, "unidade": "Probabilidade e estatística", "objetos":
        "Experimentos aleatórios: espaço amostral e estimativa de probabilidade por meio de frequência de ocorrências\n"
        "Estatística: média aritmética simples, média aritmética ponderada e amplitude de um conjunto de dados.\n"
        "Pesquisa amostral e pesquisa censitária. Planejamento de pesquisa, coleta e organização dos dados, construção de tabelas e gráficos e interpretação das informações\n"
        "Gráficos de setores: interpretação, pertinência e construção para representar conjunto de dados.",
        "habilidades": ["EF07MA34", "EF07MA35", "EF07MA36", "EF07MA37"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Grandezas e medidas", "objetos":
        "Equivalência de área de figuras planas: cálculo de áreas de figuras que podem ser decompostas por outras áreas, cujas áreas podem ser facilmente determinadas como triângulos e quadriláteros.\n"
        "Medida do comprimento da circunferência",
        "habilidades": ["EF07MA31", "EF07MA32", "EF07MA33"]},

    # ---------- 8º ANO ----------
    {"ano": "8º ano", "trimestre": 1, "unidade": "Números", "objetos":
        "Potenciação e radiciação\n"
        "Notação Científica\n"
        "Dízimas periódicas: fração geratriz\n"
        "Variação de grandezas: diretamente proporcionais, inversamente proporcionais ou não proporcionais\n"
        "Porcentagens",
        "habilidades": ["EF08MA02", "EF08MA01", "EF08MA05", "EF08MA12", "EF08MA13", "EF08MA04"]},
    {"ano": "8º ano", "trimestre": 1, "unidade": "Geometria", "objetos":
        "Congruência de triângulos e demonstrações de propriedades de quadriláteros\n"
        "Construções geométricas: ângulos de 90º, 60º, 45º e 30º e polígonos regulares\n"
        "Mediatriz e bissetriz como lugares geométricos: construção e problemas",
        "habilidades": ["EF08MA14", "EF08MA15", "EF08MA16", "EF08MA17"]},

    {"ano": "8º ano", "trimestre": 2, "unidade": "Álgebra", "objetos":
        "Sequências recursivas e não recursivas\n"
        "Valor numérico de expressões algébricas\n"
        "Sistema de equações polinomiais de 1º grau: resolução algébrica e representação no plano cartesiano\n"
        "Associação de uma equação linear de 1º grau a uma reta no plano cartesiano\n"
        "Equação polinomial de 2º grau do tipo ax2 = b",
        "habilidades": ["EF08MA10", "EF08MA11", "EF08MA06", "EF08MA08", "EF08MA07", "EF08MA09"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Geometria", "objetos":
        "Transformações geométricas: simetrias de translação, reflexão e rotação\n"
        "Área de figuras planas. Área do círculo e comprimento de sua circunferência",
        "habilidades": ["EF08MA18", "EF08MA19"]},

    {"ano": "8º ano", "trimestre": 3, "unidade": "Probabilidade e estatística", "objetos":
        "O princípio multiplicativo da contagem\n"
        "Soma das probabilidades de todos os elementos de um espaço amostral\n"
        "Gráficos de barras, colunas, linhas ou setores e seus elementos constitutivos e adequação para determinado conjunto de dados\n"
        "Organização dos dados de uma variável contínua em classes\n"
        "Medidas de tendência central e de dispersão\n"
        "Pesquisas censitária ou amostral. Planejamento e execução de pesquisa amostral",
        "habilidades": ["EF08MA03", "EF08MA22", "EF08MA23", "EF08MA24", "EF08MA25", "EF08MA26", "EF08MA27"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Grandezas e medidas", "objetos":
        "Volume do cubo, do paralelepípedo e do cilindro reto. Medidas de capacidade",
        "habilidades": ["EF08MA20", "EF08MA21"]},

    # ---------- 9º ANO ----------
    {"ano": "9º ano", "trimestre": 1, "unidade": "Números", "objetos":
        "Necessidade dos números reais para medir qualquer segmento de reta. Números irracionais: reconhecimento e localização de alguns na reta numérica\n"
        "Potências com expoentes negativos e fracionários\n"
        "Números reais: notação científica e problemas\n"
        "Porcentagens: problemas que envolvem cálculo de percentuais sucessivos",
        "habilidades": ["EF09MA01", "EF09MA02", "EF09MA03", "EF09MA04", "EF09MA05"]},
    {"ano": "9º ano", "trimestre": 1, "unidade": "Geometria", "objetos":
        "Retas paralelas cortadas por transversais: teoremas de proporcionalidade e verificações experimentais\n"
        "Semelhança de triângulos\n"
        "Teorema de Pitágoras: verificações experimentais e demonstração. Relações métricas no triângulo retângulo",
        "habilidades": ["EF09MA14", "EF09MA12", "EF09MA13"]},

    {"ano": "9º ano", "trimestre": 2, "unidade": "Álgebra", "objetos":
        "Razão entre grandezas de espécies diferentes. Expressões algébricas: fatoração e produtos notáveis\n"
        "Grandezas diretamente proporcionais e grandezas inversamente proporcionais\n"
        "Resolução de equações polinomiais do 2o grau por meio de fatorações e por meio da fórmula resolutiva de Bhaskara.\n"
        "Funções: representações numérica, algébrica e gráfica",
        "habilidades": ["EF09MA07", "EF09MA08", "EF09MA09", "EF09MA06"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Geometria", "objetos":
        "Distância entre pontos no plano cartesiano\n"
        "Demonstrações de relações entre os ângulos formados por retas paralelas intersectadas por uma transversal\n"
        "Vistas ortogonais de figuras espaciais",
        "habilidades": ["EF09MA16", "EF09MA10", "EF09MA17"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Grandezas e medidas", "objetos":
        "Volume de prismas e cilindros",
        "habilidades": ["EF09MA19"]},

    {"ano": "9º ano", "trimestre": 3, "unidade": "Probabilidade e estatística", "objetos":
        "Análise de probabilidade de eventos aleatórios: eventos dependentes e independentes\n"
        "Análise de gráficos divulgados pela mídia: elementos que podem induzir a erros de leitura ou de interpretação\n"
        "Leitura, interpretação e representação de dados de pesquisa expressos em tabelas de dupla entrada, gráficos de colunas simples e agrupadas, gráficos de barras e de setores e gráficos pictóricos\n"
        "Planejamento e execução de pesquisa amostral e apresentação de relatório.",
        "habilidades": ["EF09MA20", "EF09MA21", "EF09MA22", "EF09MA23"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Geometria", "objetos":
        "Unidades de medida para medir distâncias muito grandes e muito pequenas. Unidades de medida utilizadas na informática\n"
        "Relações entre arcos e ângulos na circunferência de um círculo\n"
        "Polígonos regulares",
        "habilidades": ["EF09MA18", "EF09MA11", "EF09MA15"]},
]


# Referencial Curricular de Língua Inglesa — extraído de RF__Língua_Inglesa.pdf (enviado
# por Felipe em 04/09/2026). Diferente das outras disciplinas, o PDF organiza a maior
# parte do conteúdo por EIXO (Oralidade, Leitura, Escrita, Dimensão Intercultural) e
# marca essas seções como valendo para "1º, 2º e 3º Trimestres" ao mesmo tempo — só o
# eixo "Conhecimentos Específicos" (léxico/gramática) é dividido por trimestre. Para
# manter o mesmo modelo de banco usado nas outras disciplinas (uma linha por
# ano+trimestre+unidade), essas seções dos 4 primeiros eixos foram DUPLICADAS nos 3
# trimestres (o conteúdo é idêntico nos três) — assim elas aparecem como sugestão do
# Referencial Curricular independente do trimestre que o professor estiver planejando.
# Já o eixo "Estudo do léxico/Gramática" tem um bloco diferente por trimestre, como no
# PDF original. Usa o nome de disciplina "Inglês" para bater com o já usado no resto do
# sistema (boletim, e-cidade etc.), embora o PDF chame a disciplina de "Língua Inglesa".

_ING_ORALIDADE_INTERACAO = {
    "6º ano": ("Construção de laços afetivos e convívio social\n"
               "Funções e usos da língua inglesa em sala de aula (Classroom language)",
               ["EF06LI01", "EF06LI02", "EF06LI03"]),
    "7º ano": ("Funções e usos da língua inglesa: convivência e colaboração em sala de aula\n"
               "Práticas investigativas",
               ["EF07LI01", "EF07LI02"]),
    "8º ano": ("Negociação de sentidos (mal-entendidos no uso da língua inglesa e conflito de opiniões)\n"
               "Usos de recursos linguísticos e paralinguísticos no intercâmbio oral",
               ["EF08LI01", "EF08LI02"]),
    "9º ano": ("Funções e usos da língua inglesa: persuasão",
               ["EF09LI01"]),
}
_ING_ORALIDADE_COMPREENSAO = {
    "6º ano": ("Estratégias de compreensão de textos orais: palavras cognatas e pistas do contexto discursivo",
               ["EF06LI04"]),
    "7º ano": ("Estratégias de compreensão de textos orais: conhecimentos prévios\n"
               "Compreensão de textos orais de cunho descritivo ou narrativo",
               ["EF07LI03", "EF07LI04"]),
    "8º ano": ("Estratégias de compreensão de textos orais: conhecimentos prévios",
               ["EF08LI03"]),
    "9º ano": ("Compreensão de textos orais, multimodais, de cunho argumentativo",
               ["EF09LI02", "EF09LI03"]),
}
_ING_ORALIDADE_PRODUCAO = {
    "6º ano": ("Produção de textos orais, com a mediação do professor",
               ["EF06LI01", "EF06LI02"]),
    "7º ano": ("Produção de textos orais, com mediação do professor",
               ["EF07LI05"]),
    "8º ano": ("Produção de textos orais com autonomia",
               ["EF08LI04"]),
    "9º ano": ("Produção de textos orais com autonomia",
               ["EF09LI04"]),
}
_ING_LEITURA_ESTRATEGIAS = {
    "6º ano": ("Hipóteses sobre a finalidade de um texto\n"
               "Compreensão geral e específica: leitura rápida (skimming, scanning)",
               ["EF06LI07", "EF06LI08", "EF06LI09"]),
    "7º ano": ("Compreensão geral e específica: leitura rápida (skimming, scanning)\n"
               "Construção do sentido global do texto",
               ["EF07LI06", "EF07LI07", "EF07LI08"]),
    "8º ano": ("Construção de sentidos por meio de inferências e reconhecimento de implícitos",
               ["EF08LI05"]),
    "9º ano": ("Recursos de persuasão\n"
               "Recursos de argumentação",
               ["EF09LI05", "EF09LI06", "EF09LI07"]),
}
_ING_LEITURA_PRATICAS = {
    "6º ano": ("Práticas de leitura e construção de repertório lexical", "Construção de repertório lexical e autonomia leitora",
               ["EF06LI10", "EF06LI11"]),
    "7º ano": ("Práticas de leitura e construção de repertório lexical", "Objetivos de leitura\nLeitura de textos digitais para estudo",
               ["EF07LI09", "EF07LI10"]),
    "8º ano": ("Práticas de leitura e fruição", "Leitura de textos de cunho artístico/literário",
               ["EF08LI06", "EF08LI07"]),
    "9º ano": ("Práticas de leitura e novas tecnologias", "Informações em ambientes virtuais",
               ["EF09LI08"]),
}
_ING_LEITURA_ATITUDES = {
    "6º ano": ("Atitudes e disposições favoráveis do leitor", "Partilha de leitura, com mediação do professor",
               ["EF06LI12"]),
    "7º ano": ("Atitudes e disposições favoráveis do leitor", "Partilha de leitura",
               ["EF07LI11"]),
    "8º ano": ("Avaliação dos textos lidos", "Reflexão pós-leitura",
               ["EF08LI08"]),
    "9º ano": ("Avaliação dos textos lidos", "Reflexão pós-leitura",
               ["EF09LI09"]),
}
_ING_ESCRITA_PRE = {
    "6º ano": ("Estratégias de escrita: pré-escrita", "Planejamento do texto: brainstorming\nPlanejamento do texto: organização de ideias",
               ["EF06LI13", "EF06LI14"]),
    "7º ano": ("Estratégias de escrita: pré-escrita", "Pré-escrita: planejamento de produção escrita, com mediação do professor\n"
               "Escrita: organização em parágrafos ou tópicos, com mediação do professor",
               ["EF07LI12", "EF07LI13"]),
    "8º ano": ("Estratégias de escrita: escrita e pós-escrita", "Revisão de textos com a mediação do professor",
               ["EF08LI09", "EF08LI10"]),
    "9º ano": ("Estratégias de escrita", "Escrita: construção da argumentação\nEscrita: construção da persuasão",
               ["EF09LI10", "EF09LI11"]),
}
_ING_ESCRITA_PRATICAS = {
    "6º ano": ("Produção de textos escritos, em formatos diversos, com a mediação do professor",
               ["EF06LI15"]),
    "7º ano": ("Produção de textos escritos, em formatos diversos, com mediação do professor",
               ["EF07LI14"]),
    "8º ano": ("Produção de textos escritos com mediação do professor/colegas",
               ["EF08LI11"]),
    "9º ano": ("Produção de textos escritos, com mediação do professor/colegas",
               ["EF09LI12"]),
}
_ING_INTERCULTURAL_1 = {
    "6º ano": ("A língua inglesa no mundo", "Países que têm a língua inglesa como língua materna e/ou oficial",
               ["EF06LI24"]),
    "7º ano": ("A língua inglesa no mundo", "A língua inglesa como língua global na sociedade contemporânea",
               ["EF07LI21"]),
    "8º ano": ("Manifestações culturais", "Construção de repertório artístico-cultural",
               ["EF08LI18"]),
    "9º ano": ("A língua inglesa no mundo", "Expansão da língua inglesa: contexto histórico\n"
               "A língua inglesa e seu papel no intercâmbio científico, econômico e político",
               ["EF09LI17", "EF09LI18"]),
}
_ING_INTERCULTURAL_2 = {
    "6º ano": ("A língua inglesa no cotidiano da sociedade brasileira/comunidade", "Presença da língua inglesa no cotidiano",
               ["EF06LI25", "EF06LI26"]),
    "7º ano": ("Comunicação intercultural", "Variação linguística",
               ["EF07LI22", "EF07LI23"]),
    "8º ano": ("Comunicação intercultural", "Impacto de aspectos culturais na comunicação",
               ["EF08LI19", "EF08LI20"]),
    "9º ano": ("Comunicação intercultural", "Construção de identidades no mundo globalizado",
               ["EF09LI19"]),
}
_ING_LEXICO_GRAMATICA = {
    "6º ano": {
        1: ("Cognates; Family Members; Greetings, Leave Takings, and Introductions; Countries, Nationalities, and "
            "Languages; Cardinal Numbers (1-100); Telling the Time; Interrogatives – WH Questions; Subject Pronouns; "
            "Forms of Address; Verb To Be – Present Tense (Affirmative Form)",
            ["EF06LI16", "EF06LI17", "EF06LI18"]),
        2: ("School Objects and School Subjects; People at School; Days of the Week; Verb To Be – Present Tense "
            "(Interrogative and Negative Forms); Possessive Adjectives; Imperative; Possessive Case",
            ["EF06LI17", "EF06LI18", "EF06LI19", "EF06LI21", "EF06LI22", "EF06LI23"]),
        3: ("Physical Activities; Sports and Free-Time Activities; Animals; Colors; Daily Routine; Simple Present "
            "Tense (Routine); Present Continuous Tense (Affirmative, Interrogative, and Negative Forms); Adverbs of "
            "Frequency; Definite and Indefinite Articles; Plural Forms of Nouns",
            ["EF06LI16", "EF06LI17", "EF06LI19", "EF06LI20"]),
    },
    "7º ano": {
        1: ("Means of Transportation; Giving Directions; Age-Appropriate Activities (Leisure Activities); Cardinal "
            "Numbers (1–100); Telling the Time; Ordinal Numbers (1st–31st); Prepositions (in, on, at, next to, "
            "under, between, behind, in front of); Demonstrative Pronouns (This/That – These/Those); Interrogatives "
            "– WH Questions; Adjectives; Modal Verbs: Can/Could (Abilities and Possibilities)",
            ["EF06LI17", "EF07LI15", "EF07LI20"]),
        2: ("Parts of the Body; Clothes; Movie Genres; Adjectives to Describe Movies and Characters; Same Words, "
            "Different Meanings (polissemia); Verb To Be – Present Tense (Review); Present Continuous Tense "
            "(Affirmative, Negative, and Interrogative Forms); Verb To Be – Past Tense; There To Be – Present and "
            "Past Tenses; Object Pronouns; Linking Words",
            ["EF06LI17", "EF07LI15", "EF07LI17", "EF07LI18", "EF07LI19"]),
        3: ("Personality Adjectives; Dates (Months of the Year); Parts of the House; House Items; Describing Houses "
            "and Rooms (Using Adjectives); Pets; Past Continuous Tense; Simple Past Tense (Regular and Irregular "
            "Verbs); Prepositions of Time and Place: in, on, at; Simple Past and Past Continuous (Review and "
            "Contrast); Subject Pronouns vs. Object Pronouns",
            ["EF06LI17", "EF07LI15", "EF07LI18"]),
    },
    "8º ano": {
        1: ("Healthy food; Cooking Techniques and Measurements; Countable and Uncountable Nouns; Quantifiers; Some, "
            "Any, Much, Many, A Lot Of",
            ["EF06LI17", "EF08LI18", "EF08LI16"]),
        2: ("Physical Appearance; Adjectives Describing Personality and Character; Adjectives Describing Places; "
            "The World of Music; Pronouns; Adjectives and Their Order; Comparatives and Superlatives; Relative "
            "Pronouns; Prefixes and Suffixes",
            ["EF06LI17", "EF08LI18", "EF08LI08", "EF08LI15", "EF08LI17", "EF08LI13"]),
        3: ("The Environment; Natural Hazards; Travel Vocabulary; Expressions of Time and Probability; Verbs in the "
            "Future: Will / Going to; Adverbs of time, Frequency, and Place in the Future and Simple Past",
            ["EF06LI17", "EF08LI18", "EF08LI12", "EF08LI14", "EF08LI04"]),
    },
    "9º ano": {
        1: ("Internet Language; Use of Internet Slang; Health Issues; Interrogatives – WH Questions (Review); "
            "Phrasal Verbs; Modal Verbs (Should, Must, Have To, May, Might); Adjectives (Review)",
            ["EF06LI17", "EF09LI12", "EF09LI13", "EF09LI16"]),
        2: ("Environmental Problems; Environmentally Friendly Attitudes; Traffic and Transportation; Review of "
            "Simple Present, Simple Past, and Future Tenses; First and Second Conditionals",
            ["EF06LI17", "EF09LI02", "EF09LI03", "EF09LI12", "EF09LI15"]),
        3: ("Occupations; Food and Services; Modal and Phrasal Verbs (Review); Question Tags; Linking Words; "
            "Connectors",
            ["EF06LI17", "EF09LI05", "EF09LI16", "EF09LI14"]),
    },
}


def _montar_referencial_ingles():
    """Monta a lista final combinando os eixos (duplicados nos 3 trimestres) com o eixo
    Conhecimentos Específicos (um bloco distinto por trimestre)."""
    blocos = []
    for ano in ["6º ano", "7º ano", "8º ano", "9º ano"]:
        for trimestre in (1, 2, 3):
            obj, hab = _ING_ORALIDADE_INTERACAO[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": "Interação discursiva",
                            "objetos": obj, "habilidades": hab})
            obj, hab = _ING_ORALIDADE_COMPREENSAO[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": "Compreensão oral",
                            "objetos": obj, "habilidades": hab})
            obj, hab = _ING_ORALIDADE_PRODUCAO[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": "Produção oral",
                            "objetos": obj, "habilidades": hab})
            obj, hab = _ING_LEITURA_ESTRATEGIAS[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": "Estratégias de leitura",
                            "objetos": obj, "habilidades": hab})
            unidade, obj, hab = _ING_LEITURA_PRATICAS[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": unidade,
                            "objetos": obj, "habilidades": hab})
            unidade, obj, hab = _ING_LEITURA_ATITUDES[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": unidade,
                            "objetos": obj, "habilidades": hab})
            unidade, obj, hab = _ING_ESCRITA_PRE[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": unidade,
                            "objetos": obj, "habilidades": hab})
            obj, hab = _ING_ESCRITA_PRATICAS[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": "Práticas de escrita",
                            "objetos": obj, "habilidades": hab})
            unidade, obj, hab = _ING_INTERCULTURAL_1[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": unidade,
                            "objetos": obj, "habilidades": hab})
            unidade, obj, hab = _ING_INTERCULTURAL_2[ano]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": unidade,
                            "objetos": obj, "habilidades": hab})
            obj, hab = _ING_LEXICO_GRAMATICA[ano][trimestre]
            blocos.append({"ano": ano, "trimestre": trimestre, "unidade": "Estudo do léxico / Gramática",
                            "objetos": obj, "habilidades": hab})
    return blocos


REFERENCIAL_CURRICULAR_INGLES = _montar_referencial_ingles()



# Referencial Curricular de Língua Portuguesa — extraído de RF_Língua_Portuguesa.pdf
# (enviado por Felipe em 04/09/2026). Diferente das outras disciplinas, este PDF organiza
# o conteúdo em 3 grandes eixos (Gramática/Análise Linguística, Leitura, Produção de
# Texto), cada um cruzando os 4 campos de atuação da BNCC de Língua Portuguesa
# (Artístico-Literário, Jornalístico-Midiático, Atuação na Vida Pública, Práticas de
# Estudo e Pesquisa) dentro do mesmo bloco de trimestre — o PDF não separa por campo,
# então os 3 eixos foram usados como "unidade_tematica" (uma linha por ano+trimestre+
# eixo). O campo "objetos_conhecimento" reúne os gêneros/tópicos listados com marcador
# "•" no PDF (ortografia, gêneros textuais, tópicos gramaticais etc.); as habilidades
# BNCC são as citadas em cada bloco (muitas compartilhadas entre os 4 campos, como
# EF69LP55/EF69LP56, que valem para qualquer campo de atuação).
REFERENCIAL_CURRICULAR_PORTUGUES = [
    # =================== GRAMÁTICA (Análise Linguística/Semiótica) ===================
    {"ano": "6º ano", "trimestre": 1, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Comunicação e linguagem.\nLinguagem verbal, não verbal e mista.\nElementos da comunicação.\n"
        "Fonética e fonologia (fonema x letra, encontros consonantais e vocálicos, dígrafos).\nVariação linguística.\n"
        "Sinonímia e antonímia.\nSemântica (Hiperonímia e Hiponímia – como mecanismo de coesão).\n"
        "Ortografia (Mas/ Mais/Más).\nTipos de frase / pontuação.",
        "habilidades": ["EF69LP56", "EF69LP55", "EF06LP03", "EF67LP34", "EF06LP12", "EF67LP32", "EF67LP33", "EF67LP38"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Substantivo (classificação, gênero, número e grau).\nArtigo (Identificação e valor semântico).\n"
        "Adjetivo (gênero, número e grau; alteração de sentido – Ordem dos substantivos e dos adjetivos).\n"
        "Numeral (emprego e valor semântico).\nOrtografia mal/mau, há/a.\nInterjeição.\n"
        "Regras de acentuação gráfica (regras gerais).\nUso do hífen.",
        "habilidades": ["EF06LP04", "EF06LP06", "EF67LP32", "EF69LP56", "EF67LP35"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Verbo: Formação dos tempos verbais.\nModos: Indicativo, Subjuntivo e Imperativo.\nFormas Nominais.\n"
        "Pronomes (pessoais, demonstrativos, possessivos, indefinidos e interrogativos – identificação e valor "
        "semântico – pronominalização: retos e oblíquos – mecanismo de coesão).\n"
        "Ortografia (uso dos porquês e uso do G e J).",
        "habilidades": ["EF06LP04", "EF06LP05", "EF06LP06", "EF06LP08", "EF06LP09", "EF06LP10", "EF06LP11",
                        "EF69LP56", "EF67LP32"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Revisão das classes gramaticais (substantivo, adjetivo, artigo, numeral e pronome).\nAdjunto adnominal.\n"
        "Revisão de verbo (Modos Imperativo, Subjuntivo, Indicativo).\n"
        "Verbo e sua estrutura (conjugação, verbos regulares e irregulares, flexão, grafia de verbos irregulares – "
        "tem/têm etc.).\nAdvérbio.\nPreposição (essenciais e acidentais – valor semântico).\n"
        "Conjunções (valor semântico).\nOrtografia (uso do X e do CH).",
        "habilidades": ["EF07LP06", "EF07LP08", "EF07LP12", "EF07LP13", "EF69LP54", "EF07LP04", "EF07LP05",
                        "EF07LP10", "EF69LP17", "EF69LP28", "EF07LP09", "EF69LP56", "EF07LP11", "EF67LP36",
                        "EF69LP18", "EF67LP32"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Tipos de predicados.\nVerbos de ação e de ligação (foco no predicado nominal e verbo de ligação).\n"
        "Predicativo do sujeito.\nTransitividade verbal (retomar preposições).\nComplementos verbais.\n"
        "Ortografia (uso do C, Ç, S, SS, SC, SÇ, XC).",
        "habilidades": ["EF07LP07", "EF69LP55", "EF07LP08", "EF67LP26", "EF67LP32"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Estrutura e processo de formação das palavras.\nFrase, oração e período / pontuação.\n"
        "Sujeito (tipos de sujeito).\nOrtografia (uso do S, Z, X).",
        "habilidades": ["EF07LP03", "EF67LP34", "EF67LP35", "EF07LP04", "EF07LP10", "EF67LP33", "EF07LP07", "EF67LP32"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Revisão das funções sintáticas (termos essenciais e integrantes da oração).\nRevisão (tipos de predicado).\n"
        "Aposto e vocativo.\nPredicativo do sujeito e do objeto.\nAdjunto adnominal do objeto.\n"
        "Complemento nominal (apresentar a diferença entre complemento nominal x objeto indireto x adjunto "
        "adnominal).\nOrtografia (uso do S e Z nas terminações ES / ESA, EZ / EZA).\n"
        "Pontuação do período simples e composto.",
        "habilidades": ["EF08LP07", "EF08LP06", "EF69LP55", "EF08LP09", "EF69LP56", "EF08LP04"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Adjunto adverbial.\nSemântica (polissemia, ambiguidade, sinonímia, antonímia, hiponímia, hiperonímia, "
        "paronímia e homonímia).\nVozes verbais / Agente da passiva.\nGrafia dos verbos abundantes.",
        "habilidades": ["EF08LP10", "EF08LP16", "EF69LP17", "EF69LP56", "EF08LP08", "EF08LP14", "EF89LP16"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Conotação e Denotação.\nFiguras de linguagem.\n"
        "Conjunções coordenativas (uso e valor semântico)/Período composto por coordenação/Orações coordenadas.\n"
        "Concordância verbal e nominal (noções).\nOrtografia (uso dos porquês).",
        "habilidades": ["EF69LP55", "EF08LP14", "EF08LP15", "EF69LP18", "EF08LP13", "EF08LP11", "EF08LP04", "EF89LP29"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Revisão dos termos da oração.\nRevisão das orações coordenadas.\nOrações subordinadas substantivas.\n"
        "Pronome relativo (função sintática).\nOrações subordinadas adjetivas (valor semântico da vírgula).\n"
        "Ortografia (uso de este, esse, aquele e variações).",
        "habilidades": ["EF09LP04", "EF09LP05", "EF09LP06", "EF09LP08", "EF09LP11", "EF09LP09", "EF69LP55", "EF69LP56"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Concordância nominal (casos relevantes).\nOrações subordinadas adverbiais.\nOrações reduzidas.\n"
        "Colocação pronominal.\nOrtografia (uso de Onde/Aonde; Se não/Senão; Eu/Mim; Trás/Traz).",
        "habilidades": ["EF09LP04", "EF09LP08", "EF09LP11", "EF09LP10", "EF69LP56"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Análise Linguística/Semiótica (Gramática)", "objetos":
        "Concordância verbal (casos relevantes).\n"
        "Ortografia (A fim/Afim; Ao invés de/Em vez de; A par/Ao par; Ao encontro de/De encontro a).\n"
        "Regência verbal e nominal.\nCrase.\nFormação de palavras (revisão).\nFonética e Fonologia (revisão).\n"
        "Figuras de sintaxe (elipse / zeugma / silepse / hipérbato ou inversão / pleonasmo / assíndeto / "
        "polissíndeto / anáfora / anacoluto).",
        "habilidades": ["EF09LP04", "EF09LP07", "EF09LP12", "EF69LP40", "EF69LP56", "EF89LP30", "EF89LP37"]},

    # =================== LEITURA ===================
    {"ano": "6º ano", "trimestre": 1, "unidade": "Leitura", "objetos":
        "Lenda x Mito (trabalhar a figura de linguagem Personificação).\n"
        "Contos populares (contos de fadas e/ou contos maravilhosos observando: tipos de discurso e elementos "
        "da narrativa).\nNarrativa de aventura (paradidático).\nRomance / Novela / Antologia de crônicas ou contos.\n"
        "Provérbios e ditos populares.",
        "habilidades": ["EF67LP27", "EF67LP28", "EF69LP44", "EF69LP46", "EF69LP47", "EF69LP48", "EF69LP53", "EF69LP54"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Leitura", "objetos":
        "Relato pessoal.\nAutobiografia.\nDiário.\nReportagem.\nCampanha publicitária (propaganda - slogan - "
        "anúncio).\nBlog.",
        "habilidades": ["EF06LP01", "EF06LP02", "EF67LP03", "EF67LP04", "EF67LP06", "EF69LP03", "EF67LP02", "EF69LP02", "EF69LP04"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Leitura", "objetos":
        "Carta do leitor.\nCarta pessoal.\nE-mail.\nArtigo de divulgação científica.\n"
        "Verbete (dicionário e enciclopédico).\nResenha.",
        "habilidades": ["EF67LP05", "EF67LP16", "EF67LP18", "EF69LP31", "EF67LP20", "EF67LP26", "EF69LP29",
                        "EF69LP32", "EF69LP34", "EF69LP45"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "Leitura", "objetos":
        "Cordel x poesia trovadoresca (noções de versificação).\n"
        "Figuras de linguagem (metáfora, ironia, assonância, aliteração, sinestesia).\n"
        "Conto / Crônica de humor (leitura dramatizada / tipos de discurso e elementos da narrativa).\n"
        "Romance / Novela / Antologia de crônicas ou contos.",
        "habilidades": ["EF67LP27", "EF67LP38", "EF69LP48", "EF69LP54", "EF69LP47", "EF69LP53", "EF67LP28", "EF69LP44", "EF69LP49", "EF69LP46"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Leitura", "objetos":
        "Notícia (fake news).\nCartum x Charge.\nCrônica jornalística.\nResenha crítica x comentário.\n"
        "Carta denúncia.\nArtigo de opinião.",
        "habilidades": ["EF07LP01", "EF07LP02", "EF67LP03", "EF67LP04", "EF69LP05", "EF67LP08", "EF69LP01",
                        "EF69LP03", "EF67LP07", "EF69LP34", "EF67LP17", "EF67LP18", "EF67LP20", "EF67LP16",
                        "EF67LP26", "EF69LP16", "EF69LP30", "EF69LP42"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Leitura", "objetos":
        "Textos instrucionais (manual de instrução / regras de jogo / receita...).\nEstatutos.\nDepoimento.\n"
        "Artigo de divulgação científica.",
        "habilidades": ["EF67LP15", "EF69LP20", "EF69LP21", "EF69LP24", "EF69LP29", "EF69LP40"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "Leitura", "objetos":
        "Conto de suspense (tipos de discurso e elementos da narrativa).\nAntologia de crônicas ou contos.\n"
        "Novela ou Romance [de ficção científica / suspense] (paradidático).\nPoema verbal e visual.",
        "habilidades": ["EF69LP44", "EF69LP46", "EF69LP47", "EF69LP49", "EF69LP53", "EF69LP54", "EF89LP32", "EF89LP33", "EF89LP37", "EF69LP48"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Leitura", "objetos":
        "Anúncio / Campanha publicitária.\nCharge x Cartum.\nCarta do leitor / Carta denúncia.",
        "habilidades": ["EF08LP01", "EF08LP02", "EF69LP02", "EF69LP04", "EF89LP01", "EF89LP05", "EF89LP07",
                        "EF69LP05", "EF89LP02", "EF69LP13", "EF89LP03", "EF89LP04", "EF89LP06"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Leitura", "objetos":
        "Documentos legais e normativos (declaração dos direitos humanos / petição / legislações).\nRelatório.\n"
        "Carta argumentativa.\nDissertação acadêmica.",
        "habilidades": ["EF69LP20", "EF69LP27", "EF69LP28", "EF89LP17", "EF69LP32", "EF89LP23", "EF89LP24", "EF69LP21", "EF69LP29"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "Leitura", "objetos":
        "Roteiro de TV/Cinema.\nRomance (paradidático).\nRomance/Novela/Antologia de crônicas ou contos.\n"
        "Conto Social e Psicológico (tipos de discurso e elementos da narrativa).",
        "habilidades": ["EF89LP32", "EF89LP34", "EF69LP46", "EF89LP33", "EF69LP49", "EF69LP44", "EF69LP47", "EF69LP53", "EF69LP48", "EF69LP54", "EF89LP37"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Leitura", "objetos":
        "Texto informativo (reportagem / textos didáticos / anúncios / comunicados...).\n"
        "Crônica jornalística (esportiva).\nEditorial.\nCarta Aberta/Manifesto.",
        "habilidades": ["EF69LP03", "EF69LP04", "EF09LP01", "EF09LP02", "EF89LP01", "EF89LP16", "EF89LP03",
                        "EF89LP05", "EF89LP06", "EF89LP04", "EF89LP18", "EF89LP19", "EF89LP20", "EF69LP21"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Leitura", "objetos":
        "Artigo científico.\nResenha crítica.\nArtigo de Opinião / Artigo de Lei.\nBiografia (foco no ambiente acadêmico).",
        "habilidades": ["EF69LP29", "EF89LP17", "EF89LP24", "EF69LP30", "EF89LP28", "EF69LP34", "EF69LP32", "EF69LP20", "EF69LP27", "EF69LP28", "EF69LP42"]},

    # =================== PRODUÇÃO DE TEXTO ===================
    {"ano": "6º ano", "trimestre": 1, "unidade": "Produção de Texto", "objetos":
        "História em quadrinhos (trabalhar a figura de linguagem onomatopeia).\n"
        "Transformar conto em HQ (sequência dos gêneros trabalhados na frente de leitura).\n"
        "Poema / Classificado poético.\nPontuação e ortografia.",
        "habilidades": ["EF67LP30", "EF67LP31", "EF69LP51"]},
    {"ano": "6º ano", "trimestre": 2, "unidade": "Produção de Texto", "objetos":
        "Notícia/Entrevista (Jornal falado).\nCampanha publicitária (valorização do ambiente escolar).\n"
        "Foto denúncia (sobre o ambiente escolar).\nPontuação e Ortografia.",
        "habilidades": ["EF67LP09", "EF67LP10", "EF67LP14", "EF69LP09", "EF67LP13", "EF69LP06", "EF67LP19", "EF69LP07", "EF67LP32", "EF69LP10"]},
    {"ano": "6º ano", "trimestre": 3, "unidade": "Produção de Texto", "objetos":
        "Resumo / Relato.\nNormas de conduta no ambiente escolar (organização, disciplina, cronograma de "
        "estudo, ambiente escolar...) - (Retomada do trabalho do SOE).\n"
        "Carta de reclamação (de acordo com as normas de conduta propostas).\n"
        "Debate (sobre as normas de conduta no ambiente escolar).\nParáfrase.\n"
        "Biografia (hiperlink – hipertexto para conhecimento).",
        "habilidades": ["EF67LP22", "EF69LP20", "EF69LP23", "EF69LP22", "EF67LP24", "EF69LP25", "EF69LP26", "EF67LP25", "EF69LP35"]},

    {"ano": "7º ano", "trimestre": 1, "unidade": "Produção de Texto", "objetos":
        "Texto teatral (oral) / esquete.\nPoema narrativo.\nCordel e poesia (sarau).\nMemórias literárias (oficinas OLP).",
        "habilidades": ["EF67LP29", "EF69LP52", "EF67LP31", "EF69LP50"]},
    {"ano": "7º ano", "trimestre": 2, "unidade": "Produção de Texto", "objetos":
        "Entrevista / Reportagem (Telerreportagem oral – escrita).\nPontuação e Ortografia.\n"
        "Infográfico (criar infográfico para compor uma reportagem).\nPropaganda (cartaz/ folheto).",
        "habilidades": ["EF67LP14", "EF69LP10", "EF69LP08", "EF67LP13", "EF69LP06", "EF69LP07", "EF69LP09"]},
    {"ano": "7º ano", "trimestre": 3, "unidade": "Produção de Texto", "objetos":
        "Carta de reclamação x Carta de solicitação (argumentação).\nRegimentos (assembleia - oralidade).\n"
        "Roteiro de Podcast científico (gênero oral).\nRelatório (visita, aula, etc...).\n"
        "Fichamento (obra literária do bimestre).",
        "habilidades": ["EF67LP17", "EF67LP18", "EF67LP19", "EF69LP22", "EF67LP23", "EF69LP24", "EF69LP26", "EF67LP21", "EF69LP35", "EF69LP37", "EF69LP36"]},

    {"ano": "8º ano", "trimestre": 1, "unidade": "Produção de Texto", "objetos":
        "Canção / paródia / paráfrase (intertextualidade).\nPontuação e Ortografia.\n"
        "Criação de texto dramático a partir de crônicas literárias.",
        "habilidades": ["EF69LP51", "EF89LP36", "EF69LP50", "EF69LP52"]},
    {"ano": "8º ano", "trimestre": 2, "unidade": "Produção de Texto", "objetos":
        "Memes.\nNotícia (vídeo minuto).\nEditorial.",
        "habilidades": ["EF69LP05", "EF69LP06", "EF69LP07", "EF69LP08", "EF69LP17", "EF69LP18"]},
    {"ano": "8º ano", "trimestre": 3, "unidade": "Produção de Texto", "objetos":
        "Artigo de opinião.\nResenha crítica.\nDissertação escolar.\nRegras de debate.\nSeminário.",
        "habilidades": ["EF08LP03", "EF89LP10", "EF69LP08", "EF69LP43", "EF69LP13", "EF69LP15", "EF89LP12", "EF69LP07", "EF89LP26"]},

    {"ano": "9º ano", "trimestre": 1, "unidade": "Produção de Texto", "objetos":
        "Conto (terror, humor, social...).\nCrônica de ficção científica.\nPontuação e ortografia.",
        "habilidades": ["EF89LP35", "EF69LP51", "EF69LP53"]},
    {"ano": "9º ano", "trimestre": 2, "unidade": "Produção de Texto", "objetos":
        "Infográfico.\nProdução de reportagem impressa e digital.\nEntrevista oral e escrita.",
        "habilidades": ["EF69LP06", "EF69LP07", "EF69LP08", "EF89LP08", "EF89LP09", "EF69LP12", "EF89LP13", "EF69LP10"]},
    {"ano": "9º ano", "trimestre": 3, "unidade": "Produção de Texto", "objetos":
        "Debate / mesa redonda (oral).\nSeminário (oral – foco no mundo do trabalho) ou júri simulado.\n"
        "Enquete/Pesquisa de opinião (foco no ambiente acadêmico).\n"
        "Pesquisa de opinião (foco na inserção do jovem no mercado de trabalho).\nCurrículo.\n"
        "Entrevista de emprego (oral).",
        "habilidades": ["EF89LP12", "EF89LP14", "EF89LP15", "EF69LP25", "EF69LP26", "EF69LP38", "EF69LP41",
                        "EF89LP21", "EF69LP22", "EF89LP22", "EF89LP25", "EF69LP36", "EF69LP37", "EF69LP39", "EF69LP43"]},
]


def _migrar_atividades_por_docente(conn):
    """Copia o texto que já existia em documento_norteador_semanas.atividade pra nova
    tabela por docente (documento_norteador_semana_atividades), uma cópia pra cada
    docente vinculado ao ano daquela semana — assim ninguém perde o que já tinha
    escrito quando essa separação (atividade por professor) entrou. Idempotente via
    INSERT OR IGNORE: não sobrescreve nada que algum docente já tenha editado na tabela
    nova, e roda de novo a cada start só pra cobrir docentes vinculados depois da
    primeira migração (06/09/2026)."""
    semanas_com_atividade = conn.execute(
        "SELECT id, documento_id, ano_escolaridade, atividade FROM documento_norteador_semanas WHERE atividade IS NOT NULL AND atividade != ''"
    ).fetchall()
    for s in semanas_com_atividade:
        docentes = conn.execute(
            "SELECT id FROM documento_norteador_docentes WHERE documento_id=? AND ano_escolaridade=?",
            (s["documento_id"], s["ano_escolaridade"])
        ).fetchall()
        for d in docentes:
            conn.execute(
                "INSERT OR IGNORE INTO documento_norteador_semana_atividades (semana_id, docente_vinculo_id, atividade, atualizado_em) VALUES (?, ?, ?, CURRENT_TIMESTAMP)",
                (s["id"], d["id"], s["atividade"])
            )


# Consolidação de disciplinas duplicadas (06/09/2026, a pedido de Felipe): o Documento
# Norteador acabou criando linhas de disciplina com nomes diferentes do mesmo componente
# curricular ("Português" x "Língua Portuguesa", "Inglês" x "Língua Inglesa", "Ed. Física"
# x "Educação Física"/variações). O nome "sobrevivente" de cada grupo é sempre o que já é
# usado pelo sistema de Boletim/Conselho de Classe (que casa com a exportação oficial da
# rede/e-cidade e tem lógica própria espalhada pelo código) — trocar esse nome quebraria
# a importação e recriaria a duplicata a cada import. Isso é "menor impacto": o Boletim
# nem percebe a mudança, e o Documento Norteador passa a ter uma única disciplina por
# componente, com o Referencial Curricular corretamente ligado a ela.
DISCIPLINAS_UNIFICAR = {
    "Português": ["Língua Portuguesa", "Lingua Portuguesa", "Portugues"],
    "Inglês": ["Língua Inglesa", "Lingua Inglesa", "Ingles"],
    "Ed. Física": ["Educação Física", "Educação Fisica", "Educacao Fisica", "Educacao Física", "Ed. Fisica", "Ed Física", "Ed Fisica"],
}

# Mapa reverso (variante -> canônico), usado pra normalizar o "prefixo pai" de uma
# subdisciplina (ex: extrair "Língua Portuguesa" de "Língua Portuguesa | Produção de
# Texto" e reconhecer que isso é o mesmo que a disciplina "Português" já consolidada)
# (10/09/2026).
_VARIANTE_PARA_CANONICO = {}
for _canon, _vars in DISCIPLINAS_UNIFICAR.items():
    _VARIANTE_PARA_CANONICO[_canon] = _canon
    for _v in _vars:
        _VARIANTE_PARA_CANONICO[_v] = _canon

# Tabelas que têm uma coluna disciplina_id — usadas tanto pela consolidação acima quanto
# como referência de quais tabelas precisam ser repontadas ao unificar duas disciplinas.
_TABELAS_COM_DISCIPLINA_ID = [
    "questoes", "referencial_curricular", "documentos_norteadores",
    "simulado_blocos", "boletim_medias", "boletim_faltas",
    "boletim_analise", "boletim_professor_turma",
]


def _mesclar_conteudo_documento_norteador(conn, doc_origem_id, doc_destino_id):
    """Migra docentes vinculados e semanas preenchidas de um Documento Norteador pra
    outro. Quando já existe uma semana equivalente no destino (mesmo ano+calendario),
    faz uma MESCLA de verdade em vez de simplesmente descartar o conteúdo de origem:
    adota texto do destino quando ele já tem, senão usa o da origem; e UNE o conjunto de
    habilidades das duas (nunca descarta uma habilidade só porque a semana já existia do
    outro lado). Corrigido em 10/09/2026 depois de constatar que a versão anterior podia
    apagar silenciosamente habilidades/conteúdo real quando as duas linhas tinham dados
    diferentes — exatamente o que causava habilidades 'desaparecendo' depois que o
    professor preenchia, relatado por Felipe."""
    for d in conn.execute(
        "SELECT ano_escolaridade, professor_id, nome_livre FROM documento_norteador_docentes WHERE documento_id=?", (doc_origem_id,)
    ).fetchall():
        if d["professor_id"] is not None:
            ja_tem = conn.execute(
                "SELECT 1 FROM documento_norteador_docentes WHERE documento_id=? AND ano_escolaridade=? AND professor_id=?",
                (doc_destino_id, d["ano_escolaridade"], d["professor_id"])
            ).fetchone()
        else:
            ja_tem = conn.execute(
                "SELECT 1 FROM documento_norteador_docentes WHERE documento_id=? AND ano_escolaridade=? AND nome_livre=?",
                (doc_destino_id, d["ano_escolaridade"], d["nome_livre"])
            ).fetchone()
        if not ja_tem:
            conn.execute(
                "INSERT INTO documento_norteador_docentes (documento_id, ano_escolaridade, professor_id, nome_livre) VALUES (?, ?, ?, ?)",
                (doc_destino_id, d["ano_escolaridade"], d["professor_id"], d["nome_livre"])
            )

    for s in conn.execute(
        "SELECT id, ano_escolaridade, calendario_semana_id, objeto_conhecimento, objetivo_aprendizagem FROM documento_norteador_semanas WHERE documento_id=?",
        (doc_origem_id,)
    ).fetchall():
        destino_semana = conn.execute(
            "SELECT id, objeto_conhecimento, objetivo_aprendizagem FROM documento_norteador_semanas WHERE documento_id=? AND ano_escolaridade=? AND calendario_semana_id=?",
            (doc_destino_id, s["ano_escolaridade"], s["calendario_semana_id"])
        ).fetchone()
        if not destino_semana:
            conn.execute("UPDATE documento_norteador_semanas SET documento_id=? WHERE id=?", (doc_destino_id, s["id"]))
            continue

        # Já existe uma semana equivalente no destino — mescla os campos de texto (adota
        # o da origem só onde o destino estava vazio) em vez de simplesmente descartar.
        destino_semana_id = destino_semana["id"]
        novo_objeto = destino_semana["objeto_conhecimento"] or s["objeto_conhecimento"]
        novo_objetivo = destino_semana["objetivo_aprendizagem"] or s["objetivo_aprendizagem"]
        if novo_objeto != destino_semana["objeto_conhecimento"] or novo_objetivo != destino_semana["objetivo_aprendizagem"]:
            conn.execute(
                "UPDATE documento_norteador_semanas SET objeto_conhecimento=?, objetivo_aprendizagem=? WHERE id=?",
                (novo_objeto, novo_objetivo, destino_semana_id)
            )

        # Habilidades: UNIÃO das duas listas — nunca descarta uma habilidade da origem
        # só porque a semana já existia no destino.
        for h in conn.execute("SELECT habilidade_id FROM documento_norteador_semana_habilidades WHERE semana_id=?", (s["id"],)).fetchall():
            ja_tem_hab = conn.execute(
                "SELECT 1 FROM documento_norteador_semana_habilidades WHERE semana_id=? AND habilidade_id=?",
                (destino_semana_id, h["habilidade_id"])
            ).fetchone()
            if not ja_tem_hab:
                conn.execute(
                    "INSERT INTO documento_norteador_semana_habilidades (semana_id, habilidade_id) VALUES (?, ?)",
                    (destino_semana_id, h["habilidade_id"])
                )

        # Atividades por docente: adiciona as que o destino ainda não tem pra aquele
        # docente; se já tiver, só adota a da origem se a do destino estiver vazia.
        for a in conn.execute("SELECT docente_vinculo_id, atividade FROM documento_norteador_semana_atividades WHERE semana_id=?", (s["id"],)).fetchall():
            existente_ativ = conn.execute(
                "SELECT id, atividade FROM documento_norteador_semana_atividades WHERE semana_id=? AND docente_vinculo_id=?",
                (destino_semana_id, a["docente_vinculo_id"])
            ).fetchone()
            if existente_ativ:
                if not existente_ativ["atividade"] and a["atividade"]:
                    conn.execute("UPDATE documento_norteador_semana_atividades SET atividade=? WHERE id=?", (a["atividade"], existente_ativ["id"]))
            else:
                conn.execute(
                    "INSERT INTO documento_norteador_semana_atividades (semana_id, docente_vinculo_id, atividade) VALUES (?, ?, ?)",
                    (destino_semana_id, a["docente_vinculo_id"], a["atividade"])
                )

        conn.execute("DELETE FROM documento_norteador_semana_habilidades WHERE semana_id=?", (s["id"],))
        conn.execute("DELETE FROM documento_norteador_semana_atividades WHERE semana_id=?", (s["id"],))
        conn.execute("DELETE FROM documento_norteador_semanas WHERE id=?", (s["id"],))

    conn.execute("DELETE FROM documento_norteador_docentes WHERE documento_id=?", (doc_origem_id,))
    conn.execute("DELETE FROM documentos_norteadores WHERE id=?", (doc_origem_id,))


def _limpar_documentos_norteadores_subdisciplina(conn):
    """Algumas subdisciplinas (ex: 'Matemática | Álgebra', 'Matemática | Geometria',
    'Língua Portuguesa | Produção de Texto') existem de PROPÓSITO no sistema — servem
    pra filtrar o banco de questões por sub-área na hora de montar um simulado (ver
    busca de subdisciplinas nos blocos de simulado). Por isso a disciplina em si e as
    questões dela NÃO são tocadas aqui. O que aconteceu é que Documentos Norteadores
    foram cadastrados por engano sob essas subdisciplinas, quando o certo é usar a
    disciplina "pai" (ex: 'Matemática') pura — confirmado por Felipe em 10/09/2026.
    Migra o conteúdo desses documentos pra disciplina pai (mesclando com o documento
    que já existir lá pro mesmo trimestre+ano, se houver) e idempotente."""
    docs_sub = conn.execute("""
        SELECT dn.id, dn.trimestre, dn.ano_letivo, d.nome
        FROM documentos_norteadores dn JOIN disciplinas d ON d.id = dn.disciplina_id
        WHERE d.nome LIKE '% | %'
    """).fetchall()
    for doc in docs_sub:
        nome_pai_bruto = doc["nome"].split(" | ")[0].strip()
        nome_pai = _VARIANTE_PARA_CANONICO.get(nome_pai_bruto, nome_pai_bruto)
        pai = conn.execute("SELECT id FROM disciplinas WHERE nome = ?", (nome_pai,)).fetchone()
        if not pai:
            continue
        pai_id = pai["id"]
        doc_pai = conn.execute(
            "SELECT id FROM documentos_norteadores WHERE disciplina_id=? AND trimestre=? AND ano_letivo=?",
            (pai_id, doc["trimestre"], doc["ano_letivo"])
        ).fetchone()
        if not doc_pai:
            conn.execute("UPDATE documentos_norteadores SET disciplina_id = ? WHERE id = ?", (pai_id, doc["id"]))
        else:
            _mesclar_conteudo_documento_norteador(conn, doc["id"], doc_pai["id"])


def _consolidar_disciplinas_duplicadas(conn):
    """Une disciplinas duplicadas (mesmo componente curricular, nomes diferentes) numa
    única linha, migrando tudo que apontava pras duplicadas pro nome canônico (o que já
    é usado pelo Boletim). Idempotente — depois da primeira vez que roda, não encontra
    mais duplicata nenhuma e não faz nada (06/09/2026)."""
    for nome_canonico, variantes in DISCIPLINAS_UNIFICAR.items():
        ids_do_grupo = []
        vistos = set()
        for nome in [nome_canonico] + variantes:
            row = conn.execute("SELECT id FROM disciplinas WHERE nome = ?", (nome,)).fetchone()
            if row and row["id"] not in vistos:
                ids_do_grupo.append(row["id"])
                vistos.add(row["id"])
        if len(ids_do_grupo) <= 1:
            if ids_do_grupo:
                conn.execute("UPDATE disciplinas SET nome = ? WHERE id = ?", (nome_canonico, ids_do_grupo[0]))
            continue

        sobrevivente_id = ids_do_grupo[0]
        for dup_id in ids_do_grupo[1:]:
            for tabela in _TABELAS_COM_DISCIPLINA_ID:
                if tabela == "boletim_professor_turma":
                    # UNIQUE(professor_id, turma_id, disciplina_id) — se já existir a
                    # combinação no sobrevivente, descarta a duplicada em vez de repontar.
                    for r in conn.execute("SELECT id, professor_id, turma_id FROM boletim_professor_turma WHERE disciplina_id = ?", (dup_id,)).fetchall():
                        existe = conn.execute(
                            "SELECT 1 FROM boletim_professor_turma WHERE professor_id=? AND turma_id=? AND disciplina_id=?",
                            (r["professor_id"], r["turma_id"], sobrevivente_id)
                        ).fetchone()
                        if existe:
                            conn.execute("DELETE FROM boletim_professor_turma WHERE id = ?", (r["id"],))
                        else:
                            conn.execute("UPDATE boletim_professor_turma SET disciplina_id = ? WHERE id = ?", (sobrevivente_id, r["id"]))
                elif tabela == "referencial_curricular":
                    # Evita duplicar blocos idênticos (mesmo ano+trimestre+unidade
                    # temática) — mantém o bloco do sobrevivente quando já existir igual.
                    for r in conn.execute(
                        "SELECT id, ano_escolaridade, trimestre, unidade_tematica FROM referencial_curricular WHERE disciplina_id = ?", (dup_id,)
                    ).fetchall():
                        existe = conn.execute(
                            "SELECT id FROM referencial_curricular WHERE disciplina_id=? AND ano_escolaridade=? AND trimestre=? AND unidade_tematica=?",
                            (sobrevivente_id, r["ano_escolaridade"], r["trimestre"], r["unidade_tematica"])
                        ).fetchone()
                        if existe:
                            conn.execute("DELETE FROM referencial_curricular_habilidades WHERE referencial_id = ?", (r["id"],))
                            conn.execute("DELETE FROM referencial_curricular WHERE id = ?", (r["id"],))
                        else:
                            conn.execute("UPDATE referencial_curricular SET disciplina_id = ? WHERE id = ?", (sobrevivente_id, r["id"]))
                elif tabela == "documentos_norteadores":
                    # Se já existir um Documento Norteador igual (mesmo trimestre+ano) no
                    # sobrevivente, MESCLA o conteúdo do duplicado (docentes + semanas já
                    # preenchidas) pro documento que sobrevive, em vez de deixar o
                    # duplicado órfão pra sempre — era isso que fazia o Referencial
                    # Curricular "sumir" pra quem tivesse aberto/criado esse documento
                    # duplicado (a disciplina duplicada nunca teve Referencial cadastrado)
                    # (10/09/2026, corrigindo relato de Felipe: "Português 9º ano não
                    # encontra Referencial Curricular").
                    for r in conn.execute("SELECT id, trimestre, ano_letivo FROM documentos_norteadores WHERE disciplina_id = ?", (dup_id,)).fetchall():
                        existe = conn.execute(
                            "SELECT id FROM documentos_norteadores WHERE disciplina_id=? AND trimestre=? AND ano_letivo=?",
                            (sobrevivente_id, r["trimestre"], r["ano_letivo"])
                        ).fetchone()
                        if not existe:
                            conn.execute("UPDATE documentos_norteadores SET disciplina_id = ? WHERE id = ?", (sobrevivente_id, r["id"]))
                        else:
                            _mesclar_conteudo_documento_norteador(conn, r["id"], existe["id"])
                elif tabela in ("boletim_medias", "boletim_faltas", "boletim_analise"):
                    # As três têm UNIQUE(aluno_id, disciplina_id, trimestre, ano) — se o
                    # aluno já tem nota/falta/análise lançada pro sobrevivente naquele
                    # trimestre+ano, um UPDATE cego quebraria essa restrição (foi
                    # exatamente isso que derrubou o servidor em produção — corrigido
                    # 10/09/2026). Nesse caso mantém o registro já existente no
                    # sobrevivente e descarta o duplicado, em vez de sobrescrever.
                    for r in conn.execute(f"SELECT id, aluno_id, trimestre, ano FROM {tabela} WHERE disciplina_id = ?", (dup_id,)).fetchall():
                        existe = conn.execute(
                            f"SELECT id FROM {tabela} WHERE aluno_id=? AND disciplina_id=? AND trimestre=? AND ano=?",
                            (r["aluno_id"], sobrevivente_id, r["trimestre"], r["ano"])
                        ).fetchone()
                        if existe:
                            conn.execute(f"DELETE FROM {tabela} WHERE id = ?", (r["id"],))
                        else:
                            conn.execute(f"UPDATE {tabela} SET disciplina_id = ? WHERE id = ?", (sobrevivente_id, r["id"]))
                else:
                    conn.execute(f"UPDATE {tabela} SET disciplina_id = ? WHERE disciplina_id = ?", (sobrevivente_id, dup_id))

            # Só apaga a duplicata se realmente não sobrou nenhuma referência a ela —
            # evita deixar dado orfão no caso raro de conflito acima.
            ainda_referenciado = any(
                conn.execute(f"SELECT 1 FROM {t} WHERE disciplina_id = ? LIMIT 1", (dup_id,)).fetchone()
                for t in _TABELAS_COM_DISCIPLINA_ID
            )
            if not ainda_referenciado:
                conn.execute("DELETE FROM disciplinas WHERE id = ?", (dup_id,))

        conn.execute("UPDATE disciplinas SET nome = ? WHERE id = ?", (nome_canonico, sobrevivente_id))


def _seed_referencial_curricular(conn):
    """Popula o Referencial Curricular a partir das listas REFERENCIAL_CURRICULAR_*
    (uma por disciplina). Idempotente — só insere o que ainda não existe, então pode
    rodar em todo startup sem duplicar nem sobrescrever edições feitas pela tela depois.
    Habilidades BNCC que já existem em habilidades_bncc não são alteradas; só cria a
    linha se o código realmente não existir ainda (04/09/2026)."""
    for disciplina_nome, blocos in [
        ("Arte", REFERENCIAL_CURRICULAR_ARTE),
        ("Ed. Física", REFERENCIAL_CURRICULAR_EDUCACAO_FISICA),
        ("Ciências", REFERENCIAL_CURRICULAR_CIENCIAS),
        ("História", REFERENCIAL_CURRICULAR_HISTORIA),
        ("Geografia", REFERENCIAL_CURRICULAR_GEOGRAFIA),
        ("Matemática", REFERENCIAL_CURRICULAR_MATEMATICA),
        ("Inglês", REFERENCIAL_CURRICULAR_INGLES),
        ("Português", REFERENCIAL_CURRICULAR_PORTUGUES),
    ]:
        disc = conn.execute("SELECT id FROM disciplinas WHERE nome = ?", (disciplina_nome,)).fetchone()
        if not disc:
            cur = conn.execute("INSERT INTO disciplinas (nome) VALUES (?)", (disciplina_nome,))
            disciplina_id = cur.lastrowid
        else:
            disciplina_id = disc["id"]

        for bloco in blocos:
            existe = conn.execute(
                "SELECT id FROM referencial_curricular WHERE disciplina_id=? AND ano_escolaridade=? AND trimestre=? AND unidade_tematica=?",
                (disciplina_id, bloco["ano"], bloco["trimestre"], bloco["unidade"])
            ).fetchone()
            if existe:
                continue
            cur = conn.execute(
                "INSERT INTO referencial_curricular (disciplina_id, ano_escolaridade, trimestre, unidade_tematica, objetos_conhecimento, ordem) VALUES (?, ?, ?, ?, ?, ?)",
                (disciplina_id, bloco["ano"], bloco["trimestre"], bloco["unidade"], bloco["objetos"], bloco["trimestre"])
            )
            referencial_id = cur.lastrowid
            for codigo in bloco["habilidades"]:
                hab = conn.execute("SELECT id FROM habilidades_bncc WHERE codigo = ?", (codigo,)).fetchone()
                if not hab:
                    cur2 = conn.execute("INSERT INTO habilidades_bncc (codigo, descricao) VALUES (?, ?)", (codigo, None))
                    habilidade_id = cur2.lastrowid
                else:
                    habilidade_id = hab["id"]
                conn.execute(
                    "INSERT INTO referencial_curricular_habilidades (referencial_id, habilidade_id) VALUES (?, ?)",
                    (referencial_id, habilidade_id)
                )


def _gerar_username(nome_completo: str, conn) -> str:
    """Gera um username único a partir do nome (primeiro.ultimo, minúsculo, sem acento),
    adicionando um número se já existir — 27/08/2026."""
    base = _boletim_normalizar(nome_completo).replace(" ", ".")
    base = "".join(c for c in base if c.isalnum() or c == ".")
    candidato = base
    n = 1
    while conn.execute("SELECT 1 FROM professores WHERE username = ?", (candidato,)).fetchone():
        n += 1
        candidato = f"{base}{n}"
    return candidato


def _drive_upload_arquivo(nome_arquivo: str, conteudo_bytes: bytes, mime_type: str, folder_id: Optional[str] = None):
    """Sobe um arquivo pra uma pasta do Google Drive. Se folder_id não for passado, usa
    GOOGLE_DRIVE_FOLDER_ID (pasta dos afastamentos de profissionais) — mantido assim pra
    não quebrar quem já chama essa função sem passar pasta. Pra outras pastas (ex: atestados
    de alunos), passe folder_id explicitamente — 27/08/2026.

    Usa a IDENTIDADE DA PRÓPRIA VM (Application Default Credentials) em vez de uma chave
    JSON baixada — não precisa de service account key (a organização pode bloquear a
    criação dessas chaves por política de segurança, como aconteceu aqui em 25/08/2026).
    A VM precisa ter o escopo do Drive habilitado (drive, não só cloud-platform — o
    Drive fica de fora do cloud-platform) e a pasta compartilhada com o e-mail da conta
    de serviço da própria VM. Se GOOGLE_DRIVE_CREDENTIALS_JSON estiver definida, ainda é
    aceita como alternativa (ambientes fora do GCP, ou se a política mudar).

    IMPORTANTE sobre o escopo: usamos 'drive' (completo) e não 'drive.file'. O escopo
    'drive.file' só enxerga arquivos/pastas que O PRÓPRIO APP criou (ou que foram abertos
    via seletor do Google) — uma pasta compartilhada manualmente pela interface do Drive
    fica invisível pra esse escopo, mesmo com a permissão de Editor certinha. Descobrimos
    isso em produção em 25/08/2026 (erro 404 'File not found' na pasta, mesmo compartilhada
    corretamente) — trocar pra 'drive' resolve.

    Retorna (file_id, link, erro). Se não der pra autenticar, retorna erro claro em vez de
    quebrar — o registro do afastamento é salvo de qualquer forma."""
    folder_id = folder_id or GOOGLE_DRIVE_FOLDER_ID
    if not folder_id:
        return None, None, "Google Drive não configurado ainda (falta o ID da pasta no servidor)."
    try:
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseUpload
        import io as _io

        DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive"]
        creds = None
        if GOOGLE_DRIVE_CREDENTIALS_JSON:
            from google.oauth2 import service_account
            info = json.loads(GOOGLE_DRIVE_CREDENTIALS_JSON)
            creds = service_account.Credentials.from_service_account_info(info, scopes=DRIVE_SCOPES)
        else:
            import google.auth
            creds, _ = google.auth.default(scopes=DRIVE_SCOPES)

        service = build("drive", "v3", credentials=creds)
        metadata = {"name": nome_arquivo, "parents": [folder_id]}
        media = MediaIoBaseUpload(_io.BytesIO(conteudo_bytes), mimetype=mime_type, resumable=False)
        # supportsAllDrives=True é obrigatório se a pasta estiver dentro de um Drive
        # Compartilhado (não "Meu Drive") — sem isso a API nem enxerga a pasta e retorna
        # 404 "File not found", mesmo com permissão certa (achado em produção, 25/08/2026).
        arquivo = service.files().create(
            body=metadata, media_body=media, fields="id, webViewLink", supportsAllDrives=True
        ).execute()
        return arquivo.get("id"), arquivo.get("webViewLink"), None
    except ImportError:
        return None, None, "Biblioteca do Google Drive não instalada no servidor (google-api-python-client / google-auth)."
    except Exception as e:
        import traceback
        # Algumas exceções do google-auth/googleapiclient têm str(e) vazio — cai pro
        # repr(e) (mostra ao menos o tipo da exceção) e, se for erro HTTP da API,
        # extrai o motivo (25/08/2026, depois de ver esse caso em produção).
        detalhe = str(e).strip() or repr(e)
        try:
            from googleapiclient.errors import HttpError
            if isinstance(e, HttpError):
                motivo = e._get_reason().strip() if hasattr(e, "_get_reason") else ""
                detalhe = f"HTTP {e.resp.status} — {motivo or e.content}"
        except Exception:
            pass
        # Log completo (com traceback) vai pro journalctl, mesmo que a mensagem mostrada
        # ao usuário seja curta — é o que a gente olha pra diagnosticar de verdade.
        print(f"[Drive upload] Falha ao enviar '{nome_arquivo}': {detalhe}")
        print(traceback.format_exc())
        return None, None, f"Erro ao enviar pro Google Drive: {detalhe}"


def _pode_editar_questao(prof: Optional[dict], questao_criador_id: Optional[int]) -> bool:
    """Autor da questão OU admin podem editar. Questões legadas (sem dono) só admin edita."""
    if not prof:
        return False
    if prof.get("is_admin"):
        return True
    if questao_criador_id is None:
        return False
    return prof["id"] == questao_criador_id


def _redimensionar_imagem(data: bytes, max_width: int = 1200) -> bytes:
    """Redimensiona imagem para no máximo max_width px de largura, convertendo para JPEG."""
    try:
        from PIL import Image as _PilImage
        import io as _io
        img = _PilImage.open(_io.BytesIO(data))
        if img.mode in ("RGBA", "P"): img = img.convert("RGB")
        w, h = img.size
        if w > max_width:
            img = img.resize((max_width, int(h * max_width / w)), _PilImage.LANCZOS)
        buf = _io.BytesIO()
        img.save(buf, format="JPEG", quality=85, optimize=True)
        return buf.getvalue()
    except Exception:
        return data


LIMITE_ANEXO_KB = 300  # o sistema oficial da prefeitura só aceita imagens até 300 KB


def _compactar_imagem_ate(data: bytes, limite_kb: int = LIMITE_ANEXO_KB):
    """Reduz uma imagem (foto/print de atestado) para caber em limite_kb, em JPEG.
    Ordem: endireita pela orientação da foto (EXIF), limita o lado maior a 2000 px e baixa a
    qualidade aos poucos (85 -> 40); se ainda passar do limite, encolhe as dimensões em 15%
    por rodada. Retorna (bytes, ok). ok=False só se não for imagem ou não couber."""
    try:
        from PIL import Image as _Pil, ImageOps as _Ops
        import io as _io
        img = _Pil.open(_io.BytesIO(data))
        img.verify()  # confirma que é imagem de verdade
        if len(data) <= limite_kb * 1024:
            return data, True  # já cabe no limite: não mexe (evita perder qualidade à toa)
        img = _Pil.open(_io.BytesIO(data))
        img = _Ops.exif_transpose(img)
        if img.mode in ("RGBA", "LA", "P"):
            fundo = _Pil.new("RGB", img.size, (255, 255, 255))
            rgba = img.convert("RGBA")
            fundo.paste(rgba, mask=rgba.split()[-1])
            img = fundo
        elif img.mode != "RGB":
            img = img.convert("RGB")
        limite = limite_kb * 1024
        lado = 2000
        melhor = None
        for _ in range(12):
            w, h = img.size
            if max(w, h) > lado:
                f = lado / max(w, h)
                img = img.resize((max(1, int(w * f)), max(1, int(h * f))), _Pil.LANCZOS)
            for q in (85, 75, 65, 55, 45, 38):
                buf = _io.BytesIO()
                img.save(buf, format="JPEG", quality=q, optimize=True)
                melhor = buf.getvalue()
                if len(melhor) <= limite:
                    return melhor, True
            lado = int(max(img.size) * 0.85)
        return melhor, (melhor is not None and len(melhor) <= limite)
    except Exception:
        return data, False


_RE_TEM_TAGS = re.compile(r"</?(p|br|div|ul|ol|li|strong|b|em|i|u|span|h\d|blockquote|font|table)\b", re.I)


def _desc_prova_para_html(descricao) -> tuple:
    """Observações da prova -> (html_seguro, eh_texto_puro). Provas antigas guardam texto
    puro (com quebras de linha); as novas guardam HTML do editor (negrito, itálico etc.)."""
    d = (descricao or "").strip()
    if not d:
        return "", True
    if _RE_TEM_TAGS.search(d):
        return _sanitizar_html_enunciado(d), False
    return html.escape(d), True


def _desc_prova_para_editor(descricao) -> str:
    """Valor inicial do editor de Observações (texto puro antigo vira HTML com <br>)."""
    h, puro = _desc_prova_para_html(descricao)
    return h.replace("\n", "<br>") if puro else h


def _desc_prova_curta(descricao, limite: int = 180) -> str:
    """Versão curta, só texto, para listas."""
    t = re.sub(r"<[^>]+>", " ", descricao or "")
    t = re.sub(r"\s+", " ", html.unescape(t)).strip()
    return html.escape(t[:limite] + ("…" if len(t) > limite else ""))


def _sanitizar_html_enunciado(html: str) -> str:
    """Permite apenas tags básicas de formatação no enunciado. Remove scripts, iframes, handlers JS.
    Tags permitidas: strong/b, em/i, u, br, p, div (só com style text-align), span (só com style text-align), ul, ol, li, blockquote.
    Atributos permitidos: apenas style com text-align."""
    import re as _re
    if not html:
        return ""
    # Remove tags perigosas completas (com conteúdo)
    html = _re.sub(r'<(script|style|iframe|object|embed|form|input|button|textarea|select|link|meta)\b[^>]*>.*?</\1>',
                   '', html, flags=_re.IGNORECASE | _re.DOTALL)
    html = _re.sub(r'<(script|style|iframe|object|embed|form|input|button|textarea|select|link|meta)\b[^>]*/?>',
                   '', html, flags=_re.IGNORECASE)
    # Remove atributos on* (onclick, onerror, etc.) e javascript: em href/src
    html = _re.sub(r'\son[a-z]+\s*=\s*"[^"]*"', '', html, flags=_re.IGNORECASE)
    html = _re.sub(r"\son[a-z]+\s*=\s*'[^']*'", '', html, flags=_re.IGNORECASE)
    html = _re.sub(r'\son[a-z]+\s*=\s*[^\s>]+', '', html, flags=_re.IGNORECASE)
    html = _re.sub(r'(href|src)\s*=\s*["\']?\s*javascript:[^"\'>\s]*["\']?', '', html, flags=_re.IGNORECASE)
    # Whitelist de tags - remove qualquer tag que não esteja na lista
    permitidas = {"strong", "b", "em", "i", "u", "br", "p", "div", "span", "ul", "ol", "li", "blockquote",
                   "table", "thead", "tbody", "tr", "th", "td", "img", "figure", "figcaption"}
    def _filtrar_tag(m):
        tag_full = m.group(0)
        tag_name = m.group(1).lower()
        if tag_name not in permitidas:
            return ""
        # img: mantém src e alt, remove outros atributos perigosos
        if tag_name == "img":
            src = _re.search(r'src\s*=\s*["\']([^"\'>]+)["\']', tag_full)
            if not src: return ""
            alt = _re.search(r'alt\s*=\s*["\']([^"\'>]*)["\' ]', tag_full)
            alt_val = alt.group(1) if alt else ""
            return f'<img src="{src.group(1)}" alt="{alt_val}" style="max-width:100%; height:auto;">'
        # table/th/td: mantém style de bordas
        if tag_name in ("table", "th", "td"):
            style = _re.search(r'style\s*=\s*["\']([^"\'>]+)["\' ]', tag_full)
            style_attr = f' style="{style.group(1)}"' if style else ""
            if tag_full.startswith("</"): return f"</{tag_name}>"
            return f'<{tag_name}{style_attr}>'
        # thead/tbody/tr/figure/figcaption: sem atributos
        if tag_name in ("thead", "tbody", "tr", "figure", "figcaption"):
            if tag_full.startswith("</"): return f"</{tag_name}>"
            return f"<{tag_name}>"
        # Para div/span/p, mantém só style com text-align
        if tag_name in ("div", "span", "p"):
            ta_match = _re.search(r'style\s*=\s*["\']([^"\']*text-align\s*:\s*(left|center|right|justify)[^"\']*)["\']', tag_full, _re.IGNORECASE)
            if ta_match:
                align_val = ta_match.group(2).lower()
                return f'<{tag_name} style="text-align:{align_val};">' if not tag_full.startswith("</") else f"</{tag_name}>"
        # Outras tags: sem atributos
        if tag_full.startswith("</"):
            return f"</{tag_name}>"
        return f"<{tag_name}>"
    html = _re.sub(r'</?([a-zA-Z][a-zA-Z0-9]*)\b[^>]*>', _filtrar_tag, html)
    return html.strip()




_JS_MATH_BUTTONS = r"""
            function _inserirTexto(editor, sync, txt) {
                editor.focus();
                var sel = window.getSelection();
                if (sel && sel.rangeCount) {
                    var rng = sel.getRangeAt(0);
                    if (!editor.contains(rng.commonAncestorContainer)) {
                        rng = document.createRange();
                        rng.selectNodeContents(editor);
                        rng.collapse(false);
                    }
                    rng.deleteContents();
                    var node = document.createTextNode(txt);
                    rng.insertNode(node);
                    rng.setStartAfter(node);
                    rng.collapse(true);
                    sel.removeAllRanges();
                    sel.addRange(rng);
                } else {
                    document.execCommand("insertText", false, txt);
                }
                sync();
            }
            var btnFrac = toolbar.querySelector(".btn-insert-frac");
            if (btnFrac) {
                btnFrac.addEventListener("click", function(e) {
                    e.preventDefault();
                    var num = prompt("Numerador da fração:");
                    if (num === null) return;
                    var den = prompt("Denominador da fração:");
                    if (den === null) return;
                    _inserirTexto(editor, sync, "$\\frac{" + num + "}{" + den + "}$");
                });
            }
            var btnPot = toolbar.querySelector(".btn-insert-pot");
            if (btnPot) {
                btnPot.addEventListener("click", function(e) {
                    e.preventDefault();
                    var base = prompt("Base (ex: 2, x, 2x):");
                    if (base === null) return;
                    var expoente = prompt("Expoente (ex: 2, 3, n):");
                    if (expoente === null) return;
                    _inserirTexto(editor, sync, "$" + base + "^{" + expoente + "}$");
                });
            }
            var btnTab = toolbar.querySelector(".btn-insert-tab");
            if (btnTab) {
                // As perguntas (linhas/colunas) tiram o foco do editor e a tabela ia parar no
                // COMEÇO do texto, antes do enunciado. Agora guarda onde o cursor estava e
                // insere ali; sem cursor no editor, insere no FIM do texto (19/11/2026).
                var _rngTab = null;
                btnTab.addEventListener("mousedown", function() {
                    var sel = window.getSelection();
                    _rngTab = (sel && sel.rangeCount && editor.contains(sel.getRangeAt(0).commonAncestorContainer))
                        ? sel.getRangeAt(0).cloneRange() : null;
                });
                btnTab.addEventListener("click", function(e) {
                    e.preventDefault();
                    var rngGuardado = _rngTab;
                    if (!rngGuardado) {
                        var sel0 = window.getSelection();
                        if (sel0 && sel0.rangeCount && editor.contains(sel0.getRangeAt(0).commonAncestorContainer)) rngGuardado = sel0.getRangeAt(0).cloneRange();
                    }
                    var nlin = parseInt(prompt("Número de linhas:", "3"));
                    if (!nlin || nlin < 1) return;
                    var ncol = parseInt(prompt("Número de colunas:", "3"));
                    if (!ncol || ncol < 1) return;
                    var tbl = '<table style="border-collapse:collapse;width:100%;margin:8px 0;">';
                    tbl += "<thead><tr>";
                    for (var c = 0; c < ncol; c++) {
                        tbl += '<th style="border:1px solid #999;padding:6px 10px;background:#f0f0f0;font-weight:600;">Col ' + (c+1) + "</th>";
                    }
                    tbl += "</tr></thead><tbody>";
                    for (var r = 0; r < nlin - 1; r++) {
                        tbl += "<tr>";
                        for (var c2 = 0; c2 < ncol; c2++) {
                            tbl += '<td style="border:1px solid #999;padding:6px 10px;">&nbsp;</td>';
                        }
                        tbl += "</tr>";
                    }
                    tbl += "</tbody></table><p><br></p>";
                    editor.focus();
                    var sel = window.getSelection();
                    var rng = rngGuardado;
                    if (!rng) {
                        rng = document.createRange();
                        rng.selectNodeContents(editor);
                        rng.collapse(false);
                    }
                    sel.removeAllRanges();
                    sel.addRange(rng);
                    document.execCommand("insertHTML", false, tbl);
                    _rngTab = null;
                    sync();
                });
            }
"""

_JS_DETECTAR_ALTS = r"""
            function detectarAlternativas(texto) {
                texto = texto.replace(/\r\n/g, '\n').replace(/\u00A0/g, ' ').trim();
                var padrao = /(?:^|\n)[ \t]*[(]?([A-Da-d])[)]?[ \t]*[-).,:][ \t]*/g;
                var matches = Array.from(texto.matchAll(padrao));
                var idxA=-1, idxB=-1, idxC=-1, idxD=-1;
                for (var mi=0; mi<matches.length; mi++) {
                    var letra = matches[mi][1].toUpperCase();
                    var pos = matches[mi].index;
                    if (letra==='A' && idxA===-1) idxA=pos;
                    else if (letra==='B' && idxB===-1 && idxA!==-1 && pos>idxA) idxB=pos;
                    else if (letra==='C' && idxC===-1 && idxB!==-1 && pos>idxB) idxC=pos;
                    else if (letra==='D' && idxD===-1 && idxC!==-1 && pos>idxC) idxD=pos;
                }
                if (idxA===-1 || idxB===-1 || idxC===-1 || idxD===-1) return null;
                var enunciado = texto.slice(0, idxA).trim();
                function ext(s,e) { return texto.slice(s,e).replace(/^\n?[ \t]*[(]?[A-Da-d][)]?[ \t]*[-).,:][ \t]*/, "").trim(); }
                return { enunciado:enunciado, alternativas:[ext(idxA,idxB),ext(idxB,idxC),ext(idxC,idxD),ext(idxD,texto.length)] };
            }
            function aplicarAlternativas(texto) {
                var r = detectarAlternativas(texto);
                if (!r) { document.execCommand("insertText", false, texto); return; }
                var trunc = function(s) { return s.length > 60 ? s.slice(0,60)+"..." : s; };
                var nl = "\n";
                var msg = "Detectei 4 alternativas. Aplicar automaticamente?" + nl + nl
                        + (r.enunciado ? "Enunciado: " + trunc(r.enunciado) + nl : "")
                        + "A) " + trunc(r.alternativas[0]) + nl
                        + "B) " + trunc(r.alternativas[1]) + nl
                        + "C) " + trunc(r.alternativas[2]) + nl
                        + "D) " + trunc(r.alternativas[3]);
                if (!confirm(msg)) { document.execCommand("insertText", false, texto); return; }
                editor.innerHTML = r.enunciado ? r.enunciado.replace(/\n/g, "<br>") : "";
                hidden.value = editor.innerHTML;
                refreshPlaceholder();
                ["a","b","c","d"].forEach(function(letra, idx) {
                    var altEd = document.querySelector(".editor-content[data-target=\"alt_"+letra+"\"]");
                    var altHid = document.getElementById("alt_"+letra+"_hidden");
                    if (altEd && altHid) {
                        altEd.innerHTML = r.alternativas[idx].replace(/\n/g, "<br>");
                        altHid.value = altEd.innerHTML;
                        altEd.removeAttribute("data-ph-shown");
                    }
                });
            }
            editor.addEventListener("paste", function(e) {
                var cb = e.clipboardData || window.clipboardData;
                if (!cb) return;
                var items = cb.items ? Array.from(cb.items) : [];
                var imgItem = items.find(function(it) { return it.type.startsWith("image/"); });
                if (imgItem) {
                    e.preventDefault();
                    var blob = imgItem.getAsFile();
                    if (!blob) return;
                    var fd = new FormData();
                    fd.append("arquivo", blob, "imagem_colada.png");
                    fetch("/upload-imagem-inline", { method: "POST", body: fd })
                        .then(function(r) { return r.json(); })
                        .then(function(data) {
                            if (data.url) {
                                document.execCommand("insertHTML", false,
                                    "<img src=\"" + data.url + "\" style=\"max-width:100%; height:auto; display:block; margin:4px 0;\" alt=\"\">");
                                sync();
                            }
                        })
                        .catch(function() { alert("Erro ao fazer upload da imagem."); });
                    return;
                }
                var texto = cb.getData("text/plain") || "";
                if (!texto) return;
                e.preventDefault();
                aplicarAlternativas(texto);
            });
"""

def _editor_enunciado_html(name: str = "enunciado", valor_inicial: str = "", required: bool = True,
                            label: str = "Enunciado", compact: bool = False, min_height: int = 120,
                            placeholder: str = "", detectar_alternativas: bool = False) -> str:
    """Editor WYSIWYG com toolbar EMBAIXO do conteúdo (estilo Slack/Discord).
    - compact=True mostra só B / I / U / limpar (pra campos curtos como alternativas).
    - placeholder aparece DENTRO da caixa quando vazia, some ao digitar.
    - detectar_alternativas=True: ao colar texto com "A) ... B) ... C) ... D) ...",
      oferece extrair as alternativas pros campos alt_a/alt_b/alt_c/alt_d automaticamente.
    O HTML editado é sincronizado num <textarea hidden> que vai no submit."""
    import html as _html
    valor_escapado_textarea = _html.escape(valor_inicial or "")
    req_attr = " required" if required else ""

    # Toolbar: botões variam conforme compact
    btn_style = "padding:3px 7px; background:transparent; border:1px solid var(--border); border-radius:3px; cursor:pointer; font-family:inherit; font-size:12px; color:inherit;"
    bot_basicos = (
        f'<button type="button" data-cmd="bold" title="Negrito (Ctrl+B)" style="{btn_style} font-weight:700; min-width:26px;">B</button>'
        f'<button type="button" data-cmd="italic" title="Itálico (Ctrl+I)" style="{btn_style} font-style:italic; min-width:26px;">I</button>'
        f'<button type="button" data-cmd="underline" title="Sublinhado (Ctrl+U)" style="{btn_style} text-decoration:underline; min-width:26px;">U</button>'
    )
    sep = '<span style="border-left:1px solid var(--border); margin:0 2px;"></span>'
    bot_extra = (
        f'<button type="button" data-cmd="justifyLeft" title="Alinhar à esquerda" style="{btn_style}">⇤</button>'
        f'<button type="button" data-cmd="justifyCenter" title="Centralizar" style="{btn_style}">⇔</button>'
        f'<button type="button" data-cmd="justifyRight" title="Alinhar à direita" style="{btn_style}">⇥</button>'
        f'{sep}'
        f'<button type="button" data-cmd="insertUnorderedList" title="Lista" style="{btn_style}">• Lista</button>'
        f'<button type="button" data-cmd="formatBlock" data-arg="blockquote" title="Citação" style="{btn_style}">❝ Citação</button>'
        f'{sep}'
    )
    bot_limpar = f'<button type="button" data-cmd="removeFormat" title="Limpar formatação" style="{btn_style} color:var(--text-muted);">⌫ limpar</button>'
    bot_fracao = f'<button type="button" class="btn-insert-frac" title="Inserir fração como $\\frac{{num}}{{den}}$" style="{btn_style}">½ fração</button>'
    bot_potencia = f'<button type="button" class="btn-insert-pot" title="Inserir potência como $base^{{exp}}$" style="{btn_style}">x² potência</button>'
    bot_tabela = f'<button type="button" class="btn-insert-tab" title="Inserir tabela" style="{btn_style}">⊞ tabela</button>'

    toolbar_buttons = bot_basicos + sep + bot_fracao + bot_potencia + bot_tabela + sep + bot_limpar if compact else bot_basicos + sep + bot_extra + bot_fracao + bot_potencia + bot_tabela + sep + bot_limpar

    placeholder_attr = f' data-placeholder="{_html.escape(placeholder, quote=True)}"' if placeholder else ""

    return f"""
        <style>
            .editor-content[data-placeholder]:empty::before {{
                content: attr(data-placeholder);
                color: var(--text-muted);
                opacity: 0.7;
                pointer-events: none;
                font-style: italic;
            }}
            .ed-wrap:focus-within {{ box-shadow: 0 0 0 2px rgba(59,130,246,0.3); border-color: var(--accent); }}
            .editor-content blockquote {{ margin: 8px 0; padding: 6px 14px; border-left: 3px solid var(--border); color: var(--text-muted); font-style: italic; }}
            .editor-content ul {{ margin: 6px 0 6px 22px; }}
        </style>
        <label style="display:block; margin:8px 0;">{label}
            <div class="ed-wrap" style="border:1px solid var(--border); border-radius:5px; background:var(--bg); overflow:hidden;">
                <div class="editor-content" contenteditable="true" data-target="{name}"{placeholder_attr} style="min-height:{min_height}px; padding:10px 12px; outline:none; font-family:inherit; font-size:14px; line-height:1.5;">{valor_inicial}</div>
                <div class="editor-toolbar" style="display:flex; gap:3px; flex-wrap:wrap; align-items:center; padding:5px 7px; background:var(--bg-subtle); border-top:1px solid var(--border);">
                    {toolbar_buttons}
                </div>
            </div>
            <textarea name="{name}" id="{name}_hidden" style="display:none;"{req_attr}>{valor_escapado_textarea}</textarea>
        </label>
        <script>
        (function() {{
            const editor = document.querySelector('.editor-content[data-target="{name}"]');
            const hidden = document.getElementById('{name}_hidden');
            if (!editor || !hidden) return;
            function sync() {{ hidden.value = editor.innerHTML; }}
            editor.addEventListener('input', sync);
            editor.addEventListener('blur', sync);
            const form = editor.closest('form');
            if (form) form.addEventListener('submit', sync);

            // Placeholder: mostra quando vazio (via CSS :empty já cobre em alguns browsers; aqui garantimos)
            const ph = editor.getAttribute('data-placeholder') || '';
            function refreshPlaceholder() {{
                const isEmpty = editor.innerHTML.trim() === '' || editor.innerHTML.trim() === '<br>';
                if (isEmpty && ph && !editor.hasAttribute('data-ph-shown')) {{
                    editor.setAttribute('data-ph-shown', '1');
                    editor.style.position = 'relative';
                }}
                if (!isEmpty) editor.removeAttribute('data-ph-shown');
            }}
            editor.addEventListener('input', refreshPlaceholder);
            refreshPlaceholder();

            const toolbar = editor.parentNode.querySelector('.editor-toolbar');
            if (toolbar) {{
                toolbar.querySelectorAll('button[data-cmd]').forEach(btn => {{
                    btn.addEventListener('click', e => {{
                        e.preventDefault();
                        const cmd = btn.getAttribute('data-cmd');
                        const arg = btn.getAttribute('data-arg') || null;
                        editor.focus();
                        try {{ document.execCommand(cmd, false, arg); }} catch(err) {{}}
                        sync();
                        refreshPlaceholder();
                    }});
                }});
            }}
            {_JS_MATH_BUTTONS}

            {_JS_DETECTAR_ALTS if detectar_alternativas else ""}

            // Paste de imagem (todos os campos, incluindo alternativas)
            editor.addEventListener('paste', function(e) {{
                var cb = e.clipboardData || window.clipboardData;
                if (!cb) return;
                var items = cb.items ? Array.from(cb.items) : [];
                var imgItem = items.find(function(it) {{ return it.type.startsWith('image/'); }});
                if (!imgItem) return;  // texto é tratado pelo handler acima (se existir) ou pelo browser
                e.preventDefault();
                var blob = imgItem.getAsFile();
                if (!blob) return;
                var fd = new FormData();
                fd.append('arquivo', blob, 'imagem_colada.png');
                fetch('/upload-imagem-inline', {{ method: 'POST', body: fd }})
                    .then(function(r) {{ return r.json(); }})
                    .then(function(data) {{
                        if (data.url) {{
                            document.execCommand('insertHTML', false,
                                '<img src="' + data.url + '" style="max-width:100%; height:auto; display:block; margin:4px 0;" alt="">');
                            sync();
                        }}
                    }})
                    .catch(function() {{ alert('Erro ao fazer upload da imagem.'); }});
            }}, true);  // capture=true para rodar antes do handler de texto
        }})();
        </script>
    """
    """Autor da questão OU admin podem editar. Questões legadas (sem dono) só admin edita."""
    if not prof:
        return False
    if prof["is_admin"]:
        return True
    if questao_criador_id is None:
        return False
    return prof["id"] == questao_criador_id


def _require_admin_or_403(request: Request) -> HTMLResponse:
    """Retorna None se admin, ou HTMLResponse 403 se não. Helper p/ rotas internas."""
    prof = get_current_professor(request)
    if not prof or not prof["is_admin"]:
        return HTMLResponse(render_page(
            "Acesso restrito",
            '<div class="page-header"><h1>🔒 Acesso restrito</h1></div>'
            '<div style="background:var(--red-bg); color:var(--red); border:1px solid var(--red); padding:16px; border-radius:6px;">'
            '<p>Apenas o administrador da escola pode criar, editar ou excluir <strong>turmas e estudantes</strong>.</p>'
            '<p>Se você precisa de uma turma cadastrada, fale com o administrador.</p>'
            '</div>'
            '<div class="page-actions" style="margin-top:16px;"><a href="/turmas" class="btn">← Ver turmas</a></div>',
            active="turmas"
        ), status_code=403)
    return None


# ContextVar pra propagar prof logado pra render_page sem mudar 50 assinaturas
import contextvars
_current_prof_ctx: contextvars.ContextVar[Optional[dict]] = contextvars.ContextVar("current_prof", default=None)


def get_db():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn



def _nome_comparavel(nome) -> str:
    """Nome sem acento, minúsculo e com espaços simples — para comparar nomes."""
    t = unicodedata.normalize("NFKD", str(nome or "")).encode("ascii", "ignore").decode("ascii")
    return " ".join(t.lower().split())


def _renomear_profissional(conn, professor_id: int, nome_antigo: str, nome_novo: str):
    """Troca o nome do profissional no cadastro (e trava contra o nome do Google) e também
    nas assinaturas das ocorrências/atendimentos já registrados (24/11/2026)."""
    conn.execute("UPDATE professores SET nome = ?, nome_editado = 1 WHERE id = ?", (nome_novo, professor_id))
    alvo = _nome_comparavel(nome_antigo)
    if not alvo or alvo == _nome_comparavel(nome_novo):
        return
    try:
        linhas = conn.execute("SELECT id, assinantes_json FROM ocorrencias_alunos WHERE assinantes_json IS NOT NULL").fetchall()
    except sqlite3.OperationalError:
        return
    for r in linhas:
        try:
            lista = json.loads(r["assinantes_json"] or "[]")
        except Exception:
            continue
        mudou = False
        for x in lista:
            if isinstance(x, dict) and _nome_comparavel(x.get("nome")) == alvo:
                x["nome"] = nome_novo
                mudou = True
        if mudou:
            conn.execute("UPDATE ocorrencias_alunos SET assinantes_json = ? WHERE id = ?",
                         (json.dumps(lista, ensure_ascii=False), r["id"]))

def init_db():
    conn = get_db()
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS disciplinas (id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT NOT NULL UNIQUE);
        CREATE TABLE IF NOT EXISTS questoes (id INTEGER PRIMARY KEY AUTOINCREMENT, disciplina_id INTEGER NOT NULL, enunciado TEXT NOT NULL, FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id));
        CREATE TABLE IF NOT EXISTS alternativas (id INTEGER PRIMARY KEY AUTOINCREMENT, questao_id INTEGER NOT NULL, letra TEXT NOT NULL, texto TEXT NOT NULL, correta INTEGER NOT NULL DEFAULT 0, FOREIGN KEY (questao_id) REFERENCES questoes(id) ON DELETE CASCADE);
        CREATE TABLE IF NOT EXISTS textos_apoio (id INTEGER PRIMARY KEY AUTOINCREMENT, questao_id INTEGER NOT NULL, conteudo TEXT NOT NULL, fonte TEXT, ordem INTEGER NOT NULL DEFAULT 0, FOREIGN KEY (questao_id) REFERENCES questoes(id) ON DELETE CASCADE);
        CREATE TABLE IF NOT EXISTS imagens (id INTEGER PRIMARY KEY AUTOINCREMENT, questao_id INTEGER NOT NULL, caminho TEXT NOT NULL, legenda TEXT, fonte TEXT, ordem INTEGER NOT NULL DEFAULT 0, FOREIGN KEY (questao_id) REFERENCES questoes(id) ON DELETE CASCADE);
        CREATE TABLE IF NOT EXISTS provas (id INTEGER PRIMARY KEY AUTOINCREMENT, titulo TEXT NOT NULL, descricao TEXT, criada_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS prova_questoes (id INTEGER PRIMARY KEY AUTOINCREMENT, prova_id INTEGER NOT NULL, questao_id INTEGER NOT NULL, ordem INTEGER NOT NULL DEFAULT 0, FOREIGN KEY (prova_id) REFERENCES provas(id) ON DELETE CASCADE, FOREIGN KEY (questao_id) REFERENCES questoes(id));
        CREATE TABLE IF NOT EXISTS habilidades_bncc (id INTEGER PRIMARY KEY AUTOINCREMENT, codigo TEXT NOT NULL UNIQUE, descricao TEXT);
        CREATE TABLE IF NOT EXISTS questao_habilidades (id INTEGER PRIMARY KEY AUTOINCREMENT, questao_id INTEGER NOT NULL, habilidade_id INTEGER NOT NULL, UNIQUE(questao_id, habilidade_id), FOREIGN KEY (questao_id) REFERENCES questoes(id) ON DELETE CASCADE, FOREIGN KEY (habilidade_id) REFERENCES habilidades_bncc(id));
        CREATE TABLE IF NOT EXISTS turmas (id INTEGER PRIMARY KEY AUTOINCREMENT, nome TEXT NOT NULL, ano_letivo INTEGER NOT NULL, criada_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS alunos (id INTEGER PRIMARY KEY AUTOINCREMENT, turma_id INTEGER NOT NULL, nome TEXT NOT NULL, numero INTEGER, codigo_unico TEXT NOT NULL UNIQUE, raca TEXT, email TEXT, data_nascimento TEXT, FOREIGN KEY (turma_id) REFERENCES turmas(id) ON DELETE CASCADE);
        CREATE TABLE IF NOT EXISTS aplicacoes (id INTEGER PRIMARY KEY AUTOINCREMENT, prova_id INTEGER NOT NULL, turma_id INTEGER NOT NULL, modo TEXT NOT NULL DEFAULT 'online', titulo TEXT, aberta INTEGER NOT NULL DEFAULT 1, criada_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP, FOREIGN KEY (prova_id) REFERENCES provas(id), FOREIGN KEY (turma_id) REFERENCES turmas(id));
        CREATE TABLE IF NOT EXISTS respostas (id INTEGER PRIMARY KEY AUTOINCREMENT, aplicacao_id INTEGER NOT NULL, aluno_id INTEGER NOT NULL, questao_id INTEGER NOT NULL, alternativa_letra TEXT, respondida_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP, UNIQUE(aplicacao_id, aluno_id, questao_id), FOREIGN KEY (aplicacao_id) REFERENCES aplicacoes(id) ON DELETE CASCADE, FOREIGN KEY (aluno_id) REFERENCES alunos(id), FOREIGN KEY (questao_id) REFERENCES questoes(id));
        CREATE TABLE IF NOT EXISTS entregas (id INTEGER PRIMARY KEY AUTOINCREMENT, aplicacao_id INTEGER NOT NULL, aluno_id INTEGER NOT NULL, finalizada_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP, UNIQUE(aplicacao_id, aluno_id), FOREIGN KEY (aplicacao_id) REFERENCES aplicacoes(id) ON DELETE CASCADE, FOREIGN KEY (aluno_id) REFERENCES alunos(id));
        CREATE TABLE IF NOT EXISTS professores (id INTEGER PRIMARY KEY AUTOINCREMENT, email TEXT NOT NULL UNIQUE, nome TEXT NOT NULL, foto_url TEXT, is_admin INTEGER NOT NULL DEFAULT 0, criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP, ultimo_acesso TIMESTAMP);
    """)
    cols = {row[1] for row in conn.execute("PRAGMA table_info(alunos)").fetchall()}
    if "raca" not in cols:
        conn.execute("ALTER TABLE alunos ADD COLUMN raca TEXT")
    if "email" not in cols:
        conn.execute("ALTER TABLE alunos ADD COLUMN email TEXT")
    if "data_nascimento" not in cols:
        conn.execute("ALTER TABLE alunos ADD COLUMN data_nascimento TEXT")
    if "sexo" not in cols:
        conn.execute("ALTER TABLE alunos ADD COLUMN sexo TEXT")
    if "codigo_rede" not in cols:
        # Código do aluno na plataforma oficial da rede (e-cidade). Populado na 1ª importação
        # do Conselho de Classe por casamento de nome; usado como chave estável nas seguintes (24/08/2026).
        conn.execute("ALTER TABLE alunos ADD COLUMN codigo_rede TEXT")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_alunos_codigo_rede ON alunos(codigo_rede)")
    if "status" not in cols:
        # Status do aluno na escola: 'ativo' (padrão) ou 'saida' (transferido pra fora,
        # evadido etc.) — 06/09/2026, a pedido de Felipe. Antes, tirar um aluno da turma
        # exigia excluí-lo (perdendo respostas/entregas/notas) ou criar uma turma
        # "Inativos" como gambiarra. Agora o cadastro continua existindo (com todo o
        # histórico intacto), só sai da lista ativa da turma.
        conn.execute("ALTER TABLE alunos ADD COLUMN status TEXT NOT NULL DEFAULT 'ativo'")
        conn.execute("ALTER TABLE alunos ADD COLUMN data_saida TEXT")
        conn.execute("ALTER TABLE alunos ADD COLUMN motivo_saida TEXT")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_alunos_status ON alunos(status)")
    if "educacao_especial" not in cols:
        # Marca alunos de Educação Especial (AEE) — 11/09/2026, a pedido de Felipe. Esse
        # dado NÃO existia em lugar nenhum do sistema antes (busquei no código todo e não
        # achei nada equivalente — o campo "apoio" do Conselho de Classe é outra coisa,
        # apoio pedagógico geral, não Educação Especial especificamente). Usado pra
        # bloquear o campo de nota numérica no Lançamento Manual pra esses alunos.
        conn.execute("ALTER TABLE alunos ADD COLUMN educacao_especial INTEGER NOT NULL DEFAULT 0")
    if "remanejado" not in cols:
        # Marca aluno como remanejado/transferido de turma — 12/09/2026, a pedido de
        # Felipe (correção de uma tentativa anterior que MOVIA o aluno de turma de
        # verdade; ele pediu a mesma lógica simples do AEE: só uma marcação que trava a
        # edição, sem tirar o aluno do lugar onde já está na lista). Não mexe em
        # turma_id nenhuma — só bloqueia o cadastro.
        conn.execute("ALTER TABLE alunos ADD COLUMN remanejado INTEGER NOT NULL DEFAULT 0")
        conn.execute("ALTER TABLE alunos ADD COLUMN nota_remanejamento TEXT")
    if "data_remanejamento" not in cols:
        # Data do remanejamento — 12/09/2026, a pedido de Felipe (planilha de referência
        # mostra "Rem. p/ 901 - 14/09", precisa da data pra bater com esse formato).
        conn.execute("ALTER TABLE alunos ADD COLUMN data_remanejamento TEXT")

    cols_prof = {row[1] for row in conn.execute("PRAGMA table_info(professores)").fetchall()}
    if "papel" not in cols_prof:
        # 'docente', 'gestao' ou 'apoio' (Apoio Educacional) — preenchido no onboarding
        # obrigatório do primeiro acesso (admin nunca precisa, já vê a escola toda) — 24/08/2026.
        conn.execute("ALTER TABLE professores ADD COLUMN papel TEXT")
    if "cargo" not in cols_prof:
        # Cargo do profissional (Diretor Geral, Diretor Adjunto, Supervisor Educacional,
        # Orientador Educacional, Cuidador, Docente, Agente Escolar, Auxiliar de
        # Biblioteca) — usado no documento de Ocorrência/Atendimento, mostrado junto com
        # o nome de quem assina (12/09/2026, a pedido de Felipe). Não existia antes — só
        # tinha o "papel" (categoria ampla usada pra restringir menus).
        conn.execute("ALTER TABLE professores ADD COLUMN cargo TEXT")

    if "tipo_login" not in cols_prof:
        # 'google' (padrão, via OAuth institucional) ou 'local' (usuário/senha, pra quem
        # não tem e-mail @smevr.com.br — cuidadores, agentes etc.) — 27/08/2026.
        conn.execute("ALTER TABLE professores ADD COLUMN tipo_login TEXT NOT NULL DEFAULT 'google'")
    if "username" not in cols_prof:
        conn.execute("ALTER TABLE professores ADD COLUMN username TEXT")
        conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_professores_username ON professores(username)")
    if "senha_hash" not in cols_prof:
        conn.execute("ALTER TABLE professores ADD COLUMN senha_hash TEXT")
    if "senha_salt" not in cols_prof:
        conn.execute("ALTER TABLE professores ADD COLUMN senha_salt TEXT")
    if "senha_temporaria" not in cols_prof:
        conn.execute("ALTER TABLE professores ADD COLUMN senha_temporaria INTEGER NOT NULL DEFAULT 0")
    if "matricula" not in cols_prof:
        # Matrícula explícita — usada quando não dá pra extrair do e-mail (contas locais
        # sem e-mail institucional). Tem prioridade sobre a extração automática — 27/08/2026.
        conn.execute("ALTER TABLE professores ADD COLUMN matricula TEXT")

    # Módulo Administrativo: solicitações de afastamento (atestado/permissão/abono) com
    # anexo salvo no Google Drive — 25/08/2026.
    conn.execute("""CREATE TABLE IF NOT EXISTS afastamentos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        professor_id INTEGER NOT NULL,
        tipo TEXT NOT NULL,
        data_inicio TEXT NOT NULL,
        data_fim TEXT NOT NULL,
        observacao TEXT,
        arquivo_nome TEXT,
        arquivo_drive_id TEXT,
        arquivo_drive_link TEXT,
        status_upload TEXT NOT NULL DEFAULT 'pendente',
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (professor_id) REFERENCES professores(id) ON DELETE CASCADE
    )""")
    cols_afast = {row[1] for row in conn.execute("PRAGMA table_info(afastamentos)").fetchall()}
    if "horario_inicio" not in cols_afast:
        # Só preenchido quando o tipo é 'Permissão de ausência' — a pessoa saiu/voltou
        # num horário específico do dia, não o dia inteiro (26/08/2026).
        conn.execute("ALTER TABLE afastamentos ADD COLUMN horario_inicio TEXT")
    if "horario_fim" not in cols_afast:
        conn.execute("ALTER TABLE afastamentos ADD COLUMN horario_fim TEXT")
    if "horas_compensar" not in cols_afast:
        # Só preenchido quando o tipo é 'Compensação de horas' — em vez de horário de
        # retorno, registra quantas horas a pessoa precisa compensar depois
        # (06/09/2026, a pedido de Felipe).
        conn.execute("ALTER TABLE afastamentos ADD COLUMN horas_compensar TEXT")

    # Avisos da gestão para toda a plataforma (22/10/2026)
    conn.execute("""CREATE TABLE IF NOT EXISTS avisos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        titulo TEXT NOT NULL,
        mensagem TEXT NOT NULL,
        tipo TEXT NOT NULL DEFAULT 'info',
        inicio TEXT,
        fim TEXT,
        link_texto TEXT,
        link_url TEXT,
        fixado INTEGER NOT NULL DEFAULT 0,
        ativo INTEGER NOT NULL DEFAULT 1,
        criado_por_professor_id INTEGER,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS avisos_dispensados (
        aviso_id INTEGER NOT NULL,
        professor_id INTEGER NOT NULL,
        dispensado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aviso_id, professor_id)
    )""")

    # Contingência do ponto: ocorrências indevidas registradas pelos profissionais — 28/10/2026.
    conn.execute("""CREATE TABLE IF NOT EXISTS ponto_contingencia (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        professor_id INTEGER NOT NULL,
        data_inicio TEXT NOT NULL,
        data_fim TEXT NOT NULL,
        turno TEXT,
        problema TEXT NOT NULL,
        desconto TEXT NOT NULL,
        horas_desconto TEXT,
        justificativa TEXT NOT NULL,
        arquivo_nome TEXT,
        arquivo_drive_id TEXT,
        arquivo_drive_link TEXT,
        status_upload TEXT NOT NULL DEFAULT 'sem_documento',
        status TEXT NOT NULL DEFAULT 'pendente',
        parecer_gestao TEXT,
        criado_por_professor_id INTEGER,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        atualizado_em TIMESTAMP,
        FOREIGN KEY (professor_id) REFERENCES professores(id)
    )""")

    # Folgas e abonos do TRE (serviço à Justiça Eleitoral) — 27/10/2026.
    conn.execute("""CREATE TABLE IF NOT EXISTS tre_registros (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        professor_id INTEGER NOT NULL,
        eleicao TEXT NOT NULL,
        funcao TEXT,
        dias_servico_json TEXT NOT NULL DEFAULT '[]',
        folgas_direito INTEGER,
        folgas_usufruidas_json TEXT NOT NULL DEFAULT '[]',
        observacao TEXT,
        arquivo_nome TEXT,
        arquivo_drive_id TEXT,
        arquivo_drive_link TEXT,
        status_upload TEXT NOT NULL DEFAULT 'sem_documento',
        criado_por_professor_id INTEGER,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        atualizado_em TIMESTAMP,
        FOREIGN KEY (professor_id) REFERENCES professores(id)
    )""")

    # Atestado médico de ALUNOS — mesma estrutura dos afastamentos de profissionais,
    # cadastrado por Apoio/Gestão. Anexo salvo numa pasta separada do Drive (27/08/2026).
    conn.execute("""CREATE TABLE IF NOT EXISTS atestados_alunos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        data_inicio TEXT NOT NULL,
        data_fim TEXT NOT NULL,
        observacao TEXT,
        arquivo_nome TEXT,
        arquivo_drive_id TEXT,
        arquivo_drive_link TEXT,
        status_upload TEXT NOT NULL DEFAULT 'pendente',
        criado_por_professor_id INTEGER,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        atualizado_em TIMESTAMP,
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE,
        FOREIGN KEY (criado_por_professor_id) REFERENCES professores(id)
    )""")

    # Ocorrências disciplinares de alunos (Orientação Educacional) — texto livre da
    # ocorrência, gera documento formatado com cabeçalho da escola sob demanda, sem
    # depender de upload nem de IA externa (28/08/2026).
    conn.execute("""CREATE TABLE IF NOT EXISTS ocorrencias_alunos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        tipo TEXT NOT NULL,
        data_ocorrencia TEXT NOT NULL,
        descricao TEXT NOT NULL,
        encaminhamento TEXT,
        criado_por_professor_id INTEGER,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        atualizado_em TIMESTAMP,
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE,
        FOREIGN KEY (criado_por_professor_id) REFERENCES professores(id)
    )""")
    cols_ocorr = {row[1] for row in conn.execute("PRAGMA table_info(ocorrencias_alunos)").fetchall()}
    if "natureza_registro" not in cols_ocorr:
        # 'ocorrencia' (disciplinar) ou 'atendimento' (acolhimento/orientação geral,
        # sem classificação disciplinar) — 02/09/2026.
        conn.execute("ALTER TABLE ocorrencias_alunos ADD COLUMN natureza_registro TEXT NOT NULL DEFAULT 'ocorrencia'")
    if "outro_aluno_envolvido" not in cols_ocorr:
        conn.execute("ALTER TABLE ocorrencias_alunos ADD COLUMN outro_aluno_envolvido TEXT")
    if "natureza_ato" not in cols_ocorr:
        # leve/medio/grave/infracional — Art. 74 do regimento (documento anexado por Felipe)
        conn.execute("ALTER TABLE ocorrencias_alunos ADD COLUMN natureza_ato TEXT")
    if "medida_disciplinar" not in cols_ocorr:
        # Medida aplicada conforme Art. 80 do regimento — 02/09/2026.
        conn.execute("ALTER TABLE ocorrencias_alunos ADD COLUMN medida_disciplinar TEXT")
    if "assinantes_json" not in cols_ocorr:
        # Profissionais que assinam o documento (lista de {nome, cargo}) — 22/10/2026.
        conn.execute("ALTER TABLE ocorrencias_alunos ADD COLUMN assinantes_json TEXT")
    if "grupo_id" not in cols_ocorr:
        # Mesma ocorrência registrada para VÁRIOS alunos (30/11/2026): cada aluno tem o seu
        # próprio registro (na pasta dele) e todos compartilham o mesmo grupo_id.
        conn.execute("ALTER TABLE ocorrencias_alunos ADD COLUMN grupo_id INTEGER")
    if "assinatura_aluno" not in cols_ocorr:
        # Linha de assinatura do(a) aluno(a) no documento passa a ser OPCIONAL (24/11/2026,
        # Felipe). Padrão 0 = sem a linha (vale também para os registros antigos).
        conn.execute("ALTER TABLE ocorrencias_alunos ADD COLUMN assinatura_aluno INTEGER NOT NULL DEFAULT 0")

    # Nome corrigido pelo administrador (✏️ Nome em Usuários) não pode ser sobrescrito pelo
    # nome da conta Google a cada login — antes a correção "sumia" no login seguinte (24/11/2026).
    cols_prof_nome = {row[1] for row in conn.execute("PRAGMA table_info(professores)").fetchall()}
    if "nome_editado" not in cols_prof_nome:
        conn.execute("ALTER TABLE professores ADD COLUMN nome_editado INTEGER NOT NULL DEFAULT 0")
    # Correção pedida por Felipe em 24/11/2026: "Felipe Nobrega" (nome da conta Google) →
    # nome completo, no cadastro e nos documentos de ocorrência já registrados.
    for _p in conn.execute("SELECT id, nome FROM professores WHERE COALESCE(nome_editado,0) = 0").fetchall():
        if _nome_comparavel(_p["nome"]) == "felipe nobrega":
            _renomear_profissional(conn, _p["id"], _p["nome"], "Luis Felipe da Silva Nóbrega")

    # ============ DOCUMENTO NORTEADOR (planejamento bimestral/trimestral) — 04/09/2026 ============
    # Referencial Curricular: disciplina → ano → trimestre → unidade temática, com objetos
    # de conhecimento (texto) e habilidades BNCC ligadas à tabela habilidades_bncc que já existe.
    conn.execute("""CREATE TABLE IF NOT EXISTS referencial_curricular (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        disciplina_id INTEGER NOT NULL,
        ano_escolaridade TEXT NOT NULL,
        trimestre INTEGER NOT NULL,
        unidade_tematica TEXT NOT NULL,
        objetos_conhecimento TEXT NOT NULL,
        ordem INTEGER NOT NULL DEFAULT 0,
        FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS referencial_curricular_habilidades (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        referencial_id INTEGER NOT NULL,
        habilidade_id INTEGER NOT NULL,
        FOREIGN KEY (referencial_id) REFERENCES referencial_curricular(id) ON DELETE CASCADE,
        FOREIGN KEY (habilidade_id) REFERENCES habilidades_bncc(id)
    )""")

    # Calendário do trimestre — compartilhado entre TODAS as disciplinas (confirmado por
    # Felipe). "Semanas" são as linhas normais da tabela; "alertas" são os avisos de
    # largura total que aparecem entre semanas (feriados, provas, prazos etc.).
    conn.execute("""CREATE TABLE IF NOT EXISTS calendario_semanas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        trimestre INTEGER NOT NULL,
        ano_letivo INTEGER NOT NULL,
        ordem INTEGER NOT NULL,
        label TEXT NOT NULL,
        nota TEXT
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS calendario_alertas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        trimestre INTEGER NOT NULL,
        ano_letivo INTEGER NOT NULL,
        ordem_apos_semana_id INTEGER,
        texto TEXT NOT NULL,
        FOREIGN KEY (ordem_apos_semana_id) REFERENCES calendario_semanas(id) ON DELETE CASCADE
    )""")

    # Documento Norteador em si — um por disciplina+trimestre+ano_letivo.
    conn.execute("""CREATE TABLE IF NOT EXISTS documentos_norteadores (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        disciplina_id INTEGER NOT NULL,
        trimestre INTEGER NOT NULL,
        ano_letivo INTEGER NOT NULL,
        aulas_semanais INTEGER,
        planejamento_nota TEXT,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        atualizado_em TIMESTAMP,
        UNIQUE(disciplina_id, trimestre, ano_letivo),
        FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS documento_norteador_docentes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        documento_id INTEGER NOT NULL,
        ano_escolaridade TEXT NOT NULL,
        professor_id INTEGER,
        nome_livre TEXT,
        FOREIGN KEY (documento_id) REFERENCES documentos_norteadores(id) ON DELETE CASCADE,
        FOREIGN KEY (professor_id) REFERENCES professores(id)
    )""")
    # Planejamento único por área/ano (confirmado por Felipe) — uma linha por semana do
    # calendário, compartilhada entre todos os docentes daquele ano+disciplina.
    conn.execute("""CREATE TABLE IF NOT EXISTS documento_norteador_semanas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        documento_id INTEGER NOT NULL,
        ano_escolaridade TEXT NOT NULL,
        calendario_semana_id INTEGER NOT NULL,
        objeto_conhecimento TEXT,
        objetivo_aprendizagem TEXT,
        atividade TEXT,
        atualizado_por_professor_id INTEGER,
        atualizado_em TIMESTAMP,
        UNIQUE(documento_id, ano_escolaridade, calendario_semana_id),
        FOREIGN KEY (documento_id) REFERENCES documentos_norteadores(id) ON DELETE CASCADE,
        FOREIGN KEY (calendario_semana_id) REFERENCES calendario_semanas(id)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS documento_norteador_semana_habilidades (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        semana_id INTEGER NOT NULL,
        habilidade_id INTEGER NOT NULL,
        FOREIGN KEY (semana_id) REFERENCES documento_norteador_semanas(id) ON DELETE CASCADE,
        FOREIGN KEY (habilidade_id) REFERENCES habilidades_bncc(id)
    )""")

    # Atividade por docente (06/09/2026, a pedido de Felipe): habilidades/objeto/objetivo
    # continuam únicos por semana (compartilhados entre todos os docentes daquele ano —
    # é o mesmo conteúdo curricular). Mas a ATIVIDADE em si pode ser diferente por
    # professor, já que professores diferentes atendendo turmas diferentes do mesmo ano
    # (ex: 801/802/803 com o Prof. X, 804/805/806 com a Prof.ª Y) costumam abordar o
    # mesmo conteúdo de formas diferentes. Cada linha aqui é a atividade de UM docente
    # vinculado (documento_norteador_docentes.id, que cobre tanto professor com conta
    # quanto "nome_livre" sem conta) pra UMA semana. A coluna "atividade" antiga que
    # ficava em documento_norteador_semanas não é mais escrita a partir de agora (fica
    # congelada como histórico do que existia antes dessa mudança).
    conn.execute("""CREATE TABLE IF NOT EXISTS documento_norteador_semana_atividades (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        semana_id INTEGER NOT NULL,
        docente_vinculo_id INTEGER NOT NULL,
        atividade TEXT,
        atualizado_em TIMESTAMP,
        UNIQUE(semana_id, docente_vinculo_id),
        FOREIGN KEY (semana_id) REFERENCES documento_norteador_semanas(id) ON DELETE CASCADE,
        FOREIGN KEY (docente_vinculo_id) REFERENCES documento_norteador_docentes(id) ON DELETE CASCADE
    )""")
    _migrar_atividades_por_docente(conn)

    cols_q = {row[1] for row in conn.execute("PRAGMA table_info(questoes)").fetchall()}
    if "ano" not in cols_q:
        conn.execute("ALTER TABLE questoes ADD COLUMN ano TEXT")
    if "criada_por_professor_id" not in cols_q:
        conn.execute("ALTER TABLE questoes ADD COLUMN criada_por_professor_id INTEGER")
    if "tipo" not in cols_q:
        conn.execute("ALTER TABLE questoes ADD COLUMN tipo TEXT DEFAULT 'multipla_escolha'")
        # Questões antigas viram múltipla escolha (que era o único tipo até agora)
        conn.execute("UPDATE questoes SET tipo = 'multipla_escolha' WHERE tipo IS NULL")
    if "anulada" not in cols_q:
        conn.execute("ALTER TABLE questoes ADD COLUMN anulada INTEGER DEFAULT 0")
    if "gabarito_original" not in cols_q:
        conn.execute("ALTER TABLE questoes ADD COLUMN gabarito_original TEXT")

    # Migração: respostas ganham coluna pra V/F e Associação (JSON)
    cols_resp = {row[1] for row in conn.execute("PRAGMA table_info(respostas)").fetchall()}
    if "dados_extra" not in cols_resp:
        conn.execute("ALTER TABLE respostas ADD COLUMN dados_extra TEXT")
    if "credito_anulacao" not in cols_resp:
        conn.execute("ALTER TABLE respostas ADD COLUMN credito_anulacao INTEGER DEFAULT 0")
    if "resposta_texto" not in cols_resp:
        # Texto livre do aluno pra questões discursivas na aplicação online (12/08/2026)
        conn.execute("ALTER TABLE respostas ADD COLUMN resposta_texto TEXT")

    # Tabelas pra V ou F
    conn.execute("""CREATE TABLE IF NOT EXISTS vf_afirmacoes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        questao_id INTEGER NOT NULL,
        ordem INTEGER NOT NULL,
        texto TEXT NOT NULL,
        gabarito TEXT NOT NULL CHECK(gabarito IN ('V','F')),
        FOREIGN KEY (questao_id) REFERENCES questoes(id) ON DELETE CASCADE
    )""")

    # Tabelas pra Associação de colunas
    conn.execute("""CREATE TABLE IF NOT EXISTS assoc_itens_a (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        questao_id INTEGER NOT NULL,
        ordem INTEGER NOT NULL,
        texto TEXT NOT NULL,
        gabarito_letra TEXT NOT NULL,
        FOREIGN KEY (questao_id) REFERENCES questoes(id) ON DELETE CASCADE
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS assoc_itens_b (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        questao_id INTEGER NOT NULL,
        letra TEXT NOT NULL,
        texto TEXT NOT NULL,
        FOREIGN KEY (questao_id) REFERENCES questoes(id) ON DELETE CASCADE
    )""")
    # Migrations multi-prof + gestão
    cols_p = {row[1] for row in conn.execute("PRAGMA table_info(provas)").fetchall()}
    if "criada_por_professor_id" not in cols_p:
        conn.execute("ALTER TABLE provas ADD COLUMN criada_por_professor_id INTEGER")
    if "status_revisao" not in cols_p:
        conn.execute("ALTER TABLE provas ADD COLUMN status_revisao TEXT NOT NULL DEFAULT 'rascunho'")
    if "obs_gestao" not in cols_p:
        conn.execute("ALTER TABLE provas ADD COLUMN obs_gestao TEXT")
    if "revisado_por_id" not in cols_p:
        conn.execute("ALTER TABLE provas ADD COLUMN revisado_por_id INTEGER")
    if "revisado_em" not in cols_p:
        conn.execute("ALTER TABLE provas ADD COLUMN revisado_em TIMESTAMP")
    cols_a = {row[1] for row in conn.execute("PRAGMA table_info(aplicacoes)").fetchall()}
    if "criada_por_professor_id" not in cols_a:
        conn.execute("ALTER TABLE aplicacoes ADD COLUMN criada_por_professor_id INTEGER")
    if "mostrar_resultado_aluno" not in cols_a:
        # Flag: professor decide se aluno vê nota/gabarito ao entregar (12/08/2026).
        # Default 1 (mostra) — preserva o comportamento atual para aplicações já existentes.
        conn.execute("ALTER TABLE aplicacoes ADD COLUMN mostrar_resultado_aluno INTEGER NOT NULL DEFAULT 1")
    cols_prof = {row[1] for row in conn.execute("PRAGMA table_info(professores)").fetchall()}
    if "is_gestor" not in cols_prof:
        conn.execute("ALTER TABLE professores ADD COLUMN is_gestor INTEGER NOT NULL DEFAULT 0")
    if "status" not in cols_prof:
        conn.execute("ALTER TABLE professores ADD COLUMN status TEXT NOT NULL DEFAULT 'ativo'")
        conn.execute("UPDATE professores SET status = 'ativo' WHERE status IS NULL OR status = ''")
    # Simulado
    conn.execute("""CREATE TABLE IF NOT EXISTS simulados (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nome TEXT NOT NULL,
        trimestre INTEGER NOT NULL,
        ano INTEGER NOT NULL,
        ano_escolaridade INTEGER,
        pontuacao_total REAL NOT NULL DEFAULT 10.0,
        status TEXT NOT NULL DEFAULT 'montagem',
        dia INTEGER NOT NULL DEFAULT 1,
        ordem INTEGER NOT NULL DEFAULT 0,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        criado_por_professor_id INTEGER,
        FOREIGN KEY (criado_por_professor_id) REFERENCES professores(id)
    )""")
    # Migration para bancos existentes
    cols_sim = {row[1] for row in conn.execute("PRAGMA table_info(simulados)").fetchall()}
    if "ano_escolaridade" not in cols_sim:
        conn.execute("ALTER TABLE simulados ADD COLUMN ano_escolaridade INTEGER")
    if "ordem" not in cols_sim:
        conn.execute("ALTER TABLE simulados ADD COLUMN ordem INTEGER NOT NULL DEFAULT 0")
        sims = conn.execute("SELECT id FROM simulados ORDER BY ano DESC, trimestre DESC, id DESC").fetchall()
        for i, s in enumerate(sims):
            conn.execute("UPDATE simulados SET ordem = ? WHERE id = ?", (i, s["id"]))
    if "dia" not in cols_sim:
        conn.execute("ALTER TABLE simulados ADD COLUMN dia INTEGER NOT NULL DEFAULT 1")
    if "turma_id" in cols_sim:
        pass  # mantém coluna legada sem remover
    conn.execute("""CREATE TABLE IF NOT EXISTS simulado_blocos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        simulado_id INTEGER NOT NULL,
        numero INTEGER NOT NULL,
        disciplina_id INTEGER NOT NULL,
        n_questoes INTEGER NOT NULL DEFAULT 10,
        tempo_minutos INTEGER NOT NULL DEFAULT 25,
        status TEXT NOT NULL DEFAULT 'aguardando',
        professor_id INTEGER,
        FOREIGN KEY (simulado_id) REFERENCES simulados(id) ON DELETE CASCADE,
        FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id),
        FOREIGN KEY (professor_id) REFERENCES professores(id)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS simulado_questoes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        bloco_id INTEGER NOT NULL,
        questao_id INTEGER NOT NULL,
        ordem INTEGER NOT NULL DEFAULT 0,
        FOREIGN KEY (bloco_id) REFERENCES simulado_blocos(id) ON DELETE CASCADE,
        FOREIGN KEY (questao_id) REFERENCES questoes(id)
    )""")

    # Texto-base compartilhado por várias questões (13/10/2026)
    conn.execute("""CREATE TABLE IF NOT EXISTS textos_compartilhados (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        titulo TEXT,
        conteudo TEXT NOT NULL,
        fonte TEXT,
        imagem_caminho TEXT,
        imagem_legenda TEXT,
        imagem_fonte TEXT,
        disciplina_id INTEGER,
        ano TEXT,
        criado_por_professor_id INTEGER,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")
    cols_q_tc = {row[1] for row in conn.execute("PRAGMA table_info(questoes)").fetchall()}
    if "texto_compartilhado_id" not in cols_q_tc:
        conn.execute("ALTER TABLE questoes ADD COLUMN texto_compartilhado_id INTEGER")

    # Limpeza: remove vínculos de simulado que apontam para questões que não existem mais
    # (a exclusão de questão antiga não limpava esses vínculos e eles "ocupavam vaga" no bloco).
    conn.execute("DELETE FROM simulado_questoes WHERE questao_id NOT IN (SELECT id FROM questoes)")

    # ── BOLETIM / CONSELHO DE CLASSE (incorporado 05/08/2026) ──────────────
    # Reaproveita alunos/turmas/disciplinas/professores já existentes. As 3
    # tabelas abaixo guardam os dados por TRIMESTRE+ANO desde o início, pra
    # não sobrescrever um trimestre com o seguinte.
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_medias (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        disciplina_id INTEGER NOT NULL,
        trimestre INTEGER NOT NULL,
        ano INTEGER NOT NULL,
        nota REAL,
        nota_texto TEXT,
        UNIQUE(aluno_id, disciplina_id, trimestre, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE,
        FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_faltas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        disciplina_id INTEGER NOT NULL,
        trimestre INTEGER NOT NULL,
        ano INTEGER NOT NULL,
        faltas INTEGER NOT NULL DEFAULT 0,
        UNIQUE(aluno_id, disciplina_id, trimestre, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE,
        FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_analise (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        disciplina_id INTEGER NOT NULL,
        professor_id INTEGER,
        trimestre INTEGER NOT NULL,
        ano INTEGER NOT NULL,
        emocional TEXT,
        apoio INTEGER NOT NULL DEFAULT 0,
        alfabetizacao INTEGER NOT NULL DEFAULT 0,
        faltoso INTEGER NOT NULL DEFAULT 0,
        faltoso_json TEXT,
        observacao TEXT,
        atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aluno_id, disciplina_id, trimestre, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE,
        FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id),
        FOREIGN KEY (professor_id) REFERENCES professores(id)
    )""")
    # Enturmação do ano seguinte (09/12/2026): indicação de cada professor (por disciplina) na
    # Análise COC do 3º trimestre + decisão final da gestão no painel.
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_enturmacao (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        disciplina_id INTEGER NOT NULL,
        professor_id INTEGER,
        ano INTEGER NOT NULL,
        indicacao TEXT,
        turma_destino_id INTEGER,
        separar_json TEXT,
        motivo TEXT,
        atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aluno_id, disciplina_id, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_enturmacao_decisao (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        ano INTEGER NOT NULL,
        turma_destino TEXT,
        observacao TEXT,
        decidido_por INTEGER,
        decidido_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aluno_id, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE
    )""")
    # Conselho de Classe (09/12/2026 — Encerramento 2026 SME): dias letivos, aprovação pelo COC por
    # componente (altera a nota do 3º tri ou da Prova Final), decisão por aluno e dados da ata.
    # Situação do aluno no e-cidade (MA, TR, TF, EV, TT...) gravada a cada importação e
    # particularidades do ano (matrícula em curso, trimestres avaliados) — 09/12/2026.
    conn.execute("""CREATE TABLE IF NOT EXISTS ecidade_situacao (
        id INTEGER PRIMARY KEY AUTOINCREMENT, aluno_id INTEGER NOT NULL, ano INTEGER NOT NULL, trimestre INTEGER NOT NULL,
        sigla TEXT, atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP, UNIQUE(aluno_id, ano, trimestre),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS coc_particularidade (
        id INTEGER PRIMARY KEY AUTOINCREMENT, aluno_id INTEGER NOT NULL, ano INTEGER NOT NULL, data_matricula TEXT,
        origem TEXT, tri_avaliados TEXT, excecoes_json TEXT, observacao TEXT, atualizado_por INTEGER,
        atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP, UNIQUE(aluno_id, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE)""")
    if "externa" not in {r[1] for r in conn.execute("PRAGMA table_info(boletim_medias)")}:
        conn.execute("ALTER TABLE boletim_medias ADD COLUMN externa INTEGER NOT NULL DEFAULT 0")
    conn.execute("""CREATE TABLE IF NOT EXISTS coc_config (
        ano INTEGER PRIMARY KEY, dias_t1 INTEGER, dias_t2 INTEGER, dias_t3 INTEGER)""")
    _cols_cfg = {r[1] for r in conn.execute("PRAGMA table_info(coc_config)")}
    for _c in ("t1_ini", "t1_fim", "t2_ini", "t2_fim", "t3_ini", "t3_fim"):
        if _c not in _cols_cfg:
            conn.execute(f"ALTER TABLE coc_config ADD COLUMN {_c} TEXT")
    conn.execute("""CREATE TABLE IF NOT EXISTS coc_aprovacao_disc (
        id INTEGER PRIMARY KEY AUTOINCREMENT, aluno_id INTEGER NOT NULL, ano INTEGER NOT NULL, disciplina TEXT NOT NULL,
        etapa TEXT NOT NULL, criado_por INTEGER, criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aluno_id, ano, disciplina), FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS coc_decisao_aluno (
        id INTEGER PRIMARY KEY AUTOINCREMENT, aluno_id INTEGER NOT NULL, ano INTEGER NOT NULL, resultado TEXT,
        freq_situacao TEXT, periodo_ini TEXT, periodo_fim TEXT, nao_fez_pf INTEGER NOT NULL DEFAULT 0, curriculo_ee TEXT,
        observacao TEXT, decidido_por INTEGER, decidido_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aluno_id, ano), FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS coc_ata_turma (
        id INTEGER PRIMARY KEY AUTOINCREMENT, turma_id INTEGER NOT NULL, ano INTEGER NOT NULL, data_coc3 TEXT, data_final TEXT,
        participantes_coc3 TEXT, participantes_final TEXT, obs_coc3 TEXT, obs_final TEXT,
        atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP, UNIQUE(turma_id, ano))""")
    # Resultado Final do ano (08/12/2026): nota da Recuperação Final, decisão do Conselho de
    # Classe Final e total de aulas dadas (para a frequência; turma_id 0 = padrão da escola).
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_recuperacao_final (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        disciplina_id INTEGER NOT NULL,
        ano INTEGER NOT NULL,
        nota REAL,
        lancado_por INTEGER,
        lancado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aluno_id, disciplina_id, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_resultado_final (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        aluno_id INTEGER NOT NULL,
        ano INTEGER NOT NULL,
        decisao TEXT,
        observacao TEXT,
        decidido_por INTEGER,
        decidido_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(aluno_id, ano),
        FOREIGN KEY (aluno_id) REFERENCES alunos(id) ON DELETE CASCADE
    )""")
    try:
        conn.execute("""INSERT OR IGNORE INTO coc_decisao_aluno (aluno_id, ano, resultado, observacao, decidido_por, decidido_em)
                        SELECT aluno_id, ano, CASE decisao WHEN 'aprovado_conselho' THEN 'AP' ELSE 'REP' END, observacao,
                               decidido_por, decidido_em
                        FROM boletim_resultado_final WHERE decisao IN ('aprovado_conselho', 'retido')""")
        conn.execute("DELETE FROM boletim_resultado_final")
    except sqlite3.Error:
        pass
    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_aulas_dadas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ano INTEGER NOT NULL,
        turma_id INTEGER NOT NULL DEFAULT 0,
        total_aulas INTEGER,
        UNIQUE(ano, turma_id)
    )""")

    conn.execute("""CREATE TABLE IF NOT EXISTS boletim_professor_turma (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        professor_id INTEGER NOT NULL,
        turma_id INTEGER NOT NULL,
        disciplina_id INTEGER NOT NULL,
        UNIQUE(professor_id, turma_id, disciplina_id),
        FOREIGN KEY (professor_id) REFERENCES professores(id) ON DELETE CASCADE,
        FOREIGN KEY (turma_id) REFERENCES turmas(id) ON DELETE CASCADE,
        FOREIGN KEY (disciplina_id) REFERENCES disciplinas(id)
    )""")

    # Migrações — cobre bancos onde essas tabelas já existiam ANTES dessas colunas serem
    # adicionadas (CREATE TABLE IF NOT EXISTS não altera uma tabela que já existe).
    cols_bm = {row[1] for row in conn.execute("PRAGMA table_info(boletim_medias)").fetchall()}
    if "nota_texto" not in cols_bm:
        conn.execute("ALTER TABLE boletim_medias ADD COLUMN nota_texto TEXT")
    cols_ba = {row[1] for row in conn.execute("PRAGMA table_info(boletim_analise)").fetchall()}
    if "faltoso" not in cols_ba:
        conn.execute("ALTER TABLE boletim_analise ADD COLUMN faltoso INTEGER NOT NULL DEFAULT 0")

    # Rodam por último, depois de TODAS as tabelas/colunas acima já existirem — ambas
    # fazem SELECT/UPDATE em tabelas como simulado_blocos, boletim_medias,
    # boletim_professor_turma etc., que só são criadas mais acima nesta função
    # (06/09/2026: corrigido depois de notar que essas duas rodavam cedo demais).
    _consolidar_disciplinas_duplicadas(conn)
    _limpar_documentos_norteadores_subdisciplina(conn)
    _seed_referencial_curricular(conn)

    conn.commit()
    conn.close()


init_db()


# ==========================================
#  FILA GLOBAL DE ESCANEAMENTO (OMR EM SEGUNDO PLANO)
# ==========================================
# Processa os cartões de TODOS os professores em segundo plano, sem travar o
# servidor. Cada foto vira um "item" numa fila global (FIFO); alguns
# "trabalhadores" (workers) vão pegando item por item e processando em
# threads separadas (usando a correção já aplicada com asyncio.to_thread).
#
# IMPORTANTE: essa fila fica em memória. Se o serviço for reiniciado
# (systemctl restart) no meio de um processamento, os lotes em andamento se
# perdem e precisam ser reenviados pelo professor.

N_WORKERS_ESCANEAMENTO = 2  # processos "trabalhadores" simultâneos; pode subir para 3-4 numa VM maior (e2-medium+)

FILAS_ESCANEAMENTO: dict = {}          # lote_id -> job (dict)
FILA_GLOBAL_ESCANEAMENTO: "asyncio.Queue" = None  # criada no startup do app (ou sob demanda, ver _garantir_fila_escaneamento)
TEMPOS_GLOBAIS_ESCANEAMENTO = deque(maxlen=30)    # últimos tempos de processamento (segundos), pra estimar ETA
_WORKERS_ESCANEAMENTO_INICIADOS = False


def _garantir_fila_escaneamento():
    """Cria a fila global e os workers se ainda não existirem. Serve tanto pro evento
    de startup normal quanto como proteção: se por algum motivo o startup não tiver
    rodado (ex.: variação de como o servidor foi iniciado), a fila se cria sozinha na
    primeira vez que alguém tentar escanear, em vez de quebrar com 'internal server error'."""
    global FILA_GLOBAL_ESCANEAMENTO, _WORKERS_ESCANEAMENTO_INICIADOS
    if FILA_GLOBAL_ESCANEAMENTO is None:
        FILA_GLOBAL_ESCANEAMENTO = asyncio.Queue()
    if not _WORKERS_ESCANEAMENTO_INICIADOS:
        _WORKERS_ESCANEAMENTO_INICIADOS = True
        for i in range(N_WORKERS_ESCANEAMENTO):
            asyncio.create_task(_worker_escaneamento(i))


def _novo_lote_escaneamento(tipo: str, contexto: dict, arquivos: list) -> str:
    """Cria um lote de escaneamento e enfileira cada foto como um item.
    arquivos: lista de tuplas (filename, image_bytes). Retorna o lote_id."""
    _garantir_fila_escaneamento()
    lote_id = uuid.uuid4().hex[:12]
    agora = time.monotonic()
    itens = []
    for i, (filename, image_bytes) in enumerate(arquivos):
        itens.append({
            "idx": i, "filename": filename, "bytes": image_bytes,
            "status": "pendente", "resultado": None,
            "seq": agora + i * 1e-6,
        })
    job = {
        "id": lote_id, "tipo": tipo, "contexto": contexto,
        "itens": itens, "total": len(itens), "processados": 0,
        "criado_em": datetime.now(), "concluido": len(itens) == 0,
    }
    FILAS_ESCANEAMENTO[lote_id] = job
    for item in itens:
        FILA_GLOBAL_ESCANEAMENTO.put_nowait((lote_id, item["idx"]))
    return lote_id


async def _enriquecer_item_simulado(job: dict, item: dict):
    """Para simulados: anota nome do aluno, se já tem entrega e se é duplicata dentro do
    próprio lote — SEM gravar nada no banco ainda. A gravação só acontece quando o
    professor revisa e confirma (igual já funciona na prova normal)."""
    resultado = item["resultado"]
    ctx = job["contexto"]
    if not resultado or not resultado.get("success"):
        return
    conn = get_db()
    try:
        aluno_id = resultado["aluno_id"]
        aluno = conn.execute("SELECT * FROM alunos WHERE id = ?", (aluno_id,)).fetchone()
        if not aluno:
            item["resultado"] = {"success": False, "error": f"Aluno {aluno_id} não encontrado.",
                                  "filename": item["filename"]}
            return
        item["resultado"]["aluno_nome"] = aluno["nome"]
        item["resultado"]["aluno_numero"] = aluno["numero"]
        item["resultado"]["aluno_codigo"] = aluno["codigo_unico"]
        item["resultado"]["ja_entregue"] = conn.execute(
            "SELECT id FROM entregas WHERE aplicacao_id = ? AND aluno_id = ?",
            (ctx["app_id"], aluno_id)
        ).fetchone() is not None
        item["resultado"]["duplicado"] = aluno_id in ctx.setdefault("_alunos_no_lote", set())
        ctx["_alunos_no_lote"].add(aluno_id)
    finally:
        conn.close()


async def _enriquecer_item_prova(job: dict, item: dict):
    """Para prova normal: só anota o nome do aluno no resultado (não mexe em mais
    nada — diferente do simulado, a prova normal já trata duplicata/entrega em
    outro lugar). Serve pra mostrar o nome na lista ao vivo de progresso do
    escaneamento, em vez de só um contador (28/07/2026)."""
    resultado = item["resultado"]
    if not resultado or not resultado.get("success"):
        return
    aluno_id = resultado.get("aluno_id")
    if not aluno_id:
        return
    conn = get_db()
    try:
        aluno = conn.execute("SELECT nome FROM alunos WHERE id = ?", (aluno_id,)).fetchone()
        if aluno:
            item["resultado"]["aluno_nome"] = aluno["nome"]
    finally:
        conn.close()


async def _worker_escaneamento(worker_num: int):
    """Loop infinito: pega o próximo item da fila global e processa (numa thread separada,
    sem travar o servidor pros outros usuários)."""
    while True:
        lote_id, item_idx = await FILA_GLOBAL_ESCANEAMENTO.get()
        job = FILAS_ESCANEAMENTO.get(lote_id)
        if job is None:
            FILA_GLOBAL_ESCANEAMENTO.task_done()
            continue
        item = job["itens"][item_idx]
        item["status"] = "processando"
        t0 = time.monotonic()
        try:
            if not item["bytes"]:
                item["resultado"] = {"success": False, "error": "Arquivo vazio.", "filename": item["filename"]}
            elif job["tipo"] == "prova":
                ctx = job["contexto"]
                item["resultado"] = await asyncio.to_thread(
                    _processar_cartao_resposta, item["bytes"], ctx["n_questoes"],
                    filename=item["filename"] or "", questoes_info=ctx["questoes_info"]
                )
                await _enriquecer_item_prova(job, item)
            else:  # simulado
                ctx = job["contexto"]
                item["resultado"] = await asyncio.to_thread(
                    _processar_cartao_simulado, item["bytes"], ctx["blocos_info"], item["filename"] or ""
                )
                await _enriquecer_item_simulado(job, item)
        except Exception as e:
            item["resultado"] = {"success": False, "error": f"Erro inesperado no processamento: {e}",
                                  "filename": item["filename"]}
        finally:
            item["bytes"] = None  # libera a memória da foto assim que processa
            item["status"] = "concluido"
            dt = time.monotonic() - t0
            TEMPOS_GLOBAIS_ESCANEAMENTO.append(dt)
            job["processados"] += 1
            if job["processados"] >= job["total"]:
                job["concluido"] = True
            FILA_GLOBAL_ESCANEAMENTO.task_done()


@app.on_event("startup")
async def _iniciar_workers_escaneamento():
    _garantir_fila_escaneamento()
    try:
        _c = get_db()
        _n = _boletim_unificar_disciplinas(_c)
        _c.commit()
        _c.close()
        if _n:
            print(f"[boletim] {_n} registro(s) de nota/falta movidos para a disciplina padrão")
    except Exception as _e:
        print(f"[boletim] unificação de disciplinas falhou: {_e}")


def _status_lote_escaneamento(lote_id: str) -> Optional[dict]:
    """Monta o payload de status/progresso de um lote: quantos faltam, posição na
    fila global (cartões de outros lotes ainda na frente) e tempo estimado."""
    job = FILAS_ESCANEAMENTO.get(lote_id)
    if not job:
        return None

    tempo_medio = (sum(TEMPOS_GLOBAIS_ESCANEAMENTO) / len(TEMPOS_GLOBAIS_ESCANEAMENTO)) if TEMPOS_GLOBAIS_ESCANEAMENTO else 2.5

    pendentes_deste_lote = [it for it in job["itens"] if it["status"] == "pendente"]
    posicao_fila_global = 0
    if pendentes_deste_lote:
        primeiro_seq = pendentes_deste_lote[0]["seq"]
        for outro_job in FILAS_ESCANEAMENTO.values():
            for it in outro_job["itens"]:
                if it["status"] in ("pendente", "processando") and it["seq"] < primeiro_seq:
                    posicao_fila_global += 1

    itens_restantes = job["total"] - job["processados"]
    eta_segundos = math.ceil((posicao_fila_global + itens_restantes) / N_WORKERS_ESCANEAMENTO * tempo_medio) if itens_restantes else 0

    # Lista dos últimos cartões concluídos, pra mostrar um checklist ao vivo em vez
    # de só uma porcentagem abstrata (melhoria de UX, 28/07/2026 — inspirado em como
    # apps de mercado tipo ZipGrade mostram feedback item a item, não só um total).
    concluidos = [it for it in job["itens"] if it["status"] == "concluido"]
    concluidos_recentes = []
    for it in concluidos[-8:]:
        r = it.get("resultado") or {}
        ok = bool(r.get("success"))
        nome = r.get("aluno_nome") or it.get("filename") or "cartão"
        concluidos_recentes.append({
            "nome": nome,
            "ok": ok,
            "erro": (r.get("error") or "não foi possível ler") if not ok else None,
        })

    return {
        "lote_id": lote_id,
        "tipo": job["tipo"],
        "total": job["total"],
        "processados": job["processados"],
        "concluido": job["concluido"],
        "posicao_fila": posicao_fila_global,
        "eta_segundos": eta_segundos,
        "concluidos_recentes": concluidos_recentes,
        "redirect_url": job["contexto"].get("revisar_url") if job["concluido"] else None,
    }


# ==========================================
#  AUTENTICAÇÃO MULTI-PROFESSOR (D1)
# ==========================================

def _criar_sessao(professor_id: int, email: str) -> str:
    return _session_serializer.dumps({"professor_id": professor_id, "email": email})


def _ler_sessao(token: str) -> Optional[dict]:
    if not token:
        return None
    try:
        return _session_serializer.loads(token, max_age=SESSION_MAX_AGE)
    except (BadSignature, SignatureExpired):
        return None


def get_current_professor(request: Request) -> Optional[dict]:
    """Retorna dict com id/email/nome/is_admin do professor logado, ou None."""
    token = request.cookies.get(SESSION_COOKIE)
    payload = _ler_sessao(token)
    if not payload:
        return None
    conn = get_db()
    prof = conn.execute("SELECT * FROM professores WHERE id = ?", (payload["professor_id"],)).fetchone()
    conn.close()
    if not prof:
        return None
    return {
        "id": prof["id"], "email": prof["email"], "nome": prof["nome"],
        "foto_url": prof["foto_url"], "is_admin": bool(prof["is_admin"]), "is_gestor": bool(prof["is_gestor"] if "is_gestor" in prof.keys() else 0), "status": (prof["status"] if "status" in prof.keys() else "ativo"),
        "papel": (prof["papel"] if "papel" in prof.keys() else None),
        "senha_temporaria": bool(prof["senha_temporaria"]) if "senha_temporaria" in prof.keys() else False,
        "tipo_login": (prof["tipo_login"] if "tipo_login" in prof.keys() else "google"),
    }


# Rotas públicas (sem login)
PUBLIC_PATHS = {"/login", "/auth/google", "/auth/google/callback", "/auth/dev-login", "/login/local", "/logout", "/acesso-pendente", "/acesso-bloqueado",
                "/pre-matricula"}
# /pre-matricula/...: formulário PÚBLICO de pré-matrícula (responsáveis, sem login) — 27/11/2026.
PUBLIC_PREFIXES = ("/static/", "/responder/", "/pre-matricula/")
# Rotas que continuam acessíveis mesmo pra quem ainda não completou o onboarding
# (senão o próprio onboarding fica inacessível — causaria loop de redirecionamento).
ONBOARDING_ISENTAS = {"/onboarding", "/logout"}


@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    path = request.url.path
    if path in PUBLIC_PATHS or any(path.startswith(p) for p in PUBLIC_PREFIXES):
        return await call_next(request)
    prof = get_current_professor(request)
    if not prof:
        from_url = path + ("?" + request.url.query if request.url.query else "")
        return RedirectResponse(f"/login?next={urllib.parse.quote(from_url)}", status_code=303)
    status_prof = prof.get("status", "ativo")
    if status_prof == "pendente" and path != "/acesso-pendente":
        return RedirectResponse("/acesso-pendente", status_code=303)
    if status_prof == "bloqueado" and path != "/acesso-bloqueado":
        return RedirectResponse("/acesso-bloqueado", status_code=303)
    # Senha provisória (contas locais sem e-mail institucional): precisa trocar antes de
    # usar qualquer outra parte do sistema — 27/08/2026.
    if prof.get("senha_temporaria") and path not in ("/trocar-senha", "/logout"):
        return RedirectResponse("/trocar-senha", status_code=303)
    # Onboarding obrigatório (24/08/2026): professor sem papel definido (e que não é
    # admin) precisa escolher docente/gestão antes de usar o resto do sistema. Admin
    # nunca passa por isso — já enxerga a escola toda.
    if not prof.get("is_admin") and not prof.get("papel") and path not in ONBOARDING_ISENTAS:
        return RedirectResponse("/onboarding", status_code=303)
    # Apoio Educacional (Cuidadores/Agentes/Biblioteca/Apoio) só acessa a solicitação de
    # afastamento e os atestados de alunos — nenhuma outra área do sistema (25/08/2026,
    # ampliado em 27/08/2026 pros atestados de alunos).
    if prof.get("papel") == "apoio" and not prof.get("is_admin") and not prof.get("is_gestor"):
        if path.startswith("/administrativo/contingencia"):
            request.state.professor = prof
            token = _current_prof_ctx.set(prof)
            try:
                return await call_next(request)
            finally:
                _current_prof_ctx.reset(token)
        rotas_permitidas_apoio = {
            "/", "/administrativo/afastamentos/novo", "/administrativo/afastamentos", "/trocar-senha",
            "/administrativo/atestados-alunos/novo", "/administrativo/atestados-alunos",
            "/administrativo/atestados-alunos/relatorio",
        }
        eh_dispensar_aviso = path.startswith("/avisos/") and path.endswith("/dispensar")
        if path not in rotas_permitidas_apoio and not eh_dispensar_aviso and path not in ONBOARDING_ISENTAS:
            return RedirectResponse("/administrativo/afastamentos/novo", status_code=303)
    # Orientação Educacional só acessa suas próprias justificativas de ponto e o módulo
    # de ocorrências disciplinares — nenhuma outra área (28/08/2026, a pedido). A rota de
    # gerar documento tem um ID variável no meio (/orientacao/ocorrencias/{id}/documento),
    # por isso o cheque por prefixo/sufixo além do conjunto fixo.
    if prof.get("papel") == "orientacao" and not prof.get("is_admin") and not prof.get("is_gestor"):
        if path.startswith("/administrativo/contingencia"):
            request.state.professor = prof
            token = _current_prof_ctx.set(prof)
            try:
                return await call_next(request)
            finally:
                _current_prof_ctx.reset(token)
        rotas_permitidas_orientacao = {
            "/", "/administrativo/afastamentos/novo", "/administrativo/afastamentos", "/trocar-senha",
            "/orientacao/ocorrencias/novo", "/orientacao/ocorrencias",
        }
        eh_documento_ocorrencia = path.startswith("/orientacao/ocorrencias/") and (path.endswith("/documento") or path.startswith("/orientacao/ocorrencias/aluno/"))
        eh_dispensar_aviso = path.startswith("/avisos/") and path.endswith("/dispensar")
        if path not in rotas_permitidas_orientacao and not eh_documento_ocorrencia and not eh_dispensar_aviso and path not in ONBOARDING_ISENTAS:
            return RedirectResponse("/orientacao/ocorrencias/novo", status_code=303)
    request.state.professor = prof
    token = _current_prof_ctx.set(prof)
    try:
        return await call_next(request)
    finally:
        _current_prof_ctx.reset(token)


def _upsert_professor(email: str, nome: str, foto_url: Optional[str] = None) -> dict:
    """Cria ou atualiza professor. Primeiro = admin ativo. Demais = pendente até aprovação."""
    conn = get_db()
    existing = conn.execute("SELECT * FROM professores WHERE email = ?", (email,)).fetchone()
    if existing:
        # Nome corrigido pelo administrador fica valendo (não volta para o nome do Google).
        nome_editado = bool(existing["nome_editado"]) if "nome_editado" in existing.keys() else False
        conn.execute("UPDATE professores SET nome = ?, foto_url = ?, ultimo_acesso = CURRENT_TIMESTAMP WHERE id = ?",
                     (existing["nome"] if nome_editado else nome, foto_url, existing["id"]))
        prof_id = existing["id"]
        is_admin = bool(existing["is_admin"])
        is_gestor = bool(existing["is_gestor"] if "is_gestor" in existing.keys() else 0)
        status = existing["status"] if "status" in existing.keys() else "ativo"
    else:
        total = conn.execute("SELECT COUNT(*) AS c FROM professores").fetchone()["c"]
        is_admin_val = 1 if total == 0 else 0
        status_val = "ativo" if is_admin_val == 1 else "pendente"
        c = conn.execute(
            "INSERT INTO professores (email, nome, foto_url, is_admin, is_gestor, status, ultimo_acesso) VALUES (?, ?, ?, ?, 0, ?, CURRENT_TIMESTAMP)",
            (email, nome, foto_url, is_admin_val, status_val)
        )
        prof_id = c.lastrowid
        is_admin = bool(is_admin_val)
        is_gestor = False
        status = status_val
        if is_admin_val == 1:
            conn.execute("UPDATE provas SET criada_por_professor_id = ? WHERE criada_por_professor_id IS NULL", (prof_id,))
            conn.execute("UPDATE aplicacoes SET criada_por_professor_id = ? WHERE criada_por_professor_id IS NULL", (prof_id,))
            conn.execute("UPDATE questoes SET criada_por_professor_id = ? WHERE criada_por_professor_id IS NULL", (prof_id,))
    conn.commit()
    conn.close()
    return {"id": prof_id, "email": email, "nome": nome, "is_admin": is_admin, "is_gestor": is_gestor, "status": status}


@app.get("/onboarding", response_class=HTMLResponse)
def form_onboarding(request: Request):
    prof = get_current_professor(request)
    if not prof:
        return RedirectResponse("/login", status_code=303)
    if prof.get("is_admin") or prof.get("papel"):
        return RedirectResponse("/", status_code=303)

    conn = get_db()
    disciplinas = conn.execute("SELECT id, nome FROM disciplinas WHERE nome != 'Geral' ORDER BY nome").fetchall()
    turmas = conn.execute("SELECT id, nome, ano_letivo FROM turmas ORDER BY ano_letivo DESC, nome").fetchall()
    conn.close()

    opts_disc = "".join(
        f'<label style="display:flex; align-items:center; gap:8px; padding:8px 10px; border:1px solid var(--border); border-radius:6px; margin-bottom:6px; cursor:pointer;">'
        f'<input type="checkbox" name="disciplina_id" value="{d["id"]}" style="width:auto;"> {d["nome"]}</label>'
        for d in disciplinas
    )
    opts_turma = "".join(
        f'<label style="display:flex; align-items:center; gap:8px; padding:8px 10px; border:1px solid var(--border); border-radius:6px; margin-bottom:6px; cursor:pointer;">'
        f'<input type="checkbox" name="turma_id" value="{t["id"]}" style="width:auto;"> {t["nome"]} ({t["ano_letivo"]})</label>'
        for t in turmas
    )

    content = f"""
        <div style="max-width:560px; margin:40px auto; padding:0 16px;">
            <div class="page-header">
                <h1>👋 Bem-vindo(a), {prof["nome"]}</h1>
                <p class="subtitle">Antes de continuar, conta pra gente seu papel na escola — isso personaliza o que você vê na tela inicial.</p>
            </div>
            <form action="/onboarding" method="post">
                <fieldset>
                    <legend>Qual é o seu papel?</legend>
                    <label style="display:flex; align-items:center; gap:8px; padding:10px; border:1px solid var(--border); border-radius:6px; margin-bottom:8px; cursor:pointer;">
                        <input type="radio" name="papel" value="docente" required style="width:auto;" onchange="document.getElementById('bloco-docente').style.display='block';"> <strong>Docente</strong> — dou aula em turmas específicas
                    </label>
                    <label style="display:flex; align-items:center; gap:8px; padding:10px; border:1px solid var(--border); border-radius:6px; margin-bottom:8px; cursor:pointer;">
                        <input type="radio" name="papel" value="gestao" required style="width:auto;" onchange="document.getElementById('bloco-docente').style.display='none';"> <strong>Gestão</strong> — acompanho a escola toda
                    </label>
                    <label style="display:flex; align-items:center; gap:8px; padding:10px; border:1px solid var(--border); border-radius:6px; margin-bottom:8px; cursor:pointer;">
                        <input type="radio" name="papel" value="apoio" required style="width:auto;" onchange="document.getElementById('bloco-docente').style.display='none';"> <strong>Apoio Educacional</strong> — Cuidadores, Agentes Escolares, Biblioteca e Apoio
                    </label>
                    <label style="display:flex; align-items:center; gap:8px; padding:10px; border:1px solid var(--border); border-radius:6px; margin-bottom:8px; cursor:pointer;">
                        <input type="radio" name="papel" value="orientacao" required style="width:auto;" onchange="document.getElementById('bloco-docente').style.display='none';"> <strong>Orientação Educacional</strong>
                    </label>
                </fieldset>

                <div id="bloco-docente" style="display:none;">
                    <div class="tip" style="margin-top:14px;">Marque as disciplinas e turmas que você leciona. Isso filtra o que aparece pra você — não afeta o que outros professores veem.</div>
                    <fieldset style="margin-top:10px;">
                        <legend>Disciplina(s) que você leciona</legend>
                        {opts_disc}
                    </fieldset>
                    <fieldset style="margin-top:10px;">
                        <legend>Turma(s) em que você leciona</legend>
                        {opts_turma}
                    </fieldset>
                </div>

                <div class="page-actions">
                    <button type="submit" class="btn btn-primary">Continuar</button>
                </div>
            </form>
        </div>
    """
    return HTMLResponse(render_page("Bem-vindo", content, active=""))


@app.post("/onboarding")
async def salvar_onboarding(request: Request):
    prof = get_current_professor(request)
    if not prof:
        return RedirectResponse("/login", status_code=303)
    if prof.get("is_admin") or prof.get("papel"):
        return RedirectResponse("/", status_code=303)

    form = await request.form()
    papel = form.get("papel")
    if papel not in ("docente", "gestao", "apoio", "orientacao"):
        return RedirectResponse("/onboarding", status_code=303)

    conn = get_db()
    conn.execute("UPDATE professores SET papel = ? WHERE id = ?", (papel, prof["id"]))

    if papel == "docente":
        disciplina_ids = [int(v) for v in form.getlist("disciplina_id") if v.strip().isdigit()]
        turma_ids = [int(v) for v in form.getlist("turma_id") if v.strip().isdigit()]
        # Grava o produto disciplina × turma selecionado — assume que o professor leciona
        # a(s) mesma(s) disciplina(s) em todas as turmas marcadas (caso comum; quem dá
        # disciplinas diferentes em turmas diferentes pode ajustar depois, se necessário).
        for did in disciplina_ids:
            for tid in turma_ids:
                conn.execute("""INSERT OR IGNORE INTO boletim_professor_turma (professor_id, turma_id, disciplina_id)
                                 VALUES (?, ?, ?)""", (prof["id"], tid, did))

    conn.commit()
    conn.close()
    return RedirectResponse("/", status_code=303)


# ============ MÓDULO ADMINISTRATIVO — afastamentos (25/08/2026) ============

def _horas_entre(ini: Optional[str], fim: Optional[str]) -> Optional[str]:
    """Horas entre dois horários 'HH:MM' (ex.: 08:00 e 10:30 -> '2.5'). None se inválido."""
    try:
        h1, m1 = [int(x) for x in (ini or "").split(":")[:2]]
        h2, m2 = [int(x) for x in (fim or "").split(":")[:2]]
    except Exception:
        return None
    mins = (h2 * 60 + m2) - (h1 * 60 + m1)
    if mins <= 0:
        return None
    h = mins / 60
    return str(int(h)) if h == int(h) else f"{h:.2f}".rstrip("0").rstrip(".")


def _bloco_horario_afastamento_html(sel_id: str, tipo_atual: str = "", horario_inicio_atual: str = "",
                                     horario_fim_atual: str = "", horas_compensar_atual: str = ""):
    """Monta o bloco de horário do formulário de Justificativa (usado tanto em criar
    quanto em editar, via sel_id diferente) com toggle entre 'saída + retorno' (maioria
    dos tipos) e 'saída + quantidade de horas a compensar' (só Compensação de horas)
    (06/09/2026, a pedido de Felipe)."""
    eh_compensacao = tipo_atual == "compensacao_horas"
    eh_extra = tipo_atual == "hora_extra"
    usa_inicio_termino = eh_extra or eh_compensacao
    lbl_ini = "Início" if usa_inicio_termino else "Horário de saída"
    lbl_fim = "Término" if usa_inicio_termino else "Horário de retorno"
    display_bloco = "block" if (tipo_atual in TIPOS_COM_HORARIO) else "none"
    display_fim = "block"
    display_comp = "block" if eh_compensacao else "none"
    tip_texto = (
        'Informe o início e o término da compensação. As horas a compensar são calculadas sozinhas (ou digite se for diferente).'
        if eh_compensacao else
        ('Informe o horário de início e de término da hora extra.' if eh_extra else
         'Esse tipo de documento precisa do horário de saída e retorno (não é o dia inteiro).')
    )
    tipos_js = json.dumps(list(TIPOS_COM_HORARIO))
    return f"""
    <div id="bloco-horario-{sel_id}" style="display:{display_bloco};">
        <div class="tip" id="tip-horario-{sel_id}" style="margin-bottom:10px;">{tip_texto}</div>
        <div style="display:flex; flex-wrap:wrap; gap:14px;">
            <label style="flex:1 1 200px;"><span id="txt-horario-inicio-{sel_id}">{lbl_ini}</span>
                <input type="time" name="horario_inicio" id="inp-horario-inicio-{sel_id}" value="{horario_inicio_atual}">
            </label>
            <label id="lbl-horario-fim-{sel_id}" style="flex:1 1 200px; display:{display_fim};"><span id="txt-horario-fim-{sel_id}">{lbl_fim}</span>
                <input type="time" name="horario_fim" id="inp-horario-fim-{sel_id}" value="{horario_fim_atual}">
            </label>
            <label id="lbl-horas-compensar-{sel_id}" style="flex:1 1 200px; display:{display_comp};">Horas a compensar (opcional)
                <input type="number" name="horas_compensar" id="inp-horas-compensar-{sel_id}" step="0.5" min="0" placeholder="Calcula sozinho" value="{horas_compensar_atual}">
            </label>
        </div>
    </div>
    <script>
    (function() {{
        var _tiposComHorario = {tipos_js};
        window._toggleHorario_{sel_id} = function(valor) {{
            var bloco = document.getElementById('bloco-horario-{sel_id}');
            var precisa = _tiposComHorario.includes(valor);
            bloco.style.display = precisa ? 'block' : 'none';
            var ehComp = valor === 'compensacao_horas';
            document.getElementById('lbl-horario-fim-{sel_id}').style.display = 'block';
            document.getElementById('lbl-horas-compensar-{sel_id}').style.display = ehComp ? 'block' : 'none';
            document.getElementById('inp-horario-inicio-{sel_id}').required = precisa;
            document.getElementById('inp-horario-fim-{sel_id}').required = precisa;
            document.getElementById('inp-horas-compensar-{sel_id}').required = false;
            var ehExtra = valor === 'hora_extra';
            var iniTerm = ehExtra || ehComp;
            document.getElementById('txt-horario-inicio-{sel_id}').textContent = iniTerm ? 'Início' : 'Horário de saída';
            document.getElementById('txt-horario-fim-{sel_id}').textContent = iniTerm ? 'Término' : 'Horário de retorno';
            document.getElementById('tip-horario-{sel_id}').textContent = ehComp
                ? 'Informe o início e o término da compensação. As horas a compensar são calculadas sozinhas (ou digite se for diferente).'
                : (ehExtra ? 'Informe o horário de início e de término da hora extra.'
                           : 'Esse tipo de documento precisa do horário de saída e retorno (não é o dia inteiro).');
        }};
    }})();
    </script>
    """


def _fmt_horario_afastamento(r) -> str:
    """Texto de exibição do horário na listagem/relatório: 'saída às retorno' pros tipos
    normais, ou 'Saída HH:MM · Xh a compensar' pra Compensação de horas (06/09/2026)."""
    if not ("horario_inicio" in r.keys() and r["horario_inicio"]):
        return "—"
    if r["tipo"] == "compensacao_horas":
        horas = r["horas_compensar"] if ("horas_compensar" in r.keys() and r["horas_compensar"]) else None
        fim = r["horario_fim"] if ("horario_fim" in r.keys() and r["horario_fim"]) else None
        if fim:
            horas = horas or _horas_entre(r["horario_inicio"], fim)
            return f'Início {r["horario_inicio"]} · Término {fim}' + (f' · {horas}h a compensar' if horas else "")
        return f'Início {r["horario_inicio"]} · {horas or "?"}h a compensar'
    if r["tipo"] == "hora_extra":
        return f'Início {r["horario_inicio"]} · Término {r["horario_fim"]}'
    return f'{r["horario_inicio"]} às {r["horario_fim"]}'


@app.get("/administrativo/afastamentos/novo", response_class=HTMLResponse)
def form_novo_afastamento(request: Request):
    prof = get_current_professor(request)
    if not prof:
        return RedirectResponse("/login", status_code=303)

    opts_tipo = "".join(f'<option value="{k}">{v}</option>' for k, v in TIPOS_AFASTAMENTO.items())
    bloco_horario = _bloco_horario_afastamento_html("novo")
    content = f"""
        <div class="page-header">
            <h1>📄 Nova Justificativa para o Ponto</h1>
            <p class="subtitle">Atestado médico, permissão de ausência, abono ou outro documento. Anexe o arquivo — ele é enviado direto pro Drive da escola.</p>
        </div>
        <form action="/administrativo/afastamentos/novo" method="post" enctype="multipart/form-data">
            <label>Tipo de documento
                <select name="tipo" id="sel-tipo-afastamento" required onchange="_toggleHorario_novo(this.value)">
                    <option value="">— selecione —</option>
                    {opts_tipo}
                </select>
            </label>
            <div style="display:flex; flex-wrap:wrap; gap:14px;">
                <label style="flex:1 1 200px;">Data de início
                    <input type="date" name="data_inicio" required>
                </label>
                <label style="flex:1 1 200px;">Data de término
                    <input type="date" name="data_fim" required>
                </label>
            </div>
            <p style="font-size:12px; color:var(--text-muted); margin-top:-8px;">Pra um único dia, use a mesma data nos dois campos.</p>
            {bloco_horario}
            <label>Observação (opcional)
                <textarea name="observacao" rows="3" placeholder="Algum detalhe adicional, se necessário"></textarea>
            </label>
            <label>Documento (PDF, foto ou imagem do atestado/permissão) — opcional
                <input type="file" name="arquivo" accept=".pdf,.jpg,.jpeg,.png">
                <small style="color:var(--text-muted);">📷 Fotos e imagens são reduzidas automaticamente para até 300 KB (limite do sistema da prefeitura).</small>
            </label>
            <div class="page-actions">
                <button type="submit" class="btn btn-primary">Enviar solicitação</button>
                <a href="/administrativo/afastamentos" class="btn">Ver minhas solicitações</a>
            </div>
        </form>
    """
    return HTMLResponse(render_page("Nova Justificativa", content, active="administrativo-novo"))


@app.post("/administrativo/afastamentos/novo", response_class=HTMLResponse)
async def criar_afastamento(request: Request, tipo: str = Form(...), data_inicio: str = Form(...),
                             data_fim: str = Form(...), observacao: str = Form(""), arquivo: Optional[UploadFile] = File(None),
                             horario_inicio: str = Form(""), horario_fim: str = Form(""), horas_compensar: str = Form("")):
    prof = get_current_professor(request)
    if not prof:
        return RedirectResponse("/login", status_code=303)
    if tipo not in TIPOS_AFASTAMENTO:
        return HTMLResponse(render_page("Erro", '<div class="page-header"><h1>Erro</h1></div><p>Tipo de documento inválido.</p><a href="/administrativo/afastamentos/novo" class="btn">Voltar</a>', active="administrativo-novo"))

    # Horário só é obrigatório pra tipos como Permissão de ausência (26/08/2026).
    # Compensação de horas é diferente dos outros: só pede saída + quantidade de horas,
    # não um horário de retorno (06/09/2026, a pedido de Felipe).
    horario_inicio = horario_inicio.strip() or None
    horario_fim = horario_fim.strip() or None
    horas_compensar = horas_compensar.strip() or None
    if tipo == "compensacao_horas":
        if not horario_inicio or not horario_fim:
            return HTMLResponse(render_page("Erro", '<div class="page-header"><h1>Erro</h1></div><p>Pra "Compensação de horas" é preciso informar o início e o término.</p><a href="/administrativo/afastamentos/novo" class="btn">Voltar</a>', active="administrativo-novo"))
        horas_compensar = horas_compensar or _horas_entre(horario_inicio, horario_fim)
    elif tipo in TIPOS_COM_HORARIO:
        horas_compensar = None
        if not horario_inicio or not horario_fim:
            return HTMLResponse(render_page("Erro", f'<div class="page-header"><h1>Erro</h1></div><p>Pra "{TIPOS_AFASTAMENTO[tipo]}" é preciso informar o {"início e o término" if tipo == "hora_extra" else "horário de saída e retorno"}.</p><a href="/administrativo/afastamentos/novo" class="btn">Voltar</a>', active="administrativo-novo"))
    else:
        horario_inicio = horario_fim = horas_compensar = None

    # Documento é opcional (02/09/2026, a pedido) — só sobe pro Drive se a pessoa
    # realmente anexou algo; senão fica sem arquivo, sem erro nenhum.
    nome_arquivo_salvo = None
    drive_id = drive_link = erro_drive = None
    status_upload = "sem_documento"
    aviso_compactacao = ""
    if arquivo is not None and arquivo.filename:
        conteudo = await arquivo.read()
        ext = os.path.splitext(arquivo.filename or "")[1] or ".pdf"
        mime = arquivo.content_type or "application/octet-stream"
        tam_original_kb = len(conteudo) / 1024
        # O sistema oficial da prefeitura só aceita IMAGEM de até 300 KB: toda imagem anexada
        # já é compactada aqui (14/10/2026). PDF não é alterado, mas a pessoa é avisada se passar do limite.
        if ext.lower() in (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif", ".heic") or mime.startswith("image/"):
            novo, ok_cmp = _compactar_imagem_ate(conteudo)
            if novo is not conteudo and ok_cmp:
                conteudo, ext, mime = novo, ".jpg", "image/jpeg"
                aviso_compactacao = f"Imagem reduzida automaticamente de {tam_original_kb:.0f} KB para {len(conteudo)/1024:.0f} KB (limite da prefeitura: {LIMITE_ANEXO_KB} KB)."
            elif not ok_cmp:
                aviso_compactacao = f"Não foi possível reduzir esta imagem para {LIMITE_ANEXO_KB} KB. Tente enviar outra foto, com menos detalhes."
        elif ext.lower() == ".pdf" and tam_original_kb > LIMITE_ANEXO_KB:
            aviso_compactacao = (f"O PDF tem {tam_original_kb:.0f} KB e o sistema da prefeitura só aceita imagem de até {LIMITE_ANEXO_KB} KB. "
                                 f"Para anexar lá, envie uma foto/imagem do documento no lugar do PDF.")
        nome_no_drive = f"{prof['nome']} - {TIPOS_AFASTAMENTO[tipo]} - {data_inicio}{ext}"
        drive_id, drive_link, erro_drive = _drive_upload_arquivo(nome_no_drive, conteudo, mime)
        status_upload = "enviado" if drive_id else "erro"
        nome_arquivo_salvo = os.path.splitext(arquivo.filename or "")[0] + ext if ext == ".jpg" else arquivo.filename

    conn = get_db()
    conn.execute("""
        INSERT INTO afastamentos (professor_id, tipo, data_inicio, data_fim, observacao, arquivo_nome, arquivo_drive_id, arquivo_drive_link, status_upload, horario_inicio, horario_fim, horas_compensar)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (prof["id"], tipo, data_inicio, data_fim, observacao.strip() or None, nome_arquivo_salvo, drive_id, drive_link, status_upload, horario_inicio, horario_fim, horas_compensar))
    conn.commit()
    conn.close()

    aviso_html = ""
    if aviso_compactacao:
        _cor = "var(--green)" if aviso_compactacao.startswith("Imagem reduzida") else "var(--orange)"
        aviso_html += (f'<div class="tip" style="border-color:{_cor};margin-top:14px;">🗜️ {aviso_compactacao}</div>')
    if erro_drive:
        aviso_html += f'<div class="tip" style="background:var(--orange-bg); border-color:var(--orange); margin-top:14px;"><strong>Atenção:</strong> a solicitação foi registrada, mas o documento NÃO foi enviado ao Drive ainda — {erro_drive} Avise o administrador; o arquivo original fica só com você por enquanto.</div>'

    if tipo == "compensacao_horas" and horario_inicio and horario_fim:
        horario_str = f' · Início: {horario_inicio} · Término: {horario_fim}' + (f' · {horas_compensar}h a compensar' if horas_compensar else "")
    elif tipo == "compensacao_horas" and horario_inicio and horas_compensar:
        horario_str = f' · Início: {horario_inicio} · {horas_compensar}h a compensar'
    elif horario_inicio and horario_fim:
        horario_str = f' · Horário: {horario_inicio} às {horario_fim}'
    else:
        horario_str = ""
    content = f"""
        <div class="page-header"><h1>✅ Justificativa enviada</h1></div>
        <p>Tipo: <strong>{TIPOS_AFASTAMENTO[tipo]}</strong> · Período: {_fmt_data_br(data_inicio)} a {_fmt_data_br(data_fim)}{horario_str}</p>
        {aviso_html}
        <div class="page-actions" style="margin-top:16px;">
            <a href="/administrativo/afastamentos" class="btn btn-primary">Ver minhas Justificativas</a>
            <a href="/administrativo/afastamentos/novo" class="btn">Nova Justificativa</a>
        </div>
    """
    return HTMLResponse(render_page("Justificativa enviada", content, active="administrativo-novo"))


@app.get("/administrativo/afastamentos", response_class=HTMLResponse)
def listar_meus_afastamentos(request: Request):
    prof = get_current_professor(request)
    if not prof:
        return RedirectResponse("/login", status_code=303)

    conn = get_db()
    registros = conn.execute("""
        SELECT * FROM afastamentos WHERE professor_id = ? ORDER BY data_inicio DESC
    """, (prof["id"],)).fetchall()
    conn.close()

    if not registros:
        linhas = '<tr><td colspan="6" style="padding:16px; text-align:center; color:var(--text-muted);">Nenhuma Justificativa ainda.</td></tr>'
    else:
        linhas = ""
        for r in registros:
            dias = (date.fromisoformat(r["data_fim"]) - date.fromisoformat(r["data_inicio"])).days + 1
            if r["status_upload"] == "enviado":
                status_badge = '<span style="color:var(--green);">✓ Anexado</span>'
            elif r["status_upload"] == "sem_documento":
                status_badge = '<span style="color:var(--text-muted);">— Sem documento</span>'
            else:
                status_badge = '<span style="color:var(--orange);">⚠ Pendente de envio</span>'
            link_html = f' · <a href="{r["arquivo_drive_link"]}" target="_blank">Ver documento</a>' if r["arquivo_drive_link"] else ""
            horario_col = _fmt_horario_afastamento(r)
            linhas += f"""<tr>
                <td style="padding:8px;">{TIPOS_AFASTAMENTO.get(r["tipo"], r["tipo"])}</td>
                <td style="padding:8px;">{_fmt_data_br(r["data_inicio"])} a {_fmt_data_br(r["data_fim"])}</td>
                <td style="padding:8px; text-align:center;">{horario_col}</td>
                <td style="padding:8px; text-align:center;">{dias}</td>
                <td style="padding:8px;">{status_badge}{link_html}</td>
            </tr>"""

    content = f"""
        <div class="page-header">
            <h1>📄 Minhas Justificativas para o Ponto</h1>
        </div>
        <div class="page-actions" style="margin-bottom:14px;">
            <a href="/administrativo/afastamentos/novo" class="btn btn-primary">+ Nova Justificativa</a>
        </div>
        <table style="width:100%; border-collapse:collapse; font-size:13px;">
            <thead><tr style="background:var(--bg-subtle);">
                <th style="padding:8px; text-align:left;">Tipo</th>
                <th style="padding:8px; text-align:left;">Período</th>
                <th style="padding:8px;">Horário</th>
                <th style="padding:8px;">Dias</th>
                <th style="padding:8px; text-align:left;">Documento</th>
            </tr></thead>
            <tbody>{linhas}</tbody>
        </table>
    """
    return HTMLResponse(render_page("Minhas Justificativas", content, active="administrativo-minhas"))


@app.get("/administrativo/relatorio", response_class=HTMLResponse)
def relatorio_afastamentos(request: Request, mes: Optional[int] = None, ano: Optional[int] = None):
    prof = get_current_professor(request)
    if not prof or not (prof.get("is_admin") or prof.get("is_gestor")):
        return RedirectResponse("/", status_code=303)

    hoje = date.today()
    mes = mes or hoje.month
    ano = ano or hoje.year

    conn = get_db()
    registros = conn.execute("""
        SELECT a.*, p.nome AS prof_nome, p.email AS prof_email, p.matricula AS prof_matricula
        FROM afastamentos a
        JOIN professores p ON p.id = a.professor_id
        WHERE strftime('%Y-%m', a.data_inicio) = ?
        ORDER BY p.nome, a.data_inicio
    """, (f"{ano:04d}-{mes:02d}",)).fetchall()
    conn.close()

    if not registros:
        linhas = '<tr><td colspan="8" style="padding:16px; text-align:center; color:var(--text-muted);">Nenhuma Justificativa registrada nesse mês.</td></tr>'
    else:
        linhas = ""
        for r in registros:
            dias = (date.fromisoformat(r["data_fim"]) - date.fromisoformat(r["data_inicio"])).days + 1
            matricula = r["prof_matricula"] if r["prof_matricula"] else _extrair_matricula(r["prof_email"])
            link_html = f'<a href="{r["arquivo_drive_link"]}" target="_blank">Ver</a>' if r["arquivo_drive_link"] else "—"
            horario_col = _fmt_horario_afastamento(r)
            acoes = (
                f'<a href="/administrativo/afastamentos/{r["id"]}/editar" class="btn" style="padding:3px 8px; font-size:11px;">✏️</a> '
                f'<form method="post" action="/administrativo/afastamentos/{r["id"]}/excluir" style="display:inline;" onsubmit="return confirm(\'Excluir esta justificativa? Não dá pra desfazer.\');">'
                f'<button type="submit" class="btn" style="padding:3px 8px; font-size:11px; color:var(--red); border-color:var(--red);">🗑️</button></form>'
            )
            linhas += f"""<tr>
                <td style="padding:8px;">{r["prof_nome"]}</td>
                <td style="padding:8px; text-align:center;">{matricula}</td>
                <td style="padding:8px;">{TIPOS_AFASTAMENTO.get(r["tipo"], r["tipo"])}</td>
                <td style="padding:8px;">{_fmt_data_br(r["data_inicio"])} a {_fmt_data_br(r["data_fim"])}</td>
                <td style="padding:8px; text-align:center;">{horario_col}</td>
                <td style="padding:8px; text-align:center;">{dias}</td>
                <td style="padding:8px;">{link_html}</td>
                <td style="padding:8px; white-space:nowrap;">{acoes}</td>
            </tr>"""

    meses_nomes = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
    opts_mes = "".join(f'<option value="{i}"{" selected" if i==mes else ""}>{meses_nomes[i]}</option>' for i in range(1, 13))

    content = f"""
        <div class="page-header">
            <h1>📊 Relatório de Justificativas para o Ponto — {meses_nomes[mes]}/{ano}</h1>
        </div>
        <form method="get" style="display:flex; gap:12px; align-items:flex-end; margin-bottom:18px;">
            <label style="margin:0;">Mês <select name="mes">{opts_mes}</select></label>
            <label style="margin:0;">Ano <input type="number" name="ano" value="{ano}"></label>
            <button type="submit" class="btn">Filtrar</button>
            <a href="/administrativo/relatorio/exportar?mes={mes}&ano={ano}" class="btn">📥 Baixar Excel</a>
        </form>
        <table style="width:100%; border-collapse:collapse; font-size:13px;">
            <thead><tr style="background:var(--bg-subtle);">
                <th style="padding:8px; text-align:left;">Nome</th>
                <th style="padding:8px;">Matrícula</th>
                <th style="padding:8px; text-align:left;">Tipo</th>
                <th style="padding:8px; text-align:left;">Período</th>
                <th style="padding:8px;">Horário</th>
                <th style="padding:8px;">Dias</th>
                <th style="padding:8px; text-align:left;">Documento</th>
                <th style="padding:8px;">Ações</th>
            </tr></thead>
            <tbody>{linhas}</tbody>
        </table>
    """
    return HTMLResponse(render_page("Relatório de Justificativas", content, active="administrativo-relatorio"))


@app.get("/administrativo/afastamentos/{afastamento_id}/editar", response_class=HTMLResponse)
def form_editar_afastamento(request: Request, afastamento_id: int):
    prof = get_current_professor(request)
    if not prof or not (prof.get("is_admin") or prof.get("is_gestor")):
        return RedirectResponse("/", status_code=303)
    conn = get_db()
    r = conn.execute("SELECT a.*, p.nome AS prof_nome FROM afastamentos a JOIN professores p ON p.id = a.professor_id WHERE a.id = ?", (afastamento_id,)).fetchone()
    conn.close()
    if not r:
        return HTMLResponse(render_page("Erro", '<div class="empty">Justificativa não encontrada.</div>', active=""))

    opts_tipo = "".join(f'<option value="{k}"{" selected" if k==r["tipo"] else ""}>{v}</option>' for k, v in TIPOS_AFASTAMENTO.items())
    bloco_horario = _bloco_horario_afastamento_html(
        "edicao",
        tipo_atual=r["tipo"],
        horario_inicio_atual=r["horario_inicio"] or "",
        horario_fim_atual=r["horario_fim"] or "",
        horas_compensar_atual=(r["horas_compensar"] if ("horas_compensar" in r.keys() and r["horas_compensar"]) else "")
    )
    content = f"""
        <div class="page-header"><h1>✏️ Editar Justificativa — {r["prof_nome"]}</h1></div>
        <form action="/administrativo/afastamentos/{afastamento_id}/editar" method="post">
            <label>Tipo de documento
                <select name="tipo" id="sel-tipo-edicao" onchange="_toggleHorario_edicao(this.value)">{opts_tipo}</select>
            </label>
            <div style="display:flex; flex-wrap:wrap; gap:14px;">
                <label style="flex:1 1 200px;">Data de início<input type="date" name="data_inicio" value="{r["data_inicio"]}" required></label>
                <label style="flex:1 1 200px;">Data de término<input type="date" name="data_fim" value="{r["data_fim"]}" required></label>
            </div>
            {bloco_horario}
            <label>Observação<textarea name="observacao" rows="3">{r["observacao"] or ""}</textarea></label>
            <div class="page-actions">
                <button type="submit" class="btn btn-primary">Salvar alterações</button>
                <a href="/administrativo/relatorio" class="btn">Cancelar</a>
            </div>
        </form>
    """
    return HTMLResponse(render_page("Editar Justificativa", content, active="administrativo-relatorio"))


@app.post("/administrativo/afastamentos/{afastamento_id}/editar")
async def salvar_edicao_afastamento(request: Request, afastamento_id: int, tipo: str = Form(...),
                                     data_inicio: str = Form(...), data_fim: str = Form(...),
                                     observacao: str = Form(""), horario_inicio: str = Form(""),
                                     horario_fim: str = Form(""), horas_compensar: str = Form("")):
    prof = get_current_professor(request)
    if not prof or not (prof.get("is_admin") or prof.get("is_gestor")):
        return RedirectResponse("/", status_code=303)
    horario_inicio = horario_inicio.strip() or None
    horario_fim = horario_fim.strip() or None
    horas_compensar = horas_compensar.strip() or None
    if tipo == "compensacao_horas":
        horas_compensar = horas_compensar or _horas_entre(horario_inicio, horario_fim)
    elif tipo in TIPOS_COM_HORARIO:
        horas_compensar = None
    else:
        horario_inicio = horario_fim = horas_compensar = None
    conn = get_db()
    conn.execute("""UPDATE afastamentos SET tipo=?, data_inicio=?, data_fim=?, observacao=?, horario_inicio=?, horario_fim=?, horas_compensar=? WHERE id=?""",
                 (tipo, data_inicio, data_fim, observacao.strip() or None, horario_inicio, horario_fim, horas_compensar, afastamento_id))
    conn.commit()
    conn.close()
    return RedirectResponse("/administrativo/relatorio", status_code=303)


@app.post("/administrativo/afastamentos/{afastamento_id}/excluir")
def excluir_afastamento(request: Request, afastamento_id: int):
    prof = get_current_professor(request)
    if not prof or not (prof.get("is_admin") or prof.get("is_gestor")):
        return RedirectResponse("/", status_code=303)
    # Só apaga o registro do banco — o arquivo no Drive fica, por segurança (evita perda
    # de documento por exclusão acidental) — 27/08/2026.
    conn = get_db()
    conn.execute("DELETE FROM afastamentos WHERE id = ?", (afastamento_id,))
    conn.commit()
    conn.close()
    return RedirectResponse("/administrativo/relatorio", status_code=303)


@app.get("/administrativo/relatorio/exportar")
def exportar_relatorio_afastamentos(request: Request, mes: Optional[int] = None, ano: Optional[int] = None):
    prof = get_current_professor(request)
    if not prof or not (prof.get("is_admin") or prof.get("is_gestor")):
        return RedirectResponse("/", status_code=303)

    hoje = date.today()
    mes = mes or hoje.month
    ano = ano or hoje.year

    conn = get_db()
    registros = conn.execute("""
        SELECT a.*, p.nome AS prof_nome, p.email AS prof_email, p.matricula AS prof_matricula
        FROM afastamentos a
        JOIN professores p ON p.id = a.professor_id
        WHERE strftime('%Y-%m', a.data_inicio) = ?
        ORDER BY p.nome, a.data_inicio
    """, (f"{ano:04d}-{mes:02d}",)).fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Justificativas"
    cabecalho = ["Nome", "Matrícula", "Tipo", "Data início", "Data fim", "Horário saída / início", "Horário retorno / término", "Horas a compensar", "Dias", "Observação", "Link do documento"]
    ws.append(cabecalho)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4B5563", end_color="4B5563", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    for r in registros:
        dias = (date.fromisoformat(r["data_fim"]) - date.fromisoformat(r["data_inicio"])).days + 1
        matricula = r["prof_matricula"] if r["prof_matricula"] else _extrair_matricula(r["prof_email"])
        horario_inicio_r = r["horario_inicio"] if ("horario_inicio" in r.keys() and r["horario_inicio"]) else ""
        horario_fim_r = r["horario_fim"] if ("horario_fim" in r.keys() and r["horario_fim"]) else ""
        horas_compensar_r = r["horas_compensar"] if ("horas_compensar" in r.keys() and r["horas_compensar"]) else ""
        ws.append([
            r["prof_nome"], matricula, TIPOS_AFASTAMENTO.get(r["tipo"], r["tipo"]),
            r["data_inicio"], r["data_fim"], horario_inicio_r, horario_fim_r, horas_compensar_r, dias,
            r["observacao"] or "", r["arquivo_drive_link"] or "",
        ])

    for i, largura in enumerate([28, 12, 22, 12, 12, 13, 14, 14, 8, 30, 40], start=1):
        ws.column_dimensions[get_column_letter(i)].width = largura

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    meses_nomes_arq = ["", "janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]
    filename = f"justificativas_ponto_{meses_nomes_arq[mes]}_{ano}.xlsx"
    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


# ============ AVISOS DA GESTÃO PARA TODA A PLATAFORMA (22/10/2026, a pedido de Felipe) ============
# A gestão (admin/gestor) cria avisos que aparecem no topo da tela inicial de TODOS os usuários.
# Cada pessoa pode dispensar o aviso (some só para ela), exceto os "fixados". Têm data de início
# e fim opcionais e podem ser desativados ou excluídos.
AVISO_TIPOS = {
    "info":       ("ℹ️ Informativo", "#2563eb", "rgba(37,99,235,0.10)"),
    "importante": ("⚠️ Importante", "#ca8a04", "rgba(202,138,4,0.14)"),
    "urgente":    ("🚨 Urgente", "#dc2626", "rgba(220,38,38,0.12)"),
}


def _aviso_url_segura(url: str) -> str:
    """Só aceita endereço interno (/...) ou http(s)://… — nada de javascript:."""
    u = (url or "").strip()
    if u.startswith("/") and not u.startswith("//"):
        return u
    if u.lower().startswith(("http://", "https://")):
        return u
    return ""


def _aviso_hoje_sql():
    return date.today().isoformat()


def _aviso_status(a) -> str:
    """'ativo' | 'agendado' | 'expirado' | 'desativado'."""
    hoje = _aviso_hoje_sql()
    if not a["ativo"]:
        return "desativado"
    if a["inicio"] and a["inicio"] > hoje:
        return "agendado"
    if a["fim"] and a["fim"] < hoje:
        return "expirado"
    return "ativo"


def _aviso_banner_html(a, com_dispensar: bool) -> str:
    esc = html.escape
    rotulo, cor, fundo = AVISO_TIPOS.get(a["tipo"], AVISO_TIPOS["info"])
    msg = esc(a["mensagem"] or "").replace("\r", "").replace("\n", "<br>")
    link = ""
    url = _aviso_url_segura(a["link_url"] or "")
    if url:
        ext = ' target="_blank" rel="noopener"' if url.startswith("http") else ""
        link = (f'<a href="{esc(url)}"{ext} class="btn" style="margin-top:8px;display:inline-block;padding:4px 12px;font-size:12px;">'
                f'{esc(a["link_texto"] or "Saiba mais")} →</a>')
    botao = ""
    if com_dispensar and not a["fixado"]:
        botao = (f'<form method="post" action="/avisos/{a["id"]}/dispensar" style="margin:0;">'
                 f'<button type="submit" title="Não mostrar mais este aviso para mim" '
                 f'style="background:none;border:1px solid {cor};color:{cor};border-radius:6px;padding:3px 10px;font-size:12px;cursor:pointer;white-space:nowrap;font-family:inherit;">'
                 f'✓ Entendi</button></form>')
    return (
        f'<div class="aviso-gestao" style="display:flex;gap:14px;align-items:flex-start;border-left:5px solid {cor};background:{fundo};'
        f'border-radius:8px;padding:12px 16px;margin-bottom:12px;">'
        f'<div style="flex:1;min-width:0;">'
        f'<div style="font-size:11px;font-weight:700;color:{cor};letter-spacing:.04em;text-transform:uppercase;">{rotulo}</div>'
        f'<div style="font-weight:700;font-size:15px;margin:2px 0 4px;">{esc(a["titulo"])}</div>'
        f'<div style="font-size:13.5px;line-height:1.5;">{msg}</div>{link}</div>{botao}</div>'
    )


def _avisos_home_html(conn, prof) -> str:
    """Avisos ativos que a pessoa ainda não dispensou — vão no topo da tela inicial."""
    if not prof:
        return ""
    hoje = _aviso_hoje_sql()
    rows = conn.execute("""
        SELECT * FROM avisos
        WHERE ativo = 1 AND (inicio IS NULL OR inicio = '' OR inicio <= ?) AND (fim IS NULL OR fim = '' OR fim >= ?)
          AND (fixado = 1 OR id NOT IN (SELECT aviso_id FROM avisos_dispensados WHERE professor_id = ?))
        ORDER BY CASE tipo WHEN 'urgente' THEN 0 WHEN 'importante' THEN 1 ELSE 2 END, id DESC
    """, (hoje, hoje, prof["id"])).fetchall()
    return "".join(_aviso_banner_html(a, True) for a in rows)


def _avisos_so_gestao(request: Request):
    prof = get_current_professor(request)
    if not prof:
        return None, RedirectResponse("/login", status_code=303)
    if not (prof.get("is_admin") or prof.get("is_gestor")):
        return None, RedirectResponse("/", status_code=303)
    return prof, None


@app.get("/avisos", response_class=HTMLResponse)
def listar_avisos(request: Request, ok: Optional[str] = None):
    prof, redir = _avisos_so_gestao(request)
    if redir:
        return redir
    esc = html.escape
    conn = get_db()
    avisos = conn.execute("""
        SELECT a.*, p.nome AS autor,
               (SELECT COUNT(*) FROM avisos_dispensados d WHERE d.aviso_id = a.id) AS n_dispensaram
        FROM avisos a LEFT JOIN professores p ON p.id = a.criado_por_professor_id
        ORDER BY a.id DESC
    """).fetchall()
    conn.close()
    cores_status = {"ativo": ("var(--green)", "🟢 No ar"), "agendado": ("var(--accent)", "🕒 Agendado"),
                    "expirado": ("var(--text-muted)", "⌛ Encerrado"), "desativado": ("var(--text-muted)", "⏸️ Desativado")}
    linhas = ""
    for a in avisos:
        st = _aviso_status(a)
        cor, rot = cores_status[st]
        periodo = "Sem prazo"
        if a["inicio"] or a["fim"]:
            periodo = f'{_fmt_data_br(a["inicio"]) if a["inicio"] else "já"} até {_fmt_data_br(a["fim"]) if a["fim"] else "sem fim"}'
        alternar = ("⏸️ Desativar" if a["ativo"] else "▶️ Reativar")
        linhas += f"""
        <div style="border:1px solid var(--border);border-radius:10px;padding:14px;margin-bottom:12px;background:var(--card);">
            <div style="display:flex;gap:10px;justify-content:space-between;flex-wrap:wrap;align-items:center;margin-bottom:10px;">
                <div style="font-size:13px;"><strong style="color:{cor};">{rot}</strong> · {periodo}
                    {' · 📌 fixado' if a['fixado'] else ''} · {a['n_dispensaram']} pessoa(s) clicaram em "Entendi"
                    <span style="color:var(--text-muted);">· por {esc(a['autor'] or '—')}</span></div>
                <div style="display:flex;gap:6px;flex-wrap:wrap;">
                    <a href="/avisos/{a['id']}/editar" class="btn" style="padding:4px 10px;font-size:12px;">✏️ Editar</a>
                    <form method="post" action="/avisos/{a['id']}/alternar" style="margin:0;"><button class="btn" style="padding:4px 10px;font-size:12px;">{alternar}</button></form>
                    <form method="post" action="/avisos/{a['id']}/excluir" style="margin:0;" onsubmit="return confirm('Excluir este aviso para todos? Não dá para desfazer.');">
                        <button class="btn" style="padding:4px 10px;font-size:12px;color:var(--red);border-color:var(--red);">🗑️ Excluir</button></form>
                </div>
            </div>
            {_aviso_banner_html(a, False)}
        </div>"""
    if not linhas:
        linhas = '<div class="empty">Nenhum aviso criado ainda. Clique em “+ Novo aviso”.</div>'
    msg = {"criado": "✅ Aviso publicado. Ele já aparece na tela inicial de todos.", "editado": "✅ Aviso atualizado.",
           "excluido": "🗑️ Aviso excluído."}.get(ok or "", "")
    msg_html = f'<div class="tip" style="border-color:var(--green);margin-bottom:14px;">{msg}</div>' if msg else ""
    content = f"""
        <div class="page-header"><h1>📢 Avisos da gestão</h1>
            <p class="subtitle">Mensagens que aparecem no topo da tela inicial de todos os usuários da plataforma.</p>
            <div class="page-actions"><a href="/avisos/novo" class="btn btn-primary">+ Novo aviso</a></div></div>
        {msg_html}{linhas}"""
    return HTMLResponse(render_page("Avisos da gestão", content, active="avisos"))


def _form_aviso_html(a, acao: str, titulo_pg: str) -> str:
    esc = html.escape
    v = lambda k: esc(str(a[k])) if (a is not None and a[k] not in (None, "")) else ""
    tipo_atual = a["tipo"] if a is not None else "info"
    opts = "".join(f'<option value="{k}"{" selected" if k == tipo_atual else ""}>{AVISO_TIPOS[k][0]}</option>' for k in AVISO_TIPOS)
    fixado = " checked" if (a is not None and a["fixado"]) else ""
    return f"""
        <div class="page-header"><h1>{titulo_pg}</h1></div>
        <form method="post" action="{acao}" style="max-width:720px;">
            <label>Título <input type="text" name="titulo" value="{v('titulo')}" maxlength="120" required placeholder="Ex.: Reunião pedagógica na sexta"></label>
            <label>Mensagem <textarea name="mensagem" rows="5" required placeholder="Escreva o aviso. Quebras de linha são mantidas.">{v('mensagem')}</textarea></label>
            <div style="display:flex;gap:12px;flex-wrap:wrap;">
                <label style="flex:1 1 180px;">Tipo <select name="tipo">{opts}</select></label>
                <label style="flex:1 1 150px;">Mostrar a partir de <input type="date" name="inicio" value="{v('inicio')}"></label>
                <label style="flex:1 1 150px;">Mostrar até <input type="date" name="fim" value="{v('fim')}"></label>
            </div>
            <small style="color:var(--text-muted);">Datas em branco = aparece já e fica até você desativar ou excluir.</small>
            <div style="display:flex;gap:12px;flex-wrap:wrap;margin-top:10px;">
                <label style="flex:1 1 200px;">Texto do botão (opcional) <input type="text" name="link_texto" value="{v('link_texto')}" maxlength="40" placeholder="Ex.: Ver calendário"></label>
                <label style="flex:2 1 260px;">Endereço do botão (opcional) <input type="text" name="link_url" value="{v('link_url')}" placeholder="/painel-gestao  ou  https://..."></label>
            </div>
            <label style="font-weight:400;display:flex;align-items:center;gap:8px;margin-top:10px;">
                <input type="checkbox" name="fixado" value="1" style="width:auto;"{fixado}> 📌 Fixar: a pessoa <strong>não pode</strong> dispensar este aviso (some só ao fim do prazo ou quando você desativar)
            </label>
            <div class="page-actions" style="margin-top:16px;">
                <button type="submit" class="btn btn-primary">💾 Salvar e publicar</button>
                <a href="/avisos" class="btn">Cancelar</a>
            </div>
        </form>"""


@app.get("/avisos/novo", response_class=HTMLResponse)
def form_novo_aviso(request: Request):
    prof, redir = _avisos_so_gestao(request)
    if redir:
        return redir
    return HTMLResponse(render_page("Novo aviso", _form_aviso_html(None, "/avisos/novo", "📢 Novo aviso"), active="avisos"))


def _aviso_validar(titulo, mensagem, tipo, inicio, fim):
    if not titulo.strip() or not mensagem.strip():
        return "Preencha o título e a mensagem."
    if tipo not in AVISO_TIPOS:
        return "Tipo de aviso inválido."
    try:
        di = date.fromisoformat(inicio) if inicio else None
        df = date.fromisoformat(fim) if fim else None
    except ValueError:
        return "Data inválida."
    if di and df and df < di:
        return "A data final não pode ser antes da inicial."
    return ""


def _aviso_erro(msg):
    return HTMLResponse(render_page("Aviso", f'<div class="page-header"><h1>Não foi possível salvar</h1></div><div class="tip" style="border-color:var(--red);">{html.escape(msg)}</div><a href="javascript:history.back()" class="btn btn-primary">← Voltar e corrigir</a>', active="avisos"), status_code=400)


@app.post("/avisos/novo")
def criar_aviso(request: Request, titulo: str = Form(...), mensagem: str = Form(...), tipo: str = Form("info"),
                inicio: str = Form(""), fim: str = Form(""), link_texto: str = Form(""), link_url: str = Form(""), fixado: str = Form("")):
    prof, redir = _avisos_so_gestao(request)
    if redir:
        return redir
    erro = _aviso_validar(titulo, mensagem, tipo, inicio, fim)
    if erro:
        return _aviso_erro(erro)
    conn = get_db()
    conn.execute("""INSERT INTO avisos (titulo, mensagem, tipo, inicio, fim, link_texto, link_url, fixado, ativo, criado_por_professor_id)
                    VALUES (?,?,?,?,?,?,?,?,1,?)""",
                 (titulo.strip(), mensagem.strip(), tipo, inicio or None, fim or None, link_texto.strip() or None,
                  _aviso_url_segura(link_url) or None, 1 if fixado else 0, prof["id"]))
    conn.commit()
    conn.close()
    return RedirectResponse("/avisos?ok=criado", status_code=303)


@app.get("/avisos/{aviso_id}/editar", response_class=HTMLResponse)
def form_editar_aviso(request: Request, aviso_id: int):
    prof, redir = _avisos_so_gestao(request)
    if redir:
        return redir
    conn = get_db()
    a = conn.execute("SELECT * FROM avisos WHERE id = ?", (aviso_id,)).fetchone()
    conn.close()
    if not a:
        return RedirectResponse("/avisos", status_code=303)
    return HTMLResponse(render_page("Editar aviso", _form_aviso_html(a, f"/avisos/{aviso_id}/editar", "✏️ Editar aviso"), active="avisos"))


@app.post("/avisos/{aviso_id}/editar")
def salvar_aviso(request: Request, aviso_id: int, titulo: str = Form(...), mensagem: str = Form(...), tipo: str = Form("info"),
                 inicio: str = Form(""), fim: str = Form(""), link_texto: str = Form(""), link_url: str = Form(""), fixado: str = Form("")):
    prof, redir = _avisos_so_gestao(request)
    if redir:
        return redir
    erro = _aviso_validar(titulo, mensagem, tipo, inicio, fim)
    if erro:
        return _aviso_erro(erro)
    conn = get_db()
    conn.execute("""UPDATE avisos SET titulo=?, mensagem=?, tipo=?, inicio=?, fim=?, link_texto=?, link_url=?, fixado=? WHERE id=?""",
                 (titulo.strip(), mensagem.strip(), tipo, inicio or None, fim or None, link_texto.strip() or None,
                  _aviso_url_segura(link_url) or None, 1 if fixado else 0, aviso_id))
    # aviso editado volta a aparecer para quem já tinha dispensado a versão antiga
    conn.execute("DELETE FROM avisos_dispensados WHERE aviso_id = ?", (aviso_id,))
    conn.commit()
    conn.close()
    return RedirectResponse("/avisos?ok=editado", status_code=303)


@app.post("/avisos/{aviso_id}/alternar")
def alternar_aviso(request: Request, aviso_id: int):
    prof, redir = _avisos_so_gestao(request)
    if redir:
        return redir
    conn = get_db()
    conn.execute("UPDATE avisos SET ativo = CASE ativo WHEN 1 THEN 0 ELSE 1 END WHERE id = ?", (aviso_id,))
    conn.commit()
    conn.close()
    return RedirectResponse("/avisos", status_code=303)


@app.post("/avisos/{aviso_id}/excluir")
def excluir_aviso(request: Request, aviso_id: int):
    prof, redir = _avisos_so_gestao(request)
    if redir:
        return redir
    conn = get_db()
    conn.execute("DELETE FROM avisos_dispensados WHERE aviso_id = ?", (aviso_id,))
    conn.execute("DELETE FROM avisos WHERE id = ?", (aviso_id,))
    conn.commit()
    conn.close()
    return RedirectResponse("/avisos?ok=excluido", status_code=303)


@app.post("/avisos/{aviso_id}/dispensar")
def dispensar_aviso(request: Request, aviso_id: int):
    """'✓ Entendi' — o aviso some só para quem clicou (não vale para avisos fixados)."""
    prof = get_current_professor(request)
    if not prof:
        return RedirectResponse("/login", status_code=303)
    conn = get_db()
    a = conn.execute("SELECT fixado FROM avisos WHERE id = ?", (aviso_id,)).fetchone()
    if a and not a["fixado"]:
        conn.execute("INSERT OR IGNORE INTO avisos_dispensados (aviso_id, professor_id) VALUES (?, ?)", (aviso_id, prof["id"]))
        conn.commit()
    conn.close()
    return RedirectResponse("/", status_code=303)


# ============ CONTINGÊNCIA DO PONTO (28/10/2026, a pedido de Felipe) ============
# Página em que os profissionais registram ocorrências INDEVIDAS do ponto eletrônico (falta lançada
# sem motivo, batida não registrada, desconto errado etc.), com a justificativa e o tipo de desconto
# que sofreram. A gestão enxerga todos, dá o parecer e baixa a planilha (Excel) e o relatório (impressão).

CONT_PROBLEMAS = {
    "falta_indevida": "Falta lançada indevidamente",
    "ponto_nao_registrado": "Batida de ponto não registrada / esquecida",
    "falha_equipamento": "Falha do relógio ou do sistema de ponto",
    "horario_incorreto": "Horário ou escala lançado incorretamente",
    "justificativa_nao_considerada": "Atestado ou justificativa não considerado",
    "folga_abono_nao_considerado": "Folga ou abono não considerado",
    "feriado_nao_considerado": "Feriado, recesso ou ponto facultativo não considerado",
    "outro": "Outro problema",
}
CONT_DESCONTOS = {
    "falta_integral": "Falta integral (dia inteiro)",
    "desc_1_3": "Desconto de 1/3",
    "desc_2_3": "Desconto de 2/3",
    "horas": "Desconto de horas (atraso / saída antecipada)",
    "dsr": "Desconto de DSR (descanso semanal remunerado)",
    "outro": "Outro tipo de desconto",
    "nenhum": "Ainda sem desconto (registro preventivo)",
}
CONT_STATUS = {
    "pendente": ("🟡 Pendente", "#ca8a04"),
    "em_analise": ("🔵 Em análise", "#2563eb"),
    "resolvido": ("✅ Regularizado", "#16a34a"),
    "nao_procede": ("⚪ Não procede", "#6b7280"),
}
CONT_TURNOS = ["Manhã", "Tarde", "Noite", "Integral", "Dia todo / vários turnos"]


def _cont_gestao(prof) -> bool:
    return bool(prof and (prof.get("is_admin") or prof.get("is_gestor")))


def _cont_dias(r) -> int:
    try:
        return (date.fromisoformat(r["data_fim"]) - date.fromisoformat(r["data_inicio"])).days + 1
    except (ValueError, TypeError):
        return 1


def _cont_periodo(r) -> str:
    ini = _fmt_data_br(r["data_inicio"])
    return ini if r["data_fim"] == r["data_inicio"] else f'{ini} a {_fmt_data_br(r["data_fim"])}'


def _cont_consultar(conn, prof, mes=None, ano=None, servidor=None, status=None, problema=None, desconto=None):
    """Registros visíveis ao usuário (gestão vê todos; os demais só os seus), com os filtros."""
    sql = """SELECT c.*, p.nome AS prof_nome, p.matricula AS prof_matricula, p.cargo AS prof_cargo
             FROM ponto_contingencia c JOIN professores p ON p.id = c.professor_id WHERE 1=1"""
    params = []
    if not _cont_gestao(prof):
        sql += " AND c.professor_id = ?"; params.append(prof["id"])
    if mes and ano:
        sql += " AND strftime('%Y-%m', c.data_inicio) = ?"; params.append(f"{ano:04d}-{mes:02d}")
    elif ano:
        sql += " AND strftime('%Y', c.data_inicio) = ?"; params.append(f"{ano:04d}")
    if status in CONT_STATUS:
        sql += " AND c.status = ?"; params.append(status)
    if problema in CONT_PROBLEMAS:
        sql += " AND c.problema = ?"; params.append(problema)
    if desconto in CONT_DESCONTOS:
        sql += " AND c.desconto = ?"; params.append(desconto)
    sql += " ORDER BY p.nome, c.data_inicio"
    rows = conn.execute(sql, params).fetchall()
    qn = _conf_norm(servidor or "")
    if qn:
        rows = [r for r in rows if qn in _conf_norm(r["prof_nome"])]
    return rows


def _cont_filtros_parse(mes, ano, hoje=None):
    hoje = hoje or date.today()
    ano_i = int(ano) if (ano or "").strip().isdigit() else hoje.year
    if mes is None or mes == "":
        mes_i = hoje.month
    else:
        mes_i = int(mes) if str(mes).strip().isdigit() else hoje.month
    return (mes_i if 1 <= mes_i <= 12 else 0), ano_i


MESES_NOMES_PT = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]


def _cont_form_html(conn, prof, r=None) -> str:
    gestao = _cont_gestao(prof)
    opt = lambd
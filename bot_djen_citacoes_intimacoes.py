"""
bot_djen_citacoes_intimacoes.py  -  BASE (v1.0)

Busca CITAÇÕES e INTIMAÇÕES por NOME DE PARTE (todos os termos da planilha de CNPJs/TERMOS)
no DJEN (Diário de Justiça Eletrônico Nacional, comunicaapi.pje.jus.br) e gera:

  1) INTIMAÇÕES ENERGIA DISP dd.mm.aaaa.xlsx            (mesmo layout do arquivo de referência)
  2) ENERGIA - CONSOLIDADO CNPJ - CÍVEL - dd.mm.aaaa.xlsx (PAINEL + 1 aba por empresa, igual à referência)
  3) APOIO_CONFERENCIA_dd.mm.aaaa.xlsx                  (detalhes, prazos, trechos de tutela, itens p/ revisar)

POR QUE DJEN E NÃO SÓ DATAJUD:
  A API pública do DataJud NÃO traz nome das partes nem o teor das publicações, então é impossível
  procurar por CNPJ/nome nela. O DJEN traz partes (destinatários), órgão, classe, tipo e teor completo,
  e é onde saem as intimações/citações. O DataJud continua sendo usado (reaproveitando o bot_coelba_datajud.py)
  para confirmar a DATA DE DISTRIBUIÇÃO dos processos novos (aba CONSOLIDADO).

Este arquivo só tem as funções. Para rodar, use o rodar_paralelo_djen.py (mesma pasta).
"""
import os
import re
import sys
import time
import html
import threading
import unicodedata
from collections import Counter
from datetime import datetime, date, timedelta
from pathlib import Path

import requests
import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Reaproveita o seu bot do DataJud (chave, retry, mapa de tribunais). Opcional.
PASTA_SCRIPT = Path(__file__).resolve().parent
sys.path.insert(0, str(PASTA_SCRIPT))
try:
    import bot_coelba_datajud as dj
except Exception:  # sem o arquivo, só não confirma a data de distribuição
    dj = None

# ==============================================================================
# CONFIGURAÇÕES
# ==============================================================================
DJEN_URL = os.getenv("DJEN_URL", "https://comunicaapi.pje.jus.br/api/v1/comunicacao")
DATAJUD_BASE = os.getenv("DATAJUD_URL", dj.BASE_URL if dj else "https://api-publica.datajud.cnj.jus.br")
DJEN_HEADERS = {
    "Accept": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
}
ITENS_POR_PAGINA = 100       # se a API aceitar mais, pode subir
MAX_PAGINAS_POR_CONSULTA = 80
LIMITE_CELULA_EXCEL = 32000  # o Excel aceita 32.767 caracteres por célula

# Processo "novo" (vai pro CONSOLIDADO): distribuído desde o último dia útil anterior a hoje
# (30/10/2026 sexta -> 29/10; numa segunda pega sexta/sáb/dom).
GERAR_CONSOLIDADO_SOMENTE_NOVOS = True

UF_POR_TRIBUNAL = {
    "TJAC": "AC", "TJAL": "AL", "TJAP": "AP", "TJAM": "AM", "TJBA": "BA", "TJCE": "CE", "TJDFT": "DF",
    "TJES": "ES", "TJGO": "GO", "TJMA": "MA", "TJMT": "MT", "TJMS": "MS", "TJMG": "MG", "TJPA": "PA",
    "TJPB": "PB", "TJPR": "PR", "TJPE": "PE", "TJPI": "PI", "TJRJ": "RJ", "TJRN": "RN", "TJRS": "RS",
    "TJRO": "RO", "TJRR": "RR", "TJSC": "SC", "TJSP": "SP", "TJSE": "SE", "TJTO": "TO",
}
# Ordem das colunas de UF do PAINEL de referência
UFS_PAINEL = ["BA", "SP", "PE", "DF", "RN", "AC", "AL", "AP", "AM", "CE", "ES", "GO", "MA", "MT", "MS",
              "MG", "PA", "PB", "PR", "PI", "RJ", "RS", "RO", "RR", "SC", "SE", "TO"]
# Abas que a referência sempre traz (mesmo vazias), por CNPJ
CNPJS_ABAS_FIXAS = ["15.139.629/0001-94", "01.083.200/0001-18", "02.328.280/0001-97",
                    "10.835.932/0001-08", "08.324.196/0001-81", "07.522.669/0001-92"]

COR_CABECALHO = "00B0F0"


# ==============================================================================
# UTILITÁRIOS
# ==============================================================================
def norm(s):
    """MAIÚSCULO, sem acento, só letras/números/espaço. 'S/A' e 'S.A.' viram 'S A'."""
    s = unicodedata.normalize("NFKD", str(s or ""))
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[^A-Za-z0-9 ]+", " ", s).upper()
    return re.sub(r"\s+", " ", s).strip()


def so_digitos(s):
    return re.sub(r"\D", "", str(s or ""))


def formatar_cnj(numero):
    n = so_digitos(numero)
    if len(n) != 20:
        return str(numero or "")
    return f"{n[:7]}-{n[7:9]}.{n[9:13]}.{n[13]}.{n[14:16]}.{n[16:]}"


def parse_dt(valor):
    """Aceita 2026-10-30, 2026-10-30T10:00:00.000Z, 30/10/2026, 20261030 e 20261030100000."""
    if valor is None:
        return None
    v = str(valor).strip()
    if not v:
        return None
    try:
        if re.fullmatch(r"\d{14}", v):
            return datetime.strptime(v, "%Y%m%d%H%M%S")
        if re.fullmatch(r"\d{8}", v):
            return datetime.strptime(v, "%Y%m%d")
        if re.match(r"\d{2}/\d{2}/\d{4}", v):
            return datetime.strptime(v[:10], "%d/%m/%Y")
        return datetime.strptime(v[:10], "%Y-%m-%d")
    except ValueError:
        return None


def limpar_texto(t):
    t = html.unescape(str(t or ""))
    t = re.sub(r"<[^>]+>", " ", t)
    t = t.replace("\xa0", " ")
    return re.sub(r"\s+", " ", t).strip()


def seguro_excel(v):
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)
        if len(v) > LIMITE_CELULA_EXCEL:
            v = v[:LIMITE_CELULA_EXCEL] + " [TEOR TRUNCADO - ver link/APOIO]"
    return v


def ultimo_dia_util_anterior(hoje=None):
    d = (hoje or date.today()) - timedelta(days=1)
    while d.weekday() >= 5:
        d -= timedelta(days=1)
    return d


def dias_da_janela(ini, fim):
    d = ini
    while d <= fim:
        yield d
        d += timedelta(days=1)


# ==============================================================================
# LEITURA DA PLANILHA DE CNPJs / TERMOS  (TODOS os nomes)
# ==============================================================================
_SUFIXOS = re.compile(r"[\s,\-]*\b(S\s*/\s*A|S\.\s*A\.?|SA|LTDA\.?|SPE|EIRELI)\s*\.?\s*$", re.IGNORECASE)


def _variantes(nome):
    nome = str(nome or "").strip()
    if not nome or nome.lower() == "nan":
        return []
    saida = [nome]
    for p in re.split(r"\s[-–—]\s", nome):          # "X - COELBA" -> "X", "COELBA"
        if p.strip():
            saida.append(p.strip())
    for v in list(saida):                            # versão sem "S/A", "LTDA", "SPE"
        w = v
        for _ in range(3):
            n = _SUFIXOS.sub("", w).strip(" ,.-")
            if n == w:
                break
            w = n
        if w and w != v:
            saida.append(w)
    return saida


def _jaccard(a, b):
    sa, sb = set(a.split()), set(b.split())
    return len(sa & sb) / len(sa | sb) if sa and sb else 0.0


def carregar_termos(caminho):
    """
    Lê a planilha (colunas EMPRESA / CNPJ / nome principal / TERMOS) e devolve:
      linhas : cada linha (empresa, cnpj) da planilha, na ordem, sem repetir
      grupos : por empresa -> {empresa, cnpj (matriz), principal, termos_norm}
      termos : lista de {termo, norm, grupo} SEM repetição, prontos para consultar
    Os nomes consultados são: nome da empresa, nome principal, cada linha de TERMOS e variações
    (sem 'S/A', sem 'LTDA', partes separadas por ' - ').
    """
    p = str(caminho).strip().strip('\'"').strip()
    df = pd.read_excel(p, dtype=str) if not p.lower().endswith((".csv", ".txt")) \
        else pd.read_csv(p, dtype=str, sep=None, engine="python")
    cols = {str(c).strip().lower(): c for c in df.columns}

    def achar(*chaves, padrao=None):
        for k, c in cols.items():
            if any(x in k for x in chaves):
                return c
        return padrao

    c_emp = achar("empresa", padrao=df.columns[0])
    c_cnpj = achar("cnpj", padrao=df.columns[1])
    c_prin = achar("quantidade", "principal", padrao=df.columns[2] if len(df.columns) > 2 else None)
    c_term = achar("termos", padrao=df.columns[3] if len(df.columns) > 3 else None)

    linhas, grupos, candidatos = [], {}, []
    vistos_linha = set()
    for _, r in df.iterrows():
        emp = str(r.get(c_emp) or "").strip()
        if not emp or emp.lower() == "nan":
            continue
        cnpj = str(r.get(c_cnpj) or "").strip()
        principal = str(r.get(c_prin) or "").strip() if c_prin else ""
        principal = "" if principal.lower() == "nan" else principal
        if (emp, cnpj) not in vistos_linha:
            vistos_linha.add((emp, cnpj))
            linhas.append({"empresa": emp, "cnpj": cnpj, "principal": principal or emp})
        g = grupos.setdefault(emp, {"empresa": emp, "cnpj": cnpj, "principal": principal or emp,
                                    "termos_norm": set()})
        if principal and g["principal"] == emp:
            g["principal"] = principal
        nomes = [emp, principal]
        if c_term and pd.notna(r.get(c_term)):
            nomes += [x for x in re.split(r"[\r\n]+", str(r[c_term])) if x.strip()]
        for n in nomes:
            for v in _variantes(n):
                candidatos.append((v, emp))

    # dono de cada termo = empresa mais parecida com ele (evita 'NEOENERGIA' ir pra COELBA)
    dono = {}
    for termo, emp in candidatos:
        k = norm(termo)
        if len(k) < 4:
            continue
        score = (1.0 if k == norm(emp) else _jaccard(k, norm(emp)))
        if k not in dono or score > dono[k][0]:
            dono[k] = (score, termo, emp)
    termos = []
    for k, (_, termo, emp) in dono.items():
        grupos[emp]["termos_norm"].add(k)
        termos.append({"termo": termo, "norm": k, "grupo": emp})
    return linhas, grupos, termos


def indice_termos(grupos):
    """[(termo_norm, grupo)] do mais longo pro mais curto (o mais específico ganha)."""
    itens = [(t, g) for g, d in grupos.items() for t in d["termos_norm"]]
    itens.sort(key=lambda x: -len(x[0]))
    return itens


# ==============================================================================
# CONSULTA AO DJEN (com limitador adaptativo + retry)
# ==============================================================================
class Limitador:
    """Intervalo mínimo entre requisições (compartilhado entre threads). Dobra no 429 e relaxa aos poucos."""

    def __init__(self, intervalo=0.30, minimo=0.12, maximo=8.0):
        self.intervalo, self.minimo, self.maximo = intervalo, minimo, maximo
        self._lock = threading.Lock()
        self._proximo = 0.0

    def esperar(self):
        with self._lock:
            agora = time.monotonic()
            quando = max(agora, self._proximo)
            self._proximo = quando + self.intervalo
        if quando > agora:
            time.sleep(quando - agora)

    def penalizar(self, retry_after=None):
        with self._lock:
            self.intervalo = min(self.maximo, self.intervalo * 2)
            if retry_after:
                self._proximo = max(self._proximo, time.monotonic() + retry_after)

    def recompensar(self):
        with self._lock:
            self.intervalo = max(self.minimo, self.intervalo * 0.97)


LIMITADOR = Limitador()


def requisitar_djen(session, params, tentativas=3, timeout=45.0):
    """GET com retry. Devolve (json, erro, status). 4xx (exceto 429) não sofre retry."""
    erro, status = "Falha de conexão/timeout no DJEN", None
    for tentativa in range(1, tentativas + 1):
        LIMITADOR.esperar()
        try:
            resp = session.get(DJEN_URL, params=params, timeout=timeout)
        except requests.RequestException as e:
            erro = f"Falha de conexão/timeout no DJEN ({type(e).__name__})"
            time.sleep(2 * tentativa)
            continue
        status = resp.status_code
        if status == 200:
            try:
                dados = resp.json()
            except ValueError:
                erro = "Resposta inválida do DJEN (JSON)"
                time.sleep(2 * tentativa)
                continue
            restante = resp.headers.get("x-ratelimit-remaining")
            if restante is not None and str(restante).isdigit() and int(restante) <= 1:
                LIMITADOR.penalizar(retry_after=3)
            else:
                LIMITADOR.recompensar()
            return dados, None, status
        if status == 429 or status >= 500:
            ra = resp.headers.get("Retry-After")
            espera = int(ra) if ra and ra.isdigit() else 5 * tentativa
            LIMITADOR.penalizar(retry_after=espera)
            erro = f"HTTP {status} no DJEN"
            time.sleep(min(espera, 30))
            continue
        return None, f"HTTP {status} no DJEN: {resp.text[:150]}", status
    return None, erro, status


def consultar_termo_dia(session, termo, dia_iso, tentativas=3, timeout=45.0):
    """Todas as páginas de um termo em um dia. Devolve (itens, erro). Em erro devolve o que já coletou."""
    itens, total, pagina = [], None, 1
    while pagina <= MAX_PAGINAS_POR_CONSULTA:
        params = {"nomeParte": termo, "dataDisponibilizacaoInicio": dia_iso, "dataDisponibilizacaoFim": dia_iso,
                  "pagina": pagina, "itensPorPagina": ITENS_POR_PAGINA}
        dados, erro, _ = requisitar_djen(session, params, tentativas, timeout)
        if erro:
            return itens, erro
        lote = dados.get("items") or []
        if dados.get("count") is not None:
            try:
                total = int(dados["count"])
            except (TypeError, ValueError):
                pass
        itens.extend(lote)
        if not lote:
            break
        if total is not None:
            if len(itens) >= total:
                break
        elif len(lote) < ITENS_POR_PAGINA:
            break
        pagina += 1
    else:
        return itens, f"Limite de {MAX_PAGINAS_POR_CONSULTA} páginas atingido (resultado pode estar incompleto)"
    return itens, None


def testar_conexao_djen(session, dia_iso):
    """
    Valida a API e se o filtro nomeParte está funcionando (se for ignorado, a API devolve TUDO do dia).
    Retorna (ok, mensagem). Timeout/5xx não impedem a execução (igual ao seu bot do DataJud).
    """
    print("🔍 [Diagnóstico] Validando comunicação com o DJEN (comunicaapi.pje.jus.br)...")
    base = {"dataDisponibilizacaoInicio": dia_iso, "dataDisponibilizacaoFim": dia_iso, "pagina": 1, "itensPorPagina": 1}
    d1, e1, st1 = requisitar_djen(session, {**base, "nomeParte": "COELBA"}, tentativas=2, timeout=45)
    if e1:
        if st1 is not None and 400 <= st1 < 500 and st1 != 429:
            return False, f"DJEN recusou a consulta de teste: {e1}"
        print(f"⚠️ O DJEN demorou/falhou no teste ({e1}). Seguindo mesmo assim: as consultas reais têm retry.\n")
        return True, ""
    d2, e2, _ = requisitar_djen(session, {**base, "nomeParte": "ZQXJWKVPLM TESTE INEXISTENTE"}, tentativas=2)
    n1, n2 = int(d1.get("count") or 0), int((d2 or {}).get("count") or 0) if not e2 else 0
    if "items" not in d1 and "count" not in d1:
        return False, f"Resposta inesperada do DJEN (chaves: {list(d1)[:8]}). A API pode ter mudado."
    if n2 > 0 and n2 >= n1:
        return False, ("O filtro nomeParte parece estar sendo IGNORADO pelo DJEN (um nome inexistente retornou "
                       f"{n2} resultados). Abortando para não baixar o diário inteiro. Verifique o swagger em "
                       "comunicaapi.pje.jus.br/swagger.")
    print(f"✅ [Diagnóstico] DJEN respondeu (nomeParte funcionando; 'COELBA' em {dia_iso}: {n1} comunicação(ões))\n")
    return True, ""


# ==============================================================================
# NORMALIZAÇÃO + CLASSIFICAÇÃO DE CADA COMUNICAÇÃO
# ==============================================================================
def _polo_tipo(p):
    p = norm(p)
    if p.startswith("A") or "ATIV" in p:
        return "A"
    if p.startswith("P") or "PASS" in p or p.startswith("R"):
        return "P"
    return "?"


_KW_A = r"AUTORA?|REQUERENTE|EXEQUENTE|APELANTE|RECORRENTE|IMPETRANTE|AGRAVANTE|EMBARGANTE|RECLAMANTE|PARTE AUTORA"
_KW_P = r"REU|RÉU|REQUERID[OA]|EXECUTAD[OA]|APELAD[OA]|RECORRID[OA]|IMPETRAD[OA]|AGRAVAD[OA]|EMBARGAD[OA]|RECLAMAD[OA]|PARTE DEMANDADA"
_FIM = rf"(?=\s+(?:Advogad|ADVOGAD|{_KW_A}|{_KW_P})|\s{{2,}}|$)"
_RE_A = re.compile(rf"(?:^|\s)(?:{_KW_A})(?:\(A\))?\s*:\s*(.{{3,150}}?){_FIM}")
_RE_P = re.compile(rf"(?:^|\s)(?:{_KW_P})(?:\(A\))?\s*:\s*(.{{3,150}}?){_FIM}")


def polos(destinatarios, texto_bruto):
    ativos, passivos = [], []
    for nome, polo in destinatarios:
        t = _polo_tipo(polo)
        (ativos if t == "A" else passivos if t == "P" else []).append(nome)
    if not ativos and not passivos and texto_bruto:     # plano B: cabeçalho do teor
        cab = re.sub(r"\xa0", " ", texto_bruto[:2500])
        ativos = [m.group(1).strip() for m in _RE_A.finditer(cab)][:3]
        passivos = [m.group(1).strip() for m in _RE_P.finditer(cab)][:4]
    return ", ".join(dict.fromkeys(ativos)), ", ".join(dict.fromkeys(passivos))


def extrair_comarca(orgao, teor):
    o = str(orgao or "")
    m = re.search(r"comarca\s+d[eao]s?\s+(.+)$", o, re.IGNORECASE)
    if m:
        return m.group(1).strip().rstrip(".")
    m = re.search(r"\sd[eao]s?\s+([^,]+)$", o, re.IGNORECASE)
    if m and len(m.group(1)) > 2 and not re.search(r"vara|juizado|c[ií]vel|turma", m.group(1), re.IGNORECASE):
        return m.group(1).strip()
    m = re.findall(r"([A-ZÀ-Ú][\wÀ-ú' ]{2,40})/([A-Z]{2}),?\s+(?:data|\d{1,2}\s+de)", str(teor or "")[-600:])
    return m[-1][0].strip() if m else ""


_PRAZO = re.compile(
    r"prazo\s+(?:legal\s+|comum\s+|de\s+|:\s*)*(?:(\d{1,3})|[a-zçãéíõ\-]+\s*\((\d{1,3})\))(?:\s*\([^)]{1,40}\))?"
    r"\s*(dias?|horas?|mes(?:es)?|m[eê]s)(?:\s+(úteis|uteis|corridos))?", re.IGNORECASE)


def detectar_prazo(t):
    m = _PRAZO.search(t or "")
    if not m:
        return ""
    n = m.group(1) or m.group(2)
    return f"{n} {m.group(3).lower()}" + (f" {m.group(4).lower()}" if m.group(4) else "")


_TUT_SIM = re.compile(
    r"(?:\bdefiro\b|\bconcedo\b|\bdefere-se\b|\bconcede-se\b|\bantecipo\b)[^.;]{0,90}?(?:tutela|liminar|antecipa[cç][aã]o)"
    r"|(?:tutela|liminar)[^.;]{0,60}?\b(?:deferid[oa]|concedid[oa])\b", re.IGNORECASE)
_TUT_NAO = re.compile(
    r"(?:\bindefiro\b|\bnego\b|\brejeito\b|\bindefere-se\b|\bn[aã]o\s+(?:defiro|concedo))[^.;]{0,90}?(?:tutela|liminar)"
    r"|(?:tutela|liminar)[^.;]{0,60}?\b(?:indeferid[oa]|negad[oa]|rejeitad[oa]|n[aã]o\s+(?:deferid[oa]|concedid[oa]))\b",
    re.IGNORECASE)


def detectar_tutela(t, tipo):
    """Devolve (SIM|NÃO, trecho, verificar). Usa a ÚLTIMA decisão citada (dispositivo vem no fim)."""
    t = t or ""
    nao = [(m.start(), m.end(), m) for m in _TUT_NAO.finditer(t)]
    sim = [(m.start(), m.end(), m) for m in _TUT_SIM.finditer(t)
           if not any(a <= m.start() < b for a, b, _ in nao)]
    todos = [(s, "SIM", m) for s, _, m in sim] + [(s, "NÃO", m) for s, _, m in nao]
    if todos:
        s, valor, m = max(todos, key=lambda x: x[0])
        trecho = t[max(0, s - 60): m.end() + 80].strip()
        return valor, trecho, False
    mencao = re.search(r"tutela|liminar", t, re.IGNORECASE)
    verificar = bool(mencao) and norm(tipo) in ("DECISAO", "DESPACHO", "SENTENCA", "DESPACHO DECISAO")
    return "NÃO", (t[max(0, mencao.start() - 60): mencao.end() + 120] if verificar else ""), verificar


def detectar_audiencia(t):
    """Devolve (SIM|NÃO, descrição) só quando há audiência DESIGNADA com data."""
    t = t or ""
    for m in re.finditer(r"audi[eê]ncias?", t, re.IGNORECASE):
        antes = t[max(0, m.start() - 45): m.start()].lower()
        if re.search(r"deixo de|dispens|n[aã]o (?:h[aá]|ser[aá]|designo)|sem\s", antes):
            continue
        jan = t[m.start(): m.start() + 180]
        d = re.search(r"(\d{2}/\d{2}/\d{4})", jan)
        if not d or not re.search(r"design|marcad|agendad|para\s+(?:o\s+)?dia|para\s+as|realizar-se|ser[aá]\s+realizada|redesign",
                                  jan[:d.start()], re.IGNORECASE):
            continue
        h = re.search(r"(\d{1,2})\s*(?:[:hH])\s*(\d{2})", jan[d.end():d.end() + 40])
        tp = re.search(r"audi[eê]ncias?\s+(?:de\s+|una\s+)?([a-zçãéíóú]+)", jan, re.IGNORECASE)
        tipo = tp.group(1).upper() if tp and tp.group(1).lower() not in ("designada", "marcada", "agendada", "para") else ""
        return "SIM", f"AUDIÊNCIA{(' DE ' + tipo) if tipo else ''} em {d.group(1)}" + (f" às {int(h.group(1)):02d}:{h.group(2)}" if h else "")
    return "NÃO", ""


def classificar_natureza(tipo_com, tipo_doc, teor):
    """CITAÇÃO só quando o ato é a citação em si (tipo 'Citação' ou 'fica citado'); 'cite-se' vai em ORDENA CITAÇÃO."""
    tipos = norm(f"{tipo_com} {tipo_doc}")
    ini = (teor or "")[:3000]
    if "CITACAO" in tipos:
        return "CITAÇÃO"
    if "EDITAL" in tipos and re.search(r"cita[cç][aã]o|\bcitad[oa]s?\b", ini, re.IGNORECASE):
        return "CITAÇÃO"
    if re.search(r"\bfica(?:m)?\b[^.]{0,80}\bcitad[oa]s?\b(?!\s*,?\s*conforme)|voc[eê]\s+est[aá]\s+sendo\s+citad", ini, re.IGNORECASE):
        return "CITAÇÃO"
    return "INTIMAÇÃO"


def ordena_citacao(teor):
    return bool(re.search(r"\bcite-se\b|\bcitem-se\b|determino a cita[cç][aã]o|proceda-se [àa] cita[cç][aã]o|"
                          r"expe[cç]a-se\s+(?:a\s+)?(?:carta|mandado)\s+de\s+cita[cç][aã]o", teor or "", re.IGNORECASE))


def normalizar_item(it):
    """Item bruto do DJEN -> dicionário plano (sem classificar)."""
    num = so_digitos(it.get("numero_processo") or it.get("numeroprocessocommascara"))
    dests = [(str(d.get("nome") or "").strip(), d.get("polo")) for d in (it.get("destinatarios") or []) if isinstance(d, dict)]
    advs = []
    for a in it.get("destinatarioadvogados") or []:
        adv = a.get("advogado") if isinstance(a, dict) else None
        if isinstance(adv, dict) and adv.get("nome"):
            advs.append(f"{adv['nome']} (OAB {adv.get('uf_oab', '')}{adv.get('numero_oab', '')})")
    dt = parse_dt(it.get("data_disponibilizacao") or it.get("datadisponibilizacao"))
    teor_bruto = it.get("texto") or ""
    return {
        "id": it.get("id") or it.get("hash") or f"{num}-{it.get('numeroComunicacao')}",
        "hash": it.get("hash", ""),
        "numero": num,
        "processo": it.get("numeroprocessocommascara") or formatar_cnj(num),
        "tribunal": str(it.get("siglaTribunal") or "").upper(),
        "orgao": str(it.get("nomeOrgao") or "").strip(),
        "classe": str(it.get("nomeClasse") or "").strip(),
        "tipo_comunicacao": str(it.get("tipoComunicacao") or "").strip(),
        "tipo_documento": str(it.get("tipoDocumento") or "").strip(),
        "meio": str(it.get("meiocompleto") or it.get("meio") or "").strip(),
        "disponibilizacao": dt,
        "teor": limpar_texto(teor_bruto),
        "link": it.get("link") or "",
        "destinatarios": dests,
        "advogados": advs,
        "ativo": it.get("ativo", True),
        "motivo_cancelamento": it.get("motivo_cancelamento") or "",
    }


def atribuir_grupo(comm, idx_termos):
    """Descobre a empresa da planilha a que a comunicação pertence. Devolve (grupo|None, 'DESTINATÁRIO'|'TEOR'|'')."""
    nomes = [f" {norm(n)} " for n, _ in comm["destinatarios"]]
    for t, g in idx_termos:
        k = f" {t} "
        if any(k in n for n in nomes):
            return g, "DESTINATÁRIO"
    corpo = f" {norm(comm['teor'][:4000])} "
    for t, g in idx_termos:
        if f" {t} " in corpo:
            return g, "TEOR"
    return None, ""


def enriquecer_comunicacao(comm, idx_termos, grupos, termo_buscado=""):
    """Preenche empresa, natureza, prazo, tutela, audiência, polos, UF, comarca."""
    g, via = atribuir_grupo(comm, idx_termos)
    comm["grupo"] = g
    comm["confirmacao"] = via or "NÃO CONFIRMADO"
    comm["termo_buscado"] = termo_buscado
    comm["termo_pesquisado"] = grupos[g]["principal"] if g else termo_buscado
    comm["cnpj"] = grupos[g]["cnpj"] if g else ""
    teor = comm["teor"]
    tipo = comm["tipo_documento"] or comm["tipo_comunicacao"]
    comm["tipo"] = tipo
    comm["natureza"] = classificar_natureza(comm["tipo_comunicacao"], comm["tipo_documento"], teor)
    comm["ordena_citacao"] = ordena_citacao(teor)
    comm["prazo"] = detectar_prazo(teor)
    comm["tutela"], comm["tutela_trecho"], comm["tutela_verificar"] = detectar_tutela(teor, tipo)
    comm["audiencia"], comm["audiencia_det"] = detectar_audiencia(teor)
    comm["polo_ativo"], comm["polo_passivo"] = polos(comm["destinatarios"], teor)
    comm["uf"] = UF_POR_TRIBUNAL.get(comm["tribunal"], "")
    comm["comarca"] = extrair_comarca(comm["orgao"], teor)
    return comm


# ==============================================================================
# DATAJUD: DATA DE DISTRIBUIÇÃO (reaproveita o bot_coelba_datajud.py)
# ==============================================================================
def consultar_datajud(session, numero, tentativas=2, timeout=30.0):
    """Devolve ({'distribuicao': date|None, 'classe':..., 'orgao':...}, erro). Não localizado => info vazia, erro None."""
    if dj is None:
        return None, "bot_coelba_datajud.py não encontrado"
    endpoint = dj.identificar_endpoint_tribunal(numero)
    if not endpoint:
        return None, "Tribunal não mapeado no DataJud"
    payload = {"size": 5, "_source": ["numeroProcesso", "dataAjuizamento", "classe", "orgaoJulgador", "grau"],
               "query": {"terms": {"numeroProcesso": [numero]}}}
    resp, erro = dj.requisitar(session, f"{DATAJUD_BASE}/{endpoint}/_search", payload, tentativas, timeout)
    if erro:
        return None, erro
    try:
        hits = resp.json().get("hits", {}).get("hits", [])
    except ValueError:
        return None, "Resposta inválida do DataJud (JSON)"
    datas = [(parse_dt(h["_source"].get("dataAjuizamento")), h["_source"]) for h in hits]
    datas = [(d, s) for d, s in datas if d]
    if not datas:
        return {"distribuicao": None, "classe": "", "orgao": ""}, None
    d, s = min(datas, key=lambda x: x[0])        # 1º grau = a mais antiga
    return {"distribuicao": d.date().isoformat(), "classe": (s.get("classe") or {}).get("nome", ""),
            "orgao": (s.get("orgaoJulgador") or {}).get("nome", "")}, None


def candidato_a_novo(comm, hoje=None):
    """Só vale consultar o DataJud quando o ano do número CNJ é o ano corrente (ou do último dia útil)."""
    corte = ultimo_dia_util_anterior(hoje)
    n = comm["numero"]
    return len(n) == 20 and int(n[9:13]) >= corte.year


# ==============================================================================
# CONSOLIDADO (processos novos, 1 linha por processo)
# ==============================================================================
def montar_consolidado(comms, info_dj, grupos, hoje=None):
    """
    comms: comunicações já enriquecidas; info_dj: {numero: {'distribuicao': 'YYYY-MM-DD'|None,...}}.
    Entra no CONSOLIDADO o processo cuja distribuição (DataJud) é >= último dia útil anterior.
    Sem data no DataJud (base ainda não atualizou): entra se houve CITAÇÃO e o ano é o corrente, marcado
    como 'DISTRIBUIÇÃO A CONFIRMAR'.
    """
    corte = ultimo_dia_util_anterior(hoje)
    por_proc = {}
    for c in comms:
        if c["grupo"] and c["ativo"] is not False:
            por_proc.setdefault(c["numero"], []).append(c)
    linhas = []
    for num, lst in por_proc.items():
        info = info_dj.get(num) or {}
        dist = parse_dt(info.get("distribuicao"))
        confirmar = False
        if dist:
            if GERAR_CONSOLIDADO_SOMENTE_NOVOS and dist.date() < corte:
                continue
        else:
            if not (any(x["natureza"] == "CITAÇÃO" for x in lst) and len(num) == 20 and int(num[9:13]) >= corte.year):
                continue
            confirmar = True
        lst.sort(key=lambda x: x["disponibilizacao"] or datetime.min)
        ref = lst[-1]
        grupo = Counter(x["grupo"] for x in lst).most_common(1)[0][0]
        tut = "SIM" if any(x["tutela"] == "SIM" for x in lst) else "NÃO"
        aud_l = [x["audiencia_det"] for x in lst if x["audiencia"] == "SIM"]
        det = []
        if tut == "SIM":
            det.append("TUTELA DEFERIDA")
        if aud_l:
            det.append(" | ".join(dict.fromkeys(aud_l)))
        if any(x["tutela_verificar"] for x in lst) and tut == "NÃO":
            det.append("CONFERIR TEOR: tutela mencionada sem decisão identificada")
        if confirmar:
            det.append("DISTRIBUIÇÃO A CONFIRMAR (DataJud ainda sem o processo)")
        linhas.append({
            "grupo": grupo, "processo": ref["processo"], "numero": num, "vara": ref["orgao"],
            "comarca": ref["comarca"], "uf": ref["uf"], "distribuicao": dist.date() if dist else None,
            "classe": (ref["classe"] or info.get("classe") or "").upper(),
            "polo_ativo": ref["polo_ativo"], "polo_passivo": ref["polo_passivo"],
            "tutela": tut, "audiencia": "SIM" if aud_l else "NÃO", "detalhes": " | ".join(det),
        })
    linhas.sort(key=lambda r: (r["distribuicao"] or date.min, r["processo"]))
    return linhas


# ==============================================================================
# EXPORTAÇÃO
# ==============================================================================
def pasta_saida():
    p = Path.home() / "Downloads"
    return p if p.exists() else Path.cwd()


def _cab(ws, linha, ncols):
    for c in range(1, ncols + 1):
        cel = ws.cell(row=linha, column=c)
        cel.font = Font(name="Calibri", size=11, bold=True)
        cel.fill = PatternFill(start_color=COR_CABECALHO, end_color=COR_CABECALHO, fill_type="solid")
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def exportar_intimacoes(comms, rotulo, pasta):
    """Layout idêntico ao INTIMAÇÕES ENERGIA DISP (Sheet1 com 7 colunas)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    cab = ["PROCESSO", "TEOR", "TRIBUNAL/ORGÃO EMISSOR ", "DISPONIBILIZAÇÃO", "CLASSE DO PROCESSO", "TIPO ", "TERMO PESQUISADO"]
    ws.append(cab)
    _cab(ws, 1, len(cab))
    linhas = sorted(comms, key=lambda c: (c["tribunal"], c["processo"], str(c["id"])))
    for c in linhas:
        ws.append([seguro_excel(x) for x in [
            c["processo"], c["teor"], c["tribunal"],
            c["disponibilizacao"].strftime("%d/%m/%Y") if c["disponibilizacao"] else "",
            c["classe"], c["tipo"], c["termo_pesquisado"]]])
    for col, w in zip("ABCDEFG", [27, 106, 30, 22, 75, 38, 49]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    caminho = pasta / f"INTIMAÇÕES ENERGIA DISP {rotulo}.xlsx"
    wb.save(caminho)
    return caminho


def _nome_aba(nome, usados):
    n = "COELBA" if "COELBA" in norm(nome).split() and "BAHIA" in norm(nome) else re.sub(r"[\[\]:*?/\\]", "", nome)[:31]
    base, i = n, 2
    while n in usados:
        n = f"{base[:28]}_{i}"
        i += 1
    usados.add(n)
    return n


def exportar_consolidado(linhas_novos, linhas_planilha, grupos, rotulo, pasta):
    """Layout idêntico ao ENERGIA - CONSOLIDADO CNPJ - CÍVEL (PAINEL + 1 aba por empresa)."""
    por_grupo = {}
    for r in linhas_novos:
        por_grupo.setdefault(r["grupo"], []).append(r)

    wb = Workbook()
    pn = wb.active
    pn.title = "PAINEL"
    cab = ["EMPRESA:", "CNPJ:", "QUANTIDADE TOTAL"] + UFS_PAINEL
    pn.append(cab)
    _cab(pn, 1, len(cab))
    usados_matriz = set()
    primeira_linha = 2
    for lin in linhas_planilha:
        g = lin["empresa"]
        eh_matriz = g not in usados_matriz
        usados_matriz.add(g)
        regs = por_grupo.get(g, []) if eh_matriz else []
        por_uf = Counter(r["uf"] for r in regs)
        pn.append([lin["empresa"], lin["cnpj"], len(regs)] + [por_uf.get(uf, 0) for uf in UFS_PAINEL])
    ultima = pn.max_row
    pn.append(["TOTAL", None, f"=SUM(C{primeira_linha}:C{ultima})"])
    pn["A" + str(pn.max_row)].font = Font(bold=True)
    pn.column_dimensions["A"].width = 64
    pn.column_dimensions["B"].width = 18
    pn.column_dimensions["C"].width = 18

    usados = {"PAINEL"}
    cnpjs_fixos = {c for c in CNPJS_ABAS_FIXAS}
    cab_aba = ["PROCESSO", "VARA", "COMARCA", "UF", "DISTRIBUIÇÃO", "CLASSE", "POLO ATIVO", "POLO ATIVO",
               "POLO PASSIVO", "POLO PASSIVO", "TUTELA  CONCEDIDA(SIM/NÃO)", "AUDIÊNCIA (SIM/NÃO)",
               "DETALHES AUDIÊNCIA/TUTELA"]
    for g, d in grupos.items():
        if g not in por_grupo and d["cnpj"] not in cnpjs_fixos:
            continue
        ws = wb.create_sheet(_nome_aba(g, usados))
        ws["A2"] = g
        ws["A2"].font = Font(size=14, bold=True)
        ws.append([])
        for c, t in enumerate(cab_aba, 1):
            ws.cell(row=3, column=c, value=t)
        _cab(ws, 3, len(cab_aba))
        for r in por_grupo.get(g, []):
            ws.append([r["processo"], r["vara"], r["comarca"], r["uf"], r["distribuicao"], r["classe"],
                       r["polo_ativo"], None, r["polo_passivo"], None, r["tutela"], r["audiencia"], r["detalhes"]])
            ws.cell(row=ws.max_row, column=5).number_format = "DD/MM/YYYY"
        for col, w in zip("ABCDEFGHIJKLM", [27, 45, 24, 6, 15, 45, 48, 14, 55, 14, 28, 20, 90]):
            ws.column_dimensions[col].width = w
    caminho = pasta / f"ENERGIA - CONSOLIDADO CNPJ - CÍVEL - {rotulo}.xlsx"
    wb.save(caminho)
    return caminho


def exportar_apoio(comms, novos_ids, resumo_termos, rotulo, pasta):
    """Arquivo de conferência: tudo que ajuda a validar antes de cadastrar no sistema do cliente."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DETALHES"
    cab = ["PROCESSO", "EMPRESA (PLANILHA)", "CNPJ", "NATUREZA", "TIPO", "DISPONIBILIZAÇÃO", "TRIBUNAL", "ÓRGÃO",
           "CLASSE", "POLO ATIVO", "POLO PASSIVO", "ADVOGADOS", "PRAZO IDENTIFICADO", "ORDENA CITAÇÃO?",
           "TUTELA", "TRECHO TUTELA (conferir)", "AUDIÊNCIA", "COMO FOI CONFIRMADO", "NOVO NESTA RODADA?",
           "TERMO BUSCADO", "LINK", "ID DJEN", "TEOR (início)"]
    ws.append(cab)
    _cab(ws, 1, len(cab))
    confirmados = [c for c in comms if c["grupo"] and c["ativo"] is not False]
    for c in sorted(confirmados, key=lambda x: (x["natureza"], x["tribunal"], x["processo"])):
        ws.append([seguro_excel(x) for x in [
            c["processo"], c["grupo"], c["cnpj"], c["natureza"], c["tipo"],
            c["disponibilizacao"].strftime("%d/%m/%Y") if c["disponibilizacao"] else "", c["tribunal"], c["orgao"],
            c["classe"], c["polo_ativo"], c["polo_passivo"], "; ".join(c["advogados"]), c["prazo"],
            "SIM" if c["ordena_citacao"] else "NÃO", c["tutela"] + (" (CONFERIR)" if c["tutela_verificar"] else ""),
            c["tutela_trecho"], c["audiencia_det"] or c["audiencia"], c["confirmacao"],
            "SIM" if c["id"] in novos_ids else "", c["termo_buscado"], c["link"], str(c["id"]), c["teor"][:600]]])
    for i, w in enumerate([27, 40, 20, 12, 18, 16, 10, 40, 38, 40, 40, 40, 18, 12, 14, 60, 30, 16, 12, 38, 40, 12, 80], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions

    wr = wb.create_sheet("REVISAR")
    cab_r = ["MOTIVO", "PROCESSO", "TRIBUNAL", "TIPO", "DISPONIBILIZAÇÃO", "DESTINATÁRIOS", "TERMO BUSCADO", "LINK", "TEOR (início)"]
    wr.append(cab_r)
    _cab(wr, 1, len(cab_r))
    for c in comms:
        motivo = ("COMUNICAÇÃO CANCELADA" + (f": {c['motivo_cancelamento']}" if c["motivo_cancelamento"] else "")) \
            if c["ativo"] is False else ("NOME NÃO CONFIRMADO NOS DESTINATÁRIOS/TEOR" if not c["grupo"] else "")
        if motivo:
            wr.append([seguro_excel(x) for x in [motivo, c["processo"], c["tribunal"], c["tipo"],
                       c["disponibilizacao"].strftime("%d/%m/%Y") if c["disponibilizacao"] else "",
                       "; ".join(n for n, _ in c["destinatarios"]), c["termo_buscado"], c["link"], c["teor"][:600]]])
    for i, w in enumerate([42, 27, 10, 18, 16, 60, 38, 40, 80], 1):
        wr.column_dimensions[get_column_letter(i)].width = w

    wt = wb.create_sheet("RESUMO_TERMOS")
    wt.append(["TERMO CONSULTADO", "EMPRESA", "DIA", "STATUS", "QTD RETORNADA", "ERRO"])
    _cab(wt, 1, 6)
    for r in resumo_termos:
        wt.append([seguro_excel(x) for x in r])
    for i, w in enumerate([55, 50, 12, 10, 14, 60], 1):
        wt.column_dimensions[get_column_letter(i)].width = w
    caminho = pasta / f"APOIO_CONFERENCIA_{rotulo}.xlsx"
    wb.save(caminho)
    return caminho

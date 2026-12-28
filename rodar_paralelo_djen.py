"""
rodar_paralelo_djen.py  -  EXECUÇÃO RÁPIDA: CITAÇÕES E INTIMAÇÕES (DJEN) + DISTRIBUIÇÃO (DataJud)

Mesma ideia do rodar_paralelo.py:
  - consultas em paralelo (com limitador automático: se o DJEN der 429 ele desacelera sozinho)
  - painel no console com % / certos / erros / velocidade / tempo restante
  - checkpoint: tudo é gravado na hora. Se travar, é só rodar de novo que continua de onde parou
  - 2ª passada automática nos erros temporários
  - se parar (Ctrl+C) ou der erro, gera os Excel com o que já tem
  - impede o Windows de suspender enquanto roda

Para PEGAR NOVIDADES no mesmo dia (o diário vai saindo ao longo do dia): rode de novo e escolha
"[R]efazer". Só o que for novo é marcado como "NOVO NESTA RODADA" no arquivo APOIO_CONFERENCIA.

COMO USAR: rode ESTE arquivo no PyCharm. Na mesma pasta precisam estar:
  bot_djen_citacoes_intimacoes.py   (base)
  bot_coelba_datajud.py             (o seu bot do DataJud - usado só p/ data de distribuição)
"""
import os
import sys
import json
import time
import ctypes
import threading
import traceback
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, date, timedelta
from pathlib import Path

import requests

PASTA_SCRIPT = Path(__file__).resolve().parent
sys.path.insert(0, str(PASTA_SCRIPT))
import bot_djen_citacoes_intimacoes as base  # noqa: E402

# ==============================================================================
# CONFIGURAÇÕES (pode ajustar)
# ==============================================================================
NUM_WORKERS = 6                  # consultas simultâneas ao DJEN. Se aparecer muito 429, baixe p/ 3
NUM_WORKERS_DATAJUD = 8          # consultas simultâneas ao DataJud (data de distribuição)
TIMEOUT_1A_PASSADA = 45.0
TENTATIVAS_1A_PASSADA = 2
TIMEOUT_2A_PASSADA = 90.0        # a 2ª passada é mais paciente (só os erros)
TENTATIVAS_2A_PASSADA = 3
MARCO_PERCENTUAL = 10
ERROS_SEGUIDOS_PARA_PAUSAR = 8   # disjuntor
PAUSA_DISJUNTOR_SEG = 45
LIMITE_TESTE = None              # ex.: 10 para testar só com os 10 primeiros termos
ARQUIVO_TERMOS_PADRAO = "TERMOS"  # se existir na pasta um .xlsx com isso no nome, ele sugere

PASTA_PROGRESSO = PASTA_SCRIPT / "progresso_djen"
PASTA_PROGRESSO.mkdir(exist_ok=True)
ARQ_LOG = PASTA_PROGRESSO / "execucao.log"

# ==============================================================================
# ESTADO GLOBAL
# ==============================================================================
LOCK = threading.Lock()
LOCK_ARQ = threading.Lock()
ABORTAR = threading.Event()
DONE = {}          # "termo_norm|dia" -> {"st": "OK"/"ERRO", "n": int, "erro": str}
ITENS = {}         # id -> {"it": item bruto, "termo": termo que achou}
ANTIGOS = set()    # ids que já existiam antes desta rodada (p/ marcar NOVO)
INFO_DJ = {}       # numero -> {"distribuicao":..., "erro":...}
_pausa_ate = 0.0
_erros_seguidos = 0
_local = threading.local()
ARQ_CHECKPOINT = None


class ExecucaoAbortada(Exception):
    pass


# ==============================================================================
# LOG / FORMATAÇÃO
# ==============================================================================
def log(msg):
    linha = f"[{datetime.now():%d/%m %H:%M:%S}] {msg}"
    print("\r" + " " * 140 + "\r" + linha)
    try:
        with LOCK_ARQ:
            with open(ARQ_LOG, "a", encoding="utf-8") as f:
                f.write(linha + "\n")
    except Exception:
        pass


def fmt_dur(seg):
    seg = int(max(seg, 0))
    h, resto = divmod(seg, 3600)
    m, s = divmod(resto, 60)
    return f"{h}h{m:02d}min" if h else f"{m}min{s:02d}s"


def barra(pct, largura=20):
    cheio = int(largura * pct / 100)
    return "█" * cheio + "░" * (largura - cheio)


def manter_acordado(ativar=True):
    if os.name != "nt":
        return
    try:
        ES_CONTINUOUS, ES_SYSTEM_REQUIRED = 0x80000000, 0x00000001
        ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED if ativar else ES_CONTINUOUS)
    except Exception:
        pass


# ==============================================================================
# CHECKPOINT (jsonl; várias rodadas no mesmo arquivo)
#   {"k":"R"}                                 nova rodada (zera os "OK" e guarda quem já existia)
#   {"k":"T","key":..,"st":..,"n":..,"erro":..}   termo/dia concluído
#   {"k":"I","id":..,"termo":..,"it":{...}}     comunicação encontrada
#   {"k":"D","num":..,"info":{...}}             data de distribuição (DataJud)
# ==============================================================================
def _gravar(reg):
    linha = json.dumps(reg, ensure_ascii=False, default=str)
    with LOCK_ARQ:
        with open(ARQ_CHECKPOINT, "a", encoding="utf-8") as f:
            f.write(linha + "\n")


def carregar_checkpoint():
    if not ARQ_CHECKPOINT.exists():
        return
    with open(ARQ_CHECKPOINT, "r", encoding="utf-8") as f:
        for linha in f:
            try:
                r = json.loads(linha)
                k = r["k"]
            except Exception:
                continue   # linha cortada por queda de energia
            if k == "R":
                ANTIGOS.update(ITENS.keys())
                DONE.clear()
            elif k == "T":
                DONE[r["key"]] = {"st": r["st"], "n": r.get("n", 0), "erro": r.get("erro", "")}
            elif k == "I":
                ITENS.setdefault(r["id"], {"it": r["it"], "termo": r["termo"]})
            elif k == "D":
                INFO_DJ[r["num"]] = r["info"]


# ==============================================================================
# CONSULTA DJEN (1 termo em 1 dia)
# ==============================================================================
def sessao_djen():
    s = getattr(_local, "dj", None)
    if s is None:
        s = requests.Session()
        s.headers.update(base.DJEN_HEADERS)
        s.mount("https://", requests.adapters.HTTPAdapter(pool_connections=8, pool_maxsize=8))
        _local.dj = s
    return s


def sessao_datajud():
    s = getattr(_local, "dt", None)
    if s is None:
        s = requests.Session()
        s.headers.update(base.dj.HEADERS)
        s.mount("https://", requests.adapters.HTTPAdapter(pool_connections=8, pool_maxsize=8))
        _local.dt = s
    return s


def aguardar_freio():
    while not ABORTAR.is_set():
        restante = _pausa_ate - time.time()
        if restante <= 0:
            return
        time.sleep(min(restante, 2))


def atualizar_freio(ok):
    global _pausa_ate, _erros_seguidos
    pausar = False
    with LOCK:
        if not ok:
            _erros_seguidos += 1
            if _erros_seguidos >= ERROS_SEGUIDOS_PARA_PAUSAR and time.time() > _pausa_ate:
                _pausa_ate = time.time() + PAUSA_DISJUNTOR_SEG
                _erros_seguidos = 0
                pausar = True
        else:
            _erros_seguidos = 0
    if pausar:
        log(f"⏸️ Muitos erros seguidos: pausando {PAUSA_DISJUNTOR_SEG}s (se repetir, baixe NUM_WORKERS).")


def tarefa_djen(termo, dia_iso, tentativas, timeout):
    if ABORTAR.is_set():
        return termo, dia_iso, None, None
    aguardar_freio()
    itens, erro = base.consultar_termo_dia(sessao_djen(), termo["termo"], dia_iso, tentativas, timeout)
    atualizar_freio(erro is None)
    if erro and ("HTTP 401" in erro or "HTTP 403" in erro):
        ABORTAR.set()
    return termo, dia_iso, itens, erro


def registrar_resultado_djen(termo, dia_iso, itens, erro):
    key = f"{termo['norm']}|{dia_iso}"
    novos = 0
    for it in itens or []:
        n = base.normalizar_item(it)
        with LOCK:
            if n["id"] in ITENS:
                continue
            ITENS[n["id"]] = {"it": it, "termo": termo["termo"]}
        _gravar({"k": "I", "id": n["id"], "termo": termo["termo"], "it": it})
        novos += 1
    reg = {"st": "ERRO" if erro else "OK", "n": len(itens or []), "erro": erro or ""}
    with LOCK:
        DONE[key] = reg
    _gravar({"k": "T", "key": key, **reg})


# ==============================================================================
# PAINEL
# ==============================================================================
def linha_painel(total, feitos, t_ini, feitos_sessao, restantes, label):
    pct = feitos * 100 / max(total, 1)
    dec = time.time() - t_ini
    vel = feitos_sessao / dec * 60 if dec > 0 else 0
    eta = fmt_dur(restantes / (vel / 60)) if vel > 0 else "..."
    if label == "DJEN":
        certos = sum(1 for v in DONE.values() if v["st"] == "OK")
        erros = sum(1 for v in DONE.values() if v["st"] == "ERRO")
        extra = f"✅{certos} ❌{erros} | {len(ITENS)} comunic. | "
    else:
        extra = ""
    print(f"\r{label} [{barra(pct)}] {pct:5.1f}% {feitos}/{total} | {extra}{vel:.0f}/min | resta ~{eta}   ",
          end="", flush=True)


def passada_djen(tarefas, total, workers, tentativas, timeout, marcos=True):
    if not tarefas:
        return
    t_ini, ultimo, feitos = time.time(), 0.0, 0
    ja = total - len(tarefas)
    prox_marco = (int(ja * 100 / max(total, 1)) // MARCO_PERCENTUAL + 1) * MARCO_PERCENTUAL
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [ex.submit(tarefa_djen, t, d, tentativas, timeout) for t, d in tarefas]
        for fut in as_completed(futs):
            try:
                termo, dia, itens, erro = fut.result()
            except Exception as e:
                log(f"⚠️ Falha inesperada numa consulta: {type(e).__name__}: {e}")
                continue
            if itens is None and erro is None:
                continue
            registrar_resultado_djen(termo, dia, itens, erro)
            feitos += 1
            agora = time.time()
            if agora - ultimo >= 1 or feitos == len(tarefas):
                linha_painel(total, ja + feitos, t_ini, feitos, len(tarefas) - feitos, "DJEN")
                ultimo = agora
            pct = (ja + feitos) * 100 / total
            if marcos and pct >= prox_marco:
                log(f"📊 {pct:.0f}% ({ja + feitos}/{total}) | {len(ITENS)} comunicações até agora")
                while prox_marco <= pct:
                    prox_marco += MARCO_PERCENTUAL
    print()
    if ABORTAR.is_set():
        raise ExecucaoAbortada("O DJEN recusou o acesso (401/403) durante a execução.")


# ==============================================================================
# DATAJUD: data de distribuição dos processos candidatos a "novo"
# ==============================================================================
def tarefa_datajud(num):
    if ABORTAR.is_set():
        return num, None, None
    info, erro = base.consultar_datajud(sessao_datajud(), num)
    return num, info, erro


def passada_datajud(candidatos):
    pend = [n for n in candidatos if not (n in INFO_DJ and not INFO_DJ[n].get("erro"))]
    if not pend:
        return
    if base.dj is None:
        log("⚠️ bot_coelba_datajud.py não está na pasta: pulando confirmação de distribuição.")
        return
    log(f"🏛️ Confirmando data de distribuição no DataJud: {len(pend)} processo(s) do ano corrente...")
    t_ini, feitos, ultimo = time.time(), 0, 0.0
    with ThreadPoolExecutor(max_workers=NUM_WORKERS_DATAJUD) as ex:
        futs = [ex.submit(tarefa_datajud, n) for n in pend]
        for fut in as_completed(futs):
            try:
                num, info, erro = fut.result()
            except Exception as e:
                log(f"⚠️ Falha inesperada no DataJud: {type(e).__name__}: {e}")
                continue
            if info is None and erro is None:
                continue
            reg = info if info is not None else {"distribuicao": None, "erro": erro}
            if info is None:
                reg = {"distribuicao": None, "classe": "", "orgao": "", "erro": erro}
            INFO_DJ[num] = reg
            _gravar({"k": "D", "num": num, "info": reg})
            feitos += 1
            if time.time() - ultimo >= 1 or feitos == len(pend):
                linha_painel(len(pend), feitos, t_ini, feitos, len(pend) - feitos, "DataJud")
                ultimo = time.time()
    print()


# ==============================================================================
# CONSOLIDAÇÃO + EXPORTAÇÃO
# ==============================================================================
def montar_comunicacoes(grupos, idx):
    comms = []
    for cid, d in ITENS.items():
        c = base.normalizar_item(d["it"])
        base.enriquecer_comunicacao(c, idx, grupos, d["termo"])
        comms.append(c)
    return comms


def finalizar(comms_ctx, t_inicio, rotulo, motivo=None):
    grupos, idx, linhas_planilha, resumo_termos = comms_ctx
    comms = montar_comunicacoes(grupos, idx)
    confirmadas = [c for c in comms if c["grupo"] and c["ativo"] is not False]

    candidatos = sorted({c["numero"] for c in confirmadas if base.candidato_a_novo(c)})
    if not motivo:
        try:
            passada_datajud(candidatos)
        except Exception as e:
            log(f"⚠️ Falha na etapa DataJud ({type(e).__name__}: {e}). Seguindo sem ela.")
    novos_proc = base.montar_consolidado(confirmadas, INFO_DJ, grupos)

    pasta = base.pasta_saida()
    novos_ids = {c["id"] for c in comms if ANTIGOS and c["id"] not in ANTIGOS}
    saidas = []
    for nome, fn in [
        ("Intimações", lambda: base.exportar_intimacoes(confirmadas, rotulo, pasta)),
        ("Consolidado", lambda: base.exportar_consolidado(novos_proc, linhas_planilha, grupos, rotulo, pasta)),
        ("Apoio", lambda: base.exportar_apoio(comms, novos_ids, resumo_termos(), rotulo, pasta)),
    ]:
        try:
            saidas.append(fn())
        except Exception as e:
            log(f"⚠️ Falha ao gerar '{nome}': {type(e).__name__}: {e}\n{traceback.format_exc()}")

    print("\n" + "=" * 80)
    print("⛔ EXECUÇÃO INTERROMPIDA - RELATÓRIO PARCIAL" if motivo else "🏁 EXECUÇÃO CONCLUÍDA")
    if motivo:
        print(f"Motivo: {motivo}")
    print("=" * 80)
    nat = Counter(c["natureza"] for c in confirmadas)
    print(f"Comunicações únicas confirmadas: {len(confirmadas)}  "
          f"(citações: {nat.get('CITAÇÃO', 0)} | intimações: {nat.get('INTIMAÇÃO', 0)})")
    print(f"Fora da lista / a revisar: {len(comms) - len(confirmadas)}")
    print("Por tribunal: " + ", ".join(f"{k} {v}" for k, v in Counter(c['tribunal'] for c in confirmadas).most_common(8)))
    print("Por empresa:  " + ", ".join(f"{k[:28]} {v}" for k, v in Counter(c['grupo'] for c in confirmadas).most_common(6)))
    print(f"Processos novos no CONSOLIDADO: {len(novos_proc)}"
          f" (a confirmar distribuição: {sum('A CONFIRMAR' in r['detalhes'] for r in novos_proc)})")
    if ANTIGOS:
        print(f"🆕 Novos desde a rodada anterior: {len(novos_ids)}")
    erros = [k for k, v in DONE.items() if v["st"] == "ERRO"]
    if erros:
        print(f"⚠️ {len(erros)} consulta(s) com erro (resultado pode estar incompleto) -> rode de novo p/ tentar só elas.")
    print(f"\n⏱ Tempo total: {fmt_dur(time.time() - t_inicio)}")
    for s in saidas:
        print(f"📁 {s}")
    print(f"💾 Checkpoint: {ARQ_CHECKPOINT}")
    print("=" * 80)


# ==============================================================================
# ENTRADAS INTERATIVAS
# ==============================================================================
def pedir_planilha_termos():
    sugestao = next((p for p in sorted(PASTA_SCRIPT.glob("*.xlsx")) if ARQUIVO_TERMOS_PADRAO.lower() in p.name.lower()), None)
    msg = "👉 Arraste ou digite o caminho da planilha de CNPJs/TERMOS (.xlsx)"
    msg += f" [ENTER = {sugestao.name}]: " if sugestao else ": "
    r = input(msg).strip().strip('\'"').strip()
    return str(sugestao) if (not r and sugestao) else r


def pedir_janela():
    r = input("📅 Data de disponibilização [ENTER = hoje | dd/mm/aaaa | dd/mm/aaaa a dd/mm/aaaa]: ").strip()
    if not r:
        return date.today(), date.today()
    partes = [p.strip() for p in r.lower().replace(" até ", " a ").split(" a ")]
    try:
        ini = datetime.strptime(partes[0], "%d/%m/%Y").date()
        fim = datetime.strptime(partes[1], "%d/%m/%Y").date() if len(partes) > 1 else ini
    except ValueError:
        print("⚠️ Data inválida, usando hoje.")
        return date.today(), date.today()
    return ini, max(ini, fim)


# ==============================================================================
# PRINCIPAL
# ==============================================================================
def main():
    global ARQ_CHECKPOINT
    print("=" * 70)
    print(" CITAÇÕES E INTIMAÇÕES: DJEN + DataJud (paralelo + painel + checkpoint)")
    print("=" * 70)

    caminho = pedir_planilha_termos()
    try:
        linhas_planilha, grupos, termos = base.carregar_termos(caminho)
    except Exception as e:
        print(f"❌ Não foi possível ler a planilha de termos: {type(e).__name__}: {e}")
        sys.exit(1)
    if LIMITE_TESTE:
        termos = termos[:LIMITE_TESTE]
        print(f"🧪 MODO TESTE: só {len(termos)} termos.")
    print(f"📖 {len(linhas_planilha)} linha(s) de CNPJ, {len(grupos)} empresa(s), {len(termos)} nome(s)/termo(s) distintos a consultar.")

    ini, fim = pedir_janela()
    dias = [d.isoformat() for d in base.dias_da_janela(ini, fim)]
    rotulo = (fim if ini == fim else fim).strftime("%d.%m.%Y")

    with requests.Session() as s_teste:
        s_teste.headers.update(base.DJEN_HEADERS)
        ok, msg = base.testar_conexao_djen(s_teste, dias[0])
        if not ok:
            print(f"\n❌ {msg}")
            sys.exit(1)

    ARQ_CHECKPOINT = PASTA_PROGRESSO / f"checkpoint_{ini.isoformat()}_{fim.isoformat()}.jsonl"
    carregar_checkpoint()
    idx = base.indice_termos(grupos)

    todas = [(t, d) for d in dias for t in termos]
    pendentes = [(t, d) for t, d in todas if DONE.get(f"{t['norm']}|{d}", {}).get("st") != "OK"]
    if not pendentes and ITENS:
        r = input(f"✔️ Esta janela já foi concluída ({len(ITENS)} comunicações salvas).\n"
                  "   [R]efazer para pegar NOVIDADES (padrão) ou [U]sar só o que já tem? ").strip().lower()
        if not r.startswith("u"):
            ANTIGOS.update(ITENS.keys())
            DONE.clear()
            _gravar({"k": "R"})
            pendentes = list(todas)
    elif not ITENS and not ARQ_CHECKPOINT.exists():
        _gravar({"k": "R"})
    elif len(pendentes) < len(todas):
        log(f"♻️ Retomando: {len(todas) - len(pendentes)} consultas já estavam salvas; faltam {len(pendentes)}.")

    def resumo_termos():
        linhas = []
        for t, d in todas:
            v = DONE.get(f"{t['norm']}|{d}", {"st": "PENDENTE", "n": 0, "erro": ""})
            linhas.append([t["termo"], t["grupo"], d, v["st"], v["n"], v["erro"]])
        return linhas

    ctx = (grupos, idx, linhas_planilha, resumo_termos)
    t_inicio = time.time()
    manter_acordado(True)
    log(f"🚀 Iniciando {len(pendentes)} consulta(s) com {NUM_WORKERS} em paralelo "
        f"({len(termos)} termos × {len(dias)} dia(s)). Tudo é salvo em: {PASTA_PROGRESSO}")
    try:
        passada_djen(pendentes, len(todas), NUM_WORKERS, TENTATIVAS_1A_PASSADA, TIMEOUT_1A_PASSADA)

        erros = [(t, d) for t, d in todas if DONE.get(f"{t['norm']}|{d}", {}).get("st") == "ERRO"]
        if erros:
            log(f"🔁 Reprocessando {len(erros)} consulta(s) com erro (aguardando 10s)...")
            time.sleep(10)
            passada_djen(erros, len(todas), max(1, NUM_WORKERS // 2), TENTATIVAS_2A_PASSADA, TIMEOUT_2A_PASSADA,
                         marcos=False)
        finalizar(ctx, t_inicio, rotulo)
    except ExecucaoAbortada as e:
        log(f"⛔ {e}")
        finalizar(ctx, t_inicio, rotulo, motivo=str(e))
    except KeyboardInterrupt:
        ABORTAR.set()
        log("⛔ Interrompido manualmente.")
        finalizar(ctx, t_inicio, rotulo, motivo="Interrompido manualmente (Stop/Ctrl+C).")
    except Exception:
        ABORTAR.set()
        tb = traceback.format_exc()
        log(tb)
        finalizar(ctx, t_inicio, rotulo, motivo="Erro inesperado:\n" + tb)
    finally:
        manter_acordado(False)


if __name__ == "__main__":
    main()

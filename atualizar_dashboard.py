"""
atualizar_dashboard.py
======================
1. Le STATUS AB.xlsx (terceira aba) -> lista de SPEs
2. Le BBOG6616 - SPE Historico.xlsx -> SPEs com STATUS = Faturado
3. Remove do dashboard qualquer SPE faturada
4. Injeta o resultado no dashboard.html (bloco RAW + variaveis JS)
5. Atualiza tambem o rotulo visivel de datas (<span> do topo)
Roda na inicializacao e depois a cada 10 minutos.

Dependencias:
    pip install openpyxl schedule
"""

import json
import re
import time
import logging
from pathlib import Path
from datetime import datetime, date, timedelta

import openpyxl
import schedule

# Para historico de atrasos
import ast
HIST_PATH = Path(__file__).parent / "historico_spe_atraso.py"

# -- CONFIGURACOES -------------------------------------------------------------

EXCEL_PATH  = r"C:\Users\bolivei2\Desktop\PASTAS\PLANTAO\DASHBOARD\CHAT_BOT_STATUS\STATUS AB.xlsx"
BBOG_PATH   = r"C:\Users\bolivei2\Desktop\PASTAS\PLANTAO\DASHBOARD\CHAT_BOT_STATUS\BBOG6616 - SPE Historico.xlsx"
DASH_PATH   = r"C:\Users\bolivei2\Desktop\PASTAS\PLANTAO\DASHBOARD\CHAT_BOT_STATUS\dashboard\dashboard.html"
SHEET_INDEX = 2        # terceira aba do STATUS AB (0-based)
HEADER_ROW  = 2        # linha do cabecalho no STATUS AB (1-based)
INTERVALO   = 10       # minutos entre cada atualizacao

# Indices na BBOG (linha de cabecalho = linha 2, dados a partir da linha 3)
BBOG_COL_SPE    = 3    # coluna D = SPE
BBOG_COL_STATUS = 13   # coluna N = STATUS

COL_MAP = {
    0:  "programador",
    1:  "criticidade",
    2:  "origem",
    3:  "destino",
    4:  "spe",
    5:  "ravex",
    6:  "km",
    7:  "status_fabrica",
    8:  "embarque",
    9:  "motivo_atraso",
    10: "obs",
    11: "transporte",
}

# Indice da coluna que contem a SPE no STATUS AB (deve ser numerica)
SPE_COL = 4

# -- LOGGING -------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger(__name__)

# -- FUNCOES -------------------------------------------------------------------

def _datas_arquivos():
    """Retorna (status_str, bbog_str) com a data de modificacao dos .xlsx."""
    status_str = datetime.fromtimestamp(Path(EXCEL_PATH).stat().st_mtime).strftime('%d/%m/%Y %H:%M')
    bbog_str   = datetime.fromtimestamp(Path(BBOG_PATH).stat().st_mtime).strftime('%d/%m/%Y %H:%M')
    return status_str, bbog_str


def ler_faturados() -> set:
    """Le a BBOG e retorna set com numeros de SPE que estao Faturados."""
    log.info("Lendo BBOG (pode demorar alguns segundos - arquivo grande)...")
    wb = openpyxl.load_workbook(BBOG_PATH, read_only=True, data_only=True)
    ws = wb.worksheets[0]

    faturados = set()
    for row in ws.iter_rows(min_row=3, values_only=True):
        spe_val    = row[BBOG_COL_SPE]
        status_val = row[BBOG_COL_STATUS]
        if spe_val is None:
            continue
        if str(status_val).strip() == "Faturado":
            try:
                faturados.add(str(int(float(spe_val))))
            except (TypeError, ValueError):
                pass

    wb.close()
    log.info("BBOG lida: %d SPEs com status Faturado encontradas.", len(faturados))
    return faturados


def _spe_numerica(valor):
    """Converte o valor da coluna SPE para string numerica.
    Retorna None se nao for uma SPE valida (texto, rotulo de tabela
    dinamica como 'Rotulos de Coluna', totais, vazio, etc.)."""
    if valor is None:
        return None
    try:
        return str(int(float(valor)))
    except (TypeError, ValueError):
        return None


def ler_planilha() -> list:
    """Le STATUS AB e retorna lista de dicionarios.

    Linhas cuja coluna SPE nao seja numerica sao ignoradas, evitando que
    rotulos de tabela dinamica, totais ou cabecalhos repetidos quebrem a
    atualizacao inteira.
    """
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws = wb.worksheets[SHEET_INDEX]

    registros = []
    ignoradas = 0
    for row in ws.iter_rows(min_row=HEADER_ROW + 1, values_only=True):
        if not any(v is not None for v in row):
            continue
        if row[0] is None:
            continue

        spe_raw = row[SPE_COL] if len(row) > SPE_COL else None
        spe_num = _spe_numerica(spe_raw)
        if spe_num is None:
            ignoradas += 1
            continue

        rec = {}
        for idx, chave in COL_MAP.items():
            val = row[idx] if idx < len(row) else None

            if chave == "embarque":
                if isinstance(val, (datetime, date)):
                    val = val.strftime("%Y-%m-%d")
                elif val is None:
                    val = ""
                else:
                    val = str(val)

            elif chave == "spe":
                val = spe_num

            elif chave == "km":
                if val is None:
                    val = "Sem sinal"
                else:
                    try:
                        val = f"{float(val):.2f}"
                    except (TypeError, ValueError):
                        val = str(val)

            elif chave == "criticidade":
                val = str(val).strip().replace(" +", "").upper() if val else ""

            else:
                val = str(val).strip() if val is not None else ""

            rec[chave] = val

        registros.append(rec)

    wb.close()
    if ignoradas:
        log.info("Linhas ignoradas (sem SPE numerica): %d", ignoradas)
    log.info("STATUS AB lido: %d registros validos.", len(registros))
    return registros


def filtrar_faturados(registros: list, faturados: set) -> list:
    """Remove da lista as SPEs que constam como Faturado na BBOG."""
    antes = len(registros)
    filtrados = [r for r in registros if r.get("spe") not in faturados]
    removidos = antes - len(filtrados)
    if removidos > 0:
        log.info("Removidas %d SPE(s) faturadas do dashboard.", removidos)
    else:
        log.info("Nenhuma SPE faturada encontrada no STATUS AB.")
    return filtrados


def montar_raw_js(registros: list) -> str:
    """Serializa a lista como JSON e monta o bloco RAW+TODAY."""
    json_str = json.dumps(registros, ensure_ascii=False, separators=(',', ':'))
    hoje = date.today().strftime('%Y-%m-%d')
    status_str, bbog_str = _datas_arquivos()
    now = datetime.now()
    proxima = now + timedelta(minutes=INTERVALO)
    next_update = proxima.strftime('%d/%m/%Y %H:%M')
    return (
        "// BLOCO_DASHBOARD_VARS_INICIO\n"
        f"let RAW={json_str};\n"
        f"let TODAY='{hoje}';\n"
        f"const STATUS_AB_DATA='{status_str}';\n"
        f"const BBOG_DATA='{bbog_str}';\n"
        f"const NEXT_UPDATE='{next_update}';\n"
        "// BLOCO_DASHBOARD_VARS_FIM\n"
    )


def atualizar_span_datas(conteudo: str) -> str:
    """Atualiza o rotulo visivel de datas (<span> do topo) com a data dos
    arquivos. Mesmo padrao usado pelo atualiza_datas_dashboard.py."""
    status_str, bbog_str = _datas_arquivos()
    texto = f"STATUS AB: {status_str} | BBOG: {bbog_str}"
    novo, n = re.subn(
        r'(<span style="font-size:10px;color:var\(--muted\);">)[^<]*(</span>)',
        lambda m: m.group(1) + texto + m.group(2),
        conteudo,
        count=1,
    )
    if n == 0:
        log.warning("Rotulo de datas (<span>) nao encontrado no HTML - nada atualizado nele.")
    else:
        log.info("Rotulo de datas atualizado: %s", texto)
    return novo


def atualizar_html(novo_raw_js: str):
    """Substitui o bloco RAW+TODAY e atualiza o rotulo de datas no HTML."""
    dash = Path(DASH_PATH)
    if not dash.exists():
        log.error("Dashboard nao encontrado: %s", DASH_PATH)
        return

    conteudo = dash.read_text(encoding="utf-8")

    # Remove TODAS as ocorrencias do bloco (inclusive copias soltas fora do script)
    padrao = r"// BLOCO_DASHBOARD_VARS_INICIO.*?// BLOCO_DASHBOARD_VARS_FIM\n?"
    conteudo_limpo = re.sub(padrao, "", conteudo, flags=re.DOTALL)

    # Insere o bloco logo apos a PRIMEIRA tag <script> que contem o codigo do dashboard
    script_tag = re.search(r"<script(?![^>]*\bsrc\b)[^>]*>(?=.*?function init\(\))", conteudo_limpo, flags=re.DOTALL)
    if not script_tag:
        # fallback: usa a ultima tag script sem src
        matches = list(re.finditer(r"<script(?![^>]*\bsrc\b)[^>]*>", conteudo_limpo))
        if not matches:
            log.error("Tag script principal nao encontrada.")
            return
        script_tag = matches[-1]
    idx = script_tag.end()
    conteudo_final = conteudo_limpo[:idx] + "\n" + novo_raw_js + conteudo_limpo[idx:]

    # Atualiza tambem o rotulo visivel de datas
    conteudo_final = atualizar_span_datas(conteudo_final)

    dash.write_text(conteudo_final, encoding="utf-8")

    try:
        total = len(json.loads(novo_raw_js.split("let RAW=")[1].split(";\n")[0]))
    except Exception:
        total = 0
    log.info("Dashboard atualizado com %d SPEs.", total)


def job():
    """Tarefa principal: le ambos os arquivos, filtra faturados, atualiza HTML."""
    log.info("--- Iniciando atualizacao ---")
    proxima = datetime.now() + timedelta(minutes=INTERVALO)
    log.info("Proxima atualizacao prevista para: %s", proxima.strftime("%H:%M"))

    try:
        faturados = ler_faturados()
        registros = ler_planilha()
        registros = filtrar_faturados(registros, faturados)
        novo_raw  = montar_raw_js(registros)
        atualizar_html(novo_raw)

        # Historico de atrasos
        hoje = date.today().strftime("%Y-%m-%d")
        atrasadas = [r for r in registros if r.get("embarque", "") < hoje and r.get("motivo_atraso")]
        if HIST_PATH.exists():
            hist_code = HIST_PATH.read_text(encoding="utf-8")
            try:
                hist_ns = {}
                exec(hist_code, hist_ns)
                hist = hist_ns.get("HISTORICO_SPE_ATRASO", [])
            except Exception as e:
                log.error("Erro ao ler historico: %s", e)
                hist = []
        else:
            hist = []

        hist_keys = set((h["data"], h["spe"], h["motivo"]) for h in hist)
        novos = []
        for r in atrasadas:
            key = (hoje, r["spe"], r["motivo_atraso"])
            if key not in hist_keys:
                novos.append({"data": hoje, "spe": r["spe"], "motivo": r["motivo_atraso"]})
                hist_keys.add(key)
        if novos:
            hist.extend(novos)
            with open(HIST_PATH, "w", encoding="utf-8") as f:
                f.write("# Historico de SPEs com atraso\n")
                f.write("# Formato: [{ data: 'YYYY-MM-DD', spe: 'xxxxxxx', motivo: 'motivo_atraso' }]\n")
                f.write(f"HISTORICO_SPE_ATRASO = {json.dumps(hist, ensure_ascii=False, indent=2)}\n")
            log.info("Historico atualizado: +%d novas SPEs atrasadas registradas.", len(novos))
        else:
            log.info("Nenhuma nova SPE atrasada para historico.")

    except FileNotFoundError as e:
        log.error("Arquivo nao encontrado: %s", e)
    except Exception as e:
        log.exception("Erro inesperado: %s", e)


# -- EXECUCAO ------------------------------------------------------------------

if __name__ == "__main__":
    log.info("=== Atualizador de Dashboard iniciado ===")
    log.info("STATUS AB : %s", EXCEL_PATH)
    log.info("BBOG      : %s", BBOG_PATH)
    log.info("HTML      : %s", DASH_PATH)
    log.info("Ciclo     : a cada %d minutos", INTERVALO)

    job()

    schedule.every(INTERVALO).minutes.do(job)

    while True:
        schedule.run_pending()
        time.sleep(30)
"""
UiPath LATAM — Pipeline Tracker Auto-Updater
=============================================
Monitora o arquivo Excel e regenera o HTML automaticamente
sempre que detectar uma alteração salva.

USO:
  python update_tracker.py

REQUISITOS:
  pip install pandas openpyxl watchdog
"""

import os
import sys
import time
import json
import shutil
import hashlib
import logging
import subprocess
from pathlib import Path
from datetime import datetime

import pandas as pd
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# ─────────────────────────────────────────────
#  CONFIGURAÇÃO — ajuste esses caminhos
# ─────────────────────────────────────────────
BASE_DIR     = Path(__file__).parent          # pasta onde está este script
EXCEL_FILE   = BASE_DIR / "LATAM_Weekly_Activities_FY27_Q4.xlsx"
OUTPUT_HTML  = BASE_DIR / "uipath_pipeline_tracker.html"
TEMPLATE_HTML = BASE_DIR / "uipath_tracker_template.html"  # gerado automaticamente
LOG_FILE     = BASE_DIR / "tracker_update.log"

GIT_AUTO_PUSH = True   # True = faz commit + push automático para o GitHub a cada atualização

SHEETS = {
    "weekly":  "Weekly Activities NL",
    "wow":     "WoW NL",
    "ranking": "Ranking NL",
}
# ─────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)


# ══════════════════════════════════════════════
#  LEITURA DO EXCEL
# ══════════════════════════════════════════════

def read_excel(path: Path) -> dict:
    """Lê as três abas e retorna dicionário com os dados estruturados."""
    xl = pd.ExcelFile(path)

    # ── Weekly Activities NL ──
    df_w = xl.parse(SHEETS["weekly"], header=None)
    # data rows: índices 9-13 (rows 10-14 no Excel)
    weekly = []
    for i in range(9, 14):
        row = df_w.iloc[i]
        weekly.append({
            "rank":    int(row[1]) if pd.notna(row[1]) else i - 8,
            "name":    str(row[2]).strip(),
            "scLW":    _int(row[3]),
            "scQTD":   _int(row[4]),
            "drLW":    _int(row[5]),
            "drQTD":   _int(row[6]),
            "bdrLW":   _int(row[7]),
            "bdrQTD":  _int(row[8]),
            "totalLW": _int(row[9]),
            "iARR":    _int(row[10]),
            "q1":      _float(row[12]),
            "q2":      _float(row[13]),
        })
    # sort by rank
    weekly.sort(key=lambda x: x["rank"])

    # ── WoW NL ──
    df_wow = xl.parse(SHEETS["wow"], header=None)
    wow = []
    weekly_data_ref = weekly  # referência para buscar scLW por nome

    # Build a map of name -> SC weeks from the WoW sheet
    # The sheet may have multiple rows per rep (Total, Self-Created, DR, BDR).
    # We try to find rows where col[0] or a nearby cell indicates "Self" or "SC".
    # Strategy: collect all numeric rows, group by rep name in col[1].
    # Row order typically: 1=Total, 2=SC, 3=DR, 4=BDR per rep block.
    # We'll try to detect SC rows by looking at a label column.
    sc_weeks_map = {}  # name -> list of 13 values

    # Scan all rows for SC indicator
    for row_idx in range(df_wow.shape[0]):
        row = df_wow.iloc[row_idx]
        # Check if col[0] or col[1] contains "self" or "SC" (case-insensitive)
        label0 = str(row[0]).strip().lower() if pd.notna(row[0]) else ""
        label1 = str(row[1]).strip().lower() if pd.notna(row[1]) else ""
        if "self" in label0 or "self" in label1 or label0 == "sc" or label1 == "sc":
            # Find the rep name from the row above (or look for it in col[1])
            # Try col[1] first as name, then look backward
            rep_name = None
            for look_back in range(1, 6):
                prev_idx = row_idx - look_back
                if prev_idx < 0:
                    break
                prev_row = df_wow.iloc[prev_idx]
                prev_label0 = str(prev_row[0]).strip().lower() if pd.notna(prev_row[0]) else ""
                prev_name_candidate = str(prev_row[1]).strip() if pd.notna(prev_row[1]) else ""
                if prev_name_candidate and prev_label0 not in ("self", "sc", "dr", "bdr", "total"):
                    # Looks like a real name
                    is_number = False
                    try:
                        float(prev_name_candidate)
                        is_number = True
                    except ValueError:
                        pass
                    if not is_number and len(prev_name_candidate) > 2:
                        rep_name = prev_name_candidate
                        break
            if rep_name:
                sc_w = []
                for w in range(3, 16):
                    v = row[w] if w < len(row) else None
                    sc_w.append(_int(v) if pd.notna(v) else None)
                sc_weeks_map[rep_name] = sc_w

    # ── Preserva scWeeks históricos do HTML atual ──
    # Lê o HTML de saída para extrair scWeeks já salvos de semanas anteriores
    existing_sc_weeks = {}  # name -> list of 13 values
    if OUTPUT_HTML.exists():
        import re as _re
        with open(OUTPUT_HTML, "r", encoding="utf-8") as _f:
            _html = _f.read()
        # Extrai cada linha do bloco wow: { name:'...', ..., scWeeks:[...] }
        for _m in _re.finditer(r"name:'([^']+)'.*?scWeeks:\[([^\]]*)\]", _html):
            _name = _m.group(1).strip()
            _sc_raw = _m.group(2).split(",")
            _sc_vals = []
            for _v in _sc_raw:
                _v = _v.strip()
                if _v == "null":
                    _sc_vals.append(None)
                else:
                    try:
                        _sc_vals.append(int(_v))
                    except ValueError:
                        _sc_vals.append(None)
            # pad to 13
            while len(_sc_vals) < 13:
                _sc_vals.append(None)
            existing_sc_weeks[_name] = _sc_vals[:13]

    # Main data rows: total pipeline per rep (rows 3-7, 0-indexed)
    for i in range(3, 8):
        row = df_wow.iloc[i]
        name = str(row[1]).strip()
        qtd  = _int(row[2])
        weeks = []
        for w in range(3, 16):  # W1..W13 = cols 3..15
            v = row[w] if w < len(row) else None
            weeks.append(_int(v) if pd.notna(v) else None)

        # current week index = last non-null week
        cur_idx = 0
        for wi, val in enumerate(weeks):
            if val is not None:
                cur_idx = wi

        # Monta scWeeks: preserva histórico + adiciona semana atual via scLW
        sc_weeks = existing_sc_weeks.get(name, [None] * 13)
        # Encontra scLW desta semana na tabela Weekly Activities NL
        sc_lw = None
        for w_rep in weekly_data_ref:
            if w_rep["name"] == name:
                sc_lw = w_rep["scLW"]
                break
        if sc_lw is not None and cur_idx < 13:
            sc_weeks[cur_idx] = sc_lw

        wow.append({"name": name, "qtd": qtd, "weeks": weeks, "scWeeks": sc_weeks})

    # current week = last non-null week index (0-based)
    # derive from first rep's weeks
    current_week_idx = 0
    for wi, val in enumerate(wow[0]["weeks"]):
        if val is not None:
            current_week_idx = wi

    # ── Ranking NL ──
    df_r = xl.parse(SHEETS["ranking"], header=None)
    ranking = []
    for i in range(7, 12):
        row = df_r.iloc[i]
        if pd.isna(row[1]):
            continue
        ranking.append({
            "name":  str(row[1]).strip(),
            "ytd":   _pct(row[2]),
            "nb":    _int(row[3]),
            "nb30":  _int(row[4]),
            "myd":   _int(row[5]),
            "mix":   _pct(row[6]),
        })

    return {
        "weekly": weekly,
        "wow": wow,
        "ranking": ranking,
        "current_week_idx": current_week_idx,
        "current_week_label": f"W{current_week_idx + 1}",
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def _int(v):
    try:
        return int(float(v)) if pd.notna(v) else 0
    except (TypeError, ValueError):
        return 0


def _float(v):
    try:
        return round(float(v), 1) if pd.notna(v) else 0.0
    except (TypeError, ValueError):
        return 0.0


def _pct(v):
    """
    Converte um valor de percentual do Excel para inteiro percentual (0-100+).
    Lida com strings tipo '45%', decimais tipo 0.45 (= 45%), e valores
    já em formato percentual tipo 45.
    Excel costuma formatar células de % internamente como fração decimal
    (0.09 = 9%), mesmo que a célula mostre "9%".
    """
    if pd.isna(v):
        return 0
    try:
        if isinstance(v, str):
            v = v.strip().replace("%", "").replace(",", ".")
            num = float(v)
            # se veio como string sem '%', assume já em escala percentual
            return int(round(num))
        num = float(v)
        # decimal fracionário (ex: 0.09, 0.45) -> converte para percentual
        if 0 < abs(num) < 1:
            return int(round(num * 100))
        return int(round(num))
    except (TypeError, ValueError):
        return 0


# ══════════════════════════════════════════════
#  GERAÇÃO DO HTML
# ══════════════════════════════════════════════

def weeks_js(weeks: list) -> str:
    parts = []
    for v in weeks:
        parts.append("null" if v is None else str(v))
    return "[" + ",".join(parts) + "]"


def build_state_js(data: dict) -> str:
    weekly_lines = []
    for r in data["weekly"]:
        weekly_lines.append(
            f"    {{ rank:{r['rank']}, name:'{r['name']}', "
            f"scLW:{r['scLW']}, scQTD:{r['scQTD']}, "
            f"drLW:{r['drLW']}, drQTD:{r['drQTD']}, "
            f"bdrLW:{r['bdrLW']}, bdrQTD:{r['bdrQTD']}, "
            f"totalLW:{r['totalLW']}, iARR:{r['iARR']}, "
            f"q1:{r['q1']}, q2:{r['q2']} }},"
        )

    wow_lines = []
    for r in data["wow"]:
        sc = r.get("scWeeks", [None] * 13)
        wow_lines.append(
            f"    {{ name:'{r['name']}', qtd:{r['qtd']}, weeks:{weeks_js(r['weeks'])}, scWeeks:{weeks_js(sc)} }},"
        )

    ranking_lines = []
    for r in data["ranking"]:
        ranking_lines.append(
            f"    {{ name:'{r['name']}', ytd:{r['ytd']}, nb:{r['nb']}, "
            f"nb30:{r['nb30']}, myd:{r['myd']}, mix:{r['mix']} }},"
        )

    state = (
        "const state = {\n"
        "  weekly: [\n" + "\n".join(weekly_lines) + "\n  ],\n"
        "  wow: [\n" + "\n".join(wow_lines) + "\n  ],\n"
        "  ranking: [\n" + "\n".join(ranking_lines) + "\n  ]\n"
        "};"
    )
    weeks_const = "const WEEKS = ['W1','W2','W3','W4','W5','W6','W7','W8','W9','W10','W11','W12','W13'];"
    week_idx_line = f"const currentWeekIdx = {data['current_week_idx']}; // {data['current_week_label']} = index {data['current_week_idx']}"
    return state + "\n\n" + weeks_const + "\n" + week_idx_line


def generate_html(data: dict, template_path: Path, output_path: Path):
    with open(template_path, "r", encoding="utf-8") as f:
        html = f.read()

    # Replace state block (between STATE_START and STATE_END markers)
    new_state = build_state_js(data)

    # Replace between markers
    import re
    html = re.sub(
        r"// ===STATE_START===.*?// ===STATE_END===",
        f"// ===STATE_START===\n{new_state}\n// ===STATE_END===",
        html,
        flags=re.DOTALL,
    )

    # Update week badge
    html = re.sub(
        r'<strong id="current-week-display">W\d+</strong>',
        f'<strong id="current-week-display">{data["current_week_label"]}</strong>',
        html,
    )

    # Update last-updated timestamp in footer
    html = re.sub(
        r'Last updated:.*?(?=\s*<)',
        f'Last updated: {data["updated_at"]}',
        html,
    )

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html)

    log.info(f"✅  HTML regenerado → {output_path.name}  ({data['current_week_label']}, {data['updated_at']})")


# ══════════════════════════════════════════════
#  GIT AUTO-PUSH
# ══════════════════════════════════════════════

def _run_git(args: list, cwd: Path) -> tuple:
    """Roda um comando git e retorna (sucesso, output)."""
    try:
        result = subprocess.run(
            ["git"] + args,
            cwd=str(cwd),
            capture_output=True,
            text=True,
            timeout=60,
        )
        return result.returncode == 0, (result.stdout + result.stderr).strip()
    except FileNotFoundError:
        return False, "Git não encontrado. Verifique se está instalado e no PATH."
    except subprocess.TimeoutExpired:
        return False, "Comando git expirou (timeout)."


def git_push_html(output_path: Path, week_label: str):
    """Faz git add + commit + push do HTML atualizado."""
    repo_dir = output_path.parent

    # Verifica se é um repositório git
    ok, _ = _run_git(["rev-parse", "--is-inside-work-tree"], repo_dir)
    if not ok:
        log.warning("⚠️  Pasta não é um repositório Git. Pulando push automático.")
        return

    # git add
    ok, out = _run_git(["add", output_path.name], repo_dir)
    if not ok:
        log.error(f"❌  git add falhou: {out}")
        return

    # Verifica se há mudanças para commitar
    ok, status = _run_git(["status", "--porcelain", output_path.name], repo_dir)
    if not status.strip():
        log.info("ℹ️   Nenhuma mudança no HTML para enviar ao GitHub.")
        return

    # git commit
    commit_msg = f"Auto-update: {week_label} — {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ok, out = _run_git(["commit", "-m", commit_msg], repo_dir)
    if not ok:
        log.error(f"❌  git commit falhou: {out}")
        return
    log.info(f"📝  Commit criado: \"{commit_msg}\"")

    # git push
    ok, out = _run_git(["push"], repo_dir)
    if not ok:
        log.error(f"❌  git push falhou: {out}")
        log.error("    Verifique sua conexão e se o token de acesso ainda é válido.")
        return

    log.info("🚀  Push enviado ao GitHub com sucesso! O site será atualizado em ~1 minuto.")


# ══════════════════════════════════════════════
#  WATCHER
# ══════════════════════════════════════════════

def file_hash(path: Path) -> str:
    """MD5 do arquivo para detectar mudanças reais de conteúdo."""
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(8192), b""):
            h.update(chunk)
    return h.hexdigest()


class ExcelHandler(FileSystemEventHandler):
    def __init__(self, excel_path: Path, template_path: Path, output_path: Path):
        self.excel_path   = excel_path.resolve()
        self.template_path = template_path
        self.output_path  = output_path
        self._last_hash   = None
        self._last_run    = 0

    def on_modified(self, event):
        if Path(event.src_path).resolve() != self.excel_path:
            return
        # debounce: Excel salva em múltiplos eventos; aguarda 2s
        now = time.time()
        if now - self._last_run < 2:
            return
        self._last_run = now
        time.sleep(1.0)  # aguarda Excel terminar de escrever
        self._try_update()

    def _try_update(self):
        try:
            current_hash = file_hash(self.excel_path)
            if current_hash == self._last_hash:
                return  # conteúdo idêntico, ignora
            self._last_hash = current_hash

            log.info(f"🔄  Alteração detectada em {self.excel_path.name} — lendo dados...")
            data = read_excel(self.excel_path)
            generate_html(data, self.template_path, self.output_path)

            if GIT_AUTO_PUSH:
                git_push_html(self.output_path, data["current_week_label"])

        except PermissionError:
            log.warning("⚠️  Arquivo em uso (Excel aberto). Tentando novamente em 3s...")
            time.sleep(3)
            self._try_update()
        except Exception as e:
            log.error(f"❌  Erro ao processar: {e}", exc_info=True)


def ensure_template(html_path: Path, template_path: Path):
    """
    Na primeira execução, converte o HTML atual em template
    inserindo marcadores STATE_START / STATE_END.
    """
    if template_path.exists():
        return

    log.info("\U0001f4c4  Criando template a partir do HTML atual...")
    with open(html_path, "r", encoding="utf-8") as f:
        html = f.read()

    import re
    # Matches: const state = { ... }; <anything> const currentWeekIdx = ...;
    match = re.search(
        r"const state = \{.*?\};.*?const currentWeekIdx = [^\n]+",
        html,
        re.DOTALL,
    )
    if not match:
        raise RuntimeError(
            "Nao foi possivel localizar o bloco 'const state' no HTML. "
            "Verifique se o arquivo uipath_pipeline_tracker.html esta correto."
        )

    full_block = match.group(0)
    marker_block = "// ===STATE_START===\n" + full_block + "\n// ===STATE_END==="
    html_template = html[:match.start()] + marker_block + html[match.end():]

    if "Last updated:" not in html_template:
        html_template = html_template.replace(
            "Data updated weekly",
            "Data updated weekly &nbsp;\u00b7&nbsp; Last updated: \u2014",
        )

    with open(template_path, "w", encoding="utf-8") as f:
        f.write(html_template)

    log.info(f"\u2705  Template salvo \u2192 {template_path.name}")


# ══════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════

def main():
    log.info("=" * 60)
    log.info("  UiPath LATAM Pipeline Tracker — Auto-Updater")
    log.info("=" * 60)
    log.info(f"  Excel monitorado : {EXCEL_FILE}")
    log.info(f"  HTML de saída    : {OUTPUT_HTML}")
    log.info(f"  Template         : {TEMPLATE_HTML}")
    log.info("  Pressione Ctrl+C para parar.")
    log.info("=" * 60)

    if not EXCEL_FILE.exists():
        log.error(f"❌  Arquivo Excel não encontrado: {EXCEL_FILE}")
        log.error("    Ajuste o caminho EXCEL_FILE no topo do script.")
        sys.exit(1)

    if not OUTPUT_HTML.exists():
        log.error(f"❌  HTML não encontrado: {OUTPUT_HTML}")
        log.error("    Coloque o uipath_pipeline_tracker.html na mesma pasta.")
        sys.exit(1)

    # Cria template na primeira vez
    ensure_template(OUTPUT_HTML, TEMPLATE_HTML)

    # Processa uma vez imediatamente ao iniciar
    handler = ExcelHandler(EXCEL_FILE, TEMPLATE_HTML, OUTPUT_HTML)
    handler._try_update()

    # Inicia monitoramento
    observer = Observer()
    observer.schedule(handler, str(EXCEL_FILE.parent), recursive=False)
    observer.start()
    log.info(f"👁️   Monitorando alterações em: {EXCEL_FILE.parent}")

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        log.info("🛑  Encerrando monitoramento...")
        observer.stop()

    observer.join()
    log.info("👋  Encerrado.")


if __name__ == "__main__":
    main()

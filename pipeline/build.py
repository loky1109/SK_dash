# -*- coding: utf-8 -*-
"""
Пайплайн телефонии: raw CSV (продукция макроса) -> Parquet-звезда на Hugging Face.

Режимы (переменная окружения MODE):
  hf    (по умолчанию) raw-файлы читаются из датасета Hugging Face,
        готовые Parquet туда же публикуются.
  local сырые CSV берутся из папки RAW_DIR, Parquet кладутся в OUT_DIR
        (для проверки на своём компьютере без Hugging Face).

Нужные переменные окружения:
  MODE          = hf | local            (по умолчанию hf)
  HF_DATASET    = "аккаунт/имя-датасета" (hf-режим)
  HF_TOKEN      = токен Hugging Face     (hf-режим, секрет)
  RAW_DIR       = папка с incoming_*.csv и accepted_*.csv (local-режим)
  OUT_DIR       = куда писать parquet   (local-режим, по умолчанию ./out)
  DICT_PATH     = локальный dictionaries.csv (опционально; без него словарь
                  качается с RAW-адреса репозитория, см. DICT_URL ниже)

Логика обработки (зеркалит макрос и договорённости):
  1. Читаются все incoming_YYYY-MM-DD.csv и accepted_YYYY-MM-DD.csv.
  2. Дедупликация: для каждой пары (project_id, session_id) остаётся строка
     с самым поздним call_start; строки без сессии дедуплицируются по call_id.
  3. Слияние: принятые присоединяются к поступившим по call_id
     (принятые — вложенное множество поступивших).
  4. Из dictionaries.csv материализуются измерения (dim_*), плюс dim_date.
  5. Результат — набор Parquet-файлов (звёздная схема) в data/ датасета.
"""

import glob
import io
import os
import re
import sys
import urllib.request

import duckdb

# ---------------------------------------------------------------------------
# Настройки
# ---------------------------------------------------------------------------

DICT_URL_DEFAULT = ""  # заполнить после создания репозитория:
                       # https://raw.githubusercontent.com/АККАУНТ/РЕПО/main/dictionaries.csv

RAW_NAME_RE = re.compile(r"^(incoming|accepted)_(\d{4}-\d{2}-\d{2})\.csv$")

INCOMING_COLUMNS = {
    "call_id": "VARCHAR", "session_id": "VARCHAR", "project_id": "INTEGER",
    "session_flag_id": "INTEGER", "call_start": "TIMESTAMP", "result_id": "INTEGER",
    "talk_sec": "INTEGER", "queue_sec": "INTEGER", "transfer_id": "INTEGER",
}
ACCEPTED_COLUMNS = {
    "call_id": "VARCHAR", "session_id": "VARCHAR", "project_id": "INTEGER",
    "session_flag_id": "INTEGER", "call_start": "TIMESTAMP", "operator_id": "INTEGER",
    "talk_sec": "INTEGER", "queue_sec": "INTEGER", "transfer_id": "INTEGER",
    "acw_sec": "INTEGER", "district_id": "INTEGER", "line_id": "INTEGER",
    "utp_code": "INTEGER", "is_lp": "INTEGER",
}

CANON_TAGS = {  # как в макросе: ед.число/мн.число/синонимы -> канонический тег
    "project": "projects", "result": "results", "session_flag": "session_flags",
    "transfer": "transfers", "line": "lines", "district": "districts",
    "operator": "operators", "operator_login": "operators",
}

DIM_SPECS = {  # тег -> (имя измерения, список атрибутов из extra)
    "projects": ("dim_project", []),
    "session_flags": ("dim_session_flag", []),
    "results": ("dim_result", []),
    "transfers": ("dim_transfer", []),
    "lines": ("dim_line", []),
    "districts": ("dim_district", ["okrug"]),
    "operators": ("dim_operator", ["full_name"]),
}


# ---------------------------------------------------------------------------
# Служебные функции
# ---------------------------------------------------------------------------

def log(msg):
    print(f"[пайплайн] {msg}", flush=True)


def fail(msg):
    print(f"[ОШИБКА] {msg}", file=sys.stderr)
    sys.exit(1)


def parse_dictionaries(body):
    """dict;id;name;extra -> {тег: [(id, name, extra), ...]} — правила как в макросе."""
    out = {}
    for raw_line in body.split("\n"):
        ln = raw_line.strip().lstrip("\ufeff")
        if not ln or ln.startswith("#"):
            continue
        f = next(iter(__import__("csv").reader([ln], delimiter=";")), [])
        if len(f) < 3 or f[0].strip().lower() == "dict":
            continue
        fid = f[1].strip()
        if not fid.isdigit():
            continue
        tag = CANON_TAGS.get(f[0].strip().lower(), f[0].strip().lower())
        name = f[2].strip()
        extra = f[3].strip() if len(f) > 3 else ""
        if not name:
            continue
        out.setdefault(tag, []).append((int(fid), name, extra))
    return out


def load_dictionaries():
    path = os.environ.get("DICT_PATH")
    if path and os.path.exists(path):
        log(f"словарь из локального файла: {path}")
        with open(path, encoding="utf-8-sig") as fh:
            return parse_dictionaries(fh.read())
    url = os.environ.get("DICT_URL", DICT_URL_DEFAULT)
    if not url:
        fail("Не задан ни DICT_PATH, ни DICT_URL — словарь не получен.")
    log(f"словарь скачивается: {url}")
    with urllib.request.urlopen(url, timeout=30) as resp:
        return parse_dictionaries(resp.read().decode("utf-8-sig"))


def list_raw_files():
    """-> [(kind, date, путь_или_None, имя_в_репо), ...]"""
    mode = os.environ.get("MODE", "hf")
    found = []
    if mode == "local":
        for path in sorted(glob.glob(os.path.join(os.environ["RAW_DIR"], "*.csv"))):
            m = RAW_NAME_RE.match(os.path.basename(path))
            if m:
                found.append((m.group(1), m.group(2), path, None))
    else:
        from huggingface_hub import HfApi
        api = HfApi(token=os.environ.get("HF_TOKEN"))
        for name in api.list_repo_files(os.environ["HF_DATASET"], repo_type="dataset"):
            m = RAW_NAME_RE.match(name[len("raw/"):] if name.startswith("raw/") else name)
            if m:
                found.append((m.group(1), m.group(2), None, name))
    return sorted(found)


# ---------------------------------------------------------------------------
# Основной проход
# ---------------------------------------------------------------------------

def main():
    mode = os.environ.get("MODE", "hf")
    log(f"режим: {mode}")
    dicts = load_dictionaries()
    log("теги словаря: " + ", ".join(f"{k}={len(v)}" for k, v in sorted(dicts.items())))

    raw = list_raw_files()
    incoming = [r for r in raw if r[0] == "incoming"]
    accepted = [r for r in raw if r[0] == "accepted"]
    log(f"raw-файлов: поступившие={len(incoming)}, принятые={len(accepted)}")
    if not incoming:
        fail("Не найдено ни одного incoming_YYYY-MM-DD.csv — нечего обрабатывать.")

    con = duckdb.connect(":memory:")

    def fetch(kind_rows, columns):
        """Скачать/собрать файлы и слить в одну таблицу DuckDB."""
        tables = []
        for kind, date, path, repo_name in kind_rows:
            if mode == "local":
                src = path
            else:
                from huggingface_hub import hf_hub_download
                src = hf_hub_download(os.environ["HF_DATASET"], repo_name,
                                      repo_type="dataset", token=os.environ.get("HF_TOKEN"))
            tname = f"t_{kind}_{date.replace('-', '_')}"
            cols = ", ".join(f'"{c}"::{t} AS "{c}"' for c, t in columns.items())
            con.execute(f"""
                CREATE TABLE {tname} AS
                SELECT {cols}
                FROM read_csv('{src}', header=true, delim=';',
                              timestampformat='%Y-%m-%d %H:%M:%S',
                              encoding='UTF-8', null_padding=true,
                              strict_mode=false)
            """)
            tables.append(tname)
        union_sql = "\nUNION ALL\n".join(f"SELECT * FROM {t}" for t in tables)
        return union_sql

    # --- чтение и дедупликация -------------------------------------------
    dedup_sql = """
        SELECT * EXCLUDE(rn) FROM (
            SELECT *, row_number() OVER (
                PARTITION BY project_id,
                             coalesce(nullif(session_id, ''), 'CALL:' || call_id::VARCHAR)
                ORDER BY call_start DESC, call_id DESC
            ) AS rn
            FROM ({union_sql})
        ) WHERE rn = 1
    """

    log("чтение поступивших...")
    con.execute("CREATE TABLE incoming_dedup AS " +
                dedup_sql.format(union_sql=fetch(incoming, INCOMING_COLUMNS)))
    n_inc = con.execute("SELECT count(*) FROM incoming_dedup").fetchone()[0]
    log(f"поступившие: строк после дедупликации: {n_inc}")

    con.execute("CREATE TABLE accepted_dedup AS " +
                dedup_sql.format(union_sql=fetch(accepted, ACCEPTED_COLUMNS)))
    n_acc = con.execute("SELECT count(*) FROM accepted_dedup").fetchone()[0]
    log(f"принятые: строк после дедупликации: {n_acc}")

    # --- слияние по call_id ----------------------------------------------
    log("слияние по call_id...")
    con.execute("""
        CREATE TABLE fact_calls AS
        SELECT i.call_id, i.session_id, i.project_id, i.session_flag_id,
               i.call_start, i.call_start::DATE AS date_id,
               i.result_id, i.talk_sec, i.queue_sec, i.transfer_id,
               a.operator_id, a.acw_sec, a.district_id, a.line_id,
               a.utp_code, coalesce(a.is_lp, 0) AS is_lp
        FROM incoming_dedup i
        LEFT JOIN accepted_dedup a USING (call_id)
    """)
    joined = con.execute(
        "SELECT count(*), count(operator_id) FROM fact_calls").fetchone()
    log(f"факт-таблица: строк={joined[0]}, из них принятых={joined[1]}")

    # --- измерения ----------------------------------------------------------
    for tag, (dim_name, extras) in DIM_SPECS.items():
        rows = dicts.get(tag, [])
        attrs = ["name"] + extras
        con.execute(f"CREATE TABLE {dim_name}(id INTEGER PRIMARY KEY, "
                    + ", ".join(f"{a} VARCHAR" for a in attrs) + ")")
        for fid, name, extra in rows:
            vals = [fid, name] + ([extra] if extras else [])
            placeholders = ", ".join("?" for _ in vals)
            con.execute(f"INSERT INTO {dim_name} VALUES ({placeholders})", vals)
        log(f"{dim_name}: {len(rows)} строк")

    log("dim_date...")
    con.execute("""
        CREATE TABLE dim_date AS
        WITH bounds AS (SELECT min(date_id) AS d0, max(date_id) AS d1 FROM fact_calls)
        SELECT CAST(day AS DATE) AS date_id,
               year(day) AS year, month(day) AS month, quarter(day) AS quarter,
               day(day) AS day, weekofyear(day) AS week,
               strftime(day, '%Y-%m') AS year_month
        FROM bounds, generate_series(d0, d1, INTERVAL 1 DAY) AS g(day)
    """)

    # --- контроль качества: ссылки в фактах без измерений -------------------
    checks = [("project_id", "dim_project"), ("session_flag_id", "dim_session_flag"),
              ("result_id", "dim_result"), ("transfer_id", "dim_transfer"),
              ("operator_id", "dim_operator"), ("district_id", "dim_district"),
              ("line_id", "dim_line")]
    for col, dim in checks:
        miss = con.execute(f"""
            SELECT count(*) FROM fact_calls f
            LEFT JOIN {dim} d ON d.id = f.{col}
            WHERE f.{col} <> 0 AND d.id IS NULL
        """).fetchone()[0]
        if miss:
            log(f"ВНИМАНИЕ: {col} — {miss} строк со ссылками, которых нет в {dim}")

    # --- выгрузка -----------------------------------------------------------
    out_dir = os.environ.get("OUT_DIR", "out") if mode == "local" else "out"
    os.makedirs(out_dir, exist_ok=True)
    tables = ["fact_calls", "dim_date"] + [spec[0] for spec in DIM_SPECS.values()]
    for t in tables:
        target = os.path.join(out_dir, f"{t}.parquet")
        con.execute(f"COPY (SELECT * FROM {t}) TO '{target}' (FORMAT PARQUET)")
        log(f"записан {t}.parquet ({os.path.getsize(target) // 1024} КБ)")

    if mode == "hf":
        from huggingface_hub import HfApi
        api = HfApi(token=os.environ.get("HF_TOKEN"))
        for t in tables:
            api.upload_file(path_or_fileobj=os.path.join(out_dir, f"{t}.parquet"),
                            path_in_repo=f"data/{t}.parquet",
                            repo_id=os.environ["HF_DATASET"], repo_type="dataset",
                            commit_message=f"Обновление {t} (пайплайн)")
        log("Parquet опубликованы на Hugging Face в папке data/")
    else:
        log(f"Готово. Parquet в папке {os.path.abspath(out_dir)}")

    log("успешно завершено.")


if __name__ == "__main__":
    main()

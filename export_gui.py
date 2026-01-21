# -*- coding: utf-8 -*-
"""
Ameise-ähnlicher MSSQL Exporter (Multi-Compose, k*-Keys, Hops/Paths, Presets, SQL/XLSX/CSV Export)
- Multi-Preset Composer: verbindet beliebig viele Presets ohne ROW_NUMBER (Row-number ist verboten).
- Joins werden über:
  1) direktes gemeinsames Hub-Key (k*)
  2) indirect paths (hops) aus common_keys.json (paths)
  3) bridge table (Tabelle enthält hub_key + src_key)
  hergestellt.
  Falls nicht möglich -> Fehlermeldung (kein ROW_NUMBER fallback).

- SQL-Presets: optional nice column names via sqlglot result.json (output_name); Tooltip zeigt Expression.
- Exportformate: CSV, XLSX, SQL (Query), SQL (INSERT script).

Env/.env:
  MSSQL_DRIVER, MSSQL_SERVER, MSSQL_DATABASE, MSSQL_USER, MSSQL_PASSWORD, MSSQL_TRUSTED
  COMMON_KEYS_INDEX (default: common_keys.json)  -> tables/keys
  COMMON_PATHS_INDEX (default: common_keys.json) -> paths
  KEY_FREQ_EXCLUDE_THRESHOLD (default: 300)
  SQL_ANALYSIS_JSON (default: result.json)
"""
import os
import sys
import json
import csv
import re
import math
import traceback
from dataclasses import dataclass, asdict
from typing import Dict, List, Optional, Tuple, Any
from collections import defaultdict, deque
import pyodbc
from openpyxl import Workbook

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QSplitter, QTreeWidget, QTreeWidgetItem,
    QVBoxLayout, QHBoxLayout, QFormLayout, QGroupBox, QLineEdit, QPushButton,
    QCheckBox, QFileDialog, QLabel, QComboBox, QListWidget, QListWidgetItem,
    QTableWidget, QTableWidgetItem, QMessageBox, QSpinBox, QHeaderView, QStatusBar,
    QAbstractItemView
)

# Optional .env loading
try:
    from dotenv import load_dotenv  # type: ignore
    from pathlib import Path as _Path
    load_dotenv(_Path(__file__).with_name(".env"))
except Exception:
    pass

IDENT_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")

def is_ident(s: str) -> bool:
    return bool(IDENT_RE.match((s or "").strip()))

def env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None:
        return default
    return raw.strip().lower() in ("1", "true", "yes", "y", "on")

def safe_file_part(s: str) -> str:
    s = (s or "").strip()
    s = re.sub(r"[^A-Za-z0-9._-]+", "_", s)
    return s[:160] if len(s) > 160 else s

def parse_schema_table(st: str) -> Tuple[str, str]:
    st = (st or "").strip()
    if "." not in st:
        return "dbo", st
    a, b = st.split(".", 1)
    return a.strip(), b.strip()

def strip_go_batches(sql: str) -> str:
    lines = []
    for ln in (sql or "").splitlines():
        if ln.strip().upper() == "GO":
            continue
        lines.append(ln)
    return "\n".join(lines)

def strip_trailing_order_by(sql: str) -> str:
    s = (sql or "").strip().rstrip(";")
    return re.sub(r"(?is)\border\s+by\b[\s\S]*$", "", s).strip()

def load_json_if_exists(path: str) -> dict:
    if not path or not os.path.exists(path):
        return {}
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        return json.load(f)

def load_profiles() -> List[dict]:
    path = os.path.join(os.path.dirname(__file__), "profiles.json")
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f).get("profiles", [])
    return []

def load_sql_file(rel_path: str) -> str:
    p = os.path.join(os.path.dirname(__file__), rel_path)
    with open(p, "r", encoding="utf-8", errors="ignore") as f:
        return f.read()

# --- sqlglot analysis index (result.json) ---
def load_sql_analysis_index(path: str) -> Dict[str, List[dict]]:
    if not path or not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            payload = json.load(f)
    except Exception:
        return {}

    idx: Dict[str, List[dict]] = {}
    for fi in (payload.get("files") or []):
        rel = fi.get("relative_path") or fi.get("path") or ""
        base = os.path.basename(rel).strip()
        if not base:
            continue

        cols = []
        for st in (fi.get("statements") or []):
            for sel in (st.get("selects") or []):
                c = sel.get("columns") or []
                if c:
                    cols = c
                    break
            if cols:
                break

        if cols:
            idx[base.lower()] = cols
    return idx

def sql_columns_from_analysis(index: Dict[str, List[dict]], sql_file_rel: str) -> List[dict]:
    bn = os.path.basename(sql_file_rel or "").strip().lower()
    if not bn:
        return []
    return index.get(bn, [])

# ---------- Data models ----------
@dataclass
class ExportField:
    db_field: str
    out_field: str
    header: str

@dataclass
class JoinRow:
    join_type: str
    table: str
    alias: str
    left_alias: str
    left_col: str
    right_col: str

@dataclass
class ExportTemplate:
    out_path: str = ""
    include_header: bool = True
    delimiter: str = ";"
    encoding: str = "utf-8"
    quotechar: str = '"'
    escapechar: str = '"'
    where_clause: str = ""
    batch_size: int = 5000

    output_format: str = "csv"   # csv | xlsx | sql_query | sql_insert
    sql_insert_table: str = "dbo.ExportData"

    fields: List[ExportField] = None

    # single builder state
    base_table: str = ""
    joins: List[JoinRow] = None

    # compose
    mode: str = "single"  # single | compose
    compose_ids: List[str] = None
    compose_plan: dict = None

    def to_json(self) -> dict:
        return {
            "out_path": self.out_path,
            "include_header": self.include_header,
            "delimiter": self.delimiter,
            "encoding": self.encoding,
            "quotechar": self.quotechar,
            "escapechar": self.escapechar,
            "where_clause": self.where_clause,
            "batch_size": self.batch_size,
            "output_format": self.output_format,
            "sql_insert_table": self.sql_insert_table,
            "fields": [asdict(f) for f in (self.fields or [])],
            "base_table": self.base_table,
            "joins": [asdict(j) for j in (self.joins or [])],
            "mode": self.mode,
            "compose_ids": self.compose_ids or [],
            "compose_plan": self.compose_plan or {},
        }

    @staticmethod
    def from_json(d: dict) -> "ExportTemplate":
        tpl = ExportTemplate()
        tpl.out_path = d.get("out_path", "")
        tpl.include_header = bool(d.get("include_header", True))
        tpl.delimiter = d.get("delimiter", ";")
        tpl.encoding = d.get("encoding", "utf-8")
        tpl.quotechar = d.get("quotechar", '"')
        tpl.escapechar = d.get("escapechar", '"')
        tpl.where_clause = d.get("where_clause", "")
        tpl.batch_size = int(d.get("batch_size", 5000))
        tpl.output_format = d.get("output_format", "csv")
        tpl.sql_insert_table = d.get("sql_insert_table", "dbo.ExportData")
        tpl.fields = [ExportField(**x) for x in d.get("fields", [])]
        tpl.base_table = d.get("base_table", "")
        tpl.joins = [JoinRow(**x) for x in d.get("joins", [])]
        tpl.mode = d.get("mode", "single")
        tpl.compose_ids = d.get("compose_ids", []) or []
        tpl.compose_plan = d.get("compose_plan", {}) or {}
        return tpl

# ---------- Export worker ----------
class ExportWorker(QThread):
    progress = Signal(str)
    finished_ok = Signal(str)
    failed = Signal(str)

    def __init__(self, conn_str: str, sql: str, tpl: ExportTemplate):
        super().__init__()
        self.conn_str = conn_str
        self.sql = sql
        self.tpl = tpl

    def run(self):
        try:
            self._export()
        except Exception as e:
            self.failed.emit(str(e))

    def _export(self):
        tpl = self.tpl
        if not tpl.out_path:
            raise ValueError("Keine Ausgabedatei gesetzt.")
        if not tpl.fields:
            raise ValueError("Keine Felder ausgewählt.")

        fmt = tpl.output_format or "csv"

        # SQL query only -> write and exit
        if fmt == "sql_query":
            os.makedirs(os.path.dirname(tpl.out_path) or ".", exist_ok=True)
            with open(tpl.out_path, "w", encoding="utf-8", newline="") as f:
                f.write("-- Generated by Ameise-ähnlicher Exporter\n\n")
                f.write((self.sql or "").strip().rstrip(";") + ";\n")
            self.finished_ok.emit(f"Export done: {tpl.out_path}")
            return

        # Data export requires DB execution
        self.progress.emit("Connecting...")
        conn = pyodbc.connect(self.conn_str, autocommit=True)
        try:
            cur = conn.cursor()
            cur.arraysize = max(100, int(tpl.batch_size))
            cur.execute("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;")

            self.progress.emit("Querying...")
            cur.execute(self.sql)

            os.makedirs(os.path.dirname(tpl.out_path) or ".", exist_ok=True)

            if fmt == "xlsx":
                wb = Workbook(write_only=True)
                ws = wb.create_sheet("Export")
                if tpl.include_header:
                    ws.append([fld.header or fld.out_field for fld in tpl.fields])

                total = 0
                while True:
                    rows = cur.fetchmany(cur.arraysize)
                    if not rows:
                        break
                    for r in rows:
                        ws.append([v if v is not None else "" for v in r])
                    total += len(rows)
                    if total % (cur.arraysize * 5) == 0:
                        self.progress.emit(f"Exported {total} rows...")
                wb.save(tpl.out_path)
                self.finished_ok.emit(f"Export done: {tpl.out_path}")
                return

            if fmt == "sql_insert":
                def sql_ident(name: str) -> str:
                    name = (name or "").strip()
                    return "[" + name.replace("]", "]]") + "]"

                def sql_literal(v) -> str:
                    if v is None:
                        return "NULL"
                    if isinstance(v, bool):
                        return "1" if v else "0"
                    if isinstance(v, int):
                        return str(v)
                    if isinstance(v, float):
                        return repr(v)
                    try:
                        import datetime
                        if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
                            return "N'" + str(v).replace("'", "''") + "'"
                    except Exception:
                        pass
                    if isinstance(v, (bytes, bytearray)):
                        return "0x" + bytes(v).hex()
                    s = str(v)
                    return "N'" + s.replace("'", "''") + "'"

                table_name = tpl.sql_insert_table.strip() or "dbo.ExportData"
                cols_out = [fld.out_field or f"col{ix+1}" for ix, fld in enumerate(tpl.fields)]
                cols_out = [safe_file_part(c) or f"col{ix+1}" for ix, c in enumerate(cols_out)]

                with open(tpl.out_path, "w", encoding="utf-8", newline="") as f:
                    f.write("-- Generated by Ameise-ähnlicher Exporter\n")
                    f.write(f"-- Target table: {table_name}\n\n")

                    f.write(f"IF OBJECT_ID(N'{table_name}', 'U') IS NULL\nBEGIN\n")
                    f.write(f"  CREATE TABLE {table_name} (\n")
                    for i, c in enumerate(cols_out):
                        comma = "," if i < len(cols_out) - 1 else ""
                        f.write(f"    {sql_ident(c)} NVARCHAR(MAX) NULL{comma}\n")
                    f.write("  );\nEND\nGO\n\n")

                    f.write("SET NOCOUNT ON;\nBEGIN TRAN;\n\n")
                    insert_head = f"INSERT INTO {table_name} (" + ", ".join(sql_ident(c) for c in cols_out) + ") VALUES "

                    total = 0
                    batch_go_every = 1000
                    while True:
                        rows = cur.fetchmany(cur.arraysize)
                        if not rows:
                            break
                        for r in rows:
                            vals = ", ".join(sql_literal(v) for v in r)
                            f.write(insert_head + "(" + vals + ");\n")
                            total += 1
                            if total % batch_go_every == 0:
                                f.write("GO\n")
                                self.progress.emit(f"Wrote {total} INSERTs...")
                    f.write("\nCOMMIT;\nGO\n")
                self.finished_ok.emit(f"Export done: {tpl.out_path}")
                return

            # CSV default
            with open(tpl.out_path, "w", newline="", encoding=tpl.encoding) as f:
                writer = csv.writer(
                    f,
                    delimiter=tpl.delimiter,
                    quotechar=tpl.quotechar,
                    escapechar=tpl.escapechar,
                    quoting=csv.QUOTE_MINIMAL,
                )
                if tpl.include_header:
                    writer.writerow([fld.header or fld.out_field for fld in tpl.fields])

                total = 0
                while True:
                    rows = cur.fetchmany(cur.arraysize)
                    if not rows:
                        break
                    for r in rows:
                        writer.writerow([v if v is not None else "" for v in r])
                    total += len(rows)
                    if total % (cur.arraysize * 5) == 0:
                        self.progress.emit(f"Exported {total} rows...")
            self.finished_ok.emit(f"Export done: {tpl.out_path}")
        finally:
            conn.close()

# ---------- Main window ----------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Ameise-ähnlicher MSSQL Exporter (Multi-Compose, k*-Keys, Hops, CSV/XLSX/SQL)")

        self.profiles: List[dict] = load_profiles()
        self.profile_by_id: Dict[str, dict] = {p.get("id"): p for p in self.profiles if p.get("id")}
        self.profile_by_item: Dict[int, dict] = {}

        self.conn: Optional[pyodbc.Connection] = None
        self.conn_str: str = ""

        # DB meta
        self.tables: List[str] = []
        self.table_set: set[str] = set()
        self.table_cols: Dict[str, List[str]] = {}
        self.col_to_tables: Dict[str, List[str]] = {}

        # Common keys/paths index (JSON)
        keys_path = os.getenv("COMMON_KEYS_INDEX", "common_keys.json")
        paths_path = os.getenv("COMMON_PATHS_INDEX", keys_path)  # default reuse
        keys_path = os.path.join(os.path.dirname(__file__), keys_path)
        paths_path = os.path.join(os.path.dirname(__file__), paths_path)

        self.common_keys = load_json_if_exists(keys_path)
        self.paths_index = load_json_if_exists(paths_path)

        # Build fast indices for paths/edges (case-insensitive lookup + BFS fallback)
        self.paths_by_pair: Dict[Tuple[str, str], dict] = {}
        self.table_orig_by_lower: Dict[str, str] = {}
        self.graph_adj: Dict[str, List[Tuple[str, List[str]]]] = defaultdict(list)
        self._path_cache: Dict[Tuple[str, str], Optional[dict]] = {}
        self._init_paths_and_graph()

        self.ck_meta = (self.common_keys.get("metadata") or {})
        self.ck_tables_index = (self.common_keys.get("tables") or {})
        self.ck_key_prefix = (self.ck_meta.get("key_prefix") or "k").lower()
        self.ck_match_types = bool(self.ck_meta.get("match_types", False))

        # Build key->tables + freq
        self.ck_key_to_tables: Dict[str, set] = defaultdict(set)
        for tname, tinfo in (self.ck_tables_index or {}).items():
            keys = (tinfo or {}).get("keys", {}) or {}
            for k in keys.keys():
                if k and is_ident(k):
                    self.ck_key_to_tables[k.lower()].add(tname)
        self.ck_key_freq: Dict[str, int] = {k: len(v) for k, v in self.ck_key_to_tables.items()}

        self.ck_freq_exclude_threshold = int(os.getenv("KEY_FREQ_EXCLUDE_THRESHOLD", "300"))
        self.ck_excluded: set[str] = set()
        self.build_excluded_keys()

        # SQL analysis
        analysis_path = os.getenv("SQL_ANALYSIS_JSON", "result.json")
        analysis_path = os.path.join(os.path.dirname(__file__), analysis_path)
        self.sql_analysis_index: Dict[str, List[dict]] = load_sql_analysis_index(analysis_path)

        # State
        self.state_store: Dict[str, dict] = {}
        self.current_state_key: Optional[str] = None

        self.compose_active: bool = False
        self.compose_plan: dict = {}
        self.single_sql_text: Optional[str] = None

        self._build_ui()
        self._prefill_from_env()
        self._set_enabled(False)

    # ---- key logic ----
    def build_excluded_keys(self):
        # exclude keys used in too many tables
        for k_lower, f in (self.ck_key_freq or {}).items():
            if f >= self.ck_freq_exclude_threshold:
                self.ck_excluded.add(k_lower)

        # hard excludes as HUB keys (still allowed for hops!)
        self.ck_excluded |= {
            "kbenutzer", "kuser", "kplattform", "kshop", "ksprache", "kfile", "kmandant", "khersteller", "kwarengruppe",
        }

        # never exclude core business join keys
        for core in ("kartikel", "kkunde", "kauftrag", "krechnung", "klieferant"):
            self.ck_excluded.discard(core)


    def _init_paths_and_graph(self) -> None:
        """Build fast lookup structures from the loaded common_keys.json (or paths JSON)."""
        try:
            # Keep original table spelling for SQL rendering
            edges = (self.paths_index.get("edges") or []) if isinstance(self.paths_index, dict) else []
            for e in edges:
                a = (e.get("from") or "").strip()
                b = (e.get("to") or "").strip()
                keys = e.get("keys") or []
                if not a or not b:
                    continue
                al = a.lower()
                bl = b.lower()
                self.table_orig_by_lower.setdefault(al, a)
                self.table_orig_by_lower.setdefault(bl, b)

                # undirected adjacency: join can go either way on same key
                self.graph_adj[al].append((bl, keys))
                self.graph_adj[bl].append((al, keys))

            paths = (self.paths_index.get("paths") or []) if isinstance(self.paths_index, dict) else []
            for p in paths:
                a = (p.get("from") or "").strip()
                b = (p.get("to") or "").strip()
                if not a or not b:
                    continue
                al = a.lower()
                bl = b.lower()
                self.table_orig_by_lower.setdefault(al, a)
                self.table_orig_by_lower.setdefault(bl, b)

                k = (al, bl)
                cur = self.paths_by_pair.get(k)
                if cur is None or int(p.get("hop_count", 999999)) < int(cur.get("hop_count", 999999)):
                    self.paths_by_pair[k] = p
        except Exception:
            # Don't break UI if the JSON is missing pieces
            pass

    def _reverse_path(self, p: dict) -> dict:
        hops = p.get("hops") or []
        rev_hops = []
        for h in reversed(hops):
            rev_hops.append({
                "from": h.get("to"),
                "to": h.get("from"),
                "keys": h.get("keys") or []
            })

        out = dict(p)
        out["from"], out["to"] = p.get("to"), p.get("from")
        out["tables"] = list(reversed(p.get("tables") or []))
        out["hops"] = rev_hops
        return out

    def _hop_ok(self, p: dict) -> bool:
        for hop in (p.get("hops") or []):
            hop_keys = hop.get("keys") or []
            if not any(self.key_allowed_for_hop(k) for k in hop_keys):
                return False
        return True

    def _bfs_path(self, from_table: str, to_table: str) -> Optional[dict]:
        """Fallback: compute a shortest hop path via edges graph."""
        if not from_table or not to_table:
            return None

        start = from_table.lower()
        goal = to_table.lower()

        if start == goal:
            return {
                "from": from_table,
                "to": to_table,
                "direct": True,
                "hop_count": 0,
                "tables": [from_table],
                "hops": [],
                "chain": from_table.split(".")[-1]
            }

        q = deque([start])
        prev: Dict[str, Tuple[str, List[str]]] = {}
        seen = {start}

        while q:
            cur = q.popleft()
            for nxt, keys in self.graph_adj.get(cur, []):
                if nxt in seen:
                    continue
                seen.add(nxt)
                prev[nxt] = (cur, keys)
                if nxt == goal:
                    q.clear()
                    break
                q.append(nxt)

        if goal not in prev:
            return None

        # reconstruct nodes
        nodes = [goal]
        while nodes[-1] != start:
            nodes.append(prev[nodes[-1]][0])
        nodes.reverse()

        # build hops
        hops = []
        tables = []
        for i in range(len(nodes)):
            tables.append(self.table_orig_by_lower.get(nodes[i], nodes[i]))
        for i in range(len(nodes) - 1):
            a = nodes[i]
            b = nodes[i + 1]
            keys = prev[b][1]
            hops.append({
                "from": self.table_orig_by_lower.get(a, a),
                "to": self.table_orig_by_lower.get(b, b),
                "keys": keys or []
            })

        chain = "=".join(t.split(".")[-1] for t in tables)
        return {
            "from": self.table_orig_by_lower.get(start, from_table),
            "to": self.table_orig_by_lower.get(goal, to_table),
            "direct": False,
            "hop_count": len(hops),
            "tables": tables,
            "hops": hops,
            "chain": chain
        }
    def key_allowed(self, key: str) -> bool:
        k = (key or "").strip()
        kl = k.lower()
        if not kl.startswith(self.ck_key_prefix):
            return False
        if not is_ident(k):
            return False
        if kl in self.ck_excluded:
            return False
        return True

    def key_allowed_for_hop(self, key: str) -> bool:
        # hops should allow generic keys too (kShop/kSprache/kPlattform),
        # only enforce prefix + identifier
        k = (key or "").strip()
        kl = k.lower()
        if not kl.startswith(self.ck_key_prefix):
            return False
        return is_ident(k)

    def key_score(self, key: str) -> int:
        k = (key or "").strip()
        kl = k.lower()
        if not self.key_allowed(k):
            return -1

        base = 1600
        if kl in ("kartikel", "kauftrag", "krechnung", "kkunde", "klieferant", "khersteller", "kwarengruppe"):
            base = 2600

        freq = int(self.ck_key_freq.get(kl, 999999))
        idf = 1.0 / (1.0 + math.log10(1 + max(1, freq)))  # (0..1]
        return int(base * (0.6 + idf))

    # ---- paths / hops ----
    def source_root_table(self, src: dict) -> Optional[str]:
        if not src:
            return None
        pid = src.get("pid") or ""
        if pid.startswith("table::"):
            return pid.split("table::", 1)[1]
        return src.get("base_table")

    def find_indirect_path(self, from_table: str, to_table: str) -> Optional[dict]:
        if not from_table or not to_table:
            return None

        ft = from_table.lower()
        tt = to_table.lower()
        cache_key = (ft, tt)
        if cache_key in self._path_cache:
            return self._path_cache[cache_key]

        # 1) Fast lookup in precomputed paths
        p = self.paths_by_pair.get((ft, tt))
        if p and self._hop_ok(p):
            self._path_cache[cache_key] = p
            return p

        # 2) Try reverse direction and flip
        pr = self.paths_by_pair.get((tt, ft))
        if pr and self._hop_ok(pr):
            out = self._reverse_path(pr)
            self._path_cache[cache_key] = out
            return out

        # 3) Fallback: BFS over edges graph
        out = self._bfs_path(from_table, to_table)
        if out and self._hop_ok(out):
            self._path_cache[cache_key] = out
            return out

        self._path_cache[cache_key] = None
        return None


    def build_indirect_joins_sql(self, indirect: dict) -> Tuple[str, str]:
        hops = indirect.get("hops") or []
        if not hops:
            return "", "b"
        join_sql = ""
        prev_alias = "b"
        alias_idx = 1
        for hop in hops:
            to_tbl = hop.get("to")
            keys = hop.get("keys") or []

            # choose best hop key: prefer rarer keys (more specific)
            cand_keys = [k for k in keys if self.key_allowed_for_hop(k)]
            if not cand_keys:
                continue

            def hop_freq(k: str) -> int:
                return int(self.ck_key_freq.get(k.lower(), 999999))

            key = sorted(cand_keys, key=hop_freq)[0]
            if not to_tbl or "." not in to_tbl:
                continue

            sch, tab = to_tbl.split(".", 1)
            this_alias = f"p{alias_idx}"
            alias_idx += 1

            join_sql += (
                f" LEFT JOIN [{sch}].[{tab}] AS {this_alias}"
                f" ON {prev_alias}.[{key}] = {this_alias}.[{key}]"
            )
            prev_alias = this_alias
        return join_sql, prev_alias

    # ---- UI building ----
    def _build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)

        splitter = QSplitter(Qt.Horizontal)
        layout.addWidget(splitter, 1)

        self.tree = QTreeWidget()
        self.tree.setHeaderLabel("Daten exportieren")
        self.tree.itemSelectionChanged.connect(self.on_tree_select)
        splitter.addWidget(self.tree)

        right = QWidget()
        splitter.addWidget(right)
        splitter.setStretchFactor(1, 3)
        rlayout = QVBoxLayout(right)

        conn_box = QGroupBox("MSSQL Verbindung")
        rlayout.addWidget(conn_box)
        cform = QFormLayout(conn_box)

        self.cmb_driver = QComboBox()
        drvs = pyodbc.drivers()
        self.cmb_driver.addItems(drvs)
        if "ODBC Driver 17 for SQL Server" in drvs:
            self.cmb_driver.setCurrentText("ODBC Driver 17 for SQL Server")

        self.in_server = QLineEdit("")
        self.in_db = QLineEdit("")
        self.in_user = QLineEdit("")
        self.in_pwd = QLineEdit("")
        self.in_pwd.setEchoMode(QLineEdit.Password)
        self.chk_trusted = QCheckBox("Trusted_Connection (Windows)")
        self.chk_trusted.setChecked(env_bool("MSSQL_TRUSTED", False))

        self.btn_connect = QPushButton("Verbinden")
        self.btn_connect.clicked.connect(self.on_connect)

        cform.addRow("Driver", self.cmb_driver)
        cform.addRow("Server", self.in_server)
        cform.addRow("Database", self.in_db)
        cform.addRow("User", self.in_user)
        cform.addRow("Password", self.in_pwd)
        cform.addRow("", self.chk_trusted)
        cform.addRow("", self.btn_connect)

        exp_box = QGroupBox("Exportdatei / Einstellungen")
        rlayout.addWidget(exp_box)
        eform = QFormLayout(exp_box)

        self.out_path = QLineEdit("")
        self.btn_browse = QPushButton("…")
        self.btn_browse.clicked.connect(self.on_browse)
        out_row = QHBoxLayout()
        out_row.addWidget(self.out_path, 1)
        out_row.addWidget(self.btn_browse)
        out_wrap = QWidget()
        out_wrap.setLayout(out_row)

        self.cmb_format = QComboBox()
        self.cmb_format.addItem("CSV (*.csv)", "csv")
        self.cmb_format.addItem("Excel (*.xlsx)", "xlsx")
        self.cmb_format.addItem("SQL (Query) (*.sql)", "sql_query")
        self.cmb_format.addItem("SQL (INSERT) (*.sql)", "sql_insert")
        self.cmb_format.currentIndexChanged.connect(self._on_format_changed)

        self.in_sql_table = QLineEdit("dbo.ExportData")
        self.in_sql_table.setPlaceholderText("z.B. dbo.ExportData")

        self.chk_header = QCheckBox("Kopfzeile erstellen")
        self.chk_header.setChecked(True)

        self.cmb_delim = QComboBox()
        self.cmb_delim.addItems([";", ",", "\t", "|"])
        self.cmb_delim.setCurrentText(";")

        self.cmb_encoding = QComboBox()
        self.cmb_encoding.addItems(["utf-8", "cp1252", "latin-1"])
        self.cmb_encoding.setCurrentText("utf-8")

        self.cmb_quote = QComboBox()
        self.cmb_quote.addItems(['"', "'"])
        self.cmb_quote.setCurrentText('"')

        self.cmb_escape = QComboBox()
        self.cmb_escape.addItems(['"', "\\"])
        self.cmb_escape.setCurrentText('"')

        self.in_where = QLineEdit("")
        self.in_where.setPlaceholderText("Optional: SQL WHERE (z.B. b.kArtikel > 0)")

        self.spin_batch = QSpinBox()
        self.spin_batch.setRange(100, 50000)
        self.spin_batch.setValue(5000)

        eform.addRow("Datei", out_wrap)
        eform.addRow("Format", self.cmb_format)
        eform.addRow("SQL Ziel-Tabelle", self.in_sql_table)
        eform.addRow("", self.chk_header)
        eform.addRow("Trennzeichen", self.cmb_delim)
        eform.addRow("Kodierung", self.cmb_encoding)
        eform.addRow("Quote", self.cmb_quote)
        eform.addRow("Escape", self.cmb_escape)
        eform.addRow("Filter (WHERE)", self.in_where)
        eform.addRow("Batch size", self.spin_batch)

        comp_box = QGroupBox("Preset Composer (unendlich viele Presets) – ohne ROW_NUMBER")
        rlayout.addWidget(comp_box)
        cvl = QVBoxLayout(comp_box)

        rowc = QHBoxLayout()
        self.cmb_comp_add = QComboBox()
        self.btn_comp_add = QPushButton("Add")
        self.btn_comp_remove = QPushButton("Remove")
        self.btn_comp_up = QPushButton("Up")
        self.btn_comp_down = QPushButton("Down")
        self.btn_comp_load = QPushButton("Auto-Join Felder laden")

        self.btn_comp_add.clicked.connect(self.compose_add)
        self.btn_comp_remove.clicked.connect(self.compose_remove)
        self.btn_comp_up.clicked.connect(self.compose_up)
        self.btn_comp_down.clicked.connect(self.compose_down)
        self.btn_comp_load.clicked.connect(self.compose_build)

        rowc.addWidget(QLabel("Preset"))
        rowc.addWidget(self.cmb_comp_add, 1)
        rowc.addWidget(self.btn_comp_add)
        rowc.addWidget(self.btn_comp_remove)
        rowc.addWidget(self.btn_comp_up)
        rowc.addWidget(self.btn_comp_down)
        rowc.addWidget(self.btn_comp_load)
        cvl.addLayout(rowc)

        self.lst_comp = QListWidget()
        self.lst_comp.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        cvl.addWidget(self.lst_comp, 1)

        self.lbl_comp_info = QLabel("Join: (noch nicht gebaut)")
        self.lbl_comp_info.setWordWrap(True)
        cvl.addWidget(self.lbl_comp_info)

        builder_box = QGroupBox("Query Builder (Single Preset)")
        rlayout.addWidget(builder_box)
        bvl = QVBoxLayout(builder_box)

        rowb = QHBoxLayout()
        self.cmb_base = QComboBox()
        self.btn_fields = QPushButton("Felder laden (Builder)")
        self.btn_fields.clicked.connect(lambda: self.load_fields_from_builder(clear_selected=True))
        rowb.addWidget(QLabel("Base"))
        rowb.addWidget(self.cmb_base, 1)
        rowb.addWidget(self.btn_fields)
        bvl.addLayout(rowb)

        self.tbl_joins = QTableWidget(0, 6)
        self.tbl_joins.setHorizontalHeaderLabels(["Type", "Tabelle", "Alias", "LeftAlias", "LeftCol", "RightCol"])
        self.tbl_joins.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.tbl_joins.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_joins.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        bvl.addWidget(self.tbl_joins, 1)

        rowj = QHBoxLayout()
        self.btn_add_join = QPushButton("Join hinzufügen")
        self.btn_del_join = QPushButton("Join löschen")
        self.btn_add_join.clicked.connect(self.add_join_row)
        self.btn_del_join.clicked.connect(self.del_join_rows)
        rowj.addWidget(self.btn_add_join)
        rowj.addWidget(self.btn_del_join)
        rowj.addStretch(1)
        bvl.addLayout(rowj)

        map_box = QGroupBox("Feldzuordnung")
        rlayout.addWidget(map_box, 2)
        mvl = QVBoxLayout(map_box)

        ml = QHBoxLayout()
        lcol = QVBoxLayout()
        mcol = QVBoxLayout()
        rcol = QVBoxLayout()

        self.lst_available = QListWidget()
        self.lst_available.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        lcol.addWidget(QLabel("Verfügbare Felder"))
        lcol.addWidget(self.lst_available, 1)

        self.tbl_selected = QTableWidget(0, 3)
        self.tbl_selected.setHorizontalHeaderLabels(["Datenfeld", "Spalte in Exportdatei", "Name der Kopfzeile"])
        self.tbl_selected.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tbl_selected.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.tbl_selected.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tbl_selected.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.tbl_selected.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        rcol.addWidget(QLabel("Diese Felder werden exportiert"))
        rcol.addWidget(self.tbl_selected, 1)

        self.btn_add = QPushButton(">")
        self.btn_add_all = QPushButton(">>")
        self.btn_remove = QPushButton("<")
        self.btn_remove_all = QPushButton("<<")
        self.btn_up = QPushButton("Nach oben")
        self.btn_down = QPushButton("Nach unten")

        self.btn_add.clicked.connect(self.add_selected_fields)
        self.btn_add_all.clicked.connect(self.add_all_fields)
        self.btn_remove.clicked.connect(self.remove_selected_fields)
        self.btn_remove_all.clicked.connect(self.remove_all_fields)
        self.btn_up.clicked.connect(self.move_up)
        self.btn_down.clicked.connect(self.move_down)

        for b in (self.btn_add, self.btn_add_all, self.btn_remove, self.btn_remove_all, self.btn_up, self.btn_down):
            b.setMinimumWidth(110)

        mcol.addStretch(1)
        mcol.addWidget(self.btn_add)
        mcol.addWidget(self.btn_add_all)
        mcol.addWidget(self.btn_remove)
        mcol.addWidget(self.btn_remove_all)
        mcol.addSpacing(10)
        mcol.addWidget(self.btn_up)
        mcol.addWidget(self.btn_down)
        mcol.addStretch(1)

        ml.addLayout(lcol, 2)
        ml.addLayout(mcol, 0)
        ml.addLayout(rcol, 3)
        mvl.addLayout(ml)

        bottom = QHBoxLayout()
        self.btn_load_tpl = QPushButton("Vorlage laden")
        self.btn_save_tpl = QPushButton("Vorlage speichern")
        self.btn_export = QPushButton("Export starten")

        self.btn_load_tpl.clicked.connect(self.load_template)
        self.btn_save_tpl.clicked.connect(self.save_template)
        self.btn_export.clicked.connect(self.start_export)

        bottom.addWidget(self.btn_load_tpl)
        bottom.addWidget(self.btn_save_tpl)
        bottom.addStretch(1)
        bottom.addWidget(self.btn_export)
        rlayout.addLayout(bottom)

        self.status = QStatusBar()
        self.setStatusBar(self.status)
        self._on_format_changed()

    def _on_format_changed(self):
        fmt = self.cmb_format.currentData() or "csv"
        is_csv = fmt == "csv"
        is_sql_insert = fmt == "sql_insert"

        self.cmb_delim.setEnabled(is_csv)
        self.cmb_quote.setEnabled(is_csv)
        self.cmb_escape.setEnabled(is_csv)
        self.in_sql_table.setEnabled(is_sql_insert)

    def _prefill_from_env(self):
        if os.getenv("MSSQL_DRIVER"):
            self.cmb_driver.setCurrentText(os.getenv("MSSQL_DRIVER", ""))
        self.in_server.setText(os.getenv("MSSQL_SERVER", ""))
        self.in_db.setText(os.getenv("MSSQL_DATABASE", ""))
        self.in_user.setText(os.getenv("MSSQL_USER", ""))
        self.in_pwd.setText(os.getenv("MSSQL_PASSWORD", ""))

    def _set_enabled(self, enabled: bool):
        for w in [
            self.cmb_comp_add, self.btn_comp_add, self.btn_comp_remove, self.btn_comp_up, self.btn_comp_down, self.btn_comp_load,
            self.lst_comp, self.lst_available, self.tbl_selected,
            self.btn_add, self.btn_add_all, self.btn_remove, self.btn_remove_all, self.btn_up, self.btn_down,
            self.out_path, self.btn_browse, self.cmb_format, self.in_sql_table,
            self.chk_header, self.cmb_delim, self.cmb_encoding, self.cmb_quote, self.cmb_escape, self.in_where, self.spin_batch,
            self.cmb_base, self.btn_fields, self.tbl_joins, self.btn_add_join, self.btn_del_join,
            self.btn_load_tpl, self.btn_save_tpl, self.btn_export
        ]:
            w.setEnabled(enabled)

    # ---- Connect / metadata ----
    def build_conn_str(self) -> str:
        driver = (self.cmb_driver.currentText() or "").strip()
        server = self.in_server.text().strip()
        db = self.in_db.text().strip()
        user = self.in_user.text().strip()
        pwd = self.in_pwd.text()

        if not driver:
            raise ValueError("ODBC Driver fehlt.")
        if not server or not db:
            raise ValueError("Server und Database sind Pflicht.")

        parts = [
            f"DRIVER={{{driver}}}",
            f"SERVER={server}",
            f"DATABASE={db}",
            "Encrypt=yes",
            "TrustServerCertificate=yes",
        ]
        if user:
            parts += [f"UID={user}", f"PWD={pwd}"]
        elif self.chk_trusted.isChecked():
            parts.append("Trusted_Connection=yes")
        else:
            raise ValueError("Entweder User/Password oder Trusted_Connection aktivieren.")
        return ";".join(parts)

    def on_connect(self):
        try:
            self.conn_str = self.build_conn_str()
            self.conn = pyodbc.connect(self.conn_str, autocommit=True)
            self.load_db_metadata()
            self.build_tree()
            self.fill_compose_dropdown()
            self._set_enabled(True)

            paths_n = len((self.paths_index.get("paths") or [])) if isinstance(self.paths_index, dict) else 0
            self.status.showMessage(f"Connected. paths={paths_n}", 8000)
        except Exception as e:
            self.conn = None
            QMessageBox.critical(self, "Connect failed", str(e))

    def load_db_metadata(self):
        if not self.conn:
            return
        cur = self.conn.cursor()
        rows = cur.execute("""
            SELECT s.name AS schema_name, t.name AS table_name
            FROM sys.tables t
            JOIN sys.schemas s ON s.schema_id = t.schema_id
            WHERE t.is_ms_shipped = 0
            ORDER BY s.name, t.name;
        """).fetchall()

        self.tables = [f"{r.schema_name}.{r.table_name}" for r in rows]
        self.table_set = set(self.tables)

        rows2 = cur.execute("""
            SELECT s.name AS schema_name, t.name AS table_name, c.name AS col_name, c.column_id
            FROM sys.tables t
            JOIN sys.schemas s ON s.schema_id=t.schema_id
            JOIN sys.columns c ON c.object_id=t.object_id
            WHERE t.is_ms_shipped=0
            ORDER BY s.name, t.name, c.column_id;
        """).fetchall()

        self.table_cols.clear()
        self.col_to_tables.clear()
        for r in rows2:
            st = f"{r.schema_name}.{r.table_name}"
            self.table_cols.setdefault(st, []).append(r.col_name)
            self.col_to_tables.setdefault(r.col_name.lower(), []).append(st)

        self.cmb_base.clear()
        for st in self.tables:
            self.cmb_base.addItem(st)

    # ---- Tree / presets ----
    def build_tree(self):
        self.tree.clear()
        self.profile_by_item.clear()

        groups: Dict[str, QTreeWidgetItem] = {}
        for p in self.profiles:
            gid = p.get("group", "Sonstiges")
            if gid not in groups:
                groups[gid] = QTreeWidgetItem([gid])
                self.tree.addTopLevelItem(groups[gid])
            it = QTreeWidgetItem([p.get("name", p.get("id", "(ohne name)"))])
            groups[gid].addChild(it)
            self.profile_by_item[id(it)] = p

        all_node = QTreeWidgetItem(["Alle Tabellen"])
        self.tree.addTopLevelItem(all_node)
        for st in self.tables:
            it = QTreeWidgetItem([st])
            all_node.addChild(it)
            self.profile_by_item[id(it)] = {
                "id": f"table::{st}",
                "group": "Alle Tabellen",
                "name": st,
                "force_base": st,
                "default_joins": [],
                "default_filename": f"{safe_file_part(st)}.csv"
            }
        self.tree.expandToDepth(1)

    def fill_compose_dropdown(self):
        self.cmb_comp_add.clear()
        for p in self.profiles:
            pid = p.get("id")
            if not pid:
                continue
            label = f"{p.get('group','')} / {p.get('name',pid)}"
            self.cmb_comp_add.addItem(label, pid)
        for st in self.tables:
            self.cmb_comp_add.addItem(f"Alle Tabellen / {st}", f"table::{st}")

    def on_tree_select(self):
        items = self.tree.selectedItems()
        if not items:
            return
        item = items[0]
        p = self.profile_by_item.get(id(item))
        if not p:
            return
        if not self.conn:
            QMessageBox.warning(self, "Nicht verbunden", "Bitte zuerst verbinden.")
            return

        if self.current_state_key:
            self.state_store[self.current_state_key] = self.snapshot_state()

        pid = p.get("id", "")
        self.current_state_key = pid
        self.compose_active = False
        self.compose_plan = {}
        self.single_sql_text = None
        self.lbl_comp_info.setText("Join: (noch nicht gebaut)")

        if pid and pid in self.state_store:
            self.restore_state(self.state_store[pid])
            self.status.showMessage("Zustand wiederhergestellt.", 4000)
            return

        try:
            self.apply_single_profile(p)
        except Exception as e:
            QMessageBox.critical(self, "Preset Fehler", str(e))

    # ---- SQL metadata for sql_file presets ----
    def describe_query_columns(self, sql_text: str) -> List[str]:
        if not self.conn:
            return []
        sql_clean = strip_trailing_order_by(strip_go_batches(sql_text))
        try:
            cur = self.conn.cursor()
            rows = cur.execute("""
                SELECT [name]
                FROM sys.dm_exec_describe_first_result_set(?, NULL, 0)
                WHERE error_number IS NULL
                ORDER BY column_ordinal;
            """, (sql_clean,)).fetchall()
            cols = [r[0] for r in rows if r and r[0]]
            if cols:
                return cols
        except Exception:
            pass

        cur = self.conn.cursor()
        cur.execute(f"SELECT TOP 0 * FROM ({sql_clean}) AS q;")
        return [d[0] for d in cur.description]

    # ---- preset apply (single) ----
    def apply_single_profile(self, p: dict):
        # reset composer list (doesn't delete your saved compose state; only UI)
        self.lst_comp.clear()

        if p.get("sql_file"):
            sql_text = load_sql_file(p["sql_file"])
            sql_text = strip_trailing_order_by(strip_go_batches(sql_text))

            meta_cols = sql_columns_from_analysis(self.sql_analysis_index, p["sql_file"])
            if meta_cols:
                # show output_name list, store q.<output_name> in userrole
                self.lst_available.clear()
                for c in meta_cols:
                    out_name = (c.get("output_name") or "").strip()
                    if not out_name or "]" in out_name:
                        continue
                    it = QListWidgetItem(out_name)
                    it.setToolTip((c.get("expression") or "").strip())
                    it.setData(Qt.UserRole, f"q.{out_name}")
                    self.lst_available.addItem(it)
            else:
                cols = self.describe_query_columns(sql_text)
                self.lst_available.clear()
                for c in cols:
                    if not c or "]" in c:
                        continue
                    it = QListWidgetItem(c)
                    it.setData(Qt.UserRole, f"q.{c}")
                    self.lst_available.addItem(it)

            self.tbl_selected.setRowCount(0)
            self.tbl_joins.setRowCount(0)

            if not self.out_path.text().strip():
                self.out_path.setText(os.path.join(".", "exports", p.get("default_filename", "export.csv")))

            self.single_sql_text = sql_text
            self.status.showMessage(f"SQL-Preset aktiv: {p.get('name')}", 5000)
            return

        # builder/table preset
        base = p.get("force_base") or p.get("base_table")
        if not base and p.get("base_candidates"):
            base = self.find_table_by_candidates(p.get("base_candidates", []))
        if not base:
            # table:: case
            if (p.get("id") or "").startswith("table::"):
                base = p["id"].split("table::", 1)[1]
            else:
                raise ValueError("Keine passende Base-Tabelle gefunden.")

        self.cmb_base.setCurrentText(base)

        self.tbl_joins.setRowCount(0)
        for j in p.get("default_joins", []):
            jt = (j.get("type", "LEFT") or "LEFT").upper()
            join_table = self.find_table_by_candidates(j.get("table_candidates", []))
            if not join_table:
                continue
            alias = (j.get("alias", "j") or "j").strip()
            left_alias = (j.get("left_alias", "b") or "b").strip()
            left_col = self.find_col_in_table(base, j.get("left_col_candidates", []))
            right_col = self.find_col_in_table(join_table, j.get("right_col_candidates", []))
            if not left_col or not right_col or not is_ident(alias) or not is_ident(left_alias):
                continue
            r = self.tbl_joins.rowCount()
            self.tbl_joins.insertRow(r)
            self.tbl_joins.setItem(r, 0, QTableWidgetItem(jt))
            self.tbl_joins.setItem(r, 1, QTableWidgetItem(join_table))
            self.tbl_joins.setItem(r, 2, QTableWidgetItem(alias))
            self.tbl_joins.setItem(r, 3, QTableWidgetItem(left_alias))
            self.tbl_joins.setItem(r, 4, QTableWidgetItem(left_col))
            self.tbl_joins.setItem(r, 5, QTableWidgetItem(right_col))

        if not self.out_path.text().strip():
            self.out_path.setText(os.path.join(".", "exports", p.get("default_filename", "export.csv")))

        self.load_fields_from_builder(clear_selected=True)
        self.status.showMessage(f"Preset aktiv: {p.get('name')}", 5000)

    def find_table_by_candidates(self, candidates: List[str]) -> Optional[str]:
        cand = [c.lower() for c in (candidates or []) if c]
        if not cand:
            return None
        best, best_score = None, -1
        for st in self.tables:
            schema, t = st.split(".", 1)
            tl = t.lower()
            sl = schema.lower()
            for c in cand:
                score = -1
                if tl == c:
                    score = 1000
                elif tl.startswith(c):
                    score = 800
                elif c in tl:
                    score = 500
                else:
                    continue
                if sl == "dbo":
                    score += 10
                if score > best_score:
                    best_score = score
                    best = st
        return best

    def find_col_in_table(self, st: str, col_candidates: List[str]) -> str:
        cols = self.table_cols.get(st, [])
        cmap = {c.lower(): c for c in cols}
        for cc in (col_candidates or []):
            if cc and cc.lower() in cmap:
                return cmap[cc.lower()]
        return ""

    # ---- builder from UI ----
    def build_from_sql_ui(self) -> str:
        base_st = self.cmb_base.currentText().strip()
        if not base_st or base_st not in self.table_set:
            raise ValueError("Base-Tabelle ungültig.")

        bs, bt = parse_schema_table(base_st)
        sql = f"FROM [{bs}].[{bt}] AS b"

        for r in range(self.tbl_joins.rowCount()):
            jtype = (self.tbl_joins.item(r, 0).text() if self.tbl_joins.item(r, 0) else "LEFT").strip().upper()
            tbl = (self.tbl_joins.item(r, 1).text() if self.tbl_joins.item(r, 1) else "").strip()
            alias = (self.tbl_joins.item(r, 2).text() if self.tbl_joins.item(r, 2) else "").strip()
            lali = (self.tbl_joins.item(r, 3).text() if self.tbl_joins.item(r, 3) else "b").strip()
            lcol = (self.tbl_joins.item(r, 4).text() if self.tbl_joins.item(r, 4) else "").strip()
            rcol = (self.tbl_joins.item(r, 5).text() if self.tbl_joins.item(r, 5) else "").strip()

            if not tbl:
                continue
            if tbl not in self.table_set:
                raise ValueError(f"Join-Tabelle nicht gefunden: {tbl}")
            if jtype not in ("LEFT", "INNER"):
                raise ValueError("Join type nur LEFT oder INNER.")
            if not (is_ident(alias) and is_ident(lali) and is_ident(lcol) and is_ident(rcol)):
                raise ValueError("JOIN-Aliase/Spalten müssen einfache Namen sein (z.B. kArtikel).")

            js, jt = parse_schema_table(tbl)
            sql += f" {jtype} JOIN [{js}].[{jt}] AS {alias} ON {lali}.[{lcol}] = {alias}.[{rcol}]"
        return sql

    def load_fields_from_builder(self, clear_selected: bool = True):
        base_st = self.cmb_base.currentText().strip()
        if not base_st:
            return
        sources = [("b", base_st)]
        for r in range(self.tbl_joins.rowCount()):
            tbl = (self.tbl_joins.item(r, 1).text() if self.tbl_joins.item(r, 1) else "").strip()
            alias = (self.tbl_joins.item(r, 2).text() if self.tbl_joins.item(r, 2) else "").strip()
            if tbl and alias and tbl in self.table_set and is_ident(alias):
                sources.append((alias, tbl))

        self.lst_available.clear()
        for alias, st in sources:
            for c in self.table_cols.get(st, []):
                if "]" in c:
                    continue
                it = QListWidgetItem(f"{alias}.{c}")
                it.setData(Qt.UserRole, f"{alias}.{c}")
                self.lst_available.addItem(it)

        if clear_selected:
            self.tbl_selected.setRowCount(0)

    def add_join_row(self):
        r = self.tbl_joins.rowCount()
        self.tbl_joins.insertRow(r)
        self.tbl_joins.setItem(r, 0, QTableWidgetItem("LEFT"))
        self.tbl_joins.setItem(r, 1, QTableWidgetItem("dbo."))
        self.tbl_joins.setItem(r, 2, QTableWidgetItem(f"j{r+1}"))
        self.tbl_joins.setItem(r, 3, QTableWidgetItem("b"))
        self.tbl_joins.setItem(r, 4, QTableWidgetItem(""))
        self.tbl_joins.setItem(r, 5, QTableWidgetItem(""))

    def del_join_rows(self):
        rows = sorted({idx.row() for idx in self.tbl_joins.selectionModel().selectedRows()}, reverse=True)
        for r in rows:
            self.tbl_joins.removeRow(r)

    # ---- Composer list UI ----
    def compose_add(self):
        pid = self.cmb_comp_add.currentData()
        if not pid:
            return
        for i in range(self.lst_comp.count()):
            if self.lst_comp.item(i).data(Qt.UserRole) == pid:
                return
        it = QListWidgetItem(self.cmb_comp_add.currentText())
        it.setData(Qt.UserRole, pid)
        self.lst_comp.addItem(it)

    def compose_remove(self):
        rows = sorted({idx.row() for idx in self.lst_comp.selectionModel().selectedRows()}, reverse=True)
        for r in rows:
            self.lst_comp.takeItem(r)

    def compose_up(self):
        row = self.lst_comp.currentRow()
        if row <= 0:
            return
        it = self.lst_comp.takeItem(row)
        self.lst_comp.insertItem(row - 1, it)
        self.lst_comp.setCurrentRow(row - 1)

    def compose_down(self):
        row = self.lst_comp.currentRow()
        if row < 0 or row >= self.lst_comp.count() - 1:
            return
        it = self.lst_comp.takeItem(row)
        self.lst_comp.insertItem(row + 1, it)
        self.lst_comp.setCurrentRow(row + 1)

    # ---- resolve sources for compose ----
    def resolve_source(self, pid: str) -> dict:
        # pseudo table source
        if pid.startswith("table::"):
            st = pid.split("table::", 1)[1]
            if st not in self.table_set:
                raise ValueError(f"Tabelle nicht gefunden: {st}")

            fields = [f"b.{c}" for c in self.table_cols.get(st, []) if "]" not in c]

            # prefer keys from common_keys index
            keys_dict = (self.ck_tables_index.get(st, {}) or {}).get("keys", {}) or {}
            keys = [k for k in keys_dict.keys() if self.key_allowed(k)]
            if not keys:
                keys = [c for c in self.table_cols.get(st, []) if self.key_allowed(c)]
            keys.sort(key=lambda x: self.key_score(x), reverse=True)

            bs, bt = parse_schema_table(st)
            from_sql = f"FROM [{bs}].[{bt}] AS b"
            col_exprs = {c.lower(): f"b.[{c}]" for c in self.table_cols.get(st, [])}

            return {
                "pid": pid,
                "name": st,
                "kind": "builder",
                "base_table": st,
                "from_sql": from_sql,
                "fields": fields,
                "cols": [c.split(".", 1)[1] for c in fields],
                "keys": keys,
                "col_exprs": col_exprs,
            }

        p = self.profile_by_id.get(pid)
        if not p:
            raise ValueError(f"Preset nicht gefunden: {pid}")

        if p.get("sql_file"):
            sql_text = load_sql_file(p["sql_file"])
            sql_text = strip_trailing_order_by(strip_go_batches(sql_text))

            meta_cols = sql_columns_from_analysis(self.sql_analysis_index, p["sql_file"])
            cols = [c.get("output_name") for c in meta_cols if c.get("output_name")] if meta_cols else self.describe_query_columns(sql_text)
            cols = [c for c in cols if c]

            keys = [c for c in cols if self.key_allowed(c)]
            keys.sort(key=lambda x: self.key_score(x), reverse=True)
            col_actual = {c.lower(): c for c in cols}

            return {
                "pid": pid,
                "name": p.get("name", pid),
                "kind": "sql",
                "sql": sql_text,
                "cols": cols,
                "keys": keys,
                "col_actual": col_actual,
            }

        # builder preset
        base = p.get("force_base") or self.find_table_by_candidates(p.get("base_candidates", []))
        if not base:
            raise ValueError(f"{p.get('name', pid)}: keine Base gefunden")

        sources = [("b", base)]
        joins = []
        for j in p.get("default_joins", []):
            jt = (j.get("type", "LEFT") or "LEFT").upper()
            join_table = self.find_table_by_candidates(j.get("table_candidates", []))
            if not join_table:
                continue
            alias = (j.get("alias", "j") or "j").strip()
            left_alias = (j.get("left_alias", "b") or "b").strip()
            left_col = self.find_col_in_table(base, j.get("left_col_candidates", []))
            right_col = self.find_col_in_table(join_table, j.get("right_col_candidates", []))
            if not left_col or not right_col or not is_ident(alias) or not is_ident(left_alias):
                continue
            joins.append((jt, join_table, alias, left_alias, left_col, right_col))
            sources.append((alias, join_table))

        bs, bt = parse_schema_table(base)
        from_sql = f"FROM [{bs}].[{bt}] AS b"
        for jt, join_table, alias, left_alias, left_col, right_col in joins:
            js, jt2 = parse_schema_table(join_table)
            from_sql += f" {jt} JOIN [{js}].[{jt2}] AS {alias} ON {left_alias}.[{left_col}] = {alias}.[{right_col}]"

        fields = []
        col_exprs: Dict[str, str] = {}
        keys_set = set()

        for alias, st in sources:
            for c in self.table_cols.get(st, []):
                if "]" in c:
                    continue
                fields.append(f"{alias}.{c}")
                if c.lower() not in col_exprs:
                    col_exprs[c.lower()] = f"{alias}.[{c}]"
                if self.key_allowed(c):
                    keys_set.add(c)

        # prefer b for expressions where possible
        for c in self.table_cols.get(base, []):
            if c and c.lower() in col_exprs:
                col_exprs[c.lower()] = f"b.[{c}]"

        keys = sorted(keys_set, key=lambda x: self.key_score(x), reverse=True)

        return {
            "pid": pid,
            "name": p.get("name", pid),
            "kind": "builder",
            "base_table": base,
            "from_sql": from_sql,
            "fields": fields,
            "cols": [f.split(".", 1)[1] for f in fields if "." in f],
            "keys": keys,
            "col_exprs": col_exprs,
        }

    # ---- bridge selection ----
    def pick_bridge(self, hub_lower: str, src: dict) -> Optional[dict]:
        if not hub_lower:
            return None
        hub_tables = set(self.ck_key_to_tables.get(hub_lower, set())) or set(self.col_to_tables.get(hub_lower, []))
        if not hub_tables:
            return None

        src_keys = [k for k in (src.get("keys") or []) if self.key_allowed(k) and k.lower() != hub_lower]
        src_keys.sort(key=lambda x: self.key_score(x), reverse=True)

        def bridge_score(st: str) -> int:
            s, t = st.split(".", 1)
            sc = 0
            if s.lower() == "dbo":
                sc += 50
            tl = t.lower()
            if "artikel" in tl:
                sc += 80
            if "kunde" in tl:
                sc += 60
            if "rechnung" in tl:
                sc += 40
            sc += min(30, len(self.table_cols.get(st, [])) // 10)
            return sc

        for sk in src_keys[:30]:
            sk_lower = sk.lower()
            sk_tables = set(self.ck_key_to_tables.get(sk_lower, set())) or set(self.col_to_tables.get(sk_lower, []))
            inter = hub_tables.intersection(sk_tables)
            if not inter:
                continue
            best = sorted(list(inter), key=bridge_score, reverse=True)[0]
            return {"bridge_table": best, "src_key": sk, "hub_key": hub_lower}
        return None

    # ---- Compose build (NO ROW_NUMBER) ----
    def compose_build(self):
        if not self.conn:
            QMessageBox.warning(self, "Nicht verbunden", "Bitte zuerst verbinden.")
            return

        pids = [self.lst_comp.item(i).data(Qt.UserRole) for i in range(self.lst_comp.count())]
        pids = [p for p in pids if p]
        if len(pids) < 2:
            QMessageBox.warning(self, "Composer", "Bitte mindestens 2 Presets hinzufügen.")
            return

        if self.current_state_key:
            self.state_store[self.current_state_key] = self.snapshot_state()

        comp_key = "compose::" + "+".join(pids)
        self.current_state_key = comp_key

        if comp_key in self.state_store:
            self.restore_state(self.state_store[comp_key])
            self.status.showMessage("Composer-Zustand wiederhergestellt.", 4000)
            return

        try:
            sources_raw = [self.resolve_source(pid) for pid in pids]
        except Exception as e:
            QMessageBox.critical(self, "Composer", str(e))
            return

        # Find best anchor + hub_key that can connect all sources WITHOUT ROW_NUMBER
        best: Optional[Tuple[int, str, str, dict]] = None
        best_rank: Optional[Tuple[int, int]] = None  # (total_hops_cost, -hub_score)

        for anchor_idx, anchor_src in enumerate(sources_raw, start=1):
            anchor_table = self.source_root_table(anchor_src)
            if not anchor_table:
                continue

            hub_candidates = [k for k in (anchor_src.get("keys") or []) if self.key_allowed(k)]
            hub_candidates.sort(key=lambda x: self.key_score(x), reverse=True)

            for hub_key in hub_candidates[:25]:
                hub_lower = hub_key.lower()
                total_cost = 0
                plan_map = {}
                ok = True

                for idx, src in enumerate(sources_raw, start=1):
                    if idx == anchor_idx:
                        plan_map[idx] = ("anchor", None)
                        continue

                    # direct: source exposes hub key
                    if any((k or "").lower() == hub_lower for k in (src.get("keys") or [])):
                        plan_map[idx] = ("direct", None)
                        continue

                    # indirect path (only if we can identify tables)
                    src_table = self.source_root_table(src)
                    indirect = self.find_indirect_path(src_table, anchor_table) if src_table else None
                    if indirect:
                        plan_map[idx] = ("indirect", indirect)
                        total_cost += int(indirect.get("hop_count", 1))
                        continue

                    # bridge (best-effort)
                    bridge = self.pick_bridge(hub_lower, src)
                    if bridge:
                        plan_map[idx] = ("bridge", bridge)
                        total_cost += 5
                        continue

                    ok = False
                    break

                if not ok:
                    continue

                rank = (total_cost, -self.key_score(hub_lower))
                if best is None or rank < best_rank:
                    best = (anchor_idx, anchor_table, hub_lower, plan_map)
                    best_rank = rank

        if not best:
            QMessageBox.critical(
                self, "Composer",
                "Kein Join möglich (ROW_NUMBER ist deaktiviert).\n"
                "Tipp: Wähle als 1. Quelle eine Tabelle/Builder-Preset mit starkem k*-Key (z.B. kArtikel)."
            )
            return

        anchor_idx, anchor_table, hub, plan_map = best

        sources_plan = []
        notes = []
        for idx, src in enumerate(sources_raw, start=1):
            mode, extra = plan_map.get(idx, ("fail", None))
            if mode == "fail":
                QMessageBox.critical(self, "Composer", f"P{idx} ({src.get('name')}): kein Join möglich ohne ROW_NUMBER.")
                return

            sources_plan.append({
                "idx": idx,
                "pid": src["pid"],
                "name": src["name"],
                "kind": src["kind"],
                "src": src,
                "hub": hub,
                "anchor_idx": anchor_idx,
                "hub_anchor_table": anchor_table,
                "has_hub": (mode in ("anchor", "direct")),
                "indirect": extra if mode == "indirect" else None,
                "bridge": extra if mode == "bridge" else None,
                "rownum": False,
            })

            if mode == "anchor":
                notes.append(f"P{idx} ({src['name']}): ANCHOR über {hub}")
            elif mode == "direct":
                notes.append(f"P{idx} ({src['name']}): direct über {hub}")
            elif mode == "indirect":
                notes.append(f"P{idx} ({src['name']}): indirect ({extra.get('hop_count')} hops) via {extra.get('chain','')}")
            elif mode == "bridge":
                notes.append(f"P{idx} ({src['name']}): bridge {extra['bridge_table']} via {extra['src_key']} → {hub}")

        self.compose_plan = {"pids": pids, "hub": hub, "anchor_idx": anchor_idx, "sources": sources_plan, "notes": notes}
        self.compose_active = True

        # Available fields
        self.lst_available.clear()
        for entry in sources_plan:
            i = entry["idx"]
            src = entry["src"]

            if src["kind"] == "builder":
                for f in (src.get("fields") or []):
                    it = QListWidgetItem(f"P{i}::{f}")
                    it.setData(Qt.UserRole, f"P{i}::{f}")
                    self.lst_available.addItem(it)
            else:
                for c in (src.get("cols") or []):
                    if not c or "]" in c:
                        continue
                    it = QListWidgetItem(f"P{i}::{c}")
                    it.setData(Qt.UserRole, f"P{i}::{c}")
                    self.lst_available.addItem(it)

        self.tbl_selected.setRowCount(0)
        if not self.out_path.text().strip():
            self.out_path.setText(os.path.join(".", "exports", f"compose_{safe_file_part(hub)}.csv"))

        self.lbl_comp_info.setText(f"Hub-Key: {hub}\n" + "\n".join(notes))
        self.status.showMessage("Composer: Felder geladen.", 5000)

    # ---- Build SQL (single/compose) ----
    def build_sql_single(self, tpl: ExportTemplate) -> str:
        if self.single_sql_text:
            sql_text = self.single_sql_text
            select_exprs = []
            for f in tpl.fields:
                if "." not in f.db_field:
                    raise ValueError("SQL-Preset: Feld muss q.<Spalte> sein.")
                a, c = f.db_field.split(".", 1)
                if a != "q":
                    raise ValueError("SQL-Preset: Alias muss q sein.")
                select_exprs.append(f"q.[{c}]")
            sql = "SELECT " + ", ".join(select_exprs) + f" FROM ({sql_text}) AS q"
            if tpl.where_clause.strip():
                sql += " WHERE " + tpl.where_clause.strip()
            return sql + ";"

        from_sql = self.build_from_sql_ui()
        select_exprs = []
        for f in tpl.fields:
            if "." not in f.db_field:
                raise ValueError("Builder: Feld muss alias.spalte sein (z.B. b.kArtikel).")
            a, c = f.db_field.split(".", 1)
            if not is_ident(a) or not is_ident(c):
                raise ValueError("Builder: ungültiges Feldformat.")
            select_exprs.append(f"{a}.[{c}]")
        sql = "SELECT " + ", ".join(select_exprs) + " " + from_sql
        if tpl.where_clause.strip():
            sql += " WHERE " + tpl.where_clause.strip()
        return sql + ";"

    def build_sql_compose(self, tpl: ExportTemplate) -> str:
        plan = self.compose_plan
        sources_plan = plan.get("sources") or []
        hub = plan.get("hub")
        anchor_idx = int(plan.get("anchor_idx", 1))

        # selected fields per preset index
        sel_by_idx: Dict[int, List[str]] = {}
        for f in tpl.fields or []:
            if "::" not in f.db_field:
                raise ValueError("Compose: Feld muss Pn::... sein.")
            pfx, field = f.db_field.split("::", 1)
            if not pfx.startswith("P") or not pfx[1:].isdigit():
                raise ValueError("Compose: Prefix muss P1, P2, ... sein.")
            idx = int(pfx[1:])
            sel_by_idx.setdefault(idx, []).append(field)

        ctes = []
        field_map: Dict[Tuple[int, str], str] = {}

        for entry in sources_plan:
            i = entry["idx"]
            src = entry["src"]
            kind = src["kind"]
            indirect = entry.get("indirect")
            bridge = entry.get("bridge")

            selected_fields = sel_by_idx.get(i, [])

            def cte_col_name(field: str) -> str:
                return f"S{i}__{safe_file_part(field).replace('.', '__')}"

            # start base sql
            if kind == "sql":
                base_sql = f"FROM ({src['sql']}) AS q"
                join_expr = None

                # determine join expr for hub
                actual_hub = src["col_actual"].get(hub, hub)
                if any((k or "").lower() == hub for k in (src.get("keys") or [])):
                    join_expr = f"q.[{actual_hub}]"
                elif bridge:
                    bt = bridge["bridge_table"]
                    bs, btab = parse_schema_table(bt)
                    sk = bridge["src_key"]
                    # only possible if query exposes src_key
                    if sk.lower() not in src["col_actual"]:
                        raise ValueError(f"P{i} ({src.get('name')}): bridge benötigt Spalte {sk} im SQL-Result.")
                    base_sql += f" LEFT JOIN [{bs}].[{btab}] AS br ON q.[{src['col_actual'][sk.lower()]}] = br.[{sk}]"
                    join_expr = f"br.[{hub}]"
                else:
                    raise ValueError(f"P{i} ({src.get('name')}): kein Hub im SQL-Result, kein bridge möglich (ROW_NUMBER ist deaktiviert).")

                select_parts = [f"{join_expr} AS __join_key"]

                for field in selected_fields:
                    if "]" in field:
                        continue
                    out = cte_col_name(field)
                    select_parts.append(f"q.[{field}] AS [{out}]")
                    field_map[(i, field)] = out

                ctes.append(f"S{i} AS (SELECT {', '.join(select_parts)} {base_sql})")
                continue

            # builder/table kind
            base_sql = src["from_sql"]

            # join expr for builder
            join_expr = src["col_exprs"].get(hub, f"b.[{hub}]")  # may not exist; but plans ensure joinability

            # indirect chain
            if indirect:
                join_chain_sql, last_alias = self.build_indirect_joins_sql(indirect)
                base_sql += join_chain_sql
                join_expr = f"{last_alias}.[{hub}]"

            # bridge join
            if bridge:
                bt = bridge["bridge_table"]
                bs, btab = parse_schema_table(bt)
                sk = bridge["src_key"]
                sk_expr = src["col_exprs"].get(sk.lower(), f"b.[{sk}]")
                base_sql += f" LEFT JOIN [{bs}].[{btab}] AS br ON {sk_expr} = br.[{sk}]"
                join_expr = f"br.[{hub}]"

            select_parts = [f"{join_expr} AS __join_key"]

            for field in selected_fields:
                if "." not in field:
                    continue
                a, c = field.split(".", 1)
                if not is_ident(a) or not is_ident(c):
                    continue
                out = cte_col_name(field)
                select_parts.append(f"{a}.[{c}] AS [{out}]")
                field_map[(i, field)] = out

            ctes.append(f"S{i} AS (SELECT {', '.join(select_parts)} {base_sql})")

        # final SELECT list (keep order)
        select_list = []
        for f in tpl.fields or []:
            pfx, field = f.db_field.split("::", 1)
            idx = int(pfx[1:])
            out = field_map.get((idx, field))
            if out:
                select_list.append(f"S{idx}.[{out}]")

        if not select_list:
            raise ValueError("Compose: keine exportierbaren Felder gefunden.")

        sql = "WITH " + ",\n     ".join(ctes) + "\n"
        sql += "SELECT " + ", ".join(select_list) + "\n"
        sql += f"FROM S{anchor_idx}\n"
        for entry in sources_plan:
            i = entry["idx"]
            if i == anchor_idx:
                continue
            sql += f"LEFT JOIN S{i} ON S{anchor_idx}.__join_key = S{i}.__join_key\n"
        if tpl.where_clause.strip():
            sql += "WHERE " + tpl.where_clause.strip() + "\n"
        return sql.strip() + ";"

    # ---- Mapping actions ----
    def _nice_name(self, df: str) -> str:
        s = (df or "").strip()
        if "::" in s:
            s = s.split("::", 1)[1]
        if s.startswith("q."):
            s = s[2:]
        elif "." in s:
            s = s.split(".", 1)[1]
        return s.strip() or df

    def _add_field_row(self, db_field: str):
        row = self.tbl_selected.rowCount()
        self.tbl_selected.insertRow(row)
        self.tbl_selected.setItem(row, 0, QTableWidgetItem(db_field))
        nm = self._nice_name(db_field)
        self.tbl_selected.setItem(row, 1, QTableWidgetItem(nm))
        self.tbl_selected.setItem(row, 2, QTableWidgetItem(nm))

    def add_selected_fields(self):
        for it in self.lst_available.selectedItems():
            dbf = it.data(Qt.UserRole) or it.text()
            self._add_field_row(str(dbf))

    def add_all_fields(self):
        for i in range(self.lst_available.count()):
            it = self.lst_available.item(i)
            dbf = it.data(Qt.UserRole) or it.text()
            self._add_field_row(str(dbf))

    def remove_selected_fields(self):
        rows = sorted({idx.row() for idx in self.tbl_selected.selectionModel().selectedRows()}, reverse=True)
        for r in rows:
            self.tbl_selected.removeRow(r)

    def remove_all_fields(self):
        self.tbl_selected.setRowCount(0)

    def move_up(self):
        rows = sorted({idx.row() for idx in self.tbl_selected.selectionModel().selectedRows()})
        if not rows or rows[0] == 0:
            return
        for r in rows:
            self._swap_rows(r, r - 1)

    def move_down(self):
        rows = sorted({idx.row() for idx in self.tbl_selected.selectionModel().selectedRows()}, reverse=True)
        if not rows or rows[0] == self.tbl_selected.rowCount() - 1:
            return
        for r in rows:
            self._swap_rows(r, r + 1)

    def _swap_rows(self, a: int, b: int):
        for col in range(3):
            ta = self.tbl_selected.item(a, col).text() if self.tbl_selected.item(a, col) else ""
            tb = self.tbl_selected.item(b, col).text() if self.tbl_selected.item(b, col) else ""
            self.tbl_selected.setItem(a, col, QTableWidgetItem(tb))
            self.tbl_selected.setItem(b, col, QTableWidgetItem(ta))

    # ---- browse / templates / state / export ----
    def on_browse(self):
        fmt = self.cmb_format.currentData() or "csv"
        if fmt == "xlsx":
            flt = "Excel (*.xlsx)"
            ext = ".xlsx"
        elif fmt in ("sql_query", "sql_insert"):
            flt = "SQL (*.sql)"
            ext = ".sql"
        else:
            flt = "CSV (*.csv)"
            ext = ".csv"

        path, _ = QFileDialog.getSaveFileName(self, "Exportdatei wählen", self.out_path.text() or ".", flt)
        if path:
            if not path.lower().endswith(ext):
                path += ext
            self.out_path.setText(path)

    def build_template_from_ui(self) -> ExportTemplate:
        tpl = ExportTemplate()
        tpl.out_path = self.out_path.text().strip()
        tpl.include_header = self.chk_header.isChecked()
        tpl.delimiter = self.cmb_delim.currentText()
        tpl.encoding = self.cmb_encoding.currentText()
        tpl.quotechar = self.cmb_quote.currentText()
        tpl.escapechar = self.cmb_escape.currentText()
        tpl.where_clause = self.in_where.text().strip()
        tpl.batch_size = int(self.spin_batch.value())
        tpl.output_format = self.cmb_format.currentData() or "csv"
        tpl.sql_insert_table = self.in_sql_table.text().strip() or "dbo.ExportData"

        fields: List[ExportField] = []
        for r in range(self.tbl_selected.rowCount()):
            dbf = self.tbl_selected.item(r, 0).text() if self.tbl_selected.item(r, 0) else ""
            outf = self.tbl_selected.item(r, 1).text() if self.tbl_selected.item(r, 1) else ""
            head = self.tbl_selected.item(r, 2).text() if self.tbl_selected.item(r, 2) else ""
            fields.append(ExportField(db_field=dbf, out_field=outf, header=head))
        tpl.fields = fields

        tpl.base_table = self.cmb_base.currentText().strip()
        joins: List[JoinRow] = []
        for r in range(self.tbl_joins.rowCount()):
            joins.append(JoinRow(
                join_type=(self.tbl_joins.item(r, 0).text() if self.tbl_joins.item(r, 0) else "LEFT").strip().upper(),
                table=(self.tbl_joins.item(r, 1).text() if self.tbl_joins.item(r, 1) else "").strip(),
                alias=(self.tbl_joins.item(r, 2).text() if self.tbl_joins.item(r, 2) else "").strip(),
                left_alias=(self.tbl_joins.item(r, 3).text() if self.tbl_joins.item(r, 3) else "b").strip(),
                left_col=(self.tbl_joins.item(r, 4).text() if self.tbl_joins.item(r, 4) else "").strip(),
                right_col=(self.tbl_joins.item(r, 5).text() if self.tbl_joins.item(r, 5) else "").strip(),
            ))
        tpl.joins = joins

        tpl.mode = "compose" if self.compose_active else "single"
        tpl.compose_plan = self.compose_plan or {}
        tpl.compose_ids = [self.lst_comp.item(i).data(Qt.UserRole) for i in range(self.lst_comp.count())]

        return tpl

    def save_template(self):
        tpl = self.build_template_from_ui()
        path, _ = QFileDialog.getSaveFileName(self, "Vorlage speichern", ".", "JSON (*.json)")
        if not path:
            return
        if not path.lower().endswith(".json"):
            path += ".json"
        with open(path, "w", encoding="utf-8") as f:
            json.dump(tpl.to_json(), f, ensure_ascii=False, indent=2)
        self.status.showMessage(f"Template saved: {path}", 5000)

    def load_template(self):
        path, _ = QFileDialog.getOpenFileName(self, "Vorlage laden", ".", "JSON (*.json)")
        if not path:
            return
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        tpl = ExportTemplate.from_json(data)

        self.out_path.setText(tpl.out_path)
        self.chk_header.setChecked(tpl.include_header)
        self.cmb_delim.setCurrentText(tpl.delimiter)
        self.cmb_encoding.setCurrentText(tpl.encoding)
        self.cmb_quote.setCurrentText(tpl.quotechar)
        self.cmb_escape.setCurrentText(tpl.escapechar)
        self.in_where.setText(tpl.where_clause)
        self.spin_batch.setValue(int(tpl.batch_size))
        self.in_sql_table.setText(tpl.sql_insert_table)

        idx = self.cmb_format.findData(tpl.output_format)
        if idx >= 0:
            self.cmb_format.setCurrentIndex(idx)
        self._on_format_changed()

        # composer list
        self.lst_comp.clear()
        for pid in (tpl.compose_ids or []):
            label = pid
            if pid.startswith("table::"):
                label = "Alle Tabellen / " + pid.split("table::", 1)[1]
            elif pid in self.profile_by_id:
                p = self.profile_by_id[pid]
                label = f"{p.get('group','')} / {p.get('name',pid)}"
            it = QListWidgetItem(label)
            it.setData(Qt.UserRole, pid)
            self.lst_comp.addItem(it)

        self.compose_plan = tpl.compose_plan or {}
        self.compose_active = (tpl.mode == "compose" and bool(self.compose_plan))
        self.single_sql_text = None

        self.tbl_selected.setRowCount(0)
        for fdef in (tpl.fields or []):
            self._add_field_row(fdef.db_field)
            rr = self.tbl_selected.rowCount() - 1
            self.tbl_selected.setItem(rr, 1, QTableWidgetItem(fdef.out_field))
            self.tbl_selected.setItem(rr, 2, QTableWidgetItem(fdef.header))

        self.status.showMessage("Template loaded.", 5000)

    def snapshot_state(self) -> dict:
        fields = []
        for r in range(self.tbl_selected.rowCount()):
            fields.append({
                "db_field": self.tbl_selected.item(r, 0).text() if self.tbl_selected.item(r, 0) else "",
                "out_field": self.tbl_selected.item(r, 1).text() if self.tbl_selected.item(r, 1) else "",
                "header": self.tbl_selected.item(r, 2).text() if self.tbl_selected.item(r, 2) else "",
            })
        joins = []
        for r in range(self.tbl_joins.rowCount()):
            joins.append({
                "type": self.tbl_joins.item(r, 0).text() if self.tbl_joins.item(r, 0) else "LEFT",
                "table": self.tbl_joins.item(r, 1).text() if self.tbl_joins.item(r, 1) else "",
                "alias": self.tbl_joins.item(r, 2).text() if self.tbl_joins.item(r, 2) else "",
                "left_alias": self.tbl_joins.item(r, 3).text() if self.tbl_joins.item(r, 3) else "b",
                "left_col": self.tbl_joins.item(r, 4).text() if self.tbl_joins.item(r, 4) else "",
                "right_col": self.tbl_joins.item(r, 5).text() if self.tbl_joins.item(r, 5) else "",
            })
        comp_ids = [self.lst_comp.item(i).data(Qt.UserRole) for i in range(self.lst_comp.count())]

        return {
            "out_path": self.out_path.text(),
            "include_header": self.chk_header.isChecked(),
            "delimiter": self.cmb_delim.currentText(),
            "encoding": self.cmb_encoding.currentText(),
            "quotechar": self.cmb_quote.currentText(),
            "escapechar": self.cmb_escape.currentText(),
            "where_clause": self.in_where.text(),
            "batch_size": int(self.spin_batch.value()),
            "output_format": self.cmb_format.currentData(),
            "sql_insert_table": self.in_sql_table.text(),
            "available": [self.lst_available.item(i).data(Qt.UserRole) or self.lst_available.item(i).text() for i in range(self.lst_available.count())],
            "fields": fields,
            "compose_active": self.compose_active,
            "compose_plan": self.compose_plan,
            "comp_ids": comp_ids,
            "base_table": self.cmb_base.currentText(),
            "joins": joins,
            "comp_info": self.lbl_comp_info.text(),
            "single_sql_text": self.single_sql_text,
        }

    def restore_state(self, st: dict):
        self.out_path.setText(st.get("out_path", ""))
        self.chk_header.setChecked(bool(st.get("include_header", True)))
        self.cmb_delim.setCurrentText(st.get("delimiter", ";"))
        self.cmb_encoding.setCurrentText(st.get("encoding", "utf-8"))
        self.cmb_quote.setCurrentText(st.get("quotechar", '"'))
        self.cmb_escape.setCurrentText(st.get("escapechar", '"'))
        self.in_where.setText(st.get("where_clause", ""))
        self.spin_batch.setValue(int(st.get("batch_size", 5000)))
        self.in_sql_table.setText(st.get("sql_insert_table", "dbo.ExportData"))

        fmt = st.get("output_format") or "csv"
        idx = self.cmb_format.findData(fmt)
        if idx >= 0:
            self.cmb_format.setCurrentIndex(idx)
        self._on_format_changed()

        self.lst_available.clear()
        for a in st.get("available", []):
            it = QListWidgetItem(str(a).replace("P", "P"))  # keep text
            it.setData(Qt.UserRole, a)
            self.lst_available.addItem(it)

        self.tbl_selected.setRowCount(0)
        for f in st.get("fields", []):
            self._add_field_row(f.get("db_field", ""))
            rr = self.tbl_selected.rowCount() - 1
            self.tbl_selected.setItem(rr, 1, QTableWidgetItem(f.get("out_field", "")))
            self.tbl_selected.setItem(rr, 2, QTableWidgetItem(f.get("header", "")))

        self.compose_active = bool(st.get("compose_active", False))
        self.compose_plan = st.get("compose_plan", {}) or {}
        self.lbl_comp_info.setText(st.get("comp_info", "Join: (noch nicht gebaut)"))
        self.single_sql_text = st.get("single_sql_text")

        self.lst_comp.clear()
        for pid in st.get("comp_ids", []):
            label = pid
            if str(pid).startswith("table::"):
                label = "Alle Tabellen / " + str(pid).split("table::", 1)[1]
            elif pid in self.profile_by_id:
                p = self.profile_by_id[pid]
                label = f"{p.get('group','')} / {p.get('name',pid)}"
            it = QListWidgetItem(label)
            it.setData(Qt.UserRole, pid)
            self.lst_comp.addItem(it)

        self.cmb_base.setCurrentText(st.get("base_table", ""))
        self.tbl_joins.setRowCount(0)
        for j in st.get("joins", []):
            r = self.tbl_joins.rowCount()
            self.tbl_joins.insertRow(r)
            self.tbl_joins.setItem(r, 0, QTableWidgetItem(j.get("type", "LEFT")))
            self.tbl_joins.setItem(r, 1, QTableWidgetItem(j.get("table", "")))
            self.tbl_joins.setItem(r, 2, QTableWidgetItem(j.get("alias", "")))
            self.tbl_joins.setItem(r, 3, QTableWidgetItem(j.get("left_alias", "b")))
            self.tbl_joins.setItem(r, 4, QTableWidgetItem(j.get("left_col", "")))
            self.tbl_joins.setItem(r, 5, QTableWidgetItem(j.get("right_col", "")))

    def start_export(self):
        if not self.conn_str:
            QMessageBox.warning(self, "No connection", "Bitte zuerst verbinden.")
            return

        tpl = self.build_template_from_ui()

        is_compose = self.compose_active or any(("::" in (f.db_field or "")) for f in (tpl.fields or []))
        try:
            sql = self.build_sql_compose(tpl) if is_compose else self.build_sql_single(tpl)
        except Exception as e:
            QMessageBox.critical(self, "SQL Fehler", str(e))
            return

        if not tpl.fields:
            QMessageBox.warning(self, "Felder", "Bitte mindestens ein Feld auswählen.")
            return

        self.btn_export.setEnabled(False)
        self.worker = ExportWorker(self.conn_str, sql, tpl)
        self.worker.progress.connect(lambda msg: self.status.showMessage(msg, 5000))
        self.worker.finished_ok.connect(self._export_ok)
        self.worker.failed.connect(self._export_fail)
        self.worker.start()
        self.status.showMessage("Export started...", 5000)

    def _export_ok(self, msg: str):
        self.btn_export.setEnabled(True)
        self.status.showMessage(msg, 8000)
        QMessageBox.information(self, "Done", msg)

    def _export_fail(self, msg: str):
        self.btn_export.setEnabled(True)
        self.status.showMessage("Export failed.", 8000)
        QMessageBox.critical(self, "Export failed", msg)

def excepthook(exc_type, exc, tb):
    msg = "".join(traceback.format_exception(exc_type, exc, tb))
    try:
        with open("ameise_export_gui_crash.log", "w", encoding="utf-8") as f:
            f.write(msg)
    except Exception:
        pass
    print(msg, file=sys.stderr)

def main():
    sys.excepthook = excepthook
    os.environ.setdefault("QT_ENABLE_HIGHDPI_SCALING", "1")
    app = QApplication(sys.argv)
    w = MainWindow()
    w.resize(1600, 980)
    w.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()

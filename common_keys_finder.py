#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import getpass
import json
import sys
from collections import defaultdict, deque
from dataclasses import dataclass
from itertools import combinations
from typing import Dict, List, Optional, Set, Tuple

import pyodbc


@dataclass(frozen=True)
class ColSig:
    data_type: str
    char_len: Optional[int]
    num_precision: Optional[int]
    num_scale: Optional[int]

    def to_dict(self) -> dict:
        return {
            "data_type": self.data_type,
            "char_len": self.char_len,
            "num_precision": self.num_precision,
            "num_scale": self.num_scale,
        }


def canonical_table(schema: str, table: str) -> str:
    return f"{schema}.{table}"

def _progress_bar(i: int, n: int, prefix: str = "Progress", width: int = 32) -> None:
    """Simple CLI progress bar printed to STDERR (safe when JSON is written to a file)."""
    if n <= 0:
        return
    i = max(0, min(i, n))
    filled = int(width * i / n)
    bar = "█" * filled + "░" * (width - filled)
    pct = (i / n) * 100.0
    msg = f"\r{prefix}: [{bar}] {i}/{n} ({pct:5.1f}%)"
    sys.stderr.write(msg)
    sys.stderr.flush()
    if i == n:
        sys.stderr.write("\n")
        sys.stderr.flush()

def connect_mssql(
    server: str,
    database: str,
    driver: str,
    trusted: bool,
    username: Optional[str],
    password: Optional[str],
    encrypt: Optional[str],
    trust_server_certificate: Optional[str],
    timeout: int,
) -> pyodbc.Connection:
    parts = [
        f"DRIVER={{{driver}}}",
        f"SERVER={server}",
        f"DATABASE={database}",
    ]

    if trusted:
        parts.append("Trusted_Connection=yes")
    else:
        if not username:
            raise ValueError("username fehlt (oder nutze --trusted).")
        if password is None:
            raise ValueError("password fehlt.")
        parts.append(f"UID={username}")
        parts.append(f"PWD={password}")

    if encrypt is not None:
        parts.append(f"Encrypt={encrypt}")
    if trust_server_certificate is not None:
        parts.append(f"TrustServerCertificate={trust_server_certificate}")

    conn_str = ";".join(parts) + ";"
    return pyodbc.connect(conn_str, timeout=timeout)


def parse_table_set(arg: Optional[str]) -> Optional[Set[str]]:
    if not arg:
        return None
    parts = [p.strip() for p in arg.replace(";", ",").split(",")]
    parts = [p for p in parts if p]
    return set(parts) if parts else None


def fetch_key_columns(
    cn: pyodbc.Connection,
    key_prefix: str,
    schema_filter: Optional[str],
    include_tables: Optional[Set[str]],
    exclude_tables: Optional[Set[str]],
) -> Dict[str, Dict[str, ColSig]]:
    key_prefix = key_prefix.lower()
    params: List[object] = [f"{key_prefix}%"]

    sql = """
    SELECT
        c.TABLE_SCHEMA,
        c.TABLE_NAME,
        c.COLUMN_NAME,
        c.DATA_TYPE,
        c.CHARACTER_MAXIMUM_LENGTH,
        c.NUMERIC_PRECISION,
        c.NUMERIC_SCALE
    FROM INFORMATION_SCHEMA.COLUMNS c
    JOIN INFORMATION_SCHEMA.TABLES t
      ON c.TABLE_SCHEMA = t.TABLE_SCHEMA
     AND c.TABLE_NAME  = t.TABLE_NAME
    WHERE t.TABLE_TYPE = 'BASE TABLE'
      AND LOWER(c.COLUMN_NAME) LIKE ?
    """

    if schema_filter:
        sql += " AND c.TABLE_SCHEMA = ?"
        params.append(schema_filter)

    cur = cn.cursor()
    cur.execute(sql, params)

    table_cols: Dict[str, Dict[str, ColSig]] = defaultdict(dict)

    for row in cur.fetchall():
        schema = row.TABLE_SCHEMA
        table = row.TABLE_NAME
        col = row.COLUMN_NAME
        tname = canonical_table(schema, table)

        if include_tables is not None and tname not in include_tables:
            continue
        if exclude_tables is not None and tname in exclude_tables:
            continue

        sig = ColSig(
            data_type=str(row.DATA_TYPE).lower() if row.DATA_TYPE is not None else "unknown",
            char_len=int(row.CHARACTER_MAXIMUM_LENGTH) if row.CHARACTER_MAXIMUM_LENGTH is not None else None,
            num_precision=int(row.NUMERIC_PRECISION) if row.NUMERIC_PRECISION is not None else None,
            num_scale=int(row.NUMERIC_SCALE) if row.NUMERIC_SCALE is not None else None,
        )
        table_cols[tname][col] = sig

    return dict(table_cols)


def build_pairs_and_graph(
    table_cols: Dict[str, Dict[str, ColSig]],
    match_types: bool,
) -> Tuple[
    Dict[Tuple[str, str], Set[str]],
    Dict[str, List[Tuple[str, Set[str]]]]
]:
    # key identity = (colname, sig?)  -> list tables
    index: Dict[Tuple[str, Optional[ColSig]], List[str]] = defaultdict(list)

    for t, cols in table_cols.items():
        for colname, sig in cols.items():
            k = (colname, sig if match_types else None)
            index[k].append(t)

    pair_to_keys: Dict[Tuple[str, str], Set[str]] = defaultdict(set)

    for (colname, _sig), tables in index.items():
        if len(tables) < 2:
            continue
        tables_sorted = sorted(set(tables))
        for a, b in combinations(tables_sorted, 2):
            pair_to_keys[(a, b)].add(colname)

    adjacency: Dict[str, List[Tuple[str, Set[str]]]] = defaultdict(list)
    for (a, b), keys in pair_to_keys.items():
        adjacency[a].append((b, set(keys)))
        adjacency[b].append((a, set(keys)))

    # Prefer neighbors with MORE shared keys (tie-breaker), then lexicographic
    for t in adjacency:
        adjacency[t].sort(key=lambda x: (-len(x[1]), x[0]))

    return dict(pair_to_keys), dict(adjacency)


def connected_components(
    adjacency: Dict[str, List[Tuple[str, Set[str]]]],
    all_tables: List[str]
) -> List[List[str]]:
    seen: Set[str] = set()
    comps: List[List[str]] = []

    for t in sorted(all_tables):
        if t in seen:
            continue
        q = deque([t])
        seen.add(t)
        comp = []
        while q:
            cur = q.popleft()
            comp.append(cur)
            for nb, _keys in adjacency.get(cur, []):
                if nb not in seen:
                    seen.add(nb)
                    q.append(nb)
        comps.append(sorted(comp))

    comps.sort(key=lambda c: (-len(c), c[0] if c else ""))
    return comps


def bfs_prev_map(
    adjacency: Dict[str, List[Tuple[str, Set[str]]]],
    start: str
) -> Dict[str, Tuple[str, Set[str]]]:
    """
    Returns prev map: node -> (parent, keys_used_for_edge(parent-node))
    (start not included)
    """
    q = deque([start])
    visited = {start}
    prev: Dict[str, Tuple[str, Set[str]]] = {}

    while q:
        cur = q.popleft()
        for nb, keys in adjacency.get(cur, []):
            if nb in visited:
                continue
            visited.add(nb)
            prev[nb] = (cur, set(keys))
            q.append(nb)

    return prev


def reconstruct_path(
    start: str,
    end: str,
    prev: Dict[str, Tuple[str, Set[str]]]
) -> Optional[Tuple[List[str], List[Set[str]]]]:
    if start == end:
        return [start], []
    if end not in prev:
        return None

    nodes = [end]
    hop_keys: List[Set[str]] = []
    node = end

    while node != start:
        parent, keys = prev[node]
        hop_keys.append(keys)
        nodes.append(parent)
        node = parent
        if node != start and node not in prev:
            return None

    nodes.reverse()
    hop_keys.reverse()
    return nodes, hop_keys


def to_chain_string(path: List[str]) -> str:
    # Kompakt: nur Tabellenname ohne Schema, aber schema.table bleibt im JSON separat
    short = [p.split(".", 1)[1] if "." in p else p for p in path]
    return "=".join(short)


def write_json(
    out_path: str,
    server: str,
    database: str,
    schema_filter: Optional[str],
    key_prefix: str,
    match_types: bool,
    table_cols: Dict[str, Dict[str, ColSig]],
    pair_to_keys: Dict[Tuple[str, str], Set[str]],
    adjacency: Dict[str, List[Tuple[str, Set[str]]]],
    only_indirect: bool,
    show_progress: bool,
) -> None:

    all_tables = sorted(table_cols.keys())
    comps = connected_components(adjacency, all_tables)

    # edges list
    edges = []
    for (a, b), keys in sorted(pair_to_keys.items(), key=lambda x: (x[0][0], x[0][1])):
        edges.append({"from": a, "to": b, "keys": sorted(keys)})

    # paths for all pairs in each component (shortest hop count via BFS per start)
    paths = []
    table_set = set(all_tables)

    n_starts = len(all_tables)
    for idx, start in enumerate(all_tables, 1):
        if show_progress and sys.stderr.isatty():
            _progress_bar(idx - 1, n_starts, prefix="Computing paths")

        prev = bfs_prev_map(adjacency, start)
        # build pairs (start -> end) for end after start
        start_pos = idx - 1
        for end in all_tables[start_pos + 1:]:
            res = reconstruct_path(start, end, prev)
            if res is None:
                continue

            nodes, hop_keys = res
            direct = (len(nodes) == 2)
            if only_indirect and direct:
                continue

            hops = []
            for h in range(len(nodes) - 1):
                hops.append({
                    "from": nodes[h],
                    "to": nodes[h + 1],
                    "keys": sorted(hop_keys[h]),
                })
            paths.append({
                "from": start,
                "to": end,
                "direct": direct,
                "hop_count": len(hops),
                "tables": nodes,
                "hops": hops,
                "chain": to_chain_string(nodes),
            })

    if show_progress and sys.stderr.isatty():
        _progress_bar(n_starts, n_starts, prefix="Computing paths")


    payload = {
        "metadata": {
            "server": server,
            "database": database,
            "schema": schema_filter,
            "key_prefix": key_prefix,
            "match_types": match_types,
            "table_count": len(all_tables),
            "edge_count": len(edges),
            "component_count": len(comps),
            "only_indirect_paths": only_indirect,
        },
        "tables": {
            t: {
                "keys": {col: sig.to_dict() for col, sig in sorted(cols.items(), key=lambda x: x[0].lower())}
            }
            for t, cols in sorted(table_cols.items(), key=lambda x: x[0])
        },
        "components": [{"tables": comp} for comp in comps],
        "edges": edges,
        "paths": paths,
    }

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


def main() -> int:
    ap = argparse.ArgumentParser(description="Find common key columns (prefix 'k') across MSSQL tables and export join paths as JSON.")
    ap.add_argument("--server", required=True, help='SQL Server Hostname oder "host,port"')
    ap.add_argument("--database", required=True, help="Datenbankname")

    # Driver: hier kannst du direkt Driver 17 setzen
    ap.add_argument("--driver", default="ODBC Driver 17 for SQL Server", help="ODBC Driver Name")

    ap.add_argument("--trusted", action="store_true", help="Windows Integrated Auth (Trusted_Connection=yes)")
    ap.add_argument("--username", help="SQL Login Username (wenn nicht --trusted)")
    ap.add_argument("--schema", help="Optional: nur dieses Schema (z.B. dbo)")
    ap.add_argument("--key-prefix", default="k", help="Key-Spaltenprefix (default: k)")
    ap.add_argument("--match-types", action="store_true", help="Nur matchen, wenn (Name + Datentyp-Signatur) gleich sind")
    ap.add_argument("--include-tables", help='Optional: nur diese Tabellen (canonical) z.B. "dbo.A,dbo.B"')
    ap.add_argument("--exclude-tables", help='Optional: diese Tabellen ausschließen z.B. "dbo.Log,dbo.Temp"')

    ap.add_argument("--output", default="common_keys.json", help="Ausgabe-JSON-Datei")
    ap.add_argument("--only-indirect", action="store_true", help="Nur indirekte Pfade ausgeben (ohne direkte 2-Tabellen-Pfade)")
    ap.add_argument("--timeout", type=int, default=15, help="DB Connect Timeout (Sekunden)")

    # optional, je nach Umgebung
    ap.add_argument("--encrypt", choices=["yes", "no"], default=None, help="ODBC Encrypt=yes/no (optional)")
    ap.add_argument("--trust-server-certificate", choices=["yes", "no"], default=None, help="TrustServerCertificate=yes/no (optional)")
    ap.add_argument("--no-progress", action="store_true", help="Disable progress bar output")


    args = ap.parse_args()

    include_tables = parse_table_set(args.include_tables)
    exclude_tables = parse_table_set(args.exclude_tables)

    password = None
    if not args.trusted:
        if not args.username:
            print("ERROR: --username fehlt (oder nutze --trusted).", file=sys.stderr)
            return 2
        password = getpass.getpass("Password: ")

    try:
        cn = connect_mssql(
            server=args.server,
            database=args.database,
            driver=args.driver,
            trusted=args.trusted,
            username=args.username,
            password=password,
            encrypt=args.encrypt,
            trust_server_certificate=args.trust_server_certificate,
            timeout=args.timeout,
        )
    except Exception as e:
        print(f"ERROR: Verbindung fehlgeschlagen: {e}", file=sys.stderr)
        return 2

    try:
        table_cols = fetch_key_columns(
            cn,
            key_prefix=args.key_prefix,
            schema_filter=args.schema,
            include_tables=include_tables,
            exclude_tables=exclude_tables,
        )

        if not table_cols:
            print("Keine Tabellen mit passenden Key-Spalten gefunden (Prefix/Filter prüfen).", file=sys.stderr)
            return 1

        pair_to_keys, adjacency = build_pairs_and_graph(table_cols, match_types=args.match_types)

        write_json(
            out_path=args.output,
            server=args.server,
            database=args.database,
            schema_filter=args.schema,
            key_prefix=args.key_prefix,
            match_types=args.match_types,
            table_cols=table_cols,
            pair_to_keys=pair_to_keys,
            adjacency=adjacency,
            only_indirect=args.only_indirect,
            show_progress=(not args.no_progress),
        )


        print(f"OK: JSON geschrieben nach: {args.output}")
        return 0

    except Exception as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    finally:
        try:
            cn.close()
        except Exception:
            pass


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""
extract_2_db_data_side_by_side.py

For each pair of tables (by index) in MYSQL_TABLES and PG_TABLES:
 - fetch up to ROW_LIMIT rows from the MySQL table and the PostgreSQL table
 - write a single Excel sheet per pair where each output row contains:
     [mysql_col1, mysql_col2, ..., pg_col1, pg_col2, ...]
   i.e. the MySQL row and the PostgreSQL row are placed side-by-side on the same Excel row,
   aligned by row index. If one side has fewer rows, blank cells are used.

Requirements:
  pip install psycopg2-binary mysql-connector-python openpyxl

Edit PG_CONFIG, MYSQL_CONFIG, PG_TABLES and MYSQL_TABLES variables below to match your environment.
"""
from __future__ import annotations
import re
import sys
import traceback
from datetime import datetime

import psycopg2
from psycopg2 import OperationalError as PostgresError

import mysql.connector
from mysql.connector import Error as MySQLError

try:
    from openpyxl import Workbook
except Exception:
    print("Missing dependency: openpyxl. Install with:")
    print("  python3 -m pip install --user openpyxl")
    sys.exit(1)

# --------------- Configuration (edit) ----------------
PG_CONFIG = {
    "host": "localhost",
    "port": 5432,
    "dbname": "mydb",
    "user": "appuser",
    "password": "workhard",
    "connect_timeout": 5,
}

MYSQL_CONFIG = {
    "host": "localhost",
    "port": 3306,
    "database": "mydb",
    "user": "appuser",
    "password": "workhard",
    "connection_timeout": 5,
}

# List pairs by index. First mysql table will be paired with first pg table.
MYSQL_TABLES = [
    "users",
    "orders",
]

PG_TABLES = [
    "public.users",
    "public.orders",
]

ROW_LIMIT = 1000
# ----------------------------------------------------

IDENT_RE = re.compile(r"^[A-Za-z0-9_.]+$")


def is_valid_table_name(name: str) -> bool:
    return bool(IDENT_RE.match(name))


def connect_postgres():
    return psycopg2.connect(**PG_CONFIG)


def connect_mysql():
    return mysql.connector.connect(**MYSQL_CONFIG)com


def fetch_rows_mysql(cursor, table: str):
    if not is_valid_table_name(table):
        raise ValueError(f"Invalid MySQL table name: {table!r}")
    sql = f"SELECT * FROM `{table}` LIMIT {ROW_LIMIT}"
    cursor.execute(sql)
    cols = [desc[0] for desc in cursor.description] if cursor.description else []
    rows = cursor.fetchall()
    return cols, rows


def fetch_rows_postgres(cursor, table: str):
    if not is_valid_table_name(table):
        raise ValueError(f"Invalid Postgres table name: {table!r}")
    # table may include schema (e.g., public.users)
    sql = f"SELECT * FROM {table} LIMIT {ROW_LIMIT}"
    cursor.execute(sql)
    cols = [desc[0] for desc in cursor.description] if cursor.description else []
    rows = cursor.fetchall()
    return cols, rows


def write_side_by_side_sheet(wb: Workbook, sheet_name: str,
                             mysql_cols: list[str], mysql_rows: list[tuple],
                             pg_cols: list[str], pg_rows: list[tuple]):
    """
    Write a sheet where each output row is mysql_row_i (columns mysql_cols)
    followed by pg_row_i (columns pg_cols). If a row is missing on one side,
    blanks are used.
    Column headers are prefixed to make origin explicit: mysql__col, pg__col.
    """
    safe_name = sheet_name[:31]
    if safe_name in wb.sheetnames:
        base = safe_name
        i = 1
        while safe_name in wb.sheetnames:
            safe_name = f"{base}_{i}"[:31]
            i += 1
    ws = wb.create_sheet(title=safe_name)

    prefixed_mysql_cols = [f"mysql__{c}" for c in mysql_cols]
    prefixed_pg_cols = [f"pg__{c}" for c in pg_cols]
    header = prefixed_mysql_cols + prefixed_pg_cols
    ws.append(header)

    max_rows = max(len(mysql_rows), len(pg_rows))
    n_mysql_cols = len(mysql_cols)
    n_pg_cols = len(pg_cols)

    for i in range(max_rows):
        if i < len(mysql_rows):
            mysql_vals = list(mysql_rows[i])
            # ensure length matches column count
            if len(mysql_vals) < n_mysql_cols:
                mysql_vals += [None] * (n_mysql_cols - len(mysql_vals))
        else:
            mysql_vals = [None] * n_mysql_cols

        if i < len(pg_rows):
            pg_vals = list(pg_rows[i])
            if len(pg_vals) < n_pg_cols:
                pg_vals += [None] * (n_pg_cols - len(pg_vals))
        else:
            pg_vals = [None] * n_pg_cols

        ws.append(mysql_vals + pg_vals)


def main():
    pg_conn = None
    mysql_conn = None
    wb = Workbook()
    # remove default sheet
    default = wb.active
    wb.remove(default)

    try:
        # Fetch MySQL data first
        mysql_data = {}
        try:
            mysql_conn = connect_mysql()
            mcur = mysql_conn.cursor()
            for tbl in MYSQL_TABLES:
                print(f"Fetching MySQL table: {tbl}")
                try:
                    cols, rows = fetch_rows_mysql(mcur, tbl)
                    mysql_data[tbl] = (cols, rows)
                    print(f"  mysql: got {len(rows)} rows, {len(cols)} cols")
                except Exception as e:
                    mysql_data[tbl] = ([], [])
                    print(f"  mysql: skipped {tbl}: {e}")
            mcur.close()
        except MySQLError as e:
            print("MySQL connection error:", e)

        # Fetch Postgres data
        pg_data = {}
        try:
            pg_conn = connect_postgres()
            with pg_conn.cursor() as pcur:
                for tbl in PG_TABLES:
                    print(f"Fetching Postgres table: {tbl}")
                    try:
                        cols, rows = fetch_rows_postgres(pcur, tbl)
                        pg_data[tbl] = (cols, rows)
                        print(f"  pg: got {len(rows)} rows, {len(cols)} cols")
                    except Exception as e:
                        pg_data[tbl] = ([], [])
                        print(f"  pg: skipped {tbl}: {e}")
        except PostgresError as e:
            print("Postgres connection error:", e)

        # Pair by index and write side-by-side sheets
        max_pairs = max(len(MYSQL_TABLES), len(PG_TABLES))
        for i in range(max_pairs):
            mysql_tbl = MYSQL_TABLES[i] if i < len(MYSQL_TABLES) else None
            pg_tbl = PG_TABLES[i] if i < len(PG_TABLES) else None

            mysql_cols, mysql_rows = ([], [])
            pg_cols, pg_rows = ([], [])

            sheet_base = ""
            if mysql_tbl:
                mysql_cols, mysql_rows = mysql_data.get(mysql_tbl, ([], []))
                sheet_base += mysql_tbl.replace(".", "__")
            if pg_tbl:
                pg_cols, pg_rows = pg_data.get(pg_tbl, ([], []))
                if sheet_base:
                    sheet_base += "__"
                sheet_base += pg_tbl.replace(".", "__")

            if not sheet_base:
                sheet_base = "pair_" + datetime.now().strftime("%Y%m%d_%H%M%S")

            print(f"Writing sheet '{sheet_base}' (mysql='{mysql_tbl}', pg='{pg_tbl}')")
            write_side_by_side_sheet(wb, sheet_base, mysql_cols, mysql_rows, pg_cols, pg_rows)

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_file = f"db_export_side_by_side_{ts}.xlsx"
        wb.save(out_file)
        print(f"Saved workbook: {out_file}")

    except Exception:
        traceback.print_exc()
        sys.exit(1)
    finally:
        if pg_conn:
            try:
                pg_conn.close()
            except Exception:
                pass
        if mysql_conn:
            try:
                mysql_conn.close()
            except Exception:
                pass


if __name__ == "__main__":
    main()

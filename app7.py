import streamlit as st
import pandas as pd
import pyodbc
import numpy as np
from io import BytesIO
from datetime import datetime
import mysql.connector
from mysql.connector import Error as MySQLError


# ── Setup ───────────────────────────────────────────────────────────────────
st.set_page_config(page_title="CSV - SSMS Importer", page_icon="📊", layout="wide")

# Initialize session state
if 'csv_data' not in st.session_state:
    st.session_state.csv_data = None
    st.session_state.cleaned_df = None
    st.session_state.col_type_overrides = {}
    st.session_state.deleted_row_indices = set()
    st.session_state.db_connection = None
    st.session_state.connected = False
    st.session_state.file_type = None
    st.session_state.selected_sheet = None
    st.session_state.current_page = 0
    st.session_state.rows_per_page = 100
    st.session_state.last_uploaded_file = None
    st.session_state.excel_file_bytes = None
    st.session_state.excel_sheets = []
    st.session_state.constant_columns = []   # list of dicts: {name, sql_type, value}
    st.session_state.mysql_connection = None
    st.session_state.mysql_connected = False
    st.session_state.db_type = "SQL Server"


# ── DATABASE CONNECTION FUNCTIONS ───────────────────────────────────────────
def get_available_drivers():
    try:
        drivers = pyodbc.drivers()
        sql_drivers = [d for d in drivers if 'SQL Server' in d or 'ODBC Driver' in d]
        return sorted(sql_drivers) if sql_drivers else drivers
    except Exception as e:
        st.warning(f"Could not fetch drivers: {e}")
        return []

def connect_to_database(server, database, driver, username=None, password=None, use_windows_auth=True):
    with st.spinner("Connecting to database..."):
        try:
            if use_windows_auth:
                connection_string = f"Driver={{{driver}}};Server={server};Database={database};Trusted_Connection=yes;"
            else:
                connection_string = f"Driver={{{driver}}};Server={server};Database={database};UID={username};PWD={password};"
            conn = pyodbc.connect(connection_string)
            st.session_state.db_connection = conn
            st.session_state.connected = True
            st.success(f"✅ Connected to {server}.{database}")
            st.toast(f"✅ Connected to {server}.{database}", icon="🔌")
            return conn
        except pyodbc.Error as e:
            st.error(f"❌ Connection failed: {e}")
            st.toast(f"❌ Connection failed: {e}", icon="❌")
            st.session_state.connected = False
            return None

def disconnect_database():
    if st.session_state.db_connection:
        with st.spinner("Disconnecting..."):
            try:
                st.session_state.db_connection.close()
                st.session_state.db_connection = None
                st.session_state.connected = False
                st.success("✅ Disconnected from database")
                st.toast("✅ Disconnected from database", icon="🔓")
            except Exception as e:
                st.error(f"Error closing connection: {e}")
                st.toast(f"❌ Error closing connection: {e}", icon="❌")

def list_existing_tables(database=None):
    if not st.session_state.db_connection:
        return []
    try:
        cursor = st.session_state.db_connection.cursor()
        if database:
            query = f"""
                SELECT TABLE_NAME FROM [{database}].INFORMATION_SCHEMA.TABLES 
                WHERE TABLE_TYPE = 'BASE TABLE'
                ORDER BY TABLE_NAME
            """
        else:
            query = """
                SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES 
                WHERE TABLE_TYPE = 'BASE TABLE'
                ORDER BY TABLE_NAME
            """
        cursor.execute(query)
        return [row[0] for row in cursor.fetchall()]
    except pyodbc.Error as e:
        st.error(f"Error fetching tables: {e}")
        return []

def list_databases():
    if not st.session_state.db_connection:
        return []
    try:
        cursor = st.session_state.db_connection.cursor()
        cursor.execute("SELECT name FROM sys.databases ORDER BY name")
        return [row[0] for row in cursor.fetchall()]
    except pyodbc.Error as e:
        st.error(f"Error fetching databases: {e}")
        return []

def drop_table(table_name):
    if not st.session_state.db_connection:
        return False
    with st.spinner(f"Dropping table [{table_name}]..."):
        try:
            cursor = st.session_state.db_connection.cursor()
            cursor.execute(f"DROP TABLE [{table_name}]")
            st.session_state.db_connection.commit()
            st.success(f"✅ Table [{table_name}] dropped successfully")
            st.toast(f"✅ Table [{table_name}] dropped", icon="🗑️")
            return True
        except pyodbc.Error as e:
            st.error(f"Error dropping table: {e}")
            return False

def execute_sql_script(sql_script):
    if not st.session_state.db_connection:
        st.error("❌ Not connected to database")
        return False
    try:
        cursor = st.session_state.db_connection.cursor()
        batches = sql_script.split("GO")
        total_batches = len(batches)
        progress_bar = st.progress(0)
        status_text = st.empty()
        successful_batches = 0
        for idx, batch in enumerate(batches):
            batch = batch.strip()
            if batch:
                try:
                    cursor.execute(batch)
                    st.session_state.db_connection.commit()
                    successful_batches += 1
                except pyodbc.Error as e:
                    st.error(f"Error in batch {idx + 1}: {e}")
                    return False
            progress = (idx + 1) / total_batches
            progress_bar.progress(progress)
            status_text.text(f"Executing batch {idx + 1}/{total_batches}...")
        progress_bar.empty()
        status_text.empty()
        st.success(f"✅ Executed {successful_batches} SQL batches successfully!")
        st.toast(f"✅ Executed {successful_batches} SQL batches", icon="📝")
        return True
    except Exception as e:
        st.error(f"Error executing SQL: {e}")
        return False

def table_exists(table_name):
    if not st.session_state.db_connection:
        return False
    try:
        cursor = st.session_state.db_connection.cursor()
        cursor.execute("""
            SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES 
            WHERE TABLE_NAME = ? AND TABLE_TYPE = 'BASE TABLE'
        """, (table_name,))
        return cursor.fetchone()[0] > 0
    except pyodbc.Error as e:
        st.error(f"Error checking table existence: {e}")
        return False

def get_table_columns(table_name):
    if not st.session_state.db_connection:
        return {}
    try:
        cursor = st.session_state.db_connection.cursor()
        cursor.execute("""
            SELECT COLUMN_NAME, DATA_TYPE 
            FROM INFORMATION_SCHEMA.COLUMNS 
            WHERE TABLE_NAME = ?
        """, (table_name,))
        return {row[0]: row[1] for row in cursor.fetchall()}
    except pyodbc.Error as e:
        st.error(f"Error fetching table columns: {e}")
        return {}

def get_table_column_types(table_name):
    if not st.session_state.db_connection:
        return {}
    try:
        cursor = st.session_state.db_connection.cursor()
        cursor.execute("""
            SELECT COLUMN_NAME, 
                   DATA_TYPE + 
                   CASE 
                       WHEN CHARACTER_MAXIMUM_LENGTH IS NOT NULL AND DATA_TYPE IN ('nvarchar','varchar','char','nchar')
                       THEN '(' + CAST(CHARACTER_MAXIMUM_LENGTH AS VARCHAR) + ')'
                       WHEN DATA_TYPE IN ('decimal','numeric')
                       THEN '(' + CAST(NUMERIC_PRECISION AS VARCHAR) + ',' + CAST(NUMERIC_SCALE AS VARCHAR) + ')'
                       ELSE ''
                   END AS FULL_TYPE
            FROM INFORMATION_SCHEMA.COLUMNS
            WHERE TABLE_NAME = ?
        """, (table_name,))
        return {row[0]: row[1] for row in cursor.fetchall()}
    except pyodbc.Error as e:
        st.error(f"Error fetching column types: {e}")
        return {}


# ── MYSQL CONNECTION FUNCTIONS ──────────────────────────────────────────────
def connect_mysql(host, port, database, username, password):
    with st.spinner("Connecting to MySQL..."):
        try:
            db_clean = database.strip() if isinstance(database, str) else ""
            conn = mysql.connector.connect(
                host=host,
                port=int(port),
                database=db_clean if db_clean else None,
                user=username,
                password=password,
                use_pure=True,
                connection_timeout=10
            )
            st.session_state.mysql_connection = conn
            st.session_state.mysql_connected = True
            db_label = db_clean if db_clean else "(no default schema)"
            st.success(f"✅ Connected to MySQL: {host}:{port} / {db_label}")
            st.toast(f"✅ MySQL connected to {host}", icon="🐬")
            return conn
        except MySQLError as e:
            st.error(f"❌ MySQL connection failed: {e}")
            st.toast(f"❌ MySQL connection failed: {e}", icon="❌")
            st.session_state.mysql_connected = False
            return None

def disconnect_mysql():
    if st.session_state.mysql_connection:
        with st.spinner("Disconnecting MySQL..."):
            try:
                st.session_state.mysql_connection.close()
                st.session_state.mysql_connection = None
                st.session_state.mysql_connected = False
                st.success("✅ MySQL disconnected")
                st.toast("✅ MySQL disconnected", icon="🔓")
            except Exception as e:
                st.error(f"Error closing MySQL connection: {e}")

def _decode(val):
    """Safely decode bytearray/bytes → str; leave strings untouched."""
    if isinstance(val, (bytearray, bytes)):
        return val.decode("utf-8", errors="replace")
    return str(val) if val is not None else ""

def mysql_list_databases():
    if not st.session_state.mysql_connection:
        return []
    try:
        cursor = st.session_state.mysql_connection.cursor()
        cursor.execute("SHOW DATABASES")
        return [_decode(row[0]) for row in cursor.fetchall()]
    except MySQLError as e:
        st.error(f"MySQL error: {e}")
        return []

def mysql_list_tables(database=None):
    if not st.session_state.mysql_connection:
        return []
    try:
        cursor = st.session_state.mysql_connection.cursor()
        if database:
            cursor.execute(f"SHOW TABLES FROM `{_decode(database)}`")
        else:
            cursor.execute("SHOW TABLES")
        return [_decode(row[0]) for row in cursor.fetchall()]
    except MySQLError as e:
        st.error(f"MySQL error: {e}")
        return []

def mysql_get_columns(table, database=None):
    if not st.session_state.mysql_connection:
        return {}
    try:
        cursor = st.session_state.mysql_connection.cursor()
        db_part = f"`{_decode(database)}`." if database else ""
        full = f"{db_part}`{_decode(table)}`"
        cursor.execute(f"DESCRIBE {full}")
        return {_decode(row[0]): _decode(row[1]) for row in cursor.fetchall()}
    except MySQLError as e:
        st.error(f"MySQL error: {e}")
        return {}

def mysql_get_unique_indexes(table, database=None):
    """Return each UNIQUE/PRIMARY index as an ordered tuple of column names."""
    if not st.session_state.mysql_connection:
        return []
    try:
        cursor = st.session_state.mysql_connection.cursor()
        db_part = f"`{_decode(database)}`." if database else ""
        full = f"{db_part}`{_decode(table)}`"
        cursor.execute(f"SHOW INDEX FROM {full}")
        by_key = {}
        for row in cursor.fetchall():
            non_unique = row[1]
            key_name = _decode(row[2])
            seq = row[3]
            col = _decode(row[4])
            if non_unique:
                continue
            by_key.setdefault(key_name, []).append((seq, col))
        indexes = []
        for cols in by_key.values():
            cols.sort(key=lambda x: x[0])
            indexes.append(tuple(c for _, c in cols))
        return indexes
    except MySQLError as e:
        st.error(f"MySQL error: {e}")
        return []

def mysql_key_columns_match_unique_index(key_columns, table, database=None):
    """True if key_columns exactly match a UNIQUE or PRIMARY index on the table."""
    if not key_columns:
        return False, []
    key_set = frozenset(key_columns)
    indexes = mysql_get_unique_indexes(table, database)
    for idx_cols in indexes:
        if frozenset(idx_cols) == key_set:
            return True, list(idx_cols)
    return False, indexes

def mysql_run_query(sql, max_rows=10000):
    if not st.session_state.mysql_connection:
        return None, "Not connected"
    try:
        cursor = st.session_state.mysql_connection.cursor()
        cursor.execute(sql)
        if cursor.description:
            cols = [d[0] for d in cursor.description]
            rows = cursor.fetchmany(max_rows)
            return pd.DataFrame(rows, columns=cols), None
        else:
            st.session_state.mysql_connection.commit()
            return None, f"OK — {cursor.rowcount} row(s) affected"
    except MySQLError as e:
        return None, str(e)

# ── MYSQL BULK INSERT (UPDATED: supports upsert) ──────────────────────────
def mysql_bulk_insert(df, table, database=None, action="overwrite", batch_size=5000,
                      key_columns=None, update_column=None):
    if not st.session_state.mysql_connection:
        st.error("Not connected to MySQL")
        return False

    cursor = st.session_state.mysql_connection.cursor()
    full = f"`{database}`.`{table}`" if database else f"`{table}`"
    action = action.lower()

    TYPE_MAP = {
        "INT": "INT", "FLOAT": "DOUBLE", "DATE": "DATE",
        "DATETIME": "DATETIME", "BIT": "TINYINT(1)",
        "NVARCHAR(MAX)": "LONGTEXT", "DECIMAL(18,2)": "DECIMAL(18,2)"
    }

    def _mysql_type(col):
        raw = get_sql_type(col, df)
        return TYPE_MAP.get(raw, "LONGTEXT")

    if action == "overwrite":
        try:
            cursor.execute(f"DROP TABLE IF EXISTS {full}")
            col_defs = ", ".join([f"`{c}` {_mysql_type(c)}" for c in df.columns])
            cursor.execute(
                f"CREATE TABLE {full} (`id` INT AUTO_INCREMENT PRIMARY KEY, {col_defs})"
            )
            st.session_state.mysql_connection.commit()
        except MySQLError as e:
            st.error(f"MySQL create error: {e}")
            return False

    if action == "overwrite" or action == "append":
        # For overwrite, table already created; for append, directly insert
        cols_str = ", ".join([f"`{c}`" for c in df.columns])
        placeholders = ", ".join(["%s"] * len(df.columns))
        insert_sql = f"INSERT INTO {full} ({cols_str}) VALUES ({placeholders})"
    elif action == "upsert":
        if not key_columns:
            st.error("Upsert requires key column(s).")
            return False
        has_unique, existing_indexes = mysql_key_columns_match_unique_index(
            key_columns, table, database
        )
        if not has_unique:
            idx_desc = ", ".join(
                [f"({', '.join(idx)})" for idx in existing_indexes]
            ) or "(none — only non-unique columns)"
            st.error(
                "Upsert cannot merge rows: the selected key column(s) do not match any "
                "UNIQUE or PRIMARY KEY on this table. MySQL will insert a new row every time.\n\n"
                f"Selected keys: `{'`, `'.join(key_columns)}`\n"
                f"Table unique indexes: {idx_desc}\n\n"
                "If this table was created with **Overwrite**, it only has a primary key on `id`. "
                "Add a UNIQUE index on your business key, e.g.:\n"
                f"`ALTER TABLE {full} ADD UNIQUE INDEX uk_business (`{'`, `'.join(key_columns)}`);`"
            )
            return False
        original_len = len(df)
        df = df.drop_duplicates(subset=key_columns, keep="last").reset_index(drop=True)
        dropped = original_len - len(df)
        if dropped > 0:
            st.warning(
                f"⚠️ {dropped:,} duplicate row(s) removed from the upload on key column(s) "
                f"`{'`, `'.join(key_columns)}` before upsert. The last row per key was kept."
            )
        cols_str = ", ".join([f"`{c}`" for c in df.columns])
        placeholders = ", ".join(["%s"] * len(df.columns))
        if update_column:
            update_cols = [update_column]
        else:
            update_cols = [c for c in df.columns if c not in key_columns]
        if not update_cols:
            noop_col = key_columns[0]
            update_parts = [f"`{noop_col}` = VALUES(`{noop_col}`)"]
        else:
            update_parts = [f"`{c}` = VALUES(`{c}`)" for c in update_cols]
        update_str = ", ".join(update_parts)
        insert_sql = f"INSERT INTO {full} ({cols_str}) VALUES ({placeholders}) " \
                     f"ON DUPLICATE KEY UPDATE {update_str}"
    else:
        st.error(f"Unknown action: {action}")
        return False

    df_clean = _coerce_df_for_insert(df)
    total = len(df_clean)
    progress_bar = st.progress(0)
    status = st.empty()

    try:
        for start in range(0, total, batch_size):
            end = min(start + batch_size, total)
            batch = [
                tuple(row)
                for row in df_clean.iloc[start:end].itertuples(index=False, name=None)
            ]
            cursor.executemany(insert_sql, batch)
            st.session_state.mysql_connection.commit()
            progress_bar.progress(end / total)
            status.text(f"Inserting: {end}/{total} rows")
        progress_bar.empty()
        status.empty()
        action_word = {
            "overwrite": "inserted into",
            "append": "appended to",
            "upsert": "upserted into"
        }.get(action, "processed")
        st.success(f"✅ MySQL: {total} rows {action_word} {full}")
        st.toast("✅ MySQL insert complete", icon="🐬")
        return True
    except MySQLError as e:
        st.error(f"MySQL insert error: {e}")
        return False


# ── DATA LOADING WITH CACHING & SHEET HANDLING ─────────────────────────────
@st.cache_data(ttl=3600, show_spinner="Loading file...")
def load_csv(file):
    return pd.read_csv(file)

@st.cache_data(ttl=3600, show_spinner="Loading Excel sheet...")
def load_excel_sheet(file_bytes, sheet_name):
    return pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name)

def load_uploaded_file(uploaded_file, sheet_name=None):
    try:
        file_extension = uploaded_file.name.split('.')[-1].lower()
        if file_extension == 'csv':
            df = load_csv(uploaded_file)
            st.session_state.file_type = 'CSV'
            st.session_state.excel_sheets = []
        elif file_extension in ['xlsx', 'xls']:
            if sheet_name is None:
                excel_file = pd.ExcelFile(uploaded_file)
                st.session_state.excel_sheets = excel_file.sheet_names
                st.session_state.excel_file_bytes = uploaded_file.getvalue()
                sheet_name = st.session_state.excel_sheets[0]
                st.session_state.selected_sheet = sheet_name
            else:
                excel_file = pd.ExcelFile(st.session_state.excel_file_bytes)
            df = load_excel_sheet(st.session_state.excel_file_bytes, sheet_name)
            st.session_state.file_type = 'Excel'
            st.session_state.selected_sheet = sheet_name
        else:
            st.error("Unsupported file type")
            return None

        st.session_state.deleted_row_indices = set()
        st.session_state.col_type_overrides = {}
        st.session_state.cleaned_df = None
        return df
    except Exception as e:
        st.error(f"Error reading file: {e}")
        return None

def get_cleaned_df():
    if st.session_state.csv_data is None:
        return None
    if st.session_state.cleaned_df is None:
        with st.spinner("Applying deletions..."):
            mask = ~st.session_state.csv_data.index.isin(st.session_state.deleted_row_indices)
            st.session_state.cleaned_df = st.session_state.csv_data[mask].reset_index(drop=True)
    return st.session_state.cleaned_df


# ── CONSTANT COLUMN HELPER (WITH TYPE CONVERSION) ───────────────────────────
def apply_constant_columns(df, const_cols):
    if not const_cols:
        return df.copy()

    df_new = df.copy()
    for cc in const_cols:
        col_name = cc["name"]
        raw_value = cc["value"]
        sql_type = cc["sql_type"]

        try:
            if sql_type == "INT":
                value = int(raw_value)
            elif sql_type == "FLOAT":
                value = float(raw_value)
            elif sql_type == "DATE":
                value = pd.to_datetime(raw_value).strftime("%Y-%m-%d")
            else:
                value = str(raw_value)
        except Exception as e:
            st.error(f"Failed to convert constant column '{col_name}' to {sql_type}: {e}")
            st.stop()

        df_new[col_name] = value
    return df_new


# ── SQL TYPE DETERMINATION ──────────────────────────────────────────────────
def infer_sql_type(col, df):
    dtype = str(df[col].dtype)
    if 'int' in dtype:
        return 'INT'
    if 'float' in dtype:
        return 'FLOAT'
    if 'datetime' in dtype:
        return 'DATETIME'
    if 'bool' in dtype:
        return 'BIT'
    return 'NVARCHAR(MAX)'

def get_sql_type(col, df):
    for cc in st.session_state.constant_columns:
        if cc["name"] == col:
            return cc["sql_type"]
    if col in st.session_state.col_type_overrides:
        return st.session_state.col_type_overrides[col]
    return infer_sql_type(col, df)

def _safe_sql_type(raw_type: str) -> str:
    return raw_type.replace("(-1)", "(MAX)")

def _coerce_df_for_insert(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in df.columns:
        sql_t = get_sql_type(col, df)
        if sql_t in ("DATE", "DATETIME"):
            df[col] = pd.to_datetime(df[col], errors="coerce").dt.strftime(
                "%Y-%m-%d" if sql_t == "DATE" else "%Y-%m-%d %H:%M:%S"
            )
        elif df[col].dtype == "object":
            df[col] = df[col].apply(
                lambda x: x.strftime("%Y-%m-%d %H:%M:%S")
                if (pd.notna(x) and hasattr(x, "strftime") and not isinstance(x, str))
                else x
            )
    return df.replace({np.nan: None})

def format_value(val):
    if pd.isna(val):
        return "NULL"
    if isinstance(val, str):
        return f"N'{val.replace(chr(39), chr(39)+chr(39))}'"
    return str(val)

def generate_sql_script(df, table_name, batch_size=1000):
    cols = df.columns.tolist()
    cols_lines = [f"  [{c}] {get_sql_type(c, df)}" for c in cols]
    cols_lines += [
        "  [load_date] DATE DEFAULT GETDATE()",
        "  [load_timestamp] DATETIME DEFAULT GETDATE()"
    ]

    create_sql = f"CREATE TABLE [{table_name}] (\n"
    create_sql += "  [id] INT PRIMARY KEY IDENTITY(1,1),\n"
    create_sql += ",\n".join(cols_lines)
    create_sql += "\n);\nGO"

    cols_str = ", ".join([f"[{c}]" for c in cols])
    total_rows = len(df)
    insert_statements = []

    progress_bar = st.progress(0)
    status_text = st.empty()

    for start in range(0, total_rows, batch_size):
        end = min(start + batch_size, total_rows)
        batch = df.iloc[start:end]
        rows_str = []
        for _, row in batch.iterrows():
            formatted = [format_value(row[c]) for c in cols]
            rows_str.append("(" + ", ".join(formatted) + ")")
        if rows_str:
            values = ",\n  ".join(rows_str)
            insert_stmt = f"INSERT INTO [{table_name}] ({cols_str}) VALUES\n  {values};\nGO"
            insert_statements.append(insert_stmt)

        progress = end / total_rows
        progress_bar.progress(progress)
        status_text.text(f"Generating SQL: {end}/{total_rows} rows")

    progress_bar.empty()
    status_text.empty()
    return create_sql, insert_statements


# ── BULK INSERT & MERGE LOGIC (SQL Server) ───────────────────────────────
def execute_bulk_insert(df, table_name, batch_size=5000, action="overwrite", key_columns=None, update_column=None):
    if not st.session_state.db_connection:
        st.error("Not connected to database")
        return False

    action = action.lower()
    exists = table_exists(table_name)

    if action == "overwrite" or not exists:
        if exists:
            if not drop_table(table_name):
                return False
        create_sql, _ = generate_sql_script(df, table_name, batch_size=100)
        if not execute_sql_script(create_sql):
            return False

        cols = df.columns.tolist()
        placeholders = ", ".join(["?"] * len(cols))
        insert_sql = f"INSERT INTO [{table_name}] ({', '.join([f'[{c}]' for c in cols])}) VALUES ({placeholders})"

        df_clean = _coerce_df_for_insert(df)
        total_rows = len(df_clean)
        progress_bar = st.progress(0)
        status_text = st.empty()
        cursor = st.session_state.db_connection.cursor()
        cursor.fast_executemany = True

        try:
            for batch_start in range(0, total_rows, batch_size):
                batch_end = min(batch_start + batch_size, total_rows)
                batch = df_clean.iloc[batch_start:batch_end].values.tolist()
                cursor.executemany(insert_sql, batch)
                st.session_state.db_connection.commit()
                progress = batch_end / total_rows
                progress_bar.progress(progress)
                status_text.text(f"Inserting: {batch_end}/{total_rows} rows")
            progress_bar.empty()
            status_text.empty()
            st.success(f"✅ Inserted {total_rows} rows into [{table_name}]")
            st.toast(f"✅ Inserted {total_rows} rows into {table_name}", icon="📥")
            return True
        except pyodbc.Error as e:
            st.error(f"Error during insert: {e}")
            return False

    elif action == "append":
        cols = df.columns.tolist()
        placeholders = ", ".join(["?"] * len(cols))
        insert_sql = f"INSERT INTO [{table_name}] ({', '.join([f'[{c}]' for c in cols])}) VALUES ({placeholders})"
        df_clean = _coerce_df_for_insert(df)
        total_rows = len(df_clean)
        progress_bar = st.progress(0)
        status_text = st.empty()
        cursor = st.session_state.db_connection.cursor()
        cursor.fast_executemany = True

        try:
            for batch_start in range(0, total_rows, batch_size):
                batch_end = min(batch_start + batch_size, total_rows)
                batch = df_clean.iloc[batch_start:batch_end].values.tolist()
                cursor.executemany(insert_sql, batch)
                st.session_state.db_connection.commit()
                progress = batch_end / total_rows
                progress_bar.progress(progress)
                status_text.text(f"Appending: {batch_end}/{total_rows} rows")
            progress_bar.empty()
            status_text.empty()
            st.success(f"✅ Appended {total_rows} rows to [{table_name}]")
            st.toast(f"✅ Appended {total_rows} rows to {table_name}", icon="➕")
            return True
        except pyodbc.Error as e:
            st.error(f"Error during append: {e}")
            return False

    elif action == "upsert":
        if not key_columns:
            st.error("⚠️ Please select at least one key column for Upsert.")
            return False
        if not exists:
            st.error("Table does not exist. Please choose 'overwrite' to create it first.")
            return False
        return execute_merge(df, table_name, key_columns, batch_size, update_column)

    else:
        st.error(f"Unknown action: {action}")
        return False


def execute_merge(df: pd.DataFrame, table_name: str, key_columns: list, batch_size: int = 5000, update_column: str = None) -> bool:
    db_col_types = get_table_column_types(table_name)
    if not db_col_types:
        st.error("Could not retrieve column types from the target table.")
        return False

    original_len = len(df)
    df = df.drop_duplicates(subset=key_columns, keep="last").reset_index(drop=True)
    dropped = original_len - len(df)
    if dropped > 0:
        st.warning(
            f"⚠️ {dropped:,} duplicate row(s) removed from source on key column(s) "
            f"`{'`, `'.join(key_columns)}` before merge. Last occurrence of each key was kept."
        )

    safe_name = table_name.replace(" ", "_").replace("[", "").replace("]", "")[:20]
    short_id = str(abs(hash(table_name)))[:8]
    temp_table = f"#tmp_{safe_name}_{short_id}"

    col_defs = []
    for c in df.columns:
        if c in db_col_types:
            col_defs.append(f"[{c}] {_safe_sql_type(db_col_types[c])}")
        else:
            col_defs.append(f"[{c}] {get_sql_type(c, df)}")

    cursor = st.session_state.db_connection.cursor()
    cursor.fast_executemany = False

    create_sql = f"CREATE TABLE {temp_table} ({', '.join(col_defs)});"
    insert_sql = (
        f"INSERT INTO {temp_table} "
        f"({', '.join([f'[{c}]' for c in df.columns])}) "
        f"VALUES ({', '.join(['?'] * len(df.columns))})"
    )

    try:
        cursor.execute(create_sql)

        df_clean = _coerce_df_for_insert(df)
        total_rows = len(df_clean)
        progress_bar = st.progress(0)
        status_text = st.empty()

        for start in range(0, total_rows, batch_size):
            end = min(start + batch_size, total_rows)
            batch = df_clean.iloc[start:end].values.tolist()
            cursor.executemany(insert_sql, batch)
            progress_bar.progress(end / total_rows)
            status_text.text(f"Loading temp table: {end}/{total_rows} rows")

        progress_bar.empty()
        status_text.empty()

        match_cond = " AND ".join([f"target.[{k}] = source.[{k}]" for k in key_columns])
        if update_column:
            update_cols = [update_column]
        else:
            update_cols = [c for c in df.columns if c not in key_columns]
        update_set = ", ".join([f"target.[{c}] = source.[{c}]" for c in update_cols])
        matched_clause = f"WHEN MATCHED THEN UPDATE SET {update_set}" if update_set else ""
        insert_cols = list(df.columns)

        merge_sql = (
            f"; MERGE INTO [{table_name}] AS target\n"
            f"USING {temp_table} AS source\n"
            f"ON ({match_cond})\n"
            f"{matched_clause}\n"
            f"WHEN NOT MATCHED BY TARGET THEN\n"
            f"  INSERT ({', '.join([f'[{c}]' for c in insert_cols])})\n"
            f"  VALUES ({', '.join([f'source.[{c}]' for c in insert_cols])});"
        )

        with st.expander("🔍 Generated MERGE SQL (debug)", expanded=False):
            st.code(merge_sql, language="sql")

        cursor.execute(merge_sql)
        cursor.execute("SELECT @@ROWCOUNT AS affected_rows;")
        row = cursor.fetchone()
        affected = row[0] if row else 0

        st.session_state.db_connection.commit()
        st.success(f"✅ Upsert complete — {affected:,} rows affected.")
        st.toast("✅ Upsert completed successfully", icon="🔄")
        return True

    except pyodbc.Error as e:
        st.error(f"Merge error: {e}")
        with st.expander("❌ SQL that caused the error", expanded=True):
            st.code(create_sql, language="sql")
            if 'merge_sql' in dir():
                st.code(merge_sql, language="sql")
        try:
            st.session_state.db_connection.rollback()
        except Exception:
            pass
        return False

    finally:
        try:
            cursor.execute(
                f"IF OBJECT_ID('tempdb..{temp_table}') IS NOT NULL DROP TABLE {temp_table};"
            )
            st.session_state.db_connection.commit()
        except Exception:
            pass


# ── CALLBACKS ───────────────────────────────────────────────────────────────
def handle_column_deletion(cols_to_drop):
    with st.spinner("Deleting columns..."):
        st.session_state.csv_data = st.session_state.csv_data.drop(columns=cols_to_drop, errors='ignore')
        for c in cols_to_drop:
            st.session_state.col_type_overrides.pop(c, None)
        st.session_state.cleaned_df = None
    st.success(f"✅ Deleted columns: {', '.join(cols_to_drop)}")
    st.toast(f"✅ Deleted columns: {', '.join(cols_to_drop)}", icon="🗑️")
    st.rerun()

def handle_row_number_deletion(row_numbers):
    valid_indices = []
    for row_num in row_numbers:
        idx = row_num - 1
        if 0 <= idx < len(st.session_state.csv_data):
            valid_indices.append(idx)
    if valid_indices:
        with st.spinner("Deleting rows..."):
            st.session_state.deleted_row_indices.update(valid_indices)
            st.session_state.cleaned_df = None
        st.success(f"🗑️ Successfully deleted rows: {', '.join(map(str, row_numbers))}")
        st.toast(f"🗑️ Deleted rows: {', '.join(map(str, row_numbers))}", icon="🗑️")
        st.rerun()
    else:
        st.error("⚠️ Invalid row numbers provided!")

def apply_data_edits(original_full_df, edited_page_df, page_start_idx, page_end_idx):
    original_page = original_full_df.iloc[page_start_idx:page_end_idx].copy()
    for i in range(len(edited_page_df)):
        orig_row = original_page.iloc[i]
        edited_row = edited_page_df.iloc[i]
        for col in original_full_df.columns:
            if col in edited_row.index:
                old_val = orig_row[col]
                new_val = edited_row[col]
                if pd.isna(old_val) and pd.isna(new_val):
                    continue
                if old_val != new_val:
                    absolute_row_idx = page_start_idx + i
                    original_full_df.at[absolute_row_idx, col] = new_val
    return original_full_df


# ── UI Layout ───────────────────────────────────────────────────────────────
st.title("📊 Work Space")


# ── DATABASE CONNECTION SIDEBAR ────────────────────────────────────────────
with st.sidebar:
    st.header("🔌 Database Connection")

    # ── DB Type Selector ──────────────────────────────────────────────────
    db_type = st.radio(
        "Database Type",
        ["SQL Server", "MySQL"],
        horizontal=True,
        key="db_type_radio"
    )
    st.session_state.db_type = db_type
    st.divider()

    # ══════════════════════════════════════════════════════════════════════
    # SQL SERVER (original — untouched)
    # ══════════════════════════════════════════════════════════════════════
    if db_type == "SQL Server":
        connection_method = st.radio("Connection Method:", ["Windows Auth", "SQL Auth"])
        server = st.text_input("Server Name", placeholder="localhost or server.database.windows.net")
        database = st.text_input("Database Name", placeholder="MyDatabase")
        if connection_method == "SQL Auth":
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            use_windows_auth = False
        else:
            username = None
            password = None
            use_windows_auth = True
        available_drivers = get_available_drivers()
        if available_drivers:
            driver = st.selectbox("ODBC Driver", available_drivers)
        else:
            driver = st.text_input("ODBC Driver (manual)", "ODBC Driver 17 for SQL Server")

        col1, col2 = st.columns(2)
        with col1:
            if st.button("🔗 Connect", type="primary", use_container_width=True, key="ss_connect"):
                connect_to_database(server, database, driver, username, password, use_windows_auth)
                st.rerun()
        with col2:
            if st.button("🔓 Disconnect", use_container_width=True, key="ss_disconnect"):
                disconnect_database()
                st.rerun()

        if st.session_state.connected:
            st.success("✅ SQL Server Connected")
        else:
            st.info("⚠️ Not connected")

        st.divider()
        if st.session_state.connected:
            st.subheader("📋 Existing Tables")
            tables = list_existing_tables()
            if tables:
                selected_table = st.selectbox("Select table to view/delete:", tables)
                col1, col2 = st.columns(2)
                with col1:
                    if st.button("👁️ View Schema", key="view_schema"):
                        with st.spinner("Fetching table info..."):
                            try:
                                cursor = st.session_state.db_connection.cursor()
                                cursor.execute(f"SELECT COUNT(*) FROM [{selected_table}]")
                                row_count = cursor.fetchone()[0]
                                columns = get_table_columns(selected_table)
                                col_df = pd.DataFrame(list(columns.items()), columns=["Column", "Data Type"])
                                sample_df = pd.read_sql(f"SELECT TOP 10 * FROM [{selected_table}]", st.session_state.db_connection)
                            except Exception as e:
                                st.error(f"Error fetching table info: {e}")
                                row_count = "N/A"
                                col_df = pd.DataFrame()
                                sample_df = pd.DataFrame()
                        st.markdown(f"**Table:** `{selected_table}`")
                        st.markdown(f"**Row Count:** `{row_count:,}`")
                        st.markdown("**Columns:**")
                        if not col_df.empty:
                            st.dataframe(col_df, hide_index=True, use_container_width=True)
                        else:
                            st.write("No columns retrieved.")
                        st.markdown("**Sample Data (first 10 rows):**")
                        if not sample_df.empty:
                            st.dataframe(sample_df, use_container_width=True, height=300)
                        else:
                            st.write("No data retrieved.")
                with col2:
                    if st.button("🗑️ Delete Table", key="delete_table"):
                        if drop_table(selected_table):
                            st.rerun()
            else:
                st.info("No tables found in database")

    # ══════════════════════════════════════════════════════════════════════
    # MYSQL (new addition)
    # ══════════════════════════════════════════════════════════════════════
    else:
        st.markdown("#### 🐬 MySQL Connection")
        mysql_host = st.text_input("Hostname", value="127.0.0.1", key="mysql_host")
        mysql_port = st.number_input("Port", value=3306, min_value=1, max_value=65535, key="mysql_port")
        mysql_user = st.text_input("Username", value="root", key="mysql_user")
        mysql_pass = st.text_input("Password", type="password", key="mysql_pass")
        mysql_db_input = st.text_input(
            "Default Schema (optional)",
            value=st.session_state.get("mysql_selected_db", ""),
            placeholder="Leave blank to select after connecting",
            key="mysql_db_input"
        )

        col1, col2 = st.columns(2)
        with col1:
            if st.button("🔗 Connect", type="primary", use_container_width=True, key="mysql_connect"):
                connect_mysql(mysql_host, mysql_port, mysql_db_input, mysql_user, mysql_pass)
                st.rerun()
        with col2:
            if st.button("🔓 Disconnect", use_container_width=True, key="mysql_disconnect"):
                disconnect_mysql()
                st.rerun()

        if st.session_state.mysql_connected:
            st.success("✅ MySQL Connected")
            st.divider()
            st.subheader("📋 MySQL Databases")
            mysql_dbs = mysql_list_databases()
            if mysql_dbs:
                selected_mysql_db = st.selectbox("Select Database", mysql_dbs, key="mysql_db_picker")
                st.session_state.mysql_selected_db = selected_mysql_db

                mysql_tables = mysql_list_tables(selected_mysql_db)
                if mysql_tables:
                    selected_mysql_table = st.selectbox("Select Table", mysql_tables, key="mysql_table_picker")
                    col1, col2 = st.columns(2)
                    with col1:
                        if st.button("👁️ View Schema", key="mysql_view_schema"):
                            cols = mysql_get_columns(selected_mysql_table, selected_mysql_db)
                            col_df = pd.DataFrame(list(cols.items()), columns=["Column", "Type"])
                            try:
                                cur = st.session_state.mysql_connection.cursor()
                                cur.execute(
                                    f"SELECT COUNT(*) FROM `{selected_mysql_db}`.`{selected_mysql_table}`"
                                )
                                row_count = cur.fetchone()[0]
                            except Exception:
                                row_count = "N/A"
                            st.markdown(
                                f"**Table:** `{selected_mysql_table}` | **Rows:** `{row_count}`"
                            )
                            st.dataframe(col_df, hide_index=True, use_container_width=True)
                            try:
                                sample = pd.read_sql(
                                    f"SELECT * FROM `{selected_mysql_db}`.`{selected_mysql_table}` LIMIT 10",
                                    st.session_state.mysql_connection
                                )
                                st.dataframe(sample, use_container_width=True, height=250)
                            except Exception:
                                pass
                    with col2:
                        if st.button("🗑️ Drop Table", key="mysql_drop_table"):
                            try:
                                cur = st.session_state.mysql_connection.cursor()
                                cur.execute(
                                    f"DROP TABLE `{selected_mysql_db}`.`{selected_mysql_table}`"
                                )
                                st.session_state.mysql_connection.commit()
                                st.success(f"✅ Table `{selected_mysql_table}` dropped")
                                st.toast("✅ Table dropped", icon="🗑️")
                                st.rerun()
                            except MySQLError as e:
                                st.error(f"Error: {e}")
                else:
                    st.info(f"No tables in `{selected_mysql_db}`")
        else:
            st.info("⚠️ Not connected to MySQL")


# ── MAIN TABS ──────────────────────────────────────────────────────────────
main_tab, tenders_tab = st.tabs(["🚀 CSV & SSMS", "Tenders Bid"])

with main_tab:
    selected_subtab = st.radio(
        "Sub Navigation",
        ["📁 Upload", "📊 Preview & Clean", "📝 SSMS SQL Output", "🔍 Query Runner"],
        horizontal=True,
        label_visibility="collapsed"
    )
    st.divider()

    # ── UPLOAD ─────────────────────────────────────────────────────────────
    if selected_subtab == "📁 Upload":
        st.header("📁 Upload CSV or Excel File")
        uploaded_file = st.file_uploader("Upload CSV or Excel", type=['csv', 'xlsx', 'xls'])
        if uploaded_file:
            file_size_mb = len(uploaded_file.getvalue()) / (1024 * 1024)
            if file_size_mb > 100:
                st.warning(
                    f"⚠️ File size is {file_size_mb:.2f} MB. Processing large files may be slow."
                )

            if (st.session_state.last_uploaded_file != uploaded_file.name) or st.session_state.csv_data is None:
                with st.spinner("Loading file..."):
                    df = load_uploaded_file(uploaded_file)
                    if df is not None:
                        st.session_state.csv_data = df
                        st.session_state.last_uploaded_file = uploaded_file.name
                        st.toast(f"✅ File '{uploaded_file.name}' loaded successfully", icon="📂")
                        st.rerun()
            else:
                df = st.session_state.csv_data

                if st.session_state.file_type == 'Excel' and len(st.session_state.excel_sheets) > 1:
                    new_sheet = st.selectbox(
                        "Select sheet to load:",
                        options=st.session_state.excel_sheets,
                        index=st.session_state.excel_sheets.index(st.session_state.selected_sheet)
                    )
                    if new_sheet != st.session_state.selected_sheet:
                        with st.spinner(f"Loading sheet '{new_sheet}'..."):
                            df_new = load_uploaded_file(uploaded_file, sheet_name=new_sheet)
                            if df_new is not None:
                                st.session_state.csv_data = df_new
                                st.rerun()

                st.divider()
                st.markdown("### 📊 File Information")
                col1, col2, col3, col4 = st.columns(4)
                with col1:
                    st.metric("File Type", st.session_state.file_type)
                with col2:
                    st.metric("Rows", f"{len(df):,}")
                with col3:
                    st.metric("Columns", len(df.columns))
                with col4:
                    st.metric("File Size", f"{file_size_mb:.2f} MB")
                st.divider()
                st.markdown("### 📋 Column Overview")
                col_info = pd.DataFrame({
                    'Column': df.columns,
                    'Data Type': df.dtypes.astype(str),
                    'Non-Null Count': df.count(),
                    'Null Count': df.isnull().sum()
                })
                st.dataframe(col_info, use_container_width=True, hide_index=True)
                st.divider()
                st.markdown("### 👀 Data Preview")
                preview_rows = st.slider("Preview rows:", 1, min(100, len(df)), 5)
                st.dataframe(df.head(preview_rows), use_container_width=True, height=300)
        else:
            st.info("👆 Upload a CSV or Excel file to get started")

    # ── PREVIEW & CLEAN ────────────────────────────────────────────────────
    elif selected_subtab == "📊 Preview & Clean":
        if st.session_state.csv_data is not None:
            df = st.session_state.csv_data
            cleaned_df = get_cleaned_df()
            if cleaned_df is None:
                cleaned_df = df

            st.subheader("🛠️ Column Management")
            c_to_del = []
            c_grid = st.columns(4)
            for i, col in enumerate(df.columns):
                with c_grid[i % 4]:
                    st.markdown(f"**`[{col}]`**")
                    current_type = st.session_state.col_type_overrides.get(col, infer_sql_type(col, df))
                    sql_type_options = ["NVARCHAR(MAX)", "INT", "FLOAT", "DATE", "DATETIME", "BIT", "DECIMAL(18,2)"]
                    default_idx = sql_type_options.index(current_type) if current_type in sql_type_options else 0
                    new_type = st.selectbox(
                        "Type", sql_type_options,
                        index=default_idx,
                        key=f"t_{col}", label_visibility="collapsed"
                    )
                    if new_type != current_type:
                        st.session_state.col_type_overrides[col] = new_type
                    if st.checkbox("Delete", key=f"d_{col}"):
                        c_to_del.append(col)
                    st.write("---")
            if c_to_del:
                if st.button("Confirm Column Deletion", on_click=handle_column_deletion, args=(c_to_del,), type="primary"):
                    pass

            st.divider()
            st.subheader("📋 Row Management")
            st.markdown("#### Delete Rows by Row Number")
            col_delete_input, col_delete_btn = st.columns([3, 1])
            with col_delete_input:
                row_input = st.text_input(
                    "Enter row numbers to delete (comma-separated, e.g., 1,3,5)",
                    placeholder="e.g., 1,5,10",
                    key="row_number_input"
                )
            with col_delete_btn:
                if st.button("Delete by Row #", key="delete_by_number_btn", type="primary"):
                    if row_input.strip():
                        try:
                            row_numbers = [int(x.strip()) for x in row_input.split(",")]
                            handle_row_number_deletion(row_numbers)
                        except ValueError:
                            st.error("❌ Invalid input! Please enter numbers separated by commas.")
                    else:
                        st.warning("⚠️ Please enter at least one row number!")

            st.markdown("---")
            st.markdown("#### 📊 Full Data Preview with Pagination")
            col_stats1, col_stats2, col_stats3, col_stats4 = st.columns(4)
            with col_stats1:
                st.metric("Total Rows", f"{len(df):,}")
            with col_stats2:
                st.metric("Deleted Rows", len(st.session_state.deleted_row_indices))
            with col_stats3:
                st.metric("Active Rows", f"{len(cleaned_df):,}")
            with col_stats4:
                st.metric("Columns", len(cleaned_df.columns))
            st.divider()

            rows_per_page = st.selectbox(
                "Rows per page:",
                [50, 100, 250, 500, 1000],
                index=[50, 100, 250, 500, 1000].index(st.session_state.rows_per_page),
                key="rows_per_page_select"
            )
            st.session_state.rows_per_page = rows_per_page

            total_pages = (len(cleaned_df) + rows_per_page - 1) // rows_per_page
            col_page1, col_page2, col_page3 = st.columns([1, 2, 1])
            with col_page1:
                if st.button("⬅️ Previous", key="prev_page", use_container_width=True):
                    st.session_state.current_page = max(0, st.session_state.current_page - 1)
                    st.rerun()
            with col_page2:
                page_input = st.number_input(
                    "Go to page:",
                    min_value=1,
                    max_value=max(1, total_pages),
                    value=st.session_state.current_page + 1,
                    key="page_input"
                )
                st.session_state.current_page = page_input - 1
            with col_page3:
                if st.button("Next ➡️", key="next_page", use_container_width=True):
                    st.session_state.current_page = min(total_pages - 1, st.session_state.current_page + 1)
                    st.rerun()
            st.caption(
                f"📄 Page {st.session_state.current_page + 1} of {total_pages} | Total: {len(cleaned_df):,} rows"
            )

            start_idx = st.session_state.current_page * rows_per_page
            end_idx = min(start_idx + rows_per_page, len(cleaned_df))
            page_df = cleaned_df.iloc[start_idx:end_idx].copy()
            display_df = page_df.copy()
            display_df.insert(0, "Row #", range(start_idx + 1, end_idx + 1))

            dynamic_height = min(800, max(300, len(display_df) * 35 + 100))
            st.dataframe(display_df, use_container_width=True, height=dynamic_height)

            st.divider()
            st.markdown("#### 📥 Download & View Options")
            col_download1, col_download2 = st.columns(2)
            with col_download1:
                if st.checkbox("🔍 Show All Rows at Once (may be slow)"):
                    st.warning(f"⚠️ Loading all {len(cleaned_df):,} rows. This may take a moment...")
                    display_all_df = cleaned_df.copy()
                    display_all_df.insert(0, "Row #", range(1, len(display_all_df) + 1))
                    st.dataframe(display_all_df, use_container_width=True, height=800)
            with col_download2:
                csv_data = display_df.to_csv(index=False)
                st.download_button(
                    "⬇️ Download Current Page as CSV",
                    csv_data,
                    file_name=f"page_{st.session_state.current_page + 1}.csv",
                    mime="text/csv",
                    key="download_page_csv"
                )
            st.divider()
            full_csv = cleaned_df.copy()
            full_csv.insert(0, "Row #", range(1, len(full_csv) + 1))
            full_csv_data = full_csv.to_csv(index=False)
            st.download_button(
                "⬇️ Download ALL Cleaned Data as CSV",
                full_csv_data,
                file_name="all_cleaned_data.csv",
                mime="text/csv",
                type="primary",
                use_container_width=True,
                key="download_all_csv"
            )

            st.divider()
            with st.expander("✏️ Edit Original Data (CSV/Excel)", expanded=False):
                st.markdown("Edit cells directly in the table below. Changes are applied to the **original loaded data**.")
                orig_df = st.session_state.csv_data.copy()
                total_orig_pages = (len(orig_df) + rows_per_page - 1) // rows_per_page
                if 'edit_page' not in st.session_state:
                    st.session_state.edit_page = 0
                col_edit_prev, col_edit_page, col_edit_next = st.columns([1, 2, 1])
                with col_edit_prev:
                    if st.button("◀ Previous", key="edit_prev"):
                        st.session_state.edit_page = max(0, st.session_state.edit_page - 1)
                        st.rerun()
                with col_edit_page:
                    st.caption(f"Page {st.session_state.edit_page+1} of {max(1,total_orig_pages)}")
                with col_edit_next:
                    if st.button("Next ▶", key="edit_next"):
                        st.session_state.edit_page = min(total_orig_pages-1, st.session_state.edit_page + 1)
                        st.rerun()
                edit_start = st.session_state.edit_page * rows_per_page
                edit_end = min(edit_start + rows_per_page, len(orig_df))
                edit_page_df = orig_df.iloc[edit_start:edit_end].copy()
                edited_df = st.data_editor(
                    edit_page_df,
                    use_container_width=True,
                    key=f"data_editor_{st.session_state.edit_page}",
                    num_rows="dynamic"
                )
                if st.button("💾 Save Edits", type="primary"):
                    new_full_df = apply_data_edits(
                        st.session_state.csv_data.copy(),
                        edited_df,
                        edit_start,
                        edit_end
                    )
                    st.session_state.csv_data = new_full_df
                    st.session_state.cleaned_df = None
                    st.success("✅ Changes saved! The cleaned view has been updated.")
                    st.toast("✅ Data edited successfully", icon="✏️")
                    st.rerun()
        else:
            st.info("📁 Upload a CSV file in the 'Upload' tab to get started.")

    # ── SSMS SQL OUTPUT ────────────────────────────────────────────────────
    elif selected_subtab == "📝 SSMS SQL Output":
        if st.session_state.csv_data is not None:
            cleaned_df = get_cleaned_df()
            if cleaned_df is None:
                cleaned_df = st.session_state.csv_data

            st.subheader("📌 Constant Columns")
            with st.expander("➕ Define Additional Fixed Columns", expanded=False):
                st.markdown("Columns that are **not** in the file but should be added to all rows.")
                if st.session_state.constant_columns:
                    for idx, col_def in enumerate(st.session_state.constant_columns):
                        cols = st.columns([3, 2, 3, 1])
                        with cols[0]:
                            st.text_input("Name", value=col_def["name"], key=f"cc_name_{idx}", disabled=True)
                        with cols[1]:
                            st.text_input("Type", value=col_def["sql_type"], key=f"cc_type_{idx}", disabled=True)
                        with cols[2]:
                            st.text_input("Value", value=col_def["value"], key=f"cc_val_{idx}", disabled=True)
                        with cols[3]:
                            if st.button("🗑️", key=f"cc_del_{idx}"):
                                st.session_state.constant_columns.pop(idx)
                                st.rerun()
                else:
                    st.info("No constant columns defined yet.")
                st.divider()
                with st.form("add_const_col_form", clear_on_submit=True):
                    new_name = st.text_input("Column Name", placeholder="e.g., Source")
                    new_type = st.selectbox(
                        "Data Type",
                        ["NVARCHAR(MAX)", "INT", "FLOAT", "DATE", "DATETIME", "BIT", "DECIMAL(18,2)"]
                    )
                    new_value = st.text_input("Constant Value", placeholder="e.g., WebApp or 2026-01-01")
                    submitted = st.form_submit_button("Add Column")
                    if submitted:
                        file_cols = st.session_state.csv_data.columns.tolist()
                        existing_names = [c["name"] for c in st.session_state.constant_columns] + file_cols
                        if not new_name:
                            st.error("Column name cannot be empty.")
                        elif new_name in existing_names:
                            st.error(f"Column name '{new_name}' already exists.")
                        elif not new_value:
                            st.error("Constant value cannot be empty.")
                        else:
                            try:
                                if new_type == "INT":
                                    int(new_value)
                                elif new_type == "FLOAT":
                                    float(new_value)
                                elif new_type in ("DATE", "DATETIME"):
                                    pd.to_datetime(new_value)
                            except Exception as e:
                                st.error(f"Value '{new_value}' cannot be converted to {new_type}: {e}")
                                st.stop()
                            st.session_state.constant_columns.append({
                                "name": new_name,
                                "sql_type": new_type,
                                "value": new_value
                            })
                            st.success(f"Added constant column '{new_name}'")
                            st.rerun()

            final_df = apply_constant_columns(cleaned_df, st.session_state.constant_columns)

            st.divider()
            st.subheader("📋 Data Summary")
            col1, col2, col3 = st.columns(3)
            with col1:
                st.metric("Total Columns (final)", len(final_df.columns))
            with col2:
                st.metric("Total Rows (after deletions)", len(final_df))
            with col3:
                st.metric("Constant Columns", len(st.session_state.constant_columns))

            st.divider()

            # ── Import Settings ─────────────────────────────────────────────
            st.subheader("⚙️ Import Settings")

            # DB target selector
            import_target = st.radio(
                "Import Target",
                ["SQL Server", "MySQL"],
                horizontal=True,
                key="import_target_radio"
            )

            # Initialize key_columns and target_up for all paths
            key_cols = []
            target_up = None

            # Target table input – different logic for MySQL Append/Upsert
            if import_target == "MySQL" and st.session_state.mysql_connected:
                mysql_db_target = st.session_state.get("mysql_selected_db", "")
                mysql_existing_tables = mysql_list_tables(mysql_db_target) if mysql_db_target else []
                action = st.radio(
                    "Import Action",
                    ["Overwrite", "Append", "Upsert"],
                    horizontal=True,
                    help="Overwrite: drop & recreate. Append: insert rows. Upsert: merge on key columns.",
                    key="mysql_action_radio"
                )
                # Show table picker for Append and Upsert; text input for Overwrite
                if action in ["Append", "Upsert"]:
                    if mysql_existing_tables:
                        t_name = st.selectbox("Target Table", mysql_existing_tables, key="mysql_target_table_select")
                    else:
                        st.error("No existing tables in the selected MySQL database. Cannot Append/Upsert.")
                        t_name = ""
                else:  # Overwrite
                    t_name = st.text_input("Target Table Name", value="MyTable", key="mysql_tname_input")
            else:
                # SQL Server or MySQL not connected -> use text input for all
                c1, c2 = st.columns(2)
                with c1:
                    t_name = st.text_input("Target Table Name", value="MyTable", key="generic_tname")
                with c2:
                    batch_size = st.number_input(
                        "Batch Size", min_value=100, max_value=50000, value=5000, step=500,
                        key="generic_batch_size"
                    )
                action = st.radio(
                    "Import Action",
                    ["Overwrite", "Append", "Upsert"],
                    horizontal=True,
                    help="Overwrite: drop & recreate. Append: insert rows. Upsert: merge on key columns.",
                    key="ss_action_radio"
                )

            if import_target != "MySQL" or not st.session_state.mysql_connected:
                # For SQL Server case, we may need batch_size widget
                if 'batch_size' not in locals():
                    batch_size = st.number_input(
                        "Batch Size", min_value=100, max_value=50000, value=5000, step=500,
                        key="batch_size_fallback"
                    )

            # Upsert configuration for SQL Server
            if action == "Upsert" and import_target == "SQL Server":
                if not st.session_state.connected:
                    st.error("⚠️ Database connection required for Upsert.")
                elif not table_exists(t_name):
                    st.warning(f"Table **{t_name}** does not exist yet. Consider using Overwrite first.")
                else:
                    st.markdown("#### Upsert Configuration")
                    u1, u2 = st.columns(2)
                    with u1:
                        key_cols = st.multiselect(
                            "🔑 Key Column(s) — used to match existing rows",
                            final_df.columns.tolist(),
                            key="ss_upsert_key"
                        )
                    with u2:
                        non_key = [c for c in final_df.columns if c not in key_cols]
                        target_up_choice = st.selectbox(
                            "🎯 Column to Update",
                            ["[All non-key columns]"] + non_key,
                            key="ss_upsert_update"
                        )
                    target_up = None if target_up_choice == "[All non-key columns]" else target_up_choice
                    if key_cols:
                        preview_cols = key_cols + ([target_up] if target_up else non_key)
                        st.caption(f"Columns included in merge: `{'`, `'.join(preview_cols)}`")

            # Upsert configuration for MySQL
            if action == "Upsert" and import_target == "MySQL":
                if not st.session_state.mysql_connected:
                    st.error("⚠️ MySQL connection required for Upsert.")
                elif not t_name:   # in case table picker returned empty
                    st.error("Please select an existing target table.")
                else:
                    st.markdown("#### Upsert Configuration (MySQL)")
                    # Check if table actually exists in the selected database
                    mysql_db_target = st.session_state.get("mysql_selected_db", "")
                    if mysql_db_target and t_name not in mysql_list_tables(mysql_db_target):
                        st.warning(f"Table `{t_name}` does not exist in `{mysql_db_target}`. Upsert requires an existing table with a unique key.")
                    u1, u2 = st.columns(2)
                    with u1:
                        key_cols = st.multiselect(
                            "🔑 Key Column(s) — must match a UNIQUE key in the table",
                            final_df.columns.tolist(),
                            key="mysql_upsert_key"
                        )
                    with u2:
                        non_key = [c for c in final_df.columns if c not in key_cols]
                        target_up_choice = st.selectbox(
                            "🎯 Column to Update (or all non-key)",
                            ["[All non-key columns]"] + non_key,
                            key="mysql_upsert_update"
                        )
                    target_up = None if target_up_choice == "[All non-key columns]" else target_up_choice
                    if key_cols and mysql_db_target and t_name in (mysql_list_tables(mysql_db_target) or []):
                        ok, table_indexes = mysql_key_columns_match_unique_index(
                            key_cols, t_name, mysql_db_target
                        )
                        if ok:
                            st.success(
                                "Key column(s) match a UNIQUE/PRIMARY index on the table — "
                                "duplicate keys will update existing rows."
                            )
                        else:
                            idx_desc = ", ".join(
                                [f"({', '.join(idx)})" for idx in table_indexes]
                            ) or "none (no unique constraints on business columns)"
                            st.warning(
                                f"Selected key column(s) do **not** match a UNIQUE/PRIMARY index on "
                                f"`{t_name}`. Upsert will keep inserting duplicate rows. "
                                f"Table indexes: {idx_desc}. "
                                "Tables created with **Overwrite** only have `id` as primary key — "
                                "add a UNIQUE index on your business key before upserting."
                            )

            st.divider()

            with st.expander("🔎 Column → SQL Type mapping", expanded=False):
                mapping = {c: get_sql_type(c, final_df) for c in final_df.columns}
                st.dataframe(
                    pd.DataFrame(list(mapping.items()), columns=["Column", "SQL Type"]),
                    use_container_width=True,
                )

            if st.button("🚀 Execute Import", type="primary", use_container_width=True):
                if import_target == "SQL Server":
                    if not st.session_state.connected:
                        st.error("⚠️ Connect to a SQL Server database first.")
                    elif not t_name.strip():
                        st.error("⚠️ Enter a target table name.")
                    else:
                        execute_bulk_insert(
                            final_df,
                            t_name.strip(),
                            batch_size=int(batch_size),
                            action=action.lower(),
                            key_columns=key_cols if key_cols else None,
                            update_column=target_up,
                        )
                else:
                    # MySQL import
                    if not st.session_state.mysql_connected:
                        st.error("⚠️ Connect to a MySQL database first.")
                    elif not t_name.strip():
                        st.error("⚠️ Enter / select a target table name.")
                    else:
                        mysql_db_target = st.session_state.get("mysql_selected_db", "")
                        if action.lower() == "upsert" and not key_cols:
                            st.error("⚠️ Upsert requires at least one key column.")
                        else:
                            mysql_bulk_insert(
                                final_df,
                                t_name.strip(),
                                database=mysql_db_target if mysql_db_target else None,
                                action=action.lower(),
                                batch_size=int(batch_size) if 'batch_size' in locals() else 5000,
                                key_columns=key_cols if key_cols else None,
                                update_column=target_up,
                            )
        else:
            st.info("📁 Upload a CSV file in the 'Upload' tab to get started.")

    # ── QUERY RUNNER ────────────────────────────────────────────────────────
    elif selected_subtab == "🔍 Query Runner":
        st.header("🔍 Query Runner")

        query_db_type = st.radio(
            "Query Target",
            ["SQL Server", "MySQL"],
            horizontal=True,
            key="query_runner_type"
        )

        # ══════════════════════════════════════════════════════════════════
        # SQL SERVER QUERY RUNNER (original — untouched)
        # ══════════════════════════════════════════════════════════════════
        if query_db_type == "SQL Server":
            if not st.session_state.connected:
                st.warning("⚠️ Please connect to a SQL Server database using the sidebar first.")
            else:
                def quote_identifier(name: str) -> str:
                    return "[" + name.replace("]", "]]") + "]"

                @st.cache_data(ttl=60, show_spinner=False)
                def get_databases():
                    try:
                        cursor = st.session_state.db_connection.cursor()
                        cursor.execute("SELECT name FROM sys.databases ORDER BY name")
                        return [row[0] for row in cursor.fetchall()]
                    except Exception:
                        return []

                @st.cache_data(ttl=60, show_spinner=False)
                def get_schemas(database):
                    try:
                        cursor = st.session_state.db_connection.cursor()
                        cursor.execute(
                            f"SELECT SCHEMA_NAME FROM {quote_identifier(database)}.INFORMATION_SCHEMA.SCHEMATA ORDER BY SCHEMA_NAME"
                        )
                        return [row[0] for row in cursor.fetchall()]
                    except Exception:
                        return ["dbo"]

                @st.cache_data(ttl=60, show_spinner=False)
                def get_tables(database, schema):
                    try:
                        cursor = st.session_state.db_connection.cursor()
                        query = f"""
                            SELECT 
                                TABLE_NAME,
                                (SELECT SUM(rows) FROM {quote_identifier(database)}.sys.partitions 
                                 WHERE object_id = OBJECT_ID(QUOTENAME('{database}') + '.' + QUOTENAME('{schema}') + '.' + QUOTENAME(TABLE_NAME))
                                   AND index_id IN (0,1)) AS row_count
                            FROM {quote_identifier(database)}.INFORMATION_SCHEMA.TABLES 
                            WHERE TABLE_TYPE = 'BASE TABLE' AND TABLE_SCHEMA = ?
                            ORDER BY TABLE_NAME
                        """
                        cursor.execute(query, (schema,))
                        return [(row[0], row[1] or 0) for row in cursor.fetchall()]
                    except Exception as e:
                        st.error(f"Error fetching tables: {e}")
                        return []

                @st.cache_data(ttl=60, show_spinner=False)
                def get_columns(database, schema, table):
                    try:
                        cursor = st.session_state.db_connection.cursor()
                        cursor.execute(f"""
                            SELECT COLUMN_NAME, DATA_TYPE, IS_NULLABLE
                            FROM {quote_identifier(database)}.INFORMATION_SCHEMA.COLUMNS
                            WHERE TABLE_SCHEMA = ? AND TABLE_NAME = ?
                            ORDER BY ORDINAL_POSITION
                        """, (schema, table))
                        return [(row[0], row[1], row[2]) for row in cursor.fetchall()]
                    except Exception:
                        return []

                col_left, col_right = st.columns([1, 2])

                with col_left:
                    st.subheader("📁 Object Explorer")
                    databases = get_databases()
                    if not databases:
                        st.warning("No databases found or insufficient permissions.")
                    else:
                        selected_db = st.selectbox("Database", databases, key="oe_db")
                        schemas = get_schemas(selected_db)
                        selected_schema = st.selectbox("Schema", schemas, key="oe_schema")

                        if st.button("🔄 Refresh Tables", use_container_width=True):
                            st.cache_data.clear()
                            st.rerun()

                        tables = get_tables(selected_db, selected_schema)
                        if tables:
                            table_options = [f"{t[0]}  ({t[1]:,} rows)" for t in tables]
                            selected_table_display = st.selectbox("Tables", table_options, key="oe_table")
                            if selected_table_display:
                                table_name = selected_table_display.split("  (")[0]

                                with st.expander(f"📋 Columns of [{table_name}]", expanded=False):
                                    cols = get_columns(selected_db, selected_schema, table_name)
                                    if cols:
                                        col_df = pd.DataFrame(cols, columns=["Column", "Type", "Nullable"])
                                        st.dataframe(col_df, hide_index=True, use_container_width=True)
                                    else:
                                        st.info("No columns information.")

                                col1, col2, col3 = st.columns(3)
                                with col1:
                                    if st.button("📄 SELECT TOP 100", use_container_width=True, key="btn_top100"):
                                        full_name = f"{quote_identifier(selected_db)}.{quote_identifier(selected_schema)}.{quote_identifier(table_name)}"
                                        st.session_state.sql_query = f"SELECT TOP 100 * FROM {full_name}"
                                        st.session_state.current_query_db = selected_db
                                        st.rerun()
                                with col2:
                                    if st.button("🔢 SELECT COUNT(*)", use_container_width=True, key="btn_count"):
                                        full_name = f"{quote_identifier(selected_db)}.{quote_identifier(selected_schema)}.{quote_identifier(table_name)}"
                                        st.session_state.sql_query = f"SELECT COUNT(*) AS TotalRows FROM {full_name}"
                                        st.session_state.current_query_db = selected_db
                                        st.rerun()
                                with col3:
                                    if st.button("✏️ Generate Script", use_container_width=True, key="btn_script"):
                                        cols = get_columns(selected_db, selected_schema, table_name)
                                        col_defs = ",\n    ".join(
                                            [f"[{c[0]}] {c[1]}" + (" NULL" if c[2] == 'YES' else " NOT NULL") for c in cols]
                                        )
                                        script = (
                                            f"CREATE TABLE {quote_identifier(selected_db)}."
                                            f"{quote_identifier(selected_schema)}."
                                            f"{quote_identifier(table_name)} (\n    {col_defs}\n)"
                                        )
                                        st.session_state.sql_query = script
                                        st.session_state.current_query_db = selected_db
                                        st.rerun()
                        else:
                            st.info(f"No tables in {selected_db}.{selected_schema}")

                with col_right:
                    st.subheader("📝 Query Editor")

                    if "current_query_db" not in st.session_state:
                        st.session_state.current_query_db = selected_db if 'selected_db' in locals() else ""
                    if "sql_query" not in st.session_state:
                        st.session_state.sql_query = ""

                    st.caption(f"⚡ Executing against database: **{st.session_state.current_query_db}**")

                    query = st.text_area(
                        "SQL",
                        value=st.session_state.sql_query,
                        height=200,
                        placeholder="Write your SQL query here...",
                        key="query_editor"
                    )
                    st.session_state.sql_query = query

                    col_exec, col_limit, col_export = st.columns([1, 1, 1])
                    with col_exec:
                        execute_btn = st.button("▶️ Execute", type="primary", use_container_width=True)
                    with col_limit:
                        max_rows = st.number_input(
                            "Max rows", min_value=100, max_value=100000,
                            value=10000, step=500, key="max_rows"
                        )
                    with col_export:
                        export_placeholder = st.empty()

                    st.divider()
                    st.subheader("📊 Results")

                    if execute_btn and query.strip():
                        with st.spinner("Executing query..."):
                            start_time = datetime.now()
                            try:
                                cursor = st.session_state.db_connection.cursor()
                                if st.session_state.current_query_db:
                                    cursor.execute(f"USE {quote_identifier(st.session_state.current_query_db)}")
                                cursor.execute(query)
                                if cursor.description:
                                    rows = cursor.fetchmany(max_rows + 1)
                                    columns = [col[0] for col in cursor.description]
                                    total_fetched = len(rows)
                                    truncated = total_fetched > max_rows
                                    if truncated:
                                        rows = rows[:max_rows]
                                    df_result = pd.DataFrame.from_records(rows, columns=columns)
                                    elapsed = (datetime.now() - start_time).total_seconds()
                                    c1, c2, c3 = st.columns(3)
                                    with c1:
                                        st.metric("Rows", f"{total_fetched:,}" + (" (truncated)" if truncated else ""))
                                    with c2:
                                        st.metric("Columns", len(columns))
                                    with c3:
                                        st.metric("Duration", f"{elapsed:.2f}s")
                                    st.dataframe(
                                        df_result,
                                        use_container_width=True,
                                        height=min(600, 35 * len(df_result) + 38)
                                    )
                                    csv = df_result.to_csv(index=False).encode('utf-8')
                                    export_placeholder.download_button(
                                        "⬇️ Download CSV",
                                        csv,
                                        f"query_{datetime.now():%Y%m%d_%H%M%S}.csv",
                                        "text/csv",
                                        use_container_width=True
                                    )
                                    st.session_state.last_result = df_result
                                else:
                                    elapsed = (datetime.now() - start_time).total_seconds()
                                    st.success(f"✅ Command(s) completed successfully. ({elapsed:.2f}s)")
                                    st.info("No result set returned.")
                                cursor.close()
                            except pyodbc.Error as e:
                                st.error(f"❌ SQL Error: {e}")
                                with st.expander("🔍 Show query that caused error"):
                                    st.code(query, language="sql")
                            except Exception as e:
                                st.error(f"❌ Unexpected error: {e}")

                    elif "last_result" in st.session_state and not execute_btn:
                        st.markdown("**Last query result:**")
                        st.dataframe(st.session_state.last_result, use_container_width=True, height=400)

                    # AI SQL Assistant
                    st.divider()
                    st.subheader("🤖 AI SQL Assistant")

                    st.markdown("""
                        <style>
                        .chat-scroll {
                            max-height: 400px;
                            overflow-y: auto;
                            border: 1px solid #e0e0e0;
                            border-radius: 8px;
                            padding: 12px;
                            margin-bottom: 8px;
                            background-color: #ffffff;
                        }
                        </style>
                        """, unsafe_allow_html=True)

                    with st.expander("🔧 LLM API Configuration", expanded=False):
                        api_key = st.text_input(
                            "API Key", type="password",
                            value=st.session_state.get("chatbot_api_key", ""),
                            key="chatbot_api_key"
                        )
                        base_url = st.text_input(
                            "Base URL",
                            value=st.session_state.get("chatbot_base_url", "https://api.openai.com/v1"),
                            key="chatbot_base_url"
                        )
                        model_name = st.text_input(
                            "Model Name",
                            value=st.session_state.get("chatbot_model", "gpt-3.5-turbo"),
                            key="chatbot_model"
                        )

                    if st.session_state.connected:
                        db_for_chat = st.session_state.get('oe_db', '')
                        schema_for_chat = st.session_state.get('oe_schema', 'dbo')
                        tables_for_chat = get_tables(db_for_chat, schema_for_chat)
                        table_names_list = ["(none)"] + [f"{t[0]}  ({t[1]:,} rows)" for t in tables_for_chat]
                        default_table = st.session_state.get('oe_table', table_names_list[0])
                        if default_table not in table_names_list:
                            default_table = table_names_list[0]
                        selected_table_chat = st.selectbox(
                            "🎯 Target Table for Assistant",
                            options=table_names_list,
                            index=table_names_list.index(default_table),
                            key="chatbot_table_selector"
                        )
                    else:
                        selected_table_chat = "(none)"

                    col_chat_clear, _ = st.columns([1, 4])
                    with col_chat_clear:
                        if st.button("🗑️ Clear Chat", help="Remove conversation history"):
                            st.session_state.chat_messages = []
                            st.rerun()

                    with st.container():
                        st.markdown('<div class="chat-scroll">', unsafe_allow_html=True)
                        if "chat_messages" not in st.session_state:
                            st.session_state.chat_messages = []
                        for msg in st.session_state.chat_messages:
                            with st.chat_message(msg["role"]):
                                st.markdown(msg["content"])
                        st.markdown('</div>', unsafe_allow_html=True)

                    chat_disabled = not (api_key and base_url and model_name)
                    prompt = st.chat_input(
                        "Describe what you need (or just paste column names)...",
                        disabled=chat_disabled
                    )
                    use_query_placeholder = st.empty()

                    if prompt:
                        st.session_state.chat_messages.append({"role": "user", "content": prompt})
                        with st.chat_message("user"):
                            st.markdown(prompt)

                        if selected_table_chat != "(none)" and st.session_state.connected:
                            db = st.session_state.oe_db
                            schema = st.session_state.oe_schema
                            actual_table = selected_table_chat.split("  (")[0]
                            cols = get_columns(db, schema, actual_table)
                            col_desc = "\n".join(
                                f"  [{c[0]}] ({c[1]}, {'NULL' if c[2]=='YES' else 'NOT NULL'})"
                                for c in cols
                            )
                            schema_context = (
                                f"Database: [{db}], Schema: [{schema}], Table: [{actual_table}]\n"
                                f"Columns:\n{col_desc}"
                            )
                        else:
                            schema_context = "No specific table selected."

                        system_prompt = (
                            "You are a senior data analyst and Microsoft SQL Server expert. "
                            "Your output will be rendered directly in Streamlit.\n"
                            "If the user only provides column names (no direct question), "
                            "**immediately suggest 3‑4 distinct, useful SQL queries** that reveal insights from those columns. "
                            "For each query, give a short one‑line description, then the SQL inside a ```sql code block.\n"
                            "Examples: GROUP BY aggregations, SUM/AVG, TOP 5, date range filters, budget vs actual comparisons, etc.\n"
                            "Always enclose column/table names that contain spaces or special characters in square brackets [ ].\n"
                            "If the request is genuinely ambiguous, ask exactly one clarifying question.\n"
                            f"\nCurrent Schema:\n{schema_context}"
                        )

                        with st.chat_message("assistant"):
                            with st.spinner("🧠 Thinking..."):
                                try:
                                    from openai import OpenAI
                                    import re

                                    client = OpenAI(api_key=api_key, base_url=base_url)
                                    response = client.chat.completions.create(
                                        model=model_name,
                                        messages=[
                                            {"role": "system", "content": system_prompt},
                                            {"role": "user", "content": prompt}
                                        ],
                                        temperature=0.2,
                                        max_tokens=800
                                    )
                                    reply = response.choices[0].message.content.strip()
                                    st.markdown(reply)
                                    st.session_state.chat_messages.append({"role": "assistant", "content": reply})

                                    sql_match = re.search(r"```sql\s*(.*?)```", reply, re.DOTALL | re.IGNORECASE)
                                    if sql_match:
                                        extracted_sql = sql_match.group(1).strip()
                                        if use_query_placeholder.button(
                                            "📋 Use this Query",
                                            key=f"use_{len(st.session_state.chat_messages)}",
                                            help="Load the first SQL query into the editor"
                                        ):
                                            st.session_state.sql_query = extracted_sql
                                            st.session_state.current_query_db = db if 'db' in locals() else st.session_state.current_query_db
                                            st.toast("✅ Query loaded into editor", icon="📋")
                                            st.rerun()
                                except ImportError:
                                    st.error("❌ `openai` library missing. Install with: `pip install openai`")
                                except Exception as e:
                                    st.error(f"❌ LLM API error: {e}")

        # ══════════════════════════════════════════════════════════════════
        # MYSQL QUERY RUNNER (new addition)
        # ══════════════════════════════════════════════════════════════════
        else:
            if not st.session_state.mysql_connected:
                st.warning("⚠️ Please connect to a MySQL database using the sidebar first.")
            else:
                mysql_db_qr = st.session_state.get("mysql_selected_db", "")
                col_left_m, col_right_m = st.columns([1, 2])

                with col_left_m:
                    st.subheader("📁 MySQL Object Explorer")
                    all_mysql_dbs = mysql_list_databases()
                    if all_mysql_dbs:
                        chosen_db = st.selectbox(
                            "Database", all_mysql_dbs,
                            index=all_mysql_dbs.index(mysql_db_qr) if mysql_db_qr in all_mysql_dbs else 0,
                            key="mysql_oe_db"
                        )
                        st.session_state.mysql_selected_db = chosen_db

                        if st.button("🔄 Refresh", use_container_width=True, key="mysql_refresh"):
                            st.rerun()

                        mysql_oe_tables = mysql_list_tables(chosen_db)
                        if mysql_oe_tables:
                            selected_mysql_oe_table = st.selectbox(
                                "Tables", mysql_oe_tables, key="mysql_oe_table"
                            )
                            with st.expander(f"📋 Columns of `{selected_mysql_oe_table}`", expanded=False):
                                mc = mysql_get_columns(selected_mysql_oe_table, chosen_db)
                                if mc:
                                    mc_df = pd.DataFrame(list(mc.items()), columns=["Column", "Type"])
                                    st.dataframe(mc_df, hide_index=True, use_container_width=True)

                            mc1, mc2 = st.columns(2)
                            with mc1:
                                if st.button("📄 SELECT 100", use_container_width=True, key="mysql_top100"):
                                    st.session_state.mysql_sql = (
                                        f"SELECT * FROM `{chosen_db}`.`{selected_mysql_oe_table}` LIMIT 100;"
                                    )
                                    st.rerun()
                            with mc2:
                                if st.button("🔢 COUNT(*)", use_container_width=True, key="mysql_count"):
                                    st.session_state.mysql_sql = (
                                        f"SELECT COUNT(*) AS TotalRows FROM `{chosen_db}`.`{selected_mysql_oe_table}`;"
                                    )
                                    st.rerun()
                        else:
                            st.info(f"No tables in `{chosen_db}`")

                with col_right_m:
                    st.subheader("📝 MySQL Query Editor")
                    if "mysql_sql" not in st.session_state:
                        st.session_state.mysql_sql = ""
                    if mysql_db_qr:
                        st.caption(f"⚡ Executing against: **`{st.session_state.mysql_selected_db}`**")

                    mysql_query = st.text_area(
                        "MySQL SQL",
                        value=st.session_state.mysql_sql,
                        height=200,
                        placeholder="SELECT * FROM your_table LIMIT 100;",
                        key="mysql_query_editor"
                    )
                    st.session_state.mysql_sql = mysql_query

                    mc_exec, mc_limit, mc_export = st.columns([1, 1, 1])
                    with mc_exec:
                        mysql_exec_btn = st.button("▶️ Execute", type="primary", use_container_width=True, key="mysql_exec_btn")
                    with mc_limit:
                        mysql_max = st.number_input(
                            "Max rows", 100, 100000, 10000, 500, key="mysql_max_rows"
                        )
                    with mc_export:
                        mysql_export_ph = st.empty()

                    st.divider()
                    st.subheader("📊 Results")

                    if mysql_exec_btn and mysql_query.strip():
                        with st.spinner("Executing MySQL query..."):
                            chosen_db_exec = st.session_state.get("mysql_selected_db", "")
                            if chosen_db_exec:
                                try:
                                    st.session_state.mysql_connection.cursor().execute(
                                        f"USE `{chosen_db_exec}`"
                                    )
                                except Exception:
                                    pass
                            start_t = datetime.now()
                            df_res, err = mysql_run_query(mysql_query, int(mysql_max))
                            elapsed = (datetime.now() - start_t).total_seconds()

                            if df_res is not None:
                                c1, c2, c3 = st.columns(3)
                                with c1:
                                    st.metric("Rows", f"{len(df_res):,}")
                                with c2:
                                    st.metric("Columns", len(df_res.columns))
                                with c3:
                                    st.metric("Duration", f"{elapsed:.2f}s")
                                st.dataframe(
                                    df_res,
                                    use_container_width=True,
                                    height=min(600, 35 * len(df_res) + 38)
                                )
                                csv = df_res.to_csv(index=False).encode("utf-8")
                                mysql_export_ph.download_button(
                                    "⬇️ Download CSV",
                                    csv,
                                    f"mysql_query_{datetime.now():%Y%m%d_%H%M%S}.csv",
                                    "text/csv",
                                    use_container_width=True,
                                    key="mysql_dl"
                                )
                                st.session_state.mysql_last_result = df_res
                            elif err and "OK" in err:
                                st.success(f"✅ {err}  ({elapsed:.2f}s)")
                            else:
                                st.error(f"❌ MySQL Error: {err}")
                                with st.expander("🔍 Show query that caused error"):
                                    st.code(mysql_query, language="sql")

                    elif "mysql_last_result" in st.session_state and not mysql_exec_btn:
                        st.markdown("**Last query result:**")
                        st.dataframe(
                            st.session_state.mysql_last_result,
                            use_container_width=True,
                            height=400
                        )


# ── TENDERS BID TAB ─────────────────────────────────────────────────────────
with tenders_tab:
    st.header("🔍 Tenders Bid – Master → Detail with Master Context")

    if not st.session_state.connected:
        st.warning("⚠️ Please connect to a SQL Server database using the sidebar first.")
    else:
        tables = list_existing_tables()
        if not tables:
            st.info("No tables found in the current database.")
            st.stop()

        st.subheader("1️⃣ Select Master Table")
        master_table = st.selectbox("Master Table", tables, key="tender_master_table")

        if master_table:
            st.markdown("##### 📊 Sample Data from Master Table")
            try:
                cursor_sample = st.session_state.db_connection.cursor()
                cursor_sample.execute(f"SELECT TOP 100 * FROM [{master_table}]")
                sample_rows = cursor_sample.fetchall()
                sample_cols = [col[0] for col in cursor_sample.description]
                if sample_rows:
                    master_sample_df = pd.DataFrame.from_records(sample_rows, columns=sample_cols)
                    st.dataframe(master_sample_df, use_container_width=True, height=250)
                else:
                    st.info("The master table is empty.")
            except Exception as e:
                st.warning(f"Could not preview data: {e}")

            master_cols = get_table_columns(master_table)
            col_names = list(master_cols.keys())

            st.subheader("2️⃣ Select the Key Column you want to match")
            key_col = st.selectbox("Key Column", col_names, key="tender_key_col")

            if key_col:
                st.subheader("3️⃣ Choose Child Table (can be any table)")
                other_tables = [t for t in tables if t != master_table]
                child_table = st.selectbox("Child Table", other_tables, key="tender_child_table")

                if child_table:
                    child_cols = get_table_columns(child_table)
                    child_col_names = list(child_cols.keys())
                    default_idx = child_col_names.index(key_col) if key_col in child_col_names else 0
                    st.subheader("4️⃣ Select the Matching Column in Child Table")
                    st.caption("Pick the column in the child table that holds the same IDs / values as the master key.")
                    match_col = st.selectbox(
                        "Matching Column in Child Table",
                        child_col_names,
                        index=default_idx,
                        key="tender_match_col"
                    )

                    st.subheader("5️⃣ Enter the Value to Look Up")
                    st.caption(f"Value for master **[{key_col}]** (will be compared to child **[{match_col}]**)")

                    with st.expander("💡 Pick a value from Master Sample", expanded=True):
                        try:
                            val_query = f"SELECT DISTINCT TOP 100 [{key_col}] FROM [{master_table}] ORDER BY [{key_col}] DESC"
                            val_df = pd.read_sql(val_query, st.session_state.db_connection)
                            if not val_df.empty:
                                selected_sample = st.selectbox(
                                    "Select a value to copy below (or type manually)",
                                    val_df[key_col].tolist(),
                                    key="tender_sample_val"
                                )
                                st.session_state.tender_value = str(selected_sample)
                        except Exception as e:
                            st.warning(f"Could not load sample values: {e}")

                    value = st.text_input(
                        f"Value for `{key_col}`",
                        value=st.session_state.get("tender_value", ""),
                        key="tender_value_input"
                    )

                    st.subheader("6️⃣ Get Both Master & Child Records")
                    btn_disabled = not (value.strip() and child_table and match_col)
                    if st.button("🔎 Get Detail", type="primary", use_container_width=True, disabled=btn_disabled):
                        if not value.strip():
                            st.error("Please enter a value.")
                        else:
                            st.markdown("#### 📌 Master Record(s)")
                            with st.spinner("Fetching master record(s)..."):
                                try:
                                    master_col_list = ", ".join([f"[{c}]" for c in master_cols.keys()])
                                    master_query = f"SELECT {master_col_list} FROM [{master_table}] WHERE [{key_col}] = ?"
                                    master_cursor = st.session_state.db_connection.cursor()
                                    master_cursor.execute(master_query, (value,))
                                    master_rows = master_cursor.fetchall()
                                    if master_rows:
                                        master_df = pd.DataFrame.from_records(
                                            master_rows, columns=list(master_cols.keys())
                                        )
                                        st.success(f"✅ Master table: {len(master_df)} row(s) found")
                                        st.dataframe(master_df, use_container_width=True)
                                        csv_master = master_df.to_csv(index=False).encode("utf-8")
                                        st.download_button(
                                            "⬇️ Download Master",
                                            csv_master,
                                            f"{master_table}_{key_col}_{value}.csv",
                                            "text/csv",
                                            key="dl_master"
                                        )
                                    else:
                                        st.warning(f"No master row found with `{key_col}` = '{value}'.")
                                        master_df = pd.DataFrame()
                                except pyodbc.Error as e:
                                    st.error(f"Master query error: {e}")
                                    master_df = pd.DataFrame()

                            st.markdown("#### 📋 Child Record(s)")
                            with st.spinner("Fetching child record(s)..."):
                                try:
                                    child_col_list = ", ".join([f"[{c}]" for c in child_cols.keys()])
                                    child_query = f"SELECT {child_col_list} FROM [{child_table}] WHERE [{match_col}] = ?"
                                    child_cursor = st.session_state.db_connection.cursor()
                                    child_cursor.execute(child_query, (value,))
                                    child_rows = child_cursor.fetchall()
                                    if child_rows:
                                        child_df = pd.DataFrame.from_records(
                                            child_rows, columns=list(child_cols.keys())
                                        )
                                        st.success(f"✅ Child table: {len(child_df)} row(s) found")
                                        st.dataframe(child_df, use_container_width=True)
                                        csv_child = child_df.to_csv(index=False).encode("utf-8")
                                        st.download_button(
                                            "⬇️ Download Child",
                                            csv_child,
                                            f"{child_table}_{match_col}_{value}.csv",
                                            "text/csv",
                                            key="dl_child"
                                        )
                                    else:
                                        st.warning(
                                            f"No child row found in [{child_table}] where `{match_col}` = '{value}'."
                                        )
                                except pyodbc.Error as e:
                                    st.error(f"Child query error: {e}")
                else:
                    st.info("Select a child table.")
        else:
            st.info("Select a master table to begin.")
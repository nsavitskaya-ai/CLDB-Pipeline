"""
This script updates the data in the DB using the data from '5-update' folder.
"""

import os
import psycopg2
import pandas as pd
from psycopg2.extras import execute_values
from psycopg2 import sql


# ---- Settings (проверьте пути под вашу среду)
# Get connection parameters
with open(r'C:\Users\Public\CLDB\cldb_params.txt', 'r', encoding='utf-8') as f:  # --- ToDo: change to your path
    lines = [line.strip() for line in f]
DB_HOST, DB_PORT, DB_NAME, DB_USER, DB_PASSWORD = lines

# Excel-file path
xlsx_directory = r"C:\Users\Public\CLDB\upload\5-update"  # --- ToDo: change to your path


def split_schema_table(name: str):
    """
    Разбивает имя на (schema, table). Если схема не указана, берём public.
    """
    if "." in name:
        schema, table = name.split(".", 1)
    else:
        schema, table = "public", name
    return schema, table


# Function that gets data from Excel and puts it in the SQL query
def update_table_from_excel(conn, xlsx_file, table_name):
    df = pd.read_excel(xlsx_file)
    if df.empty:
        print(f"{xlsx_file}: лист пустой, пропускаю.")
        return

    # нормализуем имена колонок под нижний регистр
    df.columns = [col.lower() for col in df.columns]
    schema, table = split_schema_table(table_name)

    # Getting PK and column datatypes
    with conn.cursor() as cur:
        # Primary key
        cur.execute("""
            SELECT kcu.column_name
            FROM information_schema.table_constraints tc
            JOIN information_schema.key_column_usage kcu
              ON tc.constraint_name = kcu.constraint_name
             AND tc.table_schema   = kcu.table_schema
            WHERE tc.table_schema = %s
              AND tc.table_name   = %s
              AND tc.constraint_type = 'PRIMARY KEY'
            ORDER BY kcu.ordinal_position
        """, (schema, table))
        pk_row = cur.fetchone()
        if not pk_row:
            raise RuntimeError(
                f"У таблицы {schema}.{table} не найден первичный ключ. "
                f"Добавьте PK или укажите таблицу с PK — он нужен для ON CONFLICT."
            )
        pk_column = pk_row[0]

        # Columns & data types
        cur.execute("""
            SELECT column_name, data_type
            FROM information_schema.columns
            WHERE table_schema = %s AND table_name = %s
        """, (schema, table))
        columns_info = cur.fetchall()

    if not columns_info:
        raise RuntimeError(f"Таблица {schema}.{table} не найдена в БД.")

    # dict "column_name(lower) -> data_type"
    columns_data_types = {c.lower(): t for c, t in columns_info}

    # Converting data types (по типам из БД)
    for col in df.columns:
        db_type = columns_data_types.get(col)
        if not db_type:
            # колонка из Excel не найдена в таблице — можно либо игнорировать, либо падать с ошибкой.
            # Здесь просто пропустим приведение типа, а при INSERT Postgres сам скажет, если такой колонки нет.
            continue

        if db_type.startswith('smallint'):
            df[col] = df[col].astype('Int16')
        elif db_type.startswith('integer'):
            df[col] = df[col].astype('Int32')
        elif db_type.startswith('bigint'):
            df[col] = df[col].astype('Int64')
        elif db_type.startswith(('numeric', 'double', 'real')):
            df[col] = df[col].astype(float)
        elif db_type.startswith(('character', 'text')):
            df[col] = df[col].astype(str)
        elif db_type.startswith('boolean'):
            df[col] = df[col].astype(bool)
        elif db_type.startswith('date'):
            df[col] = pd.to_datetime(df[col]).dt.date
        elif db_type.startswith('timestamp'):
            df[col] = pd.to_datetime(df[col])

    # Replace pd.NA with None
    df = df.replace({pd.NA: None})

    # Checking smallint columns
    for col in df.columns:
        db_type = columns_data_types.get(col)
        if db_type and db_type.startswith('smallint'):
            min_val = df[col].min()
            max_val = df[col].max()
            print(f"Column '{col}' — min: {min_val}, max: {max_val}")
            if min_val is not None and min_val < -32768:
                print(f"Warning: Some values in '{col}' are lower than min limit for smallint.")
            if max_val is not None and max_val > 32767:
                print(f"Warning: Some values in '{col}' are higher than max limit for smallint.")

    # Preparing data
    tuples = [tuple(x) for x in df.to_numpy()]

    # SQL-safe identifiers
    col_ident_list = [sql.Identifier(c) for c in df.columns]
    cols_joined = sql.SQL(', ').join(col_ident_list)

    # Build SET for ON CONFLICT
    update_cols = [c for c in df.columns if c != pk_column]
    if not update_cols:
        print(f"{schema}.{table}: Нет колонок для обновления (только PK). Пропускаю.")
        return

    set_list = sql.SQL(', ').join(
        sql.Composed([sql.Identifier(c), sql.SQL(" = EXCLUDED."), sql.Identifier(c)])
        for c in update_cols
    )

    # Full INSERT ... ON CONFLICT ...
    query = sql.SQL("""
        INSERT INTO {schema}.{table} ({cols}) VALUES %s
        ON CONFLICT ({pk}) DO UPDATE SET {set_clause}
    """).format(
        schema=sql.Identifier(schema),
        table=sql.Identifier(table),
        cols=cols_joined,
        pk=sql.Identifier(pk_column),
        set_clause=set_list
    )

    # Execute
    try:
        with conn.cursor() as cur:
            # execute_values требует строку запроса
            execute_values(cur, query.as_string(conn), tuples)
        conn.commit()
        print(f"Data from {os.path.basename(xlsx_file)} updated in table {schema}.{table}.")
    except Exception as e:
        conn.rollback()
        print(f"Error while updating data: {e}")
        raise


# Main script
if __name__ == "__main__":
    try:
        conn = psycopg2.connect(
            host=DB_HOST,
            port=DB_PORT,
            dbname=DB_NAME,
            user=DB_USER,
            password=DB_PASSWORD
        )
        print("Connection established.")

        # Read the files in the directory
        for filename in os.listdir(xlsx_directory):
            if filename.endswith(".xlsx") or filename.endswith(".xls"):
                xlsx_file_path = os.path.join(xlsx_directory, filename)
                table_name = os.path.splitext(filename)[0]  # File name without extension
                print(f"Processing: {filename}")
                update_table_from_excel(conn, xlsx_file_path, table_name)

        conn.close()
        print("Connection closed.")

    except Exception as e:
        print(f"Error: {e}")

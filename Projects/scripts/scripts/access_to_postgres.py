#!usr/bin/env python3

import os 
import pyodbc
import psycopg2
import pandas as pd

from psycopg2 import sql
from typing import List
from dotenv import load_dotenv


def connect_to_access(db_path: str):
    """Establish connection to MS Access database."""
    conn_str = (
        r'Driver={Microsoft Access Driver (*.mdb, *.accdb)};'
        rf'DBQ={db_path};'
    )
    conn = pyodbc.connect(conn_str)
    return conn

def connect_to_postgres(host: str, database: str, user: str, password: str, port: int = 5432):
    """Establish connection to PostgreSQL database."""
    conn = psycopg2.connect(
        host=host,
        database=database,
        user=user,
        password=password,
        port=port
    )
    return conn

def create_database_if_not_exists(host: str, user: str, password: str, database: str, port: int = 5432):
    """Create PostgreSQL database if it doesn't exist."""
    try:
        # Connect to default 'postgres' database to create new database
        conn = psycopg2.connect(
            host=host,
            database='postgres',
            user=user,
            password=password,
            port=port
        )
        conn.autocommit = True
        cursor = conn.cursor()
        
        # Check if database exists
        cursor.execute(f"SELECT 1 FROM pg_database WHERE datname = '{database}'")
        exists = cursor.fetchone()
        
        if not exists:
            cursor.execute(sql.SQL("CREATE DATABASE {}").format(sql.Identifier(database)))
            print(f"Database '{database}' created successfully")
        else:
            print(f"Database '{database}' already exists")
        
        cursor.close()
        conn.close()
    except Exception as e:
        print(f"Error creating database: {str(e)}")

def sanitize_table_name(table_name: str) -> str:
    """Replace spaces and hyphens in table names with underscores."""
    return table_name.replace(' ', '_').replace('-', '_')

def get_access_tables(access_conn) -> List[str]:
    """Get list of all tables in MS Access database."""
    cursor = access_conn.cursor()
    tables = []
    for table_info in cursor.tables(tableType='TABLE'):
        tables.append(table_info.table_name)
    cursor.close()
    return tables

def import_table(access_conn, postgres_conn, table_name: str, create_table: bool = True):
    """Import a single table from Access to PostgreSQL."""
    try:
        # Sanitize table name for PostgreSQL
        pg_table_name = sanitize_table_name(table_name)
        
        # Read table from Access using pandas
        df = pd.read_sql(f"SELECT * FROM [{table_name}]", access_conn)
        
        if df.empty:
            print(f"Table '{table_name}' is empty. Skipping...")
            return
        
        # Create table in PostgreSQL if requested
        if create_table:
            cursor = postgres_conn.cursor()
            
            # Build CREATE TABLE statement
            columns = []
            for col_name, dtype in df.dtypes.items():
                if 'int' in str(dtype):
                    sql_type = 'INTEGER'
                elif 'float' in str(dtype):
                    sql_type = 'FLOAT'
                elif 'bool' in str(dtype):
                    sql_type = 'BOOLEAN'
                else:
                    sql_type = 'TEXT'
                
                columns.append(f'"{col_name}" {sql_type}')
            
            create_table_sql = f"CREATE TABLE IF NOT EXISTS {pg_table_name} ({', '.join(columns)})"
            cursor.execute(create_table_sql)
            cursor.close()
            postgres_conn.commit()
        
        # Insert data into PostgreSQL
        cursor = postgres_conn.cursor()
        
        for index, row in df.iterrows():
            placeholders = ', '.join(['%s'] * len(df.columns))
            insert_sql = f"INSERT INTO {pg_table_name} ({', '.join([f'\"{col}\"' for col in df.columns])}) VALUES ({placeholders})"
            cursor.execute(insert_sql, tuple(row))
        
        postgres_conn.commit()
        cursor.close()
        
        print(f"Successfully imported table '{table_name}' as '{pg_table_name}' ({len(df)} rows)")
        
    except Exception as e:
        print(f"Error importing table '{table_name}': {str(e)}")
        postgres_conn.rollback()

def import_all_tables(access_db_path: str, pg_host: str, pg_database: str, pg_user: str, pg_password: str):
    """Import all tables from Access database to PostgreSQL."""
    access_conn = None
    postgres_conn = None
    
    try:
        # Create database if it doesn't exist
        print(f"Checking/Creating database '{pg_database}'...")
        create_database_if_not_exists(pg_host, pg_user, pg_password, pg_database)
        
        # Connect to both databases
        access_conn = connect_to_access(access_db_path)
        postgres_conn = connect_to_postgres(pg_host, pg_database, pg_user, pg_password)
        
        # Get list of tables
        tables = get_access_tables(access_conn)
        print(f"Found {len(tables)} tables in Access database")
        
        # Import each table
        for table_name in tables:
            import_table(access_conn, postgres_conn, table_name)
        
        print("Import completed successfully!")
        
    except Exception as e:
        print(f"Error during import: {str(e)}")
    
    finally:
        if access_conn:
            access_conn.close()
        if postgres_conn:
            postgres_conn.close()


if __name__ == "__main__":
    load_dotenv()
    ACCESS_DB_PATH = os.getenv('ACCESS_DB_PATH')
    PG_HOST = os.getenv('PG_HOST')
    PG_PORT = os.getenv('PG_PORT')
    PG_DATABASE = os.getenv('PG_DATABASE')
    PG_USER = os.getenv('PG_USER')
    PG_PASSWORD = os.getenv('PG_PASSWORD')

    import_all_tables(ACCESS_DB_PATH, PG_HOST, PG_DATABASE, PG_USER, PG_PASSWORD)
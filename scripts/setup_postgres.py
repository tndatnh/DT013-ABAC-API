import os
import psycopg2
from psycopg2.extensions import ISOLATION_LEVEL_AUTOCOMMIT


def setup():
    pg_user = os.getenv("POSTGRES_USER", "postgres")
    pg_password = os.getenv("POSTGRES_PASSWORD", "")
    pg_host = os.getenv("POSTGRES_SERVER", "localhost")
    pg_port = int(os.getenv("POSTGRES_PORT", "5432"))
    pg_db = os.getenv("POSTGRES_DB", "restaurant")

    if not pg_password:
        print("[!] Please set POSTGRES_PASSWORD environment variable (see app/.env.example).")
        return False

    try:
        conn = psycopg2.connect(
            dbname="postgres",
            user=pg_user,
            password=pg_password,
            host=pg_host,
            port=pg_port,
        )
        conn.set_isolation_level(ISOLATION_LEVEL_AUTOCOMMIT)
        cur = conn.cursor()
        cur.execute("SELECT 1 FROM pg_database WHERE datname = %s;", (pg_db,))
        exists = cur.fetchone()
        if not exists:
            cur.execute(f'CREATE DATABASE "{pg_db}";')
            print(f"Successfully created database '{pg_db}'!")
        else:
            print(f"Database '{pg_db}' already exists.")
        cur.close()
        conn.close()
        return True
    except Exception as e:
        print("PostgreSQL connection error:", e)
        return False


if __name__ == "__main__":
    setup()

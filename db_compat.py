import os
import sqlite3
import psycopg2
import psycopg2.extras

DB_NAME = "my_advance_mbn.db"

class PGRow(dict):
    def __init__(self, data):
        # RealDictRow est déjà un mapping ; on le copie dans un dict classique
        super().__init__(data)
    def __getitem__(self, key):
        if isinstance(key, int):
            return list(self.values())[key]
        return super().__getitem__(key)

class PGCursor:
    def __init__(self, cursor):
        self._cursor = cursor
    def execute(self, query, params=None):
        query = query.replace("?", "%s")
        if params is None:
            return self._cursor.execute(query)
        return self._cursor.execute(query, params)
    def fetchone(self):
        row = self._cursor.fetchone()
        if row is None:
            return None
        return PGRow(row)
    def fetchall(self):
        rows = self._cursor.fetchall()
        return [PGRow(r) for r in rows]
    def __getattr__(self, name):
        return getattr(self._cursor, name)

class PGConnection:
    def __init__(self, conn):
        self._conn = conn
    def cursor(self):
        # On utilise RealDictCursor pour avoir des dicts
        return PGCursor(self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor))
    def execute(self, query, params=None):
        cur = self.cursor()
        cur.execute(query, params)
        return cur
    def commit(self): return self._conn.commit()
    def close(self): return self._conn.close()
    def __getattr__(self, name): return getattr(self._conn, name)

def get_db():
    database_url = os.getenv("DATABASE_URL")
    if database_url:
        conn = psycopg2.connect(database_url)
        return PGConnection(conn)
    else:
        conn = sqlite3.connect(DB_NAME)
        conn.row_factory = sqlite3.Row
        return conn

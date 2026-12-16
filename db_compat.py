import os
import sqlite3
import psycopg2
import psycopg2.extras

DB_NAME = "my_advance_mbn.db"

class PGCursor:
    def __init__(self, cursor):
        self.cursor = cursor
    def execute(self, query, params=None):
        query = query.replace("?", "%s")
        if params is None:
            return self.cursor.execute(query)
        return self.cursor.execute(query, params)
    def fetchone(self): return self.cursor.fetchone()
    def fetchall(self): return self.cursor.fetchall()
    def __getattr__(self, name): return getattr(self.cursor, name)

def get_db():
    database_url = os.getenv("DATABASE_URL")
    if database_url:
        conn = psycopg2.connect(database_url)
        conn.cursor_factory = psycopg2.extras.RealDictCursor
        original_cursor = conn.cursor
        def wrapped_cursor():
            return PGCursor(original_cursor())
        conn.cursor = wrapped_cursor
        return conn
    else:
        conn = sqlite3.connect(DB_NAME)
        conn.row_factory = sqlite3.Row
        return conn

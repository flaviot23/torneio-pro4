#!/usr/bin/env python
"""Migration script to add registration_open column to tournament table."""
import os
import sys
import sqlite3

# Add the project directory to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from app import app, db

def migrate():
    with app.app_context():
        # Get the database path
        db_path = app.config['SQLALCHEMY_DATABASE_URI'].replace('sqlite:///', '')
        print(f"Database path: {db_path}")

        # Connect directly to SQLite
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()

        # Check if column exists
        cursor.execute("PRAGMA table_info(tournament)")
        columns = [col[1] for col in cursor.fetchall()]
        print(f"Current columns: {columns}")

        if 'registration_open' not in columns:
            print("Adding registration_open column...")
            cursor.execute("ALTER TABLE tournament ADD COLUMN registration_open BOOLEAN DEFAULT 1")
            conn.commit()
            print("Column added successfully!")
        else:
            print("Column already exists.")

        conn.close()

        # Verify with SQLAlchemy
        from sqlalchemy import inspect
        inspector = inspect(db.engine)
        columns = [col['name'] for col in inspector.get_columns('tournament')]
        print(f"SQLAlchemy sees columns: {columns}")

if __name__ == '__main__':
    migrate()
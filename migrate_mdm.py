"""
One-time migration: creates the student_mdm_track table.

Run this once after deploying the MDM feature:
    python migrate_mdm.py
"""

from app import create_app
from models import db, StudentMDMTrack
from sqlalchemy import text, inspect

app = create_app()

with app.app_context():
    inspector = inspect(db.engine)
    existing_tables = inspector.get_table_names()

    if 'student_mdm_track' not in existing_tables:
        StudentMDMTrack.__table__.create(db.engine)
        print("✅ Created table: student_mdm_track")
    else:
        print("ℹ️  Table student_mdm_track already exists — skipping.")

    print("Migration done!")
from app import create_app
from models import db
from sqlalchemy import text

app = create_app()
with app.app_context():
    with db.engine.connect() as conn:
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_all_clear INTEGER"))
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_1 INTEGER"))
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_2 INTEGER"))
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_3 INTEGER"))
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_4 INTEGER"))
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_5plus INTEGER"))
        conn.commit()
    print("Migration done!")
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
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_5 INTEGER"))
        conn.execute(text("ALTER TABLE result_summary ADD COLUMN IF NOT EXISTS kt_6plus INTEGER"))
        # rename old kt_5plus to kt_6plus if it exists
        conn.execute(text("""
            DO $$
            BEGIN
                IF EXISTS (SELECT 1 FROM information_schema.columns 
                           WHERE table_name='result_summary' AND column_name='kt_5plus') THEN
                    ALTER TABLE result_summary RENAME COLUMN kt_5plus TO kt_6plus_old;
                END IF;
            END$$;
        """))
        conn.commit()
    print("Migration done!")
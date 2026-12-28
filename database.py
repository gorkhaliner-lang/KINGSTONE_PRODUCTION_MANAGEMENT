import os
import psycopg

from psycopg import sql
from psycopg.rows import dict_row
from dotenv import load_dotenv

load_dotenv()

DATABASE_URL = os.getenv("DATABASE_URL")


# =====================================================
# FACTORY DEPARTMENT TABLES
# =====================================================

TABLES = {
    "inward_entries": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "invoice_no": "TEXT",
        "vendor_name": "TEXT",
        "product_type": "TEXT",
        "product_name": "TEXT",
        "product_meter": "NUMERIC DEFAULT 0",
        "product_kg": "NUMERIC DEFAULT 0",
        "product_sqm": "NUMERIC DEFAULT 0",
        "inward_type": "TEXT",
    },

    "outward_entries": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "product_type": "TEXT",
        "product_name": "TEXT",
        "product_meter": "NUMERIC DEFAULT 0",
        "product_kg": "NUMERIC DEFAULT 0",
        "product_sqm": "NUMERIC DEFAULT 0",
        "outward_type": "TEXT",
    },

    "tape_production": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "produced_material": "TEXT",
        "produced_kg": "NUMERIC DEFAULT 0",
    },

    "tape_consumption": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "rm_type": "TEXT",
        "rm_name": "TEXT",
        "rm_quantity": "NUMERIC DEFAULT 0",
    },

    "weaving_production": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "produced_material": "TEXT",
        "produced_kg": "NUMERIC DEFAULT 0",
    },

    "weaving_consumption": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "rm_type": "TEXT",
        "rm_name": "TEXT",
        "rm_quantity": "NUMERIC DEFAULT 0",
    },

    "coating_production": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "inward_material": "TEXT",
        "inward_product": "TEXT",
        "inward_meter": "NUMERIC DEFAULT 0",
        "inward_kg": "NUMERIC DEFAULT 0",
        "outward_material": "TEXT",
        "outward_product": "TEXT",
        "outward_meter": "NUMERIC DEFAULT 0",
        "outward_kg": "NUMERIC DEFAULT 0",
    },

    "coating_consumption": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "rm_type": "TEXT",
        "rm_name": "TEXT",
        "rm_quantity": "NUMERIC DEFAULT 0",
    },

    "printing_production": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "inward_material": "TEXT",
        "inward_product": "TEXT",
        "inward_meter": "NUMERIC DEFAULT 0",
        "inward_kg": "NUMERIC DEFAULT 0",
        "outward_material": "TEXT",
        "outward_product": "TEXT",
        "outward_meter": "NUMERIC DEFAULT 0",
        "outward_kg": "NUMERIC DEFAULT 0",
    },

    "printing_consumption": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "rm_type": "TEXT",
        "rm_name": "TEXT",
        "rm_quantity": "NUMERIC DEFAULT 0",
    },

    "rewinding_production": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "inward_material": "TEXT",
        "inward_product": "TEXT",
        "inward_meter": "NUMERIC DEFAULT 0",
        "inward_kg": "NUMERIC DEFAULT 0",
        "outward_material": "TEXT",
        "outward_product": "TEXT",
        "outward_meter": "NUMERIC DEFAULT 0",
        "outward_kg": "NUMERIC DEFAULT 0",
    },

    "rewinding_consumption": {
        "entry_date": "DATE",
        "serial_no": "INTEGER",
        "entered_by": "TEXT",
        "rm_type": "TEXT",
        "rm_name": "TEXT",
        "rm_quantity": "NUMERIC DEFAULT 0",
    },
}


# =====================================================
# EXTRA TABLES
# =====================================================

EXTRA_TABLES = {
    "geo_products": """
        CREATE TABLE IF NOT EXISTS public.geo_products (
            id BIGSERIAL PRIMARY KEY,
            data JSONB,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """,

    "dropdown_options": """
        CREATE TABLE IF NOT EXISTS public.dropdown_options (
            id BIGSERIAL PRIMARY KEY,
            category TEXT,
            option_value TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """,

    "inventory_transactions": """
        CREATE TABLE IF NOT EXISTS public.inventory_transactions (
            id BIGSERIAL PRIMARY KEY,
            entry_date DATE NOT NULL,
            product_type TEXT,
            product_name TEXT,
            transaction_type TEXT,
            quantity NUMERIC DEFAULT 0,
            reference_table TEXT,
            reference_id BIGINT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """,
}


LEGACY_TABLE_SQL = """
CREATE TABLE IF NOT EXISTS public.process_outward (
    id BIGSERIAL PRIMARY KEY,
    entry_date DATE,
    serial_no INTEGER,
    entered_by TEXT,
    process_name TEXT,
    product_type TEXT,
    product_name TEXT,
    product_meter NUMERIC DEFAULT 0,
    product_kg NUMERIC DEFAULT 0,
    sale_job_work TEXT,
    warehouse TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
)
"""


# =====================================================
# DATABASE CONNECTION
# =====================================================

def get_connection():

    if not DATABASE_URL:
        raise ValueError(
            "DATABASE_URL is missing. "
            "Check your local .env file."
        )

    return psycopg.connect(
        DATABASE_URL,
        row_factory=dict_row,
        connect_timeout=20
    )


# =====================================================
# DROPDOWN TABLE MIGRATION
# =====================================================

def fix_dropdown_table(cur):

    cur.execute("""
        ALTER TABLE public.dropdown_options
        ADD COLUMN IF NOT EXISTS category TEXT
    """)

    cur.execute("""
        ALTER TABLE public.dropdown_options
        ADD COLUMN IF NOT EXISTS option_value TEXT
    """)

    cur.execute("""
        SELECT column_name
        FROM information_schema.columns
        WHERE table_schema = 'public'
          AND table_name = 'dropdown_options'
    """)

    columns = {
        row["column_name"]
        for row in cur.fetchall()
    }

    # Migrate values from older column names.
    old_columns = [
        "value",
        "option",
        "option_name",
        "name",
        "dropdown_value",
        "item_value"
    ]

    for old_column in old_columns:

        if old_column in columns:

            cur.execute(
                sql.SQL("""
                    UPDATE public.dropdown_options
                    SET option_value = {old}
                    WHERE option_value IS NULL
                      AND {old} IS NOT NULL
                """).format(
                    old=sql.Identifier(old_column)
                )
            )

    # Remove NOT NULL restrictions from legacy columns.
    # This prevents old required columns from blocking new inserts.
    cur.execute("""
        SELECT
            column_name,
            is_identity,
            column_default
        FROM information_schema.columns
        WHERE table_schema = 'public'
          AND table_name = 'dropdown_options'
          AND is_nullable = 'NO'
    """)

    required_columns = cur.fetchall()

    for row in required_columns:

        column_name = row["column_name"]

        if column_name == "id":
            continue

        if row["is_identity"] == "YES":
            continue

        if row["column_default"] is not None:
            continue

        cur.execute(
            sql.SQL("""
                ALTER TABLE public.dropdown_options
                ALTER COLUMN {} DROP NOT NULL
            """).format(
                sql.Identifier(column_name)
            )
        )

    # Add index.
    cur.execute("""
        CREATE INDEX IF NOT EXISTS idx_dropdown_category
        ON public.dropdown_options(category)
    """)

    print("Dropdown table checked successfully.")


# =====================================================
# CREATE AND UPDATE TABLES
# =====================================================

def create_tables():

    with get_connection() as conn:

        with conn.cursor() as cur:

            # Factory department tables.
            for table, columns in TABLES.items():

                definitions = [
                    "id BIGSERIAL PRIMARY KEY",
                    "created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP"
                ]

                for column, column_type in columns.items():
                    definitions.append(
                        f"{column} {column_type}"
                    )

                cur.execute(
                    sql.SQL("""
                        CREATE TABLE IF NOT EXISTS public.{} ({})
                    """).format(
                        sql.Identifier(table),
                        sql.SQL(", ").join(
                            sql.SQL(item) for item in definitions
                        )
                    )
                )

                # Add missing columns.
                for column, column_type in columns.items():

                    cur.execute(
                        sql.SQL("""
                            ALTER TABLE public.{}
                            ADD COLUMN IF NOT EXISTS {} {}
                        """).format(
                            sql.Identifier(table),
                            sql.Identifier(column),
                            sql.SQL(column_type)
                        )
                    )

            # Legacy table.
            cur.execute(LEGACY_TABLE_SQL)

            # Extra tables.
            for query in EXTRA_TABLES.values():
                cur.execute(query)

            # Fix dropdown schema before using it.
            fix_dropdown_table(cur)

            # Department date indexes.
            for table in TABLES:

                index_name = f"idx_{table}_entry_date"

                cur.execute(
                    sql.SQL("""
                        CREATE INDEX IF NOT EXISTS {}
                        ON public.{} (entry_date)
                    """).format(
                        sql.Identifier(index_name),
                        sql.Identifier(table)
                    )
                )

            cur.execute("""
                CREATE INDEX IF NOT EXISTS
                idx_inventory_transactions_date
                ON public.inventory_transactions(entry_date)
            """)

            # Default Inward Type options.
            for option in ("Raw Material", "Scrim", "Others"):

                cur.execute("""
                    INSERT INTO public.dropdown_options
                        (category, option_value)
                    SELECT %s, %s
                    WHERE NOT EXISTS (
                        SELECT 1
                        FROM public.dropdown_options
                        WHERE category = %s
                          AND option_value = %s
                    )
                """, (
                    "inward_type",
                    option,
                    "inward_type",
                    option
                ))

        conn.commit()

    print("Database tables checked successfully.")


# =====================================================
# GET DROPDOWN OPTIONS
# =====================================================

def get_dropdown_options(category):

    with get_connection() as conn:

        with conn.cursor() as cur:

            cur.execute("""
                SELECT DISTINCT option_value
                FROM public.dropdown_options
                WHERE category = %s
                  AND option_value IS NOT NULL
                  AND TRIM(option_value) <> ''
                ORDER BY option_value
            """, (category,))

            return [
                row["option_value"]
                for row in cur.fetchall()
            ]


# =====================================================
# ADD DROPDOWN OPTION
# =====================================================

def add_dropdown_option(category, option_value):

    category = (category or "").strip()
    option_value = (option_value or "").strip()

    if not category or not option_value:
        return False

    with get_connection() as conn:

        with conn.cursor() as cur:

            cur.execute("""
                INSERT INTO public.dropdown_options
                    (category, option_value)
                SELECT %s, %s
                WHERE NOT EXISTS (
                    SELECT 1
                    FROM public.dropdown_options
                    WHERE category = %s
                      AND LOWER(option_value) = LOWER(%s)
                )
            """, (
                category,
                option_value,
                category,
                option_value
            ))

        conn.commit()

    return True


# =====================================================
# DELETE DROPDOWN OPTION
# =====================================================

def delete_dropdown_option(category, option_value):

    with get_connection() as conn:

        with conn.cursor() as cur:

            cur.execute("""
                DELETE FROM public.dropdown_options
                WHERE category = %s
                  AND option_value = %s
            """, (
                category,
                option_value
            ))

        conn.commit()

    return True


# =====================================================
# DATABASE TEST
# =====================================================

if __name__ == "__main__":

    create_tables()

    with get_connection() as conn:

        with conn.cursor() as cur:

            cur.execute("""
                SELECT current_database() AS db
            """)

            result = cur.fetchone()

            print("Connected to database:", result["db"])
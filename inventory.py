
from database import get_connection


INVENTORY_CATEGORIES = {
    "raw_material": "Raw Material",
    "scrim_roll": "Scrim Roll",
    "scrim_dispatch": "Scrim Roll for Dispatch",
    "finished_matte": "Finished Stock Matte & Kingston",
    "finished_gloss": "Gloss, Pvt Lable & Economy",
    "sheet6": "Sheet6 (2)"
}


def create_inventory_tables():
    """Create inventory tables without deleting existing records."""

    with get_connection() as conn:
        with conn.cursor() as cur:

            cur.execute("""
                CREATE TABLE IF NOT EXISTS inventory_items (
                    id BIGSERIAL PRIMARY KEY,
                    category TEXT NOT NULL,
                    item_code TEXT,
                    item_name TEXT NOT NULL,
                    brand TEXT,
                    grade TEXT,
                    gsm NUMERIC DEFAULT 0,
                    size NUMERIC DEFAULT 0,
                    color TEXT,
                    supplier TEXT,
                    uom TEXT,
                    opening_stock NUMERIC DEFAULT 0,
                    opening_stock_secondary NUMERIC DEFAULT 0,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE(category, item_name)
                )
            """)
            cur.execute("""
    ALTER TABLE inventory_items
    ADD COLUMN IF NOT EXISTS opening_stock_tertiary NUMERIC DEFAULT 0
""")

            cur.execute("""
                CREATE TABLE IF NOT EXISTS inventory_movements (
                    id BIGSERIAL PRIMARY KEY,
                    entry_date DATE NOT NULL,
                    item_id BIGINT NOT NULL REFERENCES inventory_items(id),
                    movement_type TEXT NOT NULL,
                    stage TEXT NOT NULL DEFAULT 'general',
                    quantity NUMERIC NOT NULL DEFAULT 0,
                    quantity_secondary NUMERIC DEFAULT 0,
                    reference_no TEXT,
                    remarks TEXT,
                    entered_by TEXT,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)

            cur.execute("""
                CREATE INDEX IF NOT EXISTS idx_inventory_movements_date
                ON inventory_movements(entry_date)
            """)

            cur.execute("""
                CREATE INDEX IF NOT EXISTS idx_inventory_movements_item
                ON inventory_movements(item_id)
            """)

        conn.commit()


def add_inventory_item(
    category,
    item_name,
    item_code=None,
    brand=None,
    grade=None,
    gsm=0,
    size=0,
    color=None,
    supplier=None,
    uom=None,
    opening_stock=0,
    opening_stock_secondary=0,
    opening_stock_tertiary = 0
):
    if category not in INVENTORY_CATEGORIES:
        raise ValueError("Invalid inventory category.")

    if not item_name or not item_name.strip():
        raise ValueError("Item name is required.")

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO inventory_items (
                    category, item_code, item_name, brand,
                    grade, gsm, size, color, supplier, uom,
                    opening_stock, opening_stock_secondary,opening_stock_tertiary
                )
                VALUES (
                    %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s
                )
                ON CONFLICT (category, item_name)
                DO UPDATE SET
                    item_code = EXCLUDED.item_code,
                    brand = EXCLUDED.brand,
                    grade = EXCLUDED.grade,
                    gsm = EXCLUDED.gsm,
                    size = EXCLUDED.size,
                    color = EXCLUDED.color,
                    supplier = EXCLUDED.supplier,
                    uom = EXCLUDED.uom
            """, (
                category, item_code, item_name.strip(), brand,
                grade, gsm, size, color, supplier, uom,
                opening_stock, opening_stock_secondary,opening_stock_tertiary
            ))

        conn.commit()


def get_inventory_items(category=None):
    with get_connection() as conn:
        with conn.cursor() as cur:

            if category:
                if category not in INVENTORY_CATEGORIES:
                    raise ValueError("Invalid inventory category.")

                cur.execute("""
                    SELECT *
                    FROM inventory_items
                    WHERE category = %s
                    ORDER BY item_name
                """, (category,))
            else:
                cur.execute("""
                    SELECT *
                    FROM inventory_items
                    ORDER BY category, item_name
                """)

            return cur.fetchall()


def add_inventory_movement(
    entry_date,
    item_id,
    movement_type,
    quantity,
    stage="general",
    quantity_secondary=0,
    reference_no=None,
    remarks=None,
    entered_by=None
):
    allowed_movements = {
        "inward",
        "in_j",
        "in_a",
        "in_o",
        "in_third",
        "consumption",
        "tape_1",
        "tape_2",
        "coating",
        "out",
        "used",
        "sale",
        "master_inward",
        "master_used",
        "printed_inward",
        "printed_used",
        "finished_inward",
        "finished_sale"
    }

    if movement_type not in allowed_movements:
        raise ValueError("Invalid inventory movement type.")

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO inventory_movements (
                    entry_date, item_id, movement_type, stage,
                    quantity, quantity_secondary,
                    reference_no, remarks, entered_by
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            """, (
                entry_date,
                item_id,
                movement_type,
                stage,
                quantity,
                quantity_secondary,
                reference_no,
                remarks,
                entered_by
            ))

        conn.commit()

def get_item_stock(item_id):

    with get_connection() as conn:
        with conn.cursor() as cur:

            # Get item details
            cur.execute("""
                SELECT
                    id,
                    category,
                    item_code,
                    item_name,
                    opening_stock,
                    opening_stock_secondary,
                    opening_stock_tertiary
                FROM inventory_items
                WHERE id = %s
            """, (item_id,))

            item = cur.fetchone()

            if item is None:
                return None

            category = item["category"]

            # Get all stock movements
            cur.execute("""
                SELECT
                    LOWER(TRIM(COALESCE(stage, ''))) AS stage,
                    LOWER(TRIM(COALESCE(movement_type, ''))) AS movement_type,
                    COALESCE(SUM(quantity), 0) AS total
                FROM inventory_movements
                WHERE item_id = %s
                GROUP BY
                    LOWER(TRIM(COALESCE(stage, ''))),
                    LOWER(TRIM(COALESCE(movement_type, '')))
            """, (item_id,))

            movements = cur.fetchall()

    # Prepare quantity dictionary
    quantities = {}

    for movement in movements:
        key = (
            movement["stage"],
            movement["movement_type"]
        )

        quantities[key] = float(movement["total"] or 0)

    def get_qty(stage, movement_type):
        return quantities.get(
            (stage.lower(), movement_type.lower()),
            0
        )

    opening = float(item["opening_stock"] or 0)

    # RAW MATERIAL
    if category == "raw_material":

        inward = get_qty("inward", "inward")
        in_j = get_qty("in-j", "inward")

        tape_1 = get_qty("tape 1", "consumption")
        tape_2 = get_qty("tape 2", "consumption")
        coating = get_qty("coating", "consumption")
        outward = get_qty("out", "outward")

        balance = (
            opening + inward + in_j
            - tape_1 - tape_2 - coating - outward
        )

        return {
            "opening": opening,
            "inward": inward,
            "in_j": in_j,
            "tape_1": tape_1,
            "tape_2": tape_2,
            "coating": coating,
            "out": outward,
            "balance": balance
        }

    # SCRIM ROLL
    if category in ("scrim_roll", "scrim_dispatch"):

        in_a = get_qty("in.a", "inward")
        in_o = get_qty("in.o", "inward")
        in_third = get_qty("in.3rd", "inward")

        used = get_qty("used", "consumption")
        sale = get_qty("sale", "outward")

        balance = (
            opening + in_a + in_o + in_third
            - used - sale
        )

        return {
            "opening": opening,
            "in_a": in_a,
            "in_o": in_o,
            "in_third": in_third,
            "used": used,
            "sale": sale,
            "balance": balance
        }

    # FINISHED STOCK
    if category in ("finished_matte", "finished_gloss"):

        master_opening = float(item["opening_stock"] or 0)

        printed_opening = float(
            item["opening_stock_secondary"] or 0
        )

        finished_opening = float(
            item["opening_stock_tertiary"] or 0
        )

        master_inward = get_qty("master", "inward")
        master_used = get_qty("master", "consumption")

        printed_inward = get_qty("printed", "inward")
        printed_used = get_qty("printed", "consumption")

        finished_inward = get_qty("finished", "inward")
        finished_sale = get_qty("finished", "outward")

        master_balance = (
            master_opening + master_inward - master_used
        )

        printed_balance = (
            printed_opening + printed_inward - printed_used
        )

        finished_balance = (
            finished_opening + finished_inward - finished_sale
        )

        return {
            "master_opening": master_opening,
            "master_inward": master_inward,
            "master_used": master_used,
            "master_balance": master_balance,

            "printed_opening": printed_opening,
            "printed_inward": printed_inward,
            "printed_used": printed_used,
            "printed_balance": printed_balance,

            "finished_opening": finished_opening,
            "finished_inward": finished_inward,
            "finished_sale": finished_sale,
            "finished_balance": finished_balance
        }

    return {
        "opening": opening,
        "balance": opening
    }

def get_inventory_report(category=None, as_of_date=None):
    items = get_inventory_items(category)
    report = []

    for item in items:
        stock_data = get_item_stock(item["id"], as_of_date)

        if stock_data:
            report.append(stock_data)

    return report

def get_inventory_movements(category=None, limit=500):
    """
    Returns recent inventory movements.
    Existing inventory tables and records are not deleted or modified.
    """
    with get_connection() as conn:
        with conn.cursor() as cur:
            query = """
                SELECT
                    m.id,
                    m.entry_date,
                    i.category,
                    i.item_code,
                    i.item_name,
                    m.movement_type,
                    m.stage,
                    m.quantity,
                    m.quantity_secondary,
                    m.reference_no,
                    m.remarks,
                    m.entered_by
                FROM inventory_movements m
                LEFT JOIN inventory_items i ON i.id = m.item_id
            """
            params = []

            if category:
                query += " WHERE i.category = %s"
                params.append(category)

            query += " ORDER BY m.entry_date DESC, m.id DESC LIMIT %s"
            params.append(limit)

            cur.execute(query, params)
            return cur.fetchall()

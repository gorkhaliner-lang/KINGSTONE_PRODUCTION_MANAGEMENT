import os
import io
from datetime import date
from decimal import Decimal, InvalidOperation

from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, send_file, abort
)
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from psycopg import sql

from database import (
    get_connection,
    create_tables,
    get_dropdown_options,
    add_dropdown_option,
    delete_dropdown_option
)

from inventory import (
    INVENTORY_CATEGORIES,
    create_inventory_tables,
    add_inventory_item,
    get_inventory_items,
    add_inventory_movement,
    get_inventory_report,
    get_inventory_movements
)

load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "change-this-secret-key")

ADMIN_USERNAME = os.getenv("ADMIN_USERNAME", "admin")
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD", "admin123")


# ---------------------------------------------------------
# DATABASE STARTUP
# ---------------------------------------------------------

try:
    create_tables()
    print("Database initialization completed.")
except Exception as exc:
    print("DATABASE INITIALIZATION ERROR:", exc)

try:
    create_inventory_tables()
    print("Inventory tables initialized.")
except Exception as exc:
    print("INVENTORY DATABASE ERROR:", exc)


# ---------------------------------------------------------
# FORM CONFIGURATION
# ---------------------------------------------------------

DEPARTMENTS = {
    "inward": {
        "name": "Factory Inward",
        "sections": {
            "production": {
                "name": "Inward Entry",
                "table": "inward_entries",
                "fields": [
                    ("invoice_no", "Invoice No", "text", ""),
                    ("vendor_name", "Vendor Name", "dropdown:vendor_name", ""),
                    ("product_type", "Product Type", "dropdown:product_type", ""),
                    ("product_name", "Product Name", "dropdown:product_name", ""),
                    ("product_meter", "Product Meter", "number", "0"),
                    ("product_kg", "Product Kgs", "number", "0"),
                    ("product_sqm", "Product SQM", "number", "0"),
                    ("inward_type", "Inward Type", "dropdown:inward_type", ""),
                ]
            }
        }
    },

    "tape": {
        "name": "Tape Line",
        "sections": {
            "production": {
                "name": "Production",
                "table": "tape_production",
                "fields": [
                    ("produced_material", "Produced Material", "dropdown:material", ""),
                    ("produced_kg", "Produced Kg", "number", "0"),
                ]
            },
            "consumption": {
                "name": "Consumption",
                "table": "tape_consumption",
                "fields": [
                    ("rm_type", "RM Type", "dropdown:rm_type", ""),
                    ("rm_name", "RM Name", "dropdown:rm_name", ""),
                    ("rm_quantity", "RM Quantity - Kg", "number", "0"),
                ]
            }
        }
    },

    "weaving": {
        "name": "Weaving Line",
        "sections": {
            "production": {
                "name": "Production",
                "table": "weaving_production",
                "fields": [
                    ("produced_material", "Produced Material", "dropdown:material", ""),
                    ("produced_kg", "Produced Kg", "number", "0"),
                ]
            },
            "consumption": {
                "name": "Consumption",
                "table": "weaving_consumption",
                "fields": [
                    ("rm_type", "RM Type", "dropdown:rm_type", ""),
                    ("rm_name", "RM Name", "dropdown:rm_name", ""),
                    ("rm_quantity", "RM Quantity - Kg", "number", "0"),
                ]
            }
        }
    },

    "coating": {
        "name": "Coating Line",
        "sections": {
            "production": {
                "name": "Production",
                "table": "coating_production",
                "fields": [
                    ("inward_material", "Inward Material", "dropdown:material", ""),
                    ("inward_product", "Inward Product", "dropdown:product_name", ""),
                    ("inward_meter", "Inward Meter", "number", "0"),
                    ("inward_kg", "Inward Kg", "number", "0"),
                    ("outward_material", "Outward Material", "dropdown:material", ""),
                    ("outward_product", "Outward Product", "dropdown:product_name", ""),
                    ("outward_meter", "Outward Meter", "number", "0"),
                    ("outward_kg", "Outward Kg", "number", "0"),
                ]
            },
            "consumption": {
                "name": "Consumption",
                "table": "coating_consumption",
                "fields": [
                    ("rm_type", "RM Type", "dropdown:rm_type", ""),
                    ("rm_name", "RM Name", "dropdown:rm_name", ""),
                    ("rm_quantity", "RM Quantity - Kg", "number", "0"),
                ]
            }
        }
    },

    "printing": {
        "name": "Printing Line",
        "sections": {
            "production": {
                "name": "Production",
                "table": "printing_production",
                "fields": [
                    ("inward_material", "Inward Material", "dropdown:material", ""),
                    ("inward_product", "Inward Product", "dropdown:product_name", ""),
                    ("inward_meter", "Inward Meter", "number", "0"),
                    ("inward_kg", "Inward Kg", "number", "0"),
                    ("outward_material", "Outward Material", "dropdown:material", ""),
                    ("outward_product", "Outward Product", "dropdown:product_name", ""),
                    ("outward_meter", "Outward Meter", "number", "0"),
                    ("outward_kg", "Outward Kg", "number", "0"),
                ]
            },
            "consumption": {
                "name": "Consumption",
                "table": "printing_consumption",
                "fields": [
                    ("rm_type", "RM Type", "dropdown:rm_type", ""),
                    ("rm_name", "RM Name", "dropdown:rm_name", ""),
                    ("rm_quantity", "RM Quantity - Kg", "number", "0"),
                ]
            }
        }
    },

    "rewinding": {
        "name": "Rewinding Line",
        "sections": {
            "production": {
                "name": "Production",
                "table": "rewinding_production",
                "fields": [
                    ("inward_material", "Inward Material", "dropdown:material", ""),
                    ("inward_product", "Inward Product", "dropdown:product_name", ""),
                    ("inward_meter", "Inward Meter", "number", "0"),
                    ("inward_kg", "Inward Kg", "number", "0"),
                    ("outward_material", "Outward Material", "dropdown:material", ""),
                    ("outward_product", "Outward Product", "dropdown:product_name", ""),
                    ("outward_meter", "Outward Meter", "number", "0"),
                    ("outward_kg", "Outward Kg", "number", "0"),
                ]
            },
            "consumption": {
                "name": "Consumption",
                "table": "rewinding_consumption",
                "fields": [
                    ("rm_type", "RM Type", "dropdown:rm_type", ""),
                    ("rm_name", "RM Name", "dropdown:rm_name", ""),
                    ("rm_quantity", "RM Quantity - Kg", "number", "0"),
                ]
            }
        }
    },

    "outward": {
        "name": "Factory Outward",
        "sections": {
            "production": {
                "name": "Outward Entry",
                "table": "outward_entries",
                "fields": [
                    ("product_type", "Product Type", "dropdown:product_type", ""),
                    ("product_name", "Product Name", "dropdown:product_name", ""),
                    ("product_meter", "Product Meter", "number", "0"),
                    ("product_kg", "Product Kgs", "number", "0"),
                    ("product_sqm", "Product SQM", "number", "0"),
                    ("outward_type", "Outward Type", "dropdown:outward_type", ""),
                ]
            }
        }
    }
}


ALLOWED_TABLES = {
    "inward_entries",
    "outward_entries",
    "tape_production",
    "tape_consumption",
    "weaving_production",
    "weaving_consumption",
    "coating_production",
    "coating_consumption",
    "printing_production",
    "printing_consumption",
    "rewinding_production",
    "rewinding_consumption",
}

DROPDOWN_CATEGORIES = {
    "vendor_name": "Vendor Name",
    "product_type": "Product Type",
    "product_name": "Product Name",
    "inward_type": "Inward Type",
    "outward_type": "Outward Type",
    "material": "Material",
    "rm_type": "RM Type",
    "rm_name": "RM Name",
}
# ---------------------------------------------------------
# LOGIN HELPERS
# ---------------------------------------------------------

def login_required():
    if not session.get("logged_in"):
        return redirect(url_for("login"))
    return None


def get_department_section(department, section):
    dept = DEPARTMENTS.get(department)
    if not dept:
        return None

    details = dept["sections"].get(section)
    if not details:
        return None

    if details["table"] not in ALLOWED_TABLES:
        return None

    return details


def get_form_options(fields):
    options = {}

    for field, label, kind, default in fields:
        if kind.startswith("dropdown:"):
            category = kind.split(":", 1)[1]
            options[category] = get_dropdown_options(category)

    return options


def parse_form_value(value, kind):
    value = (value or "").strip()

    if kind == "number":
        if not value:
            return Decimal("0")

        try:
            return Decimal(value)
        except InvalidOperation:
            raise ValueError("Please enter a valid number.")

    return value if value else None


def get_next_serial(table, entry_date):
    if table not in ALLOWED_TABLES:
        raise ValueError("Invalid table.")

    query = sql.SQL("""
        SELECT COALESCE(MAX(serial_no), 0) + 1 AS next_no
        FROM {}
        WHERE entry_date = %s
    """).format(sql.Identifier(table))

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(query, (entry_date,))
            result = cur.fetchone()
            return result["next_no"]


# ---------------------------------------------------------
# LOGIN / LOGOUT
# ---------------------------------------------------------

@app.route("/", methods=["GET", "POST"])
def login():
    if session.get("logged_in"):
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session.clear()
            session["logged_in"] = True
            session["username"] = username
            return redirect(url_for("dashboard"))

        flash("Incorrect username or password.", "error")

    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ---------------------------------------------------------
# DASHBOARD
# ---------------------------------------------------------

@app.route("/dashboard")
def dashboard():
    check = login_required()
    if check:
        return check

    return render_template(
        "dashboard.html",
        departments=DEPARTMENTS
    )


# ---------------------------------------------------------
# DEPARTMENT FORM
# ---------------------------------------------------------

@app.route("/department/<department>")
def department_page(department):
    check = login_required()
    if check:
        return check

    dept = DEPARTMENTS.get(department)
    if not dept:
        abort(404)

    sections = []

    for section_key, details in dept["sections"].items():
        sections.append({
            "key": section_key,
            "name": details["name"],
            "fields": details["fields"],
            "options": get_form_options(details["fields"])
        })

    return render_template(
        "departments.html",
        department=department,
        dept=dept,
        sections=sections,
        today=date.today().isoformat()
    )


# ---------------------------------------------------------
# SAVE ENTRY
# ---------------------------------------------------------

@app.route("/save/<department>/<section>", methods=["POST"])
def save_entry(department, section):
    check = login_required()
    if check:
        return check

    details = get_department_section(department, section)
    if not details:
        abort(404)

    entry_date = request.form.get("entry_date", "").strip()

    if not entry_date:
        flash("Please select entry date.", "error")
        return redirect(url_for(
            "department_page",
            department=department
        ))

    try:
        columns = ["entry_date", "serial_no", "entered_by"]

        values = [
            entry_date,
            get_next_serial(details["table"], entry_date),
            session.get("username", "admin")
        ]

        for field, label, kind, default in details["fields"]:
            columns.append(field)
            values.append(
                parse_form_value(request.form.get(field), kind)
            )

        query = sql.SQL(
            "INSERT INTO {} ({}) VALUES ({})"
        ).format(
            sql.Identifier(details["table"]),
            sql.SQL(", ").join(
                map(sql.Identifier, columns)
            ),
            sql.SQL(", ").join(
                sql.Placeholder() for _ in values
            )
        )

        with get_connection() as conn:
            with conn.cursor() as cur:
                cur.execute(query, values)

            conn.commit()

        flash("Entry saved successfully.", "success")

        return redirect(url_for(
            "records",
            department=department,
            section=section
        ))

    except Exception as exc:
        app.logger.exception("Save entry failed")

        flash(
            f"Could not save entry: {exc}",
            "error"
        )

        return redirect(url_for(
            "department_page",
            department=department
        ))


# ---------------------------------------------------------
# VIEW RECORDS
# ---------------------------------------------------------

@app.route("/records/<department>/<section>")
def records(department, section):
    check = login_required()
    if check:
        return check

    details = get_department_section(department, section)

    if not details:
        abort(404)

    selected_date = request.args.get(
        "entry_date", ""
    ).strip()

    query = sql.SQL(
        "SELECT * FROM {}"
    ).format(
        sql.Identifier(details["table"])
    )

    params = []

    if selected_date:
        query += sql.SQL(" WHERE entry_date = %s")
        params.append(selected_date)

    query += sql.SQL(
        " ORDER BY entry_date DESC, serial_no DESC, id DESC"
    )

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(query, params)
            rows = cur.fetchall()

    return render_template(
        "records.html",
        department=department,
        section=section,
        details=details,
        rows=rows,
        selected_date=selected_date
    )


# ---------------------------------------------------------
# EDIT RECORD
# ---------------------------------------------------------

@app.route(
    "/edit/<department>/<section>/<int:record_id>",
    methods=["GET", "POST"]
)
def edit_record(department, section, record_id):
    check = login_required()
    if check:
        return check
    
    details = get_department_section(department, section)

    if not details:
        abort(404)

    table = details["table"]

    if request.method == "POST":
        try:
            update_columns = ["entry_date"]
            values = [request.form.get("entry_date")]

            for field, label, kind, default in details["fields"]:
                update_columns.append(field)
                values.append(
                    parse_form_value(request.form.get(field), kind)
                )

            assignments = [
                sql.SQL("{} = %s").format(sql.Identifier(column))
                for column in update_columns
            ]

            query = sql.SQL(
                "UPDATE {} SET {} WHERE id = %s"
            ).format(
                sql.Identifier(table),
                sql.SQL(", ").join(assignments)
            )

            values.append(record_id)

            with get_connection() as conn:
                with conn.cursor() as cur:
                    cur.execute(query, values)
                    if cur.rowcount == 0:
                        abort(404)
                conn.commit()

            flash("Record updated successfully.", "success")
            return redirect(url_for(
                "records",
                department=department,
                section=section
            ))

        except Exception as exc:
            app.logger.exception("Edit record failed")
            flash(f"Could not update record: {exc}", "error")

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                sql.SQL("SELECT * FROM {} WHERE id = %s").format(
                    sql.Identifier(table)
                ),
                (record_id,)
            )
            record = cur.fetchone()

    if not record:
        abort(404)

    return render_template(
        "edit.html",
        department=department,
        section=section,
        details=details,
        record=record,
        options=get_form_options(details["fields"])
    )


# ---------------------------------------------------------
# DELETE RECORD
# ---------------------------------------------------------

@app.route(
    "/delete/<department>/<section>/<int:record_id>",
    methods=["POST"]
)
def delete_record(department, section, record_id):
    check = login_required()
    if check:
        return check

    details = get_department_section(department, section)
    if not details:
        abort(404)

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                sql.SQL("DELETE FROM {} WHERE id = %s").format(
                    sql.Identifier(details["table"])
                ),
                (record_id,)
            )
        conn.commit()

    flash("Record deleted.", "success")

    return redirect(url_for(
        "records",
        department=department,
        section=section
    ))


# ---------------------------------------------------------
# DROPDOWN SETTINGS
# ---------------------------------------------------------

@app.route("/dropdown-settings", methods=["GET", "POST"])
def dropdown_settings():
    check = login_required()
    if check:
        return check

    if request.method == "POST":
        category = request.form.get("category", "").strip()
        option_value = request.form.get("option_value", "").strip()

        if category not in DROPDOWN_CATEGORIES:
            flash("Invalid dropdown category.", "error")

        elif not option_value:
            flash("Please enter an option.", "error")

        else:
            try:
                add_dropdown_option(category, option_value)
                flash("Dropdown option added.", "success")

            except Exception as exc:
                flash(f"Could not add option: {exc}", "error")

        return redirect(url_for("dropdown_settings"))

    options = {
        category: get_dropdown_options(category)
        for category in DROPDOWN_CATEGORIES
    }

    return render_template(
        "dropdown_settings.html",
        categories=DROPDOWN_CATEGORIES,
        options=options
    )


@app.route("/dropdown-settings/delete", methods=["POST"])
def dropdown_delete():
    check = login_required()
    if check:
        return check

    category = request.form.get("category", "").strip()
    option_value = request.form.get("option_value", "").strip()

    if category in DROPDOWN_CATEGORIES and option_value:
        delete_dropdown_option(category, option_value)
        flash("Dropdown option deleted.", "success")

    return redirect(url_for("dropdown_settings"))


# ---------------------------------------------------------
# PRODUCT MASTER
# ---------------------------------------------------------

PRODUCT_FIELDS = {
    "ecp": [
        "Product Name", "Labels", "Roll GSM", "Tarp GSM",
        "Width", "Finish", "ISI mark", "Available Colors"
    ],
    "geo": [
        "Product Name", "Protection Layers", "Roll GSM",
        "Width", "Finish",
        "Indian Standard IS 15351 Qualification",
        "Colours"
    ]
}


@app.route("/product-master")
def product_master():
    check = login_required()
    if check:
        return check

    products = {"ecp": [], "geo": []}

    with get_connection() as conn:
        with conn.cursor() as cur:
            for category in ("ecp", "geo"):
                cur.execute(
                    sql.SQL(
                        "SELECT id, data FROM {} ORDER BY id DESC"
                    ).format(
                        sql.Identifier(f"{category}_products")
                    )
                )
                products[category] = cur.fetchall()

    return render_template(
        "product_master.html",
        products=products,
        product_fields=PRODUCT_FIELDS
    )


@app.route("/product-master/save/<category>", methods=["POST"])
def save_product(category):
    check = login_required()
    if check:
        return check

    if category not in PRODUCT_FIELDS:
        abort(404)

    data = {}

    for field in PRODUCT_FIELDS[category]:
        data[field] = request.form.get(field, "").strip()

    if not data.get("Product Name"):
        flash("Product Name is required.", "error")
        return redirect(url_for("product_master"))

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                sql.SQL("INSERT INTO {} (data) VALUES (%s)").format(
                    sql.Identifier(f"{category}_products")
                ),
                (data,)
            )
        conn.commit()

    flash(f"{category.upper()} product saved.", "success")
    return redirect(url_for("product_master"))


# ---------------------------------------------------------
# COMBINED EXCEL REPORT - ONE SELECTED DATE
# ---------------------------------------------------------

REPORT_SECTIONS = [
    ("Coating Line - Production", "coating_production"),
    ("Coating Line - Consumption", "coating_consumption"),
    ("Tape Line - Production", "tape_production"),
    ("Tape Line - Consumption", "tape_consumption"),
    ("Printing Line - Production", "printing_production"),
    ("Printing Line - Consumption", "printing_consumption"),
    ("Weaving Line - Production", "weaving_production"),
    ("Weaving Line - Consumption", "weaving_consumption"),
    ("Inward", "inward_entries"),
    ("Rewinding - Production", "rewinding_production"),
    ("Rewinding - Consumption", "rewinding_consumption"),
    ("Outward", "outward_entries"),
]


@app.route("/report", methods=["GET", "POST"])
def report():
    check = login_required()
    if check:
        return check

    if request.method == "GET":
        return render_template(
            "report.html",
            today=date.today().isoformat()
        )

    selected_date = request.form.get("entry_date", "").strip()

    if not selected_date:
        flash("Please select a date.", "error")
        return redirect(url_for("report"))

    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)

    with get_connection() as conn:
        with conn.cursor() as cur:

            for sheet_name, table in REPORT_SECTIONS:
                if table not in ALLOWED_TABLES:
                    continue

                cur.execute(
                    sql.SQL(
                        "SELECT * FROM {} "
                        "WHERE entry_date = %s "
                        "ORDER BY serial_no, id"
                    ).format(sql.Identifier(table)),
                    (selected_date,)
                )

                rows = cur.fetchall()
                worksheet = workbook.create_sheet(sheet_name[:31])

                if rows:
                    headers = list(rows[0].keys())

                else:
                    cur.execute(
                        sql.SQL("""
                            SELECT column_name
                            FROM information_schema.columns
                            WHERE table_schema = current_schema()
                              AND table_name = %s
                            ORDER BY ordinal_position
                        """),
                        (table,)
                    )

                    headers = [
                        r["column_name"] for r in cur.fetchall()
                    ]

                worksheet.append(headers)

                for cell in worksheet[1]:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill(
                        "solid",
                        fgColor="176B45"
                    )
                    cell.alignment = Alignment(horizontal="center")

                for row in rows:
                    worksheet.append([
                        row.get(header) for header in headers
                    ])

                worksheet.freeze_panes = "A2"
                worksheet.auto_filter.ref = worksheet.dimensions

                for column_cells in worksheet.columns:
                    letter = column_cells[0].column_letter

                    worksheet.column_dimensions[letter].width = min(
                        max(
                            max(
                                len(str(cell.value or ""))
                                for cell in column_cells
                            ) + 2,
                            12
                        ),
                        30
                    )

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=(
            f"Kingstone_Combined_Report_{selected_date}.xlsx"
        ),
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# ---------------------------------------------------------
# HEALTH CHECK
# ---------------------------------------------------------

@app.route("/health")
def health():
    try:
        with get_connection() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT 1")
                cur.fetchone()

        return {
            "status": "ok",
            "database": "connected"
        }, 200

    except Exception as exc:
        app.logger.exception("Health check failed")

        return {
            "status": "error",
            "message": str(exc)
        }, 500


# ---------------------------------------------------------
# ERROR HANDLERS
# ---------------------------------------------------------

@app.errorhandler(404)
def not_found(error):
    return "Page not found. Please check the URL.", 404


@app.errorhandler(500)
def server_error(error):
    app.logger.exception("Internal server error")
    return "Internal server error. Please check Render Logs.", 500
# ---------------------------------------------------------
# INVENTORY ROUTES
# ---------------------------------------------------------

INVENTORY_MOVEMENT_TYPES = [
    ("inward", "Inward"),
    ("in_j", "In-J"),
    ("in_a", "In-A"),
    ("in_o", "In-O"),
    ("in_third", "Other Inward"),
    ("consumption", "Consumption"),
    ("tape_1", "Tape 1"),
    ("tape_2", "Tape 2"),
    ("coating", "Coating"),
    ("out", "Out"),
    ("used", "Used"),
    ("sale", "Sale"),
    ("master_inward", "Master Inward"),
    ("master_used", "Master Used"),
    ("printed_inward", "Printed Inward"),
    ("printed_used", "Printed Used"),
    ("finished_inward", "Finished Inward"),
    ("finished_sale", "Finished Sale"),
]


@app.route("/inventory/history")
def inventory_history():
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    selected_category = request.args.get("category", "").strip()

    if selected_category not in INVENTORY_CATEGORIES:
        selected_category = ""

    movements = get_inventory_movements(
        category=selected_category or None
    )

    return render_template(
        "inventory_history.html",
        movements=movements,
        categories=INVENTORY_CATEGORIES,
        selected_category=selected_category
    )


@app.route("/inventory")
def inventory():
    check = login_required()
    if check:
        return check

    selected_category = request.args.get(
        "category", ""
    ).strip() or None

    try:
        items = get_inventory_items(selected_category)
        stock_rows = get_inventory_report(selected_category)

        return render_template(
            "inventory.html",
            categories=INVENTORY_CATEGORIES,
            movement_types=INVENTORY_MOVEMENT_TYPES,
            items=items,
            stock_rows=stock_rows,
            selected_category=selected_category or "",
            today=date.today().isoformat()
        )

    except Exception as exc:
        app.logger.exception("Inventory page failed")
        flash(
            f"Inventory could not be loaded: {exc}",
            "error"
        )
        return redirect(url_for("dashboard"))


@app.route("/inventory/add-item", methods=["POST"])
def inventory_add_item():
    check = login_required()
    if check:
        return check

    try:
        add_inventory_item(
            category=request.form.get("category", "").strip(),
            item_name=request.form.get("item_name", "").strip(),
            item_code=request.form.get("item_code", "").strip() or None,
            brand=request.form.get("brand", "").strip() or None,
            grade=request.form.get("grade", "").strip() or None,
            gsm=request.form.get("gsm") or 0,
            size=request.form.get("size") or 0,
            color=request.form.get("color", "").strip() or None,
            supplier=request.form.get("supplier", "").strip() or None,
            uom=request.form.get("uom", "").strip() or None,
            opening_stock=request.form.get("opening_stock") or 0,
            opening_stock_secondary=request.form.get(
                "opening_stock_secondary"
            ) or 0
        )

        flash("Inventory item saved.", "success")

    except Exception as exc:
        app.logger.exception("Inventory item save failed")
        flash(
            f"Could not save inventory item: {exc}",
            "error"
        )

    return redirect(url_for("inventory"))


@app.route("/inventory/add-movement", methods=["POST"])
def inventory_add_movement():
    check = login_required()
    if check:
        return check

    try:
        add_inventory_movement(
            entry_date=request.form.get("entry_date"),
            item_id=int(request.form.get("item_id")),
            movement_type=request.form.get("movement_type"),
            stage=request.form.get("stage", "general"),
            quantity=request.form.get("quantity") or 0,
            quantity_secondary=request.form.get(
                "quantity_secondary"
            ) or 0,
            reference_no=request.form.get(
                "reference_no", ""
            ).strip() or None,
            remarks=request.form.get(
                "remarks", ""
            ).strip() or None,
            entered_by=session.get("username", "admin")
        )

        flash("Stock movement saved.", "success")

    except Exception as exc:
        app.logger.exception("Inventory movement save failed")
        flash(
            f"Could not save stock movement: {exc}",
            "error"
        )

    return redirect(url_for("inventory"))


# ---------------------------------------------------------
# RUN APPLICATION
# ---------------------------------------------------------

if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.getenv("PORT", 5000)),
        debug=False
    )
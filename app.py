
import os
import sqlite3
from functools import wraps
from decimal import Decimal, InvalidOperation

from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, jsonify
)
from openpyxl import load_workbook

app = Flask(__name__)
app.secret_key = os.environ.get(
    "GROCERY_SECRET_KEY", "change-this-secret-key"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "grocery.db")

# Palitan ang mga ito bago gamitin sa totoong store.
ADMIN_USERNAME = os.environ.get("GROCERY_ADMIN", "admin")
ADMIN_PASSWORD = os.environ.get("GROCERY_PASSWORD", "admin123")


def get_db():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS products (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                barcode TEXT UNIQUE,
                item TEXT NOT NULL,
                retail_price REAL NOT NULL,
                wholesale_price REAL NOT NULL
            )
        """)


def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("admin_logged_in"):
            return redirect(url_for("admin_login"))
        return view(*args, **kwargs)
    return wrapped


def normalize_header(value):
    return " ".join(
        str(value or "").strip().lower().replace("_", " ").split()
    )


def clean_barcode(value):
    if value is None:
        return ""

    # Panatilihin ang barcode bilang text hangga't maaari.
    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def clean_price(value, column_name):
    if value is None or str(value).strip() == "":
        raise ValueError(f"May kulang na {column_name}.")

    try:
        number = Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, ValueError):
        raise ValueError(f"Invalid na presyo sa {column_name}: {value}")

    if not number.is_finite() or number < 0:
        raise ValueError(f"Invalid na presyo sa {column_name}: {value}")

    return float(number)


@app.route("/")
def index():
    query = request.args.get("q", "").strip()

    with get_db() as conn:
        if query:
            products = conn.execute("""
                SELECT barcode, item, retail_price, wholesale_price
                FROM products
                WHERE item LIKE ? OR barcode = ?
                ORDER BY item COLLATE NOCASE
                LIMIT 100
            """, (f"%{query}%", query)).fetchall()
        else:
            products = conn.execute("""
                SELECT barcode, item, retail_price, wholesale_price
                FROM products
                ORDER BY item COLLATE NOCASE
                LIMIT 100
            """).fetchall()

    return render_template(
        "index.html", products=products, query=query
    )


@app.route("/api/products")
def api_products():
    query = request.args.get("q", "").strip()

    with get_db() as conn:
        if query:
            rows = conn.execute("""
                SELECT barcode, item, retail_price, wholesale_price
                FROM products
                WHERE item LIKE ? OR barcode = ?
                ORDER BY item COLLATE NOCASE
                LIMIT 100
            """, (f"%{query}%", query)).fetchall()
        else:
            rows = conn.execute("""
                SELECT barcode, item, retail_price, wholesale_price
                FROM products
                ORDER BY item COLLATE NOCASE
                LIMIT 100
            """).fetchall()

    return jsonify([dict(row) for row in rows])


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        username = request.form.get("username", "")
        password = request.form.get("password", "")

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session.clear()
            session["admin_logged_in"] = True
            return redirect(url_for("admin"))

        flash("Mali ang username o password.", "error")

    return render_template("admin_login.html")


@app.route("/admin/logout")
def admin_logout():
    session.clear()
    return redirect(url_for("admin_login"))


@app.route("/admin")
@admin_required
def admin():
    with get_db() as conn:
        count = conn.execute(
            "SELECT COUNT(*) FROM products"
        ).fetchone()[0]

    return render_template("admin.html", product_count=count)


@app.route("/admin/upload", methods=["POST"])
@admin_required
def upload_excel():
    file = request.files.get("excel_file")

    if not file or not file.filename:
        flash("Pumili muna ng Excel file.", "error")
        return redirect(url_for("admin"))

    if not file.filename.lower().endswith((".xlsx", ".xlsm")):
        flash("Excel .xlsx o .xlsm file lamang ang puwede.", "error")
        return redirect(url_for("admin"))

    try:
        workbook = load_workbook(file, read_only=True, data_only=True)
        sheet = workbook.active

        header_row = next(sheet.iter_rows(values_only=True), None)
        if not header_row:
            raise ValueError("Walang laman ang Excel file.")

        headers = {
            normalize_header(value): index
            for index, value in enumerate(header_row)
            if value is not None
        }

        required = ["item", "retail price", "wholesale price"]
        missing = [name for name in required if name not in headers]

        if missing:
            raise ValueError(
                "Kulang ang required columns: " + ", ".join(missing)
                + ". Gamitin ang headers: Barcode, Item, "
                  "Retail Price, Wholesale Price."
            )

        rows_to_save = []
        seen_barcodes = set()

        for row_number, row in enumerate(
            sheet.iter_rows(min_row=2, values_only=True), start=2
        ):
            if not row or all(v is None for v in row):
                continue

            def cell(header):
                index = headers.get(header)
                return row[index] if index is not None and index < len(row) else None

            item = str(cell("item") or "").strip()
            barcode = clean_barcode(cell("barcode"))

            if not item:
                raise ValueError(
                    f"Row {row_number}: kulang ang Item name."
                )

            retail = clean_price(cell("retail price"), "Retail Price")
            wholesale = clean_price(
                cell("wholesale price"), "Wholesale Price"
            )

            if barcode:
                if barcode in seen_barcodes:
                    raise ValueError(
                        f"Duplicate barcode sa Excel: {barcode}"
                    )
                seen_barcodes.add(barcode)

            rows_to_save.append(
                (barcode or None, item, retail, wholesale)
            )

        workbook.close()

        if not rows_to_save:
            raise ValueError("Walang product rows na nakita sa Excel.")

        # Palitan ang buong listahan sa iisang transaction.
        # Kapag may database error, ire-rollback ang pagbabago.
        with get_db() as conn:
            conn.execute("DELETE FROM products")
            conn.executemany("""
                INSERT INTO products
                    (barcode, item, retail_price, wholesale_price)
                VALUES (?, ?, ?, ?)
            """, rows_to_save)

        flash(
            f"Success! Na-update ang {len(rows_to_save)} products.",
            "success"
        )

    except Exception as exc:
        flash(f"Upload failed: {exc}", "error")

    return redirect(url_for("admin"))


init_db()

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)

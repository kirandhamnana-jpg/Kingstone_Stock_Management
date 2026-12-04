import os
import hmac
from datetime import timedelta
from pathlib import Path
from io import BytesIO

from flask import (
    Flask, render_template, request,
    redirect, url_for, flash, send_file,
    session
)

from database import (
    create_tables,
    save_stock_entry,
    save_raw_material_entry,
    save_scrim_stock_entry,
    get_connection
)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


# ==========================================
# APPLICATION CONFIGURATION
# ==========================================

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE_DIR / "templates"

app = Flask(
    __name__,
    template_folder=str(TEMPLATE_DIR)
)

app.secret_key = os.environ.get("SECRET_KEY")

if not app.secret_key:
    raise RuntimeError("SECRET_KEY environment variable is missing.")

ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD")

if not ADMIN_USERNAME or not ADMIN_PASSWORD:
    raise RuntimeError(
        "ADMIN_USERNAME or ADMIN_PASSWORD environment variable is missing."
    )

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=True,
    PERMANENT_SESSION_LIFETIME=timedelta(hours=8)
)

# Check that the login template exists
if not (TEMPLATE_DIR / "login.html").is_file():
    raise RuntimeError(
        f"login.html not found. Expected location: {TEMPLATE_DIR / 'login.html'}"
    )

create_tables()


# ==========================================
# ADMIN LOGIN SECURITY
# ==========================================

@app.before_request
def require_admin_login():

    allowed_endpoints = {"login", "static"}

    if request.endpoint in allowed_endpoints:
        return

    if not session.get("admin_logged_in"):
        return redirect(url_for("login"))


# ==========================================
# LOGIN PAGE
# ==========================================

@app.route("/login", methods=["GET", "POST"])
def login():

    if session.get("admin_logged_in"):
        return redirect(url_for("dashboard"))

    if request.method == "POST":

        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        username_valid = hmac.compare_digest(
            username.encode("utf-8"),
            ADMIN_USERNAME.encode("utf-8")
        )

        password_valid = hmac.compare_digest(
            password.encode("utf-8"),
            ADMIN_PASSWORD.encode("utf-8")
        )

        if username_valid and password_valid:

            session.clear()
            session["admin_logged_in"] = True
            session.permanent = True

            flash("Login successful. Welcome, Admin!", "success")

            return redirect(url_for("dashboard"))

        flash("Invalid username or password.", "error")

    return render_template("login.html")


# ==========================================
# LOGOUT
# ==========================================

@app.route("/logout", methods=["POST"])
def logout():

    session.clear()

    flash("You have been logged out successfully.", "success")

    return redirect(url_for("login"))


# ==========================================
# DASHBOARD
# ==========================================

@app.route("/")
def dashboard():
    return render_template("dashboard.html")


# ==========================================
# FORM 1: PRODUCT STOCK
# ==========================================

@app.route("/product_stock", methods=["GET", "POST"])
def product_stock():

    if request.method == "POST":
        try:
            data = {
                "entry_date": request.form.get("entry_date"),
                "product_name": request.form.get("product_name"),
                "gsm": request.form.get("gsm"),
                "size": request.form.get("size"),
                "color": request.form.get("color"),
                "uom": request.form.get("uom"),
                "master_inward": request.form.get("master_inward") or 0,
                "master_used": request.form.get("master_used") or 0,
                "printed_inward": request.form.get("printed_inward") or 0,
                "printed_used": request.form.get("printed_used") or 0,
                "finished_inward": request.form.get("finished_inward") or 0,
                "finished_sale": request.form.get("finished_sale") or 0
            }

            if not data["entry_date"] or not data["product_name"]:
                flash("Please enter the date and select a product.", "error")
                return redirect(url_for("product_stock"))

            save_stock_entry(data)

            flash("Stock entry saved successfully!", "success")
            return redirect(url_for("product_stock"))

        except Exception as e:
            print("Product Stock saving error:", e)
            flash("Unable to save stock entry. Check the terminal.", "error")

    return render_template("stock_entry.html")


# ==========================================
# PRODUCT STOCK RECORDS
# ==========================================

@app.route("/product_stock_records")
def product_stock_records():

    selected_date = request.args.get("date", "")
    selected_product = request.args.get("product", "")
    selected_gsm = request.args.get("gsm", "")
    selected_color = request.args.get("color", "")

    query = """
        SELECT id, entry_date, product_name, gsm, size, color, uom,
        master_inward, master_used, master_stock,
        printed_inward, printed_used, printed_stock,
        finished_inward, finished_sale, finished_stock
        FROM stock_entries WHERE 1=1
    """

    params = []

    for column, value in [
        ("entry_date", selected_date),
        ("product_name", selected_product),
        ("gsm", selected_gsm),
        ("color", selected_color)
    ]:
        if value:
            query += f" AND {column} = %s"
            params.append(value)

    query += " ORDER BY entry_date DESC, id DESC"

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(query, params)
            records = cur.fetchall()

            cur.execute("""
                SELECT DISTINCT product_name FROM stock_entries
                WHERE product_name IS NOT NULL ORDER BY product_name
            """)
            products = [r[0] for r in cur.fetchall()]

            cur.execute("""
                SELECT DISTINCT gsm FROM stock_entries
                WHERE gsm IS NOT NULL AND gsm != '' ORDER BY gsm
            """)
            gsm_list = [r[0] for r in cur.fetchall()]

            cur.execute("""
                SELECT DISTINCT color FROM stock_entries
                WHERE color IS NOT NULL AND color != '' ORDER BY color
            """)
            colors = [r[0] for r in cur.fetchall()]

    return render_template(
        "product_stock_records.html",
        records=records,
        products=products,
        gsm_list=gsm_list,
        colors=colors,
        selected_date=selected_date,
        selected_product=selected_product,
        selected_gsm=selected_gsm,
        selected_color=selected_color
    )


# ==========================================
# PRODUCT STOCK EXCEL EXPORT
# ==========================================

@app.route("/export_product_stock")
def export_product_stock():

    selected_date = request.args.get("date", "")
    selected_product = request.args.get("product", "")
    selected_gsm = request.args.get("gsm", "")
    selected_color = request.args.get("color", "")

    query = """
        SELECT entry_date, product_name, gsm, size, color, uom,
        master_inward, master_used, master_stock,
        printed_inward, printed_used, printed_stock,
        finished_inward, finished_sale, finished_stock
        FROM stock_entries WHERE 1=1
    """

    params = []

    for column, value in [
        ("entry_date", selected_date),
        ("product_name", selected_product),
        ("gsm", selected_gsm),
        ("color", selected_color)
    ]:
        if value:
            query += f" AND {column} = %s"
            params.append(value)

    query += " ORDER BY entry_date DESC, id DESC"

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(query, params)
            records = cur.fetchall()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Product Stock"

    headers = [
        "SR No.", "Date", "Product / Brand Name", "GSM", "Size",
        "Color", "UOM", "Master Inward", "Master Used", "Master Stock",
        "Printed Inward", "Printed Used", "Printed Stock",
        "Finished Inward", "Finished Sale", "Finished Stock"
    ]

    sheet.append(headers)
    style_header(sheet)

    for index, row in enumerate(records, start=1):
        sheet.append([index] + list(row))

    prepare_excel(sheet)

    return excel_response(workbook, "Kingstone_Product_Stock.xlsx")


# ==========================================
# FORM 2: RAW MATERIAL STOCK
# ==========================================

@app.route("/raw_material_stock", methods=["GET", "POST"])
def raw_material_stock():

    if request.method == "POST":
        try:
            data = {
                "entry_date": request.form.get("entry_date"),
                "system_head": request.form.get("system_head"),
                "grade": request.form.get("grade"),
                "manufacturer_supplier": request.form.get("manufacturer_supplier"),
                "used_at": request.form.get("used_at"),
                "uom": request.form.get("uom"),
                "inward": request.form.get("inward") or 0,
                "in_j": request.form.get("in_j") or 0,
                "tape_1": request.form.get("tape_1") or 0,
                "tape_2": request.form.get("tape_2") or 0,
                "coating": request.form.get("coating") or 0,
                "out_quantity": request.form.get("out_quantity") or 0
            }

            if not data["entry_date"] or not data["system_head"]:
                flash("Please enter the date and System Head.", "error")
                return redirect(url_for("raw_material_stock"))

            save_raw_material_entry(data)

            flash("Raw Material Stock entry saved successfully!", "success")
            return redirect(url_for("raw_material_stock"))

        except Exception as e:
            print("Raw Material saving error:", e)
            flash("Unable to save Raw Material entry. Check the terminal.", "error")

    return render_template("raw_material_stock.html")


# ==========================================
# RAW MATERIAL RECORDS
# ==========================================

@app.route("/raw_material_stock_records")
def raw_material_stock_records():

    selected_date = request.args.get("date", "")
    selected_system_head = request.args.get("system_head", "")
    selected_supplier = request.args.get("supplier", "")
    selected_used_at = request.args.get("used_at", "")

    query = """
        SELECT id, entry_date, system_head, grade,
        manufacturer_supplier, used_at, uom,
        inward, in_j, tape_1, tape_2, coating,
        out_quantity, stock
        FROM raw_material_stock WHERE 1=1
    """

    params = []

    for column, value in [
        ("entry_date", selected_date),
        ("system_head", selected_system_head),
        ("manufacturer_supplier", selected_supplier),
        ("used_at", selected_used_at)
    ]:
        if value:
            query += f" AND {column} = %s"
            params.append(value)

    query += " ORDER BY entry_date DESC, id DESC"

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(query, params)
            records = cur.fetchall()

            cur.execute("""
                SELECT DISTINCT system_head FROM raw_material_stock
                WHERE system_head IS NOT NULL ORDER BY system_head
            """)
            system_heads = [r[0] for r in cur.fetchall()]

            cur.execute("""
                SELECT DISTINCT manufacturer_supplier FROM raw_material_stock
                WHERE manufacturer_supplier IS NOT NULL
                ORDER BY manufacturer_supplier
            """)
            suppliers = [r[0] for r in cur.fetchall()]

            cur.execute("""
                SELECT DISTINCT used_at FROM raw_material_stock
                WHERE used_at IS NOT NULL ORDER BY used_at
            """)
            used_locations = [r[0] for r in cur.fetchall()]

    return render_template(
        "raw_material_stock_records.html",
        records=records,
        system_heads=system_heads,
        suppliers=suppliers,
        used_locations=used_locations,
        selected_date=selected_date,
        selected_system_head=selected_system_head,
        selected_supplier=selected_supplier,
        selected_used_at=selected_used_at
    )


# ==========================================
# RAW MATERIAL EXCEL EXPORT
# ==========================================

@app.route("/export_raw_material_stock")
def export_raw_material_stock():

    selected_date = request.args.get("date", "")
    selected_system_head = request.args.get("system_head", "")
    selected_supplier = request.args.get("supplier", "")
    selected_used_at = request.args.get("used_at", "")

    query = """
        SELECT entry_date, system_head, grade,
        manufacturer_supplier, used_at, uom,
        inward, in_j, tape_1, tape_2, coating,
        out_quantity, stock
        FROM raw_material_stock WHERE 1=1
    """

    params = []

    for column, value in [
        ("entry_date", selected_date),
        ("system_head", selected_system_head),
        ("manufacturer_supplier", selected_supplier),
        ("used_at", selected_used_at)
    ]:
        if value:
            query += f" AND {column} = %s"
            params.append(value)

    query += " ORDER BY entry_date DESC, id DESC"

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(query, params)
            records = cur.fetchall()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Raw Material Stock"

    headers = [
        "SR No.", "Date", "System Head", "Grade",
        "Manufacturer / Supplier", "Used At", "UOM",
        "Inward", "In-J", "Tape 1", "Tape 2",
        "Coating", "Out", "Stock"
    ]

    sheet.append(headers)
    style_header(sheet)

    for index, row in enumerate(records, start=1):
        sheet.append([index] + list(row))

    prepare_excel(sheet)

    return excel_response(workbook, "Kingstone_Raw_Material_Stock.xlsx")


# ==========================================
# FORM 3: SCRIM STOCK ENTRY
# ==========================================

@app.route("/scrim_stock", methods=["GET", "POST"])
def scrim_stock():

    if request.method == "POST":
        try:
            data = {
                "entry_date": request.form.get("entry_date"),
                "brand": request.form.get("brand"),
                "scrim_code": request.form.get("scrim_code"),
                "gsm": request.form.get("gsm"),
                "size": request.form.get("size"),
                "color": request.form.get("color"),
                "supplier": request.form.get("supplier"),
                "uom": request.form.get("uom"),
                "in_a": request.form.get("in_a") or 0,
                "in_c": request.form.get("in_c") or 0,
                "in_3": request.form.get("in_3") or 0,
                "used": request.form.get("used") or 0,
                "sale": request.form.get("sale") or 0,
                "stock": request.form.get("stock") or 0
            }

            if not data["entry_date"]:
                flash("Please select the entry date.", "error")
                return redirect(url_for("scrim_stock"))

            save_scrim_stock_entry(data)

            flash("Scrim Stock entry saved successfully!", "success")
            return redirect(url_for("scrim_stock"))

        except Exception as e:
            print("Scrim Stock saving error:", e)
            flash("Unable to save Scrim Stock entry. Check the terminal.", "error")

    return render_template("scrim_stock.html")


# ==========================================
# SCRIM STOCK FILTER HELPER
# ==========================================

def get_scrim_filters():

    return {
        "date": request.args.get("date", "").strip(),
        "brand": request.args.get("brand", "").strip(),
        "scrim_code": request.args.get("scrim_code", "").strip(),
        "gsm": request.args.get("gsm", "").strip(),
        "size": request.args.get("size", "").strip(),
        "color": request.args.get("color", "").strip(),
        "supplier": request.args.get("supplier", "").strip()
    }


def build_scrim_query(filters, include_id=True):

    columns = """
        entry_date, brand, scrim_code, gsm, size,
        color, supplier, uom, in_a, in_c, in_3,
        used, sale, stock
    """

    if include_id:
        columns = "id, " + columns

    query = f"SELECT {columns} FROM scrim_stock WHERE 1=1"
    params = []

    for column in [
        "entry_date", "brand", "scrim_code",
        "gsm", "size", "color", "supplier"
    ]:
        value = filters.get(column, "")

        if value:
            query += f" AND {column} = %s"
            params.append(value)

    query += " ORDER BY entry_date DESC, id DESC"

    return query, params


# ==========================================
# VIEW SCRIM STOCK RECORDS WITH FILTERS
# ==========================================

@app.route("/scrim_stock_records")
def scrim_stock_records():

    filters = get_scrim_filters()
    query, params = build_scrim_query(filters)

    with get_connection() as conn:
        with conn.cursor() as cur:

            cur.execute(query, params)
            records = cur.fetchall()

            dropdowns = {}

            for column in [
                "brand", "scrim_code", "gsm",
                "size", "color", "supplier"
            ]:
                cur.execute(f"""
                    SELECT DISTINCT {column}
                    FROM scrim_stock
                    WHERE {column} IS NOT NULL
                      AND {column}::text != ''
                    ORDER BY {column}
                """)
                dropdowns[column] = [r[0] for r in cur.fetchall()]

    return render_template(
        "scrim_stock_records.html",
        records=records,
        brands=dropdowns["brand"],
        scrim_codes=dropdowns["scrim_code"],
        gsm_list=dropdowns["gsm"],
        sizes=dropdowns["size"],
        colors=dropdowns["color"],
        suppliers=dropdowns["supplier"],
        selected_date=filters["date"],
        selected_brand=filters["brand"],
        selected_scrim_code=filters["scrim_code"],
        selected_gsm=filters["gsm"],
        selected_size=filters["size"],
        selected_color=filters["color"],
        selected_supplier=filters["supplier"]
    )


# ==========================================
# EXPORT SCRIM STOCK TO EXCEL
# ==========================================

@app.route("/export_scrim_stock")
def export_scrim_stock():

    filters = get_scrim_filters()
    query, params = build_scrim_query(filters, include_id=False)

    with get_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(query, params)
            records = cur.fetchall()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Scrim Stock"

    headers = [
        "SR No.", "Date", "Brand", "Scrim Code",
        "GSM", "Size", "Color", "Supplier", "UOM",
        "In.A", "In.C", "In.3", "Use", "Sale", "Stock"
    ]

    sheet.append(headers)
    style_header(sheet)

    for index, row in enumerate(records, start=1):
        sheet.append([index] + list(row))

    prepare_excel(sheet)

    return excel_response(workbook, "Kingstone_Scrim_Stock.xlsx")


# ==========================================
# SHARED EXCEL FORMATTING
# ==========================================

def style_header(sheet):

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="17365D",
            end_color="17365D",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")


def prepare_excel(sheet):

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column in sheet.columns:
        max_length = max(
            len(str(cell.value or "")) for cell in column
        )

        sheet.column_dimensions[
            column[0].column_letter
        ].width = min(max_length + 3, 45)


def excel_response(workbook, filename):

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# ==========================================
# DAILY REPORTS
# ==========================================

@app.route("/daily_reports")
def daily_reports():

    return (
        "<h2>Daily Reports - Coming Soon</h2>"
        "<a href='/'>Back to Dashboard</a>"
    )


# ==========================================
# RUN APPLICATION
# ==========================================

if __name__ == "__main__":
    app.run(debug=False)
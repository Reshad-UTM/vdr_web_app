from flask import Flask, render_template, request, redirect, url_for, send_file, flash, jsonify
from pathlib import Path
from datetime import datetime
import sqlite3
import shutil
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.styles import Protection
from openpyxl.workbook.protection import WorkbookProtection
from werkzeug.utils import secure_filename
from openpyxl.drawing.image import Image as XLImage

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "vdr_data.db"
TEMPLATE_DIR = BASE_DIR / "excel_templates"
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)
LOGO_DIR = BASE_DIR / "static" / "uploads" / "logos"
LOGO_DIR.mkdir(parents=True, exist_ok=True)

ALLOWED_LOGO_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}
GDS_META_PASSWORD = "GDS2022v2"

CLIENTS = {
    "hibiscus": {
        "display": "Hibiscus",
        "template": "HML_VDR_v2402_A.xlsx",
    },
    "totalenergies": {
        "display": "TotalEnergies",
        "template": "Total_VDR_v2402_A.xlsx",
    },
}

REQUIRED_SHEETS = [
    "GDS Meta",
    "VDR GUIDE",
    "VDR",
    "CORE-CREW",
    "CONTRACTORS",
    "FLEET MANAGEMENT",
]

app = Flask(__name__)
app.secret_key = "change-this-secret-key"


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS vessels (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_key TEXT NOT NULL,
                client_id TEXT NOT NULL,
                vessel_imo TEXT NOT NULL,
                vessel_mmsi TEXT NOT NULL,
                vessel_name TEXT NOT NULL,
                date_of_hire TEXT NOT NULL,
                client_name TEXT NOT NULL,
                client_registration TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS clients (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_key TEXT NOT NULL UNIQUE,
                display TEXT NOT NULL,
                template TEXT NOT NULL,
                logo TEXT,
                created_at TEXT NOT NULL
            )
            """
        )

        try:
            conn.execute("ALTER TABLE clients ADD COLUMN logo TEXT")
        except sqlite3.OperationalError:
            pass

        for key, data in CLIENTS.items():
            conn.execute(
                """
                INSERT OR IGNORE INTO clients 
                (client_key, display, template, logo, created_at)
                VALUES (?, ?, ?, ?, ?)
                """,
                (
                    key,
                    data["display"],
                    data["template"],
                    "",
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ),
            )
        conn.commit()


def safe_filename(text):
    text = str(text or "vessel").strip()
    text = re.sub(r"[^A-Za-z0-9_-]+", "_", text)
    return text.strip("_") or "vessel"


def get_vessel(vessel_id):
    with get_db() as conn:
        row = conn.execute("SELECT * FROM vessels WHERE id = ?", (vessel_id,)).fetchone()
    return row
def get_clients():
    with get_db() as conn:
        rows = conn.execute("SELECT * FROM clients ORDER BY display ASC").fetchall()
    return {row["client_key"]: dict(row) for row in rows}


def make_client_key(name):
    key = str(name or "").strip().lower()
    key = re.sub(r"[^a-z0-9]+", "_", key)
    return key.strip("_")
def allowed_logo(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_LOGO_EXTENSIONS
def write_value(ws, label, value, row):
    ws.cell(row=row, column=1).value = label
    ws.cell(row=row, column=2).value = value
    ws.cell(row=row, column=1).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=row, column=1).fill = PatternFill("solid", fgColor="1F4E78")
    ws.cell(row=row, column=2).fill = PatternFill("solid", fgColor="D9EAF7")
    ws.cell(row=row, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=row, column=2).alignment = Alignment(horizontal="left", vertical="center")
    thin = Side(style="thin", color="808080")
    ws.cell(row=row, column=1).border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.cell(row=row, column=2).border = Border(left=thin, right=thin, top=thin, bottom=thin)


def add_vessel_info_to_gds_meta(wb, vessel):
    ws = wb["GDS Meta"]

    # Fill original GDS Meta template cells only
    ws["C3"] = vessel["client_id"]

    ws["C7"] = vessel["vessel_imo"]
    ws["C8"] = vessel["vessel_mmsi"]
    ws["C9"] = vessel["vessel_name"]
    ws["C10"] = vessel["date_of_hire"]
    ws["C11"] = vessel["client_name"]
    ws["C12"] = vessel["client_registration"]

    # Add client logo to Client Logo section
    clients = get_clients()
    client = clients.get(vessel["client_key"])

    if client and client.get("logo"):
        logo_path = LOGO_DIR / client["logo"]

        if logo_path.exists():
            try:
                img = XLImage(str(logo_path))
                img.width = 220
                img.height = 75

                # Clear old text behind logo
                for row in range(28, 31):
                    for col in range(2, 8):
                        ws.cell(row=row, column=col).value = ""

                ws.add_image(img, "B29")

            except Exception as e:
                print("Logo insert failed:", e)

    # Keep GDS Meta protected
    for row in ws.iter_rows():
        for cell in row:
            cell.protection = Protection(locked=True)

    ws.protection.sheet = True
    ws.protection.password = GDS_META_PASSWORD
    ws.protection.formatRows = False
    ws.protection.formatColumns = False
    ws.protection.insertRows = False
    ws.protection.deleteRows = False
    ws.protection.selectLockedCells = True
    ws.protection.selectUnlockedCells = False
def replace_client_name_in_workbook(wb, vessel):

    known_names = [
        "HIBISCUS",
        "Hibiscus",
        "hibiscus",

        "TOTALENERGIES",
        "TotalEnergies",
        "totalenergies",

        "TOTAL",
        "Total",
        "total",

        "Titan",
        "TITAN",
        "titan",
    ]

    new_name = vessel["client_name"]

    for ws in wb.worksheets:

        for row in ws.iter_rows():

            for cell in row:

                if isinstance(cell.value, str):

                    updated = cell.value

                    for old in known_names:
                        updated = updated.replace(old, new_name)

                    cell.value = updated
def create_excel_for_vessel(vessel):
    client = get_clients().get(vessel["client_key"])
    if not client:
        raise ValueError("Unknown client")

    template_path = TEMPLATE_DIR / client["template"]
    if not template_path.exists():
        raise FileNotFoundError(f"Template not found: {template_path}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_name = f"{safe_filename(vessel['vessel_name'])}_VDR_{timestamp}.xlsx"
    output_path = GENERATED_DIR / output_name

    shutil.copy(template_path, output_path)

    wb = load_workbook(output_path)

    # Keep only required sheets for this system.
    for sheet_name in list(wb.sheetnames):
        if sheet_name not in REQUIRED_SHEETS:
            del wb[sheet_name]

    missing = [s for s in REQUIRED_SHEETS if s not in wb.sheetnames]
    if missing:
        raise ValueError(f"Missing sheet(s) in template: {', '.join(missing)}")

    # Reorder sheets exactly.
    wb._sheets = [wb[s] for s in REQUIRED_SHEETS]
    add_vessel_info_to_gds_meta(wb, vessel)
    replace_client_name_in_workbook(wb, vessel)

    

    # Save workbook
    wb.save(output_path)
    return output_path
    
@app.route("/")
def index():
    return render_template("index.html", clients=get_clients())

@app.route("/client/add", methods=["GET", "POST"])

def add_client():
    if request.method == "POST":
        display = request.form.get("display", "").strip()
        template = request.form.get("template", "").strip()
        logo_file = request.files.get("logo")
        logo_filename = ""

        if not display or not template:
            flash("Please fill all required fields.", "error")
            return render_template("add_client.html")

        client_key = make_client_key(display)

        if logo_file and logo_file.filename:
            if not allowed_logo(logo_file.filename):
                flash("Logo must be PNG, JPG, JPEG, or WEBP.", "error")
                return render_template("add_client.html")

            ext = logo_file.filename.rsplit(".", 1)[1].lower()
            logo_filename = secure_filename(f"{client_key}_logo.{ext}")
            logo_file.save(LOGO_DIR / logo_filename)

        with get_db() as conn:
            try:
                conn.execute(
                    """
                    INSERT INTO clients 
                    (client_key, display, template, logo, created_at)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        client_key,
                        display,
                        template,
                        logo_filename,
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    ),
                )
                conn.commit()
            except sqlite3.IntegrityError:
                flash("Client already exists.", "error")
                return render_template("add_client.html")

        flash("Client added successfully.", "success")
        return redirect(url_for("index"))

    return render_template("add_client.html")
@app.route("/client/<client_key>/edit", methods=["GET", "POST"])
def edit_client(client_key):
    clients = get_clients()

    if client_key not in clients:
        flash("Invalid client selected.", "error")
        return redirect(url_for("index"))

    client = clients[client_key]

    if request.method == "POST":
        display = request.form.get("display", "").strip()
        template = request.form.get("template", "").strip()
        logo_file = request.files.get("logo")
        remove_logo = request.form.get("remove_logo")

        if not display or not template:
            flash("Please fill all required fields.", "error")
            return render_template("edit_client.html", client_key=client_key, client=client)

        logo_filename = client.get("logo") or ""

        if remove_logo:
            logo_filename = ""

        if logo_file and logo_file.filename:
            if not allowed_logo(logo_file.filename):
                flash("Logo must be PNG, JPG, JPEG, or WEBP.", "error")
                return render_template("edit_client.html", client_key=client_key, client=client)

            ext = logo_file.filename.rsplit(".", 1)[1].lower()
            logo_filename = secure_filename(f"{client_key}_logo.{ext}")
            logo_file.save(LOGO_DIR / logo_filename)

        with get_db() as conn:
            conn.execute(
                """
                UPDATE clients
                SET display = ?, template = ?, logo = ?
                WHERE client_key = ?
                """,
                (display, template, logo_filename, client_key),
            )
            conn.commit()

        flash("Client updated successfully.", "success")
        return redirect(url_for("index"))

    return render_template("edit_client.html", client_key=client_key, client=client)


@app.route("/client/<client_key>/delete", methods=["POST"])
def delete_client(client_key):
    clients = get_clients()

    if client_key not in clients:
        flash("Invalid client selected.", "error")
        return redirect(url_for("index"))

    with get_db() as conn:
        vessel_count = conn.execute(
            "SELECT COUNT(*) AS total FROM vessels WHERE client_key = ?",
            (client_key,),
        ).fetchone()["total"]

        if vessel_count > 0:
            flash("Cannot delete client because it has vessel records. Delete vessels first.", "error")
            return redirect(url_for("index"))

        conn.execute("DELETE FROM clients WHERE client_key = ?", (client_key,))
        conn.commit()

    flash("Client deleted successfully.", "success")
    return redirect(url_for("index"))
@app.route("/client/<client_key>")
def client_page(client_key):
    clients = get_clients()

    if client_key not in clients:
        flash("Invalid client selected.", "error")
        return redirect(url_for("index"))

    with get_db() as conn:
        vessels = conn.execute(
            "SELECT * FROM vessels WHERE client_key = ? ORDER BY id DESC",
            (client_key,),
        ).fetchall()

    return render_template(
        "client.html",
        client_key=client_key,
        client=clients[client_key],
        vessels=vessels,
    )


@app.route("/client/<client_key>/add", methods=["GET", "POST"])
def add_vessel(client_key):

    clients = get_clients()

    if client_key not in clients:
        flash("Invalid client selected.", "error")
        return redirect(url_for("index"))

    if request.method == "POST":

        form = request.form

        required_fields = [
            "client_id",
            "vessel_imo",
            "vessel_mmsi",
            "vessel_name",
            "date_of_hire",
            "client_name",
            "client_registration",
        ]

        missing = [
            field for field in required_fields
            if not form.get(field, "").strip()
        ]

        if missing:
            flash("Please fill all required fields.", "error")

            return render_template(
                "add_vessel.html",
                client_key=client_key,
                client=clients[client_key],
                form=form
            )

        with get_db() as conn:
            conn.execute(
                """
                INSERT INTO vessels (
                    client_key,
                    client_id,
                    vessel_imo,
                    vessel_mmsi,
                    vessel_name,
                    date_of_hire,
                    client_name,
                    client_registration,
                    created_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    client_key,
                    form["client_id"].strip(),
                    form["vessel_imo"].strip(),
                    form["vessel_mmsi"].strip(),
                    form["vessel_name"].strip(),
                    form["date_of_hire"].strip(),
                    form["client_name"].strip(),
                    form["client_registration"].strip(),
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ),
            )

            conn.commit()

        flash("Vessel saved successfully.", "success")

        return redirect(
            url_for("client_page", client_key=client_key)
        )

    return render_template(
        "add_vessel.html",
        client_key=client_key,
        client=clients[client_key],
        form={}
    )

@app.route("/vessel/<int:vessel_id>/edit", methods=["GET", "POST"])
def edit_vessel(vessel_id):
    vessel = get_vessel(vessel_id)
    if not vessel:
        flash("Vessel not found.", "error")
        return redirect(url_for("index"))

    clients = get_clients()
    client_key = vessel["client_key"]

    if client_key not in clients:
        flash("Invalid client selected.", "error")
        return redirect(url_for("index"))

    required_fields = [
        "client_id",
        "vessel_imo",
        "vessel_mmsi",
        "vessel_name",
        "date_of_hire",
        "client_name",
        "client_registration",
    ]

    if request.method == "POST":
        form = request.form
        missing = [field for field in required_fields if not form.get(field, "").strip()]

        if missing:
            flash("Please fill all required fields.", "error")
            return render_template(
                "edit_vessel.html",
                client_key=client_key,
                client=clients[client_key],
                vessel=vessel,
                form=form,
            )

        with get_db() as conn:
            conn.execute(
                """
                UPDATE vessels
                SET client_id = ?,
                    vessel_imo = ?,
                    vessel_mmsi = ?,
                    vessel_name = ?,
                    date_of_hire = ?,
                    client_name = ?,
                    client_registration = ?
                WHERE id = ?
                """,
                (
                    form["client_id"].strip(),
                    form["vessel_imo"].strip(),
                    form["vessel_mmsi"].strip(),
                    form["vessel_name"].strip(),
                    form["date_of_hire"].strip(),
                    form["client_name"].strip(),
                    form["client_registration"].strip(),
                    vessel_id,
                ),
            )
            conn.commit()

        flash("Vessel updated successfully.", "success")
        return redirect(url_for("client_page", client_key=client_key))

    return render_template(
        "edit_vessel.html",
        client_key=client_key,
        client=clients[client_key],
        vessel=vessel,
        form=vessel,
    )


@app.route("/vessel/<int:vessel_id>/delete", methods=["POST"])
def delete_vessel(vessel_id):
    vessel = get_vessel(vessel_id)
    if not vessel:
        flash("Vessel not found.", "error")
        return redirect(url_for("index"))

    client_key = vessel["client_key"]
    with get_db() as conn:
        conn.execute("DELETE FROM vessels WHERE id = ?", (vessel_id,))
        conn.commit()

    flash("Vessel deleted successfully.", "success")
    return redirect(url_for("client_page", client_key=client_key))


@app.route("/download/<int:vessel_id>")
def download_vdr(vessel_id):
    vessel = get_vessel(vessel_id)
    if not vessel:
        flash("Vessel not found.", "error")
        return redirect(url_for("index"))

    try:
        output_path = create_excel_for_vessel(vessel)
    except Exception as e:
        flash(f"Excel generation failed: {e}", "error")
        return redirect(url_for("client_page", client_key=vessel["client_key"]))

    return send_file(output_path, as_attachment=True, download_name=output_path.name)


@app.route("/api/vessels/<client_key>")
def api_vessels(client_key):
    clients = get_clients()

    if client_key not in clients:
        return jsonify({"error": "Invalid client"}), 400

    with get_db() as conn:
        rows = conn.execute(
            "SELECT * FROM vessels WHERE client_key = ? ORDER BY id DESC",
            (client_key,),
        ).fetchall()

    return jsonify([dict(row) for row in rows])


if __name__ == "__main__":
    init_db()
    app.run(host="0.0.0.0", port=5000, debug=True)

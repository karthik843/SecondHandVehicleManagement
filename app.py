
from dotenv import load_dotenv
import os
import uuid
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from flask import send_file
from io import BytesIO

from werkzeug.utils import secure_filename
from werkzeug.security import check_password_hash

from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session
)

from db import get_db_connection
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer
)
from reportlab.lib.units import inch
from datetime import datetime


# --------------------------------------------------
# INITIAL CONFIGURATION
# --------------------------------------------------

load_dotenv()

app = Flask(__name__)

app.config["UPLOAD_FOLDER"] = os.path.join(
    app.root_path, "static", "uploads"
)

app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024

os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

ALLOWED_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}

app.secret_key = os.getenv("FLASK_SECRET_KEY")
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = False
app.config["PERMANENT_SESSION_LIFETIME"] = 1800


# --------------------------------------------------
# CUSTOMER HOMEPAGE WITH SEARCH AND FILTERS
# --------------------------------------------------

@app.route("/")
def home():

    search = request.args.get("search", "").strip()
    min_price = request.args.get("min_price", "").strip()
    max_price = request.args.get("max_price", "").strip()
    min_year = request.args.get("min_year", "").strip()
    max_year = request.args.get("max_year", "").strip()

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)
    
    sql = """
        SELECT
            v.*,
            (
                SELECT vi.image_filename
                FROM vehicle_images vi
                WHERE vi.vehicle_id = v.id
                ORDER BY vi.image_id ASC
                LIMIT 1
            ) AS image_filename
        FROM vehicles v
        WHERE v.status = 'Available'
    """

    params = []

    if search:
        sql += " AND (v.brand LIKE %s OR v.model LIKE %s)"
        params.extend([f"%{search}%", f"%{search}%"])

    if min_price:
        sql += " AND v.selling_price >= %s"
        params.append(min_price)

    if max_price:
        sql += " AND v.selling_price <= %s"
        params.append(max_price)

    if min_year:
        sql += " AND v.manufacturing_year >= %s"
        params.append(min_year)

    if max_year:
        sql += " AND v.manufacturing_year <= %s"
        params.append(max_year)

    sql += " ORDER BY v.id DESC"

    cursor.execute(sql, tuple(params))
    vehicles = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "index.html",
        vehicles=vehicles,
        search=search,
        min_price=min_price,
        max_price=max_price,
        min_year=min_year,
        max_year=max_year
    )


# --------------------------------------------------
# VEHICLE DETAILS
# --------------------------------------------------

@app.route("/vehicle/<int:vehicle_id>")
def vehicle_details(vehicle_id):

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute(
        """
        SELECT * FROM vehicles
        WHERE id = %s AND status = 'Available'
        """,
        (vehicle_id,)
    )

    vehicle = cursor.fetchone()

    if vehicle is None:
        cursor.close()
        connection.close()
        return "Vehicle not found or unavailable", 404

    cursor.execute(
        """
        SELECT * FROM vehicle_images
        WHERE vehicle_id = %s
        """,
        (vehicle_id,)
    )

    images = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "vehicle_details.html",
        vehicle=vehicle,
        images=images
    )


# --------------------------------------------------
# SUBMIT CUSTOMER ENQUIRY
# --------------------------------------------------

@app.route("/submit-enquiry/<int:vehicle_id>", methods=["POST"])
def submit_enquiry(vehicle_id):

    customer_name = request.form.get(
        "customer_name", ""
    ).strip()

    phone = request.form.get(
        "phone", ""
    ).strip()

    message = request.form.get(
        "message", ""
    ).strip()

    if not customer_name or len(phone) != 10 or not phone.isdigit():
        return "Please enter a valid name and 10-digit phone number.", 400

    connection = get_db_connection()
    cursor = connection.cursor()

    try:
        cursor.execute(
            """
            SELECT id FROM vehicles
            WHERE id = %s AND status = 'Available'
            """,
            (vehicle_id,)
        )

        vehicle = cursor.fetchone()

        if vehicle is None:
            return "Vehicle is not available.", 404

        cursor.execute(
            """
            INSERT INTO enquiries
            (vehicle_id, customer_name, phone, message)
            VALUES (%s, %s, %s, %s)
            """,
            (vehicle_id, customer_name, phone, message)
        )

        connection.commit()

    except Exception:
        connection.rollback()
        raise

    finally:
        cursor.close()
        connection.close()

    return redirect(
        url_for("vehicle_details", vehicle_id=vehicle_id)
    )


# --------------------------------------------------
# ADMIN ENQUIRIES
# --------------------------------------------------


@app.route("/admin/enquiries")
def admin_enquiries():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    # Get search and status filter values
    search = request.args.get("search", "").strip()
    status = request.args.get("status", "").strip()

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    # Enquiry summary counts
    cursor.execute("""
        SELECT
            COUNT(*) AS total_enquiries,
            COALESCE(SUM(CASE WHEN status = 'New' THEN 1 ELSE 0 END), 0) AS new_enquiries,
            COALESCE(SUM(CASE WHEN status = 'Closed' THEN 1 ELSE 0 END), 0) AS closed_enquiries
        FROM enquiries
    """)
    summary = cursor.fetchone()

    query = """
        SELECT
            e.id,
            e.customer_name,
            e.phone,
            e.message,
            e.status,
            e.created_at,
            v.brand,
            v.model
        FROM enquiries e
        JOIN vehicles v ON e.vehicle_id = v.id
        WHERE 1=1
    """

    params = []

    # Search by customer name or phone
    if search:
        query += """
            AND (
                e.customer_name LIKE %s
                OR e.phone LIKE %s
                OR v.brand LIKE %s
                OR v.model LIKE %s
            )
        """
        search_value = "%" + search + "%"
        params.extend([search_value] * 4)

    # Filter by enquiry status
    if status:
        query += " AND e.status = %s"
        params.append(status)

    query += " ORDER BY e.created_at DESC"

    cursor.execute(query, params)

    enquiries = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "admin_enquiries.html",
        enquiries=enquiries,
        search=search,
        selected_status=status,
        summary=summary
    )

# --------------------------------------------------
# UPDATE ENQUIRY STATUS
# --------------------------------------------------

@app.route("/admin/update-enquiry/<int:enquiry_id>", methods=["POST"])
def update_enquiry_status(enquiry_id):

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    status = request.form.get("status")

    if status not in ["New", "Contacted", "Closed"]:
        return "Invalid enquiry status", 400

    connection = get_db_connection()
    cursor = connection.cursor()

    cursor.execute(
        """
        UPDATE enquiries
        SET status = %s
        WHERE id = %s
        """,
        (status, enquiry_id)
    )

    connection.commit()

    cursor.close()
    connection.close()

    return redirect(url_for("admin_enquiries"))
@app.route("/admin/delete-enquiry/<int:enquiry_id>", methods=["POST"])
def delete_enquiry(enquiry_id):

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    connection = get_db_connection()
    cursor = connection.cursor()

    cursor.execute(
        "DELETE FROM enquiries WHERE id = %s",
        (enquiry_id,)
    )

    connection.commit()

    cursor.close()
    connection.close()

    return redirect(url_for("admin_enquiries"))


# --------------------------------------------------
# ADMIN LOGIN
# --------------------------------------------------


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():

    if request.method == "POST":

        username = request.form["username"]
        password = request.form["password"]

        connection = get_db_connection()
        cursor = connection.cursor(dictionary=True)

        cursor.execute(
            "SELECT * FROM admin_users WHERE username = %s",
            (username,)
        )

        admin = cursor.fetchone()

        cursor.close()
        connection.close()

        if admin and check_password_hash(
            admin["password_hash"], password
        ):

            session.clear()
            session.permanent = True

            session["admin_id"] = admin["id"]
            session["admin_username"] = admin["username"]

            return redirect(url_for("admin_dashboard"))

        return render_template(
            "admin_login.html",
            error="Invalid username or password"
        )

    return render_template("admin_login.html")


# --------------------------------------------------
# ADMIN DASHBOARD
# --------------------------------------------------



@app.route("/admin/dashboard")
def admin_dashboard():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    # Get all vehicles
    cursor.execute(
        "SELECT * FROM vehicles ORDER BY id DESC"
    )
    vehicles = cursor.fetchall()

    # Get vehicle summary
    cursor.execute("""
        SELECT
            COUNT(*) AS total_vehicles,
            COALESCE(SUM(CASE WHEN status = 'Available' THEN 1 ELSE 0 END), 0) AS available_vehicles,
            COALESCE(SUM(CASE WHEN status = 'Sold' THEN 1 ELSE 0 END), 0) AS sold_vehicles
        FROM vehicles
    """)

    vehicle_summary = cursor.fetchone()

    # Get total enquiries
    cursor.execute("""
        SELECT COUNT(*) AS total_enquiries
        FROM enquiries
    """)

    enquiry_summary = cursor.fetchone()

    # Get the 5 most recent enquiries
    cursor.execute("""
        SELECT
            e.id,
            e.customer_name,
            e.phone,
            e.status,
            e.created_at,
            v.brand,
            v.model
        FROM enquiries e
        JOIN vehicles v ON e.vehicle_id = v.id
        ORDER BY e.created_at DESC
        LIMIT 5
    """)

    recent_enquiries = cursor.fetchall()

    # Get the 5 most recent vehicle listings
    recent_vehicles = vehicles[:5]

    cursor.close()
    connection.close()

    return render_template(
        "admin_dashboard.html",
        vehicles=vehicles,
        recent_enquiries=recent_enquiries,
        recent_vehicles=recent_vehicles,
        vehicle_summary=vehicle_summary,
        enquiry_summary=enquiry_summary
    )

# --------------------------------------------------
# ADD VEHICLE
# --------------------------------------------------

@app.route("/admin/add-vehicle", methods=["GET", "POST"])
def add_vehicle():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    if request.method == "POST":

        brand = request.form["brand"].strip()
        model = request.form["model"].strip()
        year = request.form["manufacturing_year"]
        kilometers = request.form["kilometers_driven"]
        purchase_price = request.form["purchase_price"]
        selling_price = request.form["selling_price"]
        fuel_type = request.form["fuel_type"]
        location = request.form["location"].strip()
        description = request.form["description"].strip()

        images = request.files.getlist("images")

        if not images or any(not image.filename for image in images):
            return render_template(
                "add_vehicle.html",
                error="Please select vehicle photos."
            )

        if len(images) > 5:
            return render_template(
                "add_vehicle.html",
                error="Maximum 5 photos allowed."
            )

        saved_files = []
        connection = None
        cursor = None

        try:

            for image in images:

                filename = secure_filename(image.filename)

                if "." not in filename:
                    raise ValueError("Invalid image filename.")

                extension = filename.rsplit(".", 1)[1].lower()

                if extension not in ALLOWED_EXTENSIONS:
                    raise ValueError(
                        "Only JPG, JPEG, PNG and WEBP images are allowed."
                    )

                unique_filename = f"{uuid.uuid4().hex}.{extension}"

                image_path = os.path.join(
                    app.config["UPLOAD_FOLDER"],
                    unique_filename
                )

                image.save(image_path)
                saved_files.append(image_path)

            connection = get_db_connection()
            cursor = connection.cursor()

            cursor.execute(
                """
                INSERT INTO vehicles
                (
                    brand, model, manufacturing_year,
                    kilometers_driven, purchase_price,
                    selling_price, fuel_type, location,
                    description, status
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, 'Available')
                """,
                (
                    brand, model, year, kilometers,
                    purchase_price, selling_price,
                    fuel_type, location, description
                )
            )

            vehicle_id = cursor.lastrowid

            for image_path in saved_files:

                image_filename = os.path.basename(image_path)

                cursor.execute(
                    """
                    INSERT INTO vehicle_images
                    (vehicle_id, image_filename)
                    VALUES (%s, %s)
                    """,
                    (vehicle_id, image_filename)
                )

            connection.commit()

            return redirect(url_for("admin_dashboard"))

        except Exception:

            if connection and connection.is_connected():
                connection.rollback()

            for image_path in saved_files:
                if os.path.exists(image_path):
                    os.remove(image_path)

            app.logger.exception("Vehicle upload failed")

            return render_template(
                "add_vehicle.html",
                error="Unable to save vehicle. Please check the details and try again."
            )

        finally:

            if cursor:
                cursor.close()

            if connection and connection.is_connected():
                connection.close()

    return render_template("add_vehicle.html")


# --------------------------------------------------
# SALES AND PROFIT DASHBOARD
# --------------------------------------------------

@app.route("/admin/sales")
def admin_sales():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    # Get selected date filter
    selected_period = request.args.get("period", "all")

    # Date filter conditions
    date_conditions = {
        "30days": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 30 DAY)",
        "3months": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 3 MONTH)",
        "6months": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 6 MONTH)",
        "year": "AND YEAR(sold_at) = YEAR(CURDATE())",
        "all": ""
    }

    # Validate selected filter
    if selected_period not in date_conditions:
        selected_period = "all"

    date_condition = date_conditions[selected_period]

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    # Total vehicles
    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM vehicles
    """)
    total_vehicles = cursor.fetchone()["total"]

    # Available vehicles
    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM vehicles
        WHERE status = 'Available'
    """)
    available_vehicles = cursor.fetchone()["total"]

    # Sold vehicles
    cursor.execute("""
        SELECT COUNT(*) AS total
        FROM vehicles
        WHERE status = 'Sold'
    """)
    sold_vehicles = cursor.fetchone()["total"]

    # Total purchase value for selected period
    cursor.execute(f"""
        SELECT COALESCE(SUM(purchase_price), 0) AS total
        FROM vehicles
        WHERE status = 'Sold'
        {date_condition}
    """)
    total_purchase = cursor.fetchone()["total"]

    # Total actual sales for selected period
    cursor.execute(f"""
        SELECT COALESCE(SUM(actual_selling_price), 0) AS total
        FROM vehicles
        WHERE status = 'Sold'
        {date_condition}
    """)
    total_sales = cursor.fetchone()["total"]

    # Total actual profit for selected period
    cursor.execute(f"""
        SELECT COALESCE(
            SUM(actual_selling_price - purchase_price), 0
        ) AS total
        FROM vehicles
        WHERE status = 'Sold'
        {date_condition}
    """)
    total_profit = cursor.fetchone()["total"]

    # Monthly sales and profit for selected period
    cursor.execute(f"""
        SELECT
            DATE_FORMAT(MIN(sold_at), '%b %Y') AS month,
            COUNT(*) AS vehicles_sold,
            COALESCE(SUM(actual_selling_price), 0) AS monthly_sales,
            COALESCE(
                SUM(actual_selling_price - purchase_price), 0
            ) AS monthly_profit

        FROM vehicles

        WHERE status = 'Sold'
          AND sold_at IS NOT NULL
          {date_condition}

        GROUP BY YEAR(sold_at), MONTH(sold_at)

        ORDER BY YEAR(sold_at) DESC, MONTH(sold_at) DESC
    """)

    monthly_sales = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "admin_sales.html",
        total_vehicles=total_vehicles,
        available_vehicles=available_vehicles,
        sold_vehicles=sold_vehicles,
        total_purchase=total_purchase,
        total_sales=total_sales,
        total_profit=total_profit,
        monthly_sales=monthly_sales,
        selected_period=selected_period
    )

# --------------------------------------------------
# EXPORT SALES REPORT TO EXCEL
# --------------------------------------------------

@app.route("/admin/export-sales")
def export_sales():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    # Get selected date filter
    selected_period = request.args.get("period", "all")

    date_conditions = {
        "30days": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 30 DAY)",
        "3months": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 3 MONTH)",
        "6months": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 6 MONTH)",
        "year": "AND YEAR(sold_at) = YEAR(CURDATE())",
        "all": ""
    }

    if selected_period not in date_conditions:
        selected_period = "all"

    date_condition = date_conditions[selected_period]

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute(f"""
        SELECT
            id,
            brand,
            model,
            purchase_price,
            actual_selling_price,
            (actual_selling_price - purchase_price) AS profit,
            sold_at
        FROM vehicles
        WHERE status = 'Sold'
          AND sold_at IS NOT NULL
          {date_condition}
        ORDER BY sold_at DESC
    """)

    sales = cursor.fetchall()

    cursor.close()
    connection.close()

    # Create Excel workbook
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sales Report"

    # Report title
    sheet.merge_cells("A1:G1")
    sheet["A1"] = "SHOWROOM SALES REPORT"
    sheet["A1"].font = Font(bold=True, size=16)
    sheet["A1"].alignment = Alignment(horizontal="center")

    # Selected period
    period_names = {
        "30days": "Last 30 Days",
        "3months": "Last 3 Months",
        "6months": "Last 6 Months",
        "year": "This Year",
        "all": "All Time"
    }

    sheet["A2"] = "Report Period:"
    sheet["B2"] = period_names[selected_period]
    sheet["A2"].font = Font(bold=True)

    # Column headings
    headers = [
        "Vehicle ID",
        "Brand",
        "Model",
        "Purchase Price",
        "Actual Selling Price",
        "Profit",
        "Sale Date"
    ]

    sheet.append([])
    sheet.append(headers)

    for cell in sheet[4]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="1F4E78",
            end_color="1F4E78",
            fill_type="solid"
        )

    # Add sales records
    for sale in sales:
        sheet.append([
            sale["id"],
            sale["brand"],
            sale["model"],
            float(sale["purchase_price"]),
            float(sale["actual_selling_price"] or 0),
            float(sale["profit"] or 0),
            sale["sold_at"].strftime("%Y-%m-%d %H:%M:%S")
            if sale["sold_at"] else ""
        ])

    # Calculate totals
    total_purchase = sum(
        float(sale["purchase_price"]) for sale in sales
    )

    total_sales = sum(
        float(sale["actual_selling_price"] or 0) for sale in sales
    )

    total_profit = sum(
        float(sale["profit"] or 0) for sale in sales
    )

    total_row = sheet.max_row + 2

    sheet.cell(total_row, 3, "TOTAL")
    sheet.cell(total_row, 4, total_purchase)
    sheet.cell(total_row, 5, total_sales)
    sheet.cell(total_row, 6, total_profit)

    for cell in sheet[total_row]:
        cell.font = Font(bold=True)

    # Set column widths
    widths = {
        "A": 12,
        "B": 18,
        "C": 18,
        "D": 20,
        "E": 25,
        "F": 18,
        "G": 22
    }

    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    # Prepare Excel file
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Showroom_Sales_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# --------------------------------------------------
# EXPORT SALES REPORT TO PDF
# --------------------------------------------------


# --------------------------------------------------
# EXPORT PROFESSIONAL SALES REPORT TO PDF
# --------------------------------------------------

@app.route("/admin/export-sales-pdf")
def export_sales_pdf():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    selected_period = request.args.get("period", "all")

    date_conditions = {
        "30days": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 30 DAY)",
        "3months": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 3 MONTH)",
        "6months": "AND sold_at >= DATE_SUB(NOW(), INTERVAL 6 MONTH)",
        "year": "AND YEAR(sold_at) = YEAR(CURDATE())",
        "all": ""
    }

    if selected_period not in date_conditions:
        selected_period = "all"

    date_condition = date_conditions[selected_period]

    period_names = {
        "30days": "Last 30 Days",
        "3months": "Last 3 Months",
        "6months": "Last 6 Months",
        "year": "This Year",
        "all": "All Time"
    }

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    try:
        cursor.execute(f"""
            SELECT
                id,
                brand,
                model,
                purchase_price,
                actual_selling_price,
                (actual_selling_price - purchase_price) AS profit,
                sold_at
            FROM vehicles
            WHERE status = 'Sold'
              AND sold_at IS NOT NULL
              {date_condition}
            ORDER BY sold_at DESC
        """)

        sales = cursor.fetchall()

    finally:
        cursor.close()
        connection.close()

    # Calculate totals
    total_purchase = sum(
        float(sale["purchase_price"] or 0)
        for sale in sales
    )

    total_sales = sum(
        float(sale["actual_selling_price"] or 0)
        for sale in sales
    )

    total_profit = sum(
        float(sale["profit"] or 0)
        for sale in sales
    )

    total_vehicles_sold = len(sales)

    # Create PDF
    output = BytesIO()

    pdf = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=30,
        leftMargin=30,
        topMargin=35,
        bottomMargin=45
    )

    styles = getSampleStyleSheet()

    styles["Title"].textColor = colors.HexColor("#17365D")
    styles["Title"].fontSize = 24
    styles["Title"].leading = 28

    elements = []

    # Showroom heading
    elements.append(
        Paragraph(
            "KARNATAKA VEHICLE ONE",
            styles["Title"]
        )
    )

    elements.append(
        Paragraph(
            "SECOND-HAND COMMERCIAL VEHICLE SHOWROOM",
            styles["Heading2"]
        )
    )

    elements.append(
        Paragraph(
            "SALES AND PROFIT REPORT",
            styles["Heading1"]
        )
    )

    elements.append(Spacer(1, 12))

    # Report information
    elements.append(
        Paragraph(
            f"<b>Report Period:</b> {period_names[selected_period]}",
            styles["Normal"]
        )
    )

    elements.append(
        Paragraph(
            f"<b>Generated On:</b> {datetime.now().strftime('%d-%m-%Y %I:%M %p')}",
            styles["Normal"]
        )
    )

    elements.append(Spacer(1, 18))

    # Sales summary
    summary_data = [
        ["VEHICLES SOLD", "TOTAL PURCHASE", "TOTAL SALES", "TOTAL PROFIT"],
        [
            str(total_vehicles_sold),
            f"Rs. {total_purchase:,.2f}",
            f"Rs. {total_sales:,.2f}",
            f"Rs. {total_profit:,.2f}"
        ]
    ]

    summary_table = Table(
        summary_data,
        colWidths=[180, 180, 180, 180]
    )

    summary_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#EAF1F8")),
        ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#17365D")),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("FONTSIZE", (0, 1), (-1, 1), 11),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.8, colors.grey),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("TOPPADDING", (0, 0), (-1, -1), 12),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 12)
    ]))

    elements.append(summary_table)
    elements.append(Spacer(1, 25))

    # Vehicle sales table
    elements.append(
        Paragraph("VEHICLE SALES DETAILS", styles["Heading2"])
    )

    elements.append(Spacer(1, 10))

    data = [[
        "Vehicle ID",
        "Brand",
        "Model",
        "Purchase Price",
        "Selling Price",
        "Profit",
        "Sale Date"
    ]]

    for sale in sales:

        purchase = float(sale["purchase_price"] or 0)
        selling = float(sale["actual_selling_price"] or 0)
        profit = float(sale["profit"] or 0)

        sale_date = (
            sale["sold_at"].strftime("%d-%m-%Y")
            if sale["sold_at"] else ""
        )

        data.append([
            str(sale["id"]),
            str(sale["brand"]),
            str(sale["model"]),
            f"Rs. {purchase:,.2f}",
            f"Rs. {selling:,.2f}",
            f"Rs. {profit:,.2f}",
            sale_date
        ])

    if sales:
        data.append([
            "",
            "",
            "TOTAL",
            f"Rs. {total_purchase:,.2f}",
            f"Rs. {total_sales:,.2f}",
            f"Rs. {total_profit:,.2f}",
            ""
        ])
    else:
        data.append([
            "No sales records found for this period.",
            "",
            "",
            "",
            "",
            "",
            ""
        ])

    table = Table(
        data,
        colWidths=[65, 85, 85, 105, 105, 105, 90],
        repeatRows=1
    )

    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
            colors.white,
            colors.HexColor("#EAF1F8")
        ]),
        ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
        ("TOPPADDING", (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 9)
    ]))

    elements.append(table)

    # Footer and page number
    def draw_footer(canvas, document):

        canvas.saveState()

        canvas.setStrokeColor(colors.HexColor("#17365D"))
        canvas.line(30, 30, landscape(A4)[0] - 30, 30)

        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.grey)

        canvas.drawString(
            30,
            18,
            "KARNATAKA VEHICLE ONE | Sales Report"
        )

        canvas.drawRightString(
            landscape(A4)[0] - 30,
            18,
            f"Page {document.page}"
        )

        canvas.restoreState()

    # Generate PDF
    pdf.build(
        elements,
        onFirstPage=draw_footer,
        onLaterPages=draw_footer
    )

    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="Karnataka_Vehicle_One_Sales_Report.pdf",
        mimetype="application/pdf"
    )

# --------------------------------------------------
# SALES HISTORY
# --------------------------------------------------

@app.route("/admin/sales-history")
def sales_history():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute(
        """
        SELECT
            id,
            brand,
            model,
            purchase_price,
            actual_selling_price,
            (actual_selling_price - purchase_price) AS profit,
            sold_at
        FROM vehicles
        WHERE status = 'Sold'
        ORDER BY sold_at DESC
        """
    )

    sales = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "sales_history.html",
        sales=sales
    )

# --------------------------------------------------
# MARK VEHICLE AS SOLD
# --------------------------------------------------

@app.route("/admin/mark-sold/<int:vehicle_id>", methods=["POST"])
def mark_vehicle_sold(vehicle_id):

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    actual_selling_price = request.form.get(
        "actual_selling_price", ""
    ).strip()

    if not actual_selling_price:
        return "Actual selling price is required", 400

    try:
        actual_selling_price = float(actual_selling_price)

        if actual_selling_price <= 0:
            return "Enter a valid selling price", 400

    except ValueError:
        return "Invalid selling price", 400

    connection = get_db_connection()
    cursor = connection.cursor()

    try:
        cursor.execute(
            """
            UPDATE vehicles
            SET status = 'Sold',
                actual_selling_price = %s,
                sold_at = NOW()
            WHERE id = %s AND status = 'Available'
            """,
            (actual_selling_price, vehicle_id)
        )

        if cursor.rowcount == 0:
            connection.rollback()
            return "Vehicle not found or already sold.", 404

        connection.commit()

    except Exception:
        connection.rollback()
        raise

    finally:
        cursor.close()
        connection.close()

    return redirect(url_for("admin_dashboard"))


# --------------------------------------------------
# EDIT VEHICLE
# --------------------------------------------------

@app.route("/admin/edit-vehicle/<int:vehicle_id>", methods=["GET", "POST"])
def edit_vehicle(vehicle_id):

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    if request.method == "POST":

        brand = request.form["brand"].strip()
        model = request.form["model"].strip()
        year = request.form["manufacturing_year"]
        kilometers = request.form["kilometers_driven"]
        purchase_price = request.form["purchase_price"]
        selling_price = request.form["selling_price"]
        fuel_type = request.form["fuel_type"]
        location = request.form["location"].strip()
        description = request.form["description"].strip()

        cursor.execute(
            """
            UPDATE vehicles
            SET brand = %s,
                model = %s,
                manufacturing_year = %s,
                kilometers_driven = %s,
                purchase_price = %s,
                selling_price = %s,
                fuel_type = %s,
                location = %s,
                description = %s
            WHERE id = %s
            """,
            (
                brand, model, year, kilometers,
                purchase_price, selling_price,
                fuel_type, location, description,
                vehicle_id
            )
        )

        connection.commit()
        cursor.close()
        connection.close()

        return redirect(url_for("admin_dashboard"))

    cursor.execute(
        "SELECT * FROM vehicles WHERE id = %s",
        (vehicle_id,)
    )

    vehicle = cursor.fetchone()

    cursor.close()
    connection.close()

    if vehicle is None:
        return "Vehicle not found", 404

    return render_template(
        "edit_vehicle.html",
        vehicle=vehicle
    )


# --------------------------------------------------
# DELETE VEHICLE
# --------------------------------------------------


@app.route("/admin/delete-vehicle/<int:vehicle_id>", methods=["POST"])
def delete_vehicle(vehicle_id):

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    try:
        # Get image filenames before deleting the vehicle
        cursor.execute(
            """
            SELECT image_filename
            FROM vehicle_images
            WHERE vehicle_id = %s
            """,
            (vehicle_id,)
        )

        images = cursor.fetchall()

        # Delete vehicle from database
        cursor.execute(
            "DELETE FROM vehicles WHERE id = %s",
            (vehicle_id,)
        )

        connection.commit()

        # Delete uploaded image files
        for image in images:
            filename = image["image_filename"]

            image_path = os.path.join(
                app.config["UPLOAD_FOLDER"],
                filename
            )

            if os.path.isfile(image_path):
                os.remove(image_path)

    except Exception:
        connection.rollback()
        app.logger.exception("Vehicle deletion failed")
        raise

    finally:
        cursor.close()
        connection.close()

    return redirect(url_for("admin_dashboard"))

# --------------------------------------------------
# ADMIN LOGOUT
# --------------------------------------------------

@app.route("/admin/logout")
def admin_logout():

    session.clear()

    return redirect(url_for("admin_login"))


# --------------------------------------------------
# RUN APPLICATION
# --------------------------------------------------

if __name__ == "__main__":
    app.run(debug=True)

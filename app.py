from dotenv import load_dotenv
import os
import uuid
from werkzeug.utils import secure_filename
from flask import Flask, render_template, request, redirect, url_for, session
from db import get_db_connection
from werkzeug.security import check_password_hash
load_dotenv()
app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = os.path.join(
    app.root_path, "static", "uploads"
)

app.config["MAX_CONTENT_LENGTH"] = 30 * 1024 * 1024

os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

ALLOWED_EXTENSIONS = {"png", "jpg", "jpeg", "webp"}

# Secret key for session security
app.secret_key = os.getenv("FLASK_SECRET_KEY")

# Customer Homepage
@app.route("/")
def home():
    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    cursor.execute("""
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
    """)

    vehicles = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template("index.html", vehicles=vehicles)

# Vehicle Details Page
@app.route("/vehicle/<int:vehicle_id>")
def vehicle_details(vehicle_id):

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    # Get vehicle details
    cursor.execute(
        "SELECT * FROM vehicles WHERE id = %s",
        (vehicle_id,)
    )

    vehicle = cursor.fetchone()

    if vehicle is None:
        cursor.close()
        connection.close()
        return "Vehicle not found", 404

    # Get all vehicle photos
    cursor.execute(
        "SELECT * FROM vehicle_images WHERE vehicle_id = %s",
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

# Submit Customer Enquiry
@app.route("/submit-enquiry/<int:vehicle_id>", methods=["POST"])
def submit_enquiry(vehicle_id):

    customer_name = request.form.get("customer_name", "").strip()
    phone = request.form.get("phone", "").strip()
    message = request.form.get("message", "").strip()

    # Basic validation
    if not customer_name or len(phone) != 10 or not phone.isdigit():
        return "Please enter a valid name and 10-digit phone number.", 400

    connection = get_db_connection()
    cursor = connection.cursor()

    # Check whether vehicle exists and is available
    cursor.execute(
        "SELECT id FROM vehicles WHERE id = %s AND status = 'Available'",
        (vehicle_id,)
    )

    vehicle = cursor.fetchone()

    if vehicle is None:
        cursor.close()
        connection.close()
        return "Vehicle is not available.", 404

    # Save customer enquiry
    cursor.execute("""
        INSERT INTO enquiries
        (vehicle_id, customer_name, phone, message)
        VALUES (%s, %s, %s, %s)
    """, (vehicle_id, customer_name, phone, message))

    connection.commit()

    cursor.close()
    connection.close()

    return redirect(url_for("vehicle_details", vehicle_id=vehicle_id))


# Admin Enquiry Dashboard
@app.route("/admin/enquiries")
def admin_enquiries():

    # Check admin login
    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    connection = get_db_connection()
    cursor = connection.cursor(dictionary=True)

    # Get enquiries with vehicle information
    cursor.execute("""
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
        ORDER BY e.created_at DESC
    """)

    enquiries = cursor.fetchall()

    cursor.close()
    connection.close()

    return render_template(
        "admin_enquiries.html",
        enquiries=enquiries
    )

# Update Customer Enquiry Status
@app.route("/admin/update-enquiry/<int:enquiry_id>", methods=["POST"])
def update_enquiry_status(enquiry_id):

    # Check admin login
    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    status = request.form.get("status")

    # Allow only valid statuses
    if status not in ["New", "Contacted", "Closed"]:
        return "Invalid enquiry status", 400

    connection = get_db_connection()
    cursor = connection.cursor()

    cursor.execute("""
        UPDATE enquiries
        SET status = %s
        WHERE id = %s
    """, (status, enquiry_id))

    connection.commit()

    cursor.close()
    connection.close()

    return redirect(url_for("admin_enquiries"))




# Admin Login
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
            session["admin_id"] = admin["id"]
            session["admin_username"] = admin["username"]

            return redirect(url_for("admin_dashboard"))

        return render_template(
            "admin_login.html",
            error="Invalid username or password"
        )

    return render_template("admin_login.html")


# Admin Dashboard
@app.route("/admin/dashboard")
def admin_dashboard():

    if "admin_id" not in session:
        return redirect(url_for("admin_login"))

    return render_template("admin_dashboard.html")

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
            # Validate and save uploaded images
            for image in images:

                filename = secure_filename(image.filename)

                if "." not in filename:
                    raise ValueError("Invalid image filename.")

                extension = filename.rsplit(".", 1)[1].lower()

                if extension not in ALLOWED_EXTENSIONS:
                    raise ValueError("Only JPG, JPEG, PNG and WEBP images are allowed.")

                unique_filename = f"{uuid.uuid4().hex}.{extension}"

                image_path = os.path.join(
                    app.config["UPLOAD_FOLDER"],
                    unique_filename
                )

                image.save(image_path)
                saved_files.append(image_path)

            # Connect to MySQL
            connection = get_db_connection()
            cursor = connection.cursor()

            # Insert vehicle
            cursor.execute("""
                INSERT INTO vehicles
                (brand, model, manufacturing_year,
                 kilometers_driven, purchase_price,
                 selling_price, fuel_type, location,
                 description, status)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, 'Available')
            """, (
                brand, model, year, kilometers,
                purchase_price, selling_price,
                fuel_type, location, description
            ))

            vehicle_id = cursor.lastrowid

            # Insert vehicle photo records
            for image_path in saved_files:

                image_filename = os.path.basename(image_path)

                cursor.execute("""
                    INSERT INTO vehicle_images
                    (vehicle_id, image_filename)
                    VALUES (%s, %s)
                """, (vehicle_id, image_filename))

            connection.commit()

            return redirect(url_for("admin_dashboard"))

        except Exception as e:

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


# Admin Logout
@app.route("/admin/logout")
def admin_logout():

    session.clear()

    return redirect(url_for("admin_login"))


if __name__ == "__main__":
    app.run(debug=True)

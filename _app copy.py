
import os
from datetime import timedelta
from dotenv import load_dotenv
from flask import Flask, render_template, request, redirect, url_for, flash, session
from werkzeug.utils import secure_filename
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font


load_dotenv()

app = Flask(__name__, template_folder='templates')

# Secret key for session
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'mysecretkey')
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(minutes=30)

# File upload config
UPLOAD_FOLDER = 'uploads/'
ALLOWED_EXTENSIONS = {'xls', 'xlsx'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

# Ensure upload folder exists
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

# Maintenance Mode toggle
maintenance_mode = {"status": False}

# Load securely from environment in production
ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME", "admin")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "password")
ADMIN_SECRET_KEY = os.environ.get("ADMIN_SECRET_KEY", "supersecretkey")

# Helpers
def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def get_uploaded_files():
    return [f for f in os.listdir(UPLOAD_FOLDER) if f.endswith(('.xls', '.xlsx'))]


def get_latest_file():
    files = get_uploaded_files()
    if not files:
        return None
    return os.path.join(UPLOAD_FOLDER, max(files, key=lambda f: os.path.getctime(os.path.join(UPLOAD_FOLDER, f))))

def get_modules(df):
    return [col for col in df.columns if col.startswith('MODULE_')]

def read_excel_file(file_path):
    # Use openpyxl for both xls and xlsx files
    try:
        df = pd.read_excel(file_path, engine='openpyxl')
        return df
    except Exception as e:
        raise ValueError(f"Error reading Excel file: {str(e)}")



@app.route("/", methods=["GET", "POST"])
def home():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))

    if request.method == "POST":
        cne = request.form.get("cne")
        cin = request.form.get("cin")
        name = request.form.get("name")  # changed from full_name
        major = request.form.get("major")
        semester = request.form.get("semester")
        session_type = request.form.get("session")
        year = request.form.get("year", "2025")

        if not all([cne, cin, name, major, semester, session_type]):
            return render_template('home.html', error="Please fill in all fields")

        try:
            excel_file = get_latest_file()
            if not excel_file:
                raise Exception("No file found in the uploads folder")

            df = read_excel_file(excel_file)

            match = df[
                (df['CNE'].astype(str).str.lower() == cne.lower()) &
                (df['CIN'].astype(str).str.lower() == cin.lower()) &
                (df['name'].str.lower() == name.lower()) &  # updated here
                (df['major'].str.lower() == major.lower()) &
                (df['semester'].astype(str) == semester) &
                (df['session'].str.lower() == session_type.lower()) &
                (df['year'].astype(str) == year)
            ]

            if not match.empty:
                student_data = match.iloc[0].to_dict()
                modules = get_modules(df)

                student_modules = {
                    mod.replace('MODULE_', ''): student_data.get(mod, "N/A") for mod in modules
                }

                final_result = student_data.get('final_result', 'N/A')
                total_modules = len(modules)

                student_info = {
                    'CNE': student_data.get('CNE', ''),
                    'CIN': student_data.get('CIN', ''),
                    'name': student_data.get('name'),  # still uses 'name'
                    'major': student_data.get('major', ''),
                    'year': student_data.get('year', ''),
                    'semester': student_data.get('semester', ''),
                    'session': student_data.get('session', ''),
                    'student_code': student_data.get('student_code', '')
                }

                return render_template("result.html",
                                       student_info=student_info,
                                       student_modules=student_modules,
                                       final_result=final_result,
                                       total_modules=total_modules)
            else:
                return render_template('home.html', error="No matching student found")
        except Exception as e:
            return render_template('home.html', error=f"Error: {str(e)}")

    return render_template('home.html')



# Admin login route (Redirect logged-in users to the dashboard)
@app.route("/admin", methods=["GET", "POST"])
def admin_login():
    if 'admin' in session:
        return redirect(url_for('admin_dashboard'))

    if request.method == "POST":
        username = request.form.get("username")
        password = request.form.get("password")
        secret_key = request.form.get("secret_key")

        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD and secret_key == ADMIN_SECRET_KEY:
            session['admin'] = username  # Store admin session
            flash("Login successful!", 'success')
            return redirect(url_for('admin_dashboard'))  # Redirect to dashboard after login
        else:
            flash("Invalid credentials, please try again.", 'danger')
            return render_template('admin_login.html')

    return render_template('admin_login.html')

# Admin dashboard page (Main page after login)
@app.route("/admin/dashboard")
def admin_dashboard():
    if 'admin' not in session:
        flash("You must be logged in as admin to access this page.", 'danger')
        return redirect(url_for('admin_login'))

    return render_template('dashboard.html')


@app.route("/admin/upload", methods=["GET", "POST"])
def admin_upload():
    if 'admin' not in session:
        flash("You must be logged in as admin.", "danger")
        return redirect(url_for("admin_login"))

    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))

    excel_files = get_uploaded_files()

    if request.method == "POST":
        file = request.files.get('file')
        if not file or not allowed_file(file.filename):
            flash("Invalid file. Only .xls and .xlsx files are allowed.", "danger")
        else:
            filename = secure_filename(file.filename)
            file_path = os.path.join(UPLOAD_FOLDER, filename)
            file.save(file_path)

            try:
                df = read_excel_file(file_path)
                print(f"Uploaded file preview:\n{df.head()}")
                flash("File uploaded and read successfully!", "success")
            except Exception as e:
                os.remove(file_path)
                flash(f"Error reading Excel file: {str(e)}", "danger")
                return redirect(url_for('admin_upload'))

            return redirect(url_for('admin_upload'))

    return render_template("admin_upload.html", excel_files=excel_files)


@app.route("/admin/delete/<filename>", methods=["POST"])
def delete_file(filename):
    if 'admin' not in session:
        flash("You must be logged in as admin.", "danger")
        return redirect(url_for("admin_login"))

    file_path = os.path.join(UPLOAD_FOLDER, filename)
    if os.path.exists(file_path):
        os.remove(file_path)
        flash(f"{filename} deleted.", "success")
    else:
        flash(f"File {filename} not found.", "danger")

    return redirect(url_for("admin_upload"))


@app.route("/admin/maintenance", methods=["GET", "POST"])
def admin_maintenance():
    if 'admin' not in session:
        flash("You must be logged in as admin.", "danger")
        return redirect(url_for("admin_login"))

    if request.method == "POST":
        maintenance_mode["status"] = (request.form.get("status") == "on")
        flash(f"Maintenance mode {'enabled' if maintenance_mode['status'] else 'disabled'}.", "info")
        return redirect(url_for("admin_maintenance"))

    return render_template("maintenance.html", status=maintenance_mode["status"])

# Admin logout route
@app.route("/admin/logout")
def admin_logout():
    session.pop('admin', None)
    flash("You have been logged out.", 'info')
    return redirect(url_for('admin_login'))

@app.route("/maintenance")
def maintenance_page():
    return render_template("maintenance_message.html")

# Run the app
if __name__ == "__main__":
    app.run(debug=True)



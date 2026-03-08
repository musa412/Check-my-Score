from dotenv import load_dotenv
import os
from datetime import timedelta
from flask import Flask, render_template, request, redirect, url_for, flash, session
from werkzeug.utils import secure_filename
import pandas as pd


load_dotenv()

app = Flask(__name__, template_folder='templates')

# Secret key for session
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'mysecretkey')
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(minutes=30)

# File upload config
UPLOAD_FOLDER = 'uploads/'
ALLOWED_EXTENSIONS = {'xlsx'}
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
    return [f for f in os.listdir(UPLOAD_FOLDER) if f.endswith('.xlsx')]

def get_latest_file():
    files = get_uploaded_files()
    if not files:
        return None
    return os.path.join(UPLOAD_FOLDER, max(files, key=lambda f: os.path.getctime(os.path.join(UPLOAD_FOLDER, f))))

def get_modules(df):
    columns = df.columns.tolist()
    fixed_fields = ['name', 'email', 'student_code', 'final_result', 'major', 'year', 'semester', 'session', 'generation']
    return [col for col in columns if col not in fixed_fields]


# Routes

@app.route("/", methods=["GET", "POST"])
def home():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))

    if request.method == "POST":
        name = request.form.get("name")
        email = request.form.get("email")
        student_code = request.form.get("student_code")

        try:
            excel_file = get_latest_file()
            if not excel_file:
                raise Exception("No file found")

            df = pd.read_excel(excel_file)
            match = df[
                (df['name'].str.lower() == name.lower()) &
                (df['email'].str.lower() == email.lower()) &
                (df['student_code'] == int(student_code))
            ]

            if not match.empty:
                student_data = match.iloc[0].to_dict()
                modules = get_modules(df)
                student_modules = {mod: student_data[mod] for mod in modules}
                final_result = student_data['final_result']
                total_modules = len(modules)

                student_info = {
                    'major': student_data.get('major', ''),
                    'year': student_data.get('year', ''),
                    'semester': student_data.get('semester', ''),
                    'session': student_data.get('session', ''),
                    'generation': student_data.get('generation', ''),
                    'student_code': student_data.get('student_code'),
                    'name': student_data.get('name'),
                    'email': student_data.get('email')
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
    # If the admin is already logged in, redirect to the dashboard
    if 'admin' in session:
        return redirect(url_for('admin_dashboard'))  # Redirect to the dashboard if logged in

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
    # If the admin is not logged in, redirect to the login page
    if 'admin' not in session:
        flash("You must be logged in as admin to access this page.", 'danger')
        return redirect(url_for('admin_login'))  # Redirect to login page if not logged in

    # Render the dashboard page if logged in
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
            flash("Invalid file. Only .xlsx allowed.", "danger")
        else:
            filename = secure_filename(file.filename)
            file.save(os.path.join(UPLOAD_FOLDER, filename))
            flash("File uploaded successfully!", "success")
            return redirect(url_for('admin_upload'))

    return render_template("admin_upload.html", excel_files=excel_files)

@app.route('/admin/dashboard', methods=['GET', 'POST'])
def admin_dashboard():
    uploaded_files = get_uploaded_files()  # Get list of already uploaded files

    if request.method == 'POST':
        file = request.files['file']
        if file:
            # Read the Excel file using pandas
            df = pd.read_excel(file)
            print(df.head())  # This will print the first few rows to the console for debugging

            # Process the data from the Excel file
            for _, row in df.iterrows():
                # Ensure the necessary columns are present and correctly named
                file_data = {
                    'filename': file.filename,
                    'major': row.get('major', ''),
                    'year': row.get('year', ''),
                    'semester': row.get('semester', ''),
                    'session': row.get('session', ''),
                    'generation': row.get('generation', ''),
                }
                uploaded_files.append(file_data)  # Append file data to the list

            # Sort the files based on 'year', 'semester', 'major', and 'generation'
            uploaded_files.sort(key=lambda x: (x['year'], x['semester'], x['major'], x['generation']), reverse=True)

            # Debug: Check if uploaded_files has data
            print(uploaded_files)

            # Redirect after handling the file
            flash(f"File {file.filename} uploaded successfully.", "success")
            return redirect(url_for('admin_dashboard'))

    # Render the dashboard page with uploaded files
    return render_template('admin_dashboard.html', excel_files=uploaded_files)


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
    session.pop('admin', None)  # Remove the admin session
    flash("You have been logged out.", 'info')
    return redirect(url_for('admin_login'))  # Redirect to login page after logout

@app.route("/maintenance")
def maintenance_page():
    return render_template("maintenance_message.html")

# Run the app
if __name__ == "__main__":
    app.run(debug=True)

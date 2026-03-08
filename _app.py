from dotenv import load_dotenv
import os
from datetime import timedelta
from flask import Flask, render_template, request, redirect, url_for, flash, session, make_response
from werkzeug.utils import secure_filename
import pandas as pd
from weasyprint import HTML
from datetime import datetime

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
    """Dynamically detect all modules and their elements from DataFrame columns"""
    modules = []
    
    # Find all score columns (base 'score' and 'score.N')
    score_columns = [col for col in df.columns if col == 'score' or (col.startswith('score.') and col[6:].isdigit())]
    score_columns.sort(key=lambda x: (x != 'score', float('inf') if x == 'score' else float(x.split('.')[1])))
    
    print("\nFound score columns:", score_columns)
    
    # Get all non-system columns (exclude standard info columns)
    info_columns = {'CNE', 'CIN', 'name', 'major', 'semester', 'session', 'year', 'final_result', 'student_code'}
    
    # Process each module
    for i, score_col in enumerate(score_columns):
        module_info = {}
        module_info['name'] = str(i + 1)
        
        # Get the module number (empty for first module, number for others)
        module_num = '' if score_col == 'score' else score_col.split('.')[1]
        
        # Find status column
        status_col = f'status{"."+module_num if module_num else ""}'
        
        # Get element columns between this score and the next
        all_cols = list(df.columns)
        curr_idx = all_cols.index(score_col)
        next_score = score_columns[i + 1] if i < len(score_columns) - 1 else None
        next_idx = all_cols.index(next_score) if next_score else len(all_cols)
        
        module_cols = list(df.columns[curr_idx:next_idx])
        
        # Get element columns (exclude score, status and system columns)
        element_cols = [col for col in module_cols 
                       if col != score_col 
                       and col != status_col 
                       and not col.endswith('score')
                       and not col.endswith('status')
                       and col not in info_columns]
        
        # Find the parent MODULE_ name by looking at columns before the elements
        parent_name = None
        if element_cols:
            # Look for MODULE_ column before these elements
            first_element_idx = min(all_cols.index(elem) for elem in element_cols)
            for col in reversed(all_cols[:first_element_idx]):
                if col.startswith('MODULE_'):
                    parent_name = col  # Keep the full MODULE_ name
                    break
        
        if parent_name is None:
            parent_name = f'MODULE_{i+1}'
        
        module_info['parent_name'] = parent_name
        module_info['score_col'] = score_col
        module_info['status_col'] = status_col
        module_info['elements'] = element_cols
        
        print(f"\nModule {module_info['name']} info:")
        print(f"Parent name: {parent_name}")
        print(f"Score column: {score_col}")
        print(f"Status column: {status_col}")
        print(f"Elements: {element_cols}")
        
        modules.append(module_info)
    
    print("\nDetected modules:", modules)
    return modules

def get_modules_in_excel_order(df):
    """Return modules in the same order as in the Excel file (MultiIndex columns)"""
    info_columns = {'CNE', 'CIN', 'name', 'major', 'semester', 'session', 'year', 'final_result', 'student_code'}
    module_names = [col[0] for col in df.columns if col[0] not in info_columns]
    module_names = list(dict.fromkeys(module_names))  # Remove duplicates, keep order

    modules = []
    for module in module_names:
        module_cols = [col for col in df.columns if col[0] == module]
        elements = [col[1] for col in module_cols if col[1] not in ('score', 'status')]
        modules.append({
            'name': module,
            'score_col': (module, 'score'),
            'status_col': (module, 'status'),
            'elements': elements
        })
    return modules

def read_excel_file(file_path):
    """Read Excel file without modifying column names"""
    try:
        print("\n=== Reading Excel File ===")
        print(f"File path: {file_path}")
        
        # Read the Excel file with header at row 1 (second row) to skip merged cells
        df = pd.read_excel(file_path, engine='openpyxl', header=1)
        
        if df.empty:
            raise ValueError("Excel file is empty")
        
        print("DataFrame columns:", df.columns.tolist())
        print("First row:", df.iloc[0].to_dict())
        
        return df
    except Exception as e:
        print(f"Error reading Excel file: {str(e)}")
        import traceback
        traceback.print_exc()
        raise ValueError(f"Error reading Excel file: {str(e)}")

def parse_module_data(df, module_info, row_data):
    """Parse module data dynamically based on detected structure"""
    try:
        print(f"\nParsing module: {module_info['name']}")
        
        # Get score and status
        score = row_data.get(module_info['score_col'], 'N/A')
        status = row_data.get(module_info['status_col'], 'N/A')
        
        # Get elements if any
        elements = []
        if module_info['elements']:
            for elem_col in sorted(module_info['elements']):
                # Clean up element name for display
                elem_name = elem_col.upper()
                if '_' in elem_col:
                    # Split on underscore and take last part
                    elem_name = elem_col.split('_')[-1].upper()
                
                elements.append({
                    'name': elem_name,
                    'score': row_data.get(elem_col, 'N/A')
                })
        
        return {
            'info': {
                'score': score if score != 'N/A' else row_data.get(module_info['name'], 'N/A'),
                'status': status,
                'is_composite': bool(elements),
                'parent_name': module_info['parent_name']
            },
            'elements': elements if elements else None
        }
            
    except Exception as e:
        print(f"Error parsing module {module_info['name']}: {str(e)}")
        import traceback
        traceback.print_exc()
        return {
            'info': {
                'score': "N/A",
                'status': "N/A",
                'is_composite': False,
                'parent_name': module_info['parent_name']
            },
            'elements': None
        }

@app.route("/authentcation", methods=["GET", "POST"])
def home():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))

    if request.method == "POST":
        try:
            cne = request.form.get("cne")
            cin = request.form.get("cin")
            name = request.form.get("name")
            major = request.form.get("major")
            semester = request.form.get("semester")
            session_type = request.form.get("session")
            year = request.form.get("year", "2025")

            print("\n=== Student Search Debug Info ===")
            print("Form data received:", {
                'cne': cne,
                'cin': cin,
                'name': name,
                'major': major,
                'semester': semester,
                'session': session_type,
                'year': year
            })

            if not all([cne, cin, name, major, semester, session_type]):
                return render_template('home.html', error="Please fill in all fields")

            excel_file = get_latest_file()
            if not excel_file:
                return render_template('home.html', error="No file found in the uploads folder")

            # Read the Excel file
            df = read_excel_file(excel_file)
            
            print("\nDataFrame Info:")
            print("Columns:", df.columns.tolist())
            print("First few rows:")
            print(df.head())
            
            # Debug each condition separately
            cne_match = df['CNE'].astype(str).str.lower() == cne.lower()
            cin_match = df['CIN'].astype(str).str.lower() == cin.lower()
            name_match = df['name'].str.lower() == name.lower()
            major_match = df['major'].str.lower() == major.lower()
            semester_match = df['semester'].astype(str) == semester
            session_match = df['session'].str.lower() == session_type.lower()
            year_match = df['year'].astype(str) == year

            print("\nMatching conditions results:")
            print(f"CNE matches: {cne_match.sum()}")
            print(f"CIN matches: {cin_match.sum()}")
            print(f"Name matches: {name_match.sum()}")
            print(f"Major matches: {major_match.sum()}")
            print(f"Semester matches: {semester_match.sum()}")
            print(f"Session matches: {session_match.sum()}")
            print(f"Year matches: {year_match.sum()}")

            # Apply all filters
            match = df[
                cne_match &
                cin_match &
                name_match &
                major_match &
                semester_match &
                session_match &
                year_match
            ]

            print(f"\nFinal matches found: {len(match)}")
            if not match.empty:
                student_data = match.iloc[0].to_dict()
                modules = get_modules(df)
                
                # Process modules using parse_module_data
                student_modules = {}
                for module_info in modules:
                    module_data = parse_module_data(df, module_info, student_data)
                    # Remove MODULE_ prefix from the module name for display
                    clean_name = module_info['name']
                    student_modules[clean_name] = module_data

                final_result = student_data.get('final_result', 'N/A')
                total_modules = len(modules)

                student_info = {
                    'CNE': student_data.get('CNE', ''),
                    'CIN': student_data.get('CIN', ''),
                    'name': student_data.get('name', ''),
                    'major': student_data.get('major', ''),
                    'year': student_data.get('year', ''),
                    'semester': student_data.get('semester', ''),
                    'session': student_data.get('session', ''),
                    'student_code': student_data.get('student_code', '')
                }

                print("\nProcessed data:")
                print("Student info:", student_info)
                print("Modules:", student_modules)
                print("Final result:", final_result)

                return render_template("result.html",
                                    student_info=student_info,
                                    student_modules=student_modules,
                                    final_result=final_result,
                                    total_modules=total_modules,
                                    now=datetime.now
                                    )
            else:
                return render_template('home.html', error="No matching student found")

        except Exception as e:
            print(f"Error processing request: {str(e)}")
            import traceback
            traceback.print_exc()
            return render_template('home.html', error=f"Error: {str(e)}")

    return render_template('home.html')


# Admin login route (Redirect logged-in users to the dashboard)
@app.route("/admin/", methods=["GET", "POST"])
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

@app.route("/")
def index_page():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))
    return render_template("index.html")

@app.route("/services")
def index_serv_page():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))
    return redirect("/#serv")

@app.route("/tutorial")
def index_tutorial_page():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))
    return redirect("/#totorial")

@app.route("/about")
def about_page():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))
    return render_template("about.html")

@app.route("/contact")
def contact_page():
    if maintenance_mode["status"]:
        return redirect(url_for("maintenance_page"))
    return render_template("contact.html")

@app.route('/result/pdf')
def result_pdf():
    try:
        # Get student info from query parameters and standardize case
        cne = request.args.get('cne', '').strip()
        cin = request.args.get('cin', '').strip()
        name = request.args.get('name', '').strip()
        major = request.args.get('major', '').strip()
        semester = request.args.get('semester', '').strip()
        session_type = request.args.get('session', '').strip()
        year = request.args.get('year', '2025').strip()

        print("PDF generation - Form data received:", {
            'cne': cne,
            'cin': cin,
            'name': name,
            'major': major,
            'semester': semester,
            'session': session_type,
            'year': year
        })

        # Validate that required info is provided
        if not all([cne, cin, name, major, semester, session_type]):
            return "Missing required student info in query parameters", 400

        excel_file = get_latest_file()
        if not excel_file:
            return "No student data file available", 404

        # Read the Excel file
        df = read_excel_file(excel_file)
        
        # Filter based on student information using uppercase column names
        match = df[
            (df['CNE'].astype(str).str.lower() == cne.lower()) &
            (df['CIN'].astype(str).str.lower() == cin.lower()) &
            (df['name'].str.lower() == name.lower()) &
            (df['major'].str.lower() == major.lower()) &
            (df['semester'].astype(str) == semester) &
            (df['session'].str.lower() == session_type.lower()) &
            (df['year'].astype(str) == year)
        ]

        print(f"PDF generation - Found {len(match)} matching rows")
        if match.empty:
            return "No matching student found", 404

        # Get student data
        student_data = match.iloc[0].to_dict()
        
        # Get modules
        modules = get_modules(df)
        student_modules = {}
        
        print(f"PDF generation - Found modules: {modules}")
        
        # Use the same logic as the main result page
        for module_info in modules:
            module_data = parse_module_data(df, module_info, student_data)
            clean_name = module_info['name']
            student_modules[clean_name] = module_data

        # Get basic info
        student_info = {
            'CNE': student_data.get('CNE', ''),
            'CIN': student_data.get('CIN', ''),
            'name': student_data.get('name', ''),
            'major': student_data.get('major', ''),
            'year': student_data.get('year', ''),
            'semester': student_data.get('semester', ''),
            'session': student_data.get('session', '')
        }

        # Get final result
        final_result = student_data.get('final_result', 'N/A')
        total_modules = len(modules)

        # Render the template as HTML string
        rendered = render_template(
            'result.html',
            student_info=student_info,
            student_modules=student_modules,
            final_result=final_result,
            total_modules=total_modules,
            now=datetime.now
        )

        # Generate PDF using WeasyPrint
        pdf = HTML(string=rendered).write_pdf()

        response = make_response(pdf)
        response.headers['Content-Type'] = 'application/pdf'
        response.headers['Content-Disposition'] = f'attachment; filename={student_info["name"]}_{student_info["CIN"]}_{student_info["major"]}_{student_info["session"]}_result.pdf'
        return response

    except Exception as e:
        print(f"Error generating PDF: {str(e)}")
        import traceback
        traceback.print_exc()
        return f"Error generating PDF: {str(e)}", 500

# Run the app
if __name__ == "__main__":
    app.run(debug=True)

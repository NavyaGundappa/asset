from flask import Flask, render_template, request, redirect, url_for, flash, session
from waitress import serve
import logging
import os
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, jsonify
import pyodbc
from datetime import datetime
import pandas as pd
import io
import csv
from flask import make_response
import io
from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation

app = Flask(__name__)
app.secret_key = "secretkey123"
locations = []
sublocations = []


@app.route('/test')
def test():
    return render_template('asset.html')


# ---------- SQL Server Connection ------------------------------------------------------------------------------------------
SERVER_NAME = r'localhost\SQLEXPRESS'
DATABASE_NAME = 'AssetManagement'
DRIVER_NAME = '{ODBC Driver 17 for SQL Server}'

CONN_STR = f'Driver={DRIVER_NAME};Server={SERVER_NAME};Database={DATABASE_NAME};Trusted_Connection=yes;'


def get_conn():  # or def get_db_connection():
    """Establishes a connection to the SQL Server database."""
    try:
        return pyodbc.connect(CONN_STR)
    except pyodbc.Error as ex:
        sqlstate = ex.args[0]
        print(f"Database connection failed: {sqlstate}")
        print("Please ensure the SQL Server is running, the database name is correct, and the ODBC driver is installed.")
        return None

# ---------- LOGIN -----------------------------------------------------------------------------------------------------------------------


@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        conn = get_conn()
        cursor = conn.cursor()
        cursor.execute(
            "SELECT UserID, UserName, Role, DepartmentAccess FROM Users WHERE UserName=? AND Password=?",
            (username, password)
        )
        user = cursor.fetchone()
        conn.close()

        if user:
            session['user_id'] = user[0]
            session['username'] = user[1]   # <-- store username in session
            session['role'] = user[2]
            session['dept_access'] = user[3]
            # Redirect all users to add_asset page after login
            return redirect(url_for('add_asset'))
        else:
            flash("Invalid credentials", "error")
    return render_template('login.html')

# ----------------------logout------------------------------------------------------------------------------------------------


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

# ---------- DASHBOARD ------------------------------------------------------------------------------------------------------

# ---------- ADD ASSET ------------------------------------------------------------------------------------------------------


def parse_date(date_str):
    """Convert CSV date string into Python date object or None."""
    if not date_str or not date_str.strip():
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):  # added DD-MM-YYYY
        try:
            return datetime.strptime(date_str.strip(), fmt).date()
        except ValueError:
            continue
    return None


@app.route('/add_asset', methods=['GET', 'POST'])
def add_asset():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Fetch Departments with Custodian
    cursor.execute(
        "SELECT DepartmentID, DepartmentName, Custodian FROM Departments")
    departments = cursor.fetchall()

    cursor.execute(
        "SELECT AssignDeptID, DepartmentName FROM AssignableDepartments ORDER BY DepartmentName")
    assignable_departments = cursor.fetchall()

    print("=== DEPARTMENTS DATA ===")
    for dept in departments:
        print(f"ID: {dept[0]}, Name: '{dept[1]}', Custodian: '{dept[2]}'")

    # Fetch Makes
    cursor.execute("SELECT MakeID, MakeName FROM Makes")
    makes = cursor.fetchall()

    # Fetch Asset Types
    cursor.execute(
        "SELECT AssetTypeID, AssetTypeName FROM AssetTypes ORDER BY AssetTypeName")
    asset_types = cursor.fetchall()

    # Get user's department custodian for non-admin users
    user_dept_custodian = None
    user_dept_id = None
    user_dept_name = None

    if session['role'] != 'Admin':
        dept_name = session['dept_access']
        print(f"=== FINDING USER DEPARTMENT ===")
        print(f"Looking for department: '{dept_name}'")

        # Find the user's department
        for dept in departments:
            if dept[1] == dept_name:
                user_dept_id = dept[0]
                user_dept_custodian = dept[2]
                user_dept_name = dept[1]
                print(
                    f"✅ FOUND: ID={user_dept_id}, Custodian='{user_dept_custodian}'")
                break

    # Fetch assets
    if session['role'] == 'Admin':
        cursor.execute("""
            SELECT a.AssetID, a.AssetName, a.AssetCode, a.SerialNumber, d.DepartmentName,
                   aa.AssignmentID,
                   COALESCE(m.MakeName, '-') AS MakeName,
                   COALESCE(mo.ModelName, '-') AS ModelName,
                   a.InvoiceNumber
            FROM Assets a
            LEFT JOIN Departments d ON a.DepartmentID = d.DepartmentID
            LEFT JOIN AssetAssignments aa ON a.AssetID = aa.AssetID AND aa.Returned = 0
            LEFT JOIN Makes m ON a.MakeID = m.MakeID
            LEFT JOIN Models mo ON a.ModelID = mo.ModelID
            ORDER BY a.AssetID DESC
        """)
    else:
        if user_dept_id:
            cursor.execute("""
                SELECT a.AssetID, a.AssetName, a.AssetCode, a.SerialNumber, d.DepartmentName,
                       aa.AssignmentID,
                       COALESCE(m.MakeName, '-') AS MakeName,
                       COALESCE(mo.ModelName, '-') AS ModelName,
                       a.InvoiceNumber
                FROM Assets a
                LEFT JOIN Departments d ON a.DepartmentID = d.DepartmentID
                LEFT JOIN AssetAssignments aa ON a.AssetID = aa.AssetID AND aa.Returned = 0
                LEFT JOIN Makes m ON a.MakeID = m.MakeID
                LEFT JOIN Models mo ON a.ModelID = mo.ModelID
                WHERE a.DepartmentID=?
                ORDER BY a.AssetID DESC
            """, (user_dept_id,))
        else:
            assets_list = []

    assets_list = cursor.fetchall()

    if request.method == 'POST':
        # ---------- Bulk Upload ----------
        if 'bulk_upload' in request.files:
            file = request.files['bulk_upload']
            if file and file.filename.endswith('.csv'):
                try:
                    try:
                        csv_data = file.read().decode('utf-8-sig').splitlines()
                    except UnicodeDecodeError:
                        file.seek(0)
                        csv_data = file.read().decode('latin1').splitlines()

                    csv_reader = csv.DictReader(csv_data)
                    success_count, error_count = 0, 0
                    errors = []

                    for row_num, row in enumerate(csv_reader, 2):
                        try:
                            required_fields = ['asset_name',
                                               'department', 'asset_type']
                            missing = [f for f in required_fields if not row.get(
                                f) or not row.get(f).strip()]
                            if missing:
                                errors.append(
                                    f"Row {row_num}: Missing required fields: {', '.join(missing)}")
                                error_count += 1
                                continue

                            asset_name = row['asset_name'].strip()
                            dept_name = row['department'].strip()
                            asset_type_name = row['asset_type'].strip()
                            invoice_number = row.get(
                                'invoice_number', '').strip()

                            # Department validation
                            cursor.execute(
                                "SELECT DepartmentID, DepartmentName, Custodian FROM Departments WHERE DepartmentName=?", (dept_name,))
                            dept_data = cursor.fetchone()
                            if not dept_data:
                                valid_depts = [d[1] for d in departments]
                                errors.append(
                                    f"Row {row_num}: Department '{dept_name}' not found. Valid: {', '.join(valid_depts)}")
                                error_count += 1
                                continue
                            dept_id, dept_name_db, dept_custodian = dept_data

                            # For non-admin users, check if they're trying to add to a different department
                            if session['role'] != 'Admin' and dept_name_db != session['dept_access']:
                                errors.append(
                                    f"Row {row_num}: You don't have permission to add assets to '{dept_name_db}' department")
                                error_count += 1
                                continue

                            # Asset Type
                            cursor.execute(
                                "SELECT AssetTypeID FROM AssetTypes WHERE AssetTypeName=?", (asset_type_name,))
                            asset_type_data = cursor.fetchone()
                            if asset_type_data:
                                asset_type_id = asset_type_data[0]
                            else:
                                cursor.execute(
                                    "INSERT INTO AssetTypes (AssetTypeName) OUTPUT INSERTED.AssetTypeID VALUES (?)", (asset_type_name,))
                                asset_type_id = cursor.fetchone()[0]

                            # Make
                            make_id = None
                            if row.get('make') and row['make'].strip():
                                make_name = row['make'].strip()
                                cursor.execute(
                                    "SELECT MakeID FROM Makes WHERE MakeName=?", (make_name,))
                                make_data = cursor.fetchone()
                                if make_data:
                                    make_id = make_data[0]
                                else:
                                    cursor.execute(
                                        "INSERT INTO Makes (MakeName) OUTPUT INSERTED.MakeID VALUES (?)", (make_name,))
                                    make_id = cursor.fetchone()[0]

                            # Model
                            model_id = None
                            if row.get('model') and row['model'].strip():
                                model_name = row['model'].strip()
                                cursor.execute(
                                    "SELECT ModelID FROM Models WHERE ModelName=?", (model_name,))
                                model_data = cursor.fetchone()
                                if model_data:
                                    model_id = model_data[0]
                                else:
                                    cursor.execute(
                                        "INSERT INTO Models (ModelName, MakeID) OUTPUT INSERTED.ModelID VALUES (?, ?)", (model_name, make_id))
                                    model_id = cursor.fetchone()[0]

                            # Cost
                            cost_value = 0
                            if row.get('cost') and row['cost'].strip():
                                try:
                                    cost_value = float(row['cost'])
                                except ValueError:
                                    errors.append(
                                        f"Row {row_num}: Invalid cost '{row['cost']}'")
                                    error_count += 1
                                    continue

                            # Dates
                            invoice_date = parse_date(row.get('invoice_date'))
                            warranty_date = parse_date(row.get('warranty'))
                            if row.get('invoice_date') and not invoice_date:
                                errors.append(
                                    f"Row {row_num}: Invalid invoice date '{row.get('invoice_date')}'")
                                error_count += 1
                                continue
                            if row.get('warranty') and not warranty_date:
                                errors.append(
                                    f"Row {row_num}: Invalid warranty date '{row.get('warranty')}'")
                                error_count += 1
                                continue

                            # Generate Asset Code
                            dept_prefix_map = {
                                'IT': 'IT', 'Biomedical': 'BIO', 'Non medical': 'NM'}
                            prefix = dept_prefix_map.get(
                                dept_name_db, dept_name_db[:3].upper())
                            cursor.execute(
                                "SELECT COUNT(*) FROM Assets WHERE DepartmentID=?", (dept_id,))
                            count = cursor.fetchone()[0] + 1
                            asset_code = f"{prefix}-{count:03d}"

                            # Use department custodian if custodian not provided
                            custodian_value = row.get('custodian', '').strip()
                            if not custodian_value and dept_custodian:
                                custodian_value = dept_custodian

                            # Insert asset
                            cursor.execute("""
                                INSERT INTO Assets (
                                    AssetType, AssetName, AssetCode, SerialNumber, MakeID, ModelID, 
                                    DepartmentID, InvoiceNumber, InvoiceDate, Cost, WarrantyExpire, Description, Custodian
                                )
                                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """, (
                                asset_type_id,
                                asset_name,
                                asset_code,
                                row.get('serial_number', '').strip(),
                                make_id,
                                model_id,
                                dept_id,
                                invoice_number,
                                invoice_date,
                                cost_value,
                                warranty_date,
                                row.get('description', '').strip(),
                                custodian_value
                            ))

                            success_count += 1

                        except Exception as e:
                            error_count += 1
                            errors.append(f"Row {row_num}: {str(e)}")

                    conn.commit()
                    if success_count > 0:
                        flash(
                            f"Bulk upload completed: {success_count} assets added successfully", "success")
                    if errors:
                        flash(
                            f"Bulk upload had {error_count} errors. Check below.", "warning")
                        session['bulk_upload_errors'] = errors

                except Exception as e:
                    flash(f"Error processing CSV file: {str(e)}", "error")
            else:
                flash("Please upload a valid CSV file", "error")

        # ---------- Single Asset Add ----------
        else:
            # Handle department assignment based on user role
            if session['role'] == 'Admin':
                dept_id = request.form.get('department')
                # Get custodian from selected department
                cursor.execute(
                    "SELECT Custodian FROM Departments WHERE DepartmentID=?", (dept_id,))
                dept_custodian_data = cursor.fetchone()
                dept_custodian = dept_custodian_data[0] if dept_custodian_data else None
            else:
                # For department users, automatically use their assigned department
                dept_name = session['dept_access']
                cursor.execute(
                    "SELECT DepartmentID, Custodian FROM Departments WHERE DepartmentName=?", (dept_name,))
                dept_row = cursor.fetchone()
                dept_id = dept_row[0] if dept_row else None
                dept_custodian = dept_row[1] if dept_row else None

            if not dept_id:
                flash("Department not found", "error")
                return redirect(url_for('add_asset'))

            cursor.execute(
                "SELECT DepartmentName FROM Departments WHERE DepartmentID=?", (dept_id,))
            dept_data = cursor.fetchone()
            dept_name = dept_data[0] if dept_data else "GEN"

            dept_prefix_map = {'IT': 'IT',
                               'Biomedical': 'BIO', 'Non medical': 'NM'}
            prefix = dept_prefix_map.get(dept_name, dept_name[:3].upper())
            cursor.execute(
                "SELECT COUNT(*) FROM Assets WHERE DepartmentID=?", (dept_id,))
            count = cursor.fetchone()[0] + 1 if dept_id else 1
            asset_code = f"{prefix}-{count:03d}"

            invoice_date = parse_date(request.form.get('invoice_date'))
            warranty_date = parse_date(request.form.get('warranty'))
            invoice_number = request.form.get('invoice_number', '').strip()

            # Use department custodian if custodian not provided
            custodian_value = request.form.get('custodian', '').strip()
            if not custodian_value and dept_custodian:
                custodian_value = dept_custodian

            cursor.execute("""
                INSERT INTO Assets (
                    AssetType, AssetName, AssetCode, SerialNumber, MakeID, ModelID, 
                    DepartmentID, InvoiceNumber, InvoiceDate, Cost, WarrantyExpire, Description, Custodian
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                request.form.get('asset_type'),
                request.form.get('asset_name'),
                asset_code,
                request.form.get('serial_number'),
                request.form.get('make'),
                request.form.get('model'),
                dept_id,
                invoice_number,
                invoice_date,
                request.form.get('cost') if request.form.get('cost') else 0,
                warranty_date,
                request.form.get('description'),
                custodian_value
            ))

            conn.commit()
            flash(
                f"Asset added successfully with code {asset_code}", "success")

        return redirect(url_for('add_asset'))

    bulk_errors = session.pop('bulk_upload_errors', []
                              ) if 'bulk_upload_errors' in session else []

    conn.close()

    print(f"=== FINAL VALUES ===")
    print(f"User Role: {session.get('role')}")
    print(f"User Department: {session.get('dept_access')}")
    print(f"User Dept Custodian: {user_dept_custodian}")

    return render_template(
        'add_asset.html',
        departments=departments,
        assignable_departments=assignable_departments,
        makes=makes,
        asset_types=asset_types,
        assets=assets_list,
        bulk_errors=bulk_errors,
        user_dept_custodian=user_dept_custodian,
        user_dept_id=user_dept_id,
        user_dept_name=session.get('dept_access')
    )

# ---------- GET MODELS BY MAKE (AJAX) --------------------------------------------------------------------------------------


@app.route('/get_models/<int:make_id>')
def get_models(make_id):
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT ModelID, ModelName FROM Models WHERE MakeID = ?", (make_id,))
    rows = cursor.fetchall()
    models = [{'id': r[0], 'name': r[1]} for r in rows]
    return jsonify(models)


# ------------------------view assets------------------------------------------------------------------------------------------

@app.route('/assets')
def assets():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # **CHANGE 1: Fetch departments with custodian information**
    cursor.execute(
        "SELECT DepartmentID, DepartmentName, Custodian FROM Departments")
    departments = cursor.fetchall()  # This will be (id, name, custodian)

    # **CHANGE 2: Fetch asset types**
    cursor.execute("SELECT AssetTypeID, AssetTypeName FROM AssetTypes")
    asset_types = cursor.fetchall()

    # **CHANGE 3: Fetch makes**
    cursor.execute("SELECT MakeID, MakeName FROM Makes")
    makes = cursor.fetchall()

    if session['role'] == 'Admin':
        cursor.execute("""
            SELECT a.AssetID, a.AssetName, a.AssetCode, d.DepartmentName,
                   aa.AssignmentID,
                   COALESCE(m.MakeName, '-') AS MakeName,
                   COALESCE(mo.ModelName, '-') AS ModelName
            FROM Assets a
            LEFT JOIN Departments d ON a.DepartmentID = d.DepartmentID
            LEFT JOIN AssetAssignments aa ON a.AssetID = aa.AssetID AND aa.Returned = 0
            LEFT JOIN Makes m ON a.MakeID = m.MakeID
            LEFT JOIN Models mo ON a.ModelID = mo.ModelID
        """)
    else:
        dept_name = session['dept_access']
        cursor.execute(
            "SELECT DepartmentID FROM Departments WHERE DepartmentName=?", (dept_name,))
        row = cursor.fetchone()
        if row:
            dept_id = row[0]
        else:
            flash("Your department was not found. Please contact admin.")
            return redirect(url_for('login'))

        cursor.execute("""
            SELECT a.AssetID, a.AssetName, a.AssetCode, d.DepartmentName,
                   aa.AssignmentID,
                   COALESCE(m.MakeName, '-') AS MakeName,
                   COALESCE(mo.ModelName, '-') AS ModelName
            FROM Assets a
            LEFT JOIN Departments d ON a.DepartmentID = d.DepartmentID
            LEFT JOIN AssetAssignments aa ON a.AssetID = aa.AssetID AND aa.Returned = 0
            LEFT JOIN Makes m ON a.MakeID = m.MakeID
            LEFT JOIN Models mo ON a.ModelID = mo.ModelID
            WHERE a.DepartmentID=?
        """, (dept_id,))

    assets_list = cursor.fetchall()
    conn.close()

    # **CHANGE 4: Pass all required data to template**
    return render_template('add_asset.html',
                           assets=assets_list,
                           departments=departments,      # Added
                           asset_types=asset_types,      # Added
                           makes=makes)                  # Added


# -------------------------Assign Asset----------------------------------------------------------------------------------------


@app.route('/assign/<int:asset_id>', methods=['GET', 'POST'])
def assign(asset_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()  # SQL Server connection
    cursor = conn.cursor()

    # 1️⃣ Get asset info
    cursor.execute(
        "SELECT AssetName, DepartmentID FROM Assets WHERE AssetID = ?", (asset_id,))
    asset = cursor.fetchone()
    if not asset:
        conn.close()
        flash("Asset not found", "error")
        return redirect(url_for('assets'))

    current_dept_id = asset[1]

    # 2️⃣ Fetch all assignable departments
    cursor.execute(
        "SELECT AssignDeptID, DepartmentName FROM AssignableDepartments")
    departments = cursor.fetchall()

    # 3️⃣ Fetch locations
    cursor.execute("SELECT LocationID, LocationName FROM Locations")
    locations = cursor.fetchall()

    # 4️⃣ Fetch sublocations
    cursor.execute("""
        SELECT s.SublocationID, s.SublocationName, l.LocationName
        FROM Sublocations s
        JOIN Locations l ON s.LocationID = l.LocationID
    """)
    sublocations = cursor.fetchall()

    # 5️⃣ Handle form submission
    if request.method == 'POST':
        employee_name = request.form.get('employee_name')
        employee_id = request.form.get('employee_id')
        assigned_dept_id = request.form.get('assigned_dept')  # AssignDeptID
        assigned_subdept = request.form.get('assigned_subdept')  # from form
        location_id = request.form.get('location') or None
        sublocation_id = request.form.get('sublocation') or None

        if not employee_name or not employee_id or not assigned_dept_id:
            flash("Please fill all required fields", "error")
            conn.close()
            return redirect(url_for('assign', asset_id=asset_id))

        # ✅ Convert SubDepartment to int or None
        sub_dept_id = int(assigned_subdept) if assigned_subdept else None

        try:
            # Get assignable department name
            cursor.execute(
                "SELECT DepartmentName FROM AssignableDepartments WHERE AssignDeptID=?",
                (assigned_dept_id,)
            )
            assignable_dept_result = cursor.fetchone()
            if not assignable_dept_result:
                flash("Selected department not found", "error")
                conn.close()
                return redirect(url_for('assign', asset_id=asset_id))

            assignable_dept_name = assignable_dept_result[0]

            # ✅ Use Python datetime object for SQL Server
            action_date = datetime.now()

            # Insert into AssetAssignments
            cursor.execute("""
                INSERT INTO AssetAssignments
                (AssetID, EmployeeName, EmployeeID, AssignedDepartment, AssignedSubDept,
                 LocationID, SublocationID, AssignableDeptID, Returned)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0)
            """, (
                asset_id, employee_name, employee_id, assignable_dept_name,
                sub_dept_id, location_id, sublocation_id, assigned_dept_id
            ))

            # Insert into AssetHistory with ActionDate
            cursor.execute("""
                INSERT INTO AssetHistory
                (AssetID, EmployeeName, EmployeeID, Department, SubDepartment, Action,
                 LocationID, SublocationID, AssignableDeptID, ActionDate, AssignableDeptName)
                VALUES (?, ?, ?, ?, ?, 'Assigned', ?, ?, ?, ?, ?)
            """, (
                asset_id, employee_name, employee_id, assignable_dept_name,
                sub_dept_id, location_id, sublocation_id,
                assigned_dept_id, action_date, assignable_dept_name
            ))

            conn.commit()
            flash("Asset assigned successfully!", "success")

        except Exception as e:
            conn.rollback()
            flash(f"Error assigning asset: {str(e)}", "error")

        finally:
            conn.close()

        return redirect(url_for('assets'))

    # 6️⃣ Render template
    conn.close()
    return render_template(
        'assign.html',
        asset=asset,
        asset_id=asset_id,
        departments=departments,
        current_dept_id=current_dept_id,
        locations=locations,
        sublocations=sublocations
    )


# ---------- RETURN ASSET -----------------------------------------------------------------------------------------------------


@app.route('/return/<int:assignment_id>')
def return_asset(assignment_id):
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT AssetID, EmployeeName, EmployeeID, AssignedDepartment FROM AssetAssignments WHERE AssignmentID=?", (assignment_id,))
    assignment = cursor.fetchone()

    cursor.execute("UPDATE AssetAssignments SET Returned=1, ReturnedDate=? WHERE AssignmentID=?",
                   (datetime.now(), assignment_id))
    cursor.execute("""
        INSERT INTO AssetHistory (AssetID, EmployeeName, EmployeeID, Department, Action)
        VALUES (?, ?, ?, ?, 'Returned')
    """, (assignment[0], assignment[1], assignment[2], assignment[3]))
    conn.commit()
    conn.close()
    flash("Asset returned successfully")
    return redirect(url_for('assets'))

# ---------- REPORT ---------------------------------------------------------------------------------------------------------


@app.route('/report', methods=['GET'])
def report():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Get search parameters
    sl_no = request.args.get('sl_no', '').strip()
    employee_id = request.args.get('employee_id', '').strip()
    from_dept = request.args.get('department', '').strip()
    to_dept = request.args.get('assignable_department', '').strip()

    # Fetch dropdowns
    cursor.execute(
        "SELECT DepartmentID, DepartmentName FROM Departments ORDER BY DepartmentName")
    departments = cursor.fetchall()

    cursor.execute(
        "SELECT AssignDeptID, DepartmentName FROM AssignableDepartments ORDER BY DepartmentName")
    assignable_departments = cursor.fetchall()

    # Base query
    query = """
        SELECT 
            a.AssetID, 
            a.SerialNumber, 
            a.AssetName,
            ah.EmployeeName, 
            ah.EmployeeID,
            d.DepartmentName AS FromDeptName,
            COALESCE(ad.DepartmentName, ah.Department) AS ToDeptName,
            ah.Action, 
            ah.ActionDate
        FROM AssetHistory ah
        LEFT JOIN Assets a ON ah.AssetID = a.AssetID
        LEFT JOIN Departments d ON a.DepartmentID = d.DepartmentID
        LEFT JOIN AssignableDepartments ad ON ah.AssignableDeptID = ad.AssignDeptID
        WHERE 1=1
    """
    params = []

    # DEPARTMENT ACCESS CONTROL: Restrict non-admin users to their department only
    user_role = session.get('role')
    user_dept_access = session.get('dept_access')

    if user_role != 'Admin':
        # For non-admin users, restrict to their department only
        cursor.execute(
            "SELECT DepartmentID FROM Departments WHERE DepartmentName = ?", (user_dept_access,))
        dept_result = cursor.fetchone()

        if dept_result:
            user_dept_id = dept_result[0]
            query += " AND a.DepartmentID = ?"
            params.append(user_dept_id)

            # Also restrict the FROM department dropdown to only their department
            departments = [
                dept for dept in departments if dept[0] == user_dept_id]

            # Show info message about department restriction
            flash(
                f"Showing reports for your department: {user_dept_access}", "info")

    # Apply filters - FIXED TO DEPARTMENT FILTER
    if sl_no:
        query += " AND a.SerialNumber LIKE ?"
        params.append(f"%{sl_no}%")

    if employee_id:
        query += " AND ah.EmployeeID LIKE ?"
        params.append(f"%{employee_id}%")

    if from_dept:
        # Filter by FROM department (current asset department)
        query += " AND d.DepartmentID = ?"
        params.append(int(from_dept))

    if to_dept:
        # FIXED: Filter by TO department - check both AssignableDeptID AND Department name
        query += " AND (ah.AssignableDeptID = ? OR ah.Department IN (SELECT DepartmentName FROM AssignableDepartments WHERE AssignDeptID = ?))"
        params.append(int(to_dept))
        params.append(int(to_dept))

    query += " ORDER BY a.AssetID, ah.ActionDate"

    print(f"DEBUG - Query: {query}")
    print(f"DEBUG - Params: {params}")
    print(f"DEBUG - User Role: {user_role}, Department: {user_dept_access}")

    cursor.execute(query, params)
    rows = cursor.fetchall()

    print(f"DEBUG - Found {len(rows)} rows")

    # Prepare asset_report
    asset_report = []
    for r in rows:
        asset_report.append({
            'AssetID': r[0],
            'SerialNo': r[1],
            'AssetName': r[2],
            'EmployeeName': r[3] or '-',
            'EmployeeID': r[4] or '-',
            'DepartmentName': r[5] or '-',
            'AssignableDeptName': r[6] or '-',
            'Status': r[7] or 'Not Assigned',
            'ActionDate': r[8] or '-'
        })

    conn.close()

    return render_template(
        'report.html',
        asset_report=asset_report,
        asset_tracker=asset_report,
        departments=departments,
        assignable_departments=assignable_departments,
        search_params={
            'sl_no': sl_no,
            'employee_id': employee_id,
            'department': from_dept,
            'assignable_department': to_dept
        }
    )
# ---------- Asset Tracker Route --------------------------------------------------------------------------------------------


# ---------- Download Report Route -----------------------------------------------------------------------------------------
@app.route('/download_report')
def download_report():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Get search parameters
    sl_no = request.args.get('sl_no', '').strip()
    employee_id = request.args.get('employee_id', '').strip()
    from_dept = request.args.get('department', '').strip()
    to_dept = request.args.get('assignable_department', '').strip()
    report_type = request.args.get('report_type', 'asset_report')

    # Get selected columns
    columns_param = request.args.get('columns', '')
    if columns_param:
        selected_columns = columns_param.split(',')
    else:
        # Default columns with Invoice Number and Custodian
        selected_columns = [
            'serial_number',
            'employee_name',
            'employee_id',
            'to_department',
            'location',
            'sublocation',
            'status',
            'asset_code',
            'invoice_number',
            'custodian'  # Added custodian to default columns
        ]

    # SQL Query with InvoiceNumber and Custodian included
    query = """
SELECT 
    a.AssetID,
    a.SerialNumber,
    a.AssetName,
    a.AssetCode,
    a.InvoiceNumber,
    at.AssetTypeName,
    ah.EmployeeName,
    ah.EmployeeID,
    d.DepartmentName AS FromDeptName,
    COALESCE(ad.DepartmentName, ah.Department) AS ToDeptName,
    l.LocationName,
    s.SublocationName,
    ah.Action AS Status,
    ah.ActionDate,
    aa.AssignedDate,
    aa.ReturnedDate,
    m.MakeName,
    mo.ModelName,
    a.Cost,
    a.WarrantyExpire,
    a.Custodian  -- Custodian field
FROM AssetHistory ah
LEFT JOIN Assets a ON ah.AssetID = a.AssetID
LEFT JOIN AssetTypes at ON a.AssetType = at.AssetTypeID
LEFT JOIN Departments d ON a.DepartmentID = d.DepartmentID
LEFT JOIN AssignableDepartments ad ON ah.AssignableDeptID = ad.AssignDeptID
LEFT JOIN AssetAssignments aa ON ah.AssetID = aa.AssetID
LEFT JOIN Locations l ON aa.LocationID = l.LocationID
LEFT JOIN Sublocations s ON aa.SublocationID = s.SublocationID
LEFT JOIN Makes m ON a.MakeID = m.MakeID
LEFT JOIN Models mo ON a.ModelID = mo.ModelID
WHERE 1=1
    """

    params = []

    # Department Access Control
    user_role = session.get('role')
    user_dept_access = session.get('dept_access')

    if user_role != 'Admin':
        cursor.execute(
            "SELECT DepartmentID FROM Departments WHERE DepartmentName = ?", (user_dept_access,))
        dept_result = cursor.fetchone()
        if dept_result:
            user_dept_id = dept_result[0]
            query += " AND a.DepartmentID = ?"
            params.append(user_dept_id)

    # Apply filters
    if sl_no:
        query += " AND a.SerialNumber LIKE ?"
        params.append(f"%{sl_no}%")

    if employee_id:
        query += " AND ah.EmployeeID LIKE ?"
        params.append(f"%{employee_id}%")

    if from_dept:
        query += " AND d.DepartmentID = ?"
        params.append(int(from_dept))

    if to_dept:
        query += " AND (ah.AssignableDeptID = ? OR ah.Department IN (SELECT DepartmentName FROM AssignableDepartments WHERE AssignDeptID = ?))"
        params.append(int(to_dept))
        params.append(int(to_dept))

    query += " ORDER BY a.AssetID, ah.ActionDate"

    cursor.execute(query, params)
    rows = cursor.fetchall()

    # Column mapping including Invoice Number and Custodian
    column_mapping = {
        'asset_id': ('Asset ID', 0),
        'serial_number': ('Serial Number', 1),
        'asset_name': ('Asset Name', 2),
        'asset_code': ('Asset Code', 3),
        'invoice_number': ('Invoice Number', 4),
        'asset_type': ('Asset Type', 5),
        'employee_name': ('Employee Name', 6),
        'employee_id': ('Employee ID', 7),
        'from_department': ('FROM Department', 8),
        'to_department': ('TO Department', 9),
        'location': ('Location', 10),
        'sublocation': ('Sublocation', 11),
        'status': ('Status', 12),
        'action_date': ('Action Date', 13),
        'assigned_date': ('Assigned Date', 14),
        'returned_date': ('Returned Date', 15),
        'make': ('Make', 16),
        'model': ('Model', 17),
        'cost': ('Cost', 18),
        'warranty': ('Warranty Expiry', 19),
        'custodian': ('Custodian', 20)  # Added custodian mapping
    }

    # Prepare headers and indices
    headers = []
    column_indices = []
    for col_key in selected_columns:
        if col_key in column_mapping:
            header_name, col_index = column_mapping[col_key]
            headers.append(header_name)
            column_indices.append(col_index)

    # Prepare data
    data = [headers]
    for row in rows:
        row_data = []
        for col_index in column_indices:
            value = row[col_index]
            if value is None:
                row_data.append('-')
            elif isinstance(value, datetime):
                row_data.append(value.strftime('%Y-%m-%d %H:%M:%S'))
            else:
                row_data.append(str(value))
        data.append(row_data)

    # Create DataFrame
    df = pd.DataFrame(data[1:], columns=data[0])

    # Create Excel in memory
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        sheet_name = 'Asset Report'
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]

        # Auto-adjust columns
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width

    output.seek(0)

    # Filename with timestamp
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if user_role != 'Admin':
        filename = f"Asset_Report_{user_dept_access}_{timestamp}.xlsx"
    else:
        filename = f"Asset_Report_All_{timestamp}.xlsx"

    conn.close()

    return send_file(
        output,
        download_name=filename,
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

# ---------- ADMIN PAGE ------------------------------------------------------------------------------------------------------


@app.route('/admin')
def admin():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Load all users
    cursor.execute(
        "SELECT UserID, UserName, Role, DepartmentAccess FROM Users")
    users = cursor.fetchall()

    # Initialize empty lists
    departments = []
    assignable_departments = []
    makes = []
    models = []
    asset_types = []
    locations = []
    sublocations = []
    # For assignable departments

    user_role = session.get('role')

    # Admin: load everything
    cursor.execute(
        "SELECT DepartmentID, DepartmentName, Custodian FROM Departments")
    departments = cursor.fetchall()

    cursor.execute(
        "SELECT AssignDeptID, DepartmentName FROM AssignableDepartments")
    assignable_departments = cursor.fetchall()

    cursor.execute("SELECT MakeID, MakeName FROM Makes")
    makes = cursor.fetchall()

    cursor.execute("SELECT ModelID, ModelName, MakeID FROM Models")
    models = cursor.fetchall()

    cursor.execute("SELECT AssetTypeID, AssetTypeName FROM AssetTypes")
    asset_types = cursor.fetchall()

    cursor.execute("SELECT LocationID, LocationName FROM Locations")
    locations = cursor.fetchall()

    cursor.execute("""
        SELECT s.SublocationID, s.SublocationName, l.LocationName
        FROM Sublocations s
        JOIN Locations l ON s.LocationID = l.LocationID
    """)
    sublocations = cursor.fetchall()

    conn.close()

    return render_template(
        'admin.html',
        users=users,
        departments=departments,
        assignable_departments=assignable_departments,

        makes=makes,
        models=models,
        asset_types=asset_types,
        locations=locations,
        sublocations=sublocations,
        role=user_role
    )
# ---------- ADD DEPARTMENT -------------------------------------------------------------------------------------------------


@app.route('/add_department', methods=['POST'])
def add_department():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    dept_name = request.form['dept_name']
    custodian = request.form.get('custodian')  # if you have a custodian field

    conn = get_conn()
    cursor = conn.cursor()

    # Include CreatedBy column
    cursor.execute(
        "INSERT INTO Departments (DepartmentName, Custodian, CreatedBy) VALUES (?, ?, ?)",
        (dept_name, custodian, session['user_id'])
    )
    conn.commit()
    conn.close()

    flash("Department added successfully")
    return redirect(url_for('admin'))


# ---------- ADD MAKE --------------------------------------------------------------------------------------------------------
@app.route('/add_make', methods=['POST'])
def add_make():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    make_name = request.form['make_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO Makes (MakeName, CreatedBy) VALUES (?, ?)",
        (make_name, session['user_id'])
    )
    conn.commit()
    conn.close()
    flash("Make added successfully")
    return redirect(url_for('admin'))


# ----------------------------------- ADD MODEL -----------------------------------------------------------------------------
@app.route('/add_model', methods=['POST'])
def add_model():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    model_name = request.form['model_name']
    make_id = request.form['make_id']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO Models (ModelName, MakeID, CreatedBy) VALUES (?, ?, ?)",
        (model_name, make_id, session['user_id'])
    )
    conn.commit()
    conn.close()
    flash("Model added successfully")
    return redirect(url_for('admin'))


# ---------- ADD USER ------------------------------------------------------------------------------------------------------------
@app.route('/add_user', methods=['POST'])
def add_user():
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    user_name = request.form['user_name']
    user_email = request.form['user_email']
    password = request.form['password']
    role = request.form['role']
    dept_access_id = request.form.get('department_access')  # Get department ID

    dept_access = None

    # If department is selected, get the department name
    if dept_access_id:
        conn = get_conn()
        cursor = conn.cursor()
        cursor.execute(
            "SELECT DepartmentName FROM Departments WHERE DepartmentID=?", (dept_access_id,))
        dept_row = cursor.fetchone()
        conn.close()

        if dept_row:
            dept_access = dept_row[0]  # Get the department name
        else:
            flash("Selected department does not exist")
            return redirect(url_for('admin'))

    # Insert user
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO Users (UserName, UserEmail, Password, Role, DepartmentAccess)
        VALUES (?, ?, ?, ?, ?)
    """, (user_name, user_email, password, role, dept_access))
    conn.commit()
    conn.close()

    flash("User added successfully")
    return redirect(url_for('admin'))

# ---------------------Add Assignable Department------------------------------------------------------------------------------


@app.route('/add_assignable_department', methods=['POST'])
def add_assignable_department():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    dept_name = request.form['assign_dept_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO AssignableDepartments (DepartmentName, CreatedBy) VALUES (?, ?)",
        (dept_name, session['user_id'])
    )
    conn.commit()
    conn.close()
    flash("Assignable Department added successfully")
    return redirect(url_for('admin'))


# ------------------ EDIT & DELETE ROUTES FOR ADMIN ENTITIES -----------------------------------------------------------------

# ---------- Departments ----------------------------------------------------------------------------------------------------
@app.route('/delete_department/<int:dept_id>', methods=['GET'])
def delete_department(dept_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Check if any asset is assigned to this department
    cursor.execute(
        "SELECT COUNT(*) FROM Assets WHERE DepartmentID=?", (dept_id,))
    count = cursor.fetchone()[0]

    if count > 0:
        flash(
            f"⚠ Cannot delete this Department. There are {count} asset(s) assigned to it.", "warning")
        conn.close()
        return redirect(url_for('admin'))

    cursor.execute("DELETE FROM Departments WHERE DepartmentID=?", (dept_id,))
    conn.commit()
    conn.close()
    flash("Department deleted successfully", "success")
    return redirect(url_for('admin'))

# ------------------------- Edit Department ----------------------------------------------------------------------------------


@app.route('/edit_department/<int:dept_id>', methods=['POST'])
def edit_department(dept_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    dept_name = request.form['dept_name']
    # Get custodian value from form
    custodian = request.form.get('custodian', '')

    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "UPDATE Departments SET DepartmentName=?, Custodian=? WHERE DepartmentID=?",
        (dept_name, custodian, dept_id)
    )
    conn.commit()
    conn.close()

    flash("Department updated successfully")
    return redirect(url_for('admin'))


# ---------- Assignable Departments ---------------------------------------------------------------------------------------
@app.route('/delete_assignable_department/<int:assign_dept_id>', methods=['GET'])
def delete_assignable_department(assign_dept_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Check if any asset is assigned to this assignable department
    cursor.execute(
        "SELECT COUNT(*) FROM Assets WHERE DepartmentID=?", (assign_dept_id,))
    count = cursor.fetchone()[0]

    if count > 0:
        flash(
            f"⚠ Cannot delete this Assignable Department. There are {count} asset(s) assigned to it.", "warning")
        conn.close()
        return redirect(url_for('admin'))

    cursor.execute(
        "DELETE FROM AssignableDepartments WHERE AssignDeptID=?", (assign_dept_id,))
    conn.commit()
    conn.close()
    flash("✅ Assignable Department deleted successfully", "success")
    return redirect(url_for('admin'))
# -------------------------------Edit Assignable Department-----------------------------------------------------------------


@app.route('/edit_assignable_department/<int:assign_dept_id>', methods=['POST'])
def edit_assignable_department(assign_dept_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))
    dept_name = request.form['assign_dept_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("UPDATE AssignableDepartments SET DepartmentName=? WHERE AssignDeptID=?",
                   (dept_name, assign_dept_id))
    conn.commit()
    conn.close()
    flash("Assignable Department updated successfully")
    return redirect(url_for('admin'))

# ----------  Delete Makes --------------------------------------------------------------------------------------------------


@app.route('/delete_make/<int:make_id>', methods=['GET'])
def delete_make(make_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Check if any asset uses this make
    cursor.execute("SELECT COUNT(*) FROM Assets WHERE MakeID=?", (make_id,))
    count = cursor.fetchone()[0]

    if count > 0:
        flash(
            f"⚠ Cannot delete this Make. There are {count} asset(s) assigned to it.", "warning")
        conn.close()
        return redirect(url_for('admin'))

    cursor.execute("DELETE FROM Makes WHERE MakeID=?", (make_id,))
    conn.commit()
    conn.close()
    flash("✅ Make deleted successfully", "success")
    return redirect(url_for('admin'))

# -----------Edit Make---------------------------------------------------------------------------------------------------


@app.route('/edit_make/<int:make_id>', methods=['POST'])
def edit_make(make_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))
    make_name = request.form['make_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("UPDATE Makes SET MakeName=? WHERE MakeID=?",
                   (make_name, make_id))
    conn.commit()
    conn.close()
    flash("Make updated successfully")
    return redirect(url_for('admin'))

# ---------- Delete Models ------------------------------------------------------------------------------------------------


@app.route('/delete_model/<int:model_id>', methods=['GET'])
def delete_model(model_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Check if any asset uses this model
    cursor.execute("SELECT COUNT(*) FROM Assets WHERE ModelID=?", (model_id,))
    count = cursor.fetchone()[0]

    if count > 0:
        flash(
            f"⚠ Cannot delete this Model. There are {count} asset(s) assigned to it.", "warning")
        conn.close()
        return redirect(url_for('admin'))

    cursor.execute("DELETE FROM Models WHERE ModelID=?", (model_id,))
    conn.commit()
    conn.close()
    flash("✅ Model deleted successfully", "success")
    return redirect(url_for('admin'))

# ------------Edit Models--------------------------------------------------------------------------------------------------


@app.route('/edit_model/<int:model_id>', methods=['POST'])
def edit_model(model_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))
    model_name = request.form['model_name']
    make_id = request.form['make_id']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("UPDATE Models SET ModelName=?, MakeID=? WHERE ModelID=?",
                   (model_name, make_id, model_id))
    conn.commit()
    conn.close()
    flash("Model updated successfully")
    return redirect(url_for('admin'))

# ------------ Delete Users ------------------------------------------------------------------------------------------------


@app.route('/delete_user/<int:user_id>', methods=['GET'])
def delete_user(user_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM Users WHERE UserID=?", (user_id,))
    conn.commit()
    conn.close()
    flash("User deleted successfully")
    return redirect(url_for('admin'))
# ------------------------------- Edit User ----------------------------------------------------------------------------------


@app.route('/edit_user/<int:user_id>', methods=['POST'])
def edit_user(user_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    user_name = request.form['user_name']
    user_email = request.form['user_email']
    password = request.form['password']
    role = request.form['role']
    dept_access_id = request.form.get('department_access')  # Get department ID

    dept_access = None

    # If department is selected, get the department name
    if dept_access_id:
        conn = get_conn()
        cursor = conn.cursor()
        cursor.execute(
            "SELECT DepartmentName FROM Departments WHERE DepartmentID=?", (dept_access_id,))
        dept_row = cursor.fetchone()
        conn.close()

        if dept_row:
            dept_access = dept_row[0]  # Get the department name

    # Update user
    conn = get_conn()
    cursor = conn.cursor()

    # Only update password if it's provided (not empty)
    if password.strip():
        cursor.execute("""
            UPDATE Users 
            SET UserName=?, UserEmail=?, Password=?, Role=?, DepartmentAccess=? 
            WHERE UserID=?
        """, (user_name, user_email, password, role, dept_access, user_id))
    else:
        cursor.execute("""
            UPDATE Users 
            SET UserName=?, UserEmail=?, Role=?, DepartmentAccess=? 
            WHERE UserID=?
        """, (user_name, user_email, role, dept_access, user_id))

    conn.commit()
    conn.close()

    flash("User updated successfully")
    return redirect(url_for('admin'))


# ===================== ASSET TYPE ROUTES ================================================================================
# ---------------------Add Asset Type---------------------------------------------------------------------------------------
@app.route('/add_asset_type', methods=['POST'])
def add_asset_type():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    name = request.form['asset_type_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO AssetTypes (AssetTypeName, CreatedBy) VALUES (?, ?)",
        (name, session['user_id'])
    )
    conn.commit()
    conn.close()
    flash(f"Asset Type '{name}' added successfully.")
    return redirect(url_for('admin'))

# -----------------------Edit Asset Type--------------------------------------------------------------------------------------


@app.route('/edit_asset_type/<int:asset_type_id>', methods=['POST'])
def edit_asset_type(asset_type_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    name = request.form['asset_type_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "UPDATE AssetTypes SET AssetTypeName=? WHERE AssetTypeID=?", (name, asset_type_id))
    conn.commit()
    conn.close()

    flash(f"Asset Type updated successfully.")
    return redirect(url_for('admin'))

# ------------------Delete Asset Type------------------------------------------------------------------------------------------


@app.route('/delete_asset_type/<int:asset_type_id>', methods=['GET'])
def delete_asset_type(asset_type_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM AssetTypes WHERE AssetTypeID=?",
                   (asset_type_id,))
    conn.commit()
    conn.close()
    flash(f"Asset Type deleted successfully.")
    return redirect(url_for('admin'))

# ================== LOCATION ROUTES =========================================================================================

# ================= Add Location  ============================================================================================+


@app.route('/add_location', methods=['POST'])
def add_location():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    loc_name = request.form['location_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO Locations (LocationName, CreatedBy) VALUES (?, ?)",
        (loc_name, session['user_id'])
    )
    conn.commit()
    conn.close()
    flash(f"Location '{loc_name}' added successfully.")
    return redirect(url_for('admin'))

# ----------------Edit Location-----------------------------------------------------------------------------------------------


@app.route('/edit_location/<int:location_id>', methods=['POST'])
def edit_location(location_id):
    loc_name = request.form['location_name']
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "UPDATE Locations SET LocationName=? WHERE LocationID=?", (loc_name, location_id))
    conn.commit()
    conn.close()
    flash(f"Location updated to '{loc_name}'.")
    return redirect(url_for('admin'))

# --------------Delete Location------------------------------------------------------------------------------------------------


@app.route('/delete_location/<int:location_id>', methods=['GET'])
def delete_location(location_id):
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM Locations WHERE LocationID=?", (location_id,))
    conn.commit()
    conn.close()
    flash("Location deleted successfully.")
    return redirect(url_for('admin'))

# --------------------Delete sublocation--------------------------------------------------------------------------------------


@app.route('/delete_sublocation/<int:sublocation_id>', methods=['GET'])
def delete_sublocation(sublocation_id):
    if 'user_id' not in session or session['role'] != 'Admin':
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    cursor.execute(
        "SELECT COUNT(*) FROM Assets WHERE SubLocationID=?", (sublocation_id,))
    count = cursor.fetchone()[0]

    if count > 0:
        flash(
            f"⚠ Cannot delete this SubLocation. There are {count} asset(s) assigned to it.", "warning")
        conn.close()
        return redirect(url_for('admin'))

    cursor.execute(
        "DELETE FROM SubLocations WHERE SubLocationID=?", (sublocation_id,))
    conn.commit()
    conn.close()
    flash("✅ SubLocation deleted successfully", "success")
    return redirect(url_for('admin'))


# ================= Sublocation Routes ===================================================================================

# ---------------Add sublocation--------------------------------------------------------------------------------------------
@app.route('/add_sublocation', methods=['POST'])
def add_sublocation():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    sub_name = request.form['sublocation_name']
    location_id = int(request.form['location_id'])

    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO Sublocations (SublocationName, LocationID, CreatedBy) VALUES (?, ?, ?)",
        (sub_name, location_id, session['user_id'])
    )
    conn.commit()
    conn.close()
    flash(f"Sublocation '{sub_name}' added successfully.")
    return redirect(url_for('admin'))

# ----------------------Edit Sublocation--------------------------------------------------------------------------------------


@app.route('/edit_sublocation/<int:sublocation_id>', methods=['POST'])
def edit_sublocation(sublocation_id):
    sub_name = request.form['sublocation_name']
    location_id = int(request.form['location_id'])

    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute("UPDATE Sublocations SET SublocationName=?, LocationID=? WHERE SublocationID=?",
                   (sub_name, location_id, sublocation_id))
    conn.commit()
    conn.close()
    flash(f"Sublocation updated to '{sub_name}'.")
    return redirect(url_for('admin'))


# ------------------------Debug Assignments-----------------------------------------------------------------------------------
@app.route('/debug_assignments')
def debug_assignments():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    conn = get_conn()
    cursor = conn.cursor()

    # Check latest assignments with AssignableDeptID
    cursor.execute("""
        SELECT TOP 10 
            aa.AssignmentID,
            aa.AssetID,
            a.AssetName,
            aa.EmployeeName,
            aa.AssignedDepartment,
            aa.AssignableDeptID,
            ad.DepartmentName as ActualDeptName,
            aa.AssignedDate
        FROM AssetAssignments aa
        LEFT JOIN Assets a ON aa.AssetID = a.AssetID
        LEFT JOIN AssignableDepartments ad ON aa.AssignableDeptID = ad.AssignDeptID
        ORDER BY aa.AssignedDate DESC
    """)

    assignments = cursor.fetchall()

    conn.close()

    result = "<h3>Recent Assignments (with AssignableDeptID):</h3>"
    for assignment in assignments:
        result += f"""
        <p>Asset: {assignment[2]} (ID: {assignment[1]}), 
           Employee: {assignment[3]}, 
           Stored Dept: {assignment[4]}, 
           Stored DeptID: {assignment[5]}, 
           Actual Dept Name: {assignment[6]}, 
           Date: {assignment[7]}</p>
        """

    return result
# --------------------Download Template----------------------------------------------------------------------------------------


@app.route('/download_template')
def download_template():
    # Create Excel workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Asset Template"

    # Define headers
    headers = ["asset_name", "department", "asset_type", "serial_number",
               "make", "model", "invoice_number", "invoice_date", "cost", "warranty",
               "description", "custodian"]
    ws.append(headers)

    # Add dropdown for "department"
    dv = DataValidation(
        type="list",
        formula1='"IT,Biomedical,Non medical"',
        allow_blank=True,
        showDropDown=False  # ensures dropdown arrow appears
    )
    ws.add_data_validation(dv)
    # Apply to entire column B (from row 2 to Excel’s max rows)
    dv.add("B2:B1048576")

    # Save workbook to BytesIO
    file_stream = io.BytesIO()
    wb.save(file_stream)
    file_stream.seek(0)

    response = make_response(file_stream.read())
    response.headers["Content-Disposition"] = "attachment; filename=asset_upload_template.xlsx"
    response.headers["Content-type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return response


# -------------------- Edit Asset ---------------------------------------------------------------------------------------------

@app.route('/edit_asset/<int:asset_id>', methods=['POST'])
def edit_asset(asset_id):
    if 'user_id' not in session:
        return jsonify({'error': 'Unauthorized'}), 401

    conn = get_conn()
    cursor = conn.cursor()

    # Update asset
    invoice_date = parse_date(request.form.get('invoice_date'))
    warranty_date = parse_date(request.form.get('warranty'))

    cursor.execute("""
        UPDATE Assets 
        SET AssetType = ?, AssetName = ?, SerialNumber = ?, MakeID = ?, ModelID = ?,
            DepartmentID = ?, InvoiceDate = ?, Cost = ?, WarrantyExpire = ?, 
            Description = ?, Custodian = ?
        WHERE AssetID = ?
    """, (
        request.form.get('asset_type'),
        request.form.get('asset_name'),
        request.form.get('serial_number'),
        request.form.get('make') if request.form.get('make') else None,
        request.form.get('model') if request.form.get('model') else None,
        request.form.get('department'),
        invoice_date,
        request.form.get('cost') if request.form.get('cost') else 0,
        warranty_date,
        request.form.get('description'),
        request.form.get('custodian'),
        asset_id
    ))

    conn.commit()
    conn.close()

    return jsonify({'success': True})

# --------------Get Asset Data-----------------------------------------------------------------------------------------------


@app.route('/get_locations')
def get_locations():
    """Fetches all locations."""
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT LocationID, LocationName FROM Locations ORDER BY LocationName")
    rows = cursor.fetchall()
    conn.close()
    locations_list = [{'id': r[0], 'name': r[1]} for r in rows]
    return jsonify(locations_list)


@app.route('/get_sublocations/<int:location_id>')
def get_sublocations(location_id):
    """Fetches sublocations for a given location."""
    conn = get_conn()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT SublocationID, SublocationName FROM Sublocations WHERE LocationID = ? ORDER BY SublocationName", (location_id,))
    rows = cursor.fetchall()
    conn.close()
    sublocations_list = [{'id': r[0], 'name': r[1]} for r in rows]
    return jsonify(sublocations_list)


@app.route('/get_asset_data/<int:asset_id>')
def get_asset_data(asset_id):
    if 'user_id' not in session:
        return jsonify({'error': 'Unauthorized'}), 401

    conn = get_conn()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT AssetID, AssetType, AssetName, SerialNumber, MakeID, ModelID,
               DepartmentID, InvoiceDate, Cost, WarrantyExpire, Description, Custodian
        FROM Assets 
        WHERE AssetID = ?
    """, (asset_id,))

    asset = cursor.fetchone()
    conn.close()

    if asset:
        return jsonify({
            'asset_id': asset[0],
            'asset_type': asset[1],
            'asset_name': asset[2],
            'serial_number': asset[3],
            'make_id': asset[4],
            'model_id': asset[5],
            'department_id': asset[6],
            'invoice_date': asset[7],
            'cost': float(asset[8]) if asset[8] else None,
            'warranty_expire': asset[9],
            'description': asset[10],
            'custodian': asset[11]
        })
    else:
        return jsonify({'error': 'Asset not found'}), 404


logging.basicConfig(filename=os.path.join(os.path.dirname(__file__), 'flask_debug.log'),
                    level=logging.DEBUG)


@app.errorhandler(Exception)
def handle_exception(e):
    app.logger.exception("An error occurred")
    return "Internal Server Error – check flask_debug.log", 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000, debug=True)

from flask import Flask, render_template, request, redirect, url_for, session, flash
from database import get_db_connection, create_table
from werkzeug.security import generate_password_hash, check_password_hash
from datetime import datetime, timedelta
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from flask import send_file
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm

app = Flask(__name__)
app.secret_key = "smart-expense-tracker-secret-key"

create_table()





# Automatic Recurring Transaction Processing

import calendar


def add_recurring_interval(current_date, frequency):

    if frequency == "Daily":
        return current_date + timedelta(days=1)

    if frequency == "Weekly":
        return current_date + timedelta(weeks=1)

    if frequency == "Monthly":
        year = current_date.year
        month = current_date.month + 1

        if month > 12:
            month = 1
            year += 1

        day = min(
            current_date.day,
            calendar.monthrange(year, month)[1]
        )

        return current_date.replace(year=year, month=month, day=day)

    if frequency == "Yearly":
        try:
            return current_date.replace(year=current_date.year + 1)
        except ValueError:
            return current_date.replace(
                year=current_date.year + 1,
                day=28
            )

    raise ValueError("Invalid recurring frequency")


def process_due_recurring_transactions():

    today = datetime.now().date()

    conn = get_db_connection()

    try:
        conn.execute("BEGIN IMMEDIATE")

        recurring_items = conn.execute("""
            SELECT * FROM recurring_transactions
            WHERE is_active = 1
            AND next_due_date <= ?
            ORDER BY id
        """, (today.isoformat(),)).fetchall()

        created_count = 0

        for item in recurring_items:

            due_date = datetime.strptime(
                item["next_due_date"], "%Y-%m-%d"
            ).date()

            end_date = None

            if item["end_date"]:
                end_date = datetime.strptime(
                    item["end_date"], "%Y-%m-%d"
                ).date()

            while due_date <= today:

                if end_date and due_date > end_date:
                    break

                conn.execute("""
                    INSERT INTO transactions
                    (user_id, transaction_type, category,
                     amount, description, date)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (
                    item["user_id"],
                    item["transaction_type"],
                    item["category"],
                    item["amount"],
                    item["description"] or "Recurring Transaction",
                    due_date.isoformat()
                ))

                created_count += 1

                due_date = add_recurring_interval(
                    due_date,
                    item["frequency"]
                )

            if end_date and due_date > end_date:
                conn.execute("""
                    UPDATE recurring_transactions
                    SET is_active = 0,
                        next_due_date = ?
                    WHERE id = ?
                """, (due_date.isoformat(), item["id"]))
            else:
                conn.execute("""
                    UPDATE recurring_transactions
                    SET next_due_date = ?
                    WHERE id = ?
                """, (due_date.isoformat(), item["id"]))

        conn.commit()

        return created_count

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

@app.route("/download_monthly_report")
def download_monthly_report():
    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]
    process_due_recurring_transactions()
    current_month = datetime.now().strftime("%Y-%m")
    conn = get_db_connection()

    # Get financial overview
    income = conn.execute("""
        SELECT COALESCE(SUM(amount), 0) AS total
        FROM transactions
        WHERE user_id = ? AND transaction_type = 'Income'
    """, (user_id,)).fetchone()["total"]

    expenses = conn.execute("""
        SELECT COALESCE(SUM(amount), 0) AS total
        FROM transactions
        WHERE user_id = ? AND transaction_type = 'Expense'
    """, (user_id,)).fetchone()["total"]

    # Get current month's budget
    budget_row = conn.execute("""
        SELECT amount FROM budgets
        WHERE user_id = ? AND month_year = ?
    """, (user_id, current_month)).fetchone()

    budget = budget_row["amount"] if budget_row else 0

    monthly_expenses = conn.execute("""
        SELECT COALESCE(SUM(amount), 0) AS total
        FROM transactions
        WHERE user_id = ?
        AND transaction_type = 'Expense'
        AND strftime('%Y-%m', date) = ?
    """, (user_id, current_month)).fetchone()["total"]

    # Category-wise expenses
    categories = conn.execute("""
        SELECT category, SUM(amount) AS total
        FROM transactions
        WHERE user_id = ?
        AND transaction_type = 'Expense'
        AND strftime('%Y-%m', date) = ?
        GROUP BY category
        ORDER BY total DESC
    """, (user_id, current_month)).fetchall()

    # Current month's transactions
    transactions = conn.execute("""
        SELECT date, transaction_type, category, description, amount
        FROM transactions
        WHERE user_id = ?
        AND strftime('%Y-%m', date) = ?
        ORDER BY date DESC
    """, (user_id, current_month)).fetchall()

    conn.close()

    # Create PDF in memory
    buffer = BytesIO()
    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=15 * mm,
        leftMargin=15 * mm,
        topMargin=15 * mm,
        bottomMargin=15 * mm
    )

    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph("Smart Expense Tracker", styles["Title"]))
    elements.append(Paragraph(
        f"Monthly Financial Report - {datetime.now().strftime('%B %Y')}",
        styles["Heading2"]
    ))
    elements.append(Spacer(1, 15))

    # Financial overview
    elements.append(Paragraph("Financial Overview", styles["Heading2"]))
    overview_data = [
        ["Description", "Amount (INR)"],
        ["Total Income", f"Rs. {income:.2f}"],
        ["Total Expenses", f"Rs. {expenses:.2f}"],
        ["Available Balance", f"Rs. {income - expenses:.2f}"]
    ]

    overview_table = Table(overview_data, colWidths=[85 * mm, 65 * mm])
    overview_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2563eb")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 8),
    ]))
    elements.append(overview_table)
    elements.append(Spacer(1, 15))

    # Budget summary
    elements.append(Paragraph("Monthly Budget Summary", styles["Heading2"]))
    remaining = budget - monthly_expenses
    budget_used = (monthly_expenses / budget * 100) if budget > 0 else 0

    budget_data = [
        ["Description", "Amount / Percentage"],
        ["Monthly Budget", f"Rs. {budget:.2f}"],
        ["Current Month Expenses", f"Rs. {monthly_expenses:.2f}"],
        ["Remaining Budget", f"Rs. {remaining:.2f}"],
        ["Budget Used", f"{budget_used:.1f}%"]
    ]

    budget_table = Table(budget_data, colWidths=[85 * mm, 65 * mm])
    budget_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#16a34a")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 8),
    ]))
    elements.append(budget_table)
    elements.append(Spacer(1, 15))

    # Category summary
    elements.append(Paragraph("Category-wise Expense Summary", styles["Heading2"]))

    category_data = [["Category", "Amount (INR)"]]
    for item in categories:
        category_data.append([item["category"], f"Rs. {item['total']:.2f}"])

    if len(category_data) == 1:
        category_data.append(["No expenses", "Rs. 0.00"])

    category_table = Table(category_data, colWidths=[85 * mm, 65 * mm])
    category_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#9333ea")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 8),
    ]))
    elements.append(category_table)
    elements.append(Spacer(1, 15))

    # Transaction details
    elements.append(Paragraph("Transaction Details", styles["Heading2"]))

    transaction_data = [["Date", "Type", "Category", "Description", "Amount"]]

    for item in transactions:
        description = item["description"] or "-"
        transaction_data.append([
            item["date"],
            item["transaction_type"],
            item["category"],
            Paragraph(str(description)[:60], styles["Normal"]),
            f"Rs. {item['amount']:.2f}"
        ])

    if len(transaction_data) == 1:
        transaction_data.append(["-", "-", "-", "No transactions", "Rs. 0.00"])

    transaction_table = Table(
        transaction_data,
        colWidths=[25 * mm, 22 * mm, 30 * mm, 65 * mm, 28 * mm],
        repeatRows=1
    )
    transaction_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#334155")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("PADDING", (0, 0), (-1, -1), 5),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    elements.append(transaction_table)

    pdf.build(elements)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Monthly_Report_{current_month}.pdf",
        mimetype="application/pdf"
    )


@app.route("/export_transactions_excel")
def export_transactions_excel():
    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]
    conn = get_db_connection()

    transactions = conn.execute("""
        SELECT date, transaction_type, category, description, amount
        FROM transactions
        WHERE user_id = ?
        ORDER BY date DESC
    """, (user_id,)).fetchall()

    conn.close()

    # Create Excel workbook
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Transactions"

    # Add title
    sheet.merge_cells("A1:E1")
    sheet["A1"] = "Smart Expense Tracker - Transaction Report"
    sheet["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    sheet["A1"].fill = PatternFill(
        start_color="2563EB",
        end_color="2563EB",
        fill_type="solid"
    )
    sheet["A1"].alignment = Alignment(horizontal="center")

    # Add column headings
    headers = ["Date", "Type", "Category", "Description", "Amount (INR)"]
    sheet.append([])
    sheet.append(headers)

    for cell in sheet[3]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="16A34A",
            end_color="16A34A",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    # Add transaction records
    for item in transactions:
        sheet.append([
            item["date"],
            item["transaction_type"],
            item["category"],
            item["description"] or "-",
            item["amount"]
        ])

    # Format amount column
    for row in range(4, sheet.max_row + 1):
        sheet.cell(row=row, column=5).number_format = '"Rs. "#,##0.00'

    # Adjust column widths
    for column_cells in sheet.columns:
        max_length = max(
            len(str(cell.value or "")) for cell in column_cells
        )
        column_letter = get_column_letter(column_cells[0].column)
        sheet.column_dimensions[column_letter].width = min(max_length + 4, 40)

    sheet.freeze_panes = "A4"
    sheet.auto_filter.ref = f"A3:E{sheet.max_row}"

    # Save workbook in memory
    buffer = BytesIO()
    workbook.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="Smart_Expense_Transactions.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
@app.route("/")
def home():
    return redirect(url_for("login"))


# Registration
@app.route("/register", methods=["GET", "POST"])
def register():

    if request.method == "POST":

        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if not name or not email or not password:
            flash("Please fill all fields.")
            return redirect(url_for("register"))

        if len(password) < 8:
            flash("Password must contain at least 8 characters.")
            return redirect(url_for("register"))

        hashed_password = generate_password_hash(password)

        conn = get_db_connection()

        try:
            conn.execute(
                "INSERT INTO users (name, email, password) VALUES (?, ?, ?)",
                (name, email, hashed_password)
            )
            conn.commit()
            flash("Registration successful! Please login.")

        except Exception:
            flash("Email already exists or registration failed.")

        finally:
            conn.close()

        return redirect(url_for("login"))

    return render_template("register.html")


# Login
@app.route("/login", methods=["GET", "POST"])
def login():

    if request.method == "POST":

        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        conn = get_db_connection()

        user = conn.execute(
            "SELECT * FROM users WHERE email = ?",
            (email,)
        ).fetchone()

        conn.close()

        if user and check_password_hash(user["password"], password):
            session["user_id"] = user["id"]
            session["user_name"] = user["name"]
            return redirect(url_for("dashboard"))

        flash("Invalid email or password.")

    return render_template("login.html")


@app.route("/profile", methods=["GET", "POST"])
def profile():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]
    conn = get_db_connection()

    if request.method == "POST":

        action = request.form.get("action")

        if action == "update_profile":

            name = request.form.get("name", "").strip()
            email = request.form.get("email", "").strip().lower()

            if not name or not email or "@" not in email:
                flash("Please enter a valid name and email.")
            else:
                existing_user = conn.execute(
                    "SELECT id FROM users WHERE email = ? AND id != ?",
                    (email, user_id)
                ).fetchone()

                if existing_user:
                    flash("This email is already registered.")
                else:
                    conn.execute(
                        "UPDATE users SET name = ?, email = ? WHERE id = ?",
                        (name, email, user_id)
                    )
                    conn.commit()
                    session["user_name"] = name
                    flash("Profile updated successfully!")

        elif action == "change_password":

            old_password = request.form.get("old_password", "")
            new_password = request.form.get("new_password", "")
            confirm_password = request.form.get("confirm_password", "")

            user = conn.execute(
                "SELECT password FROM users WHERE id = ?",
                (user_id,)
            ).fetchone()

            if not user or not check_password_hash(user["password"], old_password):
                flash("Old password is incorrect.")
            elif len(new_password) < 8:
                flash("New password must contain at least 8 characters.")
            elif new_password != confirm_password:
                flash("New password and confirm password do not match.")
            else:
                hashed_password = generate_password_hash(new_password)

                conn.execute(
                    "UPDATE users SET password = ? WHERE id = ?",
                    (hashed_password, user_id)
                )
                conn.commit()
                flash("Password changed successfully!")

        conn.close()
        return redirect(url_for("profile"))

    user = conn.execute(
        "SELECT id, name, email FROM users WHERE id = ?",
        (user_id,)
    ).fetchone()

    conn.close()

    if not user:
        session.clear()
        return redirect(url_for("login"))

    return render_template("profile.html", user=user)


# Dashboard
@app.route("/dashboard")
def dashboard():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]
    current_month = datetime.now().strftime("%Y-%m")

    conn = get_db_connection()

    result = conn.execute("""
        SELECT
            COALESCE(SUM(CASE
                WHEN transaction_type = 'Income' THEN amount
                ELSE 0
            END), 0) AS total_income,

            COALESCE(SUM(CASE
                WHEN transaction_type = 'Expense' THEN amount
                ELSE 0
            END), 0) AS total_expenses

        FROM transactions
        WHERE user_id = ?
    """, (user_id,)).fetchone()

    monthly_data = conn.execute("""
        SELECT
            strftime('%m', date) AS month,
            SUM(amount) AS total
        FROM transactions
        WHERE user_id = ?
        AND transaction_type = 'Expense'
        AND strftime('%Y', date) = ?
        GROUP BY strftime('%m', date)
        ORDER BY month
    """, (user_id, str(datetime.now().year))).fetchall()

    monthly_expense_result = conn.execute("""
        SELECT COALESCE(SUM(amount), 0) AS total
        FROM transactions
        WHERE user_id = ?
        AND transaction_type = 'Expense'
        AND strftime('%Y-%m', date) = ?
    """, (user_id, current_month)).fetchone()

    category_data = conn.execute("""
        SELECT category, SUM(amount) AS total
        FROM transactions
        WHERE user_id = ?
        AND transaction_type = 'Expense'
        AND strftime('%Y-%m', date) = ?
        GROUP BY category
        ORDER BY total DESC
    """, (user_id, current_month)).fetchall()

    category_labels = [item["category"] for item in category_data]
    category_amounts = [item["total"] for item in category_data]

    budget_result = conn.execute("""
        SELECT amount
        FROM budgets
        WHERE user_id = ? AND month_year = ?
    """, (user_id, current_month)).fetchone()

    conn.close()

    total_income = result["total_income"]
    total_expenses = result["total_expenses"]
    balance = total_income - total_expenses

    current_month_expenses = monthly_expense_result["total"]

    monthly_budget = budget_result["amount"] if budget_result else 0

    remaining_budget = max(0, monthly_budget - current_month_expenses)

    budget_percentage = (
        (current_month_expenses / monthly_budget) * 100
        if monthly_budget > 0 else 0
    )

    if monthly_budget == 0:
        budget_alert = "Set your monthly budget to start tracking."
    elif budget_percentage >= 100:
        budget_alert = "You have exceeded your monthly budget!"
    elif budget_percentage >= 80:
        budget_alert = "Warning! You have used 80% or more of your budget."
    else:
        budget_alert = "You are within your monthly budget."

    months = [
        "Jan", "Feb", "Mar", "Apr",
        "May", "Jun", "Jul", "Aug",
        "Sep", "Oct", "Nov", "Dec"
    ]

    monthly_expenses = [0] * 12

    for item in monthly_data:
        month_index = int(item["month"]) - 1
        monthly_expenses[month_index] = item["total"]

    return render_template(
        "dashboard.html",
        name=session["user_name"],
        total_income=total_income,
        total_expenses=total_expenses,
        balance=balance,
        chart_income=total_income,
        chart_expenses=total_expenses,
        months=months,
        monthly_expenses=monthly_expenses,
        monthly_budget=monthly_budget,
        current_month_expenses=current_month_expenses,
        remaining_budget=remaining_budget,
        budget_percentage=round(budget_percentage, 2),
        budget_alert=budget_alert,
        category_labels=category_labels,
        category_amounts=category_amounts
    )


# Set Monthly Budget
@app.route("/set_budget", methods=["POST"])
def set_budget():

    if "user_id" not in session:
        return redirect(url_for("login"))

    amount = request.form.get("budget_amount", "")

    try:
        amount = float(amount)

        if amount <= 0:
            raise ValueError

    except (ValueError, TypeError):
        flash("Please enter a valid positive budget amount.")
        return redirect(url_for("dashboard"))

    current_month = datetime.now().strftime("%Y-%m")

    conn = get_db_connection()

    conn.execute("""
        INSERT INTO budgets (user_id, month_year, amount)
        VALUES (?, ?, ?)
        ON CONFLICT(user_id, month_year)
        DO UPDATE SET amount = excluded.amount
    """, (session["user_id"], current_month, amount))

    conn.commit()
    conn.close()

    flash("Monthly budget saved successfully!")

    return redirect(url_for("dashboard"))


# Add Income or Expense
@app.route("/add_transaction", methods=["GET", "POST"])
def add_transaction():

    if "user_id" not in session:
        return redirect(url_for("login"))

    if request.method == "POST":

        transaction_type = request.form.get("transaction_type")
        category = request.form.get("category", "").strip()
        amount = request.form.get("amount", "")
        description = request.form.get("description", "").strip()
        date = request.form.get("date", "")

        allowed_types = ["Income", "Expense"]

        allowed_categories = [
            "Salary", "Food", "Travel", "Shopping",
            "Education", "Bills", "Health", "Other"
        ]

        if transaction_type not in allowed_types:
            flash("Please select a valid transaction type.")
            return redirect(url_for("add_transaction"))

        if category not in allowed_categories:
            flash("Please select a valid category.")
            return redirect(url_for("add_transaction"))

        try:
            amount = float(amount)
            if amount <= 0:
                raise ValueError
        except (ValueError, TypeError):
            flash("Please enter a valid positive amount.")
            return redirect(url_for("add_transaction"))

        try:
            datetime.strptime(date, "%Y-%m-%d")
        except ValueError:
            flash("Please select a valid date.")
            return redirect(url_for("add_transaction"))

        conn = get_db_connection()

        conn.execute("""
            INSERT INTO transactions
            (user_id, transaction_type, category, amount, description, date)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            session["user_id"],
            transaction_type,
            category,
            amount,
            description,
            date
        ))

        conn.commit()
        conn.close()

        flash("Transaction added successfully!")

        return redirect(url_for("dashboard"))

    return render_template("add_transaction.html")


# Transaction History
@app.route("/transactions")
def transactions():

    if "user_id" not in session:
        return redirect(url_for("login"))

    search = request.args.get("search", "").strip()
    category = request.args.get("category", "").strip()
    transaction_type = request.args.get("transaction_type", "").strip()
    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()

    query = """
        SELECT *
        FROM transactions
        WHERE user_id = ?
    """
    params = [session["user_id"]]

    if search:
        query += " AND description LIKE ?"
        params.append(f"%{search}%")

    if category:
        query += " AND category = ?"
        params.append(category)

    if transaction_type in ("Income", "Expense"):
        query += " AND transaction_type = ?"
        params.append(transaction_type)

    if start_date:
        query += " AND date >= ?"
        params.append(start_date)

    if end_date:
        query += " AND date <= ?"
        params.append(end_date)

    query += " ORDER BY date DESC, id DESC"

    conn = get_db_connection()
    transaction_list = conn.execute(query, params).fetchall()
    conn.close()

    return render_template(
        "transactions.html",
        transactions=transaction_list,
        search=search,
        selected_category=category,
        selected_type=transaction_type,
        start_date=start_date,
        end_date=end_date
    )




# Edit Transaction
@app.route("/edit_transaction/<int:transaction_id>", methods=["GET", "POST"])
def edit_transaction(transaction_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]
    process_due_recurring_transactions()

    allowed_types = ["Income", "Expense"]
    allowed_categories = [
        "Salary", "Food", "Travel", "Shopping",
        "Education", "Bills", "Health", "Other"
    ]

    conn = get_db_connection()

    transaction = conn.execute("""
        SELECT * FROM transactions
        WHERE id = ? AND user_id = ?
    """, (transaction_id, user_id)).fetchone()

    if not transaction:
        conn.close()
        flash("Transaction not found.")
        return redirect(url_for("transactions"))

    if request.method == "POST":

        transaction_type = request.form.get("transaction_type", "")
        category = request.form.get("category", "").strip()
        amount_text = request.form.get("amount", "")
        description = request.form.get("description", "").strip()
        date = request.form.get("date", "")

        form_data = {
            "id": transaction_id,
            "transaction_type": transaction_type,
            "category": category,
            "amount": amount_text,
            "description": description,
            "date": date
        }

        error = None

        if transaction_type not in allowed_types:
            error = "Please select a valid transaction type."

        elif category not in allowed_categories:
            error = "Please select a valid category."

        else:
            try:
                amount = float(amount_text)
                if amount <= 0:
                    raise ValueError
            except (ValueError, TypeError):
                error = "Please enter a valid positive amount."

        if not error:
            try:
                datetime.strptime(date, "%Y-%m-%d")
            except ValueError:
                error = "Please select a valid date."

        if error:
            conn.close()
            flash(error)
            return render_template(
                "edit_transaction.html",
                transaction=form_data
            )

        conn.execute("""
            UPDATE transactions
            SET transaction_type = ?,
                category = ?,
                amount = ?,
                description = ?,
                date = ?
            WHERE id = ? AND user_id = ?
        """, (
            transaction_type,
            category,
            amount,
            description,
            date,
            transaction_id,
            user_id
        ))

        conn.commit()
        conn.close()

        flash("Transaction updated successfully!")
        return redirect(url_for("transactions"))

    conn.close()

    return render_template(
        "edit_transaction.html",
        transaction=transaction
    )


# Delete Transaction
@app.route("/delete_transaction/<int:transaction_id>", methods=["POST"])
def delete_transaction(transaction_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    conn = get_db_connection()

    conn.execute("""
        DELETE FROM transactions
        WHERE id = ? AND user_id = ?
    """, (transaction_id, session["user_id"]))

    conn.commit()
    conn.close()

    flash("Transaction deleted successfully!")

    return redirect(url_for("transactions"))


# Logout

# Recurring Transactions

@app.route("/recurring_transactions", methods=["GET", "POST"])
def recurring_transactions():

    if "user_id" not in session:
        return redirect(url_for("login"))

    user_id = session["user_id"]

    allowed_types = ["Income", "Expense"]
    allowed_categories = [
        "Salary", "Food", "Travel", "Shopping",
        "Education", "Bills", "Health", "Other"
    ]
    allowed_frequencies = ["Daily", "Weekly", "Monthly", "Yearly"]

    if request.method == "POST":

        transaction_type = request.form.get("transaction_type", "")
        category = request.form.get("category", "")
        amount_text = request.form.get("amount", "")
        description = request.form.get("description", "").strip()
        frequency = request.form.get("frequency", "")
        start_date = request.form.get("start_date", "")
        end_date = request.form.get("end_date", "").strip()

        error = None

        if transaction_type not in allowed_types:
            error = "Select a valid transaction type."

        elif category not in allowed_categories:
            error = "Select a valid category."

        elif frequency not in allowed_frequencies:
            error = "Select a valid frequency."

        else:
            try:
                amount = float(amount_text)
                if amount <= 0:
                    raise ValueError
            except (ValueError, TypeError):
                error = "Enter a valid positive amount."

        try:
            start = datetime.strptime(start_date, "%Y-%m-%d").date()
        except ValueError:
            error = "Select a valid start date."

        if end_date:
            try:
                end = datetime.strptime(end_date, "%Y-%m-%d").date()
                if end < start:
                    error = "End date cannot be before start date."
            except ValueError:
                error = "Select a valid end date."

        if error:
            flash(error)
            return redirect(url_for("recurring_transactions"))

        conn = get_db_connection()

        conn.execute("""
            INSERT INTO recurring_transactions
            (user_id, transaction_type, category, amount,
             description, frequency, start_date, next_due_date, end_date)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            user_id, transaction_type, category, amount,
            description, frequency, start_date, start_date,
            end_date if end_date else None
        ))

        conn.commit()
        conn.close()

        flash("Recurring transaction added successfully!")
        return redirect(url_for("recurring_transactions"))

    conn = get_db_connection()

    recurring_list = conn.execute("""
        SELECT * FROM recurring_transactions
        WHERE user_id = ?
        ORDER BY id DESC
    """, (user_id,)).fetchall()

    conn.close()

    return render_template(
        "recurring_transactions.html",
        recurring_list=recurring_list
    )


@app.route("/toggle_recurring/<int:recurring_id>", methods=["POST"])
def toggle_recurring(recurring_id):

    if "user_id" not in session:
        return redirect(url_for("login"))

    conn = get_db_connection()

    recurring = conn.execute("""
        SELECT is_active FROM recurring_transactions
        WHERE id = ? AND user_id = ?
    """, (recurring_id, session["user_id"])).fetchone()

    if recurring:
        new_status = 0 if recurring["is_active"] else 1

        conn.execute("""
            UPDATE recurring_transactions
            SET is_active = ?
            WHERE id = ? AND user_id = ?
        """, (new_status, recurring_id, session["user_id"]))

        conn.commit()
        flash("Recurring transaction status updated!")
    else:
        flash("Recurring transaction not found.")

    conn.close()

    return redirect(url_for("recurring_transactions"))

@app.route("/logout")
def logout():

    session.clear()

    flash("You have been logged out.")

    return redirect(url_for("login"))


if __name__ == "__main__":
    app.run(debug=True)












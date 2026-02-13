from flask import Flask, render_template, request, send_file, session, redirect, url_for
from functools import wraps
import pandas as pd
from datetime import date, datetime
import os

app = Flask(__name__)
app.secret_key = "your_secret_key_here"  # Required to use Flask sessions

# ---------- HARDCODED USERS ----------
USERS = {
    "Milan": "12345",
    "paul": "09876"
}

# ---------- ENSURE DIRECTORIES ----------
os.makedirs("hr", exist_ok=True)
os.makedirs("crm", exist_ok=True)

# ---------- FILE PATHS ----------
INVENTORY_FILE = "inventory.xlsx"
SALES_FILE = "sales.xlsx"
DSS_FILE = "dss_report.xlsx"
LOGIN_LOG_FILE = "login_log.xlsx"  # New file for login logs

EMP_FILE = "hr/employees.xlsx"
ATT_FILE = "hr/attendance.xlsx"
PAY_FILE = "hr/payroll.xlsx"
PERF_FILE = "hr/performance.xlsx"

CRM_FEEDBACK_FILE = "crm/feedback.xlsx"


# ---------- SAFE FILE INIT ----------
def init_excel(file, columns):
    if not os.path.exists(file):
        pd.DataFrame(columns=columns).to_excel(file, index=False)


init_excel(INVENTORY_FILE, ["Product ID", "Product Name", "Current Stock", "Reorder Level"])
init_excel(SALES_FILE, ["Product ID", "Quantity Sold", "Date"])
init_excel(LOGIN_LOG_FILE, ["Username", "Login Time"]) # Init login log
init_excel(EMP_FILE, ["Emp ID", "Name", "Salary"])
init_excel(ATT_FILE, ["Emp ID", "Date", "Status"])
init_excel(PERF_FILE, ["Emp ID", "Score"])
init_excel(CRM_FEEDBACK_FILE, ["Name", "Rating", "Review", "Date"])


# ---------- LOGIN REQUIRED DECORATOR ----------
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if "user" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated_function


# ================= AUTHENTICATION =================

@app.route("/login", methods=["GET", "POST"])
def login():
    error = None
    if request.method == "POST":
        username = request.form["username"]
        password = request.form["password"]

        # Check credentials
        if username in USERS and USERS[username] == password:
            session["user"] = username
            
            # Record the login in Excel
            log_df = pd.read_excel(LOGIN_LOG_FILE)
            login_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            log_df.loc[len(log_df)] = [username, login_time]
            log_df.to_excel(LOGIN_LOG_FILE, index=False)

            return redirect(url_for("index"))
        else:
            error = "Invalid username or password."

    return render_template("login.html", error=error)


@app.route("/logout")
def logout():
    session.pop("user", None)
    return redirect(url_for("login"))


# ================= ERP MODULE =================

@app.route("/")
@login_required  # Protects the index route
def index():
    inventory = pd.read_excel(INVENTORY_FILE)
    return render_template(
        "index.html",
        inventory=inventory.to_dict(orient="records"),
        current_user=session["user"]
    )


@app.route("/health")
def health():
    return "App is running on Render 🚀"


@app.route("/sale", methods=["POST"])
@login_required
def record_sale():
    pid = request.form["pid"]
    qty = int(request.form["qty"])

    sales = pd.read_excel(SALES_FILE)
    sales.loc[len(sales)] = [pid, qty, date.today()]
    sales.to_excel(SALES_FILE, index=False)

    inventory = pd.read_excel(INVENTORY_FILE)
    inventory.loc[inventory["Product ID"] == pid, "Current Stock"] -= qty
    inventory.to_excel(INVENTORY_FILE, index=False)

    return "Sale Recorded Successfully"


@app.route("/daily_report")
@login_required
def daily_report():
    sales = pd.read_excel(SALES_FILE)
    today_sales = sales[sales["Date"] == date.today()]
    report = today_sales.groupby("Product ID")["Quantity Sold"].sum()
    return report.to_frame().to_html()


@app.route("/low_stock")
@login_required
def low_stock():
    inventory = pd.read_excel(INVENTORY_FILE)
    low = inventory[inventory["Current Stock"] <= inventory["Reorder Level"]]
    return low.to_html(index=False)


@app.route("/most_demanded")
@login_required
def most_demanded():
    sales = pd.read_excel(SALES_FILE)
    total = sales.groupby("Product ID")["Quantity Sold"].sum()
    return f"<h2>Most Demanded Product: {total.idxmax()}</h2>"


@app.route("/movement")
@login_required
def movement():
    sales = pd.read_excel(SALES_FILE)
    avg = sales.groupby("Product ID")["Quantity Sold"].mean()

    fast = avg[avg >= 5]
    slow = avg[avg < 5]

    return f"""
    <h3>Fast Moving Products</h3>{fast.to_html()}
    <h3>Slow Moving Products</h3>{slow.to_html()}
    """


@app.route("/dss_export")
@login_required
def dss_export():
    inventory = pd.read_excel(INVENTORY_FILE)
    sales = pd.read_excel(SALES_FILE)

    total_sales = sales.groupby("Product ID")["Quantity Sold"].sum().reset_index()
    dss = inventory.merge(total_sales, on="Product ID", how="left")
    dss["Decision"] = dss.apply(
        lambda x: "Reorder" if x["Current Stock"] <= x["Reorder Level"] else "Sufficient",
        axis=1
    )

    dss.to_excel(DSS_FILE, index=False)
    return send_file(DSS_FILE, as_attachment=True)


# ================= HR MODULE =================

@app.route("/hr")
@login_required
def hr_dashboard():
    emp = pd.read_excel(EMP_FILE)
    return render_template("hr.html", employees=emp.to_dict(orient="records"))


@app.route("/attendance", methods=["POST"])
@login_required
def attendance():
    emp_id = request.form["emp_id"]
    status = request.form["status"]

    df = pd.read_excel(ATT_FILE)
    df.loc[len(df)] = [emp_id, date.today(), status]
    df.to_excel(ATT_FILE, index=False)

    return "Attendance Recorded"


@app.route("/payroll")
@login_required
def payroll():
    emp = pd.read_excel(EMP_FILE)
    att = pd.read_excel(ATT_FILE)

    present = att[att["Status"] == "Present"].groupby("Emp ID").count()["Date"]
    emp["Pay"] = emp["Salary"] / 30 * emp["Emp ID"].map(present).fillna(0)

    emp[["Emp ID", "Pay"]].to_excel(PAY_FILE, index=False)
    return emp[["Emp ID", "Pay"]].to_html(index=False)


@app.route("/performance")
@login_required
def performance():
    perf = pd.read_excel(PERF_FILE)
    return perf.to_html(index=False)


# ================= CRM MODULE =================

@app.route("/crm_feedback")
@login_required
def crm_feedback():
    df = pd.read_excel(CRM_FEEDBACK_FILE)

    avg_rating = round(df["Rating"].mean(), 2) if not df.empty else 0
    reviews = df.to_dict(orient="records")

    return render_template(
        "crm_feedback.html",
        reviews=reviews,
        avg_rating=avg_rating
    )


@app.route("/submit_feedback", methods=["POST"])
def submit_feedback():
    name = request.form["name"]
    rating = int(request.form["rating"])
    review = request.form["review"]

    df = pd.read_excel(CRM_FEEDBACK_FILE)
    df.loc[len(df)] = [name, rating, review, date.today()]
    df.to_excel(CRM_FEEDBACK_FILE, index=False)

    return "Thank you for your feedback!"


# ================= RUN =================

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)

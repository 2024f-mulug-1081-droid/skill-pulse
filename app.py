import os
import re
import sqlite3
from datetime import datetime
import pandas as pd
from sqlalchemy import or_
from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    flash,
    session,
    jsonify,
    g,
)

DATABASE = "budget_data.db"


def get_db():
    db = getattr(g, "_database", None)
    if db is None:
        db = g._database = sqlite3.connect(DATABASE)
        db.row_factory = sqlite3.Row
    return db


def init_db():
    with app.app_context():
        db = get_db()
        # Budget Tables Structure
        db.execute(
            """
            CREATE TABLE IF NOT EXISTS budget_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                category TEXT NOT NULL,
                sr_no INTEGER,
                description TEXT,
                qty REAL DEFAULT 0,
                rate REAL DEFAULT 0,
                amount REAL DEFAULT 0,
                payment_mode TEXT DEFAULT 'Cash',
                remarks TEXT
            )
        """
        )
        db.commit()


# Import db and ALL models together from models.py
from models import (
    db,
    Notification,
    TrainingRequest,
    Checklist,
    TrainingInfo,
    CalendarColumn,
    TrainingCalendarRow,
    CalendarCellValue,
    CalendarSignatures,
    TrainingSchedule,
    FeedbackResponse,
)

# ==========================================
# CREATE FLASK APP
# ==========================================

print("THIS IS MY APP")

app = Flask(__name__)
app.secret_key = os.urandom(24)

# Permanent Database Path (Project folder mein database hamesha save rahega)
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///" + os.path.join(
    BASE_DIR, "alkhidmat.db"
)
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

# Initialize database extension with Flask app
db.init_app(app)

init_db()


# ==========================================
# REBUILT EXCEL PARSER HELPER FUNCTIONS
# ==========================================


def clean_val(val):
    """Safely clean cell content."""
    if pd.isna(val) or val is None:
        return ""
    val = str(val).replace("\n", " ").strip()
    val = re.sub(r"\s+", " ", val)
    return val


def normalize_status(status):
    status_clean = clean_val(status).lower()
    if status_clean in ["received", "receive", "done", "completed"]:
        return "Received"
    elif status_clean in ["nr", "not required", "notrequired", "n/a"]:
        return "Not Required"
    return "Pending"


def extract_sheet_data(df):
    """Parses training metadata and task rows flexible to variations in headers."""
    training_info = {
        "program": "",
        "training_name": "",
        "venue": "",
        "manager": "",
        "manager_phone": "",
        "coordinator": "",
        "coordinator_phone": "",
        "start_date": "",
        "end_date": "",
        "note": "",
    }
    tasks = []

    # 1. Parse Metadata Top Section
    for r in range(len(df)):
        row_str = " ".join([clean_val(val) for val in df.iloc[r].values]).lower()

        if "name of program" in row_str or "program" in row_str:
            for c in range(1, df.shape[1]):
                val = clean_val(df.iat[r, c])
                if val and "program" not in val.lower():
                    training_info["program"] = val
                    break

        elif "name of training" in row_str:
            for c in range(1, df.shape[1]):
                val = clean_val(df.iat[r, c])
                if val and "name of training" not in val.lower():
                    training_info["training_name"] = val
                    break

        elif "training dates" in row_str or "venue" in row_str:
            for c in range(df.shape[1]):
                cell = clean_val(df.iat[r, c])
                cell_lower = cell.lower()
                if "from:" in cell_lower:
                    training_info["start_date"] = (
                        cell.replace("From:", "").replace("from:", "").strip()
                    )
                elif "to:" in cell_lower:
                    training_info["end_date"] = (
                        cell.replace("To:", "").replace("to:", "").strip()
                    )
                elif "venue" in cell_lower:
                    if c + 1 < df.shape[1]:
                        training_info["venue"] = clean_val(df.iat[r, c + 1])

        elif "concerned manager" in row_str:
            for c in range(1, df.shape[1]):
                cell = clean_val(df.iat[r, c])
                if (
                    cell
                    and "concerned manager" not in cell.lower()
                    and "cell #" not in cell.lower()
                ):
                    if not training_info["manager"]:
                        training_info["manager"] = cell
                if "cell #" in cell.lower() and c + 1 < df.shape[1]:
                    training_info["manager_phone"] = clean_val(df.iat[r, c + 1])

        elif "training coordinator" in row_str:
            for c in range(1, df.shape[1]):
                cell = clean_val(df.iat[r, c])
                if (
                    cell
                    and "training coordinator" not in cell.lower()
                    and "cell #" not in cell.lower()
                ):
                    if not training_info["coordinator"]:
                        training_info["coordinator"] = cell
                if "cell #" in cell.lower() and c + 1 < df.shape[1]:
                    training_info["coordinator_phone"] = clean_val(
                        df.iat[r, c + 1]
                    )

        elif "note:" in row_str or "note" in row_str:
            first_col = clean_val(df.iloc[r].values[0])
            if "note" in first_col.lower():
                training_info["note"] = re.sub(
                    r"(?i)note\s*:\s*", "", first_col
                ).strip()

    # 2. Locate Table Header (Sr. #, Items, Details, Assigned To, Status)
    header_row = -1
    cols = {}

    for r in range(len(df)):
        row_vals = [clean_val(v).lower() for v in df.iloc[r].values]
        row_combined = " ".join(row_vals)

        if ("sr" in row_combined) and (
            "item" in row_combined or "items" in row_combined
        ):
            header_row = r
            for c_idx, val in enumerate(row_vals):
                if "sr" in val:
                    cols["sr"] = c_idx
                elif "item" in val:
                    cols["item"] = c_idx
                elif "detail" in val:
                    cols["details"] = c_idx
                elif "assign" in val:
                    cols["assigned"] = c_idx
                elif "status" in val:
                    cols["status"] = c_idx
            break

    # 3. Extract Tasks Table
    if header_row != -1:
        for r in range(header_row + 1, len(df)):
            sr_raw = clean_val(df.iat[r, cols.get("sr", 0)])
            if not sr_raw:
                continue

            try:
                sr_no = int(float(sr_raw))
            except ValueError:
                continue

            item_text = (
                clean_val(df.iat[r, cols.get("item", 1)])
                if "item" in cols
                else ""
            )
            details_text = (
                clean_val(df.iat[r, cols.get("details", 2)])
                if "details" in cols
                else ""
            )
            assigned_text = (
                clean_val(df.iat[r, cols.get("assigned", 3)])
                if "assigned" in cols
                else ""
            )
            status_text = (
                clean_val(df.iat[r, cols.get("status", 4)])
                if "status" in cols
                else ""
            )

            tasks.append(
                {
                    "sr_no": sr_no,
                    "item": item_text,
                    "details": details_text,
                    "assigned_to": assigned_text,
                    "status": normalize_status(status_text),
                }
            )

    return training_info, tasks

# ==========================================
# INITIALIZE DATABASE
# ==========================================

with app.app_context():
    db.create_all()

    if TrainingInfo.query.count() == 0:
        training = TrainingInfo(
            program="Education Program",
            training_name="Moral and Social Uplift Training for AAS Scholars",
            venue="NUKH",
            manager="Nisar Ahmad",
            manager_phone="0333-9140930",
            coordinator="Mr. Ghassan Riaz",
            coordinator_phone="0322-6176876",
            start_date="July 29, 2026",
            end_date="29-Jul-26",
            note="Any confusion/ query may be discussed directly with General Manager O&HD",
        )
        db.session.add(training)
        db.session.commit()

    if Checklist.query.count() == 0:
        tasks = [
            (
                1,
                "Workshop Request Form",
                "Provide by Training Manager",
                "Relevant HOD/ HOP",
                "Received",
            ),
            (
                2,
                "Training Content, Objectives & Outcomes",
                "Provide by Training Manager",
                "Relevant HOD/ HOP",
                "Received",
            ),
            (
                3,
                "Training Budget",
                "Provide by Training Manager",
                "Relevant HOD/ HOP",
                "Received",
            ),
            (
                4,
                "List of Participants",
                "Training Manager/ Coordinator",
                "Sidra",
                "Pending",
            ),
            (
                5,
                "Training Schedule",
                "Training Coordinator & Manager",
                "Sidra",
                "Pending",
            ),
            (
                6,
                "Trainers & Their Arrangements",
                "Training Coordinator & Manager",
                "Sidra",
                "Pending",
            ),
            (
                7,
                "Guests for Opening & Closing",
                "Training Coordinator & Manager",
                "Nisar & Saleem",
                "Pending",
            ),
            (
                8,
                "Branding (Standee & Banners)\nNeck Card (Participant, Trainer, Organizer)\nCertificate Design",
                "Training Coordinator through Media",
                "Media",
                "Pending",
            ),
            (
                9,
                "Media Coverage/ Photography",
                "Training Coordinator through Media",
                "Media",
                "Pending",
            ),
            (
                10,
                "Flex & Banners Printing & display",
                "Admin Department",
                "Admin",
                "Pending",
            ),
            (
                11,
                "Food Management",
                "Training Coordinator through Admin",
                "Admin",
                "Pending",
            ),
            (
                12,
                "Accommodation Management",
                "Training Coordinator & Manager through Admin",
                "Admin",
                "Not Required",
            ),
            (
                13,
                "Stationery Material",
                "Files, Ball Pen, Writing Pad, Chart, Marker, UHU Gum, Highlighter, Large Tape, Stapler & Staples, Participants Cards, Card Holders, Souvenirs & Certificates",
                "Admin",
                "Pending",
            ),
            (
                14,
                "File kit Preparation for participants",
                "File, Ball Pen, Writing Pad, Participants Name Card, Feedback Form, Handout, if any.",
                "Admin",
                "Pending",
            ),
            (
                15,
                "Venue Management",
                "Mic., Rostrum, Multimedia & Laptops, Power Extensions, Laser Pointer, Registration Desk at venue, seating arrangements, Display of flex etc.",
                "Admin",
                "Pending",
            ),
            (
                16,
                "Photocopies of Worksheets, etc. if any",
                "Training Coordinator & Admin",
                "Sidra",
                "Pending",
            ),
            (
                17,
                "Attendance Sheet\nFeed Back Form",
                "Training Coordinator",
                "O&HD",
                "Pending",
            ),
            (
                18,
                "Sharing of Training News in WhatsApp group",
                "Training Coordinator",
                "O&HD",
                "Pending",
            ),
            (
                19,
                "Handing Over Record to HR Department",
                "News, Photos, Balance stationery, Feedback forms (filled), Attendance",
                "O&HD",
                "Pending",
            ),
        ]

        for task in tasks:
            db.session.add(
                Checklist(
                    sr_no=task[0],
                    item=task[1],
                    details=task[2],
                    assigned_to=task[3],
                    status=task[4],
                )
            )
        db.session.commit()

    if TrainingCalendarRow.query.count() == 0:
        for i in range(1, 7):
            db.session.add(TrainingCalendarRow(sr_no=i))
        db.session.commit()

    if CalendarSignatures.query.count() == 0:
        db.session.add(
            CalendarSignatures(
                prepared_by="", checked_by="", recommended_by="", approved_by=""
            )
        )
        db.session.commit()

# ==========================================
# MAIN & AUTH ROUTES
# ==========================================

from sqlalchemy import func


@app.route("/")
def root():
    if "user" not in session:
        return redirect(url_for("login"))
    return redirect(url_for("overview"))


@app.route("/overview")
def overview():
    if "user" not in session:
        return redirect(url_for("login"))

    # 1. CHECKLIST METRICS
    total = Checklist.query.count()
    received = Checklist.query.filter_by(status="Received").count()
    pending = Checklist.query.filter_by(status="Pending").count()
    not_required = Checklist.query.filter_by(status="Not Required").count()
    progress = round((received / total) * 100) if total else 0

    # 2. TRAINING INFO
    training = TrainingInfo.query.first()

    # 3. LIVE CALENDAR & SCHEDULE METRICS
    total_sessions = TrainingSchedule.query.count()
    upcoming_sessions = (
        TrainingSchedule.query.order_by(TrainingSchedule.id.desc())
        .limit(5)
        .all()
    )

    # 4. LIVE FEEDBACK METRICS (Safe Rating Calculation)
    total_feedbacks = FeedbackResponse.query.count()

    try:
        avg_rating_query = db.session.query(
            func.avg(FeedbackResponse.rating)
        ).scalar()
        avg_rating = round(avg_rating_query, 1) if avg_rating_query else 0.0
    except Exception:
        avg_rating = 0.0

    # 5. DYNAMIC DATA MATCHING OVERVIEW.HTML
    total_requests = total
    approved_count = received
    pending_count = pending
    draft_count = not_required

    conducted_this_month = received
    planned_this_month = total_sessions
    next_month_planned = total_sessions

    planned_data = [total_sessions, 0, 0, 0, 0, 0, 0, 0, 0]
    conducted_data = [received, 0, 0, 0, 0, 0, 0, 0, 0]

    return render_template(
        "overview.html",
        total=total,
        received=received,
        pending=pending,
        not_required=not_required,
        progress=progress,
        training=training,
        total_sessions=total_sessions,
        upcoming_sessions=upcoming_sessions,
        total_feedbacks=total_feedbacks,
        avg_rating=avg_rating,
        total_requests=total_requests,
        approved_count=approved_count,
        pending_count=pending_count,
        draft_count=draft_count,
        conducted_this_month=conducted_this_month,
        planned_this_month=planned_this_month,
        next_month_planned=next_month_planned,
        planned_data=planned_data,
        conducted_data=conducted_data,
    )


@app.route("/dashboard")
def dashboard():
    if "user" not in session:
        return redirect(url_for("login"))

    total = Checklist.query.count()
    received = Checklist.query.filter_by(status="Received").count()
    pending = Checklist.query.filter_by(status="Pending").count()
    not_required = Checklist.query.filter_by(status="Not Required").count()
    progress = round((received / total) * 100) if total else 0
    training = TrainingInfo.query.first()

    recent_tasks = Checklist.query.order_by(Checklist.sr_no).limit(5).all()
    upcoming_tasks = (
        Checklist.query.filter_by(status="Pending")
        .order_by(Checklist.sr_no)
        .limit(10)
        .all()
    )

    return render_template(
        "dashboard.html",
        total=total,
        received=received,
        pending=pending,
        not_required=not_required,
        progress=progress,
        training=training,
        tasks=recent_tasks,
        upcoming_tasks=upcoming_tasks,
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        name = request.form.get("name", "Admin")
        email = request.form.get("email", "")
        password = request.form.get("password", "")

        if (
            name == "Admin"
            and email == "admin@gmail.com"
            and password == "12345"
        ):
            session["user"] = name
            return redirect(url_for("overview"))

        flash("Invalid Login Details")

    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ==========================================
# CALENDAR ROUTES
# ==========================================


@app.route("/calendar")
def calendar():
    if "user" not in session:
        return redirect(url_for("login"))

    if CalendarColumn.query.count() == 0:
        default_months = [
            "July",
            "August",
            "September",
            "October",
            "November",
            "December",
            "January",
            "February",
            "March",
            "April",
            "May",
            "June",
        ]
        for idx, month in enumerate(default_months):
            db.session.add(
                CalendarColumn(header_name=month, col_order=idx + 1)
            )
        db.session.commit()

    if TrainingCalendarRow.query.count() == 0:
        for i in range(1, 7):
            db.session.add(TrainingCalendarRow(sr_no=i))
        db.session.commit()

    columns = CalendarColumn.query.order_by(CalendarColumn.col_order).all()
    rows = TrainingCalendarRow.query.order_by(TrainingCalendarRow.sr_no).all()
    signatures = CalendarSignatures.query.first()

    if not signatures:
        signatures = CalendarSignatures()
        db.session.add(signatures)
        db.session.commit()

    cell_records = CalendarCellValue.query.all()
    row_data = {}
    for cell in cell_records:
        if cell.row_id not in row_data:
            row_data[cell.row_id] = {}
        row_data[cell.row_id][cell.col_id] = cell.value

    return render_template(
        "calendar.html",
        rows=rows,
        custom_columns=columns,
        row_data=row_data,
        signatures=signatures,
    )


@app.route("/save_calendar", methods=["POST"])
def save_calendar():
    if "user" not in session:
        return redirect(url_for("login"))

    action = request.form.get("action")
    columns = CalendarColumn.query.order_by(CalendarColumn.col_order).all()

    def save_current_form():
        has_new_content = False
        for col in columns:
            col.header_name = request.form.get(
                f"col_header_{col.id}", col.header_name
            )

        rows = TrainingCalendarRow.query.all()
        for row in rows:
            row.sr_no = request.form.get(f"sr_no_{row.id}", row.sr_no)
            row.department = request.form.get(
                f"department_{row.id}", row.department
            )
            row.total = request.form.get(f"total_{row.id}", row.total)

            for col in columns:
                val = request.form.get(f"cell_{row.id}_{col.id}", "")
                cell = CalendarCellValue.query.filter_by(
                    row_id=row.id, col_id=col.id
                ).first()
                if not cell:
                    cell = CalendarCellValue(row_id=row.id, col_id=col.id)
                    db.session.add(cell)
                if val and cell.value != val:
                    has_new_content = True
                cell.value = val

        signatures = CalendarSignatures.query.first() or CalendarSignatures()
        signatures.prepared_by = request.form.get("prepared_by", "")
        signatures.checked_by = request.form.get("checked_by", "")
        signatures.recommended_by = request.form.get("recommended_by", "")
        signatures.approved_by = request.form.get("approved_by", "")
        db.session.add(signatures)
        db.session.commit()

        return has_new_content

    if action == "add_row":
        save_current_form()
        max_sr = (
            db.session.query(db.func.max(TrainingCalendarRow.sr_no)).scalar()
            or 0
        )
        new_row = TrainingCalendarRow(sr_no=max_sr + 1)
        db.session.add(new_row)

        notif = Notification(
            title="Calendar Row Added",
            message=f"Row #{max_sr + 1} was added to the Training Calendar.",
            link=url_for("calendar"),
        )
        db.session.add(notif)
        db.session.commit()

        flash("New row added.")
        return redirect(url_for("calendar"))

    if action == "add_column":
        save_current_form()
        max_order = (
            db.session.query(db.func.max(CalendarColumn.col_order)).scalar()
            or 0
        )
        new_col_name = f"Month {max_order + 1}"
        new_col = CalendarColumn(
            header_name=new_col_name, col_order=max_order + 1
        )
        db.session.add(new_col)

        notif = Notification(
            title="Calendar Month Added",
            message=f"Column '{new_col_name}' was added to the schedule.",
            link=url_for("calendar"),
        )
        db.session.add(notif)
        db.session.commit()

        flash("New month column added before Total.")
        return redirect(url_for("calendar"))

    if action == "delete_row":
        delete_id = request.form.get("delete_id")
        if delete_id and delete_id.isdigit():
            row = TrainingCalendarRow.query.get(int(delete_id))
            if row:
                CalendarCellValue.query.filter_by(row_id=row.id).delete()
                db.session.delete(row)
                db.session.commit()
                flash("Row deleted.")
        return redirect(url_for("calendar"))

    if action == "copy_row":
        save_current_form()
        copy_id = request.form.get("delete_id")
        if copy_id and copy_id.isdigit():
            orig = TrainingCalendarRow.query.get(int(copy_id))
            if orig:
                max_sr = (
                    db.session.query(
                        db.func.max(TrainingCalendarRow.sr_no)
                    ).scalar()
                    or 0
                )
                new_row = TrainingCalendarRow(
                    sr_no=max_sr + 1,
                    department=orig.department,
                    total=orig.total,
                )
                db.session.add(new_row)
                db.session.commit()

                cells = CalendarCellValue.query.filter_by(
                    row_id=orig.id
                ).all()
                for c in cells:
                    db.session.add(
                        CalendarCellValue(
                            row_id=new_row.id, col_id=c.col_id, value=c.value
                        )
                    )

                dept_name = (
                    orig.department
                    if orig.department
                    else f"Row #{orig.sr_no}"
                )
                notif = Notification(
                    title="Calendar Entry Duplicated",
                    message=f"Copied training schedule row for '{dept_name}'.",
                    link=url_for("calendar"),
                )
                db.session.add(notif)
                db.session.commit()

                flash("Row copied successfully.")
        return redirect(url_for("calendar"))

    save_current_form()

    notif = Notification(
        title="Training Calendar Saved",
        message="Updates to the annual training calendar have been saved.",
        link=url_for("calendar"),
    )
    db.session.add(notif)
    db.session.commit()

    flash("Calendar updated successfully.")
    return redirect(url_for("calendar"))
# ==========================================
# TRAINING REQUEST FORM ROUTES
# ==========================================
training_requests_db = []
training_request_counter = 1


@app.route("/training_request_form", methods=["GET", "POST"])
def training_request_form():
    global training_request_counter
    if "user" not in session:
        return redirect(url_for("login"))

    if request.method == "POST":
        new_request = {
            "id": training_request_counter,
            "department_name": request.form.get("department_name", ""),
            "training_title": request.form.get("training_title", ""),
            "proposed_date": request.form.get("proposed_date", ""),
            "proposed_days": request.form.get("proposed_days", ""),
            "timing_from": request.form.get("timing_from", ""),
            "timing_to": request.form.get("timing_to", ""),
            "proposed_venue": request.form.get("proposed_venue", ""),
            "participant_details": request.form.get("participant_details", ""),
            "expected_participants": request.form.get(
                "expected_participants", ""
            ),
            "topics_contents": request.form.get("topics_contents", ""),
            "content_1": request.form.get("content_1", ""),
            "content_2": request.form.get("content_2", ""),
            "outcome_1": request.form.get("outcome_1", ""),
            "outcome_2": request.form.get("outcome_2", ""),
            "outcome_3": request.form.get("outcome_3", ""),
            "hod_remarks_1": request.form.get("hod_remarks_1", ""),
            "hod_remarks_2": request.form.get("hod_remarks_2", ""),
            "hod_remarks_3": request.form.get("hod_remarks_3", ""),
            "gm_remarks_1": request.form.get("gm_remarks_1", ""),
            "gm_remarks_2": request.form.get("gm_remarks_2", ""),
            "gm_remarks_3": request.form.get("gm_remarks_3", ""),
            "ceo_remarks_1": request.form.get("ceo_remarks_1", ""),
            "ceo_remarks_2": request.form.get("ceo_remarks_2", ""),
            "ceo_remarks_3": request.form.get("ceo_remarks_3", ""),
            "sg_remarks_1": request.form.get("sg_remarks_1", ""),
            "sg_remarks_2": request.form.get("sg_remarks_2", ""),
            "sg_remarks_3": request.form.get("sg_remarks_3", ""),
            "hod_sig": request.form.get("hod_sig", ""),
            "hod_date": request.form.get("hod_date", ""),
            "gm_sig": request.form.get("gm_sig", ""),
            "gm_date": request.form.get("gm_date", ""),
            "ceo_sig": request.form.get("ceo_sig", ""),
            "ceo_date": request.form.get("ceo_date", ""),
            "sg_sig": request.form.get("sg_sig", ""),
            "sg_date": request.form.get("sg_date", ""),
        }

        training_requests_db.append(new_request)
        training_request_counter += 1

        return redirect(url_for("training_request_details"))

    return render_template("training_request_form.html")


@app.route("/training_request_details")
def training_request_details():
    if "user" not in session:
        return redirect(url_for("login"))

    return render_template(
        "training_request_details.html", requests=training_requests_db
    )


@app.route("/delete_training_request/<int:request_id>", methods=["POST"])
def delete_training_request(request_id):
    if "user" not in session:
        return redirect(url_for("login"))

    global training_requests_db
    training_requests_db = [
        req for req in training_requests_db if req.get("id") != request_id
    ]

    return redirect(url_for("training_request_details"))


@app.route("/update_training_request/<int:request_id>", methods=["POST"])
def update_training_request(request_id):
    if "user" not in session:
        return redirect(url_for("login"))

    global training_requests_db
    for req in training_requests_db:
        if req.get("id") == request_id:
            req["department_name"] = request.form.get(
                "department_name", req.get("department_name")
            )
            req["training_title"] = request.form.get(
                "training_title", req.get("training_title")
            )
            req["proposed_date"] = request.form.get(
                "proposed_date", req.get("proposed_date")
            )
            req["proposed_days"] = request.form.get(
                "proposed_days", req.get("proposed_days")
            )
            req["timing_from"] = request.form.get(
                "timing_from", req.get("timing_from")
            )
            req["timing_to"] = request.form.get(
                "timing_to", req.get("timing_to")
            )
            req["proposed_venue"] = request.form.get(
                "proposed_venue", req.get("proposed_venue")
            )
            req["participant_details"] = request.form.get(
                "participant_details", req.get("participant_details")
            )
            req["expected_participants"] = request.form.get(
                "expected_participants", req.get("expected_participants")
            )
            req["topics_contents"] = request.form.get(
                "topics_contents", req.get("topics_contents")
            )
            req["content_1"] = request.form.get(
                "content_1", req.get("content_1")
            )
            req["content_2"] = request.form.get(
                "content_2", req.get("content_2")
            )
            req["outcome_1"] = request.form.get(
                "outcome_1", req.get("outcome_1")
            )
            req["outcome_2"] = request.form.get(
                "outcome_2", req.get("outcome_2")
            )
            req["outcome_3"] = request.form.get(
                "outcome_3", req.get("outcome_3")
            )
            req["hod_remarks_1"] = request.form.get(
                "hod_remarks_1", req.get("hod_remarks_1")
            )
            req["hod_remarks_2"] = request.form.get(
                "hod_remarks_2", req.get("hod_remarks_2")
            )
            req["hod_remarks_3"] = request.form.get(
                "hod_remarks_3", req.get("hod_remarks_3")
            )
            req["gm_remarks_1"] = request.form.get(
                "gm_remarks_1", req.get("gm_remarks_1")
            )
            req["gm_remarks_2"] = request.form.get(
                "gm_remarks_2", req.get("gm_remarks_2")
            )
            req["gm_remarks_3"] = request.form.get(
                "gm_remarks_3", req.get("gm_remarks_3")
            )
            req["ceo_remarks_1"] = request.form.get(
                "ceo_remarks_1", req.get("ceo_remarks_1")
            )
            req["ceo_remarks_2"] = request.form.get(
                "ceo_remarks_2", req.get("ceo_remarks_2")
            )
            req["ceo_remarks_3"] = request.form.get(
                "ceo_remarks_3", req.get("ceo_remarks_3")
            )
            req["sg_remarks_1"] = request.form.get(
                "sg_remarks_1", req.get("sg_remarks_1")
            )
            req["sg_remarks_2"] = request.form.get(
                "sg_remarks_2", req.get("sg_remarks_2")
            )
            req["sg_remarks_3"] = request.form.get(
                "sg_remarks_3", req.get("sg_remarks_3")
            )
            req["hod_sig"] = request.form.get("hod_sig", req.get("hod_sig"))
            req["hod_date"] = request.form.get("hod_date", req.get("hod_date"))
            req["gm_sig"] = request.form.get("gm_sig", req.get("gm_sig"))
            req["gm_date"] = request.form.get("gm_date", req.get("gm_date"))
            req["ceo_sig"] = request.form.get("ceo_sig", req.get("ceo_sig"))
            req["ceo_date"] = request.form.get("ceo_date", req.get("ceo_date"))
            req["sg_sig"] = request.form.get("sg_sig", req.get("sg_sig"))
            req["sg_date"] = request.form.get("sg_date", req.get("sg_date"))
            break

    return redirect(url_for("training_request_details"))


@app.route("/admin")
def admin():
    if "user" not in session:
        return redirect(url_for("login"))

    training = TrainingInfo.query.first()
    return render_template("admin.html", training=training)


# ==========================================
# ADMIN & CHECKLIST ROUTES
# ==========================================


@app.route("/save_admin", methods=["POST"])
def save_admin():
    if "user" not in session:
        return redirect(url_for("login"))

    training = TrainingInfo.query.first()
    if training is None:
        training = TrainingInfo()
        db.session.add(training)

    # Admin Profile Details
    admin_name = request.form.get("admin_name")
    admin_email = request.form.get("admin_email")

    # Dynamic Training Info Updates
    training.program = request.form.get("program")
    training.training_name = request.form.get("training_name")
    training.venue = request.form.get("venue")
    training.manager = admin_name
    training.coordinator = admin_email

    # Save session name so Navbar updates instantly
    if admin_name:
        session["user"] = admin_name

    db.session.commit()
    flash("Admin details saved successfully!", "success")
    return redirect(url_for("admin"))


@app.route("/update_all", methods=["POST"])
def update_all():
    if "user" not in session:
        return redirect(url_for("login"))

    # Handle Task Deletion
    if request.form.get("action") == "delete":
        delete_id = request.form.get("delete_id")
        if delete_id:
            task = db.session.get(Checklist, int(delete_id))
            if task:
                db.session.delete(task)
                db.session.commit()
                flash("Task Deleted Successfully.", "success")
        return redirect(url_for("checklist"))

    # Bulk Update Existing Tasks
    tasks = Checklist.query.all()
    for task in tasks:
        task.sr_no = request.form.get(f"sr_no_{task.id}", task.sr_no)
        task.item = request.form.get(f"item_{task.id}", task.item)
        task.details = request.form.get(f"details_{task.id}", task.details)
        task.assigned_to = request.form.get(
            f"assigned_{task.id}", task.assigned_to
        )
        task.status = request.form.get(f"status_{task.id}", task.status)

    db.session.commit()
    flash("Checklist Updated Successfully.", "success")
    return redirect(url_for("checklist"))


@app.route("/add_task", methods=["POST"])
def add_task():
    if "user" not in session:
        return redirect(url_for("login"))

    task = Checklist(
        sr_no=request.form.get("sr_no"),
        item=request.form.get("item"),
        details=request.form.get("details"),
        assigned_to=request.form.get("assigned_to"),
        status=request.form.get("status"),
    )

    db.session.add(task)
    db.session.commit()
    flash("Task Added Successfully.", "success")
    return redirect(url_for("checklist"))


# ==========================================
# NOTIFICATION API ENDPOINTS
# ==========================================


@app.route("/api/notifications")
def get_notifications():
    if "user" not in session:
        return jsonify({"error": "Unauthorized"}), 401

    notifications = (
        Notification.query.filter_by(is_read=False)
        .order_by(Notification.timestamp.desc())
        .limit(10)
        .all()
    )

    notif_list = [
        {
            "id": n.id,
            "title": n.title,
            "message": n.message,
            "link": n.link or "#",
            "timestamp": (
                n.timestamp.strftime("%b %d, %H:%M") if n.timestamp else ""
            ),
        }
        for n in notifications
    ]

    return jsonify({"notifications": notif_list, "count": len(notif_list)})


@app.route("/api/notifications/read/<int:notif_id>", methods=["POST"])
def mark_notification_read(notif_id):
    if "user" not in session:
        return jsonify({"error": "Unauthorized"}), 401

    notif = db.session.get(Notification, notif_id)
    if notif:
        notif.is_read = True
        db.session.commit()
        return jsonify({"success": True})

    return jsonify({"success": False, "error": "Not found"}), 404
# ==========================================
# REPORT & CHECKLIST PRINT ROUTES
# ==========================================

@app.route("/reports")
def reports():
    if "user" not in session:
        return redirect(url_for("login"))

    total = Checklist.query.count()
    received = Checklist.query.filter_by(status="Received").count()
    pending = Checklist.query.filter_by(status="Pending").count()
    not_required = Checklist.query.filter_by(status="Not Required").count()
    progress = round((received / total) * 100) if total else 0

    return render_template(
        "reports.html",
        total=total,
        received=received,
        pending=pending,
        not_required=not_required,
        progress=progress,
    )

@app.route("/checklist")
def checklist():
    if "user" not in session:
        return redirect(url_for("login"))

    training = TrainingInfo.query.first()
    items = Checklist.query.order_by(Checklist.sr_no).all()
    
    return render_template("checklist.html", training=training, items=items)
# ==========================================
# EXCEL IMPORT & PREVIEW ROUTES
# ==========================================

@app.route("/import", methods=["GET", "POST"])
def import_excel():
    print(f"--> /import ROUTE ACCESSED | Method: {request.method}")

    if "user" not in session:
        return redirect(url_for("login"))

    if request.method == "POST":
        print("--> POST REQUEST RECEIVED WITH FILES:", request.files)
        file = request.files.get("excel_file")

        if not file or file.filename == "":
            flash("Please choose a valid Excel file (.xlsx or .xls).", "danger")
            return redirect(url_for("import_excel"))

        try:
            # Excel file read karein
            df = pd.read_excel(file)
            
            # Extract data using your helper function
            training_data, tasks_data = extract_sheet_data(df)

            # 1. Update or Create Training Info
            if training_data:
                training = TrainingInfo.query.first()
                if not training:
                    training = TrainingInfo()
                    db.session.add(training)
                
                training.program = training_data.get("program", training.program)
                training.training_name = training_data.get("training_name", training.training_name)
                training.venue = training_data.get("venue", training.venue)
                training.manager = training_data.get("manager", training.manager)
                training.coordinator = training_data.get("coordinator", training.coordinator)

            # 2. Save Tasks into Checklist Database Table
            if tasks_data:
                # Purane tasks clear karke new list sync karein (Optional)
                Checklist.query.delete()

                for item in tasks_data:
                    new_task = Checklist(
                        sr_no=str(item.get("sr_no", "")),
                        item=item.get("item", ""),
                        details=item.get("details", ""),
                        assigned_to=item.get("assigned_to", ""),
                        status=item.get("status", "Pending")
                    )
                    db.session.add(new_task)

            db.session.commit()
            flash("Excel data imported and checklist saved successfully!", "success")
            
            # Preview ke liye tasks fetch karke render karein
            tasks = Checklist.query.order_by(Checklist.sr_no).all()
            training_info = TrainingInfo.query.first()
            
            return render_template("import_excel.html", training_info=training_info, tasks=tasks)

        except Exception as e:
            db.session.rollback()
            print(f"Error importing Excel: {str(e)}")
            flash(f"Error processing file: {str(e)}", "danger")
            return redirect(url_for("import_excel"))

    return render_template("import_excel.html")
# ==========================================
# EXCEL PREVIEW ROUTE (AJAX FETCH)
# ==========================================
@app.route("/preview_excel", methods=["POST"])
def preview_excel():
    if "user" not in session:
        return jsonify({"error": "Unauthorized"}), 401

    file = request.files.get("excel_file")
    sheet_name = request.form.get("sheet_name")

    if not file or file.filename == "":
        return jsonify({"error": "No file selected"}), 400

    try:
        xl_file = pd.ExcelFile(file)
        sheets_list = xl_file.sheet_names  # Saari sheets ke naam
        
        # Agar sheet specified nahi toh pehli sheet choose karein
        selected = sheet_name if sheet_name in sheets_list else sheets_list[0]

        df = pd.read_excel(file, sheet_name=selected)
        df = df.fillna("")  # Empty cells handle karein

        table_html = df.to_html(
            classes="table table-bordered table-striped table-hover align-middle text-nowrap mb-0",
            index=False
        )

        return jsonify({
            "success": True,
            "table_html": table_html,
            "sheets": sheets_list,
            "selected_sheet": str(selected)
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500
# ==========================================
# TRAINING MANAGEMENT DETAILS ROUTE
# ==========================================
@app.route("/training_management_details")
def training_management_details():
    if "user" not in session:
        return redirect(url_for("login"))

    training = TrainingInfo.query.first()
    tasks = Checklist.query.order_by(Checklist.sr_no).all()
    
    total = Checklist.query.count()
    received = Checklist.query.filter_by(status="Received").count()
    pending = Checklist.query.filter_by(status="Pending").count()
    progress = round((received / total) * 100) if total else 0

    return render_template(
        "training_details.html",
        training=training,
        tasks=tasks,
        total=total,
        received=received,
        pending=pending,
        progress=progress
    )

# ==========================================
# TRAINING BUDGET & OTHER ROUTES
# ==========================================

@app.teardown_appcontext
def close_connection(exception):
    db = getattr(g, "_database", None)
    if db is not None:
        db.close()

@app.route("/budget_summary")
def budget_summary():
    if "user" not in session:
        return redirect(url_for("login"))

    db = get_db()
    # Fetch all category totals for summary
    cursor = db.execute(
        "SELECT category, SUM(amount) as total, "
        "SUM(CASE WHEN LOWER(payment_mode) LIKE '%in-kind%' THEN amount ELSE 0 END) as in_kind, "
        "SUM(CASE WHEN LOWER(payment_mode) NOT LIKE '%in-kind%' THEN amount ELSE 0 END) as payable "
        "FROM budget_items GROUP BY category"
    )
    summary_data = {row["category"]: dict(row) for row in cursor.fetchall()}

    return render_template("budget_summary.html", summary=summary_data)


@app.route("/budget_details")
def budget_details():
    if "user" not in session:
        return redirect(url_for("login"))

    db = get_db()
    cursor = db.execute(
        "SELECT * FROM budget_items ORDER BY category, sr_no"
    )
    items = cursor.fetchall()
    return render_template("budget_details.html", items=items)


# Helper function to handle GET and POST for all budget pages
def handle_budget_category(category_name, template_name):
    if "user" not in session:
        return redirect(url_for("login"))

    db = get_db()

    if request.method == "POST":
        # Data save/update mechanism
        db.execute(
            "DELETE FROM budget_items WHERE category = ?", (category_name,)
        )
        descriptions = request.form.getlist("description")
        qtys = request.form.getlist("qty")
        rates = request.form.getlist("rate")
        modes = request.form.getlist("payment_mode")
        remarks = request.form.getlist("remarks")

        for i in range(len(descriptions)):
            try:
                q = float(qtys[i]) if qtys[i] else 0.0
                r = float(rates[i]) if rates[i] else 0.0
                amt = q * r
            except ValueError:
                q, r, amt = 0.0, 0.0, 0.0

            db.execute(
                """
                INSERT INTO budget_items (category, sr_no, description, qty, rate, amount, payment_mode, remarks)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
                (
                    category_name,
                    i + 1,
                    descriptions[i],
                    q,
                    r,
                    amt,
                    modes[i],
                    remarks[i],
                ),
            )

        db.commit()
        return redirect(url_for(category_name))

    # GET request: Load existing saved data
    cursor = db.execute(
        "SELECT * FROM budget_items WHERE category = ? ORDER BY sr_no",
        (category_name,),
    )
    saved_items = cursor.fetchall()

    return render_template(template_name, items=saved_items)

@app.route("/training_material", methods=["GET", "POST"])
def training_material():
    return handle_budget_category("training_material", "training_material.html")


@app.route("/meals_refreshments", methods=["GET", "POST"])
def meals_refreshments():
    return handle_budget_category(
        "meals_refreshments", "meals_refreshments.html"
    )


@app.route("/accommodation", methods=["GET", "POST"])
def accommodation():
    return handle_budget_category("accommodation", "accommodation.html")


@app.route("/branding", methods=["GET", "POST"])
def branding():
    return handle_budget_category("branding", "branding.html")


@app.route("/stationary", methods=["GET", "POST"])
def stationary():
    return handle_budget_category("stationary", "stationary.html")


@app.route("/branding_staff", methods=["GET", "POST"])
def branding_staff():
    return handle_budget_category("branding_staff", "branding_staff.html")


@app.route("/miscellaneous", methods=["GET", "POST"])
def miscellaneous():
    return handle_budget_category("miscellaneous", "miscellaneous.html")


# ==========================================
# SCHEDULE & FEEDBACK ROUTES (OPTIMIZED)
# ==========================================

from flask import jsonify
from sqlalchemy import or_

@app.route("/training-schedule", methods=["GET"])
def training_schedule():
    if "user" not in session:
        return redirect(url_for("login"))

    schedules = TrainingSchedule.query.all()
    training_info = TrainingInfo.query.first()

    # Metadata auto-sync from database if available
    metadata = {
        "programme_name": training_info.program if training_info else "",
        "training_name": training_info.training_name if training_info else "",
        "training_dates": "",
        "participants_who": "",
        "participants_nos": "",
        "concerned_manager": training_info.manager if training_info else "",
        "training_coordinator": training_info.coordinator if training_info else ""
    }
    return render_template("training_schedule.html", metadata=metadata, schedules=schedules)


@app.route("/save-schedule", methods=["POST"])
def save_schedule():
    if "user" not in session:
        return redirect(url_for("login"))

    try:
        new_schedule = TrainingSchedule(
            day_time=request.form.get("day_time", ""),
            session_title=request.form.get("session_title", ""),
            trainer_name=request.form.get("trainer_name", "")
        )
        db.session.add(new_schedule)
        db.session.commit()
        flash("Training Schedule saved successfully!", "success")
    except Exception as e:
        db.session.rollback()
        flash(f"Error saving schedule: {str(e)}", "danger")

    return redirect(url_for("training_schedule"))
# ==========================================
# FEEDBACK & OTHER ROUTES
# ==========================================


@app.route("/training_feedback", methods=["GET", "POST"])
def training_feedback():
    if "user" not in session:
        return redirect(url_for("login"))

    if request.method == "POST":
        try:
            participant = (
                request.form.get("participant_name", "").strip() or "Anonymous"
            )
            org = request.form.get("organization", "").strip()
            c_rating = request.form.get("content_rating", "")
            t_rating = request.form.get("trainer_rating", "")
            v_rating = request.form.get("venue_rating", "")
            learnings = request.form.get("key_learnings", "").strip()
            sugg = request.form.get("suggestions", "").strip()

            fb = FeedbackResponse(
                participant_name=participant,
                organization=org,
                content_rating=c_rating,
                trainer_rating=t_rating,
                venue_rating=v_rating,
                key_learnings=learnings,
                suggestions=sugg,
            )

            db.session.add(fb)
            db.session.commit()
            flash("Feedback successfully submitted!", "success")

            # Form submit hone ke baad direct Responses View page par lekar jayega
            return redirect(url_for("feedback_responses"))

        except Exception as e:
            db.session.rollback()
            print("========================================")
            print("ERROR SAVING FEEDBACK:", e)
            print("========================================")
            flash("Error submitting feedback. Check console.", "danger")

    return render_template("training_feedback_form.html")


@app.route("/feedback_responses")
def feedback_responses():
    if "user" not in session:
        return redirect(url_for("login"))

    # Database se saare responses fetch karke template ko pass karega
    all_responses = FeedbackResponse.query.order_by(
        FeedbackResponse.id.desc()
    ).all()

    return render_template("feedback_responses.html", responses=all_responses)

@app.route("/api/live-search")
def live_search():
    if "user" not in session:
        return jsonify([])

    query = request.args.get("q", "").strip()
    if not query:
        return jsonify([])

    results = []

    # Search in TrainingInfo
    trainings = (
        TrainingInfo.query.filter(
            or_(
                TrainingInfo.training_name.ilike(f"%{query}%"),
                TrainingInfo.program.ilike(f"%{query}%"),
                TrainingInfo.venue.ilike(f"%{query}%"),
            )
        )
        .limit(5)
        .all()
    )

    for item in trainings:
        category_type = (
            "Seminar"
            if "seminar" in (item.training_name or "").lower()
            else "Training"
        )
        results.append(
            {
                "title": item.training_name or item.program,
                "subtitle": f"Venue: {item.venue or 'N/A'}",
                "type": category_type,
                "badge_class": (
                    "bg-primary"
                    if category_type == "Training"
                    else "bg-info text-dark"
                ),
                "url": url_for("dashboard"),
            }
        )

    # Dashboard Keywords
    quick_keywords = [
        {
            "name": "Pending Requests / Approvals",
            "type": "Pending",
            "badge": "bg-warning text-dark",
            "url": url_for("dashboard"),
        },
        {
            "name": "Upcoming Seminars",
            "type": "Seminar",
            "badge": "bg-info text-dark",
            "url": url_for("dashboard"),
        },
        {
            "name": "Active Trainings",
            "type": "Training",
            "badge": "bg-primary",
            "url": url_for("dashboard"),
        },
    ]

    for kw in quick_keywords:
        if (
            query.lower() in kw["name"].lower()
            or query.lower() in kw["type"].lower()
        ):
            results.append(
                {
                    "title": kw["name"],
                    "subtitle": "Quick Dashboard Filter",
                    "type": kw["type"],
                    "badge_class": kw["badge"],
                    "url": kw["url"],
                }
            )

    return jsonify(results)


@app.route("/other-data-entry", methods=["GET", "POST"])
def other_data_entry():
    if "user" not in session:
        return redirect(url_for("login"))
    return render_template("other_data_entry.html")

# ==========================================
# APPLICATION ENTRY POINT
# ==========================================

if __name__ == "__main__":
    init_db()
    app.run(debug=True)
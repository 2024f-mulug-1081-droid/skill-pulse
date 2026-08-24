from datetime import datetime
from flask_sqlalchemy import SQLAlchemy
db = SQLAlchemy()


# ==========================================
# TRAINING REQUESTS TABLE
# ==========================================

class TrainingRequest(db.Model):
    __tablename__ = "training_requests"

    id = db.Column(db.Integer, primary_key=True)
    
    # Details & Overview
    department_name = db.Column(db.String(255))
    training_title = db.Column(db.String(255))
    proposed_date = db.Column(db.String(100))
    proposed_days = db.Column(db.String(50))
    timing_from = db.Column(db.String(50))
    timing_to = db.Column(db.String(50))
    proposed_venue = db.Column(db.String(255))
    participant_details = db.Column(db.Text)
    expected_participants = db.Column(db.String(100))
    topics_contents = db.Column(db.Text)
    
    # Specific Content & Outcomes
    content_1 = db.Column(db.Text)
    content_2 = db.Column(db.Text)
    outcome_1 = db.Column(db.Text)
    outcome_2 = db.Column(db.Text)
    outcome_3 = db.Column(db.Text)

    # Remarks
    hod_remarks_1 = db.Column(db.Text)
    hod_remarks_2 = db.Column(db.Text)
    hod_remarks_3 = db.Column(db.Text)
    gm_remarks_1 = db.Column(db.Text)
    gm_remarks_2 = db.Column(db.Text)
    gm_remarks_3 = db.Column(db.Text)
    ceo_remarks_1 = db.Column(db.Text)
    ceo_remarks_2 = db.Column(db.Text)
    ceo_remarks_3 = db.Column(db.Text)
    sg_remarks_1 = db.Column(db.Text)
    sg_remarks_2 = db.Column(db.Text)
    sg_remarks_3 = db.Column(db.Text)

    # Signatures & Dates
    hod_sig = db.Column(db.String(150))
    hod_date = db.Column(db.String(50))
    gm_sig = db.Column(db.String(150))
    gm_date = db.Column(db.String(50))
    ceo_sig = db.Column(db.String(150))
    ceo_date = db.Column(db.String(50))
    sg_sig = db.Column(db.String(150))
    sg_date = db.Column(db.String(50))

    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        """Converts model data to a JSON-serializable dictionary."""
        return {
            "id": self.id,
            "department_name": self.department_name,
            "training_title": self.training_title,
            "proposed_date": self.proposed_date,
            "proposed_days": self.proposed_days,
            "timing_from": self.timing_from,
            "timing_to": self.timing_to,
            "proposed_venue": self.proposed_venue,
            "participant_details": self.participant_details,
            "expected_participants": self.expected_participants,
            "topics_contents": self.topics_contents,
            "content_1": self.content_1,
            "content_2": self.content_2,
            "outcome_1": self.outcome_1,
            "outcome_2": self.outcome_2,
            "outcome_3": self.outcome_3,
            "hod_remarks_1": self.hod_remarks_1,
            "hod_remarks_2": self.hod_remarks_2,
            "hod_remarks_3": self.hod_remarks_3,
            "hod_sig": self.hod_sig,
            "hod_date": self.hod_date,
            "gm_remarks_1": self.gm_remarks_1,
            "gm_remarks_2": self.gm_remarks_2,
            "gm_remarks_3": self.gm_remarks_3,
            "gm_sig": self.gm_sig,
            "gm_date": self.gm_date,
            "ceo_remarks_1": self.ceo_remarks_1,
            "ceo_remarks_2": self.ceo_remarks_2,
            "ceo_remarks_3": self.ceo_remarks_3,
            "ceo_sig": self.ceo_sig,
            "ceo_date": self.ceo_date,
            "sg_remarks_1": self.sg_remarks_1,
            "sg_remarks_2": self.sg_remarks_2,
            "sg_remarks_3": self.sg_remarks_3,
            "sg_sig": self.sg_sig,
            "sg_date": self.sg_date,
            "created_at": self.created_at.strftime("%Y-%m-%d %H:%M:%S") if self.created_at else None
        }


# ==========================================
# TRAINING INFORMATION TABLE
# ==========================================

class TrainingInfo(db.Model):
    __tablename__ = "training_info"

    id = db.Column(db.Integer, primary_key=True)

    program = db.Column(db.String(200))
    training_name = db.Column(db.String(300))
    venue = db.Column(db.String(100))

    manager = db.Column(db.String(100))
    manager_phone = db.Column(db.String(30))

    coordinator = db.Column(db.String(100))
    coordinator_phone = db.Column(db.String(30))

    start_date = db.Column(db.String(50))
    end_date = db.Column(db.String(50))

    note = db.Column(db.Text)

    def to_dict(self):
        return {
            "id": self.id,
            "program": self.program,
            "training_name": self.training_name,
            "venue": self.venue,
            "manager": self.manager,
            "manager_phone": self.manager_phone,
            "coordinator": self.coordinator,
            "coordinator_phone": self.coordinator_phone,
            "start_date": self.start_date,
            "end_date": self.end_date,
            "note": self.note
        }


# ==========================================
# CHECKLIST TABLE
# ==========================================

class Checklist(db.Model):
    __tablename__ = "checklist"

    id = db.Column(db.Integer, primary_key=True)

    sr_no = db.Column(db.Integer)
    item = db.Column(db.String(500))
    details = db.Column(db.Text)
    assigned_to = db.Column(db.String(150))
    status = db.Column(db.String(50), default="Pending")

    def to_dict(self):
        return {
            "id": self.id,
            "sr_no": self.sr_no,
            "item": self.item,
            "details": self.details,
            "assigned_to": self.assigned_to,
            "status": self.status
        }


# ==========================================
# TRAINING CALENDAR MODELS
# ==========================================

class CalendarColumn(db.Model):
    __tablename__ = "calendar_column"
    
    id = db.Column(db.Integer, primary_key=True)
    header_name = db.Column(db.String(100), nullable=False)
    col_order = db.Column(db.Integer, default=0)

    cells = db.relationship("CalendarCellValue", backref="column", cascade="all, delete-orphan")


class TrainingCalendarRow(db.Model):
    __tablename__ = "training_calendar_row"
    
    id = db.Column(db.Integer, primary_key=True)
    sr_no = db.Column(db.Integer)
    department = db.Column(db.String(200), default="")
    total = db.Column(db.String(100), default="")

    cells = db.relationship("CalendarCellValue", backref="row", cascade="all, delete-orphan")


class CalendarCellValue(db.Model):
    __tablename__ = "calendar_cell_value"
    
    id = db.Column(db.Integer, primary_key=True)
    row_id = db.Column(db.Integer, db.ForeignKey("training_calendar_row.id", ondelete="CASCADE"))
    col_id = db.Column(db.Integer, db.ForeignKey("calendar_column.id", ondelete="CASCADE"))
    value = db.Column(db.String(200), default="")


class CalendarSignatures(db.Model):
    __tablename__ = "calendar_signatures"
    
    id = db.Column(db.Integer, primary_key=True)
    prepared_by = db.Column(db.String(150), default="")
    checked_by = db.Column(db.String(150), default="")
    recommended_by = db.Column(db.String(150), default="")
    approved_by = db.Column(db.String(150), default="")


# ==========================================
# TRAINING SCHEDULE & FEEDBACK MODELS
# ==========================================

class TrainingSchedule(db.Model):
    __tablename__ = "training_schedule"

    id = db.Column(db.Integer, primary_key=True)
    topic = db.Column(db.String(255))
    facilitator = db.Column(db.String(255))
    time_from = db.Column(db.String(50))
    time_to = db.Column(db.String(50))
    is_break = db.Column(db.Boolean, default=False)

    def to_dict(self):
        return {
            "id": self.id,
            "topic": self.topic,
            "facilitator": self.facilitator,
            "time_from": self.time_from,
            "time_to": self.time_to,
            "is_break": self.is_break
        }


class FeedbackResponse(db.Model):
    __tablename__ = "feedback_response"

    id = db.Column(db.Integer, primary_key=True)
    participant_name = db.Column(db.String(150))
    organization = db.Column(db.String(150))
    content_rating = db.Column(db.Integer, default=5)
    trainer_rating = db.Column(db.Integer, default=5)
    organization_rating = db.Column(db.Integer, default=5)
    key_learnings = db.Column(db.Text)
    suggestions = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            "id": self.id,
            "participant_name": self.participant_name,
            "organization": self.organization,
            "content_rating": self.content_rating,
            "trainer_rating": self.trainer_rating,
            "organization_rating": self.organization_rating,
            "key_learnings": self.key_learnings,
            "suggestions": self.suggestions,
            "created_at": self.created_at.strftime("%Y-%m-%d %H:%M:%S") if self.created_at else None
        }

# ==========================================
# NOTIFICATION TABLE
# ==========================================

class Notification(db.Model):
    __tablename__ = "notification"
    __table_args__ = {'extend_existing': True}

    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(150), nullable=False)
    message = db.Column(db.String(300), nullable=False)
    link = db.Column(db.String(200), nullable=False)
    is_read = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def to_dict(self):
        return {
            "id": self.id,
            "title": self.title,
            "message": self.message,
            "link": self.link,
            "is_read": self.is_read,
            "created_at": self.created_at.strftime("%Y-%m-%d %H:%M:%S") if self.created_at else None
        }
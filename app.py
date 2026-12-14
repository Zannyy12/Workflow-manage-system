import csv
import email
import io
import os
import uuid
from collections import defaultdict
from datetime import datetime

import openpyxl
import pytz
from dotenv import load_dotenv
from flask import Flask, jsonify, request, redirect, url_for, render_template, flash, send_file
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from flask_sqlalchemy import SQLAlchemy
from fpdf import FPDF
from sqlalchemy import text
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename

load_dotenv()

app = Flask(__name__, static_folder='Assets', static_url_path='/assets')

# Updated database name and added a secret key for sessions
app.config['SECRET_KEY'] = os.getenv('SECRET_KEY')
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///database.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

UPLOAD_FOLDER = os.path.join(app.instance_path, 'uploads')
ALLOWED_ATTACHMENT_EXTS = {'png', 'jpg', 'jpeg', 'webp', 'gif', 'mp4', 'webm', 'mov', 'log', 'txt', 'json', 'csv'}

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = 'login'

def to_utc(local_time_str, user_tz):
    """
    Convert user local time → UTC datetime
    """
    if not local_time_str:
        return None

    # 1. parse string
    naive_dt = datetime.strptime(local_time_str, '%Y-%m-%dT%H:%M')

    # 2. attach user timezone
    tz = pytz.timezone(user_tz)
    local_dt = tz.localize(naive_dt)

    # 3. convert to UTC
    return local_dt.astimezone(pytz.utc).replace(tzinfo=None)

# --- Models ---

class User(UserMixin, db.Model):
    __tablename__ = 'users'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(128), nullable=False)
    full_name = db.Column(db.String(100))
    avatar_url = db.Column(db.String(255))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    owned_projects = db.relationship(
    'Project',
    backref='owner',
    lazy=True,
    foreign_keys='Project.owner_id'
    )

    assigned_tasks = db.relationship(
        'Task',
        backref='assignee',
        lazy=True,
        foreign_keys='Task.assignee_id'
    )

    created_tasks = db.relationship(
        'Task',
        backref='creator',
        lazy=True,
        foreign_keys='Task.created_by'
    )

    def set_password(self, password):
        self.password_hash = generate_password_hash(password)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

# Boilerplate for Flask-Login to load a user from the ID
@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

class Project(db.Model):
    __tablename__ = 'projects'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    name = db.Column(db.String(100), nullable=False)
    description = db.Column(db.Text)
    owner_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    # Relationships
    tasks = db.relationship('Task', backref='project', cascade="all, delete-orphan", lazy=True)
    members = db.relationship('ProjectMember', backref='project', cascade="all, delete-orphan", lazy=True)

class ProjectMember(db.Model):
    __tablename__ = 'project_members'
    id = db.Column(db.Integer, primary_key=True)
    project_id = db.Column(db.Integer, db.ForeignKey('projects.id'), nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    joined_at = db.Column(db.DateTime, default=datetime.utcnow)

class Task(db.Model):
    __tablename__ = 'tasks'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    project_id = db.Column(db.Integer, db.ForeignKey('projects.id'), nullable=False)
    
    title = db.Column(db.String(150), nullable=False)
    description = db.Column(db.Text)
    
    # status: todo, in_progress, done
    status = db.Column(db.String(20), default='todo')
    # priority: low, medium, high
    priority = db.Column(db.String(20), default='medium')
    # task_type: task, story, bug
    task_type = db.Column(db.String(20), default='task')
    # severity: low, medium, high, critical (used primarily on bugs)
    severity = db.Column(db.String(20), default='medium')
    module = db.Column(db.String(80), default='General')
    environment = db.Column(db.String(120))
    steps_to_reproduce = db.Column(db.Text)
    expected_result = db.Column(db.Text)
    actual_result = db.Column(db.Text)
    
    assignee_id = db.Column(db.Integer, db.ForeignKey('users.id'))
    created_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    source_test_case_id = db.Column(db.Integer, db.ForeignKey('test_cases.id'), nullable=True)
    parent_task_id = db.Column(db.Integer, db.ForeignKey('tasks.id'), nullable=True)
    
    start_date = db.Column(db.DateTime)
    due_date = db.Column(db.DateTime)
    
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    source_test_case = db.relationship('TestCase', foreign_keys=[source_test_case_id])
    child_bugs = db.relationship(
        'Task',
        backref=db.backref('parent_task', remote_side=[id]),
        foreign_keys=[parent_task_id],
        lazy=True
    )
    bug_attachments = db.relationship(
        'BugAttachment',
        backref='task',
        cascade='all, delete-orphan',
        lazy=True
    )

class BugAttachment(db.Model):
    __tablename__ = 'bug_attachments'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    task_id = db.Column(db.Integer, db.ForeignKey('tasks.id'), nullable=False)
    stored_name = db.Column(db.String(255), nullable=False)
    original_name = db.Column(db.String(255), nullable=False)
    content_type = db.Column(db.String(120), default='application/octet-stream')
    file_size = db.Column(db.Integer, default=0)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow)

    @property
    def is_image(self):
        return (self.content_type or '').startswith('image/')

    @property
    def is_video(self):
        return (self.content_type or '').startswith('video/')

class Requirement(db.Model):
    __tablename__ = 'requirements'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    project_id = db.Column(db.Integer, db.ForeignKey('projects.id'), nullable=False)
    code = db.Column(db.String(32), nullable=False)
    title = db.Column(db.String(180), nullable=False)
    description = db.Column(db.Text)
    priority = db.Column(db.String(20), default='medium')
    created_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    project = db.relationship(
        'Project',
        backref=db.backref('requirements', cascade='all, delete-orphan', order_by='Requirement.id.asc()', lazy=True)
    )
    creator = db.relationship('User', foreign_keys=[created_by])

class TestCase(db.Model):
    __tablename__ = 'test_cases'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    project_id = db.Column(db.Integer, db.ForeignKey('projects.id'), nullable=False)
    task_id = db.Column(db.Integer, db.ForeignKey('tasks.id'), nullable=True)
    requirement_id = db.Column(db.Integer, db.ForeignKey('requirements.id'), nullable=True)

    title = db.Column(db.String(150), nullable=False)
    module = db.Column(db.String(80), default='General')
    preconditions = db.Column(db.Text)
    steps = db.Column(db.Text)
    expected_result = db.Column(db.Text, nullable=False)

    # priority: low, medium, high
    priority = db.Column(db.String(20), default='medium')
    # status: untested, passed, failed, blocked
    status = db.Column(db.String(20), default='untested')

    created_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    verified_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=True)
    verified_at = db.Column(db.DateTime, nullable=True)

    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    project = db.relationship(
        'Project',
        backref=db.backref('test_cases', cascade='all, delete-orphan', lazy=True)
    )
    task = db.relationship(
        'Task',
        foreign_keys=[task_id],
        backref=db.backref('test_cases', lazy=True)
    )
    requirement = db.relationship(
        'Requirement',
        foreign_keys=[requirement_id],
        backref=db.backref('test_cases', lazy=True)
    )
    creator = db.relationship('User', foreign_keys=[created_by])
    verifier = db.relationship('User', foreign_keys=[verified_by])
    executions = db.relationship(
        'TestExecution',
        backref='test_case',
        cascade='all, delete-orphan',
        order_by='TestExecution.executed_at.desc()',
        lazy=True
    )

class TestExecution(db.Model):
    __tablename__ = 'test_executions'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    test_case_id = db.Column(db.Integer, db.ForeignKey('test_cases.id'), nullable=False)
    executed_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)

    # result: passed, failed, blocked
    result = db.Column(db.String(20), nullable=False)
    actual_result = db.Column(db.Text)
    executed_at = db.Column(db.DateTime, default=datetime.utcnow)

    executor = db.relationship('User', foreign_keys=[executed_by])
    attachments = db.relationship(
        'TestAttachment',
        backref='execution',
        cascade='all, delete-orphan',
        lazy=True
    )

class TestAttachment(db.Model):
    __tablename__ = 'test_attachments'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    execution_id = db.Column(db.Integer, db.ForeignKey('test_executions.id'), nullable=False)
    stored_name = db.Column(db.String(255), nullable=False)
    original_name = db.Column(db.String(255), nullable=False)
    content_type = db.Column(db.String(120), default='application/octet-stream')
    file_size = db.Column(db.Integer, default=0)
    uploaded_at = db.Column(db.DateTime, default=datetime.utcnow)

    @property
    def is_image(self):
        return (self.content_type or '').startswith('image/')

    @property
    def is_video(self):
        return (self.content_type or '').startswith('video/')

class Notification(db.Model):
    __tablename__ = 'notifications'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    user_id = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    project_id = db.Column(db.Integer, db.ForeignKey('projects.id'), nullable=False)
    task_id = db.Column(db.Integer, db.ForeignKey('tasks.id'), nullable=True)
    test_case_id = db.Column(db.Integer, db.ForeignKey('test_cases.id'), nullable=True)
    message = db.Column(db.String(300), nullable=False)
    is_read = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    user = db.relationship(
        'User',
        backref=db.backref('notifications', order_by='Notification.created_at.desc()', lazy=True)
    )
    project = db.relationship('Project', foreign_keys=[project_id])

class ReleaseSignoff(db.Model):
    __tablename__ = 'release_signoffs'
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    project_id = db.Column(db.Integer, db.ForeignKey('projects.id'), nullable=False)
    release_name = db.Column(db.String(80), nullable=False)
    notes = db.Column(db.Text)
    readiness_status = db.Column(db.String(40), nullable=False)
    total_tests = db.Column(db.Integer, default=0)
    passed_tests = db.Column(db.Integer, default=0)
    failed_tests = db.Column(db.Integer, default=0)
    blocked_tests = db.Column(db.Integer, default=0)
    open_bugs = db.Column(db.Integer, default=0)
    signed_by = db.Column(db.Integer, db.ForeignKey('users.id'), nullable=False)
    signed_at = db.Column(db.DateTime, default=datetime.utcnow)

    project = db.relationship(
        'Project',
        backref=db.backref('release_signoffs', order_by='ReleaseSignoff.signed_at.desc()', cascade='all, delete-orphan', lazy=True)
    )
    signer = db.relationship('User', foreign_keys=[signed_by])

@app.context_processor
def inject_notifications():
    if not current_user.is_authenticated:
        return {'unread_notifications': [], 'unread_notification_count': 0}
    unread = Notification.query.filter_by(
        user_id=current_user.id,
        is_read=False
    ).order_by(Notification.created_at.desc()).limit(10).all()
    count = Notification.query.filter_by(user_id=current_user.id, is_read=False).count()
    return {'unread_notifications': unread, 'unread_notification_count': count}

def get_user_projects(user_id):
    owned_projects = Project.query.filter_by(owner_id=user_id).all()
    member_projects = Project.query.join(ProjectMember).filter(
        ProjectMember.user_id == user_id
    ).all()
    return list({
        project.id: project
        for project in (owned_projects + member_projects)
    }.values())

def _safe_next_url(fallback_url):
    next_url = (request.form.get('next') or '').strip()
    if next_url.startswith('/') and not next_url.startswith('//'):
        return next_url
    return fallback_url

def user_has_project_access(project, user_id):
    if project.owner_id == user_id:
        return True
    return ProjectMember.query.filter_by(
        project_id=project.id,
        user_id=user_id
    ).first() is not None

def _resolve_project_task_id(project_id, raw_task_id):
    """Return a valid Task ID belonging to project_id, or None."""
    if not raw_task_id:
        return None
    try:
        candidate_id = int(raw_task_id)
    except ValueError:
        return None
    linked_task = Task.query.filter_by(id=candidate_id, project_id=project_id).first()
    return linked_task.id if linked_task else None

def _resolve_project_requirement_id(project_id, raw_req_id):
    """Return a valid Requirement ID belonging to project_id, or None."""
    if not raw_req_id:
        return None
    try:
        candidate_id = int(raw_req_id)
    except ValueError:
        return None
    req = Requirement.query.filter_by(id=candidate_id, project_id=project_id).first()
    return req.id if req else None

def _resolve_project_test_case_id(project_id, raw_tc_id):
    """Return a valid TestCase ID belonging to project_id, or None."""
    if not raw_tc_id:
        return None
    try:
        candidate_id = int(raw_tc_id)
    except ValueError:
        return None
    tc = TestCase.query.filter_by(id=candidate_id, project_id=project_id).first()
    return tc.id if tc else None

def _allowed_attachment(filename):
    if not filename or '.' not in filename:
        return False
    ext = filename.rsplit('.', 1)[1].lower()
    return ext in ALLOWED_ATTACHMENT_EXTS

def _save_uploaded_attachments(file_list):
    """Persist valid uploaded files to UPLOAD_FOLDER and yield metadata dicts."""
    saved = []
    if not file_list:
        return saved
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    for file_obj in file_list:
        if not file_obj or not file_obj.filename:
            continue
        orig_name = secure_filename(file_obj.filename)
        if not _allowed_attachment(orig_name):
            continue
        stored_name = f"{uuid.uuid4().hex}_{orig_name}"
        dest_path = os.path.join(UPLOAD_FOLDER, stored_name)
        file_obj.save(dest_path)
        saved.append({
            'stored_name': stored_name,
            'original_name': orig_name,
            'content_type': file_obj.mimetype or 'application/octet-stream',
            'file_size': os.path.getsize(dest_path),
        })
    return saved

def _format_bug_description(module, environment, steps, expected, actual, source_tc=None):
    parts = []
    if source_tc:
        parts.append(f"Source Test Case: TC-{source_tc.id} ({source_tc.title})")
    parts.append(f"Module: {module or 'General'}")
    if environment:
        parts.append(f"Environment: {environment}")
    if steps:
        parts.append(f"Steps to Reproduce:\n{steps}")
    if expected:
        parts.append(f"Expected Result:\n{expected}")
    if actual:
        parts.append(f"Actual Result:\n{actual}")
    return "\n\n".join(parts)

def _compute_flakiness(test_case):
    """Detect pass/fail oscillation across chronological executions (>= 2 flips)."""
    chronological = [
        e.result for e in reversed(test_case.executions)
        if e.result in ('passed', 'failed')
    ]
    flips = 0
    for idx in range(1, len(chronological)):
        if chronological[idx] != chronological[idx - 1]:
            flips += 1
    return {
        'is_flaky': flips >= 2,
        'flips': flips,
        'sequence': chronological[-6:],
    }

def _open_bugs_for_task(task):
    """Return open bug tasks linked directly to task or via any of its test cases."""
    tc_ids = [tc.id for tc in task.test_cases]
    query = Task.query.filter(
        Task.project_id == task.project_id,
        Task.task_type == 'bug',
        Task.status != 'done',
        Task.id != task.id,
    )
    if tc_ids:
        query = query.filter(
            (Task.parent_task_id == task.id) | (Task.source_test_case_id.in_(tc_ids))
        )
    else:
        query = query.filter(Task.parent_task_id == task.id)
    return query.all()

# --- Routes ---

@app.route('/')
def index():
    return render_template('landing.html')

@app.route('/projects')
@login_required
def projects_page():
    projects = get_user_projects(current_user.id)

    return render_template(
        'projects.html',
        projects=projects
    )

@app.route('/tasks')
@login_required
def tasks_page():

    now = datetime.utcnow()

    tasks = Task.query.filter_by(
        assignee_id=current_user.id
    ).order_by(
        Task.due_date.asc()
    ).all()

    overdue_tasks = []
    today_tasks = []
    upcoming_tasks = []
    no_due_tasks = []

    for task in tasks:

        if not task.due_date:
            no_due_tasks.append(task)

        elif task.due_date < now and task.status != 'done':
            overdue_tasks.append(task)

        elif task.due_date.date() == now.date():
            today_tasks.append(task)

        else:
            upcoming_tasks.append(task)

    return render_template(
        'tasks.html',
        overdue_tasks=overdue_tasks,
        today_tasks=today_tasks,
        upcoming_tasks=upcoming_tasks,
        no_due_tasks=no_due_tasks,
        now=now
    )

@app.route('/projects/<int:project_id>/tasks', methods=['GET'])
@login_required
def get_project_tasks(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return jsonify({"error": "Forbidden"}), 403
    tasks = Task.query.filter_by(project_id=project_id).all()
    return jsonify([{
        "id": t.id,
        "title": t.title,
        "status": t.status,
        "priority": t.priority,
        "assignee": t.assignee.username if t.assignee else "Unassigned"
    } for t in tasks])

# --- Auth Routes ---

@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'GET':
        return render_template('register.html')

    # 1. Get data from form
    username = request.form.get('username')
    email = request.form.get('email')
    password = request.form.get('password')

    # 2. Check if user already exists
    if User.query.filter_by(username=username).first():
        flash("Username already exists. Please choose another.", "danger")
        return redirect(url_for('register'))

    if User.query.filter_by(email=email).first():
        flash("Email already registered.", "danger")
        return redirect(url_for('register'))

    # 3. Create and save user
    try:
        user = User(username=username, email=email)
        user.set_password(password)
        
        db.session.add(user)
        db.session.commit()
        
        flash("Registration successful! Please log in.", "success")
        return redirect(url_for('login'))
    except Exception as e:
        db.session.rollback()
        flash("An error occurred during registration.", "danger")
        return redirect(url_for('register'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('dashboard'))

    if request.method == 'GET':
        return render_template('login.html')

    username = request.form['username']
    password = request.form['password']
    user = User.query.filter_by(username=username).first()

    if user and user.check_password(password):
        login_user(user)
        return redirect(url_for('dashboard'))

    # Flash the error message and reload the page
    flash("Invalid username or password", "danger")
    return redirect(url_for('login'))


@app.route('/logout')
@login_required
def logout():
    logout_user()
    return redirect(url_for('login')) 

@app.route('/dashboard')
@login_required
def dashboard():
    projects = get_user_projects(current_user.id)

    # Recent tasks from user's projects
    recent_tasks = Task.query.join(Project).filter(
        Project.id.in_([p.id for p in projects])
    ).order_by(
        Task.created_at.desc()
    ).limit(10).all()

    # Stats
    total_projects = len(projects)

    completed_tasks = Task.query.join(Project).filter(
        Project.id.in_([p.id for p in projects]),
        Task.status == 'done'
    ).count()

    pending_tasks = Task.query.join(Project).filter(
        Project.id.in_([p.id for p in projects]),
        Task.status != 'done'
    ).count()

    return render_template(
        'dashboard.html',
        projects=projects,
        recent_tasks=recent_tasks,
        total_projects=total_projects,
        completed_tasks=completed_tasks,
        pending_tasks=pending_tasks
    )

@app.route('/create-project', methods=['GET', 'POST'])
@login_required
def create_project():

    if request.method == 'GET':
        return render_template('create_project.html')

    name = request.form['name']
    description = request.form.get('description')

    if not name.strip():
        return "Project name is required"

    project = Project(
        name=name,
        description=description,
        owner_id=current_user.id
    )

    db.session.add(project)
    db.session.commit()

    # Automatically add owner as project member
    member = ProjectMember(
        project_id=project.id,
        user_id=current_user.id
    )

    db.session.add(member)
    db.session.commit()

    return redirect(url_for('dashboard'))

@app.route('/projects/<int:project_id>/edit', methods=['GET', 'POST'])
@login_required
def edit_project(project_id):

    project = Project.query.get_or_404(project_id)

    # Only owner can edit
    if project.owner_id != current_user.id:
        flash("Access denied.", "danger")

        return redirect(url_for(
            'project_detail',
            project_id=project.id
        ))

    if request.method == 'GET':

        return render_template(
            'edit_project.html',
            project=project
        )

    name = request.form['name']
    description = request.form.get('description')

    if not name.strip():

        flash("Project name is required.", "warning")

        return redirect(url_for(
            'edit_project',
            project_id=project.id
        ))

    project.name = name
    project.description = description

    db.session.commit()

    flash("Project updated successfully.", "success")

    return redirect(url_for(
        'project_detail',
        project_id=project.id
    ))

@app.route('/projects/<int:project_id>')
@login_required
def project_detail(project_id):

    project = Project.query.get_or_404(project_id)

    # Optional security check
    is_member = ProjectMember.query.filter_by(
        project_id=project.id,
        user_id=current_user.id
    ).first()

    if not is_member and project.owner_id != current_user.id:
        return "Access denied", 403

    todo_tasks = Task.query.filter_by(
        project_id=project.id,
        status='todo'
    ).all()

    in_progress_tasks = Task.query.filter_by(
        project_id=project.id,
        status='in_progress'
    ).all()

    done_tasks = Task.query.filter_by(
        project_id=project.id,
        status='done'
    ).all()

    members = User.query.join(ProjectMember).filter(
        ProjectMember.project_id == project.id
    ).all()

    all_project_tasks = todo_tasks + in_progress_tasks + done_tasks
    open_bugs_by_task = {
        t.id: len(_open_bugs_for_task(t))
        for t in all_project_tasks
        if t.task_type != 'bug'
    }

    return render_template(
        'project_detail.html',
        project=project,
        todo_tasks=todo_tasks,
        in_progress_tasks=in_progress_tasks,
        done_tasks=done_tasks,
        members=members,
        open_bugs_by_task=open_bugs_by_task,
        now=datetime.utcnow().replace(tzinfo=None)
    )

@app.route('/projects/<int:project_id>/create-task', methods=['POST'])
@login_required
def create_task(project_id):

    project = Project.query.get_or_404(project_id)

    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    title = request.form['title']
    description = request.form.get('description')

    priority = request.form.get('priority', 'medium')
    if priority not in VALID_TEST_PRIORITIES:
        priority = 'medium'

    task_type = request.form.get('task_type', 'task')
    if task_type not in VALID_TASK_TYPES:
        task_type = 'task'

    severity = request.form.get('severity', 'medium')
    if severity not in VALID_SEVERITIES:
        severity = 'medium'

    assignee_id = request.form.get('assignee_id')

    start_date = request.form.get('start_date')
    due_date = request.form.get('due_date')

    timezone = request.form.get('timezone')  # MUST come from frontend

    parsed_start_date = to_utc(start_date, timezone)
    parsed_due_date = to_utc(due_date, timezone)
    task = Task(
        project_id=project.id,
        title=title,
        description=description,
        priority=priority,
        task_type=task_type,
        severity=severity,
        status='todo',

        assignee_id=int(assignee_id)
        if assignee_id else None,

        created_by=current_user.id,

        start_date=parsed_start_date,
        due_date=parsed_due_date
    )

    db.session.add(task)
    db.session.commit()

    return redirect(url_for(
        'project_detail',
        project_id=project.id
    ))

@app.route('/projects/<int:project_id>/add-member', methods=['POST'])
@login_required
def add_project_member(project_id):

    project = Project.query.get_or_404(project_id)

    # Only owner can add members
    if project.owner_id != current_user.id:
        return "Access denied", 403

    username = request.form['username']

    user = User.query.filter(
        (User.username == username) | (User.email == username)
    ).first()

    if not user:
        flash("User not found", "danger")
        return redirect(url_for(
            'project_detail',
            project_id=project.id
        ))

    # Prevent duplicates
    existing_member = ProjectMember.query.filter_by(
        project_id=project.id,
        user_id=user.id
    ).first()

    if existing_member:
        flash("User is already a member of the project.", "warning")
        return redirect(url_for(
            'project_detail',
            project_id=project.id
        ))

    new_member = ProjectMember(
        project_id=project.id,
        user_id=user.id
    )

    db.session.add(new_member)
    db.session.commit()

    flash("Member added successfully.", "success")
    return redirect(url_for(
        'project_detail',
        project_id=project.id
    ))

@app.route('/tasks/<int:task_id>/move', methods=['POST'])
@login_required
def move_task(task_id):

    task = Task.query.get_or_404(task_id)
    data = request.get_json()

    new_status = data.get('status')

    if new_status not in ['todo', 'in_progress', 'done']:
        return jsonify({"success": False}), 400

    # security check
    project = Project.query.get(task.project_id)

    if not user_has_project_access(project, current_user.id):
        return jsonify({"success": False, "error": "Forbidden"}), 403

    if new_status == 'done':
        linked_tests = TestCase.query.filter_by(task_id=task.id).all()
        unpassed_tests = [tc for tc in linked_tests if tc.status != 'passed']
        open_bugs = _open_bugs_for_task(task)
        reasons = []
        if unpassed_tests:
            reasons.append(f"{len(unpassed_tests)} of {len(linked_tests)} linked test case(s) have not passed verification")
        if open_bugs:
            reasons.append(f"{len(open_bugs)} open bug(s) remain unresolved")
        if reasons:
            return jsonify({
                "success": False,
                "error": "Cannot move to Done: " + "; ".join(reasons) + "."
            }), 400

    task.status = new_status
    task.updated_at = datetime.utcnow()

    db.session.commit()

    return jsonify({"success": True})

@app.route('/tasks/<int:task_id>/edit', methods=['POST'])
@login_required
def edit_task(task_id):

    task = Task.query.get_or_404(task_id)

    project = Project.query.get(task.project_id)

    # permission
    if current_user.id != task.created_by and current_user.id != project.owner_id:
        return "Forbidden", 403

    timezone = request.form.get('timezone')

    task.title = request.form['title']
    task.description = request.form.get('description')
    priority = request.form.get('priority', 'medium')
    task.priority = priority if priority in VALID_TEST_PRIORITIES else 'medium'

    task_type = request.form.get('task_type', task.task_type or 'task')
    if task_type in VALID_TASK_TYPES:
        task.task_type = task_type

    severity = request.form.get('severity', task.severity or 'medium')
    if severity in VALID_SEVERITIES:
        task.severity = severity

    assignee_id = request.form.get('assignee_id')

    task.assignee_id = int(assignee_id) if assignee_id else None

    task.start_date = to_utc(
        request.form.get('start_date'),
        timezone
    )

    task.due_date = to_utc(
        request.form.get('due_date'),
        timezone
    )

    task.updated_at = datetime.utcnow()

    db.session.commit()

    return redirect(url_for(
        'project_detail',
        project_id=project.id
    ))

@app.route('/tasks/<int:task_id>/delete', methods=['POST'])
@login_required
def delete_task(task_id):

    task = Task.query.get_or_404(task_id)

    project = Project.query.get(task.project_id)

    # permission
    if current_user.id != task.created_by and current_user.id != project.owner_id:
        return "Forbidden", 403

    project_id = project.id

    # Detach linked test cases, child bugs, and notifications before deleting task
    for att in task.bug_attachments:
        fp = os.path.join(UPLOAD_FOLDER, att.stored_name)
        if os.path.isfile(fp):
            os.remove(fp)

    TestCase.query.filter_by(task_id=task.id).update({'task_id': None})
    Task.query.filter_by(parent_task_id=task.id).update({'parent_task_id': None})
    Notification.query.filter_by(task_id=task.id).update({'task_id': None})

    db.session.delete(task)
    db.session.commit()

    return redirect(_safe_next_url(url_for(
        'project_detail',
        project_id=project_id
    )))

# --- Test Case Management, Bug Integration, Traceability & Reporting ---

VALID_TEST_PRIORITIES = {'low', 'medium', 'high'}
VALID_TASK_TYPES = {'task', 'story', 'bug'}
VALID_SEVERITIES = {'low', 'medium', 'high', 'critical'}
VALID_TEST_STATUSES = {'untested', 'passed', 'failed', 'blocked'}
VALID_EXECUTION_RESULTS = {'passed', 'failed', 'blocked'}

def _summarize_test_cases(all_cases, status_filter):
    total_count = len(all_cases)
    passed_count = sum(1 for tc in all_cases if tc.status == 'passed')
    failed_count = sum(1 for tc in all_cases if tc.status == 'failed')
    blocked_count = sum(1 for tc in all_cases if tc.status == 'blocked')
    untested_count = sum(1 for tc in all_cases if tc.status == 'untested')
    pass_rate = round((passed_count / total_count) * 100) if total_count else 0

    filtered_cases = all_cases
    if status_filter in VALID_TEST_STATUSES:
        filtered_cases = [tc for tc in filtered_cases if tc.status == status_filter]
    else:
        status_filter = 'all'

    return {
        'filtered_cases': filtered_cases,
        'status_filter': status_filter,
        'total_count': total_count,
        'passed_count': passed_count,
        'failed_count': failed_count,
        'blocked_count': blocked_count,
        'untested_count': untested_count,
        'pass_rate': pass_rate,
    }

@app.route('/notifications/mark-read', methods=['POST'])
@login_required
def mark_notifications_read():
    Notification.query.filter_by(user_id=current_user.id, is_read=False).update({'is_read': True})
    db.session.commit()
    return redirect(_safe_next_url(request.referrer or url_for('dashboard')))

@app.route('/attachments/<int:attachment_id>')
@login_required
def serve_attachment(attachment_id):
    attachment = TestAttachment.query.get_or_404(attachment_id)
    execution = TestExecution.query.get_or_404(attachment.execution_id)
    test_case = TestCase.query.get_or_404(execution.test_case_id)
    project = Project.query.get_or_404(test_case.project_id)

    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    file_path = os.path.join(UPLOAD_FOLDER, attachment.stored_name)
    if not os.path.isfile(file_path):
        return "File not found", 404

    as_download = request.args.get('download') == '1'
    return send_file(
        file_path,
        mimetype=attachment.content_type or 'application/octet-stream',
        as_attachment=as_download,
        download_name=attachment.original_name,
    )

@app.route('/projects/<int:project_id>/test-cases')
@login_required
def project_test_cases(project_id):
    project = Project.query.get_or_404(project_id)

    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    status_filter = request.args.get('status', 'all')
    task_id_filter = request.args.get('task_id', type=int)
    module_filter = (request.args.get('module') or '').strip()

    all_cases = TestCase.query.filter_by(
        project_id=project.id
    ).order_by(TestCase.created_at.desc()).all()

    summary = _summarize_test_cases(all_cases, status_filter)
    filtered_cases = summary['filtered_cases']

    filtered_task = None
    if task_id_filter:
        filtered_task = Task.query.filter_by(id=task_id_filter, project_id=project.id).first()
        if filtered_task:
            filtered_cases = [tc for tc in filtered_cases if tc.task_id == filtered_task.id]

    if module_filter:
        filtered_cases = [tc for tc in filtered_cases if (tc.module or 'General') == module_filter]

    modules = sorted({(tc.module or 'General') for tc in all_cases})
    flakiness_map = {tc.id: _compute_flakiness(tc) for tc in all_cases}
    flaky_count = sum(1 for info in flakiness_map.values() if info['is_flaky'])

    linked_bugs_map = defaultdict(list)
    for bug in Task.query.filter_by(project_id=project.id, task_type='bug').order_by(Task.created_at.desc()).all():
        if bug.source_test_case_id:
            linked_bugs_map[bug.source_test_case_id].append(bug)

    tasks = Task.query.filter_by(project_id=project.id).order_by(Task.created_at.desc()).all()
    requirements = Requirement.query.filter_by(project_id=project.id).order_by(Requirement.id.asc()).all()
    members = User.query.join(ProjectMember).filter(ProjectMember.project_id == project.id).all()

    return render_template(
        'test_cases.html',
        project=project,
        test_cases=filtered_cases,
        tasks=tasks,
        requirements=requirements,
        members=members,
        modules=modules,
        module_filter=module_filter,
        flakiness_map=flakiness_map,
        flaky_count=flaky_count,
        linked_bugs_map=linked_bugs_map,
        status_filter=summary['status_filter'],
        filtered_task=filtered_task,
        total_count=summary['total_count'],
        passed_count=summary['passed_count'],
        failed_count=summary['failed_count'],
        blocked_count=summary['blocked_count'],
        untested_count=summary['untested_count'],
        pass_rate=summary['pass_rate']
    )

@app.route('/projects/<int:project_id>/test-cases/create', methods=['POST'])
@login_required
def create_test_case(project_id):
    project = Project.query.get_or_404(project_id)

    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    title = (request.form.get('title') or '').strip()
    module = (request.form.get('module') or '').strip() or 'General'
    preconditions = (request.form.get('preconditions') or '').strip()
    steps = (request.form.get('steps') or '').strip()
    expected_result = (request.form.get('expected_result') or '').strip()
    priority = request.form.get('priority', 'medium')
    raw_task_id = request.form.get('task_id')
    raw_req_id = request.form.get('requirement_id')

    if not title or not expected_result:
        flash("Title and expected result are required.", "warning")
        return redirect(_safe_next_url(url_for('project_test_cases', project_id=project.id)))

    if priority not in VALID_TEST_PRIORITIES:
        priority = 'medium'

    linked_task_id = _resolve_project_task_id(project.id, raw_task_id)
    linked_req_id = _resolve_project_requirement_id(project.id, raw_req_id)

    test_case = TestCase(
        project_id=project.id,
        task_id=linked_task_id,
        requirement_id=linked_req_id,
        title=title,
        module=module[:80],
        preconditions=preconditions,
        steps=steps,
        expected_result=expected_result,
        priority=priority,
        status='untested',
        created_by=current_user.id
    )

    db.session.add(test_case)
    db.session.commit()

    flash("Test case created.", "success")
    return redirect(_safe_next_url(url_for('project_test_cases', project_id=project.id)))

@app.route('/test-cases/<int:tc_id>/verify', methods=['POST'])
@login_required
def verify_test_case(tc_id):
    test_case = TestCase.query.get_or_404(tc_id)
    project = Project.query.get_or_404(test_case.project_id)

    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    result = request.form.get('result')
    actual_result = (request.form.get('actual_result') or '').strip()

    if result not in VALID_EXECUTION_RESULTS:
        flash("Select a valid verification result.", "warning")
        return redirect(url_for('project_test_cases', project_id=project.id))

    now = datetime.utcnow()
    test_case.status = result
    test_case.verified_by = current_user.id
    test_case.verified_at = now
    test_case.updated_at = now

    execution = TestExecution(
        test_case_id=test_case.id,
        executed_by=current_user.id,
        result=result,
        actual_result=actual_result,
        executed_at=now
    )

    db.session.add(execution)
    db.session.flush()

    # Handle screenshot / video / log file attachments
    for item in _save_uploaded_attachments(request.files.getlist('attachments')):
        db.session.add(TestAttachment(
            execution_id=execution.id,
            stored_name=item['stored_name'],
            original_name=item['original_name'],
            content_type=item['content_type'],
            file_size=item['file_size'],
            uploaded_at=now,
        ))

    extra_notice = ""
    # Auto-reopen linked task when a test fails and notify assignee
    if result == 'failed' and test_case.task_id:
        linked_task = db.session.get(Task, test_case.task_id)
        if linked_task:
            reopened = False
            if linked_task.status == 'done':
                linked_task.status = 'in_progress'
                linked_task.updated_at = now
                reopened = True

            recipient_id = linked_task.assignee_id or linked_task.created_by
            if recipient_id:
                msg = (
                    f"Test '{test_case.title}' failed; task '{linked_task.title}' was reopened."
                    if reopened else
                    f"Test '{test_case.title}' failed on task '{linked_task.title}'."
                )
                db.session.add(Notification(
                    user_id=recipient_id,
                    project_id=project.id,
                    task_id=linked_task.id,
                    test_case_id=test_case.id,
                    message=msg[:300],
                    created_at=now,
                ))
            extra_notice = (
                f" Linked task '{linked_task.title}' was reopened and its assignee was notified."
                if reopened else
                f" Assignee notified on '{linked_task.title}'."
            )

    db.session.commit()

    flash(
        f"Test case marked as {result}.{extra_notice}",
        "success" if result == 'passed' else "warning"
    )
    return redirect(_safe_next_url(url_for('project_test_cases', project_id=project.id)))

@app.route('/test-cases/<int:tc_id>/create-bug', methods=['POST'])
@login_required
def create_bug_from_test_case(tc_id):
    test_case = TestCase.query.get_or_404(tc_id)
    project = Project.query.get_or_404(test_case.project_id)

    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    latest_failed = next((e for e in test_case.executions if e.result == 'failed'), None)
    latest_exec = latest_failed or (test_case.executions[0] if test_case.executions else None)
    actual_text = (latest_exec.actual_result if latest_exec and latest_exec.actual_result else "Not recorded")

    severity = request.form.get('severity')
    if severity not in VALID_SEVERITIES:
        severity = 'high' if test_case.priority == 'high' else 'medium'

    priority = request.form.get('priority')
    if priority not in VALID_TEST_PRIORITIES:
        priority = test_case.priority if test_case.priority in VALID_TEST_PRIORITIES else 'medium'

    assignee_id = request.form.get('assignee_id')
    if assignee_id:
        try:
            assignee_val = int(assignee_id)
        except ValueError:
            assignee_val = None
    elif test_case.task and test_case.task.assignee_id:
        assignee_val = test_case.task.assignee_id
    else:
        assignee_val = None

    title = (request.form.get('title') or '').strip() or f"Bug: {test_case.title}"
    module_name = test_case.module or 'General'
    steps_text = test_case.steps or 'No steps listed'
    description = _format_bug_description(
        module=module_name,
        environment='',
        steps=steps_text,
        expected=test_case.expected_result,
        actual=actual_text,
        source_tc=test_case,
    )

    bug_task = Task(
        project_id=project.id,
        title=title[:150],
        description=description,
        status='todo',
        priority=priority,
        task_type='bug',
        severity=severity,
        module=module_name[:80],
        steps_to_reproduce=steps_text,
        expected_result=test_case.expected_result,
        actual_result=actual_text,
        assignee_id=assignee_val,
        created_by=current_user.id,
        source_test_case_id=test_case.id,
        parent_task_id=test_case.task_id,
    )

    db.session.add(bug_task)
    db.session.commit()

    flash(f"Bug created on Kanban board: {bug_task.title}", "success")
    return redirect(_safe_next_url(url_for('project_test_cases', project_id=project.id)))

@app.route('/test-cases/<int:tc_id>/edit', methods=['POST'])
@login_required
def edit_test_case(tc_id):
    test_case = TestCase.query.get_or_404(tc_id)
    project = Project.query.get_or_404(test_case.project_id)

    if current_user.id != test_case.created_by and current_user.id != project.owner_id:
        return "Forbidden", 403

    title = (request.form.get('title') or '').strip()
    module = (request.form.get('module') or '').strip() or 'General'
    preconditions = (request.form.get('preconditions') or '').strip()
    steps = (request.form.get('steps') or '').strip()
    expected_result = (request.form.get('expected_result') or '').strip()
    priority = request.form.get('priority', 'medium')
    raw_task_id = request.form.get('task_id')
    raw_req_id = request.form.get('requirement_id')
    reset_status = request.form.get('reset_status') == 'on'

    if not title or not expected_result:
        flash("Title and expected result are required.", "warning")
        return redirect(url_for('project_test_cases', project_id=project.id))

    if priority not in VALID_TEST_PRIORITIES:
        priority = 'medium'

    linked_task_id = _resolve_project_task_id(project.id, raw_task_id)
    linked_req_id = _resolve_project_requirement_id(project.id, raw_req_id)

    test_case.title = title
    test_case.module = module[:80]
    test_case.preconditions = preconditions
    test_case.steps = steps
    test_case.expected_result = expected_result
    test_case.priority = priority
    test_case.task_id = linked_task_id
    test_case.requirement_id = linked_req_id
    test_case.updated_at = datetime.utcnow()

    if reset_status:
        test_case.status = 'untested'
        test_case.verified_by = None
        test_case.verified_at = None

    db.session.commit()

    flash("Test case updated.", "success")
    return redirect(_safe_next_url(url_for('project_test_cases', project_id=project.id)))

@app.route('/test-cases/<int:tc_id>/delete', methods=['POST'])
@login_required
def delete_test_case(tc_id):
    test_case = TestCase.query.get_or_404(tc_id)
    project = Project.query.get_or_404(test_case.project_id)

    if current_user.id != test_case.created_by and current_user.id != project.owner_id:
        return "Forbidden", 403

    # Remove stored attachment files on disk and detach bugs/notifications
    for exc in test_case.executions:
        for att in exc.attachments:
            fp = os.path.join(UPLOAD_FOLDER, att.stored_name)
            if os.path.isfile(fp):
                os.remove(fp)

    Task.query.filter_by(source_test_case_id=test_case.id).update({'source_test_case_id': None})
    Notification.query.filter_by(test_case_id=test_case.id).update({'test_case_id': None})

    db.session.delete(test_case)
    db.session.commit()

    flash("Test case deleted.", "success")
    return redirect(_safe_next_url(url_for('project_test_cases', project_id=project.id)))

# --- Import / Export Test Cases (CSV & Excel) ---

TEST_EXPORT_HEADERS = [
    'id', 'title', 'module', 'priority', 'status',
    'requirement_code', 'task_title', 'preconditions', 'steps',
    'expected_result', 'last_verified_by', 'last_verified_at'
]

def _test_case_export_rows(project_id):
    cases = TestCase.query.filter_by(project_id=project_id).order_by(TestCase.id.asc()).all()
    rows = []
    for tc in cases:
        rows.append([
            tc.id,
            tc.title,
            tc.module or 'General',
            tc.priority,
            tc.status,
            tc.requirement.code if tc.requirement else '',
            tc.task.title if tc.task else '',
            tc.preconditions or '',
            tc.steps or '',
            tc.expected_result or '',
            tc.verifier.username if tc.verifier else '',
            tc.verified_at.strftime('%Y-%m-%d %H:%M') if tc.verified_at else '',
        ])
    return rows

@app.route('/projects/<int:project_id>/test-cases/export.csv')
@login_required
def export_test_cases_csv(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(TEST_EXPORT_HEADERS)
    for row in _test_case_export_rows(project.id):
        writer.writerow(row)

    buf = io.BytesIO(output.getvalue().encode('utf-8-sig'))
    return send_file(
        buf,
        mimetype='text/csv',
        as_attachment=True,
        download_name=f'project_{project.id}_test_cases.csv',
    )

@app.route('/projects/<int:project_id>/test-cases/export.xlsx')
@login_required
def export_test_cases_xlsx(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Test Cases"
    ws.append(TEST_EXPORT_HEADERS)
    for row in _test_case_export_rows(project.id):
        ws.append(row)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'project_{project.id}_test_cases.xlsx',
    )

@app.route('/projects/<int:project_id>/test-cases/import', methods=['POST'])
@login_required
def import_test_cases(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    upload = request.files.get('file')
    if not upload or not upload.filename:
        flash("Choose a CSV or Excel (.xlsx) file to import.", "warning")
        return redirect(url_for('project_test_cases', project_id=project.id))

    filename = upload.filename.lower()
    raw_rows = []
    try:
        if filename.endswith('.csv'):
            text_stream = io.StringIO(upload.read().decode('utf-8-sig', errors='replace'))
            reader = csv.DictReader(text_stream)
            for r in reader:
                raw_rows.append({(k or '').strip().lower(): (v or '').strip() for k, v in r.items()})
        elif filename.endswith('.xlsx'):
            wb = openpyxl.load_workbook(io.BytesIO(upload.read()), read_only=True, data_only=True)
            ws = wb.active
            rows_iter = ws.iter_rows(values_only=True)
            headers = [str(h or '').strip().lower() for h in next(rows_iter, [])]
            for row_vals in rows_iter:
                row_dict = {}
                for idx, header in enumerate(headers):
                    if header:
                        val = row_vals[idx] if idx < len(row_vals) else ''
                        row_dict[header] = '' if val is None else str(val).strip()
                raw_rows.append(row_dict)
        else:
            flash("Unsupported format. Please upload a .csv or .xlsx file.", "warning")
            return redirect(url_for('project_test_cases', project_id=project.id))
    except Exception:
        flash("Could not parse the uploaded file.", "danger")
        return redirect(url_for('project_test_cases', project_id=project.id))

    task_by_title = {t.title.strip().lower(): t.id for t in Task.query.filter_by(project_id=project.id).all()}
    req_by_code = {r.code.strip().lower(): r.id for r in Requirement.query.filter_by(project_id=project.id).all()}

    imported = 0
    skipped = 0
    for row in raw_rows:
        title = row.get('title', '').strip()
        expected = row.get('expected_result', '').strip()
        if not title or not expected:
            skipped += 1
            continue

        priority = row.get('priority', 'medium').lower()
        if priority not in VALID_TEST_PRIORITIES:
            priority = 'medium'

        module = (row.get('module') or 'General').strip()[:80] or 'General'
        task_id = task_by_title.get(row.get('task_title', '').lower())
        req_id = req_by_code.get(row.get('requirement_code', '').lower())

        db.session.add(TestCase(
            project_id=project.id,
            task_id=task_id,
            requirement_id=req_id,
            title=title[:150],
            module=module,
            preconditions=row.get('preconditions', ''),
            steps=row.get('steps', ''),
            expected_result=expected,
            priority=priority,
            status='untested',
            created_by=current_user.id,
        ))
        imported += 1

    db.session.commit()
    flash(f"Imported {imported} test case(s)" + (f" ({skipped} skipped)." if skipped else "."), "success" if imported else "warning")
    return redirect(url_for('project_test_cases', project_id=project.id))

# --- Traceability & Coverage Routes ---

@app.route('/projects/<int:project_id>/traceability')
@login_required
def project_traceability(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    requirements = Requirement.query.filter_by(project_id=project.id).order_by(Requirement.id.asc()).all()
    all_cases = TestCase.query.filter_by(project_id=project.id).order_by(TestCase.id.asc()).all()
    all_tasks = Task.query.filter_by(project_id=project.id).order_by(Task.created_at.desc()).all()
    non_bug_tasks = [t for t in all_tasks if t.task_type != 'bug']

    req_rows = []
    uncovered_reqs = 0
    for req in requirements:
        linked = req.test_cases
        passed = sum(1 for tc in linked if tc.status == 'passed')
        failed = sum(1 for tc in linked if tc.status == 'failed')
        blocked = sum(1 for tc in linked if tc.status == 'blocked')
        untested = sum(1 for tc in linked if tc.status == 'untested')
        if not linked:
            uncovered_reqs += 1
        req_rows.append({
            'req': req,
            'test_cases': linked,
            'total': len(linked),
            'passed': passed,
            'failed': failed,
            'blocked': blocked,
            'untested': untested,
        })

    uncovered_tasks = [t for t in non_bug_tasks if not t.test_cases]
    covered_task_count = len(non_bug_tasks) - len(uncovered_tasks)
    task_coverage_pct = round((covered_task_count / len(non_bug_tasks)) * 100) if non_bug_tasks else 0
    req_coverage_pct = round(((len(requirements) - uncovered_reqs) / len(requirements)) * 100) if requirements else 0

    flaky_tests = []
    for tc in all_cases:
        flaky_info = _compute_flakiness(tc)
        if flaky_info['is_flaky']:
            flaky_tests.append({'tc': tc, **flaky_info})

    return render_template(
        'traceability.html',
        project=project,
        req_rows=req_rows,
        uncovered_reqs=uncovered_reqs,
        req_coverage_pct=req_coverage_pct,
        non_bug_tasks=non_bug_tasks,
        uncovered_tasks=uncovered_tasks,
        covered_task_count=covered_task_count,
        task_coverage_pct=task_coverage_pct,
        flaky_tests=flaky_tests,
    )

@app.route('/projects/<int:project_id>/requirements/create', methods=['POST'])
@login_required
def create_requirement(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    code = (request.form.get('code') or '').strip().upper()
    title = (request.form.get('title') or '').strip()
    description = (request.form.get('description') or '').strip()
    priority = request.form.get('priority', 'medium')
    if priority not in VALID_TEST_PRIORITIES:
        priority = 'medium'

    if not title:
        flash("Requirement title is required.", "warning")
        return redirect(url_for('project_traceability', project_id=project.id))

    if not code:
        next_num = Requirement.query.filter_by(project_id=project.id).count() + 1
        code = f"REQ-{next_num}"

    db.session.add(Requirement(
        project_id=project.id,
        code=code[:32],
        title=title[:180],
        description=description,
        priority=priority,
        created_by=current_user.id,
    ))
    db.session.commit()

    flash(f"Requirement {code} added.", "success")
    return redirect(url_for('project_traceability', project_id=project.id))

@app.route('/requirements/<int:req_id>/delete', methods=['POST'])
@login_required
def delete_requirement(req_id):
    req = Requirement.query.get_or_404(req_id)
    project = Project.query.get_or_404(req.project_id)
    if current_user.id != req.created_by and current_user.id != project.owner_id:
        return "Forbidden", 403

    TestCase.query.filter_by(requirement_id=req.id).update({'requirement_id': None})
    db.session.delete(req)
    db.session.commit()

    flash("Requirement deleted.", "success")
    return redirect(url_for('project_traceability', project_id=project.id))

# --- Reporting, Release Readiness & Sign-off Export ---

def _build_project_report(project):
    all_cases = TestCase.query.filter_by(project_id=project.id).all()
    summary = _summarize_test_cases(all_cases, 'all')

    high_priority_failures = sum(
        1 for tc in all_cases if tc.status == 'failed' and tc.priority == 'high'
    )
    open_bugs = Task.query.filter_by(
        project_id=project.id,
        task_type='bug'
    ).filter(Task.status != 'done').order_by(Task.created_at.desc()).all()

    flaky_count = sum(1 for tc in all_cases if _compute_flakiness(tc)['is_flaky'])

    # Release readiness calculation
    total = summary['total_count']
    passed = summary['passed_count']
    failed = summary['failed_count']
    blocked = summary['blocked_count']
    untested = summary['untested_count']
    pass_rate = summary['pass_rate']
    open_bugs_count = len(open_bugs)

    if total == 0:
        readiness_status = 'Not ready'
        readiness_level = 'warning'
        readiness_summary = "No test cases defined yet. Not ready."
    elif failed == 0 and blocked == 0 and untested == 0 and open_bugs_count == 0:
        readiness_status = 'Ready'
        readiness_level = 'ready'
        readiness_summary = f"100% passed ({passed}/{total}), 0 blocked, 0 open bugs. Ready for release."
    else:
        readiness_status = 'Not ready'
        readiness_level = 'blocked'
        parts = [f"{pass_rate}% passed"]
        if blocked:
            parts.append(f"{blocked} blocked")
        if high_priority_failures:
            parts.append(f"{high_priority_failures} high-priority failure(s)")
        elif failed:
            parts.append(f"{failed} failed")
        if untested:
            parts.append(f"{untested} untested")
        if open_bugs_count:
            parts.append(f"{open_bugs_count} open bug(s)")
        readiness_summary = ", ".join(parts) + ". Not ready."

    # Execution history across project
    executions = (
        TestExecution.query
        .join(TestCase, TestExecution.test_case_id == TestCase.id)
        .filter(TestCase.project_id == project.id)
        .order_by(TestExecution.executed_at.asc())
        .all()
    )

    # Pass-rate trend by day
    daily_buckets = defaultdict(lambda: {'total': 0, 'passed': 0, 'failed': 0, 'blocked': 0})
    for exc in executions:
        day_key = exc.executed_at.strftime('%Y-%m-%d')
        daily_buckets[day_key]['total'] += 1
        if exc.result in ('passed', 'failed', 'blocked'):
            daily_buckets[day_key][exc.result] += 1

    trend_points = []
    for day_key in sorted(daily_buckets.keys())[-14:]:
        b = daily_buckets[day_key]
        rate = round((b['passed'] / b['total']) * 100) if b['total'] else 0
        trend_points.append({
            'date': day_key,
            'label': datetime.strptime(day_key, '%Y-%m-%d').strftime('%d %b'),
            'total': b['total'],
            'passed': b['passed'],
            'rate': rate,
        })

    # Tester productivity
    tester_stats_map = defaultdict(lambda: {'username': '', 'total': 0, 'passed': 0, 'failed': 0, 'blocked': 0})
    for exc in executions:
        uname = exc.executor.username if exc.executor else 'Unknown'
        row = tester_stats_map[uname]
        row['username'] = uname
        row['total'] += 1
        if exc.result in ('passed', 'failed', 'blocked'):
            row[exc.result] += 1
    tester_stats = sorted(tester_stats_map.values(), key=lambda x: x['total'], reverse=True)
    for ts in tester_stats:
        ts['pass_rate'] = round((ts['passed'] / ts['total']) * 100) if ts['total'] else 0

    # Module failure hotspots & most-failing test cases
    module_map = defaultdict(lambda: {'module': '', 'test_count': 0, 'current_failed': 0, 'total_failures': 0, 'executions': 0})
    most_failing = []
    for tc in all_cases:
        mod_name = tc.module or 'General'
        m = module_map[mod_name]
        m['module'] = mod_name
        m['test_count'] += 1
        if tc.status == 'failed':
            m['current_failed'] += 1
        fail_runs = sum(1 for e in tc.executions if e.result == 'failed')
        m['total_failures'] += fail_runs
        m['executions'] += len(tc.executions)
        if fail_runs > 0 or tc.status == 'failed':
            most_failing.append({
                'tc': tc,
                'fail_runs': fail_runs,
                'total_runs': len(tc.executions),
            })

    module_hotspots = sorted(
        module_map.values(),
        key=lambda x: (x['total_failures'], x['current_failed']),
        reverse=True,
    )
    most_failing.sort(key=lambda x: (x['fail_runs'], x['tc'].status == 'failed'), reverse=True)

    return {
        **summary,
        'all_cases': all_cases,
        'high_priority_failures': high_priority_failures,
        'open_bugs': open_bugs,
        'open_bugs_count': open_bugs_count,
        'flaky_count': flaky_count,
        'readiness_status': readiness_status,
        'readiness_level': readiness_level,
        'readiness_summary': readiness_summary,
        'trend_points': trend_points,
        'tester_stats': tester_stats,
        'module_hotspots': module_hotspots,
        'most_failing': most_failing[:10],
        'total_executions': len(executions),
    }

@app.route('/projects/<int:project_id>/reports')
@login_required
def project_reports(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    report = _build_project_report(project)
    signoffs = ReleaseSignoff.query.filter_by(project_id=project.id).order_by(ReleaseSignoff.signed_at.desc()).all()

    return render_template(
        'reports.html',
        project=project,
        report=report,
        signoffs=signoffs,
    )

@app.route('/projects/<int:project_id>/reports/signoff', methods=['POST'])
@login_required
def create_release_signoff(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    release_name = (request.form.get('release_name') or '').strip()
    notes = (request.form.get('notes') or '').strip()
    if not release_name:
        flash("Release name or version is required for sign-off.", "warning")
        return redirect(url_for('project_reports', project_id=project.id))

    report = _build_project_report(project)
    signoff = ReleaseSignoff(
        project_id=project.id,
        release_name=release_name[:80],
        notes=notes,
        readiness_status=report['readiness_status'],
        total_tests=report['total_count'],
        passed_tests=report['passed_count'],
        failed_tests=report['failed_count'],
        blocked_tests=report['blocked_count'],
        open_bugs=report['open_bugs_count'],
        signed_by=current_user.id,
    )
    db.session.add(signoff)
    db.session.commit()

    flash(f"Release sign-off recorded for {release_name}.", "success")
    return redirect(url_for('project_reports', project_id=project.id))

@app.route('/projects/<int:project_id>/reports/export.csv')
@login_required
def export_report_csv(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    report = _build_project_report(project)
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['Velocity V&V Release Summary Report', project.name])
    writer.writerow(['Readiness Status', report['readiness_status']])
    writer.writerow(['Readiness Summary', report['readiness_summary']])
    writer.writerow(['Total Tests', report['total_count'], 'Passed', report['passed_count'], 'Failed', report['failed_count'], 'Blocked', report['blocked_count'], 'Untested', report['untested_count'], 'Open Bugs', report['open_bugs_count']])
    writer.writerow([])
    writer.writerow(['Module Hotspots'])
    writer.writerow(['Module', 'Tests', 'Current Failed', 'Total Failure Runs', 'Executions'])
    for m in report['module_hotspots']:
        writer.writerow([m['module'], m['test_count'], m['current_failed'], m['total_failures'], m['executions']])
    writer.writerow([])
    writer.writerow(['Tester Productivity'])
    writer.writerow(['Tester', 'Executions', 'Passed', 'Failed', 'Blocked', 'Pass Rate %'])
    for t in report['tester_stats']:
        writer.writerow([t['username'], t['total'], t['passed'], t['failed'], t['blocked'], t['pass_rate']])
    writer.writerow([])
    writer.writerow(['Test Cases'])
    writer.writerow(TEST_EXPORT_HEADERS)
    for row in _test_case_export_rows(project.id):
        writer.writerow(row)

    buf = io.BytesIO(output.getvalue().encode('utf-8-sig'))
    return send_file(
        buf,
        mimetype='text/csv',
        as_attachment=True,
        download_name=f'project_{project.id}_vv_report.csv',
    )

def _pdf_safe(text_val):
    cleaned = (text_val or '').replace('—', '-').replace('–', '-').replace('·', '|').replace('→', '->')
    return cleaned.encode('latin-1', 'replace').decode('latin-1')

@app.route('/projects/<int:project_id>/reports/export.pdf')
@login_required
def export_report_pdf(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    report = _build_project_report(project)
    signoffs = ReleaseSignoff.query.filter_by(project_id=project.id).order_by(ReleaseSignoff.signed_at.desc()).limit(5).all()

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(pdf.epw, 10, _pdf_safe(f"Velocity V&V Summary Report - {project.name}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(pdf.epw, 6, _pdf_safe(f"Generated: {datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')} by {current_user.username}"), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(pdf.epw, 8, _pdf_safe(f"Release Readiness: {report['readiness_status']}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.multi_cell(pdf.epw, 6, _pdf_safe(report['readiness_summary']), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(pdf.epw, 7, "Summary Metrics", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 10)
    pdf.multi_cell(pdf.epw, 6, _pdf_safe(
        f"Total Tests: {report['total_count']} | Passed: {report['passed_count']} ({report['pass_rate']}%) | "
        f"Failed: {report['failed_count']} | Blocked: {report['blocked_count']} | Untested: {report['untested_count']}"
    ), new_x="LMARGIN", new_y="NEXT")
    pdf.multi_cell(pdf.epw, 6, _pdf_safe(
        f"Open Bugs: {report['open_bugs_count']} | Flaky Tests: {report['flaky_count']} | Total Executions: {report['total_executions']}"
    ), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    if report['module_hotspots']:
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(pdf.epw, 7, "Module Failure Hotspots", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 10)
        for m in report['module_hotspots']:
            pdf.multi_cell(pdf.epw, 6, _pdf_safe(
                f"- {m['module']}: {m['test_count']} tests, {m['current_failed']} currently failed, {m['total_failures']} total failure runs"
            ), new_x="LMARGIN", new_y="NEXT")
        pdf.ln(3)

    if report['tester_stats']:
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(pdf.epw, 7, "Tester Productivity", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 10)
        for t in report['tester_stats']:
            pdf.multi_cell(pdf.epw, 6, _pdf_safe(
                f"- {t['username']}: {t['total']} runs ({t['passed']} passed, {t['failed']} failed, {t['blocked']} blocked - {t['pass_rate']}%)"
            ), new_x="LMARGIN", new_y="NEXT")
        pdf.ln(3)

    if signoffs:
        pdf.set_font("Helvetica", "B", 11)
        pdf.cell(pdf.epw, 7, "Recent Sign-offs", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 10)
        for s in signoffs:
            pdf.multi_cell(pdf.epw, 6, _pdf_safe(
                f"- {s.release_name} [{s.readiness_status}] signed by {s.signer.username} on {s.signed_at.strftime('%Y-%m-%d %H:%M UTC')}"
                + (f" - {s.notes}" if s.notes else "")
            ), new_x="LMARGIN", new_y="NEXT")
        pdf.ln(3)

    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(pdf.epw, 7, "Test Cases", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    for tc in report['all_cases']:
        pdf.multi_cell(pdf.epw, 5, _pdf_safe(
            f"TC-{tc.id} [{tc.status.upper()}] ({tc.module or 'General'} / {tc.priority}) - {tc.title}"
        ), new_x="LMARGIN", new_y="NEXT")

    pdf_bytes = bytes(pdf.output())
    return send_file(
        io.BytesIO(pdf_bytes),
        mimetype='application/pdf',
        as_attachment=True,
        download_name=f'project_{project.id}_vv_report.pdf',
    )

# --- Dedicated Bug Reporting & Excel Export Routes ---

VALID_BUG_STATUS_FILTERS = {'all', 'open', 'todo', 'in_progress', 'done'}

@app.route('/projects/<int:project_id>/bugs')
@login_required
def project_bugs(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    status_filter = request.args.get('status', 'all')
    if status_filter not in VALID_BUG_STATUS_FILTERS:
        status_filter = 'all'

    severity_filter = request.args.get('severity', 'all')
    if severity_filter not in VALID_SEVERITIES:
        severity_filter = 'all'

    module_filter = (request.args.get('module') or '').strip()

    all_bugs = Task.query.filter_by(
        project_id=project.id,
        task_type='bug'
    ).order_by(Task.created_at.desc()).all()

    total_bugs = len(all_bugs)
    open_bugs = sum(1 for b in all_bugs if b.status != 'done')
    resolved_bugs = sum(1 for b in all_bugs if b.status == 'done')
    critical_high_bugs = sum(1 for b in all_bugs if b.status != 'done' and (b.severity or 'medium') in ('critical', 'high'))

    filtered_bugs = all_bugs
    if status_filter == 'open':
        filtered_bugs = [b for b in filtered_bugs if b.status != 'done']
    elif status_filter in ('todo', 'in_progress', 'done'):
        filtered_bugs = [b for b in filtered_bugs if b.status == status_filter]

    if severity_filter in VALID_SEVERITIES:
        filtered_bugs = [b for b in filtered_bugs if (b.severity or 'medium') == severity_filter]

    if module_filter:
        filtered_bugs = [b for b in filtered_bugs if (b.module or 'General') == module_filter]

    modules = sorted({(b.module or 'General') for b in all_bugs})
    non_bug_tasks = Task.query.filter_by(project_id=project.id).filter(Task.task_type != 'bug').order_by(Task.created_at.desc()).all()
    test_cases = TestCase.query.filter_by(project_id=project.id).order_by(TestCase.id.desc()).all()
    members = User.query.join(ProjectMember).filter(ProjectMember.project_id == project.id).all()

    return render_template(
        'bugs.html',
        project=project,
        bugs=filtered_bugs,
        tasks=non_bug_tasks,
        test_cases=test_cases,
        members=members,
        modules=modules,
        status_filter=status_filter,
        severity_filter=severity_filter,
        module_filter=module_filter,
        total_bugs=total_bugs,
        open_bugs=open_bugs,
        resolved_bugs=resolved_bugs,
        critical_high_bugs=critical_high_bugs,
    )

@app.route('/projects/<int:project_id>/bugs/create', methods=['POST'])
@login_required
def create_bug_report(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    title = (request.form.get('title') or '').strip()
    if not title:
        flash("Bug title is required.", "warning")
        return redirect(url_for('project_bugs', project_id=project.id))

    module = (request.form.get('module') or '').strip() or 'General'
    environment = (request.form.get('environment') or '').strip()
    steps = (request.form.get('steps_to_reproduce') or '').strip()
    expected = (request.form.get('expected_result') or '').strip()
    actual = (request.form.get('actual_result') or '').strip()

    severity = request.form.get('severity', 'medium')
    if severity not in VALID_SEVERITIES:
        severity = 'medium'

    priority = request.form.get('priority', 'medium')
    if priority not in VALID_TEST_PRIORITIES:
        priority = 'medium'

    raw_assignee = request.form.get('assignee_id')
    assignee_val = None
    if raw_assignee:
        try:
            assignee_val = int(raw_assignee)
        except ValueError:
            assignee_val = None

    parent_task_id = _resolve_project_task_id(project.id, request.form.get('parent_task_id'))
    source_tc_id = _resolve_project_test_case_id(project.id, request.form.get('source_test_case_id'))
    source_tc = db.session.get(TestCase, source_tc_id) if source_tc_id else None

    description = _format_bug_description(module, environment, steps, expected, actual, source_tc=source_tc)
    now = datetime.utcnow()

    bug = Task(
        project_id=project.id,
        title=title[:150],
        description=description,
        status='todo',
        priority=priority,
        task_type='bug',
        severity=severity,
        module=module[:80],
        environment=environment[:120],
        steps_to_reproduce=steps,
        expected_result=expected,
        actual_result=actual,
        assignee_id=assignee_val,
        created_by=current_user.id,
        parent_task_id=parent_task_id,
        source_test_case_id=source_tc_id,
        created_at=now,
        updated_at=now,
    )
    db.session.add(bug)
    db.session.flush()

    for item in _save_uploaded_attachments(request.files.getlist('attachments')):
        db.session.add(BugAttachment(
            task_id=bug.id,
            stored_name=item['stored_name'],
            original_name=item['original_name'],
            content_type=item['content_type'],
            file_size=item['file_size'],
            uploaded_at=now,
        ))

    if assignee_val and assignee_val != current_user.id:
        db.session.add(Notification(
            user_id=assignee_val,
            project_id=project.id,
            task_id=bug.id,
            test_case_id=source_tc_id,
            message=f"Bug BUG-{bug.id} ({severity}) assigned to you: {bug.title}"[:300],
            created_at=now,
        ))

    db.session.commit()
    flash(f"Bug BUG-{bug.id} reported.", "success")
    return redirect(url_for('project_bugs', project_id=project.id))

@app.route('/bugs/<int:bug_id>/update', methods=['POST'])
@login_required
def update_bug_report(bug_id):
    bug = Task.query.get_or_404(bug_id)
    project = Project.query.get_or_404(bug.project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    title = (request.form.get('title') or '').strip()
    if title:
        bug.title = title[:150]

    new_status = request.form.get('status', bug.status)
    if new_status in ('todo', 'in_progress', 'done'):
        bug.status = new_status

    severity = request.form.get('severity', bug.severity or 'medium')
    if severity in VALID_SEVERITIES:
        bug.severity = severity

    priority = request.form.get('priority', bug.priority or 'medium')
    if priority in VALID_TEST_PRIORITIES:
        bug.priority = priority

    bug.module = ((request.form.get('module') or '').strip() or 'General')[:80]
    bug.environment = (request.form.get('environment') or '').strip()[:120]
    bug.steps_to_reproduce = (request.form.get('steps_to_reproduce') or '').strip()
    bug.expected_result = (request.form.get('expected_result') or '').strip()
    bug.actual_result = (request.form.get('actual_result') or '').strip()

    raw_assignee = request.form.get('assignee_id')
    if raw_assignee is not None:
        try:
            bug.assignee_id = int(raw_assignee) if raw_assignee else None
        except ValueError:
            bug.assignee_id = None

    bug.parent_task_id = _resolve_project_task_id(project.id, request.form.get('parent_task_id'))
    bug.source_test_case_id = _resolve_project_test_case_id(project.id, request.form.get('source_test_case_id'))
    source_tc = db.session.get(TestCase, bug.source_test_case_id) if bug.source_test_case_id else None

    if any([bug.steps_to_reproduce, bug.expected_result, bug.actual_result, bug.environment]):
        bug.description = _format_bug_description(
            bug.module,
            bug.environment,
            bug.steps_to_reproduce,
            bug.expected_result,
            bug.actual_result,
            source_tc=source_tc,
        )

    now = datetime.utcnow()
    bug.updated_at = now
    for item in _save_uploaded_attachments(request.files.getlist('attachments')):
        db.session.add(BugAttachment(
            task_id=bug.id,
            stored_name=item['stored_name'],
            original_name=item['original_name'],
            content_type=item['content_type'],
            file_size=item['file_size'],
            uploaded_at=now,
        ))

    db.session.commit()
    flash(f"Bug BUG-{bug.id} updated.", "success")
    return redirect(_safe_next_url(url_for('project_bugs', project_id=project.id)))

@app.route('/bug-attachments/<int:attachment_id>')
@login_required
def serve_bug_attachment(attachment_id):
    attachment = BugAttachment.query.get_or_404(attachment_id)
    bug = Task.query.get_or_404(attachment.task_id)
    project = Project.query.get_or_404(bug.project_id)

    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    file_path = os.path.join(UPLOAD_FOLDER, attachment.stored_name)
    if not os.path.isfile(file_path):
        return "File not found", 404

    as_download = request.args.get('download') == '1'
    return send_file(
        file_path,
        mimetype=attachment.content_type or 'application/octet-stream',
        as_attachment=as_download,
        download_name=attachment.original_name,
    )

@app.route('/projects/<int:project_id>/bugs/export.xlsx')
@login_required
def export_bugs_xlsx(project_id):
    project = Project.query.get_or_404(project_id)
    if not user_has_project_access(project, current_user.id):
        return "Access denied", 403

    bugs = Task.query.filter_by(
        project_id=project.id,
        task_type='bug'
    ).order_by(Task.id.asc()).all()

    wb = openpyxl.Workbook()

    # Sheet 1: Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    header_fill = openpyxl.styles.PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = openpyxl.styles.Font(color="FFFFFF", bold=True)

    ws_sum.append(["Velocity Bug Report Summary", project.name])
    ws_sum["A1"].font = openpyxl.styles.Font(bold=True, size=13)
    ws_sum.append(["Generated (UTC)", datetime.utcnow().strftime('%Y-%m-%d %H:%M')])
    ws_sum.append([])

    total = len(bugs)
    open_cnt = sum(1 for b in bugs if b.status != 'done')
    in_prog = sum(1 for b in bugs if b.status == 'in_progress')
    resolved = sum(1 for b in bugs if b.status == 'done')

    ws_sum.append(["Metric", "Count"])
    for cell in ws_sum[4]:
        cell.fill = header_fill
        cell.font = header_font

    for label, val in [
        ("Total Bugs", total),
        ("Open (Todo + In Progress)", open_cnt),
        ("In Progress", in_prog),
        ("Resolved (Done)", resolved),
        ("Critical Severity (Open)", sum(1 for b in bugs if b.status != 'done' and (b.severity or 'medium') == 'critical')),
        ("High Severity (Open)", sum(1 for b in bugs if b.status != 'done' and (b.severity or 'medium') == 'high')),
        ("Medium Severity (Open)", sum(1 for b in bugs if b.status != 'done' and (b.severity or 'medium') == 'medium')),
        ("Low Severity (Open)", sum(1 for b in bugs if b.status != 'done' and (b.severity or 'medium') == 'low')),
    ]:
        ws_sum.append([label, val])

    ws_sum.column_dimensions["A"].width = 32
    ws_sum.column_dimensions["B"].width = 24

    # Sheet 2: Bug Report
    ws_bugs = wb.create_sheet("Bug Report")
    bug_headers = [
        "Bug ID", "Title", "Status", "Severity", "Priority",
        "Module", "Environment", "Assignee", "Reporter",
        "Linked Task", "Linked Test Case", "Steps to Reproduce",
        "Expected Result", "Actual Result", "Attachments",
        "Created At", "Updated At"
    ]
    ws_bugs.append(bug_headers)
    for cell in ws_bugs[1]:
        cell.fill = header_fill
        cell.font = header_font

    for b in bugs:
        ws_bugs.append([
            f"BUG-{b.id}",
            b.title,
            b.status,
            b.severity or 'medium',
            b.priority or 'medium',
            b.module or 'General',
            b.environment or '',
            b.assignee.username if b.assignee else 'Unassigned',
            b.creator.username if b.creator else '',
            b.parent_task.title if b.parent_task else '',
            f"TC-{b.source_test_case.id}: {b.source_test_case.title}" if b.source_test_case else '',
            b.steps_to_reproduce or b.description or '',
            b.expected_result or '',
            b.actual_result or '',
            ", ".join(a.original_name for a in b.bug_attachments),
            b.created_at.strftime('%Y-%m-%d %H:%M') if b.created_at else '',
            b.updated_at.strftime('%Y-%m-%d %H:%M') if b.updated_at else '',
        ])

    col_widths = [10, 32, 14, 12, 12, 16, 22, 16, 16, 24, 28, 36, 32, 32, 24, 18, 18]
    for idx, width in enumerate(col_widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(idx)
        ws_bugs.column_dimensions[col_letter].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=f'project_{project.id}_bug_report.xlsx',
    )

@app.route('/projects/<int:project_id>/remove-member/<int:user_id>', methods=['POST'])
@login_required
def remove_project_member(project_id, user_id):

    project = Project.query.get_or_404(project_id)

    # Only owner can remove members
    if project.owner_id != current_user.id:
        return "Access denied", 403

    # Prevent owner removal
    if user_id == project.owner_id:

        flash(
            "Project owner cannot be removed.",
            "warning"
        )

        return redirect(url_for(
            'project_detail',
            project_id=project.id
        ))

    # Find membership
    member = ProjectMember.query.filter_by(
        project_id=project.id,
        user_id=user_id
    ).first()

    # Member not found
    if not member:

        flash(
            "Member not found in this project.",
            "danger"
        )

        return redirect(url_for(
            'project_detail',
            project_id=project.id
        ))

    # Remove member
    db.session.delete(member)
    db.session.commit()

    flash(
        "Member removed successfully.",
        "success"
    )

    return redirect(url_for(
        'project_detail',
        project_id=project.id
    ))

def _ensure_sqlite_columns():
    """Idempotently add new columns to existing SQLite tables if missing."""
    if db.engine.dialect.name != 'sqlite':
        return
    migrations = {
        'tasks': [
            ('task_type', "VARCHAR(20) DEFAULT 'task'"),
            ('severity', "VARCHAR(20) DEFAULT 'medium'"),
            ('module', "VARCHAR(80) DEFAULT 'General'"),
            ('environment', 'VARCHAR(120)'),
            ('steps_to_reproduce', 'TEXT'),
            ('expected_result', 'TEXT'),
            ('actual_result', 'TEXT'),
            ('source_test_case_id', 'INTEGER'),
            ('parent_task_id', 'INTEGER'),
        ],
        'test_cases': [
            ('module', "VARCHAR(80) DEFAULT 'General'"),
            ('requirement_id', 'INTEGER'),
        ],
    }
    with db.engine.begin() as conn:
        for table_name, cols in migrations.items():
            existing = {
                row[1] for row in conn.execute(text(f"PRAGMA table_info({table_name})")).fetchall()
            }
            for col_name, col_def in cols:
                if col_name not in existing:
                    conn.execute(text(f"ALTER TABLE {table_name} ADD COLUMN {col_name} {col_def}"))

with app.app_context():
    db.create_all()
    _ensure_sqlite_columns()

# Initialize Database
if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0')
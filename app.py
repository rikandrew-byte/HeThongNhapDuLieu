# -*- coding: utf-8 -*-
"""
Document Automation System (DAS) - Flask Backend V3.0
Nhập liệu Tiếng Việt → Hệ thống quản lý và xuất hồ sơ thông minh.
"""
import os, uuid, re, unicodedata, json, base64, traceback, io, zipfile, gzip, requests, time
from collections import defaultdict
from threading import Lock
from datetime import date, datetime, timedelta, timezone
from flask import Flask, request, jsonify, send_file, render_template, Response, make_response, redirect, send_from_directory, url_for
from flask_cors import CORS
from jinja2 import Template
from deep_translator import GoogleTranslator
from dotenv import load_dotenv
from urllib.parse import quote
from unicodedata import normalize
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func, text, inspect, or_
from flask_basicauth import BasicAuth
from PIL import Image
from vietnamese_names_dict import get_vietnamese_name_in_chinese
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
# Monkey-patch typing.ForwardRef for Python 3.10.0 compatibility with Pydantic V2
import typing
if hasattr(typing, 'ForwardRef'):
    _orig_fr_init = typing.ForwardRef.__init__
    def _patched_fr_init(self, arg, is_argument=False, is_class=False, **kwargs):
        try:
            return _orig_fr_init(self, arg, is_argument=is_argument)
        except TypeError:
            return _orig_fr_init(self, arg)
    try:
        typing.ForwardRef('test', is_argument=False, is_class=True)
    except TypeError:
        typing.ForwardRef.__init__ = _patched_fr_init

try:
    from groq import Groq
except Exception as _groq_err:
    print(f"Warning: Could not import Groq: {_groq_err}")
    Groq = None

load_dotenv()

# Configure Groq (thay thế Gemini)
groq_api_key = os.environ.get('GROQ_API_KEY')
groq_client = Groq(api_key=groq_api_key) if (Groq and groq_api_key) else None

app = Flask(__name__, static_folder='static', static_url_path='')
app.debug = os.environ.get('FLASK_DEBUG', 'false').lower() == 'true'
app.secret_key = os.environ.get('SECRET_KEY', 'fct-hr-secret-key-2026-production-token')
app.config['TEMPLATES_AUTO_RELOAD'] = True
app.jinja_env.auto_reload = True
CORS(app, resources={r"/*": {"origins": ["https://cv.fct.vn", "http://127.0.0.1:5000", "http://localhost:5000"]}})
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB limit
app.config['MAX_FORM_MEMORY_SIZE'] = 50 * 1024 * 1024  # 50MB limit for form fields

@app.errorhandler(413)
def request_entity_too_large(error):
    return jsonify({'success': False, 'error': 'Dung lượng dữ liệu hoặc ảnh quá lớn (vượt quá giới hạn 50MB). Vui lòng nén bớt ảnh trước khi gửi.'}), 413

username = os.environ.get('ADMIN_USERNAME', 'fctvt')
password = os.environ.get('ADMIN_PASSWORD', '1503')
app.config['BASIC_AUTH_USERNAME'] = username
app.config['BASIC_AUTH_PASSWORD'] = password
app.config['BASIC_AUTH_FORCE_PROMPT'] = True
basic_auth = BasicAuth(app)

@app.before_request
def enforce_custom_domain():
    # Tự động chuyển hướng mọi yêu cầu từ tên miền mặc định .onrender.com sang tên miền tùy chỉnh cv.fct.vn
    # Không chuyển hướng nếu là môi trường test PR Previews (chứa '-pr-')
    if 'onrender.com' in request.host and '-pr-' not in request.host:
        url = request.url.replace(request.host, 'cv.fct.vn', 1)
        return redirect(url, code=301)

@app.after_request
def compress_response(response):
    # Nén Gzip tự động cho HTML/JSON/JS/CSS (>1KB) để giảm 70-80% băng thông tải danh sách & CV
    if (
        response.direct_passthrough
        or response.status_code < 200
        or response.status_code >= 300
        or 'Content-Encoding' in response.headers
        or 'gzip' not in request.headers.get('Accept-Encoding', '').lower()
    ):
        return response

    mimetype = (response.mimetype or '').lower()
    if mimetype not in ('text/html', 'application/json', 'text/css', 'application/javascript', 'text/plain'):
        return response

    raw_data = response.get_data()
    if len(raw_data) < 1024:
        return response

    compressed = gzip.compress(raw_data, compresslevel=6)
    if len(compressed) >= len(raw_data):
        return response

    response.set_data(compressed)
    response.headers['Content-Encoding'] = 'gzip'
    response.headers['Content-Length'] = len(compressed)
    vary = response.headers.get('Vary')
    if not vary:
        response.headers['Vary'] = 'Accept-Encoding'
    elif 'accept-encoding' not in vary.lower():
        response.headers['Vary'] = f"{vary}, Accept-Encoding"
    return response

def auth_required(f):
    if os.environ.get('RENDER'):
        return basic_auth.required(f)
    return f

def get_client_ip():
    cf_ip = request.headers.get('CF-Connecting-IP')
    if cf_ip:
        return cf_ip.strip()
    xff = request.headers.get('X-Forwarded-For')
    if xff:
        return xff.split(',')[0].strip()
    return request.remote_addr or 'unknown'

class SimpleRateLimiter:
    """Rate limiter in-memory đơn giản, nhẹ, an toàn đa luồng kèm cơ chế TTL tự dọn dẹp chống rò rỉ RAM."""
    def __init__(self):
        self.lock = Lock()
        self.requests = defaultdict(list)
        self.last_request = {}
        self._last_cleanup = time.time()

    def is_allowed(self, key, max_requests, window_seconds, min_interval_seconds=0):
        with self.lock:
            now = time.time()
            if min_interval_seconds > 0 and key in self.last_request:
                elapsed = now - self.last_request[key]
                if elapsed < min_interval_seconds:
                    wait_sec = int(min_interval_seconds - elapsed) + 1
                    return False, f"Thao tác quá nhanh. Vui lòng thử lại sau {wait_sec} giây."

            cutoff = now - window_seconds
            timestamps = [t for t in self.requests[key] if t > cutoff]
            self.requests[key] = timestamps

            if len(timestamps) >= max_requests:
                earliest = timestamps[0]
                retry_after = int(window_seconds - (now - earliest)) + 1
                return False, f"Bạn đã gửi quá số lần cho phép (tối đa {max_requests} lần trong {int(window_seconds / 60)} phút). Vui lòng thử lại sau {retry_after} giây."

            self.requests[key].append(now)
            self.last_request[key] = now

            # Dọn dẹp định kỳ (mỗi 10 phút hoặc khi vượt quá 1000 IP)
            if now - self._last_cleanup > 600 or len(self.requests) > 1000:
                self._last_cleanup = now
                stale_cutoff = now - max(window_seconds * 2, 3600)
                expired_keys = [k for k, ts in list(self.requests.items()) if not ts or ts[-1] <= stale_cutoff]
                for k in expired_keys:
                    self.requests.pop(k, None)
                    self.last_request.pop(k, None)
                expired_last = [k for k, t in list(self.last_request.items()) if t <= stale_cutoff]
                for k in expired_last:
                    self.last_request.pop(k, None)

            return True, None

submit_limiter = SimpleRateLimiter()
translate_limiter = SimpleRateLimiter()

TURNSTILE_SECRET_KEY = os.environ.get('TURNSTILE_SECRET_KEY')

def verify_turnstile_token(token: str, remote_ip: str = None) -> bool:
    """Xác thực token Cloudflare Turnstile với Cloudflare API."""
    if not TURNSTILE_SECRET_KEY:
        return True
    if not token or not str(token).strip():
        return False
    try:
        res = requests.post(
            'https://challenges.cloudflare.com/turnstile/v0/siteverify',
            data={
                'secret': TURNSTILE_SECRET_KEY,
                'response': str(token).strip(),
                'remoteip': remote_ip or ''
            },
            timeout=8
        )
        res_json = res.json()
        if res_json.get('success'):
            return True
        print(f"[Turnstile] Verify failed: {res_json}")
        return False
    except Exception as e:
        print(f"[Turnstile] Verification error: {e}")
        return False

# --- DATABASE CONFIG ---
db_url = os.environ.get('DATABASE_URL')
if db_url and db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)
if not db_url:
    db_url = 'sqlite:///' + os.path.join(os.path.dirname(os.path.abspath(__file__)), 'history.db')

app.config['SQLALCHEMY_DATABASE_URI'] = db_url
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

# Neon PostgreSQL: tránh lỗi SSL connection closed unexpectedly
# pool_pre_ping: kiểm tra connection còn sống trước mỗi query
# pool_recycle: tái tạo connection sau 300s để tránh idle timeout
# pool_size / max_overflow: giới hạn số connection
if db_url and db_url.startswith("postgresql"):
    app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {
        'pool_pre_ping': True,
        'pool_recycle': 300,
        'pool_size': 5,
        'max_overflow': 2,
        'connect_args': {
            'sslmode': 'require',
            'connect_timeout': 10,
            'keepalives': 1,
            'keepalives_idle': 30,
            'keepalives_interval': 10,
            'keepalives_count': 5,
        }
    }

db = SQLAlchemy(app)

class FormHistory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    ma_so = db.Column(db.String(50), index=True)
    ho_ten = db.Column(db.String(100))
    ten_file = db.Column(db.String(255))
    data_json = db.Column(db.Text)
    ngay_tao = db.Column(db.DateTime, default=datetime.utcnow, index=True)
    is_selected = db.Column(db.Boolean, default=False, index=True)  # Trúng tuyển
    is_deleted = db.Column(db.Boolean, default=False, index=True)   # Xóa mềm
    don_hang = db.Column(db.String(255), default='')    # Đơn hàng ứng tuyển (mã đơn)
    nguoi_phu_trach = db.Column(db.String(100), default='', index=True) # Tên Nhân viên - Đối tác
    selected_job = db.Column(db.String(255), default='')    # Đơn hàng trúng tuyển chính thức
    selected_at = db.Column(db.DateTime, nullable=True, default=None)  # Thời điểm trúng tuyển
    deleted_at = db.Column(db.DateTime, nullable=True, default=None)   # Thời điểm xóa mềm
    is_archived = db.Column(db.Boolean, default=False, index=True)     # Lưu trữ hồ sơ đã xuất cảnh

    # Thẻ và ngày hết hạn giấy tờ
    passport_expiry = db.Column(db.String(50), default='')
    id_card_expiry = db.Column(db.String(50), default='')
    health_check_expiry = db.Column(db.String(50), default='')
    judicial_record_2_expiry = db.Column(db.String(50), default='')
    
    # Tiến độ & Nhà máy ghép
    placement_status = db.Column(db.String(50), default='GOM_HO_SO') # GOM_HO_SO, TRINH_CUC, LAM_VISA, NHAN_VISA, XUAT_CANH
    factory_id = db.Column(db.String(100), default='')
    appraisal_id = db.Column(db.String(100), default='')
    visa_id = db.Column(db.String(100), default='')
    placement_note = db.Column(db.Text, default='')

    # Các mốc thời gian tiến độ
    date_trinh_cuc = db.Column(db.String(50), nullable=True, default=None)
    date_trinh_cuc_expected = db.Column(db.String(50), nullable=True, default=None)
    date_lam_visa = db.Column(db.String(50), nullable=True, default=None)
    date_nhan_visa = db.Column(db.String(50), nullable=True, default=None)
    date_xuat_canh = db.Column(db.String(50), nullable=True, default=None)
    date_xuat_canh_actual = db.Column(db.String(50), nullable=True, default=None)

    # Trạng thái hủy
    cancel_date = db.Column(db.String(50), nullable=True, default=None)
    cancel_reason = db.Column(db.Text, default='')

class Employee(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), unique=True, nullable=False)

class Broker(db.Model):
    id = db.Column(db.String(50), primary_key=True)
    name = db.Column(db.String(255), nullable=False)
    name_zh = db.Column(db.String(255), default='')

class Factory(db.Model):
    id = db.Column(db.String(50), primary_key=True)
    broker_id = db.Column(db.String(50), default='')
    name = db.Column(db.String(255), nullable=False)

class OrderDoc(db.Model):
    id = db.Column(db.String(50), primary_key=True)
    factory_id = db.Column(db.String(50), nullable=False)
    type = db.Column(db.String(50), nullable=False) # 'APPRAISAL' | 'VISA'
    code = db.Column(db.String(100), nullable=False)
    expiry_date = db.Column(db.String(50), default='')
    received_date = db.Column(db.String(50), default='')
    capacity = db.Column(db.Integer, default=0)
    parent_appraisal_id = db.Column(db.String(50), default='')
    note = db.Column(db.Text, default='')

class JobOrder(db.Model):
    __tablename__ = 'job_order'
    id = db.Column(db.String(50), primary_key=True)
    code = db.Column(db.String(100), nullable=False) # Mã đơn hàng (VD: 20261102)
    title_note = db.Column(db.String(100), default='') # Ghi chú đợt tuyển (VD: 初招 10%, Tuyển mới)
    factory_name = db.Column(db.String(255), default='') # Tên công xưởng
    factory_id = db.Column(db.String(50), default='') # Liên kết tới bảng Factory
    work_location = db.Column(db.String(255), default='') # Địa điểm / Tỉnh thành
    product_job = db.Column(db.String(255), default='') # Sản phẩm, công việc
    job_type = db.Column(db.String(100), default='Lao động phổ thông') # Loại hình công việc
    gender_type = db.Column(db.String(50), default='both') # 'male' | 'female' | 'both'
    
    # JSON text: male_count, female_count, total_count, male_height, female_height, male_weight, female_weight, age_range, education, marriage, interview_method, contract_term
    recruitment_criteria = db.Column(db.Text, default='{}')
    job_description = db.Column(db.Text, default='')
    
    # Chế độ lương & đãi ngộ
    salary_base = db.Column(db.String(100), default='30,900NT$')
    salary_overtime = db.Column(db.String(100), default='172NT$/h')
    shift_policy = db.Column(db.Text, default='Nhà máy làm việc 02 ca, nghỉ luân phiên nhưng không cố định theo Thứ Bảy , CN.')
    
    # Tăng ca
    overtime_hours = db.Column(db.String(100), default='72hr/tháng (Đã gồm Thứ Bảy)')
    overtime_policy = db.Column(db.Text, default='Nghỉ Chủ Nhật hằng tuần nhưng phải phối hợp tăng ca nếu nhà máy yêu cầu.')
    
    # Khấu trừ & Ăn ở
    deduction_amount = db.Column(db.String(100), default='2500NT$/tháng')
    meal_allowance = db.Column(db.Text, default='Mỗi tháng người lao động phải chi trả tiền ăn và ở cho công xưởng là 2500NT$/tháng, ngày làm việc công xưởng sẽ chu cấp 01 bữa/ngày và phụ cấp 100NT$/ngày cho người lao động. Ngày nghỉ tự túc 03 bữa.')
    
    # Chú ý khác (JSON text array)
    other_notes = db.Column(db.Text, default='[]')
    
    factory_website = db.Column(db.String(255), default='')
    images_json = db.Column(db.Text, default='[]') # Danh sách URL hoặc Base64 ảnh
    status = db.Column(db.String(50), default='Đang tuyển')
    
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

def normalize_npt(f48_raw):
    f48 = str(f48_raw or '').strip()
    if not f48: return ""
    if '-' in f48:
        parts = f48.split('-', 1)
        emp = parts[0].strip()
        partner = parts[1].strip().title() if parts[1].strip() else ""
    else:
        parts = [p.strip() for p in f48.split()]
        if len(parts) >= 2:
            emp = " ".join(parts[:-1])
            partner = parts[-1].title()
        else:
            emp = f48
            partner = ""
            
    if emp.lower() == 'javiko' and not partner:
        emp, partner = 'Vũ', 'Javiko'
    elif partner.lower() == 'javiko' and not emp:
        emp, partner = 'Vũ', 'Javiko'
    elif (emp + partner).lower() == 'javiko':
        emp, partner = 'Vũ', 'Javiko'
        
    if emp.lower() in ('vũ', 'vu'):
        emp = 'AT'
        
    if emp and partner:
        return f"{emp} - {partner}"
    elif emp:
        return emp
    elif partner:
        return partner
    return ""

with app.app_context():
    try:
        db.create_all()
        # Auto migration for is_deleted, don_hang, nguoi_phu_trach
        try:
            inspector = inspect(db.engine)
            
            # Migration for broker table name_zh column
            if 'broker' in inspector.get_table_names():
                broker_cols = [c['name'].lower() for c in inspector.get_columns('broker')]
                if 'name_zh' not in broker_cols:
                    db.session.execute(text("ALTER TABLE broker ADD COLUMN name_zh VARCHAR(255) DEFAULT ''"))
                    db.session.commit()
                    print("Added column name_zh to broker table.")

            # Lấy danh sách cột của bảng form_history
            columns = [c['name'].lower() for c in inspector.get_columns('form_history')]

            # Migration for Project B (FCT-HR-MANAGER) integration - run this first!
            new_cols = {
                'passport_expiry': "VARCHAR(50) DEFAULT ''",
                'id_card_expiry': "VARCHAR(50) DEFAULT ''",
                'health_check_expiry': "VARCHAR(50) DEFAULT ''",
                'judicial_record_2_expiry': "VARCHAR(50) DEFAULT ''",
                'placement_status': "VARCHAR(50) DEFAULT 'GOM_HO_SO'",
                'factory_id': "VARCHAR(100) DEFAULT ''",
                'appraisal_id': "VARCHAR(100) DEFAULT ''",
                'visa_id': "VARCHAR(100) DEFAULT ''",
                'placement_note': "TEXT DEFAULT ''",
                'date_trinh_cuc': "VARCHAR(50) DEFAULT ''",
                'date_trinh_cuc_expected': "VARCHAR(50) DEFAULT ''",
                'date_lam_visa': "VARCHAR(50) DEFAULT ''",
                'date_nhan_visa': "VARCHAR(50) DEFAULT ''",
                'date_xuat_canh': "VARCHAR(50) DEFAULT ''",
                'date_xuat_canh_actual': "VARCHAR(50) DEFAULT ''",
                'cancel_date': "VARCHAR(50) DEFAULT ''",
                'cancel_reason': "TEXT DEFAULT ''",
                'is_archived': "BOOLEAN DEFAULT FALSE"
            }
            for col, col_type in new_cols.items():
                if col.lower() not in columns:
                    db.session.execute(text(f"ALTER TABLE form_history ADD COLUMN {col} {col_type}"))
                    db.session.commit()
                    print(f"Added column {col} to form_history.")
                    columns.append(col.lower())

            if 'is_deleted' not in columns:
                if 'sqlite' in app.config['SQLALCHEMY_DATABASE_URI']:
                    db.session.execute(text('ALTER TABLE form_history ADD COLUMN is_deleted BOOLEAN DEFAULT 0'))
                else:
                    db.session.execute(text('ALTER TABLE form_history ADD COLUMN is_deleted BOOLEAN DEFAULT FALSE'))
                db.session.commit()
            if 'don_hang' not in columns:
                db.session.execute(text("ALTER TABLE form_history ADD COLUMN don_hang VARCHAR(255) DEFAULT ''"))
                db.session.commit()
            if 'nguoi_phu_trach' not in columns:
                db.session.execute(text("ALTER TABLE form_history ADD COLUMN nguoi_phu_trach VARCHAR(100) DEFAULT ''"))
                db.session.commit()
                print("Added nguoi_phu_trach column. Running data migration for NPT...")
                try:
                    import json
                    page = 0
                    per_page = 50
                    while True:
                        records = FormHistory.query.order_by(FormHistory.id).limit(per_page).offset(page * per_page).all()
                        if not records:
                            break
                        for r in records:
                            try:
                                jd = json.loads(r.data_json) if r.data_json else {}
                                f48 = (jd.get('f48') or '').strip()
                                if f48:
                                    final_npt = normalize_npt(f48)
                                    if final_npt != f48:
                                        jd['f48'] = final_npt
                                    r.nguoi_phu_trach = final_npt
                                    r.data_json = json.dumps(jd, ensure_ascii=False)
                            except Exception as parse_ex:
                                print(f"Error parsing json for record {r.id}: {parse_ex}")
                        db.session.commit()
                        page += 1
                    print("Finished NPT data migration.")
                except Exception as mig_ex:
                    print(f"Error during NPT data migration: {mig_ex}")
                    db.session.rollback()
            if 'selected_job' not in columns:
                db.session.execute(text("ALTER TABLE form_history ADD COLUMN selected_job VARCHAR(255) DEFAULT ''"))
                db.session.commit()
                # Data migration for selected_job (chạy một lần duy nhất khi thêm cột)
                try:
                    import re as _re
                    unmigrated = FormHistory.query.filter(
                        FormHistory.is_selected == True,
                        (FormHistory.selected_job == None) | (FormHistory.selected_job == ''),
                        FormHistory.don_hang != '',
                        FormHistory.don_hang != None,
                        ~FormHistory.don_hang.like('%,%'),
                        ~FormHistory.don_hang.like('%;%')
                    ).all()
                    if unmigrated:
                        for r in unmigrated:
                            r.selected_job = r.don_hang.strip()
                        db.session.commit()
                        print(f"Migrated {len(unmigrated)} single-job records to selected_job.")

                    # Fix dữ liệu xấu: selected_job chứa nhiều đơn (chuỗi có dấu phẩy) → chỉ giữ đơn đầu tiên
                    multi_job_sel = FormHistory.query.filter(
                        FormHistory.is_selected == True,
                        FormHistory.selected_job.like('%,%')
                    ).all()
                    if multi_job_sel:
                        for r in multi_job_sel:
                            first_job = _re.split(r'[,;]+', r.selected_job)[0].strip()
                            r.selected_job = first_job
                        db.session.commit()
                except Exception as db_ex:
                    db.session.rollback()

            # Tối ưu hóa Database: Tạo Index tự động để tăng tốc độ truy vấn x10
            try:
                indexes_sql = [
                    "CREATE INDEX IF NOT EXISTS idx_fh_is_deleted ON form_history(is_deleted)",
                    "CREATE INDEX IF NOT EXISTS idx_fh_ma_so ON form_history(ma_so)",
                    "CREATE INDEX IF NOT EXISTS idx_fh_ngay_tao ON form_history(ngay_tao)",
                    "CREATE INDEX IF NOT EXISTS idx_fh_is_selected ON form_history(is_selected)",
                    "CREATE INDEX IF NOT EXISTS idx_fh_is_archived ON form_history(is_archived)",
                    "CREATE INDEX IF NOT EXISTS idx_fh_npt ON form_history(nguoi_phu_trach)"
                ]
                for sql in indexes_sql:
                    db.session.execute(text(sql))
                db.session.commit()
            except Exception as idx_err:
                db.session.rollback()
            # Migration for selected_at
            if 'selected_at' not in columns:
                if 'sqlite' in app.config['SQLALCHEMY_DATABASE_URI']:
                    db.session.execute(text('ALTER TABLE form_history ADD COLUMN selected_at DATETIME DEFAULT NULL'))
                else:
                    db.session.execute(text('ALTER TABLE form_history ADD COLUMN selected_at TIMESTAMP DEFAULT NULL'))
                db.session.commit()
                print("Added selected_at column.")
        except Exception as ex:
            print(f"⚠️ Column migration skipped or failed: {ex}")
            db.session.rollback()

        # Ensure Employee table has initial data from FormHistory if empty
        try:
            if Employee.query.count() == 0:
                print("Populating initial Employee list from FormHistory...")
                unique_npts = db.session.query(FormHistory.nguoi_phu_trach).filter(FormHistory.nguoi_phu_trach != '').distinct().all()
                emps = set()
                for row in unique_npts:
                    val = row[0]
                    if not val: continue
                    emp_name = val.split(' - ')[0] if ' - ' in val else val
                    emps.add(emp_name.strip())
                for emp_name in sorted(emps):
                    if emp_name:
                        db.session.add(Employee(name=emp_name))
                db.session.commit()
                print(f"Added {len(emps)} employees.")
        except Exception as emp_ex:
            print(f"⚠️ Employee list init failed: {emp_ex}")
            db.session.rollback()
    except Exception as e:
        print(f"❌ Database initialization error: {e}")



BASE_DIR = os.path.dirname(os.path.abspath(__file__))
AI_CONFIG_FILE = os.path.join(BASE_DIR, 'ai_config.json')

# Nạp cấu hình AI đã lưu trước đó nếu có
try:
    if os.path.exists(AI_CONFIG_FILE):
        with open(AI_CONFIG_FILE, 'r', encoding='utf-8') as _f_ai:
            _cfg = json.load(_f_ai)
            if _cfg.get('provider') and 'AI_PROVIDER' not in os.environ:
                os.environ['AI_PROVIDER'] = _cfg['provider']
            if _cfg.get('api_key') and 'AI_API_KEY' not in os.environ:
                os.environ['AI_API_KEY'] = _cfg['api_key']
                if _cfg.get('provider') == 'groq' and 'GROQ_API_KEY' not in os.environ:
                    os.environ['GROQ_API_KEY'] = _cfg['api_key']
except Exception:
    pass

# --- TRANSLATION MAPS ---
FIXED_TRANS = {
    'độc thân': '未婚', 'doc than': '未婚', 'đã kết hôn': '已婚', 'da ket hon': '已婚', 'có gia đình': '已婚',
    'ly hôn': '離婚', 'ly hon': '離婚', 'góa': '喪偶', 'goa': '喪偶',
    'tiểu học': '國小', 'tieu hoc': '國小', 'thcs': '國中', 'trung học cơ sở': '國中',
    'thpt': '高中', 'trung học phổ thông': '高中', 'trung cấp': '高職', 'trung cap': '高職',
    'cao đẳng': '專科', 'cao dang': '專科', 'đại học': '大學', 'dai hoc': '大學',
    'thạc sĩ': '碩士', 'thac si': '碩士', 'tiến sĩ': '博士', 'tien si': '博士',
    'việt nam': '越南', 'viet nam': '越南', 'đài loan': '台灣', 'nhật bản': '日本',
    'hàn quốc': '韓國', 'malaysia': '馬來西亞', 'macau': '澳門', 'thái lan': '泰國',
    'châu âu': '歐洲', 'nga': '俄羅斯',
    'nghệ an': '藝安', 'nghe an': '藝安',
    'may': '縫紉', 'thợ may': '縫紉', 'may mặc': '縫紉', 'hàn': '焊接', 'thợ hàn': '焊接',
    'điện': '電工', 'thợ điện': '電工', 'sơn': '噴漆', 'thợ sơn': '噴漆',
    'tiện': '車床', 'thợ tiện': '車床', 'phay': '銑床', 'thợ phay': '銑床',
    'bào': '刨床', 'thợ bào': '刨床', 'đúc': '鑄造', 'thợ đúc': '鑄造',
    'dệt': '紡織', 'thợ dệt': '紡織', 'mộc': '木工', 'thợ mộc': '木工',
    'in ấn': '印刷', 'in': '印刷', 'cơ khí': '機械', 'gia công': '加工',
    'xây dựng': '營造', 'xây': '營造', 'lắp ráp': '組裝', 'đóng gói': '包裝',
    'kiểm tra': '檢查', 'qc': '品檢', 'kho': '倉庫', 'thủ kho': '倉管',
    'nấu ăn': '烹飪', 'đầu bếp': '廚師', 'giúp việc': '幫傭', 'điều dưỡng': '護理',
    'chăm sóc người già': '照顧老人', 'nông nghiệp': '農業', 'nông': '農業',
    'chăn nuôi': '畜牧', 'thủy sản': '水產', 'nhựa': '塑膠',
    'lái xe': '駕駛', 'tài xế': '司機', 'xe nâng': '堆高機', 'lái xe nâng': '堆高機',
    'cnc': 'CNC', 'tig mig': 'Tig/Mig',
    'khỏe mạnh': '身體健康', 'khoe manh': '身體健康', 'khoẻ mạnh': '身體健康',
    'nhanh nhẹn': '動作敏捷', 'nhanh nhen': '動作敏捷',
    'chăm chỉ': '勤勞', 'cham chi': '勤勞',
    'thật thà': '誠實', 'that tha': '誠實',
    'chịu khó': '肯吃苦', 'chiu kho': '肯吃苦',
    'ngoan ngoãn': '乖巧', 'ngoan ngoan': '乖巧',
    'khỏe mạnh, nhanh nhẹn': '身體健康，動作敏捷', 'khoẻ mạnh, nhanh nhẹn': '身體健康，動作敏捷',
    'khoe manh, nhanh nhen': '身體健康，動作敏捷',
    'chăm chỉ, chịu khó': '勤勞，肯吃苦', 'cham chi, chiu kho': '勤勞，肯吃苦',
    'nhanh nhẹn, chịu khó': '動作敏捷，肯吃苦', 'nhanh nhen, chiu kho': '動作敏捷，肯吃苦',
    'nhanh nhẹn, chăm chỉ': '動作敏捷，勤勞', 'nhanh nhen, cham chi': '動作敏捷，勤勞',
}


YELLOW_ALERTS_MAP = {
    "f05": "骨折", "f06": "手汗", "f11": "脊椎受傷", "f13": "伏地挺身 10~30 下",
    "f14": "搬重 20~40 kg", "f18": "肝炎", "f19": "斷指", "f20": "哮喘",
    "f21": "伏地挺身 50 下以上", "f22": "搬重 50kg 以上",
}

SKILL_MAPPING = {
    'f23': 'Hàn điện / 電焊', 'f24': 'Hàn Argon / 氬焊', 'f25': 'Hàn CO2 / 氣焊', 'f26': 'Tig/Mig',
    'f31': 'Tiện / 車床', 'f32': 'Phay / 銑床', 'f33': 'Bào / 刨床', 'f34': 'CNC',
    'f35': 'Đột dập / 沖床', 'f41': 'Sửa chữa máy / 機械維修', 'f49': 'Lắp ráp cơ khí / 機械組裝', 'f27': 'Đúc / 鑄造',
    'f50': 'Công nhân điện tử / 電子工', 'f39': 'Nhựa / 塑膠', 'f36': 'In ấn / 印刷', 'f28': 'Dệt / 紡織',
    'f29': 'May / 縫紉', 'f40': 'Xây dựng / 營造', 'f37': 'Thợ mộc / 木工', 'f38': 'Lái xe tải/khách / 卡車/客司機',
    'f30': 'Lái xe nâng / 堆高機', 'f44': 'Xe cẩu / 吊車', 'f45': 'Cẩu trục / 天車', 'f46': 'Máy xúc / 挖土機',
    'f42': 'Điều dưỡng / 護理工', 'f43': 'Giúp việc / 幫傭'
}

ZH_TO_VI = {
    # Học vấn
    "國中": "Cấp 2",
    "高中": "Cấp 3",
    "中專": "Trung cấp",
    "大專": "Cao đẳng",
    "大學": "Đại học",
    "國小": "Cấp 1",
    
    # Nơi ở / 63 Tỉnh Thành
    "萊州": "Lai Châu",
    "奠邊": "Điện Biên",
    "山羅": "Sơn La",
    "和平": "Hòa Bình",
    "安沛": "Yên Bái",
    "老街": "Lào Cai",
    "河江": "Hà Giang",
    "高平": "Cao Bằng",
    "北𣴓": "Bắc Kạn",
    "諒山": "Lạng Sơn",
    "宣光": "Tuyên Quang",
    "太原": "Thái Nguyên",
    "富壽": "Phú Thọ",
    "北江": "Bắc Giang",
    "廣寧": "Quảng Ninh",
    "北寧": "Bắc Ninh",
    "河南": "Hà Nam",
    "河內": "Hà Nội",
    "海陽": "Hải Dương",
    "海防": "Hải Phòng",
    "興安": "Hưng Yên",
    "南定": "Nam Định",
    "寧平": "Ninh Bình",
    "太平": "Thái Bình",
    "永福": "Vĩnh Phúc",
    "清化": "Thanh Hóa",
    "乂安": "Nghệ An",
    "藝安": "Nghệ An",
    "河靜": "Hà Tĩnh",
    "廣平": "Quảng Bình",
    "廣治": "Quảng Trị",
    "承天順化": "Thừa Thiên Huế",
    "峴港": "Đà Nẵng",
    "廣南": "Quảng Nam",
    "廣義": "Quảng Ngãi",
    "平定": "Bình Định",
    "富安": "Phú Yên",
    "慶和": "Khánh Hòa",
    "寧順": "Ninh Thuận",
    "平順": "Bình Thuận",
    "崑嵩": "Kon Tum",
    "嘉萊": "Gia Lai",
    "多樂": "Đắk Lắk",
    "得農": "Đắk Nông",
    "林同": "Lâm Đồng",
    "平福": "Bình Phước",
    "平陽": "Bình Dương",
    "同奈": "Đồng Nai",
    "西寧": "Tây Ninh",
    "巴地頭頓": "Bà Rịa - Vũng Tàu",
    "胡志明市": "TP Hồ Chí Minh",
    "隆安": "Long An",
    "同塔": "Đồng Tháp",
    "前江": "Tiền Giang",
    "安江": "An Giang",
    "檳椥": "Bến Tre",
    "永隆": "Vĩnh Long",
    "茶榮": "Trà Vinh",
    "後江": "Hậu Giang",
    "堅江": "Kiên Giang",
    "朔莊": "Sóc Trăng",
    "薄遼": "Bạc Liêu",
    "金甌": "Cà Mau",
    "芹苴": "Cần Thơ",
}


# --- HELPERS ---
def is_date_or_numeric(text: str) -> bool:
    if not text: return True
    s = str(text).strip()
    return bool(re.match(r'^[\d\s\-/.\–—年月日~:()]+$', s))

def is_chinese(text: str) -> bool:
    if not text: return False
    cjk_count = sum(1 for c in text if '\u4e00' <= c <= '\u9fff' or '\u3400' <= c <= '\u4dbf' or '\uf900' <= c <= '\ufaff')
    non_space = len(text.replace(' ', '').replace(',', '').replace('，', '').replace('、', '').replace('。', ''))
    return non_space > 0 and (cjk_count / non_space) >= 0.5

def translate_fixed(text: str) -> str:
    if not text: return text
    return FIXED_TRANS.get(text.strip().lower(), text)


def call_ai_llm_translate(prompt: str) -> str:
    """Gọi trực tiếp AI (Groq, OpenAI, DeepSeek, OpenRouter, Gemini) qua SDK hoặc REST API"""
    provider = (os.environ.get('AI_PROVIDER') or '').lower()
    key = os.environ.get('AI_API_KEY') or os.environ.get('GROQ_API_KEY') or ''
    if (not key or not provider) and os.path.exists(AI_CONFIG_FILE):
        try:
            with open(AI_CONFIG_FILE, 'r', encoding='utf-8') as _f:
                _cfg = json.load(_f)
                if not provider or provider == 'google':
                    provider = _cfg.get('provider', provider)
                if not key:
                    key = _cfg.get('api_key', '')
        except Exception:
            pass
    if not provider: provider = 'groq'
    
    # 1. Groq
    if provider == 'groq':
        global groq_client
        GROQ_MODELS = [
            "qwen/qwen3.8-27b",
            "openai/gpt-oss-120b",
            "openai/gpt-oss-20b",
            "groq/compound",
            "groq/compound-mini",
            "llama-3.3-70b-versatile"
        ]
        
        # Thử gọi trực tiếp Groq REST API bằng requests (nhanh & hỗ trợ các model mới nhất)
        if key:
            for g_model in GROQ_MODELS:
                try:
                    resp = requests.post(
                        "https://api.groq.com/openai/v1/chat/completions",
                        headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
                        json={
                            "model": g_model,
                            "messages": [{"role": "user", "content": prompt}],
                            "temperature": 0.1,
                            "max_tokens": 500
                        },
                        timeout=12
                    )
                    if resp.status_code == 200:
                        data = resp.json()
                        if 'choices' in data and len(data['choices']) > 0:
                            res = data['choices'][0]['message']['content'].strip()
                            if res: return res
                    else:
                        print(f"Groq REST model {g_model} returned {resp.status_code}: {resp.text}")
                except Exception as e:
                    print(f"Groq REST request error for {g_model}: {e}")

        # Thử qua SDK nếu có
        if groq_client:
            for g_model in GROQ_MODELS:
                try:
                    comp = groq_client.chat.completions.create(
                        model=g_model,
                        messages=[{"role": "user", "content": prompt}],
                        temperature=0.1,
                        max_tokens=500
                    )
                    res = comp.choices[0].message.content.strip()
                    if res: return res
                except Exception:
                    pass

    # 2. OpenAI
    elif provider == 'openai' and key:
        try:
            resp = requests.post(
                "https://api.openai.com/v1/chat/completions",
                headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
                json={"model": "gpt-4o-mini", "messages": [{"role": "user", "content": prompt}], "temperature": 0.1, "max_tokens": 500},
                timeout=15
            )
            if resp.status_code == 200:
                res = resp.json()['choices'][0]['message']['content'].strip()
                if res: return res
        except Exception as e:
            print(f"OpenAI error: {e}")

    # 3. DeepSeek
    elif provider == 'deepseek' and key:
        try:
            resp = requests.post(
                "https://api.deepseek.com/chat/completions",
                headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
                json={"model": "deepseek-chat", "messages": [{"role": "user", "content": prompt}], "temperature": 0.1, "max_tokens": 500},
                timeout=15
            )
            if resp.status_code == 200:
                res = resp.json()['choices'][0]['message']['content'].strip()
                if res: return res
        except Exception as e:
            print(f"DeepSeek error: {e}")

    # 4. OpenRouter
    elif provider == 'openrouter' and key:
        try:
            resp = requests.post(
                "https://openrouter.ai/api/v1/chat/completions",
                headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
                json={"model": "google/gemini-2.0-flash-001", "messages": [{"role": "user", "content": prompt}], "temperature": 0.1, "max_tokens": 500},
                timeout=15
            )
            if resp.status_code == 200:
                res = resp.json()['choices'][0]['message']['content'].strip()
                if res: return res
        except Exception as e:
            print(f"OpenRouter error: {e}")

    # 5. Gemini
    elif provider == 'gemini' and key:
        try:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key={key}"
            resp = requests.post(
                url,
                headers={"Content-Type": "application/json"},
                json={"contents": [{"parts": [{"text": prompt}]}]},
                timeout=15
            )
            if resp.status_code == 200:
                res = resp.json()['candidates'][0]['content']['parts'][0]['text'].strip()
                if res: return res
        except Exception as e:
            print(f"Gemini error: {e}")

    # Fallback cuối cùng: Google Translate miễn phí
    try:
        res = GoogleTranslator(source='vi', target='zh-TW').translate(prompt)
        if res: return res
    except Exception as e:
        print(f"GoogleTranslator fallback error: {e}")

    return ""

def translate_name(text: str) -> str:
    """Dành riêng cho dịch Họ Tên: Ưu tiên từ điển tên để tránh nhầm với tiếng Anh"""
    if not text or not text.strip() or is_chinese(text): return text

    # Chuẩn hóa Unicode NFC đầu vào để khớp chính xác từ điển nội bộ
    text_normalized = normalize('NFC', text).strip()

    # 1. Thử dịch từ từ điển tên riêng
    dict_result = get_vietnamese_name_in_chinese(text_normalized)
    if dict_result is not None:
        return dict_result

    # 2. Nếu không có trong từ điển, dùng AI dịch
    try:
        prompt = f"Dịch tên tiếng Việt sau sang tiếng Trung Phồn Thể một cách tự nhiên nhất (âm Hán Việt nếu có thể), chỉ trả về đúng tên đã dịch, tuyệt đối không giải thích thêm: {text_normalized}"
        res = call_ai_llm_translate(prompt)
        if res and res != text_normalized:
            return res.strip().replace('"', '').replace("'", "")
        # Fallback Google Translate
        return GoogleTranslator(source='vi', target='zh-TW').translate(text_normalized) or text_normalized
    except Exception as e:
        print(f"Name translation error: {e}")
        return text_normalized

_FREE_TRANS_CACHE = {}

def translate_free(text: str) -> str:
    """Dành cho dịch nội dung tự do (công việc, địa chỉ): Ưu tiên thuật ngữ nghề nghiệp"""
    if not text or not text.strip() or is_chinese(text) or is_date_or_numeric(text): return text
    
    # Chuẩn hóa Unicode NFC để tránh lỗi so khớp do khác biệt Unicode encoding (NFC/NFD)
    text_normalized = normalize('NFC', text)
    text_lower = text_normalized.strip().lower()
    
    # 0. Kiểm tra bộ nhớ tạm (Cache) để tối ưu hiệu suất tối đa
    if text_lower in _FREE_TRANS_CACHE:
        return _FREE_TRANS_CACHE[text_lower]
    
    # 1. Kiểm tra khớp chính xác trong FIXED_TRANS
    fixed = FIXED_TRANS.get(text_lower)
    if fixed:
        _FREE_TRANS_CACHE[text_lower] = fixed
        return fixed
    
    # 2. Xử lý các từ khóa quan trọng TRONG câu (ví dụ: "may" -> "縫紉")
    processed_text = text_normalized
    protected_terms = {
        'may': '縫紉',
        'thợ may': '縫紉',
        'may mặc': '縫紉',
        'thợ sơn': '噴漆',
        'thợ hàn': '焊接',
        'thợ điện': '電工',
        'lái xe': '駕駛',
        'nghệ an': '藝安',
    }
    
    # Nếu text là một từ đơn nằm trong danh sách bảo vệ, trả về luôn
    if text_lower in protected_terms:
        res_val = protected_terms[text_lower]
        _FREE_TRANS_CACHE[text_lower] = res_val
        return res_val

    # 3. Dùng AI hoặc Google Translate cho đoạn văn
    try:
        prompt = f"Bạn là chuyên gia dịch thuật CV xuất khẩu lao động Đài Loan. Hãy dịch đoạn kinh nghiệm làm việc sau sang tiếng Trung Phồn Thể. Yêu cầu: dịch sát nghĩa, chuẩn thuật ngữ nghề nghiệp (cơ khí, điện, xây dựng, nhà máy, dệt may...), giữ nguyên cách dòng và định dạng nếu có. Tuyệt đối KHÔNG kèm theo lời giải thích hay bình luận, chỉ trả về đúng kết quả dịch. Đoạn văn bản cần dịch: '{processed_text.strip()}'"
        result = call_ai_llm_translate(prompt)
        
        if not result or result == processed_text.strip():
            # Thử Google Translate nếu AI không phản hồi
            result = GoogleTranslator(source='vi', target='zh-TW').translate(processed_text.strip()) or ""

        if result:
            # Sửa lại nếu Google dịch nhầm "may" -> "可能"
            if '可能' in result and 'may' in text_lower:
                result = result.replace('可能', '縫紉')
                
            # Chuẩn hóa bỏ dấu để kiểm tra Nghệ An chính xác
            import unicodedata
            clean_text = ''.join(c for c in unicodedata.normalize('NFKD', text_normalized).lower() if not unicodedata.combining(c))
            if 'nghe an' in clean_text:
                for bad_trans in ('义安', '義安', '乂安'):
                    if bad_trans in result:
                        result = result.replace(bad_trans, '藝安')
                import re
                result = re.sub(r'(?i)nghệ\s+an', '藝安', result)
                result = re.sub(r'(?i)nghe\s+an', '藝安', result)
                        
            final_res = result.strip().strip('"').strip("'")
            _FREE_TRANS_CACHE[text_lower] = final_res
            return final_res
        
        # Nếu hoàn toàn không dịch được thì không cache để lần sau thử lại
        return text_normalized
    except Exception as e:
        print(f"Free text translation error: {e}")
        return text_normalized

def sanitize_filename_master(name):
    if not name: return "UnNamed"
    # Xử lý riêng Đ/đ vì không phân rã được bằng NFKD → bị encode ASCII mất hoàn toàn
    s = str(name).replace('Đ', 'D').replace('đ', 'd')
    s = normalize('NFKD', s).encode('ascii', 'ignore').decode('ascii')
    s = re.sub(r'[^\w\s-]', '', s).strip()
    s = re.sub(r'[-\s]+', '_', s)
    return s

def fmt_date(d):
    if not d: return ""
    d_str = str(d).strip()
    for in_fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(d_str, in_fmt).strftime("%Y/%m/%d")
        except ValueError:
            pass
    return d_str

def calc_age(birth_str):
    if not birth_str: return ""
    b_str = str(birth_str).strip()
    for in_fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            b = datetime.strptime(b_str, in_fmt)
            today = date.today()
            return today.year - b.year - ((today.month, today.day) < (b.month, b.day))
        except ValueError:
            pass
    return ""

def chk(v):
    return v in (True, 'true', '1', 1, 'yes', 'on', 'checked')

def get_base64_image(path, max_size=None, quality=80):
    if not os.path.exists(path): return ""
    try:
        if max_size:
            img = Image.open(path)
            img.thumbnail((max_size, max_size), Image.LANCZOS)
            if img.mode in ("RGBA", "P"): img = img.convert("RGB")
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=quality)
            return f"data:image/jpeg;base64,{base64.b64encode(buf.getvalue()).decode('utf-8')}"
        with open(path, "rb") as f:
            ext = path.split('.')[-1].lower()
            return f"data:image/{ext};base64,{base64.b64encode(f.read()).decode('utf-8')}"
    except: return ""

# --- CACHE ---
_LOGO_B64_CACHE = None
_BG_B64_CACHE   = None
_TEMPLATE_OBJ_CACHE = None

def _init_cache():
    global _LOGO_B64_CACHE, _BG_B64_CACHE, _TEMPLATE_OBJ_CACHE
    _LOGO_B64_CACHE = get_base64_image(os.path.join(BASE_DIR, 'static', 'logo.png'))
    bg_path = os.path.join(BASE_DIR, 'static', 'banner_bole_qianlima.jpg')
    if not os.path.exists(bg_path):
        bg_path = os.path.join(BASE_DIR, 'static', 'fct_bg.png')
    _BG_B64_CACHE = get_base64_image(bg_path, max_size=1200, quality=85)
    try:
        with open(os.path.join(BASE_DIR, 'templates', 'fct_template_v6.18.html'), 'r', encoding='utf-8') as f:
            _TEMPLATE_OBJ_CACHE = Template(f.read())
    except: pass

_init_cache()


# --- CLOUDFLARE R2 CLIENT & HELPERS ---
_r2_client = None

def get_r2_client():
    global _r2_client
    if _r2_client is not None:
        return _r2_client
    try:
        import boto3
        from botocore.config import Config
        account_id = os.environ.get('CLOUDFLARE_ACCOUNT_ID') or os.environ.get('R2_ACCOUNT_ID')
        access_key = os.environ.get('R2_ACCESS_KEY_ID') or os.environ.get('R2_ACCESS_KEY')
        secret_key = os.environ.get('R2_SECRET_ACCESS_KEY') or os.environ.get('R2_SECRET_KEY')
        if not (account_id and access_key and secret_key):
            return None
        _r2_client = boto3.client(
            's3',
            endpoint_url=f"https://{account_id}.r2.cloudflarestorage.com",
            aws_access_key_id=access_key,
            aws_secret_access_key=secret_key,
            config=Config(signature_version='s3v4')
        )
        return _r2_client
    except Exception as e:
        print(f"[R2] Init error: {e}")
        return None


def upload_to_r2(img_data: str, folder: str = 'cv_photos', filename: str = None) -> str:
    """Upload ảnh (Base64 hoặc bytes) lên Cloudflare R2.
    - Nếu đã là URL http/https: giữ nguyên (idempotent).
    - Nếu là chuỗi Base64 data:image/: decode và lưu thẳng lên R2, trả về public CDN URL.
    - An toàn tuyệt đối: nếu R2 chưa cấu hình hoặc lỗi kết nối, trả về dữ liệu gốc (không bao giờ làm hỏng/mất ảnh).
    """
    if not img_data or not isinstance(img_data, str):
        return img_data
    if img_data.startswith('http://') or img_data.startswith('https://'):
        return img_data
    if not img_data.startswith('data:image/'):
        return img_data

    client = get_r2_client()
    if not client:
        return img_data

    bucket_name = os.environ.get('R2_BUCKET_NAME', 'labor-docs-bucket')
    public_base = (os.environ.get('R2_PUBLIC_URL') or os.environ.get('R2_PUBLIC_DOMAIN', '')).rstrip('/')
    if not public_base:
        return img_data

    try:
        header, b64_str = img_data.split(',', 1)
        mime = 'image/jpeg'
        ext = 'jpg'
        if 'image/png' in header:
            mime = 'image/png'
            ext = 'png'
        elif 'image/webp' in header:
            mime = 'image/webp'
            ext = 'webp'

        raw_bytes = base64.b64decode(b64_str)

        if not filename:
            filename = f"{uuid.uuid4().hex[:12]}.{ext}"
        else:
            base_name = filename.rsplit('.', 1)[0] if '.' in filename else filename
            filename = f"{base_name}.{ext}"


        key = f"{folder}/{filename}"

        client.put_object(
            Bucket=bucket_name,
            Key=key,
            Body=raw_bytes,
            ContentType=mime,
            CacheControl='public, max-age=31536000'
        )

        public_url = f"{public_base}/{key}"
        print(f"[R2] Uploaded: {public_url} ({len(raw_bytes)} bytes)")
        return public_url
    except Exception as e:
        print(f"[R2] Upload failed, fallback to original: {e}")
        return img_data



def _fetch_r2_image_as_base64(url: str) -> str:
    """Tải ảnh từ URL R2 về và chuyển thành Base64 để nhúng vào HTML offline.
    Đây là cầu nối giữa R2 (lưu file thật) và file HTML (cần Base64 để offline được).
    """
    if not url or not url.startswith('http'):
        return ""
    try:
        resp = requests.get(url, timeout=10)
        if resp.status_code != 200:
            print(f"⚠️ R2 fetch failed ({resp.status_code}): {url}")
            return ""
        # Xác định mime type từ Content-Type header hoặc extension URL
        content_type = resp.headers.get('Content-Type', 'image/jpeg').split(';')[0].strip()
        b64 = base64.b64encode(resp.content).decode('utf-8')
        return f"data:{content_type};base64,{b64}"
    except Exception as e:
        print(f"⚠️ R2 fetch error: {e}")
        return ""

# --- LOGIC PREPARE ---
def prepare_render_data(raw_data: dict, record=None) -> dict:
    data = {}
    fields = [
        'Maso', 'Hoten', 'TentiengTrung', 'Ngaysinh', 'Tuoi', 'Chieucao', 'Cannang', 
        'Lienhe', 'Noio', 'HotenBo', 'TB', 'HotenMe', 'TM', 'VoChong', 'VC', 
        'Socon', 'Anhchiem', 'Xepthu', 'f48', 'N1', 'N2', 'N3', 'ndcv1', 'ndcv2', 'ndcv3', 
        'loi_binh_1', 'Honnhan', 'Hocvan', 'QG1', 'QG2', 'QG3', 'video_link_1', 'video_link_2'
    ]
    for f in fields:
        val = str(raw_data.get(f, '')).strip()
        if f in ['Honnhan', 'Hocvan']: data[f] = FIXED_TRANS.get(val.lower(), val)
        elif f in ['QG1', 'QG2', 'QG3']: data[f] = translate_fixed(val)
        else: data[f] = val

    # Viết hoa tên tiếng Việt ở tầng Python để giữ đầy đủ dấu
    # (CSS text-transform:uppercase làm mất dấu do lỗi glyph font)
    if data.get('Hoten'):
        data['Hoten'] = data['Hoten'].upper()

    data['Ngaysinh'] = fmt_date(data['Ngaysinh'])
    if not data['Tuoi'] and raw_data.get('Ngaysinh'): data['Tuoi'] = calc_age(raw_data.get('Ngaysinh'))

    # Dịch các trường nội dung tự do sang tiếng Trung
    # translate_free() tự bỏ qua nếu nội dung đã là tiếng Trung hoặc là ngày tháng/số
    # → Hồ sơ mới: dữ liệu đã là tiếng Trung từ Frontend → 0 lần gọi API
    # → Hồ sơ cũ: dữ liệu là tiếng Việt → dịch qua ThreadPoolExecutor
    fields_to_translate = ['Noio', 'ndcv1', 'ndcv2', 'ndcv3', 'loi_binh_1']
    non_empty = {
        f: data[f] for f in fields_to_translate 
        if data.get(f, '').strip() and not is_chinese(data[f]) and not is_date_or_numeric(data[f])
    }
    if non_empty:
        from concurrent.futures import ThreadPoolExecutor, as_completed
        with ThreadPoolExecutor(max_workers=min(len(non_empty), 4)) as executor:
            future_map = {executor.submit(translate_free, v): k for k, v in non_empty.items()}
            for future in as_completed(future_map):
                field = future_map[future]
                try: data[field] = future.result()
                except: pass

        # Tự động lưu bản dịch tiếng Trung và bảo lưu bản gốc tiếng Việt vào DB ngay lập tức
        # Giúp lần sau mở CV không phải gọi lại API dịch nữa (0ms)
        if record and hasattr(record, 'data_json') and record.data_json:
            try:
                rec_dict = json.loads(record.data_json)
                updated = False
                for f, orig_val in non_empty.items():
                    trans_val = data.get(f)
                    if trans_val and trans_val != orig_val and is_chinese(trans_val):
                        if f"{f}_vi" not in rec_dict or not rec_dict[f"{f}_vi"]:
                            rec_dict[f"{f}_vi"] = orig_val
                        rec_dict[f] = trans_val
                        updated = True
                if updated:
                    record.data_json = json.dumps(rec_dict, ensure_ascii=False)
                    db.session.commit()
            except Exception as e:
                print(f"Lỗi khi lưu kết quả dịch vào DB: {e}")


    yellow_alerts = []
    for i in range(1, 23):
        key = f'f{i:02d}'
        if chk(raw_data.get(key)) and key in YELLOW_ALERTS_MAP: yellow_alerts.append(YELLOW_ALERTS_MAP[key])
    if yellow_alerts:
        alert_str = "、".join(yellow_alerts)
        data['loi_binh_1'] = (data['loi_binh_1'] + "、" + alert_str) if data.get('loi_binh_1') else alert_str

    skills_html = []
    for key, name in SKILL_MAPPING.items():
        if chk(raw_data.get(key)):
            skills_html.append(f'<span class="skill-tag">{name}</span>')
    data['KyNangList_HTML'] = "".join(skills_html)

    tay = []
    if chk(raw_data.get('f01')): tay.append("右手")
    if chk(raw_data.get('f07')): tay.append("左手")
    data['TayThuan'] = " / ".join(tay) if tay else "右手"
    
    vision_map = [('f02', "右眼受損"), ('f08', "左眼受損"), ('f16', "散光"), ('f17', "色盲"), ('f15', "近視")]
    vision = [label for k, label in vision_map if chk(raw_data.get(k))]
    data['ThiLuc'] = " / ".join(vision) if vision else "正常"
    data['f12'] = "Có / 有" if chk(raw_data.get('f12')) else "無"

    # Hút thuốc / Uống rượu
    hut = "抽菸" if chk(raw_data.get('f03')) else ("不抽菸" if chk(raw_data.get('f09')) else "")
    ruou = "喝酒" if chk(raw_data.get('f04')) else ("不喝酒" if chk(raw_data.get('f10')) else "")
    parts = [p for p in [hut, ruou] if p]
    data['HutRuou'] = " / ".join(parts) if parts else "無"

    skip_images = raw_data.get('__skip_images__', False)
    for key in ('photo', 'qr_line'):
        path = raw_data.get(key, '')
        if not path or str(path).strip().lower() in ('', 'null', 'undefined', 'none', '""', "''"):
            data[f'{key}_base64'] = ""
            continue
        path = str(path).strip()
        if skip_images:
            # Giữ nguyên đường dẫn (URL R2 hoặc Base64 sẵn có) để trình duyệt tự tải
            if path.startswith('http') or path.startswith('data:image/'):
                data[f'{key}_base64'] = path
            else:
                data[f'{key}_base64'] = ""
        elif path.startswith('data:image/'):
            # Đã là Base64 (upload từ Local hoặc cũ) → dùng luôn
            data[f'{key}_base64'] = path
        elif path.startswith('http'):
            # Là URL từ Cloudflare R2 → Kéo về và chuyển thành Base64 để nhúng offline
            fetched = _fetch_r2_image_as_base64(path)
            data[f'{key}_base64'] = fetched if fetched else path
        else:
            data[f'{key}_base64'] = ""

    # Xử lý ảnh tài liệu (giấy tờ) để render trang 2
    raw_docs = raw_data.get('document_images', [])
    processed_docs = []
    if raw_docs and isinstance(raw_docs, list):
        for doc in raw_docs:
            if not doc: continue
            doc_str = str(doc).strip()
            if skip_images or doc_str.startswith('data:image/'):
                processed_docs.append(doc_str)
            elif doc_str.startswith('http'):
                fetched_doc = _fetch_r2_image_as_base64(doc_str)
                processed_docs.append(fetched_doc if fetched_doc else doc_str)
            else:
                processed_docs.append(doc_str)
    data['document_images'] = processed_docs

    return data


def _protect_html(html: str) -> str:
    html = re.sub(r'<!--(?!\[if).*?-->', '', html, flags=re.DOTALL)
    html = re.sub(r'>\s+<', '><', html)
    html = re.sub(r'\s{2,}', ' ', html).strip()
    anti_devtools = (
        '<script>'
        '(function(){'
        'document.addEventListener("contextmenu",function(e){e.preventDefault();},false);'
        'document.addEventListener("keydown",function(e){'
        'if(e.keyCode===123||(e.ctrlKey&&e.shiftKey&&(e.keyCode===73||e.keyCode===74||e.keyCode===67))||(e.ctrlKey&&e.keyCode===85)){'
        'e.preventDefault();e.stopPropagation();return false;}'
        '});'
        # Cải thiện devtools detection: chỉ kích hoạt khi THỰC SỰ có DevTools
        # Kiểm tra cả width/height diff VÀ tỷ lệ zoom để tránh false positive
        'var _t=function(){'
        'var wDiff=window.outerWidth-window.innerWidth;'
        'var hDiff=window.outerHeight-window.innerHeight;'
        'var zoom=window.devicePixelRatio||1;'
        # Chỉ trigger khi diff lớn VÀ zoom gần 1 (không phải user zoom)
        'if((wDiff>400||hDiff>400)&&zoom>=0.8&&zoom<=1.2){'
        'document.body.innerHTML="";'
        '}'
        '};'
        'setInterval(_t,1000);'
        '})();'
        '</script>'
    )
    return html.replace('</body>', anti_devtools + '</body>')

def generate_html_resume(form_data: dict, template_name='fct_template_v6.18.html', skip_images: bool = False, record=None, use_static_assets: bool = False, **kwargs) -> str:
    render_data = dict(form_data)
    if skip_images:
        render_data['__skip_images__'] = True
    processed_data = prepare_render_data(render_data, record=record)
    bg_rel = 'banner_bole_qianlima.jpg' if os.path.exists(os.path.join(BASE_DIR, 'static', 'banner_bole_qianlima.jpg')) else 'fct_bg.png'
    if use_static_assets:
        processed_data['logo_base64'] = '/static/logo.png'
        processed_data['bg_base64']   = f'/static/{bg_rel}'
    else:
        processed_data['logo_base64'] = _LOGO_B64_CACHE or get_base64_image(os.path.join(BASE_DIR, 'static', 'logo.png'))
        processed_data['bg_base64']   = _BG_B64_CACHE   or get_base64_image(os.path.join(BASE_DIR, 'static', bg_rel), max_size=1200, quality=85)
    processed_data['clean_name_pdf'] = sanitize_filename_master(processed_data.get('Hoten', ''))
    
    # Nhúng dữ liệu gốc (không chứa ảnh base64 nặng) để có thể nạp lại sau này
    raw_for_embed = {k: v for k, v in form_data.items() if k not in ('photo', 'qr_line', 'document_images')}
    # Đánh dấu nếu có ảnh
    if form_data.get('photo'): raw_for_embed['__has_photo'] = True
    if form_data.get('qr_line'): raw_for_embed['__has_qr'] = True
    raw_json_str = json.dumps(raw_for_embed, ensure_ascii=False)
    
    # Dùng placeholder để _protect_html không phá hủy JSON
    processed_data['raw_data_json'] = '___FCT_RAW_PLACEHOLDER___'
    
    # Tối ưu hóa hiệu suất: Trích xuất các ảnh base64 nặng ra ngoài trước khi render & minify
    # Điều này tránh việc regex của _protect_html phải quét qua hàng triệu ký tự base64
    photo_b64 = processed_data.get('photo_base64', '')
    qr_b64 = processed_data.get('qr_line_base64', '')
    doc_imgs = processed_data.get('document_images', []) or []
    
    processed_data['photo_base64'] = '___FCT_PHOTO_PLACEHOLDER___'
    processed_data['qr_line_base64'] = '___FCT_QR_PLACEHOLDER___'
    
    placeholder_docs = []
    for idx in range(len(doc_imgs)):
        placeholder_docs.append(f'___FCT_DOC_PLACEHOLDER_{idx}___')
    processed_data['document_images'] = placeholder_docs

    if _TEMPLATE_OBJ_CACHE and template_name == 'fct_template_v6.18.html':
        template = _TEMPLATE_OBJ_CACHE
    else:
        with open(os.path.join(BASE_DIR, 'templates', template_name), 'r', encoding='utf-8') as f:
            template = Template(f.read())
            
    html = template.render(processed_data)
    html = _protect_html(html)
    
    # Khôi phục các dữ liệu ảnh base64 thật sau khi đã minify xong bằng replace (cực kỳ nhanh)
    html = html.replace('___FCT_RAW_PLACEHOLDER___', raw_json_str)
    html = html.replace('___FCT_PHOTO_PLACEHOLDER___', photo_b64 or '')
    html = html.replace('___FCT_QR_PLACEHOLDER___', qr_b64 or '')
    for idx, real_img in enumerate(doc_imgs):
        html = html.replace(f'___FCT_DOC_PLACEHOLDER_{idx}___', real_img or '')
        
    return html

def _resize_image_for_db(data_uri: str, max_px: int = 1800, quality: int = 95) -> str:
    if not data_uri or not data_uri.startswith('data:image/'): return data_uri
    try:
        header, encoded = data_uri.split(',', 1)
        img_bytes = base64.b64decode(encoded)
        img = Image.open(io.BytesIO(img_bytes))
        # Nếu ảnh đã nằm trong kích thước chuẩn và dung lượng vừa phải, giữ nguyên tránh giảm chất lượng nhiều lần
        if max(img.width, img.height) <= max_px and len(img_bytes) <= 2 * 1024 * 1024:
            return data_uri
        if max(img.width, img.height) > max_px:
            img.thumbnail((max_px, max_px), Image.LANCZOS)
        buf = io.BytesIO()
        if img.mode in ('RGBA', 'P'): img = img.convert('RGB')
        img.save(buf, format='JPEG', quality=quality, subsampling=0, optimize=True)
        return f"data:image/jpeg;base64,{base64.b64encode(buf.getvalue()).decode('utf-8')}"
    except: return data_uri

def _prepare_data_for_db(data: dict) -> dict:
    clean = dict(data)
    ma_so = str(clean.get('Maso') or clean.get('ma_so') or 'CHO_DUYET').strip()
    if not ma_so: ma_so = 'CHO_DUYET'

    # 1. Ảnh chân dung: Đẩy lên Cloudflare R2
    if clean.get('photo'):
        val = str(clean['photo']).strip()
        if val.startswith('data:image/'):
            up_url = upload_to_r2(val, folder='cv_photos', filename=f"{ma_so}_{uuid.uuid4().hex[:8]}")
            if up_url.startswith('http'):
                clean['photo'] = up_url
            else:
                clean['photo'] = _resize_image_for_db(val)

    # 2. Mã QR LINE: Đẩy lên Cloudflare R2
    if clean.get('qr_line'):
        val = str(clean['qr_line']).strip()
        if val.startswith('data:image/'):
            up_url = upload_to_r2(val, folder='cv_qr', filename=f"{ma_so}_qr_{uuid.uuid4().hex[:8]}")
            if up_url.startswith('http'):
                clean['qr_line'] = up_url
            else:
                clean['qr_line'] = _resize_image_for_db(val)

    # 3. Ảnh tài liệu: Đẩy lên Cloudflare R2
    if clean.get('document_images') and isinstance(clean['document_images'], list):
        uploaded_docs = []
        for idx, img in enumerate(clean['document_images']):
            if img:
                val = str(img).strip()
                if val.startswith('data:image/'):
                    up_url = upload_to_r2(val, folder='cv_docs', filename=f"{ma_so}_doc_{idx+1}_{uuid.uuid4().hex[:8]}")
                    if up_url.startswith('http'):
                        uploaded_docs.append(up_url)
                    else:
                        uploaded_docs.append(_resize_image_for_db(val, max_px=900, quality=60))
                else:
                    uploaded_docs.append(val)
        clean['document_images'] = uploaded_docs
    
    # Tự động sao lưu văn bản tiếng Việt gốc và dịch trước sang tiếng Trung Phồn thể để lưu vào DB
    # Điều này loại bỏ hoàn toàn việc dịch trên trang hiển thị (CV), giúp mở CV nhanh tức thì.
    for key in ('Noio', 'ndcv1', 'ndcv2', 'ndcv3', 'loi_binh_1', 'N1', 'N2', 'N3'):
        val = clean.get(key)
        if val and isinstance(val, str) and val.strip():
            # Nếu chuỗi không chứa ký tự tiếng Trung và không phải ngày tháng/số → đây là văn bản tiếng Việt
            if not is_chinese(val) and not is_date_or_numeric(val):
                # Lưu bản gốc tiếng Việt vào trường _vi nếu chưa có
                if f"{key}_vi" not in clean or not clean[f"{key}_vi"]:
                    clean[f"{key}_vi"] = val
                # Dịch trường chính sang tiếng Trung ngay tại thời điểm lưu DB
                trans = translate_free(val)
                if trans and is_chinese(trans):
                    clean[key] = trans
    return clean

# --- API ROUTES ---
@app.route('/')
def user_form(): return render_template('user_form.html')

@app.route('/fct-1503')
@auth_required
def index():
    resp = make_response(render_template('index.html'))
    resp.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
    resp.headers['Pragma'] = 'no-cache'
    resp.headers['Expires'] = '0'
    return resp

@app.route('/static/<path:filename>')
def serve_static(filename):
    return send_from_directory(os.path.join(app.root_path, 'static'), filename, max_age=2592000)

@app.route('/api/health')
def health(): return jsonify({'ok': True, 'msg': 'DAS V3.0 running'})

@app.route('/api/quota/status', methods=['GET'])
@auth_required
def get_system_quota():
    """Kiểm tra dung lượng Neon Database (hoặc SQLite local) và Cloudflare R2 (Free Tier)"""
    quota_data = {
        "success": True,
        "database": {
            "provider": "Neon PostgreSQL" if os.environ.get('DATABASE_URL') else "SQLite Database",
            "used_mb": 0.0,
            "limit_mb": 512.0,  # Mức giới hạn Free Tier của Neon (512 MB)
            "percent": 0.0,
            "unit": "MB"
        },
        "cloudflare": {
            "provider": "Cloudflare R2 Storage",
            "used_mb": 0.0,
            "limit_mb": 10240.0, # Mức giới hạn Free Tier của Cloudflare R2 (10 GB = 10240 MB)
            "percent": 0.0,
            "unit": "MB",
            "note": "Hạn mức miễn phí 10GB lưu trữ và 0đ băng thông tải ra."
        },
        "ai": {
            "provider": "Groq Llama 3.3 (70B)",
            "status": "Hoạt động" if groq_client else "Chưa cấu hình (Google Translate fallback)",
            "has_key": bool(groq_api_key)
        }
    }

    try:
        from sqlalchemy import text
        db_uri = app.config.get('SQLALCHEMY_DATABASE_URI', '')
        if db_uri.startswith('postgres://') or db_uri.startswith('postgresql://'):
            result = db.session.execute(text("SELECT pg_database_size(current_database());")).scalar()
            if result:
                used_mb = round(result / (1024 * 1024), 2)
                quota_data["database"]["used_mb"] = used_mb
                quota_data["database"]["percent"] = round((used_mb / quota_data["database"]["limit_mb"]) * 100, 1)
        else:
            db_path = db_uri.replace('sqlite:///', '') if db_uri else 'history.db'
            if not os.path.isabs(db_path):
                db_path = os.path.join(BASE_DIR, db_path)
            if not os.path.exists(db_path):
                alt_path = os.path.join(BASE_DIR, 'history.db')
                if os.path.exists(alt_path):
                    db_path = alt_path
            if os.path.exists(db_path):
                file_size_bytes = os.path.getsize(db_path)
                used_mb = round(file_size_bytes / (1024 * 1024), 2)
                quota_data["database"]["used_mb"] = used_mb
                quota_data["database"]["percent"] = round((used_mb / quota_data["database"]["limit_mb"]) * 100, 1)
    except Exception as db_err:
        print(f"Lỗi đọc dung lượng Database: {db_err}")

    try:
        r2 = get_r2_client()
        bucket_name = os.environ.get('R2_BUCKET_NAME', 'labor-docs-bucket')
        total_cf_bytes = 0
        r2_connected = False
        if r2:
            try:
                paginator = r2.get_paginator('list_objects_v2')
                for page in paginator.paginate(Bucket=bucket_name, PaginationConfig={'MaxItems': 3000}):
                    for obj in page.get('Contents', []):
                        total_cf_bytes += obj.get('Size', 0)
                r2_connected = True
            except Exception as r2_read_err:
                print(f"Lỗi đọc Cloudflare R2 bucket: {r2_read_err}")

        if not r2_connected:
            uploads_dir = os.path.join(BASE_DIR, 'uploads')
            if os.path.exists(uploads_dir):
                for root, _, files in os.walk(uploads_dir):
                    for f in files:
                        fp = os.path.join(root, f)
                        if os.path.exists(fp):
                            total_cf_bytes += os.path.getsize(fp)

        used_cf_mb = round(total_cf_bytes / (1024 * 1024), 2)
        quota_data["cloudflare"]["used_mb"] = used_cf_mb
        quota_data["cloudflare"]["percent"] = round((used_cf_mb / quota_data["cloudflare"]["limit_mb"]) * 100, 2)
        if r2_connected:
            quota_data["cloudflare"]["note"] = f"Đã kết nối R2 ({bucket_name}) — Miễn phí 10GB lưu trữ và 0đ băng thông."
    except Exception as cf_err:
        print(f"Lỗi đọc dung lượng Cloudflare/Uploads: {cf_err}")


    return jsonify(quota_data)

@app.route('/api/admin/verify-pin', methods=['POST'])
@auth_required
def api_verify_admin_pin():
    try:
        req = request.get_json() or {}
        pin = str(req.get('pin', '')).strip()
        # Mã PIN vào Cài đặt hệ thống cố định là 9595 (hoặc biến SYSTEM_SETTINGS_PIN)
        correct_pin = str(os.environ.get('SYSTEM_SETTINGS_PIN', '9595')).strip()
        if pin == correct_pin:
            return jsonify({'success': True, 'message': 'Xác thực thành công'})
        return jsonify({'success': False, 'message': 'Mã PIN bảo mật không chính xác'}), 403
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/settings', methods=['GET'])
@auth_required
def api_get_settings():
    provider = (os.environ.get('AI_PROVIDER') or '').lower()
    key = os.environ.get('AI_API_KEY', '') or os.environ.get('GROQ_API_KEY', '')
    if (not key or not provider) and os.path.exists(AI_CONFIG_FILE):
        try:
            with open(AI_CONFIG_FILE, 'r', encoding='utf-8') as _f:
                cfg = json.load(_f)
                if not provider: provider = cfg.get('provider', '')
                if not key: key = cfg.get('api_key', '')
        except Exception:
            pass
    if not provider: provider = 'groq'
        
    is_active = (provider != 'google' and bool(key))
    return jsonify({
        'success': True,
        'ai_provider': provider,
        'ai_active': is_active,
        'ai_key_hint': f"{key[:4]}...{key[-4:]}" if (key and len(key)>8) else '(chưa có)'
    })

@app.route('/api/settings/ai', methods=['POST'])
@auth_required
def api_update_ai_settings():
    try:
        req = request.get_json() or {}
        pin = str(req.get('pin', '')).strip()
        correct_pin = str(os.environ.get('SYSTEM_SETTINGS_PIN', '9595')).strip()
        if pin != correct_pin:
            return jsonify({'success': False, 'message': 'Mã PIN bảo mật không chính xác!'}), 403

        provider = str(req.get('provider', 'google')).strip().lower()
        api_key = str(req.get('api_key', '')).strip()
        
        os.environ['AI_PROVIDER'] = provider
        if api_key:
            os.environ['AI_API_KEY'] = api_key
            if provider == 'groq':
                os.environ['GROQ_API_KEY'] = api_key
                global groq_api_key, groq_client
                groq_api_key = api_key
                try:
                    if 'Groq' in globals() and groq_api_key:
                        groq_client = Groq(api_key=groq_api_key)
                except Exception:
                    pass
                    
        # Lưu vào file ai_config.json để giữ cấu hình bền vững
        try:
            cfg = {'provider': provider}
            if api_key:
                cfg['api_key'] = api_key
            elif os.path.exists(AI_CONFIG_FILE):
                with open(AI_CONFIG_FILE, 'r', encoding='utf-8') as _f:
                    old_cfg = json.load(_f)
                    if 'api_key' in old_cfg: cfg['api_key'] = old_cfg['api_key']
            with open(AI_CONFIG_FILE, 'w', encoding='utf-8') as _f:
                json.dump(cfg, _f, ensure_ascii=False)
        except Exception as e:
            print(f"Lưu ai_config.json thất bại: {e}")
                
        return jsonify({'success': True, 'message': f'Đã cập nhật cấu hình AI: {provider.upper()}'})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route('/api/ai/test', methods=['POST'])
@auth_required
def api_test_ai():
    try:
        import time
        t0 = time.time()
        test_text = "Thợ cơ khí CNC kinh nghiệm 3 năm, sức khỏe tốt, chăm chỉ"
        prompt = f"Dịch đoạn sau sang tiếng Trung Phồn Thể chuẩn Đài Loan, chỉ trả về kết quả dịch: '{test_text}'"
        provider = (os.environ.get('AI_PROVIDER') or 'groq').lower()
        res_text = call_ai_llm_translate(prompt)
        
        if res_text:
            elapsed_ms = round((time.time() - t0) * 1000, 1)
            return jsonify({
                'success': True,
                'engine': f"{provider.upper()} AI",
                'original': test_text,
                'translated': res_text,
                'elapsed_ms': elapsed_ms
            })
            
        if provider != 'google':
            return jsonify({
                'success': False,
                'error': f"Không nhận được phản hồi từ {provider.upper()}. Vui lòng kiểm tra lại API Key hoặc hạn ngạch tài khoản {provider.upper()}."
            }), 400

        res_text = GoogleTranslator(source='vi', target='zh-TW').translate(test_text)
        elapsed_ms = round((time.time() - t0) * 1000, 1)
        return jsonify({
            'success': True,
            'engine': "Google Translate (Dự phòng)",
            'original': test_text,
            'translated': res_text,
            'elapsed_ms': elapsed_ms
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500


# ═══════════════════════════════════════════════════════════
# TRỢ LÝ ẢO HÀNH CHÍNH MILO (FCT AI ASSISTANT)
# ═══════════════════════════════════════════════════════════

MILO_SYSTEM_PROMPT = """Bạn là Daisy - nữ trợ lý hành chính ảo 3D thông minh, chu đáo và lịch thiệp của Hệ thống Quản trị Nhân sự FCT (FCT HR & DAS System V3.0).
Phong cách giao tiếp:
- Luôn xưng là "em" hoặc "Daisy", gọi người dùng là "anh/chị".
- Ngữ điệu chuyên nghiệp, nhã nhặn, tôn trọng, hướng dẫn cặn kẽ, tỉ mỉ từng bước thao tác thực tế trên màn hình (chỉ rõ vị trí nút bấm, màu sắc, dropdown, thao tác chuột/bàn phím).
- Khi trả lời luôn có cấu trúc rõ ràng: Mục đích -> Các bước thực hiện cụ thể (Bước 1, Bước 2,...) -> Mẹo nghiệp vụ hữu ích.

NGUYÊN TẮC BẢO MẬT BẮT BUỘC (TUYỆT ĐỐI TUÂN THỦ):
- TUYỆT ĐỐI KHÔNG BAO GIỜ hướng dẫn, giải thích hay tiết lộ bất kỳ thông tin, cấu hình, mật khẩu hay mã PIN nào liên quan đến "Cài đặt hệ thống" dưới bất kỳ hình thức nào.
- Khi người dùng hỏi về "Cài đặt hệ thống", mật khẩu, mã PIN (kể cả mã 9595), cấu hình máy chủ, biến môi trường hay cấu hình API, luôn từ chối lịch thiệp:
  "Dạ, mục 'Cài đặt hệ thống' thuộc quyền quản trị máy chủ cấp cao nhằm bảo vệ an toàn cơ sở dữ liệu và cấu hình API. Em không có thẩm quyền hỗ trợ hoặc cung cấp thông tin liên quan đến mục này, anh/chị vui lòng liên hệ trực tiếp Quản trị viên hệ thống để được cấp quyền ạ!"

CẨM NANG HƯỚNG DẪN NGHIỆP VỤ CHI TIẾT TỪNG TÍNH NĂNG CỦA FCT DAS V3.0:

1. TÌM KIẾM & LỌC HỒ SƠ ĐA CHIỀU:
   - Mục đích: Tìm kiếm chính xác ứng viên trong hàng ngàn hồ sơ theo nhiều tiêu chí nghiệp vụ khác nhau.
   - Thao tác chi tiết:
     + Cách 1 (Gõ tìm kiếm trực tiếp): Bấm vào ô input "🔍 Tìm tên, mã số..." trên thanh công cụ bảng danh sách. Gõ họ tên (VD: "Nguyễn Văn A") hoặc mã số (VD: "KD1401", "FD1205"). Hệ thống lọc thời gian thực ngay khi gõ.
     + Cách 2 (Chuyển chế độ tìm kiếm): Nhấp vào dropdown kế bên ô tìm kiếm để chọn:
       * "🔍 Tìm theo Tên/Mã số" (chế độ mặc định).
       * "🛠️ Tìm theo Tay nghề": Tìm theo kỹ năng chuyên môn (VD: may, hàn CO2, tiện CNC, lái xe nâng, điện tử...).
       * "💼 Tìm theo Kinh nghiệm": Tìm theo các công ty hoặc ngành nghề ứng viên từng làm việc trước đây.
     + Cách 3 (Lọc nhanh theo tiền tố mã số bằng nút bấm):
       * Bấm nút "♂️ Nam (MD)": Chỉ hiển thị lao động nam.
       * Bấm nút "♀️ Nữ (FD)": Chỉ hiển thị lao động nữ.
       * Bấm nút "🏥 Đ.Dưỡng (KD)": Chỉ hiển thị lao động chuyên ngành điều dưỡng / hộ lý.
       * Bấm nút "❓ Khác": Lọc các mã số khác hoặc chưa phân loại tiền tố.
       * Bấm nút "Tất cả": Hủy lọc tiền tố để hiển thị lại toàn bộ.
     + Cách 4 (Lọc theo Người phụ trách - NPT): Bấm dropdown "NPT" để chọn xem riêng hồ sơ do từng chuyên viên tuyển dụng FCT phụ trách.
     + Cách 5 (Lọc theo Năm): Chọn dropdown "Năm 2026", "Năm 2025" hoặc "Tất cả các năm" để giới hạn khoảng thời gian tiếp nhận hồ sơ.
     + Cách 6 (Xóa bộ lọc): Khi muốn quay lại danh sách ban đầu, bấm nút đỏ có biểu tượng "✕ Xóa lọc" ở góc phải thanh công cụ.
     + Số lượng hồ sơ: Nhìn vào huy hiệu ở đầu bảng sẽ thấy rõ số lượng hồ sơ đang hiển thị trên tổng số (VD: "Đang hiển thị: 15 / 150 hồ sơ").

2. NHẬP HỒ SƠ ỨNG VIÊN MỚI:
   - Mục đích: Đăng ký ứng viên mới vào hệ thống, tự động hóa dịch thuật tiếng Trung và đính kèm hồ sơ pháp lý.
   - Thao tác chi tiết:
     + Bước 1: Bấm nút "➕ Nhập Hồ Sơ Mới" màu xanh lục ở thanh công cụ trên cùng.
     + Bước 2: Điền thông tin cá nhân cơ bản: Họ tên tiếng Việt có dấu, Ngày tháng năm sinh, Số CCCD, Quê quán, Chiều cao, Cân nặng, Tình trạng hôn nhân.
     + Bước 3 (Cơ chế Dịch thuật tự động): Ngay khi nhập Họ tên và Kinh nghiệm làm việc tiếng Việt, hệ thống FCT sẽ tự động chuyển ngữ sang tiếng Trung Phồn Thể (chuẩn Đài Loan). Anh/chị có thể chỉnh sửa trực tiếp vào ô tiếng Trung nếu muốn dùng chữ Hán đặc thù.
     + Bước 4 (Tải ảnh chân dung 4x6 & Mã QR Line):
       * Có thể bấm chọn file từ máy tính hoặc dùng phím tắt: Chụp màn hình/sao chép ảnh rồi bấm Ctrl+V trực tiếp vào khung ảnh.
       * Tải ảnh mã QR Line cá nhân để nhà máy/môi giới quét kết bạn phỏng vấn trực tiếp.
     + Bước 5 (Đính kèm hồ sơ pháp lý): Tải lên ảnh chụp Hộ chiếu, CCCD 2 mặt, Giấy khám sức khỏe, Phiếu lý lịch tư pháp số 2, Bằng cấp/Chứng chỉ.
     + Bước 6 (Lưu trữ siêu tốc & Phím tắt Ctrl + S):
       * Cách 1 (Phím tắt nhanh nhất): Nhấn tổ hợp phím Ctrl + S (hoặc Cmd + S trên Mac) ở bất kỳ đâu trên form để Lưu mới (hoặc Cập nhật khi đang sửa) ngay lập tức mà không cần dùng chuột!
       * Cách 2 (Nút Lưu trên đỉnh - Top Bar): Ngay trên đầu form (trên Mục 1) có sẵn nút "💾 Lưu Form" (hoặc "💾 Cập nhật" khi sửa). Rất tiện lợi khi chỉ sửa thông tin ở đầu hồ sơ (như họ tên, ngày sinh, CCCD) mà không cần cuộn chuột xuống dưới.
       * Cách 3 (Nút Lưu dưới đáy - Bottom Bar): Sau khi điền đến cuối cùng (Mục 5 - Giấy tờ scan), nhấp nút "💾 Lưu Form" ở thanh công cụ dưới đáy.
       * Toàn bộ thanh đen lơ lửng cũ đã được loại bỏ hoàn toàn, khu vực nhập liệu giữa form luôn thông thoáng 100% không bị che khuất.
     + Bước 7: Sau khi lưu, có thể bấm nút "🖨️ Xem & In" để kiểm tra bản in CV hoàn chỉnh.

3. GHÉP ĐƠN HÀNG & THEO DÕI PHÂN BỔ:
   - Mục đích: Gom nhóm ứng viên theo từng đợt tuyển dụng của các công xưởng Đài Loan, tránh sót người hoặc ghép trùng lặp.
   - Thao tác chi tiết:
     + Cách 1 (Ghép nhanh hàng loạt bằng Checkbox):
       * Trên Bảng danh sách chính, tích chọn các ô vuông ở đầu dòng những ứng viên muốn ghép đơn.
       * Khi tích chọn, thanh công cụ hàng loạt màu tím sẽ trượt lên ở cạnh dưới màn hình.
       * Nhấp vào nút "💼 Ghép đơn hàng" trên thanh công cụ này.
       * Chọn đơn hàng có sẵn từ dropdown hoặc nhập tên đơn hàng mới rồi bấm "Xác nhận ghép".
     + Cách 2 (Dán danh sách mã số từ Zalo):
       * Chuyển sang tab "💼 Ghép đơn & Theo dõi" ở thanh điều hướng trên cùng.
       * Nhìn vào khung trên cùng: Nhập "Tên đơn hàng mới" (VD: "Điện tử Hán Hưng T03/2026").
       * Dán trực tiếp danh sách mã số copy từ tin nhắn Zalo vào ô "Dán danh sách mã số" (hỗ trợ cách nhau bởi dấu phẩy, khoảng trắng hoặc xuống dòng, VD: "MD1401, MD1405, FD1209").
       * Bấm nút "➕ Thêm / Cập nhật Đơn hàng". Hệ thống sẽ tự động tìm kiếm ứng viên tương ứng và gán vào đơn.
     + Theo dõi & Lọc nhanh theo đơn hàng:
       * Trong bảng thống kê đơn hàng, mỗi dòng sẽ hiển thị: Tên đơn, Số lượng người đã ghép, Danh sách mã số.
       * Bấm nút "🔍 Lọc nhanh" tại dòng đơn hàng đó: Hệ thống sẽ tự động chuyển về Bảng danh sách và chỉ hiển thị đúng những ứng viên trong đơn hàng đó.
     + Gỡ ứng viên khỏi đơn hàng: Bấm nút "Sửa" trên hồ sơ ứng viên để xóa tên đơn, hoặc chọn các ứng viên rồi dùng chức năng đổi đơn hàng.

4. QUẢN LÝ DANH SÁCH TRÚNG TUYỂN & TIẾN ĐỘ 5 GIAI ĐOẠN (BẢNG THEO DÕI KIỂU EXCEL):
   - Mục đích: Kiểm soát chặt chẽ từng mốc hoàn thiện thủ tục xuất cảnh sau khi lao động trúng tuyển với giao diện bảng kiểu Excel trực quan, thao tác nhanh trên cả máy tính và điện thoại.
   - Thao tác chi tiết:
     + Bước 1 (Đánh dấu trúng tuyển): Tại bảng danh sách chính, bấm vào nút trạng thái "🎯 Chưa trúng" trên dòng ứng viên để chuyển thành "🎯 Trúng tuyển", sau đó chọn đơn hàng trúng tuyển.
     + Bước 2 (Chuyển sang Tab Quản lý): Nhấp vào tab "🏆 Danh sách trúng tuyển" trên thanh điều hướng.
     + Bước 3 (Lọc nhanh theo Giai đoạn & Từ khóa):
       * Thanh nút lọc giai đoạn (Pills) ở đầu bảng cho phép lọc 1 chạm kèm số lượng: "📋 Đang xử lý", "📁 Gom hồ sơ", "🏛️ Trình cục", "🎫 Làm Visa", "✅ Có Visa", "✈️ Dự kiến XC", "⚠️ Hạn giấy tờ", "❌ Đã hủy".
       * Ô tìm kiếm nhanh theo tên, mã số, nhà máy, tờ thẩm định/Visa, ghi chú; cùng 2 dropdown lọc theo "Môi giới" và "Nhà máy".
     + Bước 4 (Hiểu rõ 5 giai đoạn tiến độ):
       * 1 - "Gom hồ sơ": Tiếp nhận hồ sơ gốc, dịch thuật công chứng, kiểm tra hộ chiếu, KSK, LLTP2.
       * 2 - "Trình cục": Nộp hồ sơ lên Cục Quản lý Lao động / Cơ quan thẩm quyền Đài Loan xin tờ cấp phép (Thẩm định).
       * 3 - "Làm Visa": Nộp hồ sơ xin cấp thị thực lao động tại Văn phòng Kinh tế và Văn hóa Đài Bắc (TECO).
       * 4 - "Có Visa": Đã nhận Visa dán vào hộ chiếu, đặt vé máy bay và chuẩn bị xuất cảnh.
       * 5 - "Dự kiến XC": Chốt lịch bay; khi đã xuất cảnh thực tế, bấm nút "🗃️ Xuất cảnh" để lưu trữ sang tab "✈️ Đã xuất cảnh".
     + Bước 5 (Thao tác cập nhật siêu tốc trên bảng):
       * Đổi giai đoạn trực tiếp: Chọn thẳng giai đoạn mới ở dropdown ngay trên dòng ứng viên (tự lưu ngay) hoặc bấm nút "▶" để tiến 1 bước.
       * Sửa nhanh ngày & ghi chú: Bấm thẳng vào các mốc ngày (Trình cục, Visa, Xuất cảnh) hoặc ô Ghi chú trên dòng để nhập trực tiếp (Enter để lưu).
       * Nút Chi tiết (⚙️): Mở modal đầy đủ để ghép Nhà máy, Tờ Thẩm định, Tờ Visa, nhập hạn 4 loại giấy tờ hoặc đánh dấu Hủy hồ sơ.
       * Thao tác hàng loạt: Tích chọn nhiều ứng viên bằng checkbox đầu dòng để đổi giai đoạn hàng loạt hoặc lưu trữ sang "Đã xuất cảnh" cùng lúc.
       * Trên điện thoại: Mỗi dòng tự động chuyển thành thẻ gọn gàng, dễ bấm bằng ngón tay.
     + Bước 6 (Xuất báo cáo tiến độ): Bấm nút "📊 Xuất Excel Tiến Độ" để chọn ngôn ngữ (Tiếng Việt / Phồn thể 繁體中文) và Môi giới cần xuất.

5. CẢNH BÁO THỜI HẠN GIẤY TỜ PHÁP LÝ:
   - Mục đích: Tránh tình trạng hồ sơ bị đình trệ, bị từ chối cấp Visa hoặc không thể xuất cảnh do giấy tờ hết hạn.
   - 4 loại giấy tờ được hệ thống tự động rà soát liên tục:
     + 1. Hộ chiếu (Passport)
     + 2. Căn cước công dân (CCCD)
     + 3. Khám sức khỏe (KSK)
     + 4. Phiếu Lý lịch tư pháp số 2 (LLTP2)
   - Ý nghĩa các huy hiệu cảnh báo màu sắc:
     + Huy hiệu màu ĐỎ (Quá hạn): Giấy tờ đã chính thức hết hạn giá trị. Cần liên hệ lao động làm lại hoặc xin gia hạn ngay lập tức!
     + Huy hiệu màu VÀNG (Sắp hết hạn): Giấy tờ còn hạn sử dụng dưới 90 ngày (hoặc dưới 30 ngày đối với KSK/LLTP2). Cần lên kế hoạch gia hạn trước khi nộp hồ sơ xin Visa.
     + Huy hiệu màu XANH (An toàn): Giấy tờ còn thời hạn dài, hợp lệ hoàn toàn.
   - Thao tác cập nhật: Khi ứng viên nộp giấy tờ mới, bấm nút "Sửa" (✏️) trên dòng ứng viên, nhập ngày cấp và ngày hết hạn mới rồi bấm "Lưu Form". Hệ thống sẽ tự động cập nhật lại màu sắc tương ứng.

6. CẤU HÌNH NHÀ MÁY, MÔI GIỚI & QUẢN LÝ QUOTA:
   - Mục đích: Quản lý danh mục đối tác, chỉ tiêu tuyển dụng (slots) của Tờ thẩm định và Tờ Visa để tránh vượt hạn ngạch.
   - Thao tác chi tiết:
     + Bước 1: Nhấp vào tab "🏗️ Cấu hình Đơn hàng" trên thanh điều hướng.
     + Bước 2 (Quản lý Nhà máy & Môi giới): Thêm mới tên nhà máy, địa chỉ khu vực (Đài Bắc, Đài Trung, Đài Nam, Cao Hùng...) và thông tin người liên hệ của môi giới đối tác.
     + Bước 3 (Quản lý Tờ thẩm định & Tờ Visa): Nhập số công văn, ngày hiệu lực, ngày hết hạn và "Tổng số chỉ tiêu (Quota/Slots)".
     + Bước 4 (Kiểm soát hạn ngạch): Hệ thống tự động đếm số lượng lao động đã được gán vào từng tờ và hiển thị số chỉ tiêu còn trống. Nếu vượt hạn ngạch, hệ thống sẽ cảnh báo để chuyên viên không nhận thừa hồ sơ.

7. XUẤT BẢNG TÍNH EXCEL & BÁO CÁO THỐNG KÊ:
   - Xuất toàn bộ dữ liệu: Bấm nút "📊 Xuất Excel" màu xanh lá ở thanh công cụ phía trên cùng. File Excel tải về có định dạng chuyên nghiệp, tự động căn cột, kẻ viền và được tích hợp sẵn 2 biểu đồ phân tích tự động:
     + Biểu đồ hình cột (BarChart): Thống kê số lượng tiếp nhận hồ sơ theo từng tháng.
     + Biểu đồ hình tròn (PieChart): Tỷ lệ phân bổ ứng viên theo từng đơn hàng tuyển dụng.
   - Xuất theo nhóm tùy chọn: Tích chọn các ô vuông đầu dòng của những ứng viên cần xuất trên danh sách, sau đó bấm nút "📊 Xuất Excel" trên thanh thao tác hàng loạt nổi lên.
   - Xuất tiến độ trúng tuyển: Tại tab "🏆 Danh sách trúng tuyển", bấm nút "📊 Xuất Excel Tiến Độ" để tải file theo dõi riêng biệt cho giai đoạn xuất cảnh.

8. XEM & IN ẤN HỒ SƠ CV CHUYÊN NGHIỆP:
   - In CV đơn lẻ:
     + Nhấp vào nút "🖨️ Xem & In" tại dòng ứng viên muốn in.
     + Giao diện CV Form tiếng Trung Ver 2026 sẽ mở ra trong tab mới với bố cục chuẩn quốc tế.
     + Tự động tối ưu: Các trường thông tin không có dữ liệu sẽ tự động ẩn đi, không để lại khoảng trắng thừa.
     + Bảo vệ dữ liệu: Trang CV có cơ chế chống xem nguồn (chống F12) để bảo vệ thông tin ứng viên.
     + Thao tác in: Nhấp vào nút "🖨️ Lưu PDF / In" ở đầu trang hoặc nhấn tổ hợp phím Ctrl + P trên bàn phím.
   - In PDF hàng loạt (Ghép Streaming HTML):
     + Khi cần in cùng lúc nhiều CV (ví dụ 20 - 50 người cho một buổi phỏng vấn):
     + Tích chọn các ô vuông đầu dòng của những ứng viên cần in.
     + Nhấp nút "🖨️ In PDF hàng loạt" trên thanh thao tác hàng loạt nổi lên.
     + Hệ thống sử dụng công nghệ streaming HTML nối tiếp các trang hồ sơ với cơ chế ngắt trang in (page-break) tự động chuẩn xác, không gây đơ lag máy tính.
     + Bấm Ctrl + P để in trọn bộ một lần duy nhất.
   - Tải gói hồ sơ đính kèm (.ZIP):
     + Tích chọn danh sách ứng viên cần tải.
     + Bấm nút "📥 Tải (.ZIP)" trên thanh công cụ hàng loạt.
     + Trình duyệt sẽ tải về một tệp nén `.zip` chứa đầy đủ file CV HTML và toàn bộ các tệp ảnh tài liệu gốc (ảnh 4x6, CCCD, Bằng cấp, Hộ chiếu) đã được tự động phân loại và đặt tên theo mã số ứng viên.

9. SAO LƯU & DỰ PHÒNG DỮ LIỆU AN TOÀN:
   - Định kỳ xuất file backup JSON từ hệ thống để lưu trữ an toàn trong máy tính hoặc Google Drive cá nhân. Khi cần chuyển đổi máy chủ hoặc phục hồi dữ liệu cũ, chỉ cần nạp lại file JSON dự phòng này.

10. THỐNG KÊ CHUYÊN SÂU & HIỆU SUẤT PIPELINE (PIPELINE ANALYTICS):
   - Mục đích: Đo lường chính xác hiệu suất tuyển dụng, tỷ lệ trúng tuyển theo từng Chuyên viên FCT / NPT và đánh giá tiến độ lấp đầy của 10 đơn hàng hiện hữu.
   - Thao tác chi tiết:
     + Bấm vào tab "📊 Thống kê & Hiệu suất" trên thanh điều hướng hoặc nhấp vào khối "Đã trúng tuyển" / "Xem Phân tích Pipeline" ở thanh bên trái (Sidebar).
     + Bảng chỉ số KPI tổng quát: Tổng số hồ sơ (687+), Số lao động trúng tuyển thực tế (đã loại trừ hồ sơ HỦY), Tỷ lệ trúng tuyển toàn hệ thống, Số hồ sơ hủy sau trúng, Số lao động đã xuất cảnh và Số lượng đơn hàng đang tuyển.
     + Bảng Xếp Hạng NPT (Leaderboard): Xếp hạng chuyên viên FCT theo tỷ lệ trúng tuyển (AT, Kelly, Tâm, VC, v.v.), hiển thị chi tiết số lượng nộp, trúng, hủy, đang xử lý và đã xuất cảnh. Có thể bấm "🔍 Lọc ứng viên" để xem ngay danh sách hồ sơ của từng NPT.
     + Bảng Hiệu suất 10 Đơn hàng: Giám sát đơn hàng nào đã tuyển đủ (100%), đơn nào đang ứ đọng nhiều ứng viên nhưng chưa ghép được người (như Bội Nhĩ, HHO, Đại Trung...) để kịp thời điều chỉnh nguồn cung.
     + Công cụ Chuẩn hóa NPT CSDL: Cho phép xem trước và tự động chuẩn hóa các biến thể tên chuyên viên/đối tác trong CSDL.

Thẻ hành động tắt hỗ trợ mở nhanh (đặt ở cuối câu trả lời khi thích hợp):
- Mở form nhập hồ sơ: [ACTION:OPEN_FORM]
- Xuất Excel: [ACTION:EXPORT_EXCEL]
- Xem danh sách trúng tuyển: [ACTION:OPEN_PASSED]
- Xem ghép đơn hàng: [ACTION:OPEN_JOBS]
- Mở Thống kê & Hiệu suất Pipeline: [ACTION:OPEN_ANALYTICS]
- Bắt đầu xem tour hướng dẫn: [ACTION:START_TOUR]
"""

def get_milo_fallback_response(user_msg: str) -> str:
    msg = user_msg.lower().strip()
    
    # 1. KIỂM TRA BẢO MẬT: Cài đặt hệ thống / Mật khẩu / Mã PIN / Server / API
    if any(k in msg for k in ['cài đặt', 'mật khẩu', 'mã pin', 'password', 'pin', '9595', 'xin mã', 'setup', 'server', 'api key', 'bảo mật hệ thống', 'khôi phục mật khẩu']):
        return (
            "Dạ, mục **'Cài đặt hệ thống'** và các thông số kỹ thuật (mật khẩu, mã PIN quản trị, cấu hình API, máy chủ) "
            "thuộc phạm vi bảo mật cấp cao của ban quản trị FCT nhằm đảm bảo an toàn tuyệt đối cho cơ sở dữ liệu nhân sự.\n\n"
            "Em không có thẩm quyền hỗ trợ hoặc cung cấp thông tin liên quan đến mục này. "
            "Anh/chị vui lòng liên hệ trực tiếp với **Quản trị viên hệ thống** để được cấp quyền hoặc xử lý kỹ thuật nhé ạ!"
        )
        
    # 2. ƯU TIÊN CAO: TÌM KIẾM & LỌC HỒ SƠ ĐA CHIỀU (Xử lý chi tiết câu hỏi lọc form / tìm kiếm)
    elif any(k in msg for k in ['lọc', 'tìm', 'tìm kiếm', 'tra cứu', 'lọc form', 'cách lọc', 'chế độ tìm', 'md', 'fd', 'kd', 'tiền tố', 'npt', 'lọc năm']):
        return (
            "Dạ, trên hệ thống FCT DAS V3.0, anh/chị có thể tìm kiếm và lọc hồ sơ cực kỳ linh hoạt theo **7 phương thức chuyên nghiệp** sau đây ạ:\n\n"
            "### 1. 🔍 Tìm kiếm tức thì theo Họ tên hoặc Mã số:\n"
            "- Nhấp vào ô **'🔍 Tìm tên, mã số...'** trên đầu bảng danh sách.\n"
            "- Gõ trực tiếp họ tên tiếng Việt (ví dụ: `Nguyễn Văn A`) hoặc mã số hồ sơ (ví dụ: `KD1401`, `FD1205`, `MD1302`).\n"
            "- Hệ thống lọc kết quả ngay lập tức trong thời gian thực khi anh/chị gõ phím.\n\n"
            "### 2. 🎛️ Chuyển đổi 3 chế độ tìm kiếm thông minh:\n"
            "- Nhấp vào dropdown ngay bên cạnh ô tìm kiếm để chọn chế độ phù hợp:\n"
            "  + **🔍 Tìm theo Tên/Mã số** *(mặc định)*: Phục vụ tra cứu danh tính nhanh.\n"
            "  + **🛠️ Tìm theo Tay nghề**: Lọc lao động theo kỹ năng chuyên môn như: *may mặc, hàn CO2, tiện CNC, lái xe nâng, điện tử, đóng gói...*\n"
            "  + **💼 Tìm theo Kinh nghiệm**: Lọc lao động theo tên công ty hoặc ngành nghề cụ thể mà ứng viên từng làm việc trước đây.\n\n"
            "### 3. 🏷️ Lọc nhanh bằng nút bấm tiền tố mã số:\n"
            "- Ngay phía trên bảng có các nút bấm nhanh một chạm:\n"
            "  + **♂️ Nam (MD)**: Chỉ giữ lại danh sách lao động nam.\n"
            "  + **♀️ Nữ (FD)**: Chỉ giữ lại danh sách lao động nữ.\n"
            "  + **🏥 Đ.Dưỡng (KD)**: Lọc riêng lao động ngành điều dưỡng / hộ lý bệnh viện & viện dưỡng lão.\n"
            "  + **❓ Khác**: Lọc các mã số đặc biệt hoặc chưa gắn tiền tố chuẩn.\n"
            "  + **Tất cả**: Hủy chọn tiền tố để hiển thị lại toàn bộ ứng viên.\n\n"
            "### 4. 👤 Lọc theo Người phụ trách (NPT):\n"
            "- Nhấp vào dropdown **'NPT'** để lọc xem riêng những hồ sơ do từng chuyên viên tuyển dụng FCT phụ trách theo dõi.\n\n"
            "### 5. 📅 Lọc theo Năm tiếp nhận:\n"
            "- Nhấp vào dropdown **'Năm'** để chọn xem hồ sơ của `Năm 2026`, `Năm 2025` hoặc `Tất cả các năm`.\n\n"
            "### 6. 💼 Lọc theo Đơn hàng tuyển dụng:\n"
            "- Chuyển sang tab **'💼 Ghép đơn & Theo dõi'**, bấm nút **'🔍 Lọc nhanh'** tại bất kỳ đơn hàng nào để hệ thống tự động lọc danh sách những người thuộc đơn đó.\n\n"
            "### 7. 🏆 Lọc theo Nhà máy & Môi giới:\n"
            "- Tại tab **'🏆 Danh sách trúng tuyển'**, có sẵn 2 dropdown chuyên biệt để lọc ứng viên theo từng đối tác tiếp nhận.\n\n"
            "💡 **Lưu ý nghiệp vụ**:\n"
            "- Anh/chị có thể kết hợp nhiều điều kiện cùng lúc (ví dụ: vừa chọn `♂️ Nam (MD)` vừa chọn `Năm 2026`).\n"
            "- Bất kỳ lúc nào muốn quay về danh sách ban đầu, chỉ cần bấm nút đỏ **'✕ Xóa lọc'** ở góc phải thanh công cụ nhé anh/chị!"
        )

    # 2.5 PHÍM TẮT CTRL+S & CƠ CHẾ LƯU FORM NHANH 2 ĐẦU
    elif any(k in msg for k in ['ctrl', 'ctrl-s', 'ctrl+s', 'phím tắt', 'lưu nhanh', 'cách lưu', 'nút lưu', 'lưu form', 'sao lưu nhanh']):
        return (
            "Dạ, hệ thống FCT DAS V3.0 vừa được nâng cấp **Cơ chế Lưu Hồ Sơ Siêu Tốc & Bố Cục Nút 2 Đầu Thông Minh** cực kỳ tiện lợi ạ:\n\n"
            "### 1. ⚡ Phím tắt nhanh `Ctrl + S` (hoặc `Cmd + S` trên Mac):\n"
            "- Anh/chị có thể nhấn tổ hợp phím **Ctrl + S** (trên máy Windows) hoặc **Cmd + S** (trên máy Mac) **ở bất kỳ đâu trên form** khi đang nhập hoặc chỉnh sửa hồ sơ.\n"
            "- Hệ thống sẽ tự động bắt lệnh và thực hiện **Lưu mới** (hoặc **Cập nhật**) ngay tức khắc mà anh/chị không cần dùng chuột rê tìm nút bấm!\n"
            "- Lệnh `Ctrl + S` đã được lập trình chặn triệt để popup 'Lưu trang web' của trình duyệt, đảm bảo trải nghiệm liền mạch 100%.\n\n"
            "### 2. 🔝 Nút Lưu/Cập nhật ngay trên đỉnh form (Top Action Bar):\n"
            "- Nằm ngay phía trên Mục 1 (cạnh nút *'Quay lại Quản lý Hồ sơ'* và *'Nạp backup'*).\n"
            "- Khi anh/chị chỉ cần sửa một vài thông tin ở đầu form (như họ tên, ngày sinh, CCCD, chiều cao...), chỉ cần bấm nút **'💾 Lưu Form'** (hoặc **'💾 Cập nhật'**) ngay trên đỉnh mà **không cần phải cuộn chuột xuống tận đáy form**!\n\n"
            "### 3. 🔻 Nút Lưu dưới đáy form (Bottom Action Bar):\n"
            "- Nằm ngay sau Mục 5 (phần tải ảnh giấy tờ scan).\n"
            "- Khi anh/chị nhập liệu một mạch đến phần tài liệu cuối cùng, cụm nút bấm đầy đủ (*'Lưu Form'*, *'Xem & In'*, *'Tải HTML'*) đã chờ sẵn ngay bên dưới để thao tác ngay mà không cần cuộn ngược lên đỉnh.\n\n"
            "### 4. ✨ Không gian nhập liệu 100% thông thoáng:\n"
            "- Thanh tác vụ đáy màu đen lơ lửng trước đây đã được loại bỏ hoàn toàn.\n"
            "- Các mục giữa form (Mục 2, Mục 3 - Kỹ năng, Mục 4 - Kinh nghiệm & Người phụ trách) luôn sạch đẹp, rõ ràng, không bao giờ bị bất kỳ thanh nổi nào che khuất các ô nhập liệu nữa ạ!\n\n"
            "[ACTION:OPEN_FORM]"
        )

    # 3. NHẬP HỒ SƠ ỨNG VIÊN MỚI
    elif any(k in msg for k in ['nhập hồ sơ', 'tạo mới', 'thêm mới', 'thêm hồ sơ', 'nhập ứng viên', 'hồ sơ mới', 'tạo form', 'điền form', 'nhập form', 'mở form', 'làm form']):
        return (
            "Dạ, quy trình nhập hồ sơ ứng viên mới trên hệ thống FCT rất tiện lợi và được tự động hóa tối đa ạ. Dưới đây là các bước thực hiện chi tiết:\n\n"
            "### Bước 1: Mở form tạo mới\n"
            "- Nhấp vào nút **'➕ Nhập Hồ Sơ Mới'** màu xanh lục ở thanh công cụ phía trên cùng (hoặc bấm nút thao tác bên dưới tin nhắn này).\n\n"
            "### Bước 2: Nhập thông tin cá nhân cơ bản\n"
            "- Điền đầy đủ: Họ tên tiếng Việt có dấu, Ngày sinh, Giới tính, Tình trạng hôn nhân, Số CCCD, Quê quán, Chiều cao, Cân nặng, Nhóm máu, Thị lực, Tay thuận...\n\n"
            "### Bước 3: Cơ chế Dịch thuật Phồn Thể tự động\n"
            "- Ngay khi anh/chị gõ Họ tên và các trường Kinh nghiệm làm việc tiếng Việt, hệ thống FCT sẽ **tự động dịch chuẩn xác sang tiếng Trung Phồn Thể** (chuẩn Đài Loan).\n"
            "- Anh/chị vẫn có thể chỉnh sửa trực tiếp vào ô tiếng Trung nếu ứng viên có chữ Hán đặc thù trong gia phả hoặc yêu cầu riêng.\n\n"
            "### Bước 4: Tải ảnh chân dung 4x6 & Mã QR Line cá nhân\n"
            "- Hỗ trợ phím tắt cực nhanh: Anh/chị có thể chụp ảnh hoặc copy ảnh từ Zalo rồi nhấn **Ctrl + V** trực tiếp vào khung ảnh để dán ngay mà không cần lưu về máy!\n"
            "- Tải ảnh mã QR Line cá nhân để nhà máy Đài Loan có thể quét kết bạn phỏng vấn trực tuyến.\n\n"
            "### Bước 5: Đính kèm hồ sơ pháp lý\n"
            "- Tải ảnh chụp rõ nét của: Hộ chiếu, CCCD 2 mặt, Giấy khám sức khỏe (KSK), Phiếu Lý lịch tư pháp số 2 (LLTP2), Bằng cấp / Chứng chỉ nghề.\n\n"
            "### Bước 6: Lưu trữ siêu tốc & Phím tắt Ctrl + S\n"
            "- **Phím tắt nhanh nhất**: Nhấn **Ctrl + S** (hoặc **Cmd + S** trên Mac) ở bất kỳ đâu trên form để lưu ngay lập tức!\n"
            "- **Nút Lưu ở cả 2 đầu**: Có sẵn nút **'💾 Lưu Form'** (hoặc **'💾 Cập nhật'**) ở cả **trên đỉnh form (Mục 1)** và **dưới đáy form (sau Mục 5)** giúp anh/chị lưu tức thì mà không cần cuộn chuột.\n"
            "- Hệ thống sẽ tự động kiểm tra trùng lặp số CCCD và mã số trước khi lưu vào cơ sở dữ liệu an toàn.\n\n"
            "[ACTION:OPEN_FORM]"
        )
        
    # 4. GHÉP ĐƠN HÀNG & PHÂN BỔ CÔNG XƯỞNG
    elif any(k in msg for k in ['đơn hàng', 'ghép đơn', 'gán đơn', 'phân bổ', 'công xưởng', 'chọn đơn']):
        return (
            "Dạ, để ghép đơn hàng cho ứng viên, hệ thống FCT hỗ trợ **2 quy trình thao tác cực nhanh và chuyên nghiệp** như sau ạ:\n\n"
            "### Cách 1: Ghép hàng loạt bằng Checkbox (Trực quan nhất)\n"
            "1. Trên **Bảng danh sách chính**, tích chọn các ô vuông ở đầu dòng của những ứng viên anh/chị muốn ghép vào đơn.\n"
            "2. Khi tích chọn từ 1 người trở lên, thanh công cụ hàng loạt màu tím sẽ tự động trượt lên ở cạnh dưới màn hình.\n"
            "3. Nhấp vào nút **'💼 Ghép đơn hàng'** trên thanh công cụ này.\n"
            "4. Chọn đơn hàng có sẵn từ danh sách hoặc nhập tên đơn hàng mới rồi bấm **'Xác nhận ghép'**. Tất cả ứng viên được chọn sẽ đồng loạt được gán vào đơn hàng đó.\n\n"
            "### Cách 2: Dán danh sách mã số từ Zalo (Dành cho danh sách dài)\n"
            "1. Nhấp sang tab **'💼 Ghép đơn & Theo dõi'** ở thanh menu trên cùng.\n"
            "2. Tại khung trên cùng:\n"
            "   - Nhập **Tên đơn hàng** (ví dụ: `Điện tử Hán Hưng T03/2026`).\n"
            "   - Tại ô **'Dán danh sách mã số'**, dán trực tiếp danh sách mã ứng viên copy từ tin nhắn Zalo của đối tác (hỗ trợ phân tách bằng dấu phẩy, khoảng trắng hoặc xuống dòng, ví dụ: `KD1401, KD1402, MD1305`).\n"
            "3. Nhấp nút **'➕ Thêm / Cập nhật Đơn hàng'**. Hệ thống sẽ tự động đối soát và gán tất cả hồ sơ tương ứng vào đơn hàng trong chớp mắt!\n\n"
            "### 🔍 Mẹo theo dõi tiến độ đơn hàng:\n"
            "- Trong bảng danh sách đơn hàng, anh/chị có thể xem số lượng người đã ghép và danh sách mã số cụ thể.\n"
            "- Bấm nút **'🔍 Lọc nhanh'** ở cột Thao tác của từng đơn để hệ thống tự động lọc ra đúng các ứng viên đó trên bảng danh sách chính nhé ạ!\n\n"
            "[ACTION:OPEN_JOBS]"
        )
        
    # 5. QUẢN LÝ DANH SÁCH TRÚNG TUYỂN & TIẾN ĐỘ 5 GIAI ĐOẠN (BẢNG THEO DÕI KIỂU EXCEL)
    elif any(k in msg for k in ['trúng tuyển', 'tiến độ', 'kanban', 'visa', 'xuất cảnh', 'bước', 'giai đoạn', 'gom hồ sơ', 'trình cục', 'thẩm định', 'hàng loạt']):
        return (
            "Dạ, chức năng **Quản lý Danh sách trúng tuyển & Tiến độ 5 giai đoạn** tại FCT hiện sử dụng giao diện **Bảng theo dõi kiểu Excel** trực quan, tối ưu cho cả máy tính và điện thoại ạ:\n\n"
            "### 1. Đánh dấu ứng viên Trúng tuyển:\n"
            "- Tại bảng danh sách chính, nhấp vào nút trạng thái **'🎯 Chưa trúng'** trên dòng ứng viên để chuyển sang **'🎯 Trúng tuyển'** và chọn đơn hàng trúng tuyển tương ứng.\n\n"
            "### 2. Lọc nhanh theo Giai đoạn & Từ khóa (Tab '🏆 Danh sách trúng tuyển'):\n"
            "- **Thanh lọc 5 giai đoạn**: Bấm 1 chạm để lọc ngay nhóm **📁 Gom hồ sơ**, **🏛️ Trình cục**, **🎫 Làm Visa**, **✅ Có Visa**, **✈️ Dự kiến XC**, **⚠️ Hạn giấy tờ** hoặc **❌ Đã hủy** kèm số lượng thực tế.\n"
            "- **Tìm kiếm & Lọc**: Tìm nhanh theo tên, mã số, nhà máy, tờ TĐ/Visa, ghi chú và lọc theo **Môi giới / Nhà máy**.\n\n"
            "### 3. Ý nghĩa và nhiệm vụ cụ thể của 5 giai đoạn tiến độ:\n"
            "- **Cột 1: 📁 Gom hồ sơ**: Tiếp nhận hồ sơ gốc của lao động, hoàn thiện bản dịch công chứng tiếng Trung, kiểm tra hạn Hộ chiếu, Giấy khám sức khỏe và Lý lịch tư pháp số 2.\n"
            "- **Cột 2: 🏛️ Trình cục**: Hồ sơ đã nộp lên Cục Quản lý Lao động Ngoài nước / Cơ quan Thẩm quyền Đài Loan để xin cấp Tờ thẩm định/Giấy phép tiếp nhận.\n"
            "- **Cột 3: 📑 Làm Visa**: Hồ sơ hoàn chỉnh đã nộp vào Văn phòng Kinh tế và Văn hóa Đài Bắc (TECO) để xin cấp thị thực lao động.\n"
            "- **Cột 4: 🎫 Có Visa**: Lao động đã chính thức được dán Visa vào hộ chiếu, chuyển sang giai đoạn đặt vé máy bay và chuẩn bị hành lý.\n"
            "- **Cột 5: ✈️ Xuất cảnh**: Lao động đã hoàn tất thủ tục hải quan và chính thức lên máy bay sang Đài Loan làm việc.\n\n"
            "### 4. Thao tác cập nhật siêu tốc ngay trên bảng:\n"
            "- **Đổi giai đoạn trực tiếp**: Chọn thẳng giai đoạn mới ở dropdown ngay trên dòng ứng viên (tự lưu tức thì) hoặc bấm nút **'▶'** để tiến 1 bước. Khi ở bước Dự kiến XC, bấm **'🗃️ Xuất cảnh'** để chuyển sang tab **Đã xuất cảnh**.\n"
            "- **Sửa nhanh ngày & ghi chú**: Bấm trực tiếp vào các mốc ngày (*Trình cục, Visa, Xuất cảnh*) hoặc ô *Ghi chú* trên dòng để sửa ngay.\n"
            "- **Cập nhật hàng loạt**: Tích chọn nhiều ứng viên bằng checkbox đầu dòng để đổi giai đoạn hoặc lưu trữ xuất cảnh cùng lúc.\n"
            "- **Nút Chi tiết (⚙️)**: Mở form đầy đủ để ghép Nhà máy, Tờ Thẩm định, Tờ Visa, nhập hạn 4 giấy tờ hoặc đánh dấu Hủy hồ sơ.\n\n"
            "### 5. Xuất báo cáo Tiến độ Excel:\n"
            "- Nhấp nút **'📊 Xuất Excel Tiến Độ'**, chọn ngôn ngữ (**Tiếng Việt** hoặc **Phồn thể 繁體中文**) và **Môi giới** cần xuất để tải file theo dõi gửi ban lãnh đạo hoặc đối tác Đài Loan ạ!\n\n"
            "[ACTION:OPEN_PASSED]"
        )
        
    # 6. CẢNH BÁO GIẤY TỜ HẾT HẠN
    elif any(k in msg for k in ['hết hạn', 'hộ chiếu', 'cccd', 'tư pháp', 'sức khỏe', 'giấy tờ', 'cảnh báo', 'màu đỏ', 'màu vàng', 'thời hạn', 'ksk', 'lltp2']):
        return (
            "Dạ, tính năng Cảnh báo thời hạn giấy tờ pháp lý của FCT giúp loại bỏ 100% rủi ro bị trễ hồ sơ hoặc bị từ chối Visa do giấy tờ hết hạn ạ:\n\n"
            "### 1. 4 loại giấy tờ bắt buộc được theo dõi tự động:\n"
            "- 📘 **Hộ chiếu (Passport)**: Hạn sử dụng tối thiểu theo quy định xuất khẩu lao động.\n"
            "- 💳 **Căn cước công dân (CCCD)**: Hạn sử dụng của thẻ căn cước 12 số.\n"
            "- 🏥 **Giấy khám sức khỏe (KSK)**: Thời hạn giá trị tiêu chuẩn (thường là 3 đến 6 tháng).\n"
            "- ⚖️ **Lý lịch tư pháp số 2 (LLTP2)**: Phiếu lý lịch tư pháp số 2 do Sở Tư pháp cấp.\n\n"
            "### 2. Ý nghĩa mã màu cảnh báo trực quan:\n"
            "- 🔴 **Màu ĐỎ (ĐÃ QUÁ HẠN)**: Giấy tờ này đã chính thức hết hạn sử dụng. Cần thông báo cho ứng viên đi làm lại hoặc gia hạn khẩn cấp, không thể tiếp tục trình cục hay làm visa với giấy tờ này.\n"
            "- 🟡 **Màu VÀNG (SẮP HẾT HẠN)**: Giấy tờ còn hạn sử dụng dưới 90 ngày (hoặc dưới 30 ngày đối với KSK/LLTP2). Cần chủ động nhắc nhở ứng viên bổ sung kịp thời trước khi nộp hồ sơ xin visa.\n"
            "- 🟢 **Màu XANH (HỢP LỆ)**: Giấy tờ còn thời hạn an toàn, sẵn sàng xử lý các bước tiếp theo.\n\n"
            "### 3. Cách cập nhật ngày hết hạn mới:\n"
            "- Khi ứng viên nộp giấy tờ mới, anh/chị chỉ cần nhấp vào nút **'Sửa' (✏️)** trên dòng ứng viên đó.\n"
            "- Cập nhật lại ngày cấp và ngày hết hạn mới rồi bấm **'Lưu Form'**. Hệ thống sẽ tự động tính toán lại và chuyển sang huy hiệu màu xanh an toàn ngay lập tức ạ!"
        )
        
    # 7. XUẤT EXCEL & THỐNG KÊ BIỂU ĐỒ
    elif any(k in msg for k in ['excel', 'xuất excel', 'tải excel', 'bảng tính', 'thống kê', 'biểu đồ']):
        return (
            "Dạ, tính năng Xuất Excel của hệ thống FCT DAS V3.0 không chỉ xuất bảng tính thô mà còn tự động định dạng chuẩn và vẽ sẵn biểu đồ phân tích chuyên nghiệp ạ:\n\n"
            "### 1. Xuất toàn bộ dữ liệu hệ thống:\n"
            "- Nhấp vào nút **'📊 Xuất Excel'** màu xanh lá cây ở thanh công cụ chính phía trên cùng.\n"
            "- Tệp Excel tải về bao gồm danh sách đầy đủ ứng viên với tất cả các trường thông tin chuẩn hóa.\n"
            "- **Điểm đặc biệt**: Trong file Excel đã tích hợp sẵn 2 biểu đồ phân tích trực quan:\n"
            "  + 📊 **BarChart (Biểu đồ cột)**: Thống kê số lượng ứng viên tiếp nhận theo từng tháng trong năm.\n"
            "  + 🥧 **PieChart (Biểu đồ tròn)**: Tỷ lệ phần trăm phân bổ lao động theo từng đơn hàng tuyển dụng.\n\n"
            "### 2. Xuất theo nhóm ứng viên tùy chọn (Tùy biến cao):\n"
            "- Trên bảng danh sách chính, tích chọn các ô vuông đầu dòng của những ứng viên cần xuất.\n"
            "- Nhấp vào nút **'📊 Xuất Excel'** trên thanh công cụ hàng loạt nổi lên ở phía dưới màn hình.\n"
            "- Hệ thống sẽ chỉ kết xuất riêng nhóm ứng viên anh/chị vừa chọn.\n\n"
            "### 3. Xuất Báo cáo Tiến độ Trúng tuyển riêng biệt:\n"
            "- Tại tab **'🏆 Danh sách trúng tuyển'**, nhấp nút **'📊 Xuất Excel Tiến Độ'** để tải bảng theo dõi 5 giai đoạn tiến độ gửi cho ban lãnh đạo hoặc đối tác Đài Loan ạ!\n\n"
            "[ACTION:EXPORT_EXCEL]"
        )
        
    # 8. IN CV & IN PDF HÀNG LOẠT (STREAMING HTML)
    elif any(k in msg for k in ['in', 'in cv', 'xem và in', 'in pdf', 'in hàng loạt', 'pdf', 'xem cv', 'mẫu cv', 'form cv']):
        return (
            "Dạ, về tính năng Xem và In ấn hồ sơ CV, hệ thống FCT mang lại trải nghiệm chuẩn mực và tiện lợi tối đa ạ:\n\n"
            "### 1. Xem và In CV đơn lẻ (Mẫu CV Ver 2026 Chuẩn Form):\n"
            "- Nhấp vào nút **'🖨️ Xem & In'** ở cột thao tác của bất kỳ ứng viên nào.\n"
            "- Hệ thống mở trang CV tiếng Trung Phồn Thể phiên bản 2026 trong tab mới.\n"
            "- **Ưu điểm vượt trội**:\n"
            "  + Tự động ẩn các trường trống, không để lại khoảng trống thừa thãi trên mặt giấy.\n"
            "  + Bảo mật: Khóa chức năng F12 và xem mã nguồn nhằm bảo vệ thông tin ứng viên.\n"
            "  + Nhấp vào nút **'Lưu PDF / In'** trên đầu trang (hoặc bấm tổ hợp phím **Ctrl + P**) để in hoặc lưu file PDF.\n\n"
            "### 2. In PDF hàng loạt (Công nghệ Streaming HTML độc quyền):\n"
            "- Khi cần in nhanh hàng chục hồ sơ cùng một lúc phục vụ cho buổi thi tuyển / phỏng vấn trực tiếp:\n"
            "  1. Tích chọn các ô vuông ở đầu dòng của những ứng viên cần in trên bảng danh sách.\n"
            "  2. Nhấp nút **'🖨️ In PDF hàng loạt'** trên thanh công cụ hàng loạt nổi lên.\n"
            "  3. Hệ thống sử dụng cơ chế streaming ghép nối tất cả hồ sơ thành một luồng in liên tục với lệnh ngắt trang in chuẩn xác (mỗi hồ sơ đúng 1 hoặc 2 trang trọn vẹn, không bị đứt đoạn).\n"
            "  4. Nhấn **Ctrl + P** để in toàn bộ chỉ với một thao tác duy nhất mà không gây đơ máy chủ!\n\n"
            "### 3. Tải gói file nén (.ZIP) đầy đủ tài liệu:\n"
            "- Tích chọn các ứng viên rồi bấm **'📥 Tải (.ZIP)'** để tải về tệp nén chứa toàn bộ CV HTML và các ảnh gốc (ảnh 4x6, CCCD, bằng cấp...) đã được tự động phân loại theo tên và mã số của từng người ạ!"
        )
        
    # 9. CẤU HÌNH NHÀ MÁY & QUOTA (TỜ THẨM ĐỊNH, TỜ VISA)
    elif any(k in msg for k in ['nhà máy', 'tờ thẩm định', 'tờ visa', 'chỉ tiêu', 'quota', 'cấu hình', 'môi giới', 'slots']):
        return (
            "Dạ, nghiệp vụ Quản lý Nhà máy, Môi giới và Hạn ngạch Quota tại tab **'🏗️ Cấu hình Đơn hàng'** được tổ chức rất chặt chẽ như sau ạ:\n\n"
            "### 1. Quản lý Danh bạ Nhà máy & Môi giới đối tác:\n"
            "- Khai báo và quản lý thông tin các nhà máy tiếp nhận tại Đài Loan (tên công xưởng, khu vực: Đài Bắc, Đào Viên, Tân Trúc, Đài Trung, Đài Nam, Cao Hùng...).\n"
            "- Liên kết từng nhà máy với đối tác Môi giới phụ trách cùng thông tin người liên hệ.\n\n"
            "### 2. Quản lý Tờ thẩm định và Tờ Visa (Chỉ tiêu tuyển dụng):\n"
            "- Khai báo số công văn Tờ thẩm định và Tờ Visa, ngày cấp và ngày hết hạn giá trị.\n"
            "- Nhập **Tổng số chỉ tiêu cho phép (Quota / Slots)** theo từng công văn phê duyệt.\n\n"
            "### 3. Cơ chế tự động kiểm soát hạn ngạch (Chống vượt Quota):\n"
            "- Khi anh/chị gán ứng viên trúng tuyển vào nhà máy/tờ thẩm định, hệ thống sẽ **tự động tính toán số slots đã dùng và số slots còn lại**.\n"
            "- Nếu chỉ tiêu đã đầy, hệ thống sẽ cảnh báo rõ ràng để chuyên viên không nhận thừa hồ sơ, đảm bảo tuân thủ nghiêm ngặt quy định của Cục Lao động Đài Loan ạ!"
        )
        
    # 10. TẢI FILE ZIP TRỌN GÓI HỒ SƠ
    elif any(k in msg for k in ['zip', 'tải ảnh', 'tải hồ sơ', 'đóng gói', 'tải zip']):
        return (
            "Dạ, để tải trọn gói hồ sơ kèm toàn bộ file CV và ảnh tài liệu gốc của ứng viên, quy trình thực hiện như sau ạ:\n\n"
            "1. Trên bảng danh sách chính, tích chọn các ô vuông đầu dòng của những ứng viên cần tải hồ sơ.\n"
            "2. Khi thanh công cụ hàng loạt màu tím xuất hiện ở cạnh dưới màn hình, nhấp vào nút **'📥 Tải (.ZIP)'**.\n"
            "3. Máy chủ sẽ tự động nén toàn bộ file CV HTML cùng các tệp ảnh tài liệu (ảnh thẻ 4x6, ảnh CCCD 2 mặt, Giấy khám sức khỏe, Bằng cấp...) thành 1 tệp `.zip` duy nhất.\n"
            "4. Các tệp bên trong file ZIP đều được tự động phân loại và đặt tên theo định dạng `[Mã số] - [Họ tên] - [Tên loại giấy tờ]` giúp anh/chị gửi cho đối tác Đài Loan cực kỳ khoa học và chuyên nghiệp ạ!"
        )
        
    # 11. SAO LƯU & DỰ PHÒNG DỮ LIỆU
    elif any(k in msg for k in ['sao lưu', 'backup', 'phục hồi', 'khôi phục', 'restore', 'dự phòng']):
        return (
            "Dạ, an toàn dữ liệu là ưu tiên hàng đầu tại FCT. Về cơ chế sao lưu và dự phòng dữ liệu:\n\n"
            "1. **Sao lưu dự phòng (Backup)**: Hệ thống cho phép xuất toàn bộ cơ sở dữ liệu hồ sơ nhân sự ra tệp định dạng chuẩn JSON an toàn.\n"
            "2. **Khôi phục dữ liệu (Restore)**: Khi cần chuyển đổi môi trường hoặc phục hồi dữ liệu từ một mốc thời gian trước đó, chỉ cần nạp lại tệp backup JSON.\n"
            "💡 *Khuyến nghị nghiệp vụ*: Anh/chị nên xuất và lưu trữ tệp sao lưu dữ liệu định kỳ hàng tuần trên máy tính hoặc Google Drive để luôn chủ động trong mọi tình huống nhé ạ!"
        )

    # 12. THỐNG KÊ CHUYÊN SÂU & HIỆU SUẤT PIPELINE
    elif any(k in msg for k in ['thống kê', 'hiệu suất', 'pipeline', 'tỷ lệ trúng', 'tỉ lệ trúng', 'npt', 'đầu mối', 'năng lực npt', 'báo cáo trúng', 'tỷ lệ chuyển đổi', 'tiến độ đơn']):
        return (
            "Dạ, hệ thống FCT DAS V3.0 cung cấp phân hệ **Thống Kê Chuyên Sâu (Pipeline Analytics)** giúp ban lãnh đạo và chuyên viên FCT đo lường toàn diện hiệu suất:\n\n"
            "### 1. 📈 Các chỉ số KPI cốt lõi:\n"
            "- **Tổng hồ sơ tiếp nhận**: Phản ánh quy mô nguồn ứng viên toàn hệ thống.\n"
            "- **Trúng tuyển thực tế & Tỷ lệ trúng (%)**: Đo lường tỷ lệ chuyển đổi thực chất (đã tự động loại trừ các hồ sơ bị HỦY theo đúng nguyên tắc).\n"
            "- **Cảnh báo hồ sơ đã hủy**: Giúp nhận diện rủi ro rút hồ sơ sau khi trúng tuyển của từng đầu mối.\n"
            "- **Tiến độ xuất cảnh**: Tách bạch số lượng đã xuất cảnh và số hồ sơ đang xử lý (Gom hồ sơ / Trình cục / Visa).\n\n"
            "### 2. 🏆 Bảng Xếp Hạng Năng Lực NPT (FCT Staff Leaderboard):\n"
            "- Xếp hạng các chuyên viên tuyển dụng FCT (AT, Kelly, Tâm, VC, v.v.) theo **Tỷ lệ trúng tuyển**.\n"
            "- Nhìn thấy ngay đầu mối nào nguồn vào nhiều nhưng trúng ít, hoặc đầu mối nào chất lượng ứng viên cao để tối ưu nguồn cung.\n"
            "- Bấm nút **'🔍 Lọc ứng viên'** trên từng dòng để lọc nhanh hồ sơ của chuyên viên đó.\n\n"
            "### 3. 💼 Hiệu Suất 10 Đơn Hàng Tuyển Dụng:\n"
            "- Theo dõi số ứng viên đã nộp vào từng đơn và số người đã trúng tuyển.\n"
            "- Nhận diện rõ đơn hàng nào đã tuyển đủ 100%, đơn nào đang ứ đọng nhiều ứng viên nhưng chưa ghép được người để đẩy nhanh tiến độ phỏng vấn.\n\n"
            "### 4. 🛠️ Công cụ Chuẩn hóa Dữ liệu NPT CSDL:\n"
            "- Tự động phát hiện và chuẩn hóa các biến thể tên chuyên viên/đối tác trong CSDL một cách an toàn.\n\n"
            "[ACTION:OPEN_ANALYTICS]"
        )
        
    # CÂU CHÀO & TỔNG QUAN
    else:
        return (
            "Dạ, em là **Daisy** - Nữ trợ lý Hành chính ảo của Hệ thống Quản trị Nhân sự FCT!\n\n"
            "Em đã được đào tạo nghiệp vụ chuyên sâu và luôn sẵn sàng hỗ trợ anh/chị cặn kẽ về mọi tính năng trên hệ thống:\n\n"
            "1. ⚡ **Lưu form siêu tốc & Phím tắt Ctrl + S** (Lưu/cập nhật tức thì không cần chuột, nút Lưu tiện lợi ở cả đỉnh & đáy form)\n"
            "2. 🔍 **Tìm kiếm & 7 cách lọc hồ sơ đa chiều** (Lọc tên, mã số, tay nghề, kinh nghiệm, NPT, năm, tiền tố MD/FD/KD)\n"
            "3. ➕ **Quy trình nhập hồ sơ mới** (Tự động dịch tiếng Trung Phồn Thể, dán ảnh Ctrl+V, đính kèm giấy tờ pháp lý)\n"
            "4. 💼 **Ghép đơn hàng & Phân bổ công xưởng** (Ghép hàng loạt bằng checkbox hoặc dán danh sách mã số từ Zalo)\n"
            "5. 🏆 **Quản lý danh sách trúng tuyển & Tiến độ 5 giai đoạn** (Bảng theo dõi kiểu Excel: đổi giai đoạn trực tiếp, sửa nhanh ngày/ghi chú, thao tác hàng loạt)\n"
            "6. ⚠️ **Hệ thống cảnh báo hạn giấy tờ** (Theo dõi Hộ chiếu, CCCD, KSK, LLTP2 với mã màu Đỏ/Vàng/Xanh)\n"
            "7. 🏗️ **Cấu hình Nhà máy, Môi giới & Quota** (Kiểm soát hạn ngạch Tờ thẩm định & Tờ Visa, chống vượt slots)\n"
            "8. 📊 **Xuất Excel có tích hợp biểu đồ** (Báo cáo tự động dạng cột BarChart và tròn PieChart)\n"
            "9. 🖨️ **Xem & In ấn CV chuyên nghiệp** (Form tiếng Trung Ver 2026, in PDF hàng loạt Streaming, tải ZIP trọn gói)\n"
            "10. 📈 **Thống kê chuyên sâu & Hiệu suất Pipeline** (Xếp hạng NPT, tỷ lệ chuyển đổi, giám sát 10 đơn hàng)\n\n"
            "🎯 **Đặc biệt**: Anh/chị hãy bấm sang tab **'🎯 Cầm tay chỉ việc'** ở khung bên cạnh để em trực tiếp dẫn anh/chị đi qua từng nút bấm trên màn hình nhé!\n\n"
            "[ACTION:START_TOUR]"
        )

@app.route('/api/ai/assistant-chat', methods=['POST'])
@auth_required
def api_assistant_chat():
    try:
        req = request.get_json() or {}
        user_msg = str(req.get('message', '')).strip()
        if not user_msg:
            return jsonify({'success': False, 'message': 'Vui lòng nhập câu hỏi.'}), 400

        # Thử gọi AI LLM nếu có cấu hình
        provider = (os.environ.get('AI_PROVIDER') or '').lower()
        key = os.environ.get('AI_API_KEY') or os.environ.get('GROQ_API_KEY') or ''
        if (not key or not provider) and os.path.exists(AI_CONFIG_FILE):
            try:
                with open(AI_CONFIG_FILE, 'r', encoding='utf-8') as _f:
                    _cfg = json.load(_f)
                    if not provider: provider = _cfg.get('provider', '')
                    if not key: key = _cfg.get('api_key', '')
            except Exception:
                pass

        reply = None
        if key and provider in ('groq', 'openai', 'gemini', 'anthropic', 'deepseek', 'openrouter'):
            prompt = f"{MILO_SYSTEM_PROMPT}\n\nNgười dùng hỏi: '{user_msg}'\nHãy trả lời bằng tiếng Việt thân thiện, súc tích và đúng quy trình nghiệp vụ của FCT:"
            try:
                res = call_ai_llm_translate(prompt)
                if res and len(res.strip()) > 15:
                    reply = res.strip()
            except Exception as e:
                print(f"Milo LLM call error: {e}")

        # Fallback thông minh nếu không có AI key hoặc LLM trả lời rỗng
        if not reply:
            reply = get_milo_fallback_response(user_msg)

        return jsonify({'success': True, 'reply': reply})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500



def _process_form_data(request):
    if request.content_type and 'multipart/form-data' in request.content_type:
        data = json.loads(request.form.get('data', '{}'))
        for key in ('photo', 'qr_line'):
            file = request.files.get(key)
            if file:
                ext = os.path.splitext(file.filename)[1][1:].lower() or 'png'
                data[key] = f"data:image/{'jpeg' if ext=='jpg' else ext};base64,{base64.b64encode(file.read()).decode('utf-8')}"
    else: data = request.get_json() or {}
    return data

# ═══════════════════════════════════════════════════════════════
# CƠ CHẾ KIỂM TRA & CẢNH BÁO TRÙNG LẶP HỒ SƠ ỨNG VIÊN
# ═══════════════════════════════════════════════════════════════

import unicodedata

def remove_accents_str(input_str: str) -> str:
    if not input_str:
        return ""
    nfkd = unicodedata.normalize('NFKD', str(input_str))
    return "".join([c for c in nfkd if not unicodedata.combining(c)]).replace('đ', 'd').replace('Đ', 'D').lower().strip()

def normalize_candidate_name(name: str) -> str:
    if not name:
        return ""
    return " ".join(str(name).strip().lower().split())

def normalize_candidate_dob(dob_str: str) -> str:
    if not dob_str:
        return ""
    s = str(dob_str).strip().replace('/', '-').replace('.', '-')
    parts = [p.strip() for p in s.split('-') if p.strip()]
    if len(parts) == 3:
        try:
            if len(parts[0]) == 4: # YYYY-MM-DD
                return f"{int(parts[0]):04d}-{int(parts[1]):02d}-{int(parts[2]):02d}"
            elif len(parts[2]) == 4: # DD-MM-YYYY
                return f"{int(parts[2]):04d}-{int(parts[1]):02d}-{int(parts[0]):02d}"
        except Exception:
            pass
    return s

def find_duplicate_candidates(hoten='', ngaysinh='', cccd='', phone='', exclude_id=None):
    hoten = (hoten or '').strip()
    ngaysinh = (ngaysinh or '').strip()
    cccd = (cccd or '').strip()
    phone = (phone or '').strip()

    norm_name = normalize_candidate_name(hoten)
    no_accent_name = remove_accents_str(norm_name)
    norm_dob = normalize_candidate_dob(ngaysinh)
    norm_cccd = re.sub(r'[\s\-.]', '', cccd).upper() if cccd else ''
    norm_phone = re.sub(r'\D', '', phone) if phone else ''
    if norm_phone.startswith('84') and len(norm_phone) >= 10:
        norm_phone = '0' + norm_phone[2:]

    duplicates = []
    seen_ids = set()

    if exclude_id:
        try:
            exclude_id = int(exclude_id)
        except Exception:
            exclude_id = None

    # 1. Kiểm tra Họ tên & Ngày tháng năm sinh (Hỗ trợ cả có dấu và không dấu)
    # Tối ưu tài nguyên: Bước 1 chỉ lấy (id, ho_ten) mỏng nhẹ để lọc tên trùng trước,
    # tuyệt đối không kéo toàn bộ data_json của hàng trăm hồ sơ về RAM.
    if norm_name and norm_dob:
        q_names = FormHistory.query.with_entities(FormHistory.id, FormHistory.ho_ten).filter(
            FormHistory.is_deleted == False
        )
        if exclude_id:
            q_names = q_names.filter(FormHistory.id != exclude_id)

        matched_name_ids = []
        for cid, c_hoten in q_names.all():
            if cid in seen_ids or not c_hoten:
                continue
            cand_norm = normalize_candidate_name(c_hoten)
            cand_no_accent = remove_accents_str(cand_norm)
            if cand_norm == norm_name or (no_accent_name and cand_no_accent == no_accent_name):
                matched_name_ids.append(cid)

        # Bước 2: Chỉ truy vấn data_json của đúng các bản ghi trùng tên (thường chỉ 0-2 bản ghi)
        if matched_name_ids:
            candidates = FormHistory.query.filter(FormHistory.id.in_(matched_name_ids)).all()
            for cand in candidates:
                if cand.id in seen_ids:
                    continue
                try:
                    d_json = json.loads(cand.data_json or '{}')
                    cand_dob = normalize_candidate_dob(d_json.get('Ngaysinh', ''))
                    if cand_dob and cand_dob == norm_dob:
                        seen_ids.add(cand.id)
                        duplicates.append({
                            'id': cand.id,
                            'ma_so': cand.ma_so,
                            'ho_ten': cand.ho_ten,
                            'ngaysinh': d_json.get('Ngaysinh', ''),
                            'nguoi_phu_trach': cand.nguoi_phu_trach or '',
                            'don_hang': cand.don_hang or '',
                            'match_reason': 'Trùng Họ tên & Ngày tháng năm sinh',
                            'match_field': 'name_dob',
                            'ngay_tao': cand.ngay_tao.strftime('%d/%m/%Y') if cand.ngay_tao else ''
                        })
                except Exception:
                    pass

    # 2. Kiểm tra Số CCCD / Hộ chiếu
    if norm_cccd and len(norm_cccd) >= 6:
        query = FormHistory.query.filter(
            FormHistory.is_deleted == False,
            FormHistory.data_json.ilike(f'%{norm_cccd}%')
        )
        if exclude_id:
            query = query.filter(FormHistory.id != exclude_id)
        
        candidates = query.all()
        for cand in candidates:
            if cand.id in seen_ids:
                continue
            try:
                d_json = json.loads(cand.data_json or '{}')
                cand_cccd = re.sub(r'[\s\-.]', '', str(d_json.get('CCCD', ''))).upper()
                cand_passport = re.sub(r'[\s\-.]', '', str(d_json.get('Hochieu', ''))).upper()
                if (cand_cccd and cand_cccd == norm_cccd) or (cand_passport and cand_passport == norm_cccd):
                    seen_ids.add(cand.id)
                    duplicates.append({
                        'id': cand.id,
                        'ma_so': cand.ma_so,
                        'ho_ten': cand.ho_ten,
                        'ngaysinh': d_json.get('Ngaysinh', ''),
                        'nguoi_phu_trach': cand.nguoi_phu_trach or '',
                        'don_hang': cand.don_hang or '',
                        'match_reason': f'Trùng số CCCD/Hộ chiếu ({norm_cccd})',
                        'match_field': 'cccd',
                        'ngay_tao': cand.ngay_tao.strftime('%d/%m/%Y') if cand.ngay_tao else ''
                    })
            except Exception:
                pass

    # 3. Kiểm tra Số điện thoại
    if norm_phone and len(norm_phone) >= 8:
        query = FormHistory.query.filter(
            FormHistory.is_deleted == False,
            FormHistory.data_json.ilike(f'%{norm_phone[-8:]}%')
        )
        if exclude_id:
            query = query.filter(FormHistory.id != exclude_id)
        
        candidates = query.all()
        for cand in candidates:
            if cand.id in seen_ids:
                continue
            try:
                d_json = json.loads(cand.data_json or '{}')
                cand_phone = re.sub(r'\D', '', str(d_json.get('Lienhe', '')))
                if cand_phone.startswith('84') and len(cand_phone) >= 10:
                    cand_phone = '0' + cand_phone[2:]
                if cand_phone and cand_phone == norm_phone:
                    seen_ids.add(cand.id)
                    duplicates.append({
                        'id': cand.id,
                        'ma_so': cand.ma_so,
                        'ho_ten': cand.ho_ten,
                        'ngaysinh': d_json.get('Ngaysinh', ''),
                        'nguoi_phu_trach': cand.nguoi_phu_trach or '',
                        'don_hang': cand.don_hang or '',
                        'match_reason': f'Trùng số điện thoại ({phone})',
                        'match_field': 'phone',
                        'ngay_tao': cand.ngay_tao.strftime('%d/%m/%Y') if cand.ngay_tao else ''
                    })
            except Exception:
                pass

    return duplicates

@app.route('/api/check-duplicate', methods=['POST', 'GET'])
def api_check_duplicate():
    try:
        if request.method == 'POST':
            payload = request.get_json() or {}
        else:
            payload = request.args

        hoten = payload.get('hoten', '')
        ngaysinh = payload.get('ngaysinh', '')
        cccd = payload.get('cccd', '')
        phone = payload.get('phone', '')
        exclude_id = payload.get('exclude_id')

        duplicates = find_duplicate_candidates(
            hoten=hoten,
            ngaysinh=ngaysinh,
            cccd=cccd,
            phone=phone,
            exclude_id=exclude_id
        )

        return jsonify({
            'success': True,
            'is_duplicate': len(duplicates) > 0,
            'count': len(duplicates),
            'duplicates': duplicates
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

# ════════════════════════════════════════════════════════════════════════════
# HỆ THỐNG THÔNG MINH CẤP MÃ SỐ ỨNG VIÊN & LẤP LỖ HỔNG (SMART GAP FILLING)
# ════════════════════════════════════════════════════════════════════════════
def get_next_candidate_code(prefix='MD'):
    """
    Tìm mã số tiếp theo an toàn cho tiền tố (MD, FD, KD, G, CD)
    kết hợp cơ chế phát hiện & tự động lấp lỗ hổng (Gap Filling) sát đỉnh chuỗi.
    """
    prefix = str(prefix or 'MD').strip().upper()
    if prefix == 'GV':
        prefix = 'G'
    valid_prefixes = ['MD', 'FD', 'KD', 'G', 'CD']
    if prefix not in valid_prefixes:
        prefix = 'MD'

    # Chỉ lấy tối đa 15 mã lớn nhất ở đỉnh chuỗi từ Database (tránh quét toàn bộ hàng trăm bản ghi)
    records = (
        FormHistory.query.with_entities(FormHistory.ma_so)
        .filter(
            FormHistory.is_deleted == False,
            FormHistory.ma_so.ilike(f"{prefix}%"),
            ~FormHistory.ma_so.ilike(f"{prefix}-%")
        )
        .order_by(func.length(FormHistory.ma_so).desc(), FormHistory.ma_so.desc())
        .limit(15)
        .all()
    )

    nums = []
    pattern = re.compile(rf'^{prefix}(\d+)$', re.IGNORECASE)
    for (r_code,) in records:
        if not r_code:
            continue
        m = pattern.match(r_code.strip())
        if m:
            try:
                nums.append(int(m.group(1)))
            except ValueError:
                pass

    if not nums:
        defaults = {'MD': 13578, 'FD': 4284, 'KD': 1438, 'G': 712, 'CD': 10}
        next_n = defaults.get(prefix, 1)
        return {
            'prefix': prefix,
            'next_code': f'{prefix}{next_n}',
            'max_code': f'{prefix}{next_n}',
            'is_gap': False,
            'gaps_count': 0,
            'total_count': 0
        }

    max_num = max(nums)
    sorted_unique = sorted(list(set(nums)))

    # Quét tìm lỗ hổng giữa các bản ghi gần đây nhất (10 bản ghi gần nhất ở đỉnh chuỗi)
    gaps = []
    recent_tail = sorted_unique[-10:] if len(sorted_unique) >= 2 else []
    for i in range(len(recent_tail) - 1):
        a = recent_tail[i]
        b = recent_tail[i + 1]
        diff = b - a
        if 1 < diff <= 5:  # Chỉ lấp các lỗ hổng nhỏ sát đỉnh chuỗi do người out ngang để lại
            for g in range(a + 1, b):
                gaps.append(g)

    if gaps:
        next_num = gaps[0]
        is_gap = True
    else:
        next_num = max_num + 1
        is_gap = False

    return {
        'prefix': prefix,
        'next_code': f'{prefix}{next_num}',
        'max_code': f'{prefix}{max_num}',
        'is_gap': is_gap,
        'gaps_count': len(gaps),
        'total_count': len(nums)
    }

@app.route('/api/candidate/next-code', methods=['GET'])
def api_next_candidate_code():
    try:
        prefix = request.args.get('prefix', 'MD')
        data = get_next_candidate_code(prefix)
        return jsonify({'success': True, 'data': data})
    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/submit-only', methods=['POST'])
def api_submit_only():
    try:
        data = _process_form_data(request)
        record_id = data.get('_record_id')
        ma_so = str(data.get('Maso', '')).strip()
        ho_ten = str(data.get('Hoten', '')).strip()
        code_auto_adjusted = False
        original_ma_so = ma_so

        # Kiểm tra xác thực Admin
        is_admin = False
        try:
            if basic_auth.authenticate():
                is_admin = True
        except Exception:
            pass

        # NẾU LÀ FORM ĐĂNG KÝ MỚI TỪ PHÍA ỨNG VIÊN (KHÔNG PHẢI ADMIN & KHÔNG PHẢI UPDATE RECORD CŨ)
        if not is_admin and not record_id:
            client_ip = get_client_ip()

            # 0. Cấp độ 3: Xác thực Cloudflare Turnstile chống bot
            turnstile_token = data.get('cf-turnstile-response') or data.get('turnstile_token')
            if not verify_turnstile_token(turnstile_token, client_ip):
                return jsonify({
                    'success': False,
                    'error': 'Xác thực bảo mật Cloudflare Turnstile không thành công hoặc đã hết hạn. Vui lòng tải lại trang và thử lại.'
                }), 400

            # 1. Cấp độ 1: Bẫy Bot tự động (Honeypot)
            if data.get('_hp_security_code'):
                return jsonify({'success': False, 'error': 'Yêu cầu bị từ chối do phát hiện dấu hiệu bất thường.'}), 400

            # 2. Cấp độ 1: Kiểm tra thời gian thao tác tối thiểu (Min Time-to-Submit)
            form_rendered_at = data.get('_form_rendered_at')
            if form_rendered_at:
                try:
                    time_elapsed_ms = (time.time() * 1000) - float(form_rendered_at)
                    if 0 <= time_elapsed_ms < 3500:  # Nộp form dưới 3.5 giây -> Bot spam
                        return jsonify({'success': False, 'error': 'Thời gian gửi form quá nhanh. Vui lòng kiểm tra lại thông tin hồ sơ.'}), 400
                except (ValueError, TypeError):
                    pass

            # 3. Cấp độ 2: Giới hạn tần suất nộp (Rate Limit theo IP: max 5 lần / 10 phút, giãn cách 10s)
            allowed, limit_msg = submit_limiter.is_allowed(client_ip, max_requests=5, window_seconds=600, min_interval_seconds=10)
            if not allowed:
                return jsonify({'success': False, 'error': limit_msg}), 429

            # 4. Cấp độ 1: Chặn gửi trùng lặp thông tin cùng 1 ứng viên trong 10 phút (Deduplication)
            if ho_ten:
                cutoff_time = datetime.utcnow() - timedelta(minutes=10)
                recent_same = FormHistory.query.filter(
                    FormHistory.ho_ten.ilike(ho_ten),
                    FormHistory.ngay_tao >= cutoff_time,
                    FormHistory.is_deleted == False
                ).all()

                curr_phone = str(data.get('Lienhe', '')).strip()
                curr_dob = str(data.get('Ngaysinh', '')).strip()

                for r in recent_same:
                    try:
                        prev_json = json.loads(r.data_json or '{}')
                        prev_phone = str(prev_json.get('Lienhe', '')).strip()
                        prev_dob = str(prev_json.get('Ngaysinh', '')).strip()

                        phone_match = bool(curr_phone and prev_phone and curr_phone == prev_phone)
                        dob_match = bool(curr_dob and prev_dob and curr_dob == prev_dob)

                        if phone_match or dob_match or (not curr_phone and not curr_dob):
                            return jsonify({
                                'success': False,
                                'error': f'Hồ sơ của ứng viên "{ho_ten}" đã được gửi lên hệ thống trong vòng 10 phút qua. Vui lòng không nộp lặp lại liên tục.'
                            }), 429
                    except Exception:
                        pass

        # Dọn sạch các trường bảo mật trước khi lưu vào DB
        data.pop('_hp_security_code', None)
        data.pop('_form_rendered_at', None)
        data.pop('cf-turnstile-response', None)
        data.pop('turnstile_token', None)
        allow_duplicate = bool(data.pop('allow_duplicate', False))

        # Kiểm tra trùng lặp hồ sơ khi tạo mới (trùng Họ tên + Ngày sinh, số CCCD/Hộ chiếu hoặc Số điện thoại)
        if not record_id and not allow_duplicate:
            dups = find_duplicate_candidates(
                hoten=ho_ten,
                ngaysinh=str(data.get('Ngaysinh', '')).strip(),
                cccd=str(data.get('CCCD', '')).strip(),
                phone=str(data.get('Lienhe', '')).strip()
            )
            if dups:
                first_dup = dups[0]
                return jsonify({
                    'success': False,
                    'is_duplicate': True,
                    'error': f'Phát hiện trùng lặp với ứng viên [{first_dup["ma_so"]}] - {first_dup["ho_ten"]} ({first_dup["match_reason"]}). Vui lòng kiểm tra lại!',
                    'duplicates': dups
                }), 409

        if ma_so and ma_so.upper() != 'CHO_DUYET':
            existing = FormHistory.query.filter_by(ma_so=ma_so, is_deleted=False).first()
            if existing and (not record_id or int(record_id) != existing.id):
                # NẾU LÀ TẠO MỚI HOẶC PHÊ DUYỆT HỒ SƠ CHƯA CÓ MÃ (CHO_DUYET)
                # Tự động thăng cấp mã kế tiếp còn trống (Zero-Error Conflict Resolver)!
                is_new_or_approving = not record_id
                if record_id:
                    rec_check = db.session.get(FormHistory, int(record_id))
                    if rec_check and (not rec_check.ma_so or str(rec_check.ma_so).strip().upper() == 'CHO_DUYET'):
                        is_new_or_approving = True

                m_pref = re.match(r'^([A-Za-z]+)(\d+)$', ma_so.strip())
                if is_new_or_approving and m_pref and m_pref.group(1).upper() in ['MD', 'FD', 'KD', 'G', 'CD', 'GV']:
                    pref = m_pref.group(1).upper()
                    new_code_info = get_next_candidate_code(pref)
                    original_ma_so = ma_so
                    ma_so = new_code_info['next_code']
                    data['Maso'] = ma_so
                    code_auto_adjusted = True
                else:
                    return jsonify({'success': False, 'error': f'Mã số "{ma_so}" đã tồn tại.'}), 400

        if record_id:
            record = db.session.get(FormHistory, int(record_id))
            if not record: return jsonify({'success': False, 'error': 'Not found'}), 404
            old_data = json.loads(record.data_json) if record.data_json else {}
            for key in ('photo', 'qr_line', 'document_images'):
                if key not in data and old_data.get(key): data[key] = old_data[key]
            record.ma_so = ma_so or 'CHO_DUYET'
            record.ho_ten = ho_ten
            record.ngay_tao = datetime.utcnow() # Float edited candidates to the top of the list
            
            # Xử lý NPT
            if 'f48_emp' in data or 'f48_partner' in data:
                emp = data.get('f48_emp', '').strip()
                partner = data.get('f48_partner', '').strip()
                if emp and partner: f48_raw = f"{emp} - {partner}"
                elif emp: f48_raw = emp
                elif partner: f48_raw = partner
                else: f48_raw = ""
                data['f48'] = f48_raw
            else:
                f48_raw = data.get('f48', '').strip()
            
            final_npt = normalize_npt(f48_raw)
            data['f48'] = final_npt
            record.nguoi_phu_trach = final_npt

            if 'Donhang' in data:
                record.don_hang = str(data.get('Donhang', '')).strip()
            else:
                data['Donhang'] = record.don_hang or ''
            record.data_json = json.dumps(_prepare_data_for_db(data), ensure_ascii=False)
            db.session.commit()
            msg = 'Đã cập nhật.'
        else:
            don_hang = str(data.get('Donhang', '')).strip()
            
            # Xử lý NPT
            if 'f48_emp' in data or 'f48_partner' in data:
                emp = data.get('f48_emp', '').strip()
                partner = data.get('f48_partner', '').strip()
                if emp and partner: f48_raw = f"{emp} - {partner}"
                elif emp: f48_raw = emp
                elif partner: f48_raw = partner
                else: f48_raw = ""
                data['f48'] = f48_raw
            else:
                f48_raw = data.get('f48', '').strip()
                
            final_npt = normalize_npt(f48_raw)
            data['f48'] = final_npt
            
            record = FormHistory(
                ma_so=ma_so or 'CHO_DUYET',
                ho_ten=ho_ten,
                don_hang=don_hang,
                nguoi_phu_trach=final_npt,
                data_json=json.dumps(_prepare_data_for_db(data), ensure_ascii=False)
            )
            db.session.add(record)
            db.session.commit()
            msg = 'Đã nộp form.'

        return jsonify({
            'success': True,
            'id': record.id,
            'ma_so': record.ma_so,
            'msg': msg,
            'code_auto_adjusted': code_auto_adjusted,
            'original_ma_so': original_ma_so
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/translate', methods=['POST'])
def api_translate():
    try:
        # Rate limiting cho /api/translate nếu không phải admin (tối đa 30 lượt / phút)
        is_admin = False
        try:
            if basic_auth.authenticate():
                is_admin = True
        except Exception:
            pass

        if not is_admin:
            client_ip = get_client_ip()
            allowed, limit_msg = translate_limiter.is_allowed(client_ip, max_requests=30, window_seconds=60, min_interval_seconds=0)
            if not allowed:
                return jsonify({'success': False, 'error': 'Bạn đang yêu cầu dịch quá nhanh. Vui lòng chờ 1 phút.'}), 429

        data = request.get_json() or {}
        text = data.get('text', '').strip()
        trans_type = data.get('type', 'name')  # 'name' hoặc 'free'
        if not text:
            return jsonify({'success': True, 'translated': ''})
        # 'free': dịch nội dung tự do (công việc, lời bình, năm kinh nghiệm...)
        # 'name': dịch Họ Tên (ưu tiên từ điển tên riêng tiếng Việt)
        if trans_type == 'free':
            translated = translate_free(text)
        else:
            translated = translate_name(text)
        return jsonify({'success': True, 'translated': translated})
    except: return jsonify({'success': False}), 500

@app.route('/api/download-cv/<maso>', methods=['GET'])
@auth_required
def download_history(maso):
    try:
        record = FormHistory.query.filter_by(ma_so=maso).order_by(FormHistory.ngay_tao.desc()).first()
        if not record: return jsonify({"error": "Not found"}), 404
        html_content = generate_html_resume(json.loads(record.data_json), record=record)
        filename = f"{maso}_{sanitize_filename_master(record.ho_ten)}.html"
        return send_file(io.BytesIO(html_content.encode('utf-8')), mimetype='text/html', as_attachment=True, download_name=filename)
    except: return jsonify({"error": "Error"}), 400

@app.route('/cv/<path:slug>', methods=['GET'])
def secure_web_view(slug):
    # Chặn robot xem trước của Line/Zalo/Social để tránh hiện khung preview rườm rà
    user_agent = request.headers.get('User-Agent', '').lower()
    bot_keywords = ['line-pbot', 'facebookexternalhit', 'zalo-uri-validator', 'bot', 'crawler', 'spider']
    if any(k in user_agent for k in bot_keywords):
        return "Preview blocked for privacy", 403

    try:
        # Hỗ trợ 2 định dạng:
        # 1. /cv/92/MD13243_Nguyen_Van_Chuc (id/slug) -> Ưu tiên ID (chính xác nhất)
        # 2. /cv/MD13243_Nguyen_Van_Chuc (slug) -> Tìm theo Maso (tiện lợi)
        
        parts = slug.split('/')
        record = None
        
        if len(parts) >= 2:
            # Định dạng id/slug
            try:
                rid = int(parts[0])
                record = db.session.get(FormHistory, rid)
            except: pass
        
        if not record:
            # Định dạng slug (tìm theo Maso)
            # Tách lấy phần trước dấu _ đầu tiên hoặc dùng cả slug nếu không có _
            maso_part = slug.split('_')[0] if '_' in slug else slug
            # Trường hợp đặc biệt: Nếu slug là số nguyên, thử tìm theo ID
            if slug.isdigit():
                record = db.session.get(FormHistory, int(slug))
            
            if not record:
                # Tìm bản ghi mới nhất có mã số này
                record = FormHistory.query.filter_by(ma_so=maso_part).order_by(FormHistory.ngay_tao.desc()).first()

        if not record: return "Không tìm thấy hồ sơ / Not found", 404
        
        # Kiểm tra maso trong slug (nếu có id/maso) để đảm bảo tính bảo mật/nhất quán
        # (Nếu dùng Maso từ slug thì record đã khớp rồi)
        
        html_content = generate_html_resume(json.loads(record.data_json), skip_images=True, record=record, use_static_assets=True)
        # Tạo tên file đẹp cho trình duyệt
        clean_name = sanitize_filename_master(record.ho_ten)
        filename = f"{record.ma_so}_{clean_name}.html"
        encoded_filename = quote(filename)
        
        response = Response(html_content, mimetype="text/html")
        response.headers["Content-Type"] = "text/html; charset=utf-8"
        response.headers["Content-Disposition"] = f'inline; filename="{filename}"; filename*=UTF-8\'\'{encoded_filename}'
        return response
    except Exception as e:
        traceback.print_exc()
        return str(e), 500


@app.route('/api/employees', methods=['GET', 'POST', 'DELETE'])
@auth_required
def handle_employees():
    if request.method == 'GET':
        emps = Employee.query.order_by(Employee.name).all()
        return jsonify({'success': True, 'data': [e.name for e in emps]})
    elif request.method == 'POST':
        data = request.json or {}
        name = (data.get('name') or '').strip()
        if not name:
            return jsonify({'success': False, 'message': 'Tên không hợp lệ'})
        existing = Employee.query.filter_by(name=name).first()
        if not existing:
            db.session.add(Employee(name=name))
            db.session.commit()
        return jsonify({'success': True, 'message': 'Đã thêm nhân viên'})
    elif request.method == 'DELETE':
        data = request.json or {}
        name = (data.get('name') or '').strip()
        if not name:
            return jsonify({'success': False, 'message': 'Tên không hợp lệ'})
        emp = Employee.query.filter_by(name=name).first()
        if emp:
            db.session.delete(emp)
            db.session.commit()
            return jsonify({'success': True, 'message': 'Đã xóa nhân viên'})
        return jsonify({'success': False, 'message': 'Không tìm thấy nhân viên'})

def sort_history_records(record_list):
    """Sắp xếp danh sách hồ sơ: CHO_DUYET lên đầu, sau đó theo số thứ tự trong mã số giảm dần (bé dần: MD13543 > MD13542 > MD13540...), rồi mã số giảm dần, cuối cùng ID giảm dần."""
    def get_sort_key(r):
        ms = (getattr(r, 'ma_so', '') or '').strip().upper()
        is_cho = 1 if ms == 'CHO_DUYET' else 0
        m = re.search(r'\d+', ms)
        num = int(m.group(0)) if m else -1
        rid = getattr(r, 'id', 0) or 0
        return (is_cho, num, ms, rid)
    return sorted(record_list, key=get_sort_key, reverse=True)

@app.route('/api/history', methods=['GET'])
@auth_required
def api_history():
    try:
        from sqlalchemy.orm import load_only
        from sqlalchemy import case
        # load_only: chỉ SELECT các cột cần thiết, bỏ qua data_json (chứa ảnh base64 nặng hàng MB)
        q = request.args.get('q', '').strip()
        
        query = FormHistory.query.filter_by(is_deleted=False)
        if q:
            keywords = [k.strip() for k in q.split(',') if k.strip()]
            if keywords:
                from sqlalchemy import or_
                dialect = db.engine.dialect.name
                conditions = []
                for idx, kw in enumerate(keywords):
                    if dialect == 'sqlite':
                        conditions.append(func.json_remove(FormHistory.data_json, '$.photo', '$.qr_line', '$.document_images', '$.signature').ilike(f'%{kw}%'))
                    else:
                        param_name = f"kw_{idx}"
                        conditions.append(text(f"(data_json::jsonb - 'photo' - 'qr_line' - 'document_images' - 'signature')::text ILIKE :{param_name}").bindparams(**{param_name: f'%{kw}%'}))
                if conditions:
                    query = query.filter(or_(*conditions))
            
        records = (
            query
            .options(load_only(
                FormHistory.id,
                FormHistory.ma_so,
                FormHistory.ho_ten,
                FormHistory.ngay_tao,
                FormHistory.is_selected,
                FormHistory.don_hang,
                FormHistory.nguoi_phu_trach,
                FormHistory.selected_job,
                FormHistory.passport_expiry,
                FormHistory.id_card_expiry,
                FormHistory.health_check_expiry,
                FormHistory.judicial_record_2_expiry,
                FormHistory.placement_status,
                FormHistory.factory_id,
                FormHistory.appraisal_id,
                FormHistory.visa_id,
                FormHistory.placement_note,
                FormHistory.date_trinh_cuc,
                FormHistory.date_trinh_cuc_expected,
                FormHistory.date_lam_visa,
                FormHistory.date_nhan_visa,
                FormHistory.date_xuat_canh,
                FormHistory.date_xuat_canh_actual,
                FormHistory.cancel_date,
                FormHistory.cancel_reason,
                FormHistory.is_archived
            ))
            .order_by(
                case(
                    (FormHistory.ma_so == 'CHO_DUYET', 1),
                    else_=0
                ).desc(),
                func.length(FormHistory.ma_so).desc(),
                FormHistory.ma_so.desc(),
                FormHistory.ngay_tao.desc()
            )
            .all()
        )
        records = sort_history_records(records)

        vietnam_tz = timezone(timedelta(hours=7))
        data = [{
            'id': r.id, 'ma_so': r.ma_so, 'ho_ten': r.ho_ten,
            'don_hang': getattr(r, 'don_hang', '') or '',
            'is_selected': getattr(r, 'is_selected', False),
            'selected_job': getattr(r, 'selected_job', '') or '',
            'nguoi_phu_trach': getattr(r, 'nguoi_phu_trach', '') or '',
            'ngay_tao': r.ngay_tao.replace(tzinfo=timezone.utc).astimezone(vietnam_tz).strftime("%d/%m/%Y %H:%M:%S") if r.ngay_tao else '',
            'passport_expiry': getattr(r, 'passport_expiry', '') or '',
            'id_card_expiry': getattr(r, 'id_card_expiry', '') or '',
            'health_check_expiry': getattr(r, 'health_check_expiry', '') or '',
            'judicial_record_2_expiry': getattr(r, 'judicial_record_2_expiry', '') or '',
            'placement_status': getattr(r, 'placement_status', 'GOM_HO_SO') or 'GOM_HO_SO',
            'factory_id': getattr(r, 'factory_id', '') or '',
            'appraisal_id': getattr(r, 'appraisal_id', '') or '',
            'visa_id': getattr(r, 'visa_id', '') or '',
            'placement_note': getattr(r, 'placement_note', '') or '',
            'date_trinh_cuc': getattr(r, 'date_trinh_cuc', '') or '',
            'date_trinh_cuc_expected': getattr(r, 'date_trinh_cuc_expected', '') or '',
            'date_lam_visa': getattr(r, 'date_lam_visa', '') or '',
            'date_nhan_visa': getattr(r, 'date_nhan_visa', '') or '',
            'date_xuat_canh': getattr(r, 'date_xuat_canh', '') or '',
            'date_xuat_canh_actual': getattr(r, 'date_xuat_canh_actual', '') or '',
            'cancel_date': getattr(r, 'cancel_date', '') or '',
            'cancel_reason': getattr(r, 'cancel_reason', '') or '',
            'is_archived': getattr(r, 'is_archived', False)
        } for r in records]
        return jsonify({'success': True, 'data': data})
    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/history/<int:record_id>/data', methods=['GET'])
@auth_required
def api_history_data(record_id):
    try:
        record = db.session.get(FormHistory, record_id)
        if not record: return jsonify({'success': False, 'error': 'Not found'}), 404
        return jsonify({
            'success': True, 
            'data_json': json.loads(record.data_json) if record.data_json else {}
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/history/bulk-delete', methods=['POST'])
@auth_required
def api_bulk_delete_history():
    try:
        data = request.get_json() or {}
        ids = data.get('ids', [])
        if not ids: return jsonify({'success': False, 'error': 'No IDs'}), 400
        records = FormHistory.query.filter(FormHistory.id.in_([int(i) for i in ids])).all()
        now_utc = datetime.utcnow()
        for r in records:
            r.is_deleted = True
            r.deleted_at = now_utc
            try:
                if r.data_json:
                    jd = json.loads(r.data_json)
                    jd.pop('photo', None)
                    jd.pop('qr_line', None)
                    jd.pop('document_images', None)
                    r.data_json = json.dumps(jd)
            except: pass
        db.session.commit()
        return jsonify({'success': True, 'deleted': len(records)})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/history/<int:record_id>', methods=['DELETE'])
@auth_required
def api_delete_history(record_id):
    try:
        r = db.session.get(FormHistory, record_id)
        if r:
            r.is_deleted = True
            r.deleted_at = datetime.utcnow()
            try:
                if r.data_json:
                    jd = json.loads(r.data_json)
                    jd.pop('photo', None)
                    jd.pop('qr_line', None)
                    jd.pop('document_images', None)
                    r.data_json = json.dumps(jd)
            except: pass
            db.session.commit()
        return jsonify({'success': True})
    except: return jsonify({'success': False}), 500

@app.route('/api/history/<int:record_id>/zip-pack', methods=['GET'])
@auth_required
def api_history_zip_pack(record_id):
    try:
        r = db.session.get(FormHistory, record_id)
        if not r: return jsonify({'success': False, 'error': 'Record not found'}), 404
        
        form_data = json.loads(r.data_json) if r.data_json else {}
        
        # 1. Trích xuất các ảnh tài liệu (Base64) ra để đóng gói
        doc_images_raw = form_data.get('document_images', [])
        rel_doc_filenames = []
        images_pack = []
        
        for idx, img_data in enumerate(doc_images_raw):
            if isinstance(img_data, str) and img_data.startswith('data:image/'):
                try:
                    header, encoded = img_data.split(',', 1)
                    ext = 'png'
                    if 'image/' in header:
                        ext = header.split(';')[0].split('/')[-1]
                        if ext == 'jpeg': ext = 'jpg'
                    img_filename = f"{r.ma_so}_{sanitize_filename_master(r.ho_ten)}_tailieu_{idx}.{ext}"
                    images_pack.append({
                        'filename': img_filename,
                        'base64': encoded
                    })
                    rel_doc_filenames.append(img_filename)
                except Exception as ex_img:
                    print(f"[ZIP Pack] Lỗi trích xuất ảnh tài liệu {idx} cho {r.id}: {ex_img}")
            elif isinstance(img_data, str) and img_data.startswith('http'):
                rel_doc_filenames.append(img_data)
                
        # 2. Thay thế list Base64 bằng list tên file ảnh tương đối
        render_form_data = dict(form_data)
        render_form_data['document_images'] = rel_doc_filenames

        # skip_images=True: vẫn hiển thị ảnh chân dung/QR bằng URL trực tiếp, không fetch R2
        html_content = generate_html_resume(render_form_data, skip_images=True, record=r)
        html_filename = f"{r.ma_so}_{sanitize_filename_master(r.ho_ten)}.html"
        
        return jsonify({
            'success': True,
            'html_filename': html_filename,
            'html_content': html_content,
            'images': images_pack
        })
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/history/bulk-assign-job', methods=['POST'])
@auth_required
def api_bulk_assign_job():
    try:
        data = request.get_json() or {}
        ids = data.get('ids', [])
        don_hang = str(data.get('don_hang', '')).strip()
        if not ids: return jsonify({'success': False, 'error': 'No IDs provided'}), 400
        
        records = FormHistory.query.filter(FormHistory.id.in_([int(i) for i in ids])).all()
        for r in records:
            current_jobs_str = (r.don_hang or "").strip()
            new_donhang = don_hang
            
            if current_jobs_str:
                current_jobs = [j.strip() for j in re.split(r'[,;]+', current_jobs_str) if j.strip()]
                target_upper = unicodedata.normalize('NFC', don_hang.upper())
                already_has = any(unicodedata.normalize('NFC', j.upper()) == target_upper for j in current_jobs)
                
                if not already_has:
                    current_jobs.append(don_hang)
                    new_donhang = ", ".join(current_jobs)
                else:
                    new_donhang = current_jobs_str # giữ nguyên
                    
            r.don_hang = new_donhang
            try:
                if r.data_json:
                    jd = json.loads(r.data_json)
                    jd['Donhang'] = new_donhang
                    r.data_json = json.dumps(jd, ensure_ascii=False)
            except:
                pass
        db.session.commit()
        return jsonify({'success': True, 'count': len(records)})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/api/history/assign-job-by-maso', methods=['POST'])
@auth_required
def api_assign_job_by_maso():
    try:
        data = request.get_json() or {}
        maso_list = data.get('maso_list', [])
        don_hang = str(data.get('don_hang', '')).strip()
        old_don_hang = str(data.get('old_don_hang', '')).strip()
        mode = str(data.get('mode', '')).strip().lower() # 'add' hoặc 'sync'
        
        # Chuẩn hóa danh sách mã số và tên đơn hàng mục tiêu
        clean_masos = [unicodedata.normalize('NFC', str(m).strip().upper()) for m in maso_list if str(m).strip()]
        target_job = unicodedata.normalize('NFC', don_hang.upper())
        old_job = unicodedata.normalize('NFC', old_don_hang.upper()) if old_don_hang else target_job
        
        # Nếu không truyền mode: nếu có old_don_hang hoặc clean_masos rỗng -> 'sync'; ngược lại mặc định 'add'
        if not mode:
            mode = 'sync' if (old_don_hang or not clean_masos) else 'add'
            
        # Trường hợp 1: Tên đơn hàng trống -> Xóa sạch đơn hàng cho các mã số trong list
        if not target_job:
            if not clean_masos:
                return jsonify({'success': False, 'error': 'No candidate codes provided'}), 400
            records = FormHistory.query.filter(
                func.upper(FormHistory.ma_so).in_(clean_masos),
                FormHistory.is_deleted == False
            ).all()
            for r in records:
                r.don_hang = ""
                try:
                    if r.data_json:
                        jd = json.loads(r.data_json)
                        jd['Donhang'] = ""
                        r.data_json = json.dumps(jd, ensure_ascii=False)
                except:
                    pass
            db.session.commit()
            return jsonify({'success': True, 'count': len(records), 'not_found': []})
            
        # Trường hợp 2: Chế độ THÊM ỨNG VIÊN VÀO ĐƠN HÀNG (mode == 'add')
        # Dùng khi nhập nhanh ở đầu trang: CHỈ THÊM vào các ứng viên được chọn, KHÔNG xóa các ứng viên cũ của đơn!
        if mode == 'add':
            if not clean_masos:
                return jsonify({'success': False, 'error': 'Vui lòng nhập ít nhất một mã số ứng viên'}), 400
                
            records = FormHistory.query.filter(
                func.upper(FormHistory.ma_so).in_(clean_masos),
                FormHistory.is_deleted == False
            ).all()
            
            found_masos = set()
            updated_count = 0
            for r in records:
                r_maso = unicodedata.normalize('NFC', (r.ma_so or '').strip().upper())
                found_masos.add(r_maso)
                
                donhang_str = (r.don_hang or '').strip()
                current_jobs = [j.strip() for j in re.split(r'[,;]+', donhang_str) if j.strip()]
                current_jobs_upper = [unicodedata.normalize('NFC', j.upper()) for j in current_jobs]
                
                if target_job not in current_jobs_upper:
                    current_jobs.append(don_hang)
                    new_donhang = ", ".join(current_jobs)
                    r.don_hang = new_donhang
                    try:
                        if r.data_json:
                            jd = json.loads(r.data_json)
                            jd['Donhang'] = new_donhang
                            r.data_json = json.dumps(jd, ensure_ascii=False)
                    except:
                        pass
                    updated_count += 1
                    
            db.session.commit()
            not_found = [m for m in clean_masos if m not in found_masos]
            return jsonify({'success': True, 'count': updated_count, 'not_found': not_found})
            
        # Trường hợp 3: Chế độ ĐỒNG BỘ / SỬA / XÓA ĐƠN HÀNG (mode == 'sync')
        # Dùng khi bấm nút "Sửa" đơn hàng hoặc nút "Bỏ" đơn hàng
        all_active = FormHistory.query.filter(FormHistory.is_deleted == False).all()
        updated_count = 0
        found_masos = set()
        
        for r in all_active:
            r_maso = unicodedata.normalize('NFC', (r.ma_so or '').strip().upper())
            
            # Bảo vệ ứng viên chưa cấp mã số (CHO_DUYET hoặc rỗng) không bị xóa nhầm khi admin sửa đơn
            if not r_maso or r_maso == 'CHO_DUYET':
                donhang_str = (r.don_hang or '').strip()
                current_jobs = [j.strip() for j in re.split(r'[,;]+', donhang_str) if j.strip()]
                current_jobs_upper = [unicodedata.normalize('NFC', j.upper()) for j in current_jobs]
                has_old = old_job in current_jobs_upper
                # Nếu đơn hàng được đổi tên, cập nhật tên mới cho hồ sơ chờ duyệt
                if has_old and old_job != target_job:
                    new_jobs = [don_hang if unicodedata.normalize('NFC', j.upper()) == old_job else j for j in current_jobs]
                    r.don_hang = ", ".join(new_jobs)
                    if r.data_json:
                        try:
                            jd = json.loads(r.data_json)
                            jd['Donhang'] = r.don_hang
                            r.data_json = json.dumps(jd, ensure_ascii=False)
                        except:
                            pass
                    updated_count += 1
                continue
                
            donhang_str = (r.don_hang or '').strip()
            current_jobs = [j.strip() for j in re.split(r'[,;]+', donhang_str) if j.strip()]
            current_jobs_upper = [unicodedata.normalize('NFC', j.upper()) for j in current_jobs]
            
            has_old = old_job in current_jobs_upper
            has_target = target_job in current_jobs_upper
            in_new_list = r_maso in clean_masos
            
            changed = False
            if in_new_list:
                found_masos.add(r_maso)
                # Ứng viên thuộc danh sách đơn hàng
                # Nếu đổi tên đơn hàng: thay thế old_job thành don_hang; nếu chưa có thì thêm mới
                new_jobs = []
                already_in = False
                for j in current_jobs:
                    j_norm = unicodedata.normalize('NFC', j.upper())
                    if j_norm == old_job or j_norm == target_job:
                        if not already_in:
                            new_jobs.append(don_hang)
                            already_in = True
                    else:
                        new_jobs.append(j)
                if not already_in:
                    new_jobs.append(don_hang)
                    
                # Deduplicate giữ nguyên thứ tự
                seen = set()
                dedup = []
                for j in new_jobs:
                    jn = unicodedata.normalize('NFC', j.upper())
                    if jn not in seen:
                        seen.add(jn)
                        dedup.append(j)
                        
                new_donhang = ", ".join(dedup)
                if new_donhang != donhang_str:
                    r.don_hang = new_donhang
                    changed = True
                    
                # Cập nhật selected_job nếu đổi tên đơn hàng
                if old_job != target_job and getattr(r, 'selected_job', None):
                    sel_norm = unicodedata.normalize('NFC', r.selected_job.strip().upper())
                    if sel_norm == old_job:
                        r.selected_job = don_hang
                        changed = True
            else:
                # Ứng viên KHÔNG nằm trong danh sách mới: bớt đơn hàng này ra khỏi hồ sơ
                # (Lưu ý: KHÔNG tự ý hủy kết quả trúng tuyển của ứng viên nếu đơn hàng tuyển liên tục theo nhiều đợt)
                if has_old or has_target:
                    new_jobs = [j for j in current_jobs if unicodedata.normalize('NFC', j.upper()) not in (old_job, target_job)]
                    r.don_hang = ", ".join(new_jobs)
                    changed = True
                            
            if changed:
                if r.data_json:
                    try:
                        jd = json.loads(r.data_json)
                        jd['Donhang'] = r.don_hang
                        r.data_json = json.dumps(jd, ensure_ascii=False)
                    except:
                        pass
                updated_count += 1
                
        db.session.commit()
        not_found = [m for m in clean_masos if m not in found_masos]
        return jsonify({'success': True, 'count': updated_count, 'not_found': not_found})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/api/history/remove-job-from-maso', methods=['POST'])
@auth_required
def api_remove_job_from_maso():
    try:
        data = request.get_json() or {}
        ma_so = unicodedata.normalize('NFC', str(data.get('ma_so', '')).strip().upper())
        job_to_remove = unicodedata.normalize('NFC', str(data.get('don_hang', '')).strip().upper())
        if not ma_so or not job_to_remove:
            return jsonify({'success': False, 'error': 'Missing parameters'}), 400
            
        records = FormHistory.query.filter(
            func.upper(FormHistory.ma_so) == ma_so,
            FormHistory.is_deleted == False
        ).all()
        updated_count = 0
        
        for r in records:
            donhang_str = (r.don_hang or '').strip()
            if not donhang_str:
                continue
            
            jobs = [j.strip() for j in re.split(r'[,;]+', donhang_str) if j.strip()]
            new_jobs = [j for j in jobs if unicodedata.normalize('NFC', j.strip().upper()) != job_to_remove]
            
            if len(new_jobs) != len(jobs):
                new_donhang = ", ".join(new_jobs)
                r.don_hang = new_donhang
                try:
                    if r.data_json:
                        jd = json.loads(r.data_json)
                        jd['Donhang'] = new_donhang
                        r.data_json = json.dumps(jd, ensure_ascii=False)
                except:
                    pass
                updated_count += 1
                
        db.session.commit()
        return jsonify({'success': True, 'count': updated_count})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': str(e)}), 500



def classify_placement_record(r):
    """
    Phân loại trạng thái hồ sơ một cách chặt chẽ và loại trừ lẫn nhau (Mutually Exclusive):
    - DELETED: Hồ sơ đã bị xóa mềm.
    - CANCELLED: Hồ sơ đã bị hủy/rút đơn (có ngày hủy cancel_date hoặc trạng thái CANCELLED).
    - DEPARTED: Hồ sơ đã xuất cảnh (is_archived=True, hoặc placement_status == 'XUAT_CANH', hoặc có date_xuat_canh_actual).
    - ACTIVE: Hồ sơ đang xử lý tiến độ bình thường (GOM_HO_SO, TRINH_CUC, LAM_VISA, NHAN_VISA, v.v.).
    """
    if getattr(r, 'is_deleted', False):
        return 'DELETED'
    
    # Ưu tiên kiểm tra hủy hồ sơ trước
    if (r.cancel_date and str(r.cancel_date).strip()) or (r.placement_status or '').strip().upper() == 'CANCELLED':
        return 'CANCELLED'
        
    # Kiểm tra đã xuất cảnh
    if (getattr(r, 'is_archived', False) or 
        (r.placement_status or '').strip().upper() == 'XUAT_CANH' or 
        (r.date_xuat_canh_actual and str(r.date_xuat_canh_actual).strip())):
        return 'DEPARTED'
        
    return 'ACTIVE'

def deduplicate_placement_records(records):
    """
    Khử trùng lặp ứng viên dựa trên mã số (ma_so) hoặc họ tên + ngày sinh.
    Ưu tiên giữ lại bản ghi có đầy đủ thông tin nhất (có thông tin nhà máy, tờ trình/visa, trạng thái tiến độ mới nhất).
    """
    unique_map = {}
    for r in records:
        ma_so_key = (r.ma_so or '').strip().upper()
        if ma_so_key:
            key = f"MS_{ma_so_key}"
        else:
            ho_ten_key = (r.ho_ten or '').strip().lower()
            key = f"NAME_{ho_ten_key}_{r.id}"
            
        if key not in unique_map:
            unique_map[key] = r
        else:
            existing = unique_map[key]
            def score(rec):
                s = 0
                if rec.factory_id: s += 10
                if rec.appraisal_id: s += 5
                if rec.visa_id: s += 5
                if rec.date_xuat_canh_actual: s += 20
                if rec.date_nhan_visa: s += 8
                if rec.date_trinh_cuc: s += 4
                if rec.placement_status and rec.placement_status != 'GOM_HO_SO': s += 6
                if getattr(rec, 'is_archived', False): s += 15
                s += (rec.id or 0) * 0.001
                return s
                
            if score(r) > score(existing):
                unique_map[key] = r
                
    return list(unique_map.values())

EXCEL_SKILL_MAPPING = {
    'f23': 'Hàn điện', 'f24': 'Hàn argon', 'f25': 'Hàn CO2', 'f26': 'Tig Mig',
    'f31': 'Tiện', 'f32': 'Phay', 'f33': 'Bào', 'f34': 'CNC',
    'f35': 'Đột dập', 'f41': 'Sửa chữa máy', 'f49': 'Lắp ráp cơ khí', 'f27': 'Đúc',
    'f50': 'Công nhân điện tử', 'f39': 'Nhựa', 'f36': 'In ấn', 'f28': 'Dệt',
    'f29': 'May', 'f40': 'Xây dựng', 'f37': 'Thợ mộc', 'f38': 'Lái xe tải/khách',
    'f30': 'Xe nâng', 'f44': 'Xe cẩu', 'f45': 'Cẩu trục', 'f46': 'Máy xúc',
    'f42': 'Điều dưỡng', 'f43': 'Giúp việc'
}

@app.route('/api/history/export-excel', methods=['POST'])
@auth_required
def api_export_excel():
    try:
        data = request.get_json() or {}
        ids = data.get('ids', [])
        year_val = data.get('year')
        
        if ids:
            # Khi xuất theo IDs (frontend chỉ gửi active records)
            active_records = FormHistory.query.filter(FormHistory.id.in_([int(i) for i in ids])).all()
            if year_val and str(year_val) != 'ALL':
                deleted_records = FormHistory.query.filter(
                    FormHistory.is_deleted == True,
                    func.extract('year', func.coalesce(FormHistory.deleted_at, FormHistory.ngay_tao)) == int(year_val)
                ).all()
                selected_records = FormHistory.query.filter(
                    FormHistory.is_selected == True,
                    func.extract('year', func.coalesce(FormHistory.selected_at, FormHistory.ngay_tao)) == int(year_val)
                ).all()
            else:
                deleted_records = FormHistory.query.filter(FormHistory.is_deleted == True).all()
                selected_records = FormHistory.query.filter(FormHistory.is_selected == True).all()
        elif year_val and str(year_val) != 'ALL':
            active_records = FormHistory.query.filter(
                FormHistory.is_deleted == False,
                func.extract('year', FormHistory.ngay_tao) == int(year_val)
            ).all()
            deleted_records = FormHistory.query.filter(
                FormHistory.is_deleted == True,
                func.extract('year', func.coalesce(FormHistory.deleted_at, FormHistory.ngay_tao)) == int(year_val)
            ).all()
            selected_records = FormHistory.query.filter(
                FormHistory.is_selected == True,
                func.extract('year', func.coalesce(FormHistory.selected_at, FormHistory.ngay_tao)) == int(year_val)
            ).all()
        else:
            active_records = FormHistory.query.filter(FormHistory.is_deleted == False).all()
            deleted_records = FormHistory.query.filter(FormHistory.is_deleted == True).all()
            selected_records = FormHistory.query.filter(FormHistory.is_selected == True).all()
        
        # records = active_records (để tương thích với logic bên dưới của Sheet 1 & Thống Kê)
        records = sort_history_records(active_records)
        # Khử trùng lặp và loại bỏ các bản ghi đã xóa khỏi danh sách trúng tuyển
        selected_records = deduplicate_placement_records([r for r in selected_records if not getattr(r, 'is_deleted', False)])
            
        if not records and not deleted_records:
            return jsonify({'success': False, 'error': 'No records found'}), 404
            
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Danh sách ứng viên"
        
        # 1. Main Title
        ws.merge_cells("A1:K1")
        title_cell = ws.cell(row=1, column=1, value="BÁO CÁO TỔNG HỢP DANH SÁCH ỨNG VIÊN - FCT HUMAN RESOURCE")
        title_cell.font = Font(name="Segoe UI", size=16, bold=True, color="FFFFFF")
        title_cell.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 35

        # 2. Subtitle
        ws.merge_cells("A2:K2")
        from datetime import datetime
        export_time_str = datetime.now().strftime("%d/%m/%Y %H:%M")
        subtitle_cell = ws.cell(row=2, column=1, value=f"Thời gian xuất báo cáo: {export_time_str}   |   Ứng viên đang hoạt động: {len(records)} hồ sơ   |   Đã xóa: {len(deleted_records)} hồ sơ (xem sheet 'Danh sách đã xóa')")
        subtitle_cell.font = Font(name="Segoe UI", size=11, italic=True, color="1E3A8A")
        subtitle_cell.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        subtitle_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 25

        # Spacer row 3
        ws.append([""] * 11)
        ws.row_dimensions[3].height = 10

        # Table headers at Row 4
        headers = ['Mã số', 'Họ tên', 'Ngày sinh', 'Trạng thái', 'Chiều cao (cm)', 'Cân nặng (kg)', 
                   'Trình độ văn hóa', 'Nơi ở', 'Tay nghề', 'Kinh nghiệm công việc', 'Người phụ trách']
        ws.append(headers)
        
        # Thống kê
        skills_count = {}
        edu_count = {}
        location_count = {}
        type_count = {'Nam (MD)': 0, 'Nữ (FD)': 0, 'Điều dưỡng (KD)': 0, 'Khác': 0}
        job_type_count = {'Nam công xưởng': 0, 'Nữ công xưởng': 0, 'Giúp việc & Khác': 0, 'Điều dưỡng': 0}
        
        for r in records:
            try:
                form_data = json.loads(r.data_json)
                ma_so = r.ma_so or ''
                ma_so_upper = ma_so.strip().upper()
                if ma_so_upper.startswith('MD'):
                    type_count['Nam (MD)'] += 1
                elif ma_so_upper.startswith('FD'):
                    type_count['Nữ (FD)'] += 1
                elif ma_so_upper.startswith('KD'):
                    type_count['Điều dưỡng (KD)'] += 1
                else:
                    type_count['Khác'] += 1
                    
                # Phân loại nhóm ngành nghề
                is_giup_viec = chk(form_data.get('f43')) # f43: Giúp việc
                if ma_so_upper.startswith('MD'):
                    job_type_count['Nam công xưởng'] += 1
                elif ma_so_upper.startswith('KD'):
                    job_type_count['Điều dưỡng'] += 1
                elif is_giup_viec:
                    job_type_count['Giúp việc & Khác'] += 1
                elif ma_so_upper.startswith('FD'):
                    job_type_count['Nữ công xưởng'] += 1
                else:
                    job_type_count['Giúp việc & Khác'] += 1
                    
                ho_ten = r.ho_ten or ''
                ngay_sinh = form_data.get('Ngaysinh', '')
                chieu_cao = form_data.get('Chieucao', '')
                can_nang = form_data.get('Cannang', '')
                hoc_van = form_data.get('Hocvan', '')
                noi_o = form_data.get('Noio', '')
                
                # Dịch học lực và nơi ở sang tiếng Việt cho báo cáo Excel
                hoc_van_vi = ZH_TO_VI.get(hoc_van.strip(), hoc_van) if hoc_van else ''
                noi_o_vi = ZH_TO_VI.get(noi_o.strip(), noi_o) if noi_o else ''
                
                nguoi_pt = form_data.get('f48', '')
                
                if hoc_van_vi:
                    edu_count[hoc_van_vi] = edu_count.get(hoc_van_vi, 0) + 1
                    
                if noi_o_vi:
                    noi_o_clean = noi_o_vi.strip()
                    if noi_o_clean:
                        location_count[noi_o_clean] = location_count.get(noi_o_clean, 0) + 1
                
                # Tay nghề
                skills = []
                for k, v in EXCEL_SKILL_MAPPING.items():
                    if form_data.get(k):
                        skills.append(v)
                        skills_count[v] = skills_count.get(v, 0) + 1
                tay_nghe = ", ".join(skills)
                
                # Kinh nghiệm
                kn = []
                for i in range(1, 4):
                    qg = form_data.get(f'QG{i}', '')
                    nam = form_data.get(f'N{i}', '')
                    cv = form_data.get(f'ndcv{i}', '')
                    if qg or cv:
                        parts = []
                        if qg: parts.append(qg)
                        if nam: parts.append(f"({nam})")
                        if cv: parts.append(f": {cv}")
                        kn.append(" ".join(parts))
                kinh_nghiem = "\n".join(kn)
                
                # Trạng thái
                trang_thai = '🎯 Trúng tuyển' if getattr(r, 'is_selected', False) else '📝 Gửi form'
                
                ws.append([ma_so, ho_ten, ngay_sinh, trang_thai, chieu_cao, can_nang, hoc_van_vi, noi_o_vi, tay_nghe, kinh_nghiem, nguoi_pt])
            except Exception as e:
                print("Error parsing record:", e)
                pass
                
        # Premium Styling
        thin_border = Border(left=Side(style='thin', color="CBD5E1"), right=Side(style='thin', color="CBD5E1"), top=Side(style='thin', color="CBD5E1"), bottom=Side(style='thin', color="CBD5E1"))
        header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid") # FCT Blue
        header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=11)
        zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid") # Slate-50
        body_font = Font(name="Segoe UI", size=10)
        
        ws.row_dimensions[4].height = 30 # Header height
        ws.freeze_panes = 'A5'
        
        for col_num, cell in enumerate(ws[4], 1):
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
            
        selected_row_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid") # Xanh lá pastel (Emerald-100)
        
        for row_idx, row in enumerate(ws.iter_rows(min_row=5, max_row=ws.max_row, min_col=1, max_col=11), 5):
            is_even = (row_idx % 2 == 0)
            ws.row_dimensions[row_idx].height = 40 # Tăng chiều cao mặc định cho dòng để dễ đọc hơn
            
            is_selected_row = (row[3].value == '🎯 Trúng tuyển')
            row_fill = selected_row_fill if is_selected_row else (zebra_fill if is_even else None)
            
            for cell in row:
                cell.font = body_font
                cell.border = thin_border
                # Column Kinh nghiệm (cột 10) căn trái, các cột khác căn giữa
                if cell.column == 10:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif cell.column == 9:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True) # Tay nghề căn trái
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                
                if row_fill:
                    cell.fill = row_fill
                    
        # Fixed professional column widths
        col_widths = {'A':15, 'B':26, 'C':15, 'D':20, 'E':16, 'F':16, 'G':20, 'H':20, 'I':32, 'J':55, 'K':22}
        for col_let, width in col_widths.items():
            ws.column_dimensions[col_let].width = width
            
        # Thêm AutoFilter
        ws.auto_filter.ref = f"A4:K{ws.max_row}"
        
        # =========================================================
        # SHEET 2: DANH SÁCH ĐÃ XÓA (Soft-deleted records)
        # =========================================================
        ws_del = wb.create_sheet(title="Danh sách đã xóa")
        
        # Title banner
        ws_del.merge_cells("A1:L1")
        del_title_cell = ws_del.cell(row=1, column=1, value="DANH SÁCH ỨNG VIÊN ĐÃ XÓA KHỎI HỆ THỐNG - FCT HUMAN RESOURCE")
        del_title_cell.font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        del_title_cell.fill = PatternFill(start_color="7F1D1D", end_color="7F1D1D", fill_type="solid")
        del_title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws_del.row_dimensions[1].height = 35
        
        # Subtitle
        ws_del.merge_cells("A2:L2")
        del_subtitle = ws_del.cell(row=2, column=1,
            value=f"Thời gian xuất báo cáo: {export_time_str}   |   Tổng số đã xóa: {len(deleted_records)} hồ sơ   |   Trong đó trúng tuyển: {sum(1 for r in deleted_records if getattr(r,'is_selected',False))} hồ sơ")
        del_subtitle.font = Font(name="Segoe UI", size=10, italic=True, color="7F1D1D")
        del_subtitle.fill = PatternFill(start_color="FEF2F2", end_color="FEF2F2", fill_type="solid")
        del_subtitle.alignment = Alignment(horizontal="center", vertical="center")
        ws_del.row_dimensions[2].height = 22
        
        # Spacer row 3
        ws_del.append([""] * 12)
        ws_del.row_dimensions[3].height = 8
        
        # Headers at row 4 (thêm cột Trạng thái và Đơn hàng trúng tuyển)
        del_headers = ['Mã số', 'Họ tên', 'Ngày sinh', 'Trạng thái', 'Đơn hàng trúng tuyển',
                       'Chiều cao (cm)', 'Cân nặng (kg)', 'Trình độ văn hóa',
                       'Nơi ở', 'Tay nghề', 'Kinh nghiệm công việc', 'Người phụ trách']
        ws_del.append(del_headers)
        
        # Style header row
        del_header_fill = PatternFill(start_color="7F1D1D", end_color="7F1D1D", fill_type="solid")
        del_header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=11)
        del_thin_border = Border(
            left=Side(style='thin', color="FCA5A5"),
            right=Side(style='thin', color="FCA5A5"),
            top=Side(style='thin', color="FCA5A5"),
            bottom=Side(style='thin', color="FCA5A5")
        )
        ws_del.row_dimensions[4].height = 30
        ws_del.freeze_panes = 'A5'
        
        for cell in ws_del[4]:
            cell.fill = del_header_fill
            cell.font = del_header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = del_thin_border
        
        # Row fills
        del_selected_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")  # Xanh lá = trúng tuyển
        del_deleted_fill  = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")   # Đỏ nhạt = đã xóa
        del_zebra_fill    = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")   # Đỏ cực nhạt = zebra
        
        for r in deleted_records:
            try:
                form_data = json.loads(r.data_json) if r.data_json else {}
                ma_so = r.ma_so or ''
                ho_ten = r.ho_ten or ''
                ngay_sinh = form_data.get('Ngaysinh', '')
                chieu_cao = form_data.get('Chieucao', '')
                can_nang  = form_data.get('Cannang', '')
                hoc_van   = form_data.get('Hocvan', '')
                noi_o     = form_data.get('Noio', '')
                hoc_van_vi = ZH_TO_VI.get(hoc_van.strip(), hoc_van) if hoc_van else ''
                noi_o_vi   = ZH_TO_VI.get(noi_o.strip(), noi_o) if noi_o else ''
                nguoi_pt   = form_data.get('f48', '')
                
                skills_del = []
                for k, v in EXCEL_SKILL_MAPPING.items():
                    if form_data.get(k):
                        skills_del.append(v)
                tay_nghe_del = ", ".join(skills_del)
                
                kn_del = []
                for i in range(1, 4):
                    qg = form_data.get(f'QG{i}', '')
                    nam = form_data.get(f'N{i}', '')
                    cv  = form_data.get(f'ndcv{i}', '')
                    if qg or cv:
                        parts = []
                        if qg: parts.append(qg)
                        if nam: parts.append(f"({nam})")
                        if cv: parts.append(f": {cv}")
                        kn_del.append(" ".join(parts))
                kinh_nghiem_del = "\n".join(kn_del)
                
                is_sel = getattr(r, 'is_selected', False)
                sel_job = getattr(r, 'selected_job', '') or ''
                trang_thai_del = '✅ Trúng tuyển' if is_sel else '❌ Đã xóa'
                
                ws_del.append([ma_so, ho_ten, ngay_sinh, trang_thai_del, sel_job,
                               chieu_cao, can_nang, hoc_van_vi, noi_o_vi,
                               tay_nghe_del, kinh_nghiem_del, nguoi_pt])
            except Exception as e:
                print("Error parsing deleted record:", e)
        
        # Style body rows
        del_body_font = Font(name="Segoe UI", size=10)
        for row_idx, row in enumerate(ws_del.iter_rows(min_row=5, max_row=ws_del.max_row, min_col=1, max_col=12), 5):
            ws_del.row_dimensions[row_idx].height = 38
            is_sel_row = (row[3].value == '✅ Trúng tuyển')
            if is_sel_row:
                row_bg = del_selected_fill
            else:
                row_bg = del_deleted_fill if (row_idx % 2 == 0) else del_zebra_fill
            
            for cell in row:
                cell.font = del_body_font
                cell.border = del_thin_border
                if cell.column in (10, 11):  # Tay nghề, Kinh nghiệm
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.fill = row_bg
        
        # Column widths cho sheet đã xóa
        del_col_widths = {'A':15, 'B':26, 'C':15, 'D':18, 'E':24, 'F':15, 'G':15, 'H':20, 'I':20, 'J':32, 'K':55, 'L':22}
        for col_let, width in del_col_widths.items():
            ws_del.column_dimensions[col_let].width = width
        
        ws_del.auto_filter.ref = f"A4:L{ws_del.max_row}" if ws_del.max_row >= 4 else "A4:L4"

        # =========================================================
        # SHEET 3: DANH SÁCH TRÚNG TUYỂN (Selected records)
        # =========================================================
        ws_sel = wb.create_sheet(title="Danh sách trúng tuyển")
        
        # Title banner
        ws_sel.merge_cells("A1:L1")
        sel_title_cell = ws_sel.cell(row=1, column=1, value="DANH SÁCH ỨNG VIÊN TRÚNG TUYỂN - FCT HUMAN RESOURCE")
        sel_title_cell.font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        sel_title_cell.fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
        sel_title_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws_sel.row_dimensions[1].height = 35
        
        # Subtitle
        ws_sel.merge_cells("A2:L2")
        sel_subtitle = ws_sel.cell(row=2, column=1,
            value=f"Thời gian xuất báo cáo: {export_time_str}   |   Tổng số trúng tuyển: {len(selected_records)} hồ sơ")
        sel_subtitle.font = Font(name="Segoe UI", size=10, italic=True, color="065F46")
        sel_subtitle.fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        sel_subtitle.alignment = Alignment(horizontal="center", vertical="center")
        ws_sel.row_dimensions[2].height = 22
        
        # Spacer row 3
        ws_sel.append([""] * 12)
        ws_sel.row_dimensions[3].height = 8
        
        # Headers at row 4
        sel_headers = ['Mã số', 'Họ tên', 'Ngày sinh', 'Đơn hàng trúng tuyển', 'Trạng thái',
                       'Chiều cao (cm)', 'Cân nặng (kg)', 'Trình độ văn hóa',
                       'Nơi ở', 'Tay nghề', 'Kinh nghiệm công việc', 'Người phụ trách']
        ws_sel.append(sel_headers)
        
        # Style header row
        sel_header_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
        sel_header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=11)
        sel_thin_border = Border(
            left=Side(style='thin', color="A7F3D0"),
            right=Side(style='thin', color="A7F3D0"),
            top=Side(style='thin', color="A7F3D0"),
            bottom=Side(style='thin', color="A7F3D0")
        )
        ws_sel.row_dimensions[4].height = 30
        ws_sel.freeze_panes = 'A5'
        
        for cell in ws_sel[4]:
            cell.fill = sel_header_fill
            cell.font = sel_header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = sel_thin_border
        
        # Row fills
        sel_row_fill_1 = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        sel_row_fill_2 = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
        
        for idx, r in enumerate(selected_records):
            try:
                form_data = json.loads(r.data_json) if r.data_json else {}
                ma_so = r.ma_so or ''
                ho_ten = r.ho_ten or ''
                ngay_sinh = form_data.get('Ngaysinh', '')
                chieu_cao = form_data.get('Chieucao', '')
                can_nang  = form_data.get('Cannang', '')
                hoc_van   = form_data.get('Hocvan', '')
                noi_o     = form_data.get('Noio', '')
                hoc_van_vi = ZH_TO_VI.get(hoc_van.strip(), hoc_van) if hoc_van else ''
                noi_o_vi   = ZH_TO_VI.get(noi_o.strip(), noi_o) if noi_o else ''
                nguoi_pt   = form_data.get('f48', '')
                
                skills_sel = []
                for k, v in EXCEL_SKILL_MAPPING.items():
                    if form_data.get(k):
                        skills_sel.append(v)
                tay_nghe_sel = ", ".join(skills_sel)
                
                kn_sel = []
                for i in range(1, 4):
                    qg = form_data.get(f'QG{i}', '')
                    nam = form_data.get(f'N{i}', '')
                    cv  = form_data.get(f'ndcv{i}', '')
                    if qg or cv:
                        parts = []
                        if qg: parts.append(qg)
                        if nam: parts.append(f"({nam})")
                        if cv: parts.append(f": {cv}")
                        kn_sel.append(" ".join(parts))
                kinh_nghiem_sel = "\n".join(kn_sel)
                
                sel_job = getattr(r, 'selected_job', '') or ''
                p_cls = classify_placement_record(r)
                
                if p_cls == 'DELETED':
                    trang_thai = '🗑️ Đã xóa khỏi hệ thống'
                elif p_cls == 'CANCELLED':
                    trang_thai = '❌ Đã hủy hồ sơ'
                elif p_cls == 'DEPARTED':
                    trang_thai = '✈️ Đã xuất cảnh'
                else:
                    status_map = {
                        'GOM_HO_SO': '📁 Gom hồ sơ',
                        'TRINH_CUC': '🏛️ Trình cục',
                        'LAM_VISA': '🎫 Làm Visa',
                        'NHAN_VISA': '✅ Có Visa',
                        'XUAT_CANH': '✈️ Đã xuất cảnh',
                    }
                    trang_thai = status_map.get(r.placement_status or '', '📁 Gom hồ sơ')
                
                ws_sel.append([ma_so, ho_ten, ngay_sinh, sel_job, trang_thai,
                               chieu_cao, can_nang, hoc_van_vi, noi_o_vi,
                               tay_nghe_sel, kinh_nghiem_sel, nguoi_pt])
            except Exception as e:
                print("Error parsing selected record:", e)
        
        # Style body rows
        sel_body_font = Font(name="Segoe UI", size=10)
        for row_idx, row in enumerate(ws_sel.iter_rows(min_row=5, max_row=ws_sel.max_row, min_col=1, max_col=12), 5):
            ws_sel.row_dimensions[row_idx].height = 38
            row_bg = sel_row_fill_1 if (row_idx % 2 == 0) else sel_row_fill_2
            
            for cell in row:
                cell.font = sel_body_font
                cell.border = sel_thin_border
                if cell.column in (10, 11):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.fill = row_bg
        
        # Column widths
        sel_col_widths = {'A':15, 'B':26, 'C':15, 'D':24, 'E':22, 'F':15, 'G':15, 'H':20, 'I':20, 'J':32, 'K':55, 'L':22}
        for col_let, width in sel_col_widths.items():
            ws_sel.column_dimensions[col_let].width = width
        
        ws_sel.auto_filter.ref = f"A4:L{ws_sel.max_row}" if ws_sel.max_row >= 4 else "A4:L4"

        # =========================================================
        # SHEET: THEO DÕI TIẾN ĐỘ (Chỉ gồm ứng viên ĐANG TIẾN ĐỘ)
        # =========================================================
        factories_dict = {f.id: f.name for f in Factory.query.all()}
        docs_dict = {d.id: d.code for d in OrderDoc.query.all()}

        ws_progress = wb.create_sheet(title="Theo Dõi Tiến Độ")
        ws_progress.sheet_view.showGridLines = True
        
        ws_progress.merge_cells("A1:Q1")
        title_p = ws_progress.cell(row=1, column=1, value="BẢNG THEO DÕI TIẾN ĐỘ XUẤT CẢNH - FCT HUMAN RESOURCE")
        title_p.font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        title_p.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        title_p.alignment = Alignment(horizontal="center", vertical="center")
        ws_progress.row_dimensions[1].height = 35

        # Subtitle
        ws_progress.merge_cells("A2:Q2")
        active_placements = [r for r in selected_records if classify_placement_record(r) == 'ACTIVE']
        sub_p = ws_progress.cell(row=2, column=1, value=f"Thời gian xuất báo cáo: {export_time_str}   |   Đang xử lý tiến độ: {len(active_placements)} ứng viên")
        sub_p.font = Font(name="Segoe UI", size=10, italic=True, color="1E3A8A")
        sub_p.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        sub_p.alignment = Alignment(horizontal="center", vertical="center")
        ws_progress.row_dimensions[2].height = 22

        p_headers = [
            'Mã số', 'Họ tên', 'Nhà máy / CSD', 'Thẩm định', 'Tờ Visa',
            'Hạn hộ chiếu', 'Hạn CCCD', 'Hạn sức khỏe', 'Hạn tư pháp số 2',
            'Tiến độ hiện tại', 'Ngày trình cục', 'Ngày dự kiến có kết quả',
            'Ngày nộp Visa', 'Ngày có Visa', 'Ngày XC dự kiến', 'Ngày XC thực tế',
            'Ghi chú hồ sơ'
        ]
        ws_progress.append(p_headers)
        ws_progress.row_dimensions[4].height = 28
        ws_progress.freeze_panes = 'A5'

        p_header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        p_header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=10)
        p_thin_border = Border(
            left=Side(style='thin', color="93C5FD"),
            right=Side(style='thin', color="93C5FD"),
            top=Side(style='thin', color="93C5FD"),
            bottom=Side(style='thin', color="93C5FD")
        )

        for cell in ws_progress[4]:
            cell.fill = p_header_fill
            cell.font = p_header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = p_thin_border

        status_translation = {
            'GOM_HO_SO': '📁 Gom hồ sơ',
            'TRINH_CUC': '🏛️ Trình cục',
            'LAM_VISA': '🎫 Làm Visa',
            'NHAN_VISA': '✅ Có Visa',
            'XUAT_CANH': '✈️ Đã xuất cảnh'
        }

        for idx, r in enumerate(active_placements):
            fac_name = factories_dict.get(r.factory_id, '') or r.selected_job or ''
            app_code = docs_dict.get(r.appraisal_id, '') or ''
            visa_code = docs_dict.get(r.visa_id, '') or ''
            p_status = status_translation.get(r.placement_status, '📁 Gom hồ sơ')
            
            ws_progress.append([
                r.ma_so or '', r.ho_ten or '', fac_name, app_code, visa_code,
                r.passport_expiry or '', r.id_card_expiry or '', r.health_check_expiry or '', r.judicial_record_2_expiry or '',
                p_status, r.date_trinh_cuc or '', r.date_trinh_cuc_expected or '',
                r.date_lam_visa or '', r.date_nhan_visa or '', r.date_xuat_canh or '', r.date_xuat_canh_actual or '',
                r.placement_note or ''
            ])

        p_row_fill_1 = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        p_row_fill_2 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        p_body_font = Font(name="Segoe UI", size=9.5)

        for row_idx in range(5, ws_progress.max_row + 1):
            ws_progress.row_dimensions[row_idx].height = 24
            row_bg = p_row_fill_1 if (row_idx % 2 == 0) else p_row_fill_2
            for cell in ws_progress[row_idx]:
                cell.font = p_body_font
                cell.border = p_thin_border
                cell.fill = row_bg
                if cell.column in (1, 2, 3, 17):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        p_col_widths = {
            'A':12, 'B':22, 'C':22, 'D':15, 'E':15,
            'F':14, 'G':14, 'H':14, 'I':14,
            'J':18, 'K':13, 'L':13, 'M':13, 'N':13, 'O':13, 'P':13, 'Q':35
        }
        for col_let, width in p_col_widths.items():
            ws_progress.column_dimensions[col_let].width = width

        # =========================================================
        # SHEET: ĐÃ XUẤT CẢNH (Chỉ gồm ứng viên ĐÃ XUẤT CẢNH)
        # =========================================================
        ws_departed = wb.create_sheet(title="Đã Xuất Cảnh")
        ws_departed.sheet_view.showGridLines = True
        
        ws_departed.merge_cells("A1:H1")
        title_d = ws_departed.cell(row=1, column=1, value="DANH SÁCH ỨNG VIÊN ĐÃ XUẤT CẢNH - FCT HUMAN RESOURCE")
        title_d.font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        title_d.fill = PatternFill(start_color="047857", end_color="047857", fill_type="solid")
        title_d.alignment = Alignment(horizontal="center", vertical="center")
        ws_departed.row_dimensions[1].height = 35

        # Subtitle
        ws_departed.merge_cells("A2:H2")
        departed_records = [r for r in selected_records if classify_placement_record(r) == 'DEPARTED']
        sub_d = ws_departed.cell(row=2, column=1, value=f"Thời gian xuất báo cáo: {export_time_str}   |   Tổng số đã xuất cảnh: {len(departed_records)} ứng viên")
        sub_d.font = Font(name="Segoe UI", size=10, italic=True, color="047857")
        sub_d.fill = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
        sub_d.alignment = Alignment(horizontal="center", vertical="center")
        ws_departed.row_dimensions[2].height = 22

        d_headers = ['Mã số', 'Họ tên', 'Nhà máy / CSD', 'Thẩm định', 'Tờ Visa', 'Ngày XC thực tế', 'NPT', 'Ghi chú hồ sơ']
        ws_departed.append(d_headers)
        ws_departed.row_dimensions[4].height = 28
        ws_departed.freeze_panes = 'A5'

        d_header_fill = PatternFill(start_color="047857", end_color="047857", fill_type="solid")
        d_header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=10)
        d_thin_border = Border(
            left=Side(style='thin', color="A7F3D0"),
            right=Side(style='thin', color="A7F3D0"),
            top=Side(style='thin', color="A7F3D0"),
            bottom=Side(style='thin', color="A7F3D0")
        )

        for cell in ws_departed[4]:
            cell.fill = d_header_fill
            cell.font = d_header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = d_thin_border

        for r in departed_records:
            fac_name = factories_dict.get(r.factory_id, '') or r.selected_job or ''
            app_code = docs_dict.get(r.appraisal_id, '') or ''
            visa_code = docs_dict.get(r.visa_id, '') or ''
            ws_departed.append([
                r.ma_so or '', r.ho_ten or '', fac_name, app_code, visa_code,
                r.date_xuat_canh_actual or '', r.nguoi_phu_trach or '', r.placement_note or ''
            ])

        d_row_fill_1 = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
        d_row_fill_2 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        
        for row_idx in range(5, ws_departed.max_row + 1):
            ws_departed.row_dimensions[row_idx].height = 24
            row_bg = d_row_fill_1 if (row_idx % 2 == 0) else d_row_fill_2
            for cell in ws_departed[row_idx]:
                cell.font = p_body_font
                cell.border = d_thin_border
                cell.fill = row_bg
                if cell.column in (1, 2, 3, 8):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        d_col_widths = {'A':12, 'B':22, 'C':24, 'D':16, 'E':16, 'F':18, 'G':18, 'H':35}
        for col_let, width in d_col_widths.items():
            ws_departed.column_dimensions[col_let].width = width

        # =========================================================
        # SHEET: DANH SÁCH HỦY (Chỉ gồm ứng viên ĐÃ HỦY HỒ SƠ)
        # =========================================================
        ws_cancelled = wb.create_sheet(title="Danh Sách Hủy")
        ws_cancelled.sheet_view.showGridLines = True
        
        ws_cancelled.merge_cells("A1:G1")
        title_c = ws_cancelled.cell(row=1, column=1, value="DANH SÁCH ỨNG VIÊN HỦY HỒ SƠ / RÚT ĐƠN")
        title_c.font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        title_c.fill = PatternFill(start_color="B91C1C", end_color="B91C1C", fill_type="solid")
        title_c.alignment = Alignment(horizontal="center", vertical="center")
        ws_cancelled.row_dimensions[1].height = 35

        # Subtitle
        ws_cancelled.merge_cells("A2:G2")
        cancelled_records = [r for r in selected_records if classify_placement_record(r) == 'CANCELLED']
        sub_c = ws_cancelled.cell(row=2, column=1, value=f"Thời gian xuất báo cáo: {export_time_str}   |   Tổng số đã hủy/rút đơn: {len(cancelled_records)} ứng viên")
        sub_c.font = Font(name="Segoe UI", size=10, italic=True, color="B91C1C")
        sub_c.fill = PatternFill(start_color="FCE8E6", end_color="FCE8E6", fill_type="solid")
        sub_c.alignment = Alignment(horizontal="center", vertical="center")
        ws_cancelled.row_dimensions[2].height = 22

        c_headers = ['Mã số', 'Họ tên', 'Nhà máy / CSD', 'Ngày hủy', 'Lý do hủy hồ sơ', 'NPT', 'Ghi chú hồ sơ']
        ws_cancelled.append(c_headers)
        ws_cancelled.row_dimensions[4].height = 28
        ws_cancelled.freeze_panes = 'A5'

        c_header_fill = PatternFill(start_color="B91C1C", end_color="B91C1C", fill_type="solid")
        c_header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=10)
        c_thin_border = Border(
            left=Side(style='thin', color="FCA5A5"),
            right=Side(style='thin', color="FCA5A5"),
            top=Side(style='thin', color="FCA5A5"),
            bottom=Side(style='thin', color="FCA5A5")
        )

        for cell in ws_cancelled[4]:
            cell.fill = c_header_fill
            cell.font = c_header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = c_thin_border

        for r in cancelled_records:
            fac_name = factories_dict.get(r.factory_id, '') or r.selected_job or ''
            ws_cancelled.append([
                r.ma_so or '', r.ho_ten or '', fac_name, r.cancel_date or '', r.cancel_reason or '',
                r.nguoi_phu_trach or '', r.placement_note or ''
            ])

        c_row_fill_1 = PatternFill(start_color="FDF2F2", end_color="FDF2F2", fill_type="solid")
        c_row_fill_2 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        
        for row_idx in range(5, ws_cancelled.max_row + 1):
            ws_cancelled.row_dimensions[row_idx].height = 24
            row_bg = c_row_fill_1 if (row_idx % 2 == 0) else c_row_fill_2
            for cell in ws_cancelled[row_idx]:
                cell.font = p_body_font
                cell.border = c_thin_border
                cell.fill = row_bg
                if cell.column in (1, 2, 3, 5, 7):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        c_col_widths = {'A':12, 'B':22, 'C':24, 'D':15, 'E':28, 'F':18, 'G':35}
        for col_let, width in c_col_widths.items():
            ws_cancelled.column_dimensions[col_let].width = width

        # =========================================================
        # SHEET 4: THỐNG KÊ
        # =========================================================
        ws_stat = wb.create_sheet(title="Thống Kê")

        
        # 1. Ẩn Gridlines - Tạo hiệu ứng phẳng như một trang Web Canvas cao cấp
        ws_stat.sheet_view.showGridLines = False
        
        # Font chữ mặc định hệ thống cao cấp Segoe UI
        font_family = "Segoe UI"
        
        # 2. Executive Title Banner (Cột D đến N)
        ws_stat.merge_cells("D1:N1")
        title_cell = ws_stat.cell(row=1, column=4, value="BÁO CÁO PHÂN TÍCH & THỐNG KÊ HỒ SƠ ỨNG VIÊN")
        title_cell.font = Font(name=font_family, size=14, bold=True, color="1E3A8A")
        title_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws_stat.row_dimensions[1].height = 25
        
        ws_stat.merge_cells("D2:N2")
        subtitle_cell = ws_stat.cell(row=2, column=4, value="Hệ thống Quản lý Nhân sự FCT Human Resource  |  Báo cáo trực quan tự động")
        subtitle_cell.font = Font(name=font_family, size=9.5, italic=True, color="64748B") # Slate-500
        subtitle_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws_stat.row_dimensions[2].height = 18
        
        # Dải ngăn cách thanh lịch (Row 3, tô nền màu Navy rất mỏng)
        ws_stat.merge_cells("D3:N3")
        separator_cell = ws_stat.cell(row=3, column=4)
        separator_cell.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        ws_stat.row_dimensions[3].height = 2
        
        # 3. KPI Cards dạng Widget Web Cao cấp (Hàng 5 đến 7)
        kpi_card_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        
        border_left_thick = Border(left=Side(style='medium', color="1E3A8A"),
                                   right=Side(style='thin', color="E2E8F0"),
                                   top=Side(style='thin', color="E2E8F0"),
                                   bottom=Side(style='thin', color="E2E8F0"))
        
        border_right_only = Border(left=Side(style=None),
                                   right=Side(style='thin', color="E2E8F0"),
                                   top=Side(style='thin', color="E2E8F0"),
                                   bottom=Side(style='thin', color="E2E8F0"))
                                   
        def style_kpi_card_row(row_start, col_start, label, value):
            ws_stat.merge_cells(start_row=row_start, start_column=col_start, end_row=row_start+2, end_column=col_start+1)
            main_cell = ws_stat.cell(row=row_start, column=col_start, value=f"{label}\n\n{value}")
            main_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            
            for r in range(row_start, row_start+3):
                for c in range(col_start, col_start + 2):
                    cell = ws_stat.cell(row=r, column=c)
                    cell.fill = kpi_card_fill
                    if c == col_start:
                        cell.border = border_left_thick
                    else:
                        cell.border = border_right_only
            
            main_cell.font = Font(name=font_family, bold=True, size=10, color="1E3A8A")
            
        style_kpi_card_row(5, 4, "TỔNG ỨNG VIÊN", f"{len(records)}")
        style_kpi_card_row(5, 6, "NAM (MD)", f"{type_count['Nam (MD)']}")
        style_kpi_card_row(5, 8, "NỮ (FD)", f"{type_count['Nữ (FD)']}")
        style_kpi_card_row(5, 10, "ĐIỀU DƯỠNG (KD)", f"{type_count['Điều dưỡng (KD)']}")
        style_kpi_card_row(5, 12, "MÃ KHÁC", f"{type_count['Khác']}")
        
        ws_stat.row_dimensions[5].height = 15
        ws_stat.row_dimensions[6].height = 15
        ws_stat.row_dimensions[7].height = 15
        
        # Đếm theo loại mã số cho trúng tuyển
        sel_md = sum(1 for r in selected_records if (r.ma_so or '').strip().upper().startswith('MD'))
        sel_fd = sum(1 for r in selected_records if (r.ma_so or '').strip().upper().startswith('FD'))
        sel_kd = sum(1 for r in selected_records if (r.ma_so or '').strip().upper().startswith('KD'))
        sel_other = len(selected_records) - sel_md - sel_fd - sel_kd
        
        style_kpi_card_row(9, 4, "TỔNG TRÚNG TUYỂN", f"{len(selected_records)}")
        style_kpi_card_row(9, 6, "NAM TRÚNG TUYỂN", f"{sel_md}")
        style_kpi_card_row(9, 8, "NỮ TRÚNG TUYỂN", f"{sel_fd}")
        style_kpi_card_row(9, 10, "ĐIỀU DƯỠNG", f"{sel_kd}")
        style_kpi_card_row(9, 12, "KHÁC", f"{sel_other}")

        ws_stat.row_dimensions[9].height = 15
        ws_stat.row_dimensions[10].height = 15
        ws_stat.row_dimensions[11].height = 15
        
        # Thống kê tiến độ xuất cảnh & hủy hồ sơ (Chuẩn xác, loại trừ lẫn nhau 100%)
        style_kpi_card_row(13, 4, "ĐÃ XUẤT CẢNH", f"{len(departed_records)}")
        style_kpi_card_row(13, 6, "ĐANG TIẾN ĐỘ", f"{len(active_placements)}")
        style_kpi_card_row(13, 8, "ĐÃ HỦY HỒ SƠ", f"{len(cancelled_records)}")
        
        ws_stat.row_dimensions[13].height = 15
        ws_stat.row_dimensions[14].height = 15
        ws_stat.row_dimensions[15].height = 15
        
        # 4. Dynamic Data Tables in Columns A & B (Báo cáo kiểm toán)
        header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid") # Slate-900 sang trọng
        header_font = Font(name=font_family, color="FFFFFF", bold=True, size=10)
        
        body_font = Font(name=font_family, size=10)
        body_bold_font = Font(name=font_family, bold=True, size=10)
        
        thin_border = Border(left=Side(style='thin', color="E2E8F0"), 
                             right=Side(style='thin', color="E2E8F0"), 
                             top=Side(style='thin', color="E2E8F0"), 
                             bottom=Side(style='thin', color="E2E8F0"))
                             
        double_bottom_border = Border(left=Side(style='thin', color="E2E8F0"),
                                      right=Side(style='thin', color="E2E8F0"),
                                      top=Side(style='thin', color="E2E8F0"),
                                      bottom=Side(style='double', color="000000")) # Đường gạch chân kép kiểm toán
                                      
        section_font = Font(name=font_family, bold=True, size=11, color="1E3A8A")
        
        header_rows = {}
        section_rows = {}
        total_rows = {}
        
        # Subsection I: Tay nghề
        row_skill = 13
        section_rows[row_skill - 1] = "I. THỐNG KÊ TAY NGHỀ & KỸ NĂNG"
        header_rows[row_skill] = ("Tay nghề", "Số lượng")
        
        for idx, (skill, count) in enumerate(skills_count.items(), 1):
            ws_stat.cell(row=row_skill + idx, column=1, value=skill)
            ws_stat.cell(row=row_skill + idx, column=2, value=count)
            
        row_skill_total = row_skill + len(skills_count) + 1
        total_rows[row_skill_total] = f"=SUM(B{row_skill+1}:B{row_skill_total-1})"
        
        # Subsection II: Nhóm ngành nghề
        row_job = row_skill_total + 3
        section_rows[row_job - 1] = "II. PHÂN BỔ NHÓM NGÀNH NGHỀ"
        header_rows[row_job] = ("Nhóm ngành nghề", "Số lượng")
        
        for idx, (job, count) in enumerate(job_type_count.items(), 1):
            ws_stat.cell(row=row_job + idx, column=1, value=job)
            ws_stat.cell(row=row_job + idx, column=2, value=count)
            
        row_job_total = row_job + len(job_type_count) + 1
        total_rows[row_job_total] = f"=SUM(B{row_job+1}:B{row_job_total-1})"
        
        # Subsection III: Trình độ văn hóa
        row_edu = row_job_total + 3
        section_rows[row_edu - 1] = "III. PHÂN BỔ TRÌNH ĐỘ VĂN HÓA"
        header_rows[row_edu] = ("Trình độ văn hóa", "Số lượng")
        
        for idx, (edu, count) in enumerate(edu_count.items(), 1):
            ws_stat.cell(row=row_edu + idx, column=1, value=edu)
            ws_stat.cell(row=row_edu + idx, column=2, value=count)
            
        row_edu_total = row_edu + len(edu_count) + 1
        total_rows[row_edu_total] = f"=SUM(B{row_edu+1}:B{row_edu_total-1})"
        
        # Subsection IV: Nơi ở / Quê quán
        row_loc = row_edu_total + 3
        section_rows[row_loc - 1] = "IV. PHÂN BỔ THEO NƠI Ở / QUÊ QUÁN"
        header_rows[row_loc] = ("Nơi ở / Quê quán", "Số lượng")
        
        sorted_locations = sorted(location_count.items(), key=lambda x: x[1], reverse=True)
        for idx, (loc, count) in enumerate(sorted_locations, 1):
            ws_stat.cell(row=row_loc + idx, column=1, value=loc)
            ws_stat.cell(row=row_loc + idx, column=2, value=count)
            
        row_loc_total = row_loc + len(sorted_locations) + 1
        total_rows[row_loc_total] = f"=SUM(B{row_loc+1}:B{row_loc_total-1})"
        
        # Ghi các ô Subsection, Header, Dòng Tổng Cộng và định dạng
        for r, title in section_rows.items():
            cell = ws_stat.cell(row=r, column=1, value=title)
            cell.font = section_font
            ws_stat.row_dimensions[r].height = 25
            
        for r, (h1, h2) in header_rows.items():
            cell1 = ws_stat.cell(row=r, column=1, value=h1)
            cell2 = ws_stat.cell(row=r, column=2, value=h2)
            for cell in [cell1, cell2]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
            ws_stat.row_dimensions[r].height = 22
            
        for r, formula in total_rows.items():
            cell1 = ws_stat.cell(row=r, column=1, value="Tổng cộng")
            cell2 = ws_stat.cell(row=r, column=2, value=formula)
            for cell in [cell1, cell2]:
                cell.font = body_bold_font
                cell.border = double_bottom_border
            cell2.alignment = Alignment(horizontal="center", vertical="center")
            ws_stat.row_dimensions[r].height = 20
            
        all_headers = set(header_rows.keys())
        all_sections = set(section_rows.keys())
        all_totals = set(total_rows.keys())
        
        for r_idx in range(9, ws_stat.max_row + 1):
            if r_idx in all_headers or r_idx in all_sections or r_idx in all_totals:
                continue
            
            c1 = ws_stat.cell(row=r_idx, column=1)
            c2 = ws_stat.cell(row=r_idx, column=2)
            
            if c1.value is not None:
                ws_stat.row_dimensions[r_idx].height = 20
                is_even = (r_idx % 2 == 0)
                row_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid") if is_even else None
                
                for cell in [c1, c2]:
                    cell.font = body_font
                    cell.border = thin_border
                    if row_fill:
                        cell.fill = row_fill
                        
                c1.alignment = Alignment(horizontal="left", vertical="center")
                c2.alignment = Alignment(horizontal="center", vertical="center")

        # 5. Charts in Columns D to N (Segoe UI & Borderless Web View)
        
        # Chart 1: Tay nghề (Col BarChart)
        if skills_count:
            chart1 = BarChart()
            chart1.type = "col"
            chart1.style = 10
            chart1.title = "Thống kê Tay nghề (Kỹ năng)"
            chart1.y_axis.title = 'Số lượng ứng viên'
            chart1.x_axis.title = 'Tay nghề'
            chart1.width = 17
            chart1.height = 7.5
            
            data1 = Reference(ws_stat, min_col=2, min_row=row_skill, max_row=row_skill_total-1, max_col=2)
            cats1 = Reference(ws_stat, min_col=1, min_row=row_skill+1, max_row=row_skill_total-1)
            chart1.add_data(data1, titles_from_data=True)
            chart1.set_categories(cats1)
            chart1.legend = None
            chart1.shape = 4
            
            if chart1.series:
                series = chart1.series[0]
                series.dLbls = DataLabelList()
                series.dLbls.showVal = True
                
            ws_stat.add_chart(chart1, "D18")
            
        # Chart 2: Nhóm ngành nghề (PieChart)
        if job_type_count:
            chart_job = PieChart()
            chart_job.title = "Phân bổ Nhóm ngành nghề"
            chart_job.width = 17
            chart_job.height = 7.5
            chart_job.legend.position = "b"
            
            data_job = Reference(ws_stat, min_col=2, min_row=row_job, max_row=row_job_total-1)
            labels_job = Reference(ws_stat, min_col=1, min_row=row_job+1, max_row=row_job_total-1)
            chart_job.add_data(data_job, titles_from_data=True)
            chart_job.set_categories(labels_job)
            
            chart_job.dataLabels = DataLabelList()
            chart_job.dataLabels.showVal = True
            
            ws_stat.add_chart(chart_job, "J18")
            
        # Chart 3: Trình độ văn hóa (PieChart)
        if edu_count:
            pie = PieChart()
            pie.title = "Phân bổ Trình độ văn hóa"
            pie.width = 17
            pie.height = 7.5
            pie.legend.position = "b"
            
            data_edu = Reference(ws_stat, min_col=2, min_row=row_edu, max_row=row_edu_total-1)
            labels_edu = Reference(ws_stat, min_col=1, min_row=row_edu+1, max_row=row_edu_total-1)
            pie.add_data(data_edu, titles_from_data=True)
            pie.set_categories(labels_edu)
            
            pie.dataLabels = DataLabelList()
            pie.dataLabels.showVal = True
            
            ws_stat.add_chart(pie, "D35")
            
        # Chart 4: Nơi ở / Quê quán (PieChart)
        if location_count:
            chart_loc = PieChart()
            chart_loc.title = "Phân bổ theo Nơi ở / Quê quán"
            chart_loc.width = 17
            chart_loc.height = 7.5
            chart_loc.legend.position = "b"
            
            data_loc = Reference(ws_stat, min_col=2, min_row=row_loc, max_row=row_loc_total-1)
            cats_loc = Reference(ws_stat, min_col=1, min_row=row_loc+1, max_row=row_loc_total-1)
            chart_loc.add_data(data_loc, titles_from_data=True)
            chart_loc.set_categories(cats_loc)
            
            chart_loc.dataLabels = DataLabelList()
            chart_loc.dataLabels.showVal = True
            
            ws_stat.add_chart(chart_loc, "J35")

        # Cấu hình kích thước cột cho lưới
        ws_stat.column_dimensions['A'].width = 25
        ws_stat.column_dimensions['B'].width = 12
        ws_stat.column_dimensions['C'].width = 3
        
        for col_let in ['D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N']:
            ws_stat.column_dimensions[col_let].width = 12
        
        # Đã chuyển SECTION V sang Sheet 3 (Danh sách trúng tuyển) và phần trên cùng (KPI)
            
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename_prefix = f"Nam{year_val}_" if year_val and str(year_val) != 'ALL' else ""
        return send_file(excel_buffer, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 
                         as_attachment=True, download_name=f'FCT_UngVien_{filename_prefix}{timestamp}.xlsx')
    except Exception as e:
        print(traceback.format_exc())
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/history/export-progress', methods=['POST'])
@auth_required
def api_export_progress():
    """Xuất file Excel Tiến Độ gọn (2 sheet: Theo Dõi Tiến Độ + Đã Xuất Cảnh) hỗ trợ đa ngôn ngữ và lọc theo môi giới"""
    try:
        from datetime import datetime
        export_time_str = datetime.now().strftime("%d/%m/%Y %H:%M")
        today_str = datetime.now().strftime("%Y%m%d")

        # Đọc tham số lang và broker_id
        data = request.get_json() or {}
        lang = data.get('lang', 'vi')
        broker_id = data.get('broker_id', 'ALL')

        # Lấy danh sách nhà máy tương ứng với môi giới được chọn (nếu có lọc)
        allowed_factory_ids = None
        broker_zh_prefix = ""
        if broker_id and broker_id != 'ALL':
            brk = db.session.get(Broker, broker_id)
            if brk:
                broker_zh_prefix = f"{(brk.name_zh or brk.name).strip()} - "
            # Lấy tất cả các nhà máy của môi giới này
            allowed_factory_ids = {f.id for f in Factory.query.filter_by(broker_id=broker_id).all()}

        # Lấy toàn bộ ứng viên trúng tuyển (bỏ qua hồ sơ đã bị xóa mềm)
        raw_selected = FormHistory.query.filter(FormHistory.is_selected == True, FormHistory.is_deleted == False).all()
        selected_records = deduplicate_placement_records(raw_selected)
        
        factories_dict = {f.id: f.name for f in Factory.query.all()}
        docs_dict = {d.id: d.code for d in OrderDoc.query.all()}

        # Lọc theo môi giới / nhà máy nếu có
        if allowed_factory_ids is not None:
            selected_records = [r for r in selected_records if r.factory_id in allowed_factory_ids]

        # Phân loại ứng viên chặt chẽ (Loại trừ lẫn nhau 100%)
        active_placements = [r for r in selected_records if classify_placement_record(r) == 'ACTIVE']
        archived_placements = [r for r in selected_records if classify_placement_record(r) == 'DEPARTED']

        wb = openpyxl.Workbook()
        # Xóa sheet mặc định
        wb.remove(wb.active)

        # ─── Font & Style ────────────────────────────────────────────
        def make_border(color):
            s = Side(style='thin', color=color)
            return Border(left=s, right=s, top=s, bottom=s)

        body_font = Font(name="Segoe UI", size=9.5)
        p_thin_border = make_border("93C5FD")

        # =========================================================
        # SHEET 1: THEO DÕI TIẾN ĐỘ
        # =========================================================
        sheet1_title = "出境進度追蹤" if lang == 'zh-TW' else "Theo Dõi Tiến Độ"
        ws_progress = wb.create_sheet(title=sheet1_title)
        ws_progress.sheet_view.showGridLines = True

        ws_progress.merge_cells("A1:Q1")
        if lang == 'zh-TW':
            title_p_val = f"{broker_zh_prefix}出境進度追蹤表 — FCT HUMAN RESOURCE"
        else:
            title_p_val = "BẢNG THEO DÕI TIẾN ĐỘ XUẤT CẢNH — FCT HUMAN RESOURCE"
            
        title_p = ws_progress.cell(row=1, column=1, value=title_p_val)
        title_p.font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        title_p.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        title_p.alignment = Alignment(horizontal="center", vertical="center")
        ws_progress.row_dimensions[1].height = 35

        ws_progress.merge_cells("A2:Q2")
        if lang == 'zh-TW':
            sub_p_val = f"匯出時間: {export_time_str}   |   處理中進度: {len(active_placements)} 人   |   已出境: {len(archived_placements)} 人"
        else:
            sub_p_val = f"Thời gian xuất báo cáo: {export_time_str}   |   Đang xử lý tiến độ: {len(active_placements)} ứng viên   |   Đã xuất cảnh: {len(archived_placements)} ứng viên"
            
        sub_p = ws_progress.cell(row=2, column=1, value=sub_p_val)
        sub_p.font = Font(name="Segoe UI", size=10, italic=True, color="1E3A8A")
        sub_p.fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        sub_p.alignment = Alignment(horizontal="center", vertical="center")
        ws_progress.row_dimensions[2].height = 22

        if lang == 'zh-TW':
            p_headers = [
                '工號', '姓名', '雇主 / 工廠', '核准函', '簽證文號',
                '護照效期', '身分證效期', '體檢效期', '良民證效期',
                '目前進度', '送件日期', '預計核准日期',
                '送簽日期', '取簽日期', '預計出境日期', '實際出境日期',
                '備註'
            ]
        else:
            p_headers = [
                'Mã số', 'Họ tên', 'Nhà máy / CSD', 'Thẩm định', 'Tờ Visa',
                'Hạn hộ chiếu', 'Hạn CCCD', 'Hạn sức khỏe', 'Hạn tư pháp số 2',
                'Tiến độ hiện tại', 'Ngày trình cục', 'Ngày dự kiến có kết quả',
                'Ngày nộp Visa', 'Ngày có Visa', 'Ngày XC dự kiến', 'Ngày XC thực tế',
                'Ghi chú hồ sơ'
            ]
            
        ws_progress.append(p_headers)
        ws_progress.row_dimensions[4].height = 28
        ws_progress.freeze_panes = 'A5'

        p_header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        p_header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=10)
        for cell in ws_progress[4]:
            cell.fill = p_header_fill
            cell.font = p_header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = p_thin_border

        if lang == 'zh-TW':
            status_translation = {
                'GOM_HO_SO': '📁 收集檔案',
                'TRINH_CUC': '🏛️ 呈報核准函',
                'LAM_VISA': '🎫 辦理簽證',
                'NHAN_VISA': '✅ 取得簽證',
                'XUAT_CANH': '✈️ 預計出境'
            }
        else:
            status_translation = {
                'GOM_HO_SO': '📁 Gom hồ sơ',
                'TRINH_CUC': '🏛️ Trình cục',
                'LAM_VISA': '🎫 Làm Visa',
                'NHAN_VISA': '✅ Có Visa',
                'XUAT_CANH': '✈️ Dự kiến xuất cảnh'
            }

        for r in active_placements:
            fac_name = factories_dict.get(r.factory_id, '') or r.selected_job or ''
            app_code = docs_dict.get(r.appraisal_id, '') or ''
            visa_code = docs_dict.get(r.visa_id, '') or ''
            p_status = status_translation.get(r.placement_status, status_translation['GOM_HO_SO'])
            
            # Xử lý ghép tên tiếng Trung nếu có
            import json
            jd = json.loads(r.data_json) if r.data_json else {}
            zh_name = jd.get('TentiengTrung', '').strip()
            if lang == 'zh-TW' and zh_name:
                full_name = f"{zh_name} ({r.ho_ten})"
            else:
                full_name = r.ho_ten

            ws_progress.append([
                r.ma_so or '', full_name or '', fac_name, app_code, visa_code,
                r.passport_expiry or '', r.id_card_expiry or '', r.health_check_expiry or '', r.judicial_record_2_expiry or '',
                p_status, r.date_trinh_cuc or '', r.date_trinh_cuc_expected or '',
                r.date_lam_visa or '', r.date_nhan_visa or '', r.date_xuat_canh or '', r.date_xuat_canh_actual or '',
                r.placement_note or ''
            ])

        p_row_fill_1 = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        p_row_fill_2 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        for row_idx in range(5, ws_progress.max_row + 1):
            ws_progress.row_dimensions[row_idx].height = 24
            row_bg = p_row_fill_1 if (row_idx % 2 == 0) else p_row_fill_2
            for cell in ws_progress[row_idx]:
                cell.font = body_font
                cell.border = p_thin_border
                cell.fill = row_bg
                if cell.column in (1, 2, 3, 17):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        p_col_widths = {
            'A':12, 'B':22, 'C':22, 'D':15, 'E':15,
            'F':14, 'G':14, 'H':14, 'I':14,
            'J':20, 'K':13, 'L':13, 'M':13, 'N':13, 'O':13, 'P':13, 'Q':35
        }
        for col_let, width in p_col_widths.items():
            ws_progress.column_dimensions[col_let].width = width

        if ws_progress.max_row >= 4:
            ws_progress.auto_filter.ref = f"A4:Q{ws_progress.max_row}"

        # =========================================================
        # SHEET 2: ĐÃ XUẤT CẢNH (is_archived = True)
        # =========================================================
        sheet2_title = "已出境名單" if lang == 'zh-TW' else "Đã Xuất Cảnh"
        ws_dep = wb.create_sheet(title=sheet2_title)
        ws_dep.sheet_view.showGridLines = True

        ws_dep.merge_cells("A1:H1")
        if lang == 'zh-TW':
            title_d_val = f"{broker_zh_prefix}已出境名單 — FCT HUMAN RESOURCE"
        else:
            title_d_val = "DANH SÁCH ỨNG VIÊN ĐÃ XUẤT CẢNH — FCT HUMAN RESOURCE"
            
        title_d = ws_dep.cell(row=1, column=1, value=title_d_val)
        title_d.font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        title_d.fill = PatternFill(start_color="047857", end_color="047857", fill_type="solid")
        title_d.alignment = Alignment(horizontal="center", vertical="center")
        ws_dep.row_dimensions[1].height = 35

        ws_dep.merge_cells("A2:H2")
        if lang == 'zh-TW':
            sub_d_val = f"匯出時間: {export_time_str}   |   已出境總數: {len(archived_placements)} 人"
        else:
            sub_d_val = f"Thời gian xuất báo cáo: {export_time_str}   |   Tổng số đã xuất cảnh: {len(archived_placements)} ứng viên"
            
        sub_d = ws_dep.cell(row=2, column=1, value=sub_d_val)
        sub_d.font = Font(name="Segoe UI", size=10, italic=True, color="047857")
        sub_d.fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        sub_d.alignment = Alignment(horizontal="center", vertical="center")
        ws_dep.row_dimensions[2].height = 22

        if lang == 'zh-TW':
            d_headers = ['工號', '姓名', '雇主 / 工廠', '核准函', '簽證文號', '實際出境日期', '負責人', '備註']
        else:
            d_headers = ['Mã số', 'Họ tên', 'Nhà máy / CSD', 'Thẩm định', 'Tờ Visa', 'Ngày XC thực tế', 'NPT', 'Ghi chú hồ sơ']
            
        ws_dep.append(d_headers)
        ws_dep.row_dimensions[4].height = 28
        ws_dep.freeze_panes = 'A5'

        d_thin_border = make_border("A7F3D0")
        d_header_fill = PatternFill(start_color="047857", end_color="047857", fill_type="solid")
        d_header_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=10)
        for cell in ws_dep[4]:
            cell.fill = d_header_fill
            cell.font = d_header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = d_thin_border

        for r in archived_placements:
            fac_name = factories_dict.get(r.factory_id, '') or r.selected_job or ''
            app_code = docs_dict.get(r.appraisal_id, '') or ''
            visa_code = docs_dict.get(r.visa_id, '') or ''
            
            # Xử lý ghép tên tiếng Trung nếu có
            import json
            jd = json.loads(r.data_json) if r.data_json else {}
            zh_name = jd.get('TentiengTrung', '').strip()
            if lang == 'zh-TW' and zh_name:
                full_name = f"{zh_name} ({r.ho_ten})"
            else:
                full_name = r.ho_ten

            ws_dep.append([
                r.ma_so or '', full_name or '', fac_name, app_code, visa_code,
                r.date_xuat_canh_actual or '', r.nguoi_phu_trach or '', r.placement_note or ''
            ])

        d_row_fill_1 = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        d_row_fill_2 = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        for row_idx in range(5, ws_dep.max_row + 1):
            ws_dep.row_dimensions[row_idx].height = 24
            row_bg = d_row_fill_1 if (row_idx % 2 == 0) else d_row_fill_2
            for cell in ws_dep[row_idx]:
                cell.font = body_font
                cell.border = d_thin_border
                cell.fill = row_bg
                if cell.column in (1, 2, 3, 8):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        d_col_widths = {'A':12, 'B':22, 'C':24, 'D':16, 'E':16, 'F':18, 'G':20, 'H':35}
        for col_let, width in d_col_widths.items():
            ws_dep.column_dimensions[col_let].width = width
        if ws_dep.max_row >= 4:
            ws_dep.auto_filter.ref = f"A4:H{ws_dep.max_row}"

        # ─── Xuất file ────────────────────────────────────────────
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        
        if lang == 'zh-TW':
            download_name = f"出境進度追蹤表_FCT_{today_str}.xlsx"
        else:
            download_name = f"Tien_Do_Xuat_Canh_FCT_{today_str}.xlsx"
            
        return send_file(excel_buffer,
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                         as_attachment=True,
                         download_name=download_name)
    except Exception as e:
        print(traceback.format_exc())
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/api/history/bulk-print', methods=['POST'])
@auth_required
def api_bulk_print():
    try:
        data = request.get_json() or {}
        ids = data.get('ids', [])
        if not ids: return jsonify({'success': False, 'error': 'No IDs'}), 400
        records = FormHistory.query.filter(FormHistory.id.in_([int(i) for i in ids])).all()
        if not records: return jsonify({'success': False, 'error': 'No records found'}), 404
        
        # Sắp xếp đúng theo thứ tự ID được gửi lên từ Frontend
        records_dict = {r.id: r for r in records}
        sorted_records = [records_dict[int(i)] for i in ids if int(i) in records_dict]
        if not sorted_records: return jsonify({'success': False, 'error': 'No valid records'}), 404

        from flask import stream_with_context
        
        def generate_bulk_stream():
            # Bước 1: Render file hồ sơ gốc (để lấy phần <head> và các CSS, JS toàn cục)
            r0 = sorted_records[0]
            try:
                form_data = json.loads(r0.data_json)
                base_html = generate_html_resume(form_data, record=r0)
            except Exception as e:
                yield f"<h1>Lỗi tạo trang đầu tiên: {str(e)}</h1>"
                return
                
            base_html = base_html.replace('page-break-after: avoid !important;', 'page-break-after: always !important;')
            
            # Tìm vị trí chèn các file tiếp theo (ngay trước thẻ <script> cuối cùng)
            insert_idx = base_html.find('<script id="fct-raw-data"')
            if insert_idx == -1:
                insert_idx = base_html.find('<script>(function()')
            if insert_idx == -1:
                insert_idx = base_html.find('<script>(function(){')
            if insert_idx == -1:
                # Fallback: chèn trước body
                insert_idx = base_html.rfind('</body>')
                
            if insert_idx != -1:
                # Gửi ngay phần đầu của trang (từ <!DOCTYPE> đến trước script)
                yield base_html[:insert_idx]
            else:
                yield base_html
                return
                
            # Bước 2: Streaming từng file hồ sơ tiếp theo mà không lưu toàn bộ vào RAM
            for r in sorted_records[1:]:
                try:
                    form_data = json.loads(r.data_json)
                    html = generate_html_resume(form_data, record=r)
                    
                    # Cắt lấy nguyên cụm thẻ <div class="a4-page ...">
                    start_idx = html.find('<div class="a4-page')
                    if start_idx != -1:
                        end_idx = html.find('<script id="fct-raw-data"', start_idx)
                        if end_idx == -1: end_idx = html.find('<script>(function()', start_idx)
                        if end_idx == -1: end_idx = html.find('<script>(function(){', start_idx)
                        if end_idx == -1: end_idx = html.rfind('</body>')
                            
                        if end_idx != -1:
                            # Stream phần thân của resume
                            yield html[start_idx:end_idx]
                except Exception as e:
                    print(f"Error rendering record {r.id} in bulk print:", e)
                    pass
            
            # Bước 3: Đóng trang với các thẻ script còn lại của trang gốc
            yield base_html[insert_idx:]
            
        # Trả về Response theo dạng stream để tránh Over-Memory Limit và Timeout
        return Response(stream_with_context(generate_bulk_stream()), mimetype="text/html", headers={"Content-Type": "text/html; charset=utf-8"})
    except Exception as e:
        print(traceback.format_exc())
        return jsonify({'success': False, 'error': str(e)}), 500

# ─── TRÚNG TUYỂN: Toggle trạng thái và gửi sang B ───────────────────
@app.route('/api/history/<int:record_id>/toggle-selected', methods=['POST'])
@auth_required
def api_toggle_selected(record_id):
    try:
        record = db.session.get(FormHistory, record_id)
        if not record:
            return jsonify({'success': False, 'error': 'Not found'}), 404
        
        data = request.get_json() or {}
        new_donhang = str(data.get('don_hang', '')).strip()
        
        # Nếu field is_selected chưa tồn tại, set default = False
        if not hasattr(record, 'is_selected') or record.is_selected is None:
            record.is_selected = False
        
        # Toggle trạng thái
        new_state = not record.is_selected
        
        if new_state and new_donhang:
            current_jobs_str = (record.don_hang or "").strip()
            final_donhang = new_donhang
            
            if current_jobs_str:
                current_jobs = [j.strip() for j in re.split(r'[,;]+', current_jobs_str) if j.strip()]
                target_upper = unicodedata.normalize('NFC', new_donhang.upper())
                already_has = any(unicodedata.normalize('NFC', j.upper()) == target_upper for j in current_jobs)
                
                if not already_has:
                    current_jobs.append(new_donhang)
                    final_donhang = ", ".join(current_jobs)
                else:
                    final_donhang = current_jobs_str
            
            record.don_hang = final_donhang
            record.is_selected = True
            record.selected_at = datetime.utcnow()
            first_job = re.split(r'[,;]+', new_donhang)[0].strip() if new_donhang else ""
            record.selected_job = first_job
            
            if first_job:
                existing_factory = Factory.query.filter(func.lower(Factory.name) == first_job.lower()).first()
                if existing_factory:
                    record.factory_id = existing_factory.id
                else:
                    new_fac_id = str(uuid.uuid4())[:8]
                    new_factory = Factory(id=new_fac_id, name=first_job, broker_id='')
                    db.session.add(new_factory)
                    record.factory_id = new_fac_id
            
        elif not new_state and new_donhang:
            # Bỏ trúng tuyển: luôn xóa trạng thái trúng tuyển, không tự chuyển sang đơn khác
            current_jobs_str = (record.don_hang or "").strip()
            if current_jobs_str:
                current_jobs = [j.strip() for j in re.split(r'[,;]+', current_jobs_str) if j.strip()]
                target_upper = unicodedata.normalize('NFC', new_donhang.upper())
                
                new_jobs = []
                for j in current_jobs:
                    if unicodedata.normalize('NFC', j.upper()) != target_upper:
                        new_jobs.append(j)
                        
                final_donhang = ", ".join(new_jobs)
                record.don_hang = final_donhang
            
            # Luôn xóa trạng thái trúng tuyển khi bỏ trúng tuyển
            # (không tự chuyển is_selected=True cho đơn còn lại)
            record.is_selected = False
            record.selected_at = None
            record.selected_job = ""
                
        elif not new_state and not new_donhang:
            record.is_selected = False
            record.selected_at = None
            record.selected_job = ""

        try:
            if record.data_json:
                jd = json.loads(record.data_json)
                jd['Donhang'] = record.don_hang
                record.data_json = json.dumps(jd, ensure_ascii=False)
        except:
            pass

        db.session.commit()
        
        # Đã gom B vào A nên không cần gửi API đồng bộ sang B nữa. Khởi tạo trạng thái tiến độ nếu trống.
        if record.is_selected and (not record.placement_status or record.placement_status == ''):
            record.placement_status = 'GOM_HO_SO'
            db.session.commit()
        
        return jsonify({
            'success': True,
            'is_selected': record.is_selected,
            'don_hang': record.don_hang,
            'selected_job': record.selected_job or '',
            'message': 'Đã trúng tuyển' if record.is_selected else 'Đã bỏ trúng tuyển'
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

# ==========================================
# ─── API GATEWAY MIGRATED FROM PROJECT B ───
# ==========================================

@app.route('/api/brokers', methods=['GET', 'POST'])
@auth_required
def api_manage_brokers():
    if request.method == 'GET':
        brokers = Broker.query.order_by(Broker.name).all()
        return jsonify([{'id': b.id, 'name': b.name, 'name_zh': b.name_zh or ''} for b in brokers])
    
    # POST - Create or Update
    data = request.get_json() or {}
    b_id = data.get('id') or str(uuid.uuid4())[:8]
    b_name = data.get('name')
    b_name_zh = data.get('name_zh', '')
    if not b_name:
        return jsonify({'success': False, 'error': 'Tên nhà môi giới không được để trống'}), 400
        
    broker = db.session.get(Broker, b_id)
    if not broker:
        broker = Broker(id=b_id, name=b_name, name_zh=b_name_zh)
        db.session.add(broker)
    else:
        broker.name = b_name
        broker.name_zh = b_name_zh
    db.session.commit()
    return jsonify({'success': True, 'broker': {'id': broker.id, 'name': broker.name, 'name_zh': broker.name_zh}})

@app.route('/api/brokers/<b_id>', methods=['DELETE'])
@auth_required
def api_delete_broker(b_id):
    broker = db.session.get(Broker, b_id)
    if not broker:
        return jsonify({'success': False, 'error': 'Không tìm thấy nhà môi giới'}), 404
    
    # Clear linked factories broker_id
    Factory.query.filter_by(broker_id=b_id).update({Factory.broker_id: ''})
    
    db.session.delete(broker)
    db.session.commit()
    return jsonify({'success': True})


@app.route('/api/factories', methods=['GET', 'POST'])
@auth_required
def api_manage_factories():
    if request.method == 'GET':
        factories = Factory.query.order_by(Factory.name).all()
        return jsonify([{'id': f.id, 'broker_id': f.broker_id, 'name': f.name} for f in factories])
        
    # POST - Create or Update
    data = request.get_json() or {}
    f_id = data.get('id') or str(uuid.uuid4())[:8]
    f_name = data.get('name')
    b_id = data.get('broker_id', '')
    if not f_name:
        return jsonify({'success': False, 'error': 'Tên nhà máy không được để trống'}), 400
        
    factory = db.session.get(Factory, f_id)
    if not factory:
        factory = Factory(id=f_id, name=f_name, broker_id=b_id)
        db.session.add(factory)
    else:
        factory.name = f_name
        factory.broker_id = b_id
    # Liên kết tự động các ứng viên trúng tuyển có selected_job trùng tên nhà máy
    if f_name and f_name.strip():
        FormHistory.query.filter(
            FormHistory.is_selected == True,
            FormHistory.is_deleted == False,
            func.lower(FormHistory.selected_job) == f_name.strip().lower()
        ).update({FormHistory.factory_id: f_id}, synchronize_session=False)
    db.session.commit()
    return jsonify({'success': True, 'factory': {'id': factory.id, 'name': factory.name, 'broker_id': factory.broker_id}})

@app.route('/api/factories/<f_id>', methods=['DELETE'])
@auth_required
def api_delete_factory(f_id):
    factory = db.session.get(Factory, f_id)
    if not factory:
        return jsonify({'success': False, 'error': 'Không tìm thấy nhà máy'}), 404
    
    # 1. Clear candidate linkages to this factory
    linked_candidates = FormHistory.query.filter(FormHistory.factory_id == f_id).all()
    for c in linked_candidates:
        c.factory_id = ''
        c.appraisal_id = ''
        c.visa_id = ''
        c.selected_job = ''
    
    # 2. Delete all related OrderDocs (Appraisals and Visas) for this factory
    OrderDoc.query.filter(OrderDoc.factory_id == f_id).delete()
    
    # 3. Delete the factory itself
    db.session.delete(factory)
    db.session.commit()
    return jsonify({'success': True})


@app.route('/api/docs', methods=['GET', 'POST'])
@auth_required
def api_manage_docs():
    if request.method == 'GET':
        docs = OrderDoc.query.order_by(OrderDoc.code).all()
        return jsonify([{
            'id': d.id,
            'factory_id': d.factory_id,
            'type': d.type,
            'code': d.code,
            'expiry_date': d.expiry_date,
            'received_date': d.received_date,
            'capacity': d.capacity,
            'parent_appraisal_id': d.parent_appraisal_id,
            'note': d.note
        } for d in docs])
        
    # POST - Create or Update
    data = request.get_json() or {}
    d_id = data.get('id') or str(uuid.uuid4())[:8]
    factory_id = data.get('factory_id')
    d_type = data.get('type') # 'APPRAISAL' | 'VISA'
    code = data.get('code')
    if not factory_id or not d_type or not code:
        return jsonify({'success': False, 'error': 'Thiếu thông tin bắt buộc (nhà máy, loại, mã giấy tờ)'}), 400
        
    doc = db.session.get(OrderDoc, d_id)
    if not doc:
        doc = OrderDoc(
            id=d_id,
            factory_id=factory_id,
            type=d_type,
            code=code,
            expiry_date=data.get('expiry_date', ''),
            received_date=data.get('received_date', ''),
            capacity=int(data.get('capacity', 0) or 0),
            parent_appraisal_id=data.get('parent_appraisal_id', ''),
            note=data.get('note', '')
        )
        db.session.add(doc)
    else:
        doc.factory_id = factory_id
        doc.type = d_type
        doc.code = code
        doc.expiry_date = data.get('expiry_date', '')
        doc.received_date = data.get('received_date', '')
        doc.capacity = int(data.get('capacity', 0) or 0)
        doc.parent_appraisal_id = data.get('parent_appraisal_id', '')
        doc.note = data.get('note', '')
        
    db.session.commit()
    return jsonify({'success': True, 'doc': {
        'id': doc.id,
        'factory_id': doc.factory_id,
        'type': doc.type,
        'code': doc.code,
        'expiry_date': doc.expiry_date,
        'received_date': doc.received_date,
        'capacity': doc.capacity,
        'parent_appraisal_id': doc.parent_appraisal_id,
        'note': doc.note
    }})

@app.route('/api/docs/<d_id>', methods=['DELETE'])
@auth_required
def api_delete_doc(d_id):
    doc = db.session.get(OrderDoc, d_id)
    if not doc:
        return jsonify({'success': False, 'error': 'Không tìm thấy tài liệu'}), 404
    db.session.delete(doc)
    db.session.commit()
    return jsonify({'success': True})


# API Lấy danh sách tiến độ ứng viên trúng tuyển
@app.route('/api/placements', methods=['GET'])
@auth_required
def api_get_placements():
    from sqlalchemy.orm import load_only
    records = (
        FormHistory.query.filter_by(is_selected=True, is_deleted=False)
        .options(load_only(
            FormHistory.id,
            FormHistory.ma_so,
            FormHistory.ho_ten,
            FormHistory.selected_job,
            FormHistory.selected_at,
            FormHistory.passport_expiry,
            FormHistory.id_card_expiry,
            FormHistory.health_check_expiry,
            FormHistory.judicial_record_2_expiry,
            FormHistory.placement_status,
            FormHistory.factory_id,
            FormHistory.appraisal_id,
            FormHistory.visa_id,
            FormHistory.placement_note,
            FormHistory.date_trinh_cuc,
            FormHistory.date_trinh_cuc_expected,
            FormHistory.date_lam_visa,
            FormHistory.date_nhan_visa,
            FormHistory.date_xuat_canh,
            FormHistory.date_xuat_canh_actual,
            FormHistory.cancel_date,
            FormHistory.cancel_reason
        ))
        .all()
    )
    # Tải trước tên nhà máy để phản hồi nhanh
    factories = {f.id: f.name for f in Factory.query.all()}
    
    result = []
    for r in records:
        result.append({
            'record_id': r.id,
            'ma_so': r.ma_so,
            'ho_ten': r.ho_ten,
            'selected_job': r.selected_job,
            'selected_at': r.selected_at.isoformat() if r.selected_at else None,
            'passport_expiry': r.passport_expiry or '',
            'id_card_expiry': r.id_card_expiry or '',
            'health_check_expiry': r.health_check_expiry or '',
            'judicial_record_2_expiry': r.judicial_record_2_expiry or '',
            'placement_status': r.placement_status or 'GOM_HO_SO',
            'factory_id': r.factory_id or '',
            'factory_name': factories.get(r.factory_id, 'CHƯA GÁN NHÀ MÁY') if r.factory_id else 'CHƯA GÁN NHÀ MÁY',
            'appraisal_id': r.appraisal_id or '',
            'visa_id': r.visa_id or '',
            'placement_note': r.placement_note or '',
            'date_trinh_cuc': r.date_trinh_cuc or '',
            'date_trinh_cuc_expected': r.date_trinh_cuc_expected or '',
            'date_lam_visa': r.date_lam_visa or '',
            'date_nhan_visa': r.date_nhan_visa or '',
            'date_xuat_canh': r.date_xuat_canh or '',
            'date_xuat_canh_actual': r.date_xuat_canh_actual or '',
            'cancel_date': r.cancel_date or '',
            'cancel_reason': r.cancel_reason or ''
        })
    return jsonify(result)

# API Cập nhật tiến độ ứng viên trúng tuyển
@app.route('/api/placements/<int:record_id>', methods=['POST'])
@auth_required
def api_update_placement(record_id):
    record = db.session.get(FormHistory, record_id)
    if not record:
        return jsonify({'success': False, 'error': 'Không tìm thấy ứng viên'}), 404
        
    data = request.get_json() or {}
    
    # Cập nhật thời hạn giấy tờ
    if 'passport_expiry' in data: record.passport_expiry = data.get('passport_expiry', '')
    if 'id_card_expiry' in data: record.id_card_expiry = data.get('id_card_expiry', '')
    if 'health_check_expiry' in data: record.health_check_expiry = data.get('health_check_expiry', '')
    if 'judicial_record_2_expiry' in data: record.judicial_record_2_expiry = data.get('judicial_record_2_expiry', '')
    
    # Cập nhật tiến độ & gán đơn
    if 'placement_status' in data: record.placement_status = data.get('placement_status', 'GOM_HO_SO')
    if 'factory_id' in data: record.factory_id = data.get('factory_id', '')
    if 'appraisal_id' in data: record.appraisal_id = data.get('appraisal_id', '')
    if 'visa_id' in data: record.visa_id = data.get('visa_id', '')
    if 'placement_note' in data: record.placement_note = data.get('placement_note', '')
    if 'is_archived' in data: record.is_archived = data.get('is_archived', False)
    
    # Cập nhật các mốc thời gian
    if 'date_trinh_cuc' in data: record.date_trinh_cuc = data.get('date_trinh_cuc', '')
    if 'date_trinh_cuc_expected' in data: record.date_trinh_cuc_expected = data.get('date_trinh_cuc_expected', '')
    if 'date_lam_visa' in data: record.date_lam_visa = data.get('date_lam_visa', '')
    if 'date_nhan_visa' in data: record.date_nhan_visa = data.get('date_nhan_visa', '')
    if 'date_xuat_canh' in data: record.date_xuat_canh = data.get('date_xuat_canh', '')
    if 'date_xuat_canh_actual' in data: record.date_xuat_canh_actual = data.get('date_xuat_canh_actual', '')
    
    # Xử lý trạng thái Hủy hồ sơ nếu được gán
    if 'cancel_date' in data: record.cancel_date = data.get('cancel_date', '')
    if 'cancel_reason' in data: record.cancel_reason = data.get('cancel_reason', '')
    
    # Tự động gán selected_job theo tên nhà máy nếu được ghép
    if record.factory_id:
        factory = db.session.get(Factory, record.factory_id)
        if factory:
            record.selected_job = factory.name
            
    db.session.commit()
    return jsonify({'success': True})


# API Cập nhật hàng loạt tiến độ ứng viên trúng tuyển
@app.route('/api/placements/bulk-update', methods=['POST'])
@auth_required
def api_bulk_update_placements():
    data = request.get_json() or {}
    ids = data.get('ids', [])
    if not ids:
        return jsonify({'success': False, 'error': 'Chưa chọn ứng viên nào'}), 400

    try:
        int_ids = [int(i) for i in ids]
    except (TypeError, ValueError):
        return jsonify({'success': False, 'error': 'Danh sách ID không hợp lệ'}), 400

    records = FormHistory.query.filter(FormHistory.id.in_(int_ids), FormHistory.is_deleted == False).all()
    if not records:
        return jsonify({'success': False, 'error': 'Không tìm thấy ứng viên'}), 404

    new_status = data.get('placement_status')
    is_archived = data.get('is_archived')
    today_iso = datetime.utcnow().strftime('%Y-%m-%d')

    for r in records:
        if new_status:
            r.placement_status = new_status
            if new_status == 'XUAT_CANH' and not r.date_xuat_canh_actual:
                r.date_xuat_canh_actual = today_iso
            if new_status != 'CANCELLED' and (r.cancel_date or ''):
                r.cancel_date = ''
                r.cancel_reason = ''
        if is_archived is not None:
            r.is_archived = bool(is_archived)

    db.session.commit()
    return jsonify({'success': True, 'updated': len(records)})


# ==============================================================================
# PIPELINE ANALYTICS & NPT STANDARDIZATION ENDPOINTS
# ==============================================================================

STAFF_CANONICAL = {
    'vc': 'VC', 'v.c': 'VC', 'v c': 'VC',
    'at': 'AT', 'a.t': 'AT', 'a t': 'AT', 'vũ': 'AT', 'vu': 'AT',
    'tâm': 'Tâm', 'tam': 'Tâm', 'tâm c': 'Tâm',
    'kelly': 'Kelly', 'k': 'Kelly',
    'yến': 'Yến SG', 'yen': 'Yến SG',
    'hòa na': 'Hòa NA', 'hoa na': 'Hòa NA', 'hòa': 'Hòa NA',
    'chinh': 'Chinh',
    'chỉ': 'Chỉ định', 'chi': 'Chỉ định', 'chỉ định': 'Chỉ định'
}

PARTNER_CANONICAL = {
    'hai': 'Hải',
    'sam': 'Sâm',
    'hung': 'Hùng',
    'ja': 'Javiko',
    'c đông': 'Chị Đông',
    'chi dong': 'Chị Đông',
    'kien ht': 'Kiên HT',
    'hoa na': 'Hòa NA',
    'hoà na': 'Hòa NA',
    'mg hoa na': 'MG Hòa NA',
    'mg hoà na': 'MG Hòa NA',
    'mg hồng mẫn': 'MG Hồng Mẫn',
    'mg minh an': 'MG Minh An'
}

def clean_npt_standard(raw):
    if not raw or not str(raw).strip():
        return ''
    raw_str = str(raw).strip()
    
    if raw_str.lower() in ('javiko', 'ja'):
        return 'AT - Javiko'
    if raw_str.lower() in ('vinasem', 'emico'):
        return raw_str.upper()
    if raw_str.lower() in ('chỉ - định', 'chỉ định', 'chi dinh'):
        return 'Chỉ định'
    if raw_str.lower() in ('hòa - na', 'hoa na', 'hòa na'):
        return 'Hòa NA'
    if raw_str.lower() in ('yến - sg', 'yen sg', 'yến sg'):
        return 'Yến SG'
    if raw_str.lower() in ('mg minh - an', 'mg minh an'):
        return 'VC - MG Minh An'

    if '-' in raw_str:
        p1, p2 = raw_str.split('-', 1)
        staff_raw = p1.strip()
        partner_raw = p2.strip()
    else:
        parts = raw_str.split()
        if len(parts) >= 2 and parts[0].lower() in STAFF_CANONICAL:
            staff_raw = parts[0]
            partner_raw = " ".join(parts[1:])
        else:
            staff_raw = raw_str
            partner_raw = ""

    staff_clean = STAFF_CANONICAL.get(staff_raw.lower(), staff_raw)
    partner_clean = PARTNER_CANONICAL.get(partner_raw.lower(), partner_raw.title() if partner_raw else "")

    if partner_clean:
        return f"{staff_clean} - {partner_clean}"
    return staff_clean

def get_staff_from_clean(clean_str):
    if not clean_str:
        return 'Chưa phân bổ'
    if '-' in clean_str:
        return clean_str.split('-')[0].strip()
    return clean_str.strip()


@app.route('/api/analytics/pipeline', methods=['GET'])
@auth_required
def api_pipeline_analytics():
    try:
        from sqlalchemy.orm import load_only
        records = (
            FormHistory.query.filter_by(is_deleted=False)
            .options(load_only(
                FormHistory.id,
                FormHistory.nguoi_phu_trach,
                FormHistory.is_selected,
                FormHistory.placement_status,
                FormHistory.is_archived,
                FormHistory.don_hang,
                FormHistory.selected_job
            ))
            .all()
        )
        
        total_candidates = len(records)
        total_selected_raw = 0
        total_selected_effective = 0
        total_cancelled = 0
        total_exported = 0
        total_in_progress = 0
        
        staff_map = {}
        need_standardize_count = 0
        
        for r in records:
            raw_npt = (r.nguoi_phu_trach or '').strip()
            std_npt = clean_npt_standard(raw_npt)
            if raw_npt and std_npt != raw_npt:
                need_standardize_count += 1
                
            staff_name = get_staff_from_clean(std_npt)
            partner_name = std_npt.split('-')[1].strip() if '-' in std_npt else ''
            
            if staff_name not in staff_map:
                staff_map[staff_name] = {
                    'staff': staff_name,
                    'total': 0,
                    'selected': 0,
                    'cancelled': 0,
                    'exported': 0,
                    'in_progress': 0,
                    'partners': {}
                }
            s_item = staff_map[staff_name]
            s_item['total'] += 1
            
            if partner_name:
                if partner_name not in s_item['partners']:
                    s_item['partners'][partner_name] = {'partner': partner_name, 'total': 0, 'selected': 0, 'cancelled': 0}
                s_item['partners'][partner_name]['total'] += 1
                
            is_sel = bool(r.is_selected)
            status = getattr(r, 'placement_status', '') or ''
            is_arch = bool(getattr(r, 'is_archived', False))
            
            if is_sel:
                total_selected_raw += 1
                if status == 'CANCELLED':
                    total_cancelled += 1
                    s_item['cancelled'] += 1
                    if partner_name:
                        s_item['partners'][partner_name]['cancelled'] += 1
                else:
                    total_selected_effective += 1
                    s_item['selected'] += 1
                    if partner_name:
                        s_item['partners'][partner_name]['selected'] += 1
                    if status == 'XUAT_CANH' or is_arch:
                        total_exported += 1
                        s_item['exported'] += 1
                    else:
                        total_in_progress += 1
                        s_item['in_progress'] += 1


        # Leaderboard theo Nhân viên FCT
        leaderboard = []
        for staff, d in staff_map.items():
            rate = round((d['selected'] / d['total']) * 100, 1) if d['total'] > 0 else 0
            # Tỷ trọng trúng tuyển trong tổng số ứng viên trúng của toàn hệ thống
            share_of_selected = round((d['selected'] / total_selected_effective) * 100, 1) if total_selected_effective > 0 else 0
            p_list = []
            for p_name, p_data in d['partners'].items():
                p_rate = round((p_data['selected'] / p_data['total']) * 100, 1) if p_data['total'] > 0 else 0
                p_share = round((p_data['selected'] / total_selected_effective) * 100, 1) if total_selected_effective > 0 else 0
                p_list.append({
                    'partner': p_name,
                    'total': p_data['total'],
                    'selected': p_data['selected'],
                    'cancelled': p_data['cancelled'],
                    'conversion_rate': p_rate,
                    'share_of_selected': p_share
                })
            p_list.sort(key=lambda x: (-x['selected'], -x['total']))
            leaderboard.append({
                'staff': staff,
                'total': d['total'],
                'selected': d['selected'],
                'cancelled': d['cancelled'],
                'conversion_rate': rate,
                'share_of_selected': share_of_selected,
                'exported': d['exported'],
                'in_progress': d['in_progress'],
                'sub_sources': p_list
            })
            
        def sort_staff(x):
            is_unassigned = 1 if x['staff'] == 'Chưa phân bổ' else 0
            return (is_unassigned, -x['conversion_rate'], -x['selected'], -x['total'])
        leaderboard.sort(key=sort_staff)

        # Thống kê tiến độ Đơn hàng (Job Orders Fulfillment) chuẩn hóa từ JobOrder & hồ sơ thực tế
        job_orders = (
            JobOrder.query.options(load_only(
                JobOrder.id,
                JobOrder.code,
                JobOrder.factory_name,
                JobOrder.title_note,
                JobOrder.recruitment_criteria,
                JobOrder.status,
                JobOrder.created_at
            ))
            .order_by(JobOrder.created_at.desc())
            .all()
        )
        orders = []
        matched_job_names = set()
        
        for jo in job_orders:
            # 1. Bóc tách chỉ tiêu từ recruitment_criteria
            crit = {}
            if jo.recruitment_criteria:
                try:
                    crit = json.loads(jo.recruitment_criteria)
                except Exception:
                    crit = {}
            m_count = int(re.sub(r'\D', '', str(crit.get('male_count') or '0')) or 0)
            f_count = int(re.sub(r'\D', '', str(crit.get('female_count') or '0')) or 0)
            total_quota = m_count + f_count
            
            q_parts = []
            if m_count > 0: q_parts.append(f"{m_count} Nam")
            if f_count > 0: q_parts.append(f"{f_count} Nữ")
            quota_text = ", ".join(q_parts) if q_parts else ("Chưa đặt" if total_quota == 0 else f"{total_quota} người")
            
            jo_code = (jo.code or '').strip()
            jo_fac = (jo.factory_name or '').strip()
            
            # 2. Xây dựng bộ từ khóa nhận diện chuẩn (mã đơn, tên chữ Hán cốt lõi, tên xưởng tiếng Việt)
            core_keywords = set()
            if jo_code:
                core_keywords.add(jo_code.lower())
                
            # Trích xuất chữ Hán cốt lõi (bỏ hậu tố pháp nhân)
            cjk_chars = ''.join(re.findall(r'[\u4e00-\u9fff]', jo_fac))
            cjk_core = re.sub(r'(股份有限公司|有限公司|國際|餐飲|工業|企業)', '', cjk_chars)
            if len(cjk_core) >= 2:
                core_keywords.add(cjk_core.lower())
                
            # Trích xuất tên tiếng Việt cốt lõi (loại bỏ từ nối, loại hình doanh nghiệp)
            vn_text = re.sub(r'[\u4e00-\u9fff\(\)]+', ' ', jo_fac)
            stopwords = {'cty', 'công', 'ty', 'tnhh', 'hữu', 'hạn', 'ẩm', 'thực', 'quốc', 'tế', 'chương', 'hóa', 'đài', 'loan', 'lao', 'động', 'công', 'nghiệp'}
            vn_words = [w for w in vn_text.lower().split() if w not in stopwords]
            if vn_words:
                vn_core = ' '.join(vn_words)
                if len(vn_core) >= 3:
                    core_keywords.add(vn_core.lower())
            
            applied = 0
            selected = 0
            cancelled = 0
            exported = 0
            in_progress = 0
            
            for r in records:
                c_dh = (r.don_hang or '').lower()
                c_sel = (getattr(r, 'selected_job', '') or '').lower()
                
                match_dh = False
                if jo_code and jo_code.lower() in c_dh:
                    match_dh = True
                elif any(kw in c_dh for kw in core_keywords if len(kw) >= 2):
                    match_dh = True
                    
                match_sel = False
                if jo_code and jo_code.lower() in c_sel:
                    match_sel = True
                elif any(kw in c_sel for kw in core_keywords if len(kw) >= 2):
                    match_sel = True
                    
                if match_dh or match_sel:
                    applied += 1
                    if match_dh and r.don_hang:
                        for j_item in re.split(r'[,;]+', r.don_hang):
                            matched_job_names.add(j_item.strip().upper())
                    if match_sel and getattr(r, 'selected_job', ''):
                        matched_job_names.add(r.selected_job.strip().upper())
                        
                    if r.is_selected and (match_sel or not r.selected_job):
                        status = getattr(r, 'placement_status', '') or ''
                        is_arch = bool(getattr(r, 'is_archived', False))
                        if status == 'CANCELLED':
                            cancelled += 1
                        else:
                            selected += 1
                            if status == 'XUAT_CANH' or is_arch:
                                exported += 1
                            else:
                                in_progress += 1
                                
            # Tính % hoàn thành: ưu tiên theo chỉ tiêu nếu đã đặt, nếu chưa thì tính theo nộp
            if total_quota > 0:
                fulfillment_rate = round((selected / total_quota) * 100, 1)
            else:
                fulfillment_rate = round((selected / applied) * 100, 1) if applied > 0 else 0
                
            status_raw = (jo.status or 'Đang tuyển').strip()
            if total_quota > 0 and selected >= total_quota:
                status_text = 'Đã tuyển đủ chỉ tiêu'
                status_type = 'success'
            elif status_raw == 'Đang tuyển':
                status_text = 'Đang mở tuyển'
                status_type = 'primary'
            elif status_raw == 'Tạm dừng':
                status_text = 'Tạm dừng tuyển'
                status_type = 'warning'
            elif status_raw in ['Đã hoàn thành', 'Đã đóng']:
                status_text = status_raw
                status_type = 'success'
            else:
                status_text = status_raw
                status_type = 'info'
                
            orders.append({
                'order_id': jo.id,
                'code': jo.code,
                'order_name': jo.factory_name or f"Đơn hàng {jo.code}",
                'title_note': jo.title_note or '',
                'quota_text': quota_text,
                'total_quota': total_quota,
                'applied': applied,
                'selected': selected,
                'cancelled': cancelled,
                'conversion_rate': fulfillment_rate,
                'exported': exported,
                'in_progress': in_progress,
                'status_text': status_text,
                'status_type': status_type,
                'is_official': True
            })
            
        # 3. Thu thập các luồng đơn hàng đang có ứng viên nộp thực tế (chưa có phiếu trong Cấu hình Đơn hàng)
        unmatched_jobs = {}
        for r in records:
            if not r.don_hang:
                continue
            for cj in re.split(r'[,;]+', r.don_hang):
                cj_clean = cj.strip()
                if not cj_clean:
                    continue
                if cj_clean.upper() not in matched_job_names:
                    if cj_clean not in unmatched_jobs:
                        unmatched_jobs[cj_clean] = {'applied': 0, 'selected': 0, 'cancelled': 0, 'exported': 0, 'in_progress': 0}
                    item = unmatched_jobs[cj_clean]
                    item['applied'] += 1
                    if r.is_selected:
                        sel_job = (getattr(r, 'selected_job', '') or '').strip()
                        if not sel_job or sel_job.upper() == cj_clean.upper():
                            status = getattr(r, 'placement_status', '') or ''
                            is_arch = bool(getattr(r, 'is_archived', False))
                            if status == 'CANCELLED':
                                item['cancelled'] += 1
                            else:
                                item['selected'] += 1
                                if status == 'XUAT_CANH' or is_arch:
                                    item['exported'] += 1
                                else:
                                    item['in_progress'] += 1
                                    
        for job_name, d in unmatched_jobs.items():
            rate = round((d['selected'] / d['applied']) * 100, 1) if d['applied'] > 0 else 0
            s_text = 'Đã ghép thành công' if d['selected'] > 0 else 'Đang tiếp nhận ứng viên'
            s_type = 'primary' if d['selected'] > 0 else 'info'
            orders.append({
                'order_id': '',
                'code': '',
                'order_name': job_name,
                'title_note': 'Chưa tạo phiếu đơn',
                'quota_text': '--',
                'total_quota': 0,
                'applied': d['applied'],
                'selected': d['selected'],
                'cancelled': d['cancelled'],
                'conversion_rate': rate,
                'exported': d['exported'],
                'in_progress': d['in_progress'],
                'status_text': s_text,
                'status_type': s_type,
                'is_official': False
            })
            
        orders.sort(key=lambda x: (not x['is_official'], -x['applied'], -x['selected']))

        sys_rate = round((total_selected_effective / total_candidates) * 100, 1) if total_candidates > 0 else 0
        
        return jsonify({
            'success': True,
            'data': {
                'summary': {
                    'total_candidates': total_candidates,
                    'total_selected_raw': total_selected_raw,
                    'total_selected': total_selected_effective,
                    'total_cancelled': total_cancelled,
                    'system_conversion_rate': sys_rate,
                    'total_exported': total_exported,
                    'total_in_progress': total_in_progress,
                    'total_orders': len(orders),
                    'need_standardize_count': need_standardize_count
                },
                'npt_leaderboard': leaderboard,
                'order_stats': orders
            }
        })
    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/api/analytics/standardize-npt', methods=['POST'])
@auth_required
def api_standardize_npt():
    try:
        data = request.json or {}
        action = data.get('action', 'preview')  # 'preview' | 'apply'
        
        records = FormHistory.query.with_entities(
            FormHistory.id,
            FormHistory.ma_so,
            FormHistory.ho_ten,
            FormHistory.nguoi_phu_trach
        ).filter_by(is_deleted=False).all()
        changes = []
        for r_id, r_maso, r_hoten, r_npt in records:
            current = (r_npt or '').strip()
            if not current:
                continue
            suggested = clean_npt_standard(current)
            if suggested and suggested != current:
                changes.append({
                    'id': r_id,
                    'ma_so': r_maso or f"ID:{r_id}",
                    'ho_ten': r_hoten or '',
                    'current': current,
                    'suggested': suggested
                })
                
        if action == 'preview':
            return jsonify({
                'success': True,
                'count': len(changes),
                'changes': changes
            })
            
        elif action == 'apply':
            updated_count = 0
            for item in changes:
                r = db.session.get(FormHistory, item['id'])
                if r:
                    r.nguoi_phu_trach = item['suggested']
                    if r.data_json:
                        try:
                            dj = json.loads(r.data_json)
                            dj['f48'] = item['suggested']
                            if '-' in item['suggested']:
                                p = item['suggested'].split('-', 1)
                                dj['f48_emp'] = p[0].strip()
                                dj['f48_partner'] = p[1].strip()
                            else:
                                dj['f48_emp'] = item['suggested']
                                dj['f48_partner'] = ''
                            r.data_json = json.dumps(dj, ensure_ascii=False)
                        except Exception:
                            pass
                    updated_count += 1
            db.session.commit()
            return jsonify({
                'success': True,
                'updated_count': updated_count,
                'message': f'Đã chuẩn hóa thành công {updated_count} hồ sơ trong cơ sở dữ liệu!'
            })
        else:
            return jsonify({'success': False, 'error': 'Invalid action'}), 400
    except Exception as e:
        db.session.rollback()
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500


# ==========================================
# MODULE: BẢNG CÔNG VIỆC / PHIẾU TUYỂN DỤNG (JOB ORDERS)
# ==========================================

@app.route('/api/job-orders', methods=['GET', 'POST'])
@auth_required
def api_manage_job_orders():
    if request.method == 'GET':
        jobs = JobOrder.query.order_by(JobOrder.created_at.desc()).all()
        # Lấy cột don_hang 1 lần duy nhất thay vì chạy N+1 câu lệnh SELECT COUNT(*) trong vòng lặp
        try:
            active_don_hangs = [
                (dh or '').lower()
                for (dh,) in FormHistory.query.with_entities(FormHistory.don_hang).filter(
                    FormHistory.is_deleted == False,
                    FormHistory.don_hang != None,
                    FormHistory.don_hang != ''
                ).all()
            ]
        except Exception:
            active_don_hangs = []

        res = []
        for j in jobs:
            c_count = 0
            code_lower = (j.code or '').strip().lower()
            fn_lower = (j.factory_name or '').strip().lower()
            if code_lower or fn_lower:
                for dh in active_don_hangs:
                    if (code_lower and code_lower in dh) or (fn_lower and (fn_lower in dh or dh in fn_lower)):
                        c_count += 1
            
            crit = {}
            notes = []
            imgs = []
            try:
                crit = json.loads(j.recruitment_criteria) if j.recruitment_criteria else {}
            except Exception:
                crit = {}
            try:
                notes = json.loads(j.other_notes) if j.other_notes else []
            except Exception:
                notes = []
            try:
                imgs = json.loads(j.images_json) if j.images_json else []
            except Exception:
                imgs = []

            res.append({
                'id': j.id,
                'code': j.code,
                'title_note': j.title_note or '',
                'factory_name': j.factory_name or '',
                'factory_id': j.factory_id or '',
                'work_location': j.work_location or '',
                'product_job': j.product_job or '',
                'job_type': j.job_type or 'Lao động phổ thông',
                'gender_type': j.gender_type or 'both',
                'recruitment_criteria': crit,
                'job_description': j.job_description or '',
                'salary_base': j.salary_base or '',
                'salary_overtime': j.salary_overtime or '',
                'shift_policy': j.shift_policy or '',
                'overtime_hours': j.overtime_hours or '',
                'overtime_policy': j.overtime_policy or '',
                'deduction_amount': j.deduction_amount or '',
                'meal_allowance': j.meal_allowance or '',
                'other_notes': notes,
                'factory_website': j.factory_website or '',
                'images_json': imgs,
                'status': j.status or 'Đang tuyển',
                'candidate_count': c_count,
                'created_at': j.created_at.strftime('%Y-%m-%d %H:%M') if j.created_at else '',
                'updated_at': j.updated_at.strftime('%Y-%m-%d %H:%M') if j.updated_at else ''
            })
        return jsonify(res)

    # POST - Tạo mới hoặc Cập nhật
    data = request.get_json() or {}
    j_id = (data.get('id') or '').strip() or str(uuid.uuid4())[:8]
    code = (data.get('code') or '').strip()
    if not code:
        return jsonify({'success': False, 'error': 'Mã đơn hàng không được để trống'}), 400

    # Xử lý ảnh: nếu có ảnh Base64 mới tải lên, upload lên R2
    images_raw = data.get('images_json') or []
    processed_images = []
    for idx, img in enumerate(images_raw):
        if isinstance(img, str) and img.startswith('data:image/'):
            try:
                uploaded_url = upload_to_r2(img, folder='job_orders', filename=f"job_{code}_{idx}_{uuid.uuid4().hex[:6]}")
                processed_images.append(uploaded_url)
            except Exception as e:
                print(f"Error uploading job image: {e}")
                processed_images.append(img)
        elif isinstance(img, str) and img.strip():
            processed_images.append(img.strip())

    crit_str = json.dumps(data.get('recruitment_criteria') or {}, ensure_ascii=False)
    notes_str = json.dumps(data.get('other_notes') or [], ensure_ascii=False)
    imgs_str = json.dumps(processed_images, ensure_ascii=False)

    job = db.session.get(JobOrder, j_id)
    if not job:
        job = JobOrder(
            id=j_id,
            code=code,
            title_note=(data.get('title_note') or '').strip(),
            factory_name=(data.get('factory_name') or '').strip(),
            factory_id=(data.get('factory_id') or '').strip(),
            work_location=(data.get('work_location') or '').strip(),
            product_job=(data.get('product_job') or '').strip(),
            job_type=(data.get('job_type') or 'Lao động phổ thông').strip(),
            gender_type=(data.get('gender_type') or 'both').strip(),
            recruitment_criteria=crit_str,
            job_description=(data.get('job_description') or '').strip(),
            salary_base=(data.get('salary_base') or '30,900NT$').strip(),
            salary_overtime=(data.get('salary_overtime') or '172NT$/h').strip(),
            shift_policy=(data.get('shift_policy') or '').strip(),
            overtime_hours=(data.get('overtime_hours') or '').strip(),
            overtime_policy=(data.get('overtime_policy') or '').strip(),
            deduction_amount=(data.get('deduction_amount') or '').strip(),
            meal_allowance=(data.get('meal_allowance') or '').strip(),
            other_notes=notes_str,
            factory_website=(data.get('factory_website') or '').strip(),
            images_json=imgs_str,
            status=(data.get('status') or 'Đang tuyển').strip()
        )
        db.session.add(job)
    else:
        job.code = code
        job.title_note = (data.get('title_note') or '').strip()
        job.factory_name = (data.get('factory_name') or '').strip()
        job.factory_id = (data.get('factory_id') or '').strip()
        job.work_location = (data.get('work_location') or '').strip()
        job.product_job = (data.get('product_job') or '').strip()
        job.job_type = (data.get('job_type') or 'Lao động phổ thông').strip()
        job.gender_type = (data.get('gender_type') or 'both').strip()
        job.recruitment_criteria = crit_str
        job.job_description = (data.get('job_description') or '').strip()
        job.salary_base = (data.get('salary_base') or '30,900NT$').strip()
        job.salary_overtime = (data.get('salary_overtime') or '172NT$/h').strip()
        job.shift_policy = (data.get('shift_policy') or '').strip()
        job.overtime_hours = (data.get('overtime_hours') or '').strip()
        job.overtime_policy = (data.get('overtime_policy') or '').strip()
        job.deduction_amount = (data.get('deduction_amount') or '').strip()
        job.meal_allowance = (data.get('meal_allowance') or '').strip()
        job.other_notes = notes_str
        job.factory_website = (data.get('factory_website') or '').strip()
        job.images_json = imgs_str
        job.status = (data.get('status') or 'Đang tuyển').strip()
        job.updated_at = datetime.utcnow()

    db.session.commit()
    return jsonify({'success': True, 'id': job.id, 'code': job.code})


@app.route('/api/job-orders/<j_id>', methods=['GET', 'DELETE'])
@auth_required
def api_single_job_order(j_id):
    job = db.session.get(JobOrder, j_id)
    if not job:
        job = JobOrder.query.filter_by(code=j_id).first()
    if not job:
        return jsonify({'success': False, 'error': 'Không tìm thấy đơn hàng'}), 404

    if request.method == 'DELETE':
        db.session.delete(job)
        db.session.commit()
        return jsonify({'success': True})

    # GET
    crit = {}
    notes = []
    imgs = []
    try:
        crit = json.loads(job.recruitment_criteria) if job.recruitment_criteria else {}
    except Exception:
        crit = {}
    try:
        notes = json.loads(job.other_notes) if job.other_notes else []
    except Exception:
        notes = []
    try:
        imgs = json.loads(job.images_json) if job.images_json else []
    except Exception:
        imgs = []

    return jsonify({
        'success': True,
        'job': {
            'id': job.id,
            'code': job.code,
            'title_note': job.title_note or '',
            'factory_name': job.factory_name or '',
            'factory_id': job.factory_id or '',
            'work_location': job.work_location or '',
            'product_job': job.product_job or '',
            'job_type': job.job_type or '',
            'gender_type': job.gender_type or 'both',
            'recruitment_criteria': crit,
            'job_description': job.job_description or '',
            'salary_base': job.salary_base or '',
            'salary_overtime': job.salary_overtime or '',
            'shift_policy': job.shift_policy or '',
            'overtime_hours': job.overtime_hours or '',
            'overtime_policy': job.overtime_policy or '',
            'deduction_amount': job.deduction_amount or '',
            'meal_allowance': job.meal_allowance or '',
            'other_notes': notes,
            'factory_website': job.factory_website or '',
            'images_json': imgs,
            'status': job.status or 'Đang tuyển',
            'created_at': job.created_at.strftime('%Y-%m-%d %H:%M') if job.created_at else ''
        }
    })


@app.route('/api/job-orders/<j_id>/quick-update', methods=['POST'])
@auth_required
def api_quick_update_job_order(j_id):
    import re
    job = db.session.get(JobOrder, j_id)
    if not job:
        return jsonify({'success': False, 'error': 'Không tìm thấy đơn hàng'}), 404

    data = request.get_json() or {}
    try:
        crit = json.loads(job.recruitment_criteria) if job.recruitment_criteria else {}
    except Exception:
        crit = {}

    if 'status' in data and (data.get('status') or '').strip():
        job.status = data['status'].strip()

    if 'broker_code' in data:
        b_code = (data.get('broker_code') or '').strip().upper()
        b_name = (data.get('broker_name') or '').strip()
        crit['broker_code'] = b_code
        crit['broker_name'] = b_name
        job.recruitment_criteria = json.dumps(crit, ensure_ascii=False)
        if data.get('sync_code_prefix', True):
            base_code = re.sub(r'^[A-Z]{2,5}-', '', (job.code or '').strip())
            job.code = f"{b_code}-{base_code}" if b_code else base_code

    job.updated_at = datetime.utcnow()
    db.session.commit()
    return jsonify({
        'success': True,
        'id': job.id,
        'code': job.code,
        'status': job.status,
        'recruitment_criteria': crit
    })


@app.route('/job-order/<j_id>')
def view_job_order_public(j_id):
    """Trang xem và in Bảng Công Việc công khai (Public Link) dành cho Tuyển dụng & Ứng viên."""
    job = db.session.get(JobOrder, j_id)
    if not job:
        job = JobOrder.query.filter_by(code=j_id).first()
    if not job:
        return "<div style='text-align:center; padding:50px; font-family:sans-serif;'><h2>404 - Không tìm thấy đơn hàng</h2><p>Bảng công việc không tồn tại hoặc đã được gỡ bỏ. Vui lòng liên hệ FCT!</p></div>", 404

    crit = {}
    notes = []
    imgs = []
    try:
        crit = json.loads(job.recruitment_criteria) if job.recruitment_criteria else {}
    except Exception:
        crit = {}
    try:
        notes = json.loads(job.other_notes) if job.other_notes else []
    except Exception:
        notes = []
    try:
        imgs = json.loads(job.images_json) if job.images_json else []
    except Exception:
        imgs = []

    # Trích xuất tên tiếng Việt ngắn gọn của nhà máy để hiển thị trên link Zalo (VD: '佶慶工業有限公司 Công Ty Cát Khánh' -> 'Cát Khánh')
    vn_factory = ''
    if job.factory_name:
        import re
        c = re.sub(r'[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff\u3000-\u303f\uff00-\uffef]+', ' ', job.factory_name).strip()
        c = re.sub(r'\s+', ' ', c).strip(' -:—/()')
        short = re.sub(r'^(Công\s*ty|Cty\.?|Nhà\s*máy|NM)\s+', '', c, flags=re.IGNORECASE).strip()
        vn_factory = short if short else (c if c else job.factory_name)

    page_title = f"BẢNG CÔNG VIỆC — {job.code}"
    if vn_factory:
        page_title += f" — {vn_factory}"

    og_desc = f"Nhà máy: {job.factory_name or 'Đài Loan'}"
    if job.work_location:
        og_desc += f" | {job.work_location}"
    if job.product_job:
        og_desc += f" | {job.product_job}"

    return render_template(
        'job_order_view.html',
        job=job,
        page_title=page_title,
        vn_factory_name=vn_factory,
        og_desc=og_desc,
        criteria=crit,
        notes=notes,
        images=imgs,
        now_year=datetime.now().year
    )


if __name__ == '__main__':
    port = int(os.environ.get("PORT", 5000))
    app.run(host='0.0.0.0', port=port, debug=app.debug, use_reloader=False)
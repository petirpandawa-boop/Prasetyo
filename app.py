import csv
import fcntl
import json
import logging
import mimetypes
import os
import secrets
import subprocess
from collections import Counter, defaultdict
from datetime import date, datetime, time
from functools import wraps
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import urljoin, urlparse
from uuid import uuid4
from zipfile import ZIP_DEFLATED, ZipFile

from flask import (
    Flask,
    Response,
    abort,
    current_app,
    flash,
    g,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
try:
    from flask_limiter import Limiter
    from flask_limiter.util import get_remote_address
except ModuleNotFoundError:
    def get_remote_address():
        return request.remote_addr or "local"

    class Limiter:
        def __init__(self, *args, **kwargs):
            pass

        def init_app(self, _app):
            if _app.config.get("RUNNING_IN_DOCKER"):
                raise RuntimeError("Flask-Limiter wajib terpasang pada mode production/Docker.")
            return None

        def limit(self, *_args, **_kwargs):
            def decorator(func):
                return func

            return decorator

try:
    from flask_migrate import Migrate
except ModuleNotFoundError:
    class Migrate:
        def init_app(self, app, *_args, **_kwargs):
            if app.config.get("RUNNING_IN_DOCKER"):
                raise RuntimeError("Flask-Migrate wajib terpasang pada mode production/Docker.")
            return None
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from openpyxl import Workbook
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from sqlalchemy import inspect, or_, text
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

from config import Config
from models import (
    AdminAllowedSatuan,
    BahasaAsing,
    BahasaDaerah,
    AuditLog,
    BackupLog,
    BackupSetting,
    MasterKorps,
    MasterJabatanAktif,
    MasterJabatanKorpsTarget,
    MasterSatuan,
    LoginHistory,
    PendidikanMiliter,
    PendidikanUmum,
    PenugasanKhusus,
    PengajuanSuratIzinJalan,
    Personil,
    RiwayatPendidikan,
    RiwayatGolonganPns,
    RiwayatJabatan,
    RiwayatPangkat,
    RiwayatSamapta,
    RiwayatTandaJasa,
    StatusKehadiran,
    StatusKesehatan,
    StatusKhususPersonel,
    User,
db,
)

migrate = Migrate()
limiter = Limiter(key_func=get_remote_address)

BASE_DIR = Path(__file__).resolve().parent
INSTANCE_DIR = BASE_DIR / "instance"
USER_ROLE_CHOICES = ["super_admin", "operator_disminpers", "admin", "pimpinan", "user"]
OPERATOR_ROLE_CHOICES = ["operator_disminpers"]
ADMIN_MANAGED_ROLE_CHOICES = [*OPERATOR_ROLE_CHOICES, "admin"]
ADMIN_LIKE_ROLE_CHOICES = ["super_admin", *ADMIN_MANAGED_ROLE_CHOICES]
USER_ROLE_LABELS = {
    "super_admin": "Super Admin",
    "operator_disminpers": "Operator Disminpers",
    "admin": "Admin Satker",
    "pimpinan": "Pimpinan",
    "user": "User",
}
PERSONIL_TYPE_CHOICES = [("militer", "Militer"), ("pns", "PNS")]
MILITARY_GROUP_CHOICES = [("PATI", "PATI"), ("Perwira", "Perwira"), ("Bintara", "Bintara"), ("Tamtama", "Tamtama")]
KORPS_MASTER_GROUP_CHOICES = [("Perwira", "Perwira / PATI"), ("Bintara", "Bintara"), ("Tamtama", "Tamtama")]
ASAL_LULUSAN_CHOICES = [("Kodiklatal", "Kodiklatal"), ("Satdik III", "Satdik III")]
DEFAULT_MASTER_KORPS = {
    "Perwira": ["Pelaut", "Teknik", "Elektronika", "Suplai", "Marinir", "Khusus", "Hukum", "PM"],
    "Bintara": ["TTU", "KEU", "TTG", "PDK", "ETK", "EDE", "EKL", "ESA", "KOM", "NAV", "SAA", "SBA", "MES", "LIS", "TKU", "MPU", "LPU", "JAS", "BEK", "EKO", "MAR", "APM", "RUM", "PNK", "MUS", "PM", "BAH"],
    "Tamtama": ["RDL", "MER", "AMO", "RJD", "TRB", "ISY", "TLG", "ANG", "ETA", "MAR", "APM", "JAS", "MUS", "PM", "TTG", "BEK", "TTU", "KEU"],
}
DEFAULT_MASTER_SATUAN = [
    "Smin",
    "Poksahli",
    "Inspektorat",
    "Akun",
    "Kuwil",
    "Setum",
    "Srena",
    "Sintel",
    "Sops",
    "Spers",
    "Slog",
    "Ster",
    "Skomlek",
    "Satkor",
    "Satkat",
    "Satfib",
    "Satban",
    "Satran",
    "Satkopaska",
    "Satkopeba",
    "Denma",
    "Denintel",
    "Dister",
    "Dispen",
    "Disminpers",
    "Dismatbek",
    "Disharkap",
    "Dissenlek",
    "Diskomlek",
    "Disinfolahta",
]
SPECIAL_DASHBOARD_ADMIN_GROUPS = [
    ("Operator Disminpers", ("disminpers",)),
    ("Admin Spers", ("spers",)),
    ("Admin Guspurla", ("guspurla",)),
    ("Admin Guskamla", ("guskamla",)),
    ("Admin Satban", ("satban",)),
    ("Admin Satkat", ("satkat",)),
    ("Admin Satkor", ("satkor",)),
    ("Admin Satran", ("satran",)),
    ("Admin Sintel", ("sintel",)),
    ("Admin Skomlek", ("skomlek",)),
    ("Admin Slog", ("slog",)),
    ("Admin Sops", ("sops",)),
    ("Admin Srena", ("srena",)),
    ("Admin Ster", ("ster",)),
]
ADMIN_PERMISSION_CHOICES = [
    ("view_personil", "Lihat data personil"),
    ("add_personil", "Tambah personil"),
    ("edit_personil", "Edit personil"),
    ("delete_personil", "Hapus personil"),
    ("manage_relations", "Kelola riwayat"),
    ("export_documents", "Export dokumen"),
    ("view_dashboard", "Lihat dashboard"),
    ("manage_master_jabatan", "Kelola master formasi jabatan"),
    ("view_sij", "Lihat pengajuan SIJ"),
    ("create_sij", "Buat SIJ"),
    ("process_sij", "Proses SIJ"),
    ("approve_sij", "Approval SIJ"),
    ("generate_sij_document", "Generate dokumen SIJ"),
]
MILITARY_RANK_CHOICES_BY_GROUP = {
    "PATI": [
        ("Laksamana Pertama", "Laksamana Pertama"),
        ("Laksamana Muda", "Laksamana Muda"),
    ],
    "Perwira": [
        ("Letnan Dua", "Letnan Dua"),
        ("Letnan Satu", "Letnan Satu"),
        ("Kapten", "Kapten"),
        ("Mayor", "Mayor"),
        ("Letkol", "Letkol"),
        ("Kolonel", "Kolonel"),
    ],
    "Bintara": [
        ("Sersan Dua", "Sersan Dua"),
        ("Sersan Satu", "Sersan Satu"),
        ("Sersan Kepala", "Sersan Kepala"),
        ("Sersan Mayor", "Sersan Mayor"),
        ("Pelda", "Pelda"),
        ("Peltu", "Peltu"),
    ],
    "Tamtama": [
        ("Kelasi Dua", "Kelasi Dua"),
        ("Kelasi Satu", "Kelasi Satu"),
        ("Kelasi Kepala", "Kelasi Kepala"),
        ("Kopral Dua", "Kopral Dua"),
        ("Kopral Satu", "Kopral Satu"),
        ("Kopral Kepala", "Kopral Kepala"),
    ],
}
ALL_MILITARY_RANK_CHOICES = [choice for group_choices in MILITARY_RANK_CHOICES_BY_GROUP.values() for choice in group_choices]
FORMASI_RANK_DISPLAY_ORDER = [
    "Laksamana Muda",
    "Laksamana Pertama",
    "Kolonel",
    "Letkol",
    "Mayor",
    "Kapten",
    "Letnan Satu",
    "Letnan Dua",
    "Peltu",
    "Pelda",
    "Sersan Mayor",
    "Sersan Kepala",
    "Sersan Satu",
    "Sersan Dua",
    "Kopral Kepala",
    "Kopral Satu",
    "Kopral Dua",
    "Kelasi Kepala",
    "Kelasi Satu",
    "Kelasi Dua",
]
FORMASI_RANK_ORDER_INDEX = {rank: index for index, rank in enumerate(FORMASI_RANK_DISPLAY_ORDER)}
FORMASI_STRATA_ORDER_INDEX = {"PATI": 0, "Perwira": 1, "Bintara": 2, "Tamtama": 3}
FORMASI_JENIS_CHOICES = ["Militer", "PNS"]
FORMASI_STRATA_CHOICES = ["PATI", "Perwira", "Bintara", "Tamtama"]
FORMASI_ALL_KORPS_VALUE = "BS"
FORMASI_ALL_KORPS_LABEL = "BS - Bisa semua Korps"
FORMASI_PERWIRA_KORPS_CHOICES = [(FORMASI_ALL_KORPS_VALUE, FORMASI_ALL_KORPS_LABEL)] + [
    (value, value) for value in DEFAULT_MASTER_KORPS["Perwira"]
]
FORMASI_KORPS_CHOICES_BY_STRATA = {
    "PATI": FORMASI_PERWIRA_KORPS_CHOICES,
    "Perwira": FORMASI_PERWIRA_KORPS_CHOICES,
    "Bintara": [(FORMASI_ALL_KORPS_VALUE, FORMASI_ALL_KORPS_LABEL)] + [(value, value) for value in DEFAULT_MASTER_KORPS["Bintara"]],
    "Tamtama": [(FORMASI_ALL_KORPS_VALUE, FORMASI_ALL_KORPS_LABEL)] + [(value, value) for value in DEFAULT_MASTER_KORPS["Tamtama"]],
}
FORMASI_SYARDIK_CHOICES = ["Dikspespa", "Diklapa", "Seskoal", "Sesko TNI", "Lemhanas"]
PNS_GOLONGAN_CHOICES = [
    ("Ia", "Ia"),
    ("Ib", "Ib"),
    ("Ic", "Ic"),
    ("Id", "Id"),
    ("IIa", "IIa"),
    ("IIb", "IIb"),
    ("IIc", "IIc"),
    ("IId", "IId"),
    ("IIIa", "IIIa"),
    ("IIIb", "IIIb"),
    ("IIIc", "IIIc"),
    ("IIId", "IIId"),
]
MILITARY_KJ_SUGGESTIONS = {
    "Kelasi Dua": [3],
    "Kelasi Satu": [3],
    "Kelasi Kepala": [3],
    "Kopral Dua": [3],
    "Kopral Satu": [3],
    "Kopral Kepala": [3],
    "Sersan Dua": [4],
    "Sersan Satu": [4],
    "Sersan Kepala": [4],
    "Sersan Mayor": [5],
    "Pelda": [5],
    "Peltu": [5],
    "Letnan Dua": [6],
    "Letnan Satu": [7],
    "Kapten": [8],
    "Mayor": [9],
    "Letkol": [10, 11],
    "Kolonel": [12, 13],
    "Laksamana Pertama": [14, 15],
    "Laksamana Muda": [14, 15],
}
PNS_KJ_SUGGESTIONS = {
    "Ia": [1, 2, 3],
    "Ib": [1, 2, 3],
    "Ic": [1, 2, 3],
    "Id": [1, 2, 3],
    "IIa": [1, 2, 3],
    "IIb": [1, 2, 3],
    "IIc": [4, 5],
    "IId": [4, 5],
    "IIIa": [6, 7, 8, 9, 10, 11, 12],
    "IIIb": [6, 7, 8, 9, 10, 11, 12],
    "IIIc": [6, 7, 8, 9, 10, 11, 12],
    "IIId": [6, 7, 8, 9, 10, 11, 12],
}
STATUS_KESEHATAN_CHOICES = ["Stakes 1", "Stakes 1A", "Stakes 2", "Stakes 2A", "Stakes 3", "Stakes 3A"]
STATUS_KEHADIRAN_CHOICES = ["Sakit", "Izin", "Cuti"]
STATUS_KHUSUS_PERSONEL_CHOICES = ["Penyelesaian Masalah"]
KEDUDUKAN_DINAS_CHOICES = ["Definitif", "BKO"]
JENIS_PENUGASAN_KHUSUS_CHOICES = ["BKO Keluar", "Pendidikan", "Tugas Operasi Luar Pangkalan"]
AGAMA_CHOICES = ["Islam", "Kristen", "Hindu", "Budha"]
STATUS_PERNIKAHAN_CHOICES = ["TD", "K1", "K2", "K3", "K4", "K5"]
EDIT_TAB_ROWS_BY_TYPE = {
    "militer": [["identitas", "riwayat_karier_penghargaan", "pendidikan_gabungan", "bahasa", "kesehatan_samapta"]],
    "pns": [["identitas", "riwayat_karier_penghargaan", "pendidikan_gabungan", "bahasa", "kesehatan_samapta"]],
}
EDIT_TAB_ORDER = list(dict.fromkeys(item for rows in EDIT_TAB_ROWS_BY_TYPE.values() for row in rows for item in row))
WORKSPACE_TAB_LABELS = {
    "identitas": "Identitas Utama",
    "riwayat_karier_penghargaan": "Riwayat Pangkat, Jabatan, dan Tanda Jasa",
    "pendidikan_gabungan": "Pendidikan Umum dan Militer",
    "bahasa": "Bahasa",
    "kesehatan_samapta": "Kesehatan & Samapta",
}
WORKSPACE_TAB_SECTIONS_BY_TYPE = {
    "militer": {
        "identitas": ["identitas"],
        "riwayat_karier_penghargaan": ["riwayat_pangkat", "riwayat_jabatan", "riwayat_tanda_jasa"],
        "pendidikan_gabungan": ["pendidikan_umum", "pendidikan_militer"],
        "bahasa": ["bahasa_asing", "bahasa_daerah"],
        "kesehatan_samapta": ["status_kesehatan", "riwayat_samapta"],
    },
    "pns": {
        "identitas": ["identitas"],
        "riwayat_karier_penghargaan": ["riwayat_golongan_pns", "riwayat_jabatan", "riwayat_tanda_jasa"],
        "pendidikan_gabungan": ["pendidikan_umum", "riwayat_pendidikan"],
        "bahasa": ["bahasa_asing", "bahasa_daerah"],
        "kesehatan_samapta": ["status_kesehatan"],
    },
}
SUPPORTING_FILE_EXTENSIONS = {"pdf", "jpg", "jpeg", "png", "webp"}
SIJ_FINAL_FILE_EXTENSIONS = {"pdf", "doc", "docx", "jpg", "jpeg", "png", "webp"}
SEMESTER_CHOICES = ["Semester I", "Semester II"]
PASSWORD_MIN_LENGTH = 12
SAMAPTA_UNIT_LABELS = {
    "baterai_a_lari": "meter",
    "baterai_b_pull_up": "repetisi",
    "baterai_b_push_up": "repetisi",
    "baterai_b_sit_up": "repetisi",
    "baterai_b_shuttle_run": "detik",
    "baterai_c_renang": "meter",
}
SIJ_STATUS_CHOICES = [
    "Diajukan",
    "Diproses",
    "Disetujui",
    "Ditolak",
    "Menunggu Upload SIJ Final",
    "Selesai",
]
SIJ_SIGNATORY_CHOICES = [
    "Panglima Koarmada III",
    "Kepala Staf",
    "Ir Koarmada III",
    "Kapoksahli Koarmada III",
]
SIJ_PENDING_STATUSES = {"Diajukan", "Diproses"}
SIJ_ADMIN_PERMISSION_KEYS = ("view_sij", "process_sij", "approve_sij", "generate_sij_document")
PIMPINAN_LAMA_PENEMPATAN_MODES = [
    ("", "Semua Lama Penempatan"),
    ("gt", "Lebih dari"),
    ("lt", "Kurang dari"),
    ("between", "Antara"),
]

RELATION_CONFIG = {
    "pendidikan_umum": {
        "label": "Pendidikan Umum",
        "personil_types": {"militer", "pns"},
        "model": PendidikanUmum,
        "fields": [
            {"name": "jenjang_pendidikan", "label": "Jenjang Pendidikan", "type": "text", "required": True},
            {"name": "tahun_tamat", "label": "Tahun Tamat", "type": "number", "required": False},
        ],
        "display_columns": [("Jenjang", "jenjang_pendidikan"), ("Tahun Tamat", "tahun_tamat")],
        "default_sort": lambda item: (item.urutan or 0, item.tahun_tamat or 0, item.id or 0),
    },
    "pendidikan_militer": {
        "label": "Pendidikan Militer",
        "personil_types": {"militer"},
        "model": PendidikanMiliter,
        "fields": [
            {"name": "tanggal_lulus", "label": "Tanggal Lulus", "type": "date", "required": False},
            {"name": "nama_pendidikan_militer", "label": "Nama Pendidikan Militer", "type": "text", "required": True},
        ],
        "display_columns": [("Tanggal Lulus", "tanggal_lulus"), ("Nama Pendidikan", "nama_pendidikan_militer")],
        "default_sort": lambda item: (item.tanggal_lulus or datetime.min.date(), item.id or 0),
    },
    "riwayat_pendidikan": {
        "label": "Riwayat Pendidikan",
        "personil_types": {"pns"},
        "model": RiwayatPendidikan,
        "fields": [
            {"name": "tanggal_lulus", "label": "Tanggal Lulus", "type": "date", "required": False},
            {"name": "nama_pendidikan", "label": "Nama Pendidikan", "type": "text", "required": True},
        ],
        "display_columns": [("Tanggal Lulus", "tanggal_lulus"), ("Nama Pendidikan", "nama_pendidikan")],
        "default_sort": lambda item: (item.tanggal_lulus or datetime.min.date(), item.id or 0),
    },
    "bahasa_asing": {
        "label": "Bahasa Asing",
        "personil_types": {"militer", "pns"},
        "model": BahasaAsing,
        "fields": [
            {"name": "nama_bahasa", "label": "Nama Bahasa", "type": "text", "required": True},
            {
                "name": "tingkat_kemampuan",
                "label": "Tingkat Kemampuan",
                "type": "select",
                "required": True,
                "choices": [("A", "A"), ("P", "P")],
            },
        ],
        "display_columns": [("Bahasa", "nama_bahasa"), ("Tingkat", "tingkat_kemampuan")],
        "default_sort": lambda item: ((item.nama_bahasa or "").lower(), item.id or 0),
    },
    "bahasa_daerah": {
        "label": "Bahasa Daerah",
        "personil_types": {"militer", "pns"},
        "model": BahasaDaerah,
        "fields": [
            {"name": "nama_bahasa", "label": "Nama Bahasa", "type": "text", "required": True},
            {
                "name": "tingkat_kemampuan",
                "label": "Tingkat Kemampuan",
                "type": "select",
                "required": True,
                "choices": [("A", "A"), ("P", "P")],
            },
        ],
        "display_columns": [("Bahasa", "nama_bahasa"), ("Tingkat", "tingkat_kemampuan")],
        "default_sort": lambda item: ((item.nama_bahasa or "").lower(), item.id or 0),
    },
    "riwayat_pangkat": {
        "label": "Riwayat Pangkat",
        "personil_types": {"militer"},
        "model": RiwayatPangkat,
        "fields": [
            {"name": "tanggal_naik_pangkat", "label": "Tanggal Naik Pangkat", "type": "date", "required": False},
            {
                "name": "pangkat",
                "label": "Pangkat",
                "type": "select",
                "required": True,
                "choices": ALL_MILITARY_RANK_CHOICES,
            },
        ],
        "display_columns": [("Tanggal Naik Pangkat", "tanggal_naik_pangkat"), ("Pangkat", "pangkat")],
        "default_sort": lambda item: (item.tanggal_naik_pangkat or datetime.min.date(), item.id or 0),
    },
    "riwayat_golongan_pns": {
        "label": "Riwayat Golongan PNS",
        "personil_types": {"pns"},
        "model": RiwayatGolonganPns,
        "fields": [
            {"name": "tanggal_mulai_golongan", "label": "TMT Golongan", "type": "date", "required": False},
            {"name": "golongan", "label": "Golongan", "type": "text", "required": True},
            {"name": "ruang", "label": "Pangkat", "type": "text", "required": False},
        ],
        "display_columns": [
            ("TMT Golongan", "tanggal_mulai_golongan"),
            ("Golongan / Pangkat", "golongan_lengkap"),
        ],
        "default_sort": lambda item: (item.tanggal_mulai_golongan or datetime.min.date(), item.id or 0),
    },
    "riwayat_jabatan": {
        "label": "Riwayat Jabatan",
        "personil_types": {"militer", "pns"},
        "model": RiwayatJabatan,
        "fields": [
            {"name": "tanggal_mulai_jabatan", "label": "Tanggal Mulai Jabatan", "type": "date", "required": False},
            {"name": "jabatan_lengkap", "label": "Jabatan Lengkap", "type": "text", "required": True},
        ],
        "display_columns": [
            ("Tanggal Mulai", "tanggal_mulai_jabatan"),
            ("Jabatan Lengkap", "jabatan_lengkap"),
        ],
        "default_sort": lambda item: (item.tanggal_mulai_jabatan or datetime.min.date(), item.id or 0),
    },
    "riwayat_tanda_jasa": {
        "label": "Tanda Jasa",
        "personil_types": {"militer", "pns"},
        "model": RiwayatTandaJasa,
        "fields": [
            {"name": "tanggal_tanda_jasa", "label": "Tanggal Tanda Jasa", "type": "date", "required": False},
            {"name": "tanda_jasa_lengkap", "label": "Tanda Jasa Lengkap", "type": "text", "required": True},
        ],
        "display_columns": [
            ("Tanggal Tanda Jasa", "tanggal_tanda_jasa"),
            ("Tanda Jasa Lengkap", "tanda_jasa_lengkap"),
        ],
        "default_sort": lambda item: (item.tanggal_tanda_jasa or datetime.min.date(), item.id or 0),
    },
}


def create_app():
    app = Flask(__name__, instance_path=str(INSTANCE_DIR), instance_relative_config=True)
    app.config.from_object(Config)
    app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1, x_port=1)

    INSTANCE_DIR.mkdir(parents=True, exist_ok=True)
    Path(app.config["UPLOAD_FOLDER"]).mkdir(parents=True, exist_ok=True)
    _configure_logging(app)

    db.init_app(app)
    migrate.init_app(app, db)
    limiter.init_app(app)

    with app.app_context():
        _run_startup_initialization()

    register_request_context(app)
    register_context_processors(app)
    register_routes(app)
    return app


def _run_startup_initialization():
    if db.engine.url.drivername.startswith("postgresql"):
        lock_key = int(os.environ.get("STARTUP_ADVISORY_LOCK_KEY", "734301"))
        with db.engine.connect() as lock_connection:
            lock_connection.execute(text("SELECT pg_advisory_lock(:key)"), {"key": lock_key})
            try:
                _run_startup_initialization_steps()
            except Exception:
                db.session.rollback()
                raise
            finally:
                lock_connection.execute(text("SELECT pg_advisory_unlock(:key)"), {"key": lock_key})
                lock_connection.commit()
        return

    lock_file = Path(os.environ.get("STARTUP_LOCK_FILE", "/tmp/prasetyo_startup.lock"))
    lock_file.parent.mkdir(parents=True, exist_ok=True)
    with lock_file.open("a+", encoding="utf-8") as handle:
        fcntl.flock(handle.fileno(), fcntl.LOCK_EX)
        try:
            _run_startup_initialization_steps()
        finally:
            fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


def _run_startup_initialization_steps():
    db.create_all()
    _ensure_schema_updates()
    _ensure_default_master_korps()
    _ensure_default_master_satuan()
    _ensure_master_formasi_consistency()
    _ensure_default_super_admin()
    _migrate_operator_roles()
    _ensure_default_admin_scope_assignments()


def register_request_context(app):
    @app.before_request
    def load_current_user():
        user_id = session.get("user_id")
        g.current_user = db.session.get(User, user_id) if user_id else None
        if g.current_user and not g.current_user.is_active:
            session.clear()
            g.current_user = None
            flash("Akun Anda sedang nonaktif.", "warning")
            return redirect(url_for("login"))
        if g.current_user and request.endpoint not in {"static", "login", "logout"}:
            _maybe_run_due_automatic_backup()
            _maybe_flash_manual_backup_notice()
        if (
            g.current_user
            and getattr(g.current_user, "must_change_password", False)
            and request.endpoint not in {"static", "logout", "force_change_password"}
        ):
            flash("Silakan ganti password terlebih dahulu sebelum melanjutkan.", "warning")
            return redirect(url_for("force_change_password"))
        if request.method in {"POST", "PUT", "PATCH", "DELETE"}:
            _validate_csrf_token()

    @app.after_request
    def apply_security_headers(response):
        response.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
        response.headers.setdefault("X-Content-Type-Options", "nosniff")
        response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
        response.headers.setdefault(
            "Permissions-Policy",
            "camera=(), microphone=(), geolocation=()",
        )
        if request.is_secure:
            response.headers.setdefault("Strict-Transport-Security", "max-age=31536000; includeSubDomains")
        _record_audit_after_request(response)
        return response


def register_context_processors(app):
    @app.context_processor
    def inject_globals():
        current_user = _get_current_user()
        return {
            "current_user": current_user,
            "is_logged_in": current_user is not None,
            "is_super_admin": _has_role("super_admin"),
            "is_admin": _has_any_role("super_admin", "admin"),
            "is_operator_disminpers": _has_role("operator_disminpers"),
            "is_pimpinan": _has_role("pimpinan"),
            "is_user_role": _has_role("user"),
            "display_username": current_user.username if current_user else None,
            "role_label": _role_label,
            "default_admin_username": app.config["DEFAULT_SUPER_ADMIN_USERNAME"],
            "photo_url": _photo_url,
            "build_query_params": _build_query_params,
            "public_personil_pages": app.config["PUBLIC_PERSONIL_PAGES"],
            "detail_pdf_requires_login": app.config["DETAIL_PDF_REQUIRES_LOGIN"],
            "format_display_value": _format_display_value,
            "user_can_export_own_pdf": app.config["USER_CAN_EXPORT_OWN_PDF"],
            "dashboard_url": _dashboard_url_for_user(current_user),
            "sij_pending_count": _get_sij_pending_count(),
            "sij_my_pending_count": _get_sij_my_pending_count(current_user),
            "sij_status_badge_class": _sij_status_badge_class,
            "format_sij_document_number": _format_sij_document_number,
            "has_admin_permission": _has_admin_permission,
            "has_any_admin_permission": _has_any_admin_permission,
            "can_manage_status_kehadiran": _can_manage_status_kehadiran,
            "can_manage_status_khusus_personel": _can_manage_status_khusus_personel,
            "can_manage_backup_data": _can_manage_backup_data,
            "supporting_file_url": _supporting_file_url,
            "csrf_token": _get_csrf_token,
        }


def register_routes(app):
    @app.errorhandler(403)
    def handle_forbidden(_error):
        user = _get_current_user()
        if user and user.is_user and user.personil_id:
            flash("Akses ke data tersebut tidak diizinkan.", "danger")
            return redirect(url_for("my_profile"))
        if user:
            flash("Anda tidak memiliki hak akses ke halaman tersebut.", "danger")
            fallback_url = _post_login_redirect(user)
            if request.path == fallback_url:
                if user.is_admin:
                    return redirect(url_for("admin_access_info"))
                return redirect(url_for("login"))
            return redirect(fallback_url)
        flash("Silakan login terlebih dahulu.", "warning")
        return redirect(url_for("login"))

    @app.errorhandler(RequestEntityTooLarge)
    def handle_file_too_large(_error):
        flash("Upload gagal. Ukuran foto melebihi batas maksimum 2 MB.", "danger")
        return redirect(request.referrer or url_for("index"))

    @app.errorhandler(400)
    def handle_bad_request(_error):
        flash("Permintaan tidak valid atau token keamanan kedaluwarsa. Silakan coba lagi.", "warning")
        return redirect(request.referrer or url_for("dashboard_home"))

    @app.route("/login", methods=["GET", "POST"])
    @limiter.limit("5 per minute; 30 per hour")
    def login():
        current_user = _get_current_user()
        if current_user:
            flash("Anda sudah login.", "info")
            return redirect(_post_login_redirect(current_user))

        if request.method == "POST":
            username = request.form.get("username", "").strip()
            password = request.form.get("password", "")
            user = User.query.filter_by(username=username).first()

            if user and not user.is_active:
                _record_login_history(username=username, user=user, status="gagal")
                flash("Login gagal. Akun sedang nonaktif.", "danger")
                return render_template("login.html", title="Login", username=username)

            if user and check_password_hash(user.password_hash, password):
                if user.is_user and not user.personil_id:
                    _record_login_history(username=username, user=user, status="gagal")
                    flash("Login gagal. Akun user belum terhubung dengan data personil.", "danger")
                    return render_template("login.html", title="Login", username=username)

                session.clear()
                session["user_id"] = user.id
                _record_login_history(username=username, user=user, status="berhasil")
                flash("Login berhasil. Selamat datang.", "success")
                if getattr(user, "must_change_password", False):
                    return redirect(url_for("force_change_password"))
                return redirect(_get_next_url(default_url=_post_login_redirect(user)))

            _record_login_history(username=username, user=user, status="gagal")
            flash("Login gagal. Username atau password tidak valid.", "danger")
            return render_template("login.html", title="Login", username=username)

        return render_template("login.html", title="Login", username="")

    @app.route("/ganti-password", methods=["GET", "POST"])
    @login_required
    def force_change_password():
        user = _get_current_user()
        if not user:
            return redirect(url_for("login"))
        if request.method == "POST":
            new_password = request.form.get("new_password", "").strip()
            confirm_password = request.form.get("confirm_password", "").strip()
            errors = _validate_self_password_change(user, new_password, confirm_password)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return render_template("force_change_password.html", title="Ganti Password")

            user.password_hash = generate_password_hash(new_password)
            user.must_change_password = False
            user.updated_at = datetime.utcnow()
            db.session.commit()
            flash("Password berhasil diganti. Anda sudah dapat memakai aplikasi.", "success")
            return redirect(_post_login_redirect(user))

        return render_template("force_change_password.html", title="Ganti Password")

    @app.route("/logout", methods=["POST"])
    @login_required
    def logout():
        if _get_current_user():
            session.clear()
            flash("Anda telah logout.", "info")
        else:
            flash("Sesi login belum aktif.", "warning")
        return redirect(url_for("login"))

    @app.route("/dashboard")
    @login_required
    def dashboard_home():
        return redirect(_post_login_redirect(_get_current_user()))

    @app.route("/super-admin/login-history")
    @limiter.limit("30 per minute")
    @role_required("super_admin")
    def login_history_index():
        filter_data = {
            "username": request.args.get("username", "").strip(),
            "status": request.args.get("status", "").strip(),
            "tanggal_mulai": request.args.get("tanggal_mulai", "").strip(),
            "tanggal_selesai": request.args.get("tanggal_selesai", "").strip(),
        }
        query = LoginHistory.query
        if filter_data["username"]:
            query = query.filter(LoginHistory.username.ilike(f"%{filter_data['username']}%"))
        if filter_data["status"] in {"berhasil", "gagal"}:
            query = query.filter(LoginHistory.status == filter_data["status"])
        start_date = _parse_optional_date_safe(filter_data["tanggal_mulai"])
        end_date = _parse_optional_date_safe(filter_data["tanggal_selesai"])
        if start_date:
            query = query.filter(LoginHistory.login_at >= datetime.combine(start_date, datetime.min.time()))
        if end_date:
            query = query.filter(LoginHistory.login_at <= datetime.combine(end_date, datetime.max.time()))

        records = query.order_by(LoginHistory.login_at.desc(), LoginHistory.id.desc()).limit(500).all()
        return render_template(
            "login_history.html",
            title="Log History Akun",
            records=records,
            filter_data=filter_data,
            status_choices=[("berhasil", "Berhasil"), ("gagal", "Gagal")],
        )

    @app.route("/backup-data")
    @limiter.limit("30 per minute")
    @role_required("super_admin", "operator_disminpers")
    def backup_data_index():
        _ensure_backup_data_access()
        filter_data = {
            "jenis": request.args.get("jenis", "").strip(),
            "status": request.args.get("status", "").strip(),
            "tanggal_mulai": request.args.get("tanggal_mulai", "").strip(),
            "tanggal_selesai": request.args.get("tanggal_selesai", "").strip(),
        }
        query = BackupLog.query
        if filter_data["jenis"] in {"manual", "otomatis"}:
            query = query.filter(BackupLog.jenis == filter_data["jenis"])
        if filter_data["status"] in {"berhasil", "gagal"}:
            query = query.filter(BackupLog.status == filter_data["status"])
        start_date = _parse_optional_date_safe(filter_data["tanggal_mulai"])
        end_date = _parse_optional_date_safe(filter_data["tanggal_selesai"])
        if start_date:
            query = query.filter(BackupLog.created_at >= datetime.combine(start_date, datetime.min.time()))
        if end_date:
            query = query.filter(BackupLog.created_at <= datetime.combine(end_date, datetime.max.time()))

        setting = _get_backup_setting()
        return render_template(
            "backup_data.html",
            title="Backup Data",
            setting=setting,
            records=query.order_by(BackupLog.created_at.desc(), BackupLog.id.desc()).limit(500).all(),
            filter_data=filter_data,
            jenis_choices=[("manual", "Manual"), ("otomatis", "Otomatis")],
            status_choices=[("berhasil", "Berhasil"), ("gagal", "Gagal")],
            server_path_status=_validate_server_backup_path(setting.server_backup_path),
            manual_backup_notice=_get_manual_backup_notice(),
        )

    @app.route("/backup-data/manual", methods=["POST"])
    @limiter.limit("3 per hour")
    @role_required("super_admin", "operator_disminpers")
    def backup_data_manual():
        _ensure_backup_data_access()
        current_user = _get_current_user()
        try:
            filename, stream = _create_backup_archive_stream("manual", current_user)
        except Exception as exc:
            _record_backup_log(
                jenis="manual",
                status="gagal",
                user=current_user,
                error_message=str(exc),
                keterangan="Backup manual gagal dibuat.",
            )
            flash(f"Backup manual gagal dibuat: {exc}", "danger")
            return redirect(url_for("backup_data_index"))

        _record_backup_log(
            jenis="manual",
            status="berhasil",
            user=current_user,
            filename=filename,
            lokasi=filename,
            keterangan="Backup manual berhasil dibuat dan dikirim sebagai download.",
        )
        session.pop("manual_backup_notice_shown", None)
        return send_file(
            stream,
            as_attachment=True,
            download_name=filename,
            mimetype="application/zip",
        )

    @app.route("/backup-data/pengaturan", methods=["POST"])
    @limiter.limit("10 per hour")
    @role_required("super_admin", "operator_disminpers")
    def backup_data_settings_update():
        _ensure_backup_data_access()
        setting = _get_backup_setting()
        server_backup_path = request.form.get("server_backup_path", "").strip()
        automatic_enabled = request.form.get("automatic_enabled") == "1"
        path_status = _validate_server_backup_path(server_backup_path)
        if automatic_enabled and not path_status["valid"]:
            flash(path_status["message"], "warning")
            return redirect(url_for("backup_data_index"))

        setting.server_backup_path = server_backup_path or None
        setting.automatic_enabled = automatic_enabled
        setting.updated_by_user_id = _get_current_user().id
        setting.updated_at = datetime.utcnow()
        db.session.commit()
        flash("Pengaturan backup otomatis berhasil disimpan.", "success")
        return redirect(url_for("backup_data_index"))

    @app.route("/dashboard/admin/info")
    @role_required("admin")
    def admin_access_info():
        user = _get_current_user()
        return render_template(
            "admin_access_info.html",
            title="Akses Admin",
            allowed_satuan_names=sorted(_current_allowed_satuan_names(user)),
        )

    @app.route("/dashboard/super-admin")
    @role_required("super_admin")
    def dashboard_super_admin():
        users = User.query.all()
        personil_rows = Personil.query.order_by(Personil.nama.asc()).all()
        admin_accounts = [user for user in users if user.role in ADMIN_MANAGED_ROLE_CHOICES]
        summary_cards = [
            {"label": "Seluruh Akun", "value": len(users)},
            {"label": "Role Super Admin", "value": sum(1 for user in users if user.role == "super_admin")},
            {"label": "Operator Disminpers", "value": sum(1 for user in users if user.role == "operator_disminpers")},
            {"label": "Admin Satker", "value": sum(1 for user in users if user.role == "admin")},
            {"label": "Role User", "value": sum(1 for user in users if user.role == "user")},
            {"label": "Akun Aktif", "value": sum(1 for user in users if user.is_active)},
            {"label": "Akun Nonaktif", "value": sum(1 for user in users if not user.is_active)},
            {"label": "Seluruh Personil", "value": len(personil_rows)},
            {"label": "Admin Penuh", "value": sum(1 for user in admin_accounts if user.is_full_admin)},
            {"label": "Admin Terbatas", "value": sum(1 for user in admin_accounts if not user.is_full_admin)},
        ]
        return render_template(
            "dashboard_super_admin.html",
            title="Dashboard Super Admin",
            summary_cards=summary_cards,
            satuan_progress=_build_satuan_progress_snapshot(personil_rows),
        )

    @app.route("/master/korps", methods=["GET", "POST"])
    @role_required("super_admin")
    def master_korps_index():
        edit_id = request.args.get("edit_id", type=int)
        korps_edit_item = MasterKorps.query.get(edit_id) if edit_id else None
        form_data = {
            "nama_korps": korps_edit_item.nama_korps if korps_edit_item else "",
            "strata_militer": korps_edit_item.strata_militer if korps_edit_item else "Perwira",
            "is_active": "1" if (korps_edit_item.is_active if korps_edit_item else True) else "0",
            "urutan": str(korps_edit_item.urutan or 0) if korps_edit_item else "0",
        }

        if request.method == "POST":
            item_id = request.form.get("item_id", type=int)
            korps_item = MasterKorps.query.get(item_id) if item_id else None
            form_data = {
                "nama_korps": request.form.get("nama_korps", "").strip(),
                "strata_militer": request.form.get("strata_militer", "").strip(),
                "is_active": "1" if request.form.get("is_active") == "1" else "0",
                "urutan": request.form.get("urutan", "0").strip(),
            }
            errors = _validate_master_korps_form(form_data, korps_item.id if korps_item else None)
            if errors:
                for error in errors:
                    flash(error, "warning")
            else:
                if not korps_item:
                    korps_item = MasterKorps()
                    db.session.add(korps_item)
                korps_item.nama_korps = form_data["nama_korps"]
                korps_item.strata_militer = form_data["strata_militer"]
                korps_item.is_active = form_data["is_active"] == "1"
                korps_item.urutan = int(form_data["urutan"] or 0)
                korps_item.updated_at = datetime.utcnow()
                db.session.commit()
                flash("Master korps berhasil disimpan.", "success")
                return redirect(url_for("master_korps_index"))

        korps_records = MasterKorps.query.order_by(
            MasterKorps.strata_militer.asc(),
            MasterKorps.urutan.asc(),
            MasterKorps.nama_korps.asc(),
        ).all()
        return render_template(
            "master_korps.html",
            title="Master Korps",
            form_data=form_data,
            korps_edit_item=korps_edit_item,
            korps_records=korps_records,
            korps_group_choices=KORPS_MASTER_GROUP_CHOICES,
        )

    @app.route("/master/korps/<int:korps_id>/toggle", methods=["POST"])
    @role_required("super_admin")
    def master_korps_toggle(korps_id):
        korps_item = MasterKorps.query.get_or_404(korps_id)
        korps_item.is_active = not korps_item.is_active
        korps_item.updated_at = datetime.utcnow()
        db.session.commit()
        flash(
            f"Korps {korps_item.nama_korps} {'diaktifkan' if korps_item.is_active else 'dinonaktifkan'}.",
            "success",
        )
        return redirect(url_for("master_korps_index"))

    @app.route("/master/korps/<int:korps_id>/delete", methods=["POST"])
    @role_required("super_admin")
    def master_korps_delete(korps_id):
        korps_item = MasterKorps.query.get_or_404(korps_id)
        can_delete, reason = _can_delete_master_korps(korps_item)
        if not can_delete:
            flash(reason, "warning")
            return redirect(url_for("master_korps_index"))

        nama_korps = korps_item.nama_korps
        db.session.delete(korps_item)
        db.session.commit()
        flash(f"Master korps {nama_korps} berhasil dihapus.", "success")
        return redirect(url_for("master_korps_index"))

    @app.route("/master/satuan", methods=["GET", "POST"])
    @role_required("super_admin")
    def master_satuan_index():
        edit_id = request.args.get("edit_id", type=int)
        satuan_edit_item = MasterSatuan.query.get(edit_id) if edit_id else None
        form_data = {
            "nama_satuan": satuan_edit_item.nama_satuan if satuan_edit_item else "",
            "is_active": "1" if (satuan_edit_item.is_active if satuan_edit_item else True) else "0",
            "urutan": str(satuan_edit_item.urutan or 0) if satuan_edit_item else "0",
        }

        if request.method == "POST":
            item_id = request.form.get("item_id", type=int)
            satuan_item = MasterSatuan.query.get(item_id) if item_id else None
            form_data = {
                "nama_satuan": request.form.get("nama_satuan", "").strip(),
                "is_active": "1" if request.form.get("is_active") == "1" else "0",
                "urutan": request.form.get("urutan", "0").strip(),
            }
            errors = _validate_master_satuan_form(form_data, satuan_item.id if satuan_item else None)
            if errors:
                for error in errors:
                    flash(error, "warning")
            else:
                if not satuan_item:
                    satuan_item = MasterSatuan()
                    db.session.add(satuan_item)
                satuan_item.nama_satuan = form_data["nama_satuan"]
                satuan_item.is_active = form_data["is_active"] == "1"
                satuan_item.urutan = int(form_data["urutan"] or 0)
                satuan_item.updated_at = datetime.utcnow()
                db.session.commit()
                flash("Master satuan berhasil disimpan.", "success")
                return redirect(url_for("master_satuan_index"))

        satuan_records = MasterSatuan.query.order_by(
            MasterSatuan.urutan.asc(),
            MasterSatuan.nama_satuan.asc(),
        ).all()
        return render_template(
            "master_satuan.html",
            title="Master Satuan",
            form_data=form_data,
            satuan_edit_item=satuan_edit_item,
            satuan_records=satuan_records,
        )

    @app.route("/master/satuan/<int:satuan_id>/toggle", methods=["POST"])
    @role_required("super_admin")
    def master_satuan_toggle(satuan_id):
        satuan_item = MasterSatuan.query.get_or_404(satuan_id)
        satuan_item.is_active = not satuan_item.is_active
        satuan_item.updated_at = datetime.utcnow()
        db.session.commit()
        flash(
            f"Satuan {satuan_item.nama_satuan} {'diaktifkan' if satuan_item.is_active else 'dinonaktifkan'}.",
            "success",
        )
        return redirect(url_for("master_satuan_index"))

    @app.route("/master/satuan/<int:satuan_id>/delete", methods=["POST"])
    @role_required("super_admin")
    def master_satuan_delete(satuan_id):
        satuan_item = MasterSatuan.query.get_or_404(satuan_id)
        can_delete, reason = _can_delete_master_satuan(satuan_item)
        if not can_delete:
            flash(reason, "warning")
            return redirect(url_for("master_satuan_index"))

        nama_satuan = satuan_item.nama_satuan
        db.session.delete(satuan_item)
        db.session.commit()
        flash(f"Master satuan {nama_satuan} berhasil dihapus.", "success")
        return redirect(url_for("master_satuan_index"))

    @app.route("/master/jabatan-aktif", methods=["GET", "POST"])
    @role_required("super_admin", "admin")
    def master_jabatan_index():
        _ensure_admin_permission("manage_master_jabatan")
        edit_id = request.args.get("edit_id", type=int)
        jabatan_edit_item = MasterJabatanAktif.query.get(edit_id) if edit_id else None
        if jabatan_edit_item and not _admin_can_access_satuan(jabatan_edit_item.satuan.nama_satuan):
            abort(403)

        form_data = {
            "jenis_formasi": (jabatan_edit_item.jenis_formasi or "Militer") if jabatan_edit_item else "Militer",
            "nama_jabatan": jabatan_edit_item.nama_jabatan if jabatan_edit_item else "",
            "satuan_id": str(jabatan_edit_item.satuan_id) if jabatan_edit_item else "",
            "strata_jabatan": _clean_reference_value(jabatan_edit_item.strata_jabatan) if jabatan_edit_item else "",
            "pangkat_target": _clean_reference_value(jabatan_edit_item.pangkat_target) if jabatan_edit_item else "",
            "korps_target": list(jabatan_edit_item.korps_target_values) if jabatan_edit_item else [],
            "target_syardik": _clean_reference_value(jabatan_edit_item.target_syardik) if jabatan_edit_item else "",
            "golongan_target": _clean_reference_value(jabatan_edit_item.golongan_target) if jabatan_edit_item else "",
            "kelas_jabatan": str(jabatan_edit_item.kelas_jabatan) if jabatan_edit_item and jabatan_edit_item.kelas_jabatan is not None else "",
            "is_active": "1" if (jabatan_edit_item.is_active if jabatan_edit_item else True) else "0",
            "keterangan": jabatan_edit_item.keterangan if jabatan_edit_item else "",
        }

        if request.method == "POST":
            item_id = request.form.get("item_id", type=int)
            jabatan_item = MasterJabatanAktif.query.get(item_id) if item_id else None
            if jabatan_item and not _admin_can_access_satuan(jabatan_item.satuan.nama_satuan):
                abort(403)
            form_data = {
                "jenis_formasi": request.form.get("jenis_formasi", "Militer").strip(),
                "nama_jabatan": request.form.get("nama_jabatan", "").strip(),
                "satuan_id": request.form.get("satuan_id", "").strip(),
                "strata_jabatan": request.form.get("strata_jabatan", "").strip(),
                "pangkat_target": request.form.get("pangkat_target", "").strip(),
                "korps_target": _parse_korps_target_values(request.form.getlist("korps_target")),
                "target_syardik": request.form.get("target_syardik", "").strip(),
                "golongan_target": request.form.get("golongan_target", "").strip(),
                "kelas_jabatan": request.form.get("kelas_jabatan", "").strip(),
                "is_active": "1" if request.form.get("is_active") == "1" else "0",
                "keterangan": request.form.get("keterangan", "").strip(),
            }
            errors = _validate_master_jabatan_form(form_data, jabatan_item.id if jabatan_item else None)
            if errors:
                for error in errors:
                    flash(error, "warning")
            else:
                if not jabatan_item:
                    jabatan_item = MasterJabatanAktif()
                    db.session.add(jabatan_item)
                jabatan_item.jenis_formasi = form_data["jenis_formasi"]
                jabatan_item.nama_jabatan = form_data["nama_jabatan"]
                jabatan_item.satuan_id = int(form_data["satuan_id"])
                jabatan_item.strata_jabatan = form_data["strata_jabatan"] or None if form_data["jenis_formasi"] == "Militer" else None
                jabatan_item.pangkat_target = form_data["pangkat_target"] or None if form_data["jenis_formasi"] == "Militer" else None
                jabatan_item.target_syardik = form_data["target_syardik"] or None if form_data["jenis_formasi"] == "Militer" else None
                normalized_korps_targets = _normalize_korps_target_values(
                    form_data["korps_target"],
                    form_data["strata_jabatan"],
                )
                if form_data["jenis_formasi"] == "Militer" and form_data["strata_jabatan"] in FORMASI_KORPS_CHOICES_BY_STRATA:
                    _sync_master_formasi_korps_targets(
                        jabatan_item,
                        normalized_korps_targets,
                        strata_jabatan=form_data["strata_jabatan"],
                    )
                else:
                    _clear_master_formasi_korps_targets(jabatan_item)
                jabatan_item.golongan_target = form_data["golongan_target"] or None if form_data["jenis_formasi"] == "PNS" else None
                jabatan_item.kelas_jabatan = int(form_data["kelas_jabatan"]) if form_data["kelas_jabatan"] else None
                jabatan_item.is_active = form_data["is_active"] == "1"
                jabatan_item.keterangan = form_data["keterangan"] or None
                jabatan_item.updated_at = datetime.utcnow()
                db.session.commit()
                flash("Master formasi jabatan berhasil disimpan.", "success")
                return redirect(url_for("master_jabatan_index"))

        jabatan_records = _get_master_jabatan_records(include_inactive=True, restrict_for_user=True)
        satuan_options = [
            record
            for record in _get_master_satuan_records(include_inactive=False)
            if _admin_can_access_satuan(record.nama_satuan)
        ]
        return render_template(
            "master_jabatan.html",
            title="Master Formasi Jabatan",
            form_data=form_data,
            jabatan_edit_item=jabatan_edit_item,
            jabatan_records=jabatan_records,
            satuan_options=satuan_options,
            formasi_summary=_build_formasi_summary(jabatan_records),
            formasi_jenis_choices=FORMASI_JENIS_CHOICES,
            formasi_strata_choices=FORMASI_STRATA_CHOICES,
            formasi_perwira_korps_choices=FORMASI_PERWIRA_KORPS_CHOICES,
            formasi_korps_choices_by_strata=FORMASI_KORPS_CHOICES_BY_STRATA,
            military_rank_choices=ALL_MILITARY_RANK_CHOICES,
            pns_golongan_choices=PNS_GOLONGAN_CHOICES,
            military_kj_suggestions=MILITARY_KJ_SUGGESTIONS,
            pns_kj_suggestions=PNS_KJ_SUGGESTIONS,
            syardik_choices=FORMASI_SYARDIK_CHOICES,
        )

    @app.route("/master/jabatan-aktif/<int:jabatan_id>/toggle", methods=["POST"])
    @role_required("super_admin", "admin")
    def master_jabatan_toggle(jabatan_id):
        _ensure_admin_permission("manage_master_jabatan")
        jabatan_item = MasterJabatanAktif.query.get_or_404(jabatan_id)
        if not _admin_can_access_satuan(jabatan_item.satuan.nama_satuan):
            abort(403)
        jabatan_item.is_active = not jabatan_item.is_active
        jabatan_item.updated_at = datetime.utcnow()
        db.session.commit()
        flash(
            f"Formasi jabatan {jabatan_item.nama_jabatan} {'diaktifkan' if jabatan_item.is_active else 'dinonaktifkan'}.",
            "success",
        )
        return redirect(url_for("master_jabatan_index"))

    @app.route("/master/jabatan-aktif/<int:jabatan_id>/delete", methods=["POST"])
    @role_required("super_admin")
    def master_jabatan_delete(jabatan_id):
        jabatan_item = MasterJabatanAktif.query.get_or_404(jabatan_id)
        can_delete, reason = _can_delete_master_formasi(jabatan_item)
        if not can_delete:
            flash(reason, "warning")
            return redirect(url_for("master_jabatan_index"))

        nama_jabatan = jabatan_item.nama_jabatan
        db.session.delete(jabatan_item)
        db.session.commit()
        flash(f"Master formasi jabatan {nama_jabatan} berhasil dihapus.", "success")
        return redirect(url_for("master_jabatan_index"))

    @app.route("/dashboard/admin")
    @role_required("admin")
    def dashboard_admin():
        _ensure_admin_permission("view_dashboard")
        personil_rows = _filtered_personil_query("", "").order_by(Personil.nama.asc()).all()
        total_personil = len(personil_rows)
        current_user = _get_current_user()
        allowed_satuan_names = None if (current_user.is_super_admin or current_user.is_full_admin) else _current_allowed_satuan_names(current_user)

        if _is_special_operator_admin(current_user):
            return render_template(
                "dashboard_admin_personnel.html",
                title=_special_operator_dashboard_title(current_user),
                total_personil=total_personil,
                sij_pending_count=_get_sij_pending_count(),
                personnel_dashboard=_build_personnel_control_dashboard_data(
                    personil_rows,
                    allowed_satuan_names=allowed_satuan_names,
                ),
            )

        return render_template(
            "dashboard_admin.html",
            title="Dashboard Admin Satker",
            total_personil=total_personil,
            sij_pending_count=_get_sij_pending_count(),
            operational_dashboard=_build_admin_operational_dashboard_data(
                personil_rows,
                allowed_satuan_names=allowed_satuan_names,
            ),
        )

    @app.route("/dashboard/user")
    @role_required("user")
    def dashboard_user():
        user = _get_current_user()
        personil = _get_current_personil_for_user()
        return render_template(
            "dashboard_user.html",
            title="Dashboard User",
            personil=personil,
            account_user=user,
        )

    @app.route("/dashboard/pimpinan")
    @role_required("super_admin", "pimpinan")
    def dashboard_pimpinan():
        personil_rows = Personil.query.order_by(Personil.nama.asc()).all()
        return render_template(
            "dashboard_pimpinan.html",
            title="Dashboard Pimpinan",
            pimpinan_dashboard=_build_pimpinan_dashboard_data(personil_rows),
        )

    @app.route("/pimpinan/jabatan-kosong")
    @role_required("super_admin", "pimpinan")
    def pimpinan_jabatan_kosong():
        filter_data = _get_pimpinan_formasi_filter_data()
        rows = _get_pimpinan_jabatan_kosong_rows(filter_data)
        return render_template(
            "pimpinan_jabatan_kosong.html",
            title="Jabatan Kosong",
            rows=rows,
            filter_data=filter_data,
            satuan_options=_to_choice_pairs(_get_satuan_options()),
            pangkat_choices=_to_choice_pairs(_get_pangkat_choices()),
            golongan_choices=_to_choice_pairs(PNS_GOLONGAN_CHOICES),
            strata_choices=_to_choice_pairs(FORMASI_STRATA_CHOICES),
            jenis_formasi_choices=_to_choice_pairs(FORMASI_JENIS_CHOICES),
            korps_choices_by_strata=FORMASI_KORPS_CHOICES_BY_STRATA,
        )

    @app.route("/pimpinan/formasi/<int:formasi_id>")
    @role_required("super_admin", "pimpinan")
    def pimpinan_formasi_detail(formasi_id):
        formasi_item = MasterJabatanAktif.query.get_or_404(formasi_id)
        return render_template(
            "pimpinan_formasi_detail.html",
            title="Detail Formasi Jabatan",
            formasi_item=formasi_item,
        )

    @app.route("/pimpinan/jabatan-kosong/export/<string:export_format>")
    @limiter.limit("10 per hour")
    @role_required("super_admin", "pimpinan")
    def pimpinan_jabatan_kosong_export(export_format):
        filter_data = _get_pimpinan_formasi_filter_data()
        rows = _get_pimpinan_jabatan_kosong_rows(filter_data)
        if not rows:
            flash("Tidak ada data jabatan kosong yang bisa diexport untuk filter saat ini.", "warning")
            return redirect(url_for("pimpinan_jabatan_kosong", **_build_pimpinan_formasi_filter_params(filter_data)))
        if export_format == "csv":
            return _export_formasi_csv(rows, filename="jabatan_kosong_export.csv")
        if export_format == "xlsx":
            return _export_formasi_excel(rows, filename="jabatan_kosong_export.xlsx")
        flash("Format export tidak dikenal.", "danger")
        return redirect(url_for("pimpinan_jabatan_kosong", **_build_pimpinan_formasi_filter_params(filter_data)))

    @app.route("/pimpinan/personel")
    @role_required("super_admin", "pimpinan")
    def pimpinan_personel_index():
        filter_data = _get_pimpinan_personil_filter_data()
        rows = _get_pimpinan_personil_rows(filter_data)
        return render_template(
            "pimpinan_personel.html",
            title="Data Personel",
            rows=rows,
            filter_data=filter_data,
            satuan_options=_to_choice_pairs(_get_satuan_options()),
            pangkat_choices=_to_choice_pairs(_get_pangkat_choices()),
            golongan_choices=_to_choice_pairs(PNS_GOLONGAN_CHOICES),
            strata_choices=_to_choice_pairs(MILITARY_GROUP_CHOICES[1:]),
            korps_options=_get_korps_option_entries(),
            lama_penempatan_modes=_to_choice_pairs(PIMPINAN_LAMA_PENEMPATAN_MODES),
        )

    @app.route("/pimpinan/personel/export/<string:export_format>")
    @limiter.limit("10 per hour")
    @role_required("super_admin", "pimpinan")
    def pimpinan_personel_export(export_format):
        filter_data = _get_pimpinan_personil_filter_data()
        rows = _get_pimpinan_personil_rows(filter_data)
        if not rows:
            flash("Tidak ada data personel yang bisa diexport untuk filter saat ini.", "warning")
            return redirect(url_for("pimpinan_personel_index", **_build_pimpinan_personil_filter_params(filter_data)))
        if export_format == "csv":
            return _export_csv(rows)
        if export_format == "xlsx":
            return _export_excel(rows)
        if export_format == "pdf":
            return _export_pdf(rows)
        flash("Format export tidak dikenal.", "danger")
        return redirect(url_for("pimpinan_personel_index", **_build_pimpinan_personil_filter_params(filter_data)))

    @app.route("/pimpinan/kandidat-penempatan")
    @role_required("super_admin", "pimpinan")
    def pimpinan_kandidat_penempatan():
        selected_formasi_id = request.args.get("formasi_id", type=int)
        only_available = request.args.get("hanya_tersedia", "1") != "0"
        vacancy_rows = _get_pimpinan_jabatan_kosong_rows({"is_kosong": True})
        selected_formasi = next((item for item in vacancy_rows if item.id == selected_formasi_id), None)
        candidate_rows = _get_pimpinan_candidate_rows(selected_formasi, only_available=only_available)
        return render_template(
            "pimpinan_kandidat_penempatan.html",
            title="Kandidat Penempatan",
            vacancy_rows=vacancy_rows,
            selected_formasi=selected_formasi,
            candidate_rows=candidate_rows,
            only_available=only_available,
        )

    @app.route("/status-kehadiran", methods=["GET", "POST"])
    @role_required("super_admin", "admin")
    def status_kehadiran_index():
        if not _can_manage_status_kehadiran():
            abort(403)

        edit_id = request.args.get("edit_id", type=int)
        status_edit_item = StatusKehadiran.query.get(edit_id) if edit_id else None
        form_data = _status_kehadiran_to_form_data(status_edit_item)

        if request.method == "POST":
            item_id = request.form.get("item_id", type=int)
            current_item = StatusKehadiran.query.get(item_id) if item_id else None
            form_data = {
                "personil_id": request.form.get("personil_id", "").strip(),
                "jenis_status": request.form.get("jenis_status", "").strip(),
                "tanggal_mulai": request.form.get("tanggal_mulai", "").strip(),
                "tanggal_selesai": request.form.get("tanggal_selesai", "").strip(),
                "keterangan": request.form.get("keterangan", "").strip(),
                "lampiran": request.files.get("lampiran"),
            }
            errors = _validate_status_kehadiran_form(form_data, current_item=current_item)
            if errors:
                for error in errors:
                    flash(error, "warning")
                status_edit_item = current_item
            else:
                old_file = current_item.lampiran_filename if current_item else None
                try:
                    data = _build_status_kehadiran_data(form_data, current_item=current_item)
                    if current_item:
                        for key, value in data.items():
                            setattr(current_item, key, value)
                        flash("Status kehadiran berhasil diperbarui.", "success")
                    else:
                        current_item = StatusKehadiran(**data)
                        db.session.add(current_item)
                        flash("Status kehadiran berhasil ditambahkan.", "success")
                    db.session.commit()
                except OSError:
                    db.session.rollback()
                    flash("Upload lampiran status kehadiran gagal diproses.", "danger")
                    status_edit_item = current_item
                else:
                    if old_file and current_item.lampiran_filename and old_file != current_item.lampiran_filename:
                        _delete_uploaded_file(old_file)
                    return redirect(url_for("status_kehadiran_index"))

        return render_template(
            "status_kehadiran.html",
            title="Status Sakit / Izin / Cuti",
            form_data=form_data,
            status_edit_item=status_edit_item,
            status_records=_get_status_kehadiran_records(),
            personil_options=_get_status_kehadiran_personil_options(),
            status_choices=STATUS_KEHADIRAN_CHOICES,
            status_badge_class=_status_kehadiran_badge_class,
        )

    @app.route("/status-kehadiran/<int:status_id>/hapus", methods=["POST"])
    @role_required("super_admin", "admin")
    def delete_status_kehadiran(status_id):
        if not _can_manage_status_kehadiran():
            abort(403)
        record = StatusKehadiran.query.get_or_404(status_id)
        old_file = record.lampiran_filename
        db.session.delete(record)
        db.session.commit()
        if old_file:
            _delete_uploaded_file(old_file)
        flash("Status kehadiran berhasil dihapus.", "success")
        return redirect(url_for("status_kehadiran_index"))

    @app.route("/penugasan-khusus", methods=["GET", "POST"])
    @role_required("super_admin", "operator_disminpers")
    def penugasan_khusus_index():
        _ensure_penugasan_khusus_access()

        edit_id = request.args.get("edit_id", type=int)
        penugasan_edit_item = PenugasanKhusus.query.get(edit_id) if edit_id else None
        if penugasan_edit_item:
            _ensure_personil_access(penugasan_edit_item.personil)
        form_data = _penugasan_khusus_to_form_data(penugasan_edit_item)

        if request.method == "POST":
            item_id = request.form.get("item_id", type=int)
            current_item = PenugasanKhusus.query.get(item_id) if item_id else None
            if current_item:
                _ensure_personil_access(current_item.personil)
            form_data = {
                "personil_id": request.form.get("personil_id", "").strip(),
                "jenis_penugasan": request.form.get("jenis_penugasan", "").strip(),
                "tanggal_mulai": request.form.get("tanggal_mulai", "").strip(),
                "tanggal_selesai": request.form.get("tanggal_selesai", "").strip(),
                "keterangan": request.form.get("keterangan", "").strip(),
                "lampiran": request.files.get("lampiran"),
            }
            errors = _validate_penugasan_khusus_form(form_data, current_item=current_item)
            if errors:
                for error in errors:
                    flash(error, "warning")
                penugasan_edit_item = current_item
            else:
                old_file = current_item.lampiran_filename if current_item else None
                try:
                    data = _build_penugasan_khusus_data(form_data, current_item=current_item)
                    if current_item:
                        for key, value in data.items():
                            setattr(current_item, key, value)
                        flash("Penugasan khusus berhasil diperbarui.", "success")
                    else:
                        current_item = PenugasanKhusus(**data)
                        db.session.add(current_item)
                        flash("Penugasan khusus berhasil ditambahkan.", "success")
                    db.session.commit()
                except OSError:
                    db.session.rollback()
                    flash("Upload lampiran penugasan khusus gagal diproses.", "danger")
                    penugasan_edit_item = current_item
                else:
                    if old_file and current_item.lampiran_filename and old_file != current_item.lampiran_filename:
                        _delete_uploaded_file(old_file)
                    return redirect(url_for("penugasan_khusus_index"))

        return render_template(
            "penugasan_khusus.html",
            title="Penugasan Khusus",
            form_data=form_data,
            penugasan_edit_item=penugasan_edit_item,
            penugasan_records=_get_penugasan_khusus_records(),
            personil_options=_get_manageable_personil_select_options(
                include_personil_id=penugasan_edit_item.personil_id if penugasan_edit_item else None
            ),
            jenis_penugasan_choices=JENIS_PENUGASAN_KHUSUS_CHOICES,
            penugasan_badge_class=_penugasan_khusus_badge_class,
        )

    @app.route("/penugasan-khusus/<int:penugasan_id>/hapus", methods=["POST"])
    @role_required("super_admin", "operator_disminpers")
    def delete_penugasan_khusus(penugasan_id):
        _ensure_penugasan_khusus_access()
        record = PenugasanKhusus.query.get_or_404(penugasan_id)
        _ensure_personil_access(record.personil)
        old_file = record.lampiran_filename
        db.session.delete(record)
        db.session.commit()
        if old_file:
            _delete_uploaded_file(old_file)
        flash("Penugasan khusus berhasil dihapus.", "success")
        return redirect(url_for("penugasan_khusus_index"))

    @app.route("/status-khusus-personel", methods=["GET", "POST"])
    @role_required("operator_disminpers")
    def status_khusus_personel_index():
        _ensure_status_khusus_personel_access()

        edit_id = request.args.get("edit_id", type=int)
        status_khusus_edit_item = StatusKhususPersonel.query.get(edit_id) if edit_id else None
        if status_khusus_edit_item:
            _ensure_personil_access(status_khusus_edit_item.personil)
        form_data = _status_khusus_personel_to_form_data(status_khusus_edit_item)

        if request.method == "POST":
            item_id = request.form.get("item_id", type=int)
            current_item = StatusKhususPersonel.query.get(item_id) if item_id else None
            if current_item:
                _ensure_personil_access(current_item.personil)
            form_data = {
                "personil_id": request.form.get("personil_id", "").strip(),
                "jenis_status": request.form.get("jenis_status", "").strip(),
                "tanggal_mulai": request.form.get("tanggal_mulai", "").strip(),
                "tanggal_selesai": request.form.get("tanggal_selesai", "").strip(),
                "keterangan": request.form.get("keterangan", "").strip(),
                "lampiran": request.files.get("lampiran"),
            }
            errors = _validate_status_khusus_personel_form(form_data, current_item=current_item)
            if errors:
                for error in errors:
                    flash(error, "warning")
                status_khusus_edit_item = current_item
            else:
                old_file = current_item.lampiran_filename if current_item else None
                try:
                    data = _build_status_khusus_personel_data(form_data, current_item=current_item)
                    if current_item:
                        for key, value in data.items():
                            setattr(current_item, key, value)
                        flash("Status khusus personel berhasil diperbarui.", "success")
                    else:
                        current_item = StatusKhususPersonel(**data)
                        db.session.add(current_item)
                        flash("Status khusus personel berhasil ditambahkan.", "success")
                    db.session.commit()
                except OSError:
                    db.session.rollback()
                    flash("Upload lampiran status khusus personel gagal diproses.", "danger")
                    status_khusus_edit_item = current_item
                else:
                    if old_file and current_item.lampiran_filename and old_file != current_item.lampiran_filename:
                        _delete_uploaded_file(old_file)
                    return redirect(url_for("status_khusus_personel_index"))

        return render_template(
            "status_khusus_personel.html",
            title="Status Khusus Personel",
            form_data=form_data,
            status_khusus_edit_item=status_khusus_edit_item,
            status_khusus_records=_get_status_khusus_personel_records(),
            personil_options=_get_manageable_personil_select_options(
                include_personil_id=status_khusus_edit_item.personil_id if status_khusus_edit_item else None
            ),
            jenis_status_choices=STATUS_KHUSUS_PERSONEL_CHOICES,
            status_khusus_badge_class=_status_khusus_personel_badge_class,
        )

    @app.route("/status-khusus-personel/<int:status_id>/hapus", methods=["POST"])
    @role_required("operator_disminpers")
    def delete_status_khusus_personel(status_id):
        _ensure_status_khusus_personel_access()
        record = StatusKhususPersonel.query.get_or_404(status_id)
        _ensure_personil_access(record.personil)
        old_file = record.lampiran_filename
        db.session.delete(record)
        db.session.commit()
        if old_file:
            _delete_uploaded_file(old_file)
        flash("Status khusus personel berhasil dihapus.", "success")
        return redirect(url_for("status_khusus_personel_index"))

    @app.route("/surat-izin-jalan/buat", methods=["GET", "POST"])
    @role_required("user")
    def sij_create():
        user = _get_current_user()
        if not _can_user_create_sij(user):
            abort(403)
        personil = _get_current_personil_for_user()
        if not personil:
            flash("Akun Anda belum terhubung dengan data personil.", "warning")
            return redirect(url_for("dashboard_user"))

        if request.method == "POST":
            form_data = _get_sij_form_data()
            errors = _validate_sij_form(form_data, is_admin=False)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return render_template(
                    "sij_form.html",
                    title="Buat Pengajuan Surat Izin Jalan",
                    form_data=form_data,
                    personil=personil,
                    is_admin_view=False,
                    signatory_choices=SIJ_SIGNATORY_CHOICES,
                    sij_status_choices=SIJ_STATUS_CHOICES,
                )

            try:
                sij_data = _build_sij_data(form_data, user=user, personil=personil, is_admin=False)
                pengajuan = PengajuanSuratIzinJalan(**sij_data)
                db.session.add(pengajuan)
                db.session.commit()
            except OSError:
                db.session.rollback()
                flash("Upload buku permohonan gagal diproses.", "danger")
                return render_template(
                    "sij_form.html",
                    title="Buat Pengajuan Surat Izin Jalan",
                    form_data=form_data,
                    personil=personil,
                    is_admin_view=False,
                    signatory_choices=SIJ_SIGNATORY_CHOICES,
                    sij_status_choices=SIJ_STATUS_CHOICES,
                )

            flash("Pengajuan Surat Izin Jalan berhasil dikirim.", "success")
            return redirect(url_for("sij_my_detail", pengajuan_id=pengajuan.id))

        return render_template(
            "sij_form.html",
            title="Buat Pengajuan Surat Izin Jalan",
            form_data=_get_initial_sij_form_data(user, personil),
            personil=personil,
            is_admin_view=False,
            signatory_choices=SIJ_SIGNATORY_CHOICES,
            sij_status_choices=SIJ_STATUS_CHOICES,
        )

    @app.route("/surat-izin-jalan/saya")
    @role_required("user")
    def sij_my_index():
        user = _get_current_user()
        records = (
            PengajuanSuratIzinJalan.query.filter_by(user_id=user.id)
            .order_by(PengajuanSuratIzinJalan.created_at.desc(), PengajuanSuratIzinJalan.id.desc())
            .all()
        )
        return render_template(
            "sij_index.html",
            title="Pengajuan Surat Izin Jalan Saya",
            records=records,
            is_admin_view=False,
            active_status="",
            status_options=SIJ_STATUS_CHOICES,
        )

    @app.route("/surat-izin-jalan/saya/<int:pengajuan_id>")
    @role_required("user")
    def sij_my_detail(pengajuan_id):
        record = PengajuanSuratIzinJalan.query.get_or_404(pengajuan_id)
        _ensure_sij_access(record)
        return render_template(
            "sij_detail.html",
            title="Detail Pengajuan Surat Izin Jalan",
            record=record,
            is_admin_view=False,
            signatory_choices=SIJ_SIGNATORY_CHOICES,
            sij_status_choices=SIJ_STATUS_CHOICES,
            lampiran_url=url_for("sij_download_attachment", pengajuan_id=record.id) if record.buku_permohonan_filename else None,
            final_document_url=url_for("sij_download_final", pengajuan_id=record.id) if _can_download_sij_final(record) else None,
        )

    @app.route("/surat-izin-jalan")
    @role_required("super_admin", "admin")
    def sij_admin_index():
        _ensure_sij_admin_module_access()
        selected_status = request.args.get("status", "").strip()
        query = PengajuanSuratIzinJalan.query
        if selected_status and selected_status in SIJ_STATUS_CHOICES:
            query = query.filter_by(status=selected_status)
        records = query.order_by(
            PengajuanSuratIzinJalan.created_at.desc(),
            PengajuanSuratIzinJalan.id.desc(),
        ).all()
        return render_template(
            "sij_index.html",
            title="Pengajuan Surat Izin Jalan",
            records=records,
            is_admin_view=True,
            active_status=selected_status,
            status_options=SIJ_STATUS_CHOICES,
        )

    @app.route("/surat-izin-jalan/<int:pengajuan_id>")
    @role_required("super_admin", "admin")
    def sij_admin_detail(pengajuan_id):
        _ensure_sij_admin_module_access()
        record = PengajuanSuratIzinJalan.query.get_or_404(pengajuan_id)
        return render_template(
            "sij_detail.html",
            title="Review Pengajuan Surat Izin Jalan",
            record=record,
            is_admin_view=True,
            can_admin_review_sij=_can_admin_review_sij(),
            can_admin_approve_sij=_can_admin_approve_sij(),
            signatory_choices=SIJ_SIGNATORY_CHOICES,
            sij_status_choices=SIJ_STATUS_CHOICES,
            lampiran_url=url_for("sij_download_attachment", pengajuan_id=record.id) if record.buku_permohonan_filename else None,
            generated_document_url=url_for("sij_export_docx", pengajuan_id=record.id) if _can_download_sij_document(record, current_user=_get_current_user()) else None,
            final_document_url=url_for("sij_download_final", pengajuan_id=record.id) if _can_download_sij_final(record, current_user=_get_current_user()) else None,
        )

    @app.route("/surat-izin-jalan/<int:pengajuan_id>/review", methods=["POST"])
    @role_required("super_admin", "admin")
    def sij_admin_review(pengajuan_id):
        _ensure_sij_admin_module_access()
        record = PengajuanSuratIzinJalan.query.get_or_404(pengajuan_id)
        old_file = record.buku_permohonan_filename
        old_final_file = record.sij_final_filename
        form_data = _get_sij_form_data()
        _ensure_sij_review_access(form_data.get("status", "").strip())
        errors = _validate_sij_form(form_data, is_admin=True, current_record=record)
        if errors:
            for error in errors:
                flash(error, "warning")
            return render_template(
                "sij_detail.html",
                title="Review Pengajuan Surat Izin Jalan",
                record=record,
                form_data=form_data,
                is_admin_view=True,
                can_admin_review_sij=_can_admin_review_sij(),
                can_admin_approve_sij=_can_admin_approve_sij(),
                signatory_choices=SIJ_SIGNATORY_CHOICES,
                sij_status_choices=SIJ_STATUS_CHOICES,
                lampiran_url=url_for("sij_download_attachment", pengajuan_id=record.id) if record.buku_permohonan_filename else None,
                generated_document_url=url_for("sij_export_docx", pengajuan_id=record.id) if _can_download_sij_document(record, current_user=_get_current_user()) else None,
                final_document_url=url_for("sij_download_final", pengajuan_id=record.id) if _can_download_sij_final(record, current_user=_get_current_user()) else None,
            )

        try:
            data = _build_sij_data(form_data, current_record=record, user=record.user, personil=record.personil, is_admin=True)
            for key, value in data.items():
                setattr(record, key, value)
            if record.status in {"Disetujui", "Menunggu Upload SIJ Final", "Selesai"} and not record.nomor_surat:
                record.nomor_surat = _generate_default_sij_number(record)
            record.updated_at = datetime.utcnow()
            db.session.commit()
        except OSError:
            db.session.rollback()
            flash("Upload dokumen SIJ gagal diproses.", "danger")
            return render_template(
                "sij_detail.html",
                title="Review Pengajuan Surat Izin Jalan",
                record=record,
                form_data=form_data,
                is_admin_view=True,
                can_admin_review_sij=_can_admin_review_sij(),
                can_admin_approve_sij=_can_admin_approve_sij(),
                signatory_choices=SIJ_SIGNATORY_CHOICES,
                sij_status_choices=SIJ_STATUS_CHOICES,
                lampiran_url=url_for("sij_download_attachment", pengajuan_id=record.id) if record.buku_permohonan_filename else None,
                generated_document_url=url_for("sij_export_docx", pengajuan_id=record.id) if _can_download_sij_document(record, current_user=_get_current_user()) else None,
                final_document_url=url_for("sij_download_final", pengajuan_id=record.id) if _can_download_sij_final(record, current_user=_get_current_user()) else None,
            )

        if old_file and record.buku_permohonan_filename and old_file != record.buku_permohonan_filename:
            old_path = _uploaded_sij_file_path(old_file)
            if old_path and old_path.exists():
                old_path.unlink()
        if old_final_file and old_final_file != record.sij_final_filename:
            old_final_path = _uploaded_sij_final_file_path(old_final_file)
            if old_final_path and old_final_path.exists():
                old_final_path.unlink()

        flash("Pengajuan Surat Izin Jalan berhasil diperbarui.", "success")
        return redirect(url_for("sij_admin_detail", pengajuan_id=record.id))

    @app.route("/surat-izin-jalan/<int:pengajuan_id>/hapus", methods=["POST"])
    @role_required("super_admin")
    def sij_delete(pengajuan_id):
        record = PengajuanSuratIzinJalan.query.get_or_404(pengajuan_id)
        attachment_path = _uploaded_sij_file_path(record.buku_permohonan_filename)
        final_document_path = _uploaded_sij_final_file_path(record.sij_final_filename)
        db.session.delete(record)
        db.session.commit()

        if attachment_path and attachment_path.exists():
            attachment_path.unlink()
        if final_document_path and final_document_path.exists():
            final_document_path.unlink()

        flash("Pengajuan Surat Izin Jalan berhasil dihapus permanen oleh Super Admin.", "success")
        return redirect(url_for("sij_admin_index"))

    @app.route("/surat-izin-jalan/<int:pengajuan_id>/lampiran")
    @login_required
    def sij_download_attachment(pengajuan_id):
        record = PengajuanSuratIzinJalan.query.get_or_404(pengajuan_id)
        _ensure_sij_access(record)
        file_path = _uploaded_sij_file_path(record.buku_permohonan_filename)
        if not file_path or not file_path.exists():
            flash("Lampiran buku permohonan tidak ditemukan.", "warning")
            return redirect(_sij_detail_redirect(record))
        return send_file(file_path, as_attachment=False, download_name=file_path.name)

    @app.route("/surat-izin-jalan/<int:pengajuan_id>/docx")
    @login_required
    def sij_export_docx(pengajuan_id):
        record = PengajuanSuratIzinJalan.query.get_or_404(pengajuan_id)
        _ensure_sij_access(record)
        if not _can_download_sij_document(record):
            abort(403)
        return _export_sij_docx(record)

    @app.route("/surat-izin-jalan/<int:pengajuan_id>/final")
    @login_required
    def sij_download_final(pengajuan_id):
        record = PengajuanSuratIzinJalan.query.get_or_404(pengajuan_id)
        _ensure_sij_access(record)
        if not _can_download_sij_final(record):
            abort(403)
        file_path = _uploaded_sij_final_file_path(record.sij_final_filename)
        if not file_path or not file_path.exists():
            flash("File SIJ final belum tersedia.", "warning")
            return redirect(_sij_detail_redirect(record))
        return send_file(file_path, as_attachment=True, download_name=file_path.name)

    @app.route("/uploads/<path:filename>")
    @limiter.limit("120 per minute")
    @login_required
    def uploaded_file(filename):
        safe_filename = secure_filename(filename)
        if not safe_filename or safe_filename != filename:
            abort(404)
        if not _can_access_uploaded_filename(safe_filename):
            abort(403)
        file_path = _uploaded_file_path(safe_filename)
        if not file_path or not file_path.exists():
            abort(404)
        return send_file(file_path, as_attachment=False, download_name=safe_filename)

    @app.route("/")
    @limiter.limit("60 per minute")
    @public_or_login_required
    def index():
        current_user = _get_current_user()
        if current_user and current_user.is_user:
            if not current_user.personil_id:
                session.clear()
                flash("Akun user belum terhubung dengan data personil.", "warning")
                return redirect(url_for("login"))
            return redirect(url_for("dashboard_user"))
        if current_user and current_user.is_pimpinan:
            return redirect(url_for("pimpinan_personel_index"))
        if current_user and current_user.is_admin and not _has_admin_permission("view_personil", current_user):
            abort(403)

        query, satuan = _get_filter_values()
        page = request.args.get("page", default=1, type=int)
        personil_query = _filtered_personil_query(query, satuan)
        pagination = personil_query.order_by(Personil.nama.asc()).paginate(
            page=page,
            per_page=current_app.config["PERSONIL_PER_PAGE"],
            error_out=False,
        )

        return render_template(
            "index.html",
            title="Daftar Personil",
            personil=pagination.items,
            pagination=pagination,
            query=query,
            selected_satuan=satuan,
            satuan_options=_get_satuan_options(),
        )

    @app.route("/personil/tambah", methods=["GET", "POST"])
    @role_required("super_admin", "admin")
    def tambah_personil():
        _ensure_admin_permission("add_personil")
        active_tab = "identitas"
        if request.method == "POST":
            form_data = _get_form_data()
            errors = _validate_form(form_data)

            if errors:
                for error in errors:
                    flash(error, "warning")
                return _render_personil_workspace(
                    personil=None,
                    title="Tambah Personil",
                    form_data=form_data,
                    active_tab=active_tab,
                    is_create_mode=True,
                )

            try:
                personil = Personil(**_build_personil_data(form_data))
                db.session.add(personil)
                db.session.flush()
                _sync_personil_formasi_assignment(personil, form_data.get("formasi_jabatan_id"))
                korps_warning_message = _get_formasi_korps_warning_message(
                    personil,
                    _get_formasi_record(form_data.get("formasi_jabatan_id")),
                )
                db.session.commit()
            except ValueError as error:
                db.session.rollback()
                flash(str(error), "warning")
                return _render_personil_workspace(
                    personil=None,
                    title="Tambah Personil",
                    form_data=form_data,
                    active_tab=active_tab,
                    is_create_mode=True,
                )
            except OSError:
                db.session.rollback()
                flash("Upload gagal. File foto tidak dapat disimpan.", "danger")
                return _render_personil_workspace(
                    personil=None,
                    title="Tambah Personil",
                    form_data=form_data,
                    active_tab=active_tab,
                    is_create_mode=True,
                )

            flash("Personil berhasil dibuat. Tab riwayat sekarang aktif dan siap dilengkapi.", "success")
            if korps_warning_message:
                flash(korps_warning_message, "warning")
            next_tab = "riwayat_karier_penghargaan"
            return redirect(url_for("edit_personil", personil_id=personil.id, tab=next_tab))

        return _render_personil_workspace(
            personil=None,
            title="Tambah Personil",
            form_data=_empty_personil_form_data(),
            active_tab=active_tab,
            is_create_mode=True,
        )

    @app.route("/personil/<int:personil_id>")
    @public_or_login_required
    def detail_personil(personil_id):
        personil = Personil.query.get_or_404(personil_id)
        if _get_current_user():
            _ensure_personil_access(personil)
        return render_template(
            "detail.html",
            title="Detail Personil",
            personil=personil,
            relation_sections=_build_relation_sections(personil),
            status_kesehatan=personil.status_kesehatan_aktif,
            status_kehadiran_aktif=personil.status_kehadiran_aktif,
            status_khusus_aktif=personil.status_khusus_aktif,
            status_khusus_records=personil.status_khusus_records,
            penugasan_khusus_records=personil.penugasan_khusus_records,
            recent_samapta_records=_get_recent_samapta_records(personil),
            hidden_samapta_count=_get_hidden_samapta_count(personil),
            show_samapta=personil.is_militer,
        )

    @app.route("/personil/<int:personil_id>/export-pdf")
    @limiter.limit("20 per hour")
    @detail_pdf_required
    def export_detail_personil_pdf(personil_id):
        personil = Personil.query.get_or_404(personil_id)
        if _get_current_user():
            _ensure_personil_access(personil)
            if _get_current_user().is_admin:
                _ensure_admin_permission("export_documents")

        try:
            return _export_detail_personil_pdf(personil)
        except Exception:
            flash("Export PDF detail personil gagal diproses.", "danger")
            return redirect(url_for("detail_personil", personil_id=personil.id))

    @app.route("/personil/<int:personil_id>/edit", methods=["GET", "POST"])
    @role_required("super_admin", "admin")
    def edit_personil(personil_id):
        personil = Personil.query.get_or_404(personil_id)
        _ensure_personil_access(personil)
        _ensure_admin_permission("edit_personil")
        active_tab = _normalize_edit_tab(request.values.get("tab"), personil.jenis_personil)
        relation_edits = {}
        samapta_edit_item = None

        edit_relation = request.args.get("edit_relation", "").strip()
        edit_item_id = request.args.get("edit_item", type=int)
        if edit_relation in RELATION_CONFIG and _relation_available_for_personil_type(edit_relation, personil.jenis_personil) and edit_item_id:
            relation_edits[edit_relation] = RELATION_CONFIG[edit_relation]["model"].query.filter_by(
                id=edit_item_id,
                personil_id=personil.id,
            ).first_or_404()
        elif active_tab == "riwayat_samapta" and personil.is_militer and edit_item_id:
            samapta_edit_item = RiwayatSamapta.query.filter_by(id=edit_item_id, personil_id=personil.id).first_or_404()

        if request.method == "POST":
            form_data = _get_form_data()
            errors = _validate_form(form_data, personil.id)

            if errors:
                for error in errors:
                    flash(error, "warning")
                return _render_personil_workspace(
                    personil,
                    title="Edit Personil",
                    form_data=form_data,
                    active_tab="identitas",
                    relation_edits=relation_edits,
                    samapta_edit_item=samapta_edit_item,
                )

            try:
                data = _build_personil_data(form_data, current_personil=personil)
                for key, value in data.items():
                    setattr(personil, key, value)
                db.session.flush()
                _sync_personil_formasi_assignment(personil, form_data.get("formasi_jabatan_id"))
                korps_warning_message = _get_formasi_korps_warning_message(
                    personil,
                    _get_formasi_record(form_data.get("formasi_jabatan_id")),
                )
                db.session.commit()
            except ValueError as error:
                db.session.rollback()
                flash(str(error), "warning")
                return _render_personil_workspace(
                    personil,
                    title="Edit Personil",
                    form_data=form_data,
                    active_tab="identitas",
                    relation_edits=relation_edits,
                    samapta_edit_item=samapta_edit_item,
                )
            except OSError:
                db.session.rollback()
                flash("Upload gagal. File foto tidak dapat disimpan.", "danger")
                return _render_personil_workspace(
                    personil,
                    title="Edit Personil",
                    form_data=form_data,
                    active_tab="identitas",
                    relation_edits=relation_edits,
                    samapta_edit_item=samapta_edit_item,
                )

            flash("Data personil berhasil diperbarui.", "success")
            if korps_warning_message:
                flash(korps_warning_message, "warning")
            return redirect(url_for("edit_personil", personil_id=personil.id, tab="identitas"))

        return _render_personil_workspace(
            personil,
            title="Edit Personil",
            active_tab=active_tab,
            relation_edits=relation_edits,
            samapta_edit_item=samapta_edit_item,
        )

    @app.route("/personil/<int:personil_id>/hapus", methods=["POST"])
    @role_required("super_admin", "admin")
    def hapus_personil(personil_id):
        personil = Personil.query.get_or_404(personil_id)
        _ensure_personil_access(personil)
        _ensure_admin_permission("delete_personil")
        if personil.formasi_jabatan:
            personil.formasi_jabatan.personil_id = None
            personil.formasi_jabatan.updated_at = datetime.utcnow()
        old_photo_path = _uploaded_photo_path(personil.foto_filename)
        old_health_file_path = _uploaded_supporting_file_path(
            personil.status_kesehatan.hasil_kesehatan_filename if personil.status_kesehatan else None
        )

        db.session.delete(personil)
        db.session.commit()

        if old_photo_path and old_photo_path.exists():
            old_photo_path.unlink()
        if old_health_file_path and old_health_file_path.exists():
            old_health_file_path.unlink()

        flash("Personil berhasil dihapus.", "success")
        return redirect(url_for("index"))

    @app.route("/personil/export/<string:export_format>")
    @limiter.limit("10 per hour")
    @role_required("super_admin", "admin")
    def export_personil(export_format):
        _ensure_admin_permission("export_documents")
        query, satuan = _get_filter_values()
        rows = _filtered_personil_query(query, satuan).order_by(Personil.nama.asc()).all()

        if not rows:
            flash("Tidak ada data yang bisa diexport untuk filter saat ini.", "warning")
            return redirect(url_for("index", **_current_filter_params()))

        if export_format == "csv":
            return _export_csv(rows)
        if export_format == "xlsx":
            return _export_excel(rows)
        if export_format == "pdf":
            return _export_pdf(rows)

        flash("Format export tidak dikenal.", "danger")
        return redirect(url_for("index", **_current_filter_params()))

    @app.route("/personil/<int:personil_id>/<string:relation_key>", methods=["GET", "POST"])
    @role_required("super_admin", "admin")
    def manage_personil_relation(personil_id, relation_key):
        personil = Personil.query.get_or_404(personil_id)
        _ensure_personil_access(personil)
        _ensure_admin_permission("manage_relations")
        relation_config = _get_relation_config(relation_key, personil)
        if not _relation_available_for_personil_type(relation_key, personil.jenis_personil):
            abort(404)
        edit_id = request.args.get("edit", type=int)
        edit_item = None

        if request.method == "GET":
            params = {"tab": relation_key}
            if edit_id:
                params["edit_relation"] = relation_key
                params["edit_item"] = edit_id
            return redirect(url_for("edit_personil", personil_id=personil.id, **params))

        if edit_id:
            edit_item = relation_config["model"].query.filter_by(id=edit_id, personil_id=personil.id).first_or_404()

        if request.method == "POST":
            form_data = _get_relation_form_data(relation_config)
            item_id = request.form.get("item_id", type=int)
            current_item = None

            if item_id:
                current_item = relation_config["model"].query.filter_by(id=item_id, personil_id=personil.id).first_or_404()

            errors = _validate_relation_form(relation_config, form_data, relation_key=relation_key, personil=personil)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return _render_personil_workspace(
                    personil,
                    title="Edit Personil",
                    active_tab=relation_key,
                    relation_forms={relation_key: form_data},
                    relation_edits={relation_key: current_item or edit_item},
                )

            old_uploaded_files = {
                field["name"]: getattr(current_item, field["name"], None)
                for field in relation_config["fields"]
                if field["type"] == "file" and current_item
            }

            try:
                data = _coerce_relation_form_data(relation_config, form_data, current_item=current_item)
                if current_item:
                    for key, value in data.items():
                        setattr(current_item, key, value)
                    flash(f"{relation_config['label']} berhasil diperbarui.", "success")
                else:
                    current_item = relation_config["model"](personil_id=personil.id, **data)
                    db.session.add(current_item)
                    flash(f"{relation_config['label']} berhasil ditambahkan.", "success")

                if relation_key == "riwayat_jabatan":
                    _sync_personil_position_fields(personil)
                elif relation_key == "riwayat_pangkat":
                    _sync_personil_rank_fields(personil)

                db.session.commit()
            except OSError:
                db.session.rollback()
                flash("Upload lampiran gagal diproses.", "danger")
                return _render_personil_workspace(
                    personil,
                    title="Edit Personil",
                    active_tab=relation_key,
                    relation_forms={relation_key: form_data},
                    relation_edits={relation_key: current_item or edit_item},
                )

            for field in relation_config["fields"]:
                if field["type"] != "file":
                    continue
                old_file = old_uploaded_files.get(field["name"])
                new_file = getattr(current_item, field["name"], None)
                if old_file and new_file and old_file != new_file:
                    _delete_uploaded_file(old_file)

            return redirect(url_for("edit_personil", personil_id=personil.id, tab=relation_key))

    @app.route("/personil/<int:personil_id>/<string:relation_key>/<int:item_id>/hapus", methods=["POST"])
    @role_required("super_admin", "admin")
    def delete_personil_relation(personil_id, relation_key, item_id):
        personil = Personil.query.get_or_404(personil_id)
        _ensure_personil_access(personil)
        _ensure_admin_permission("manage_relations")
        relation_config = _get_relation_config(relation_key, personil)
        if not _relation_available_for_personil_type(relation_key, personil.jenis_personil):
            abort(404)
        item = relation_config["model"].query.filter_by(id=item_id, personil_id=personil.id).first_or_404()
        old_files = [
            getattr(item, field["name"])
            for field in relation_config["fields"]
            if field["type"] == "file" and getattr(item, field["name"], None)
        ]

        db.session.delete(item)
        db.session.flush()
        if relation_key == "riwayat_jabatan":
            _sync_personil_position_fields(personil)
        elif relation_key == "riwayat_pangkat":
            _sync_personil_rank_fields(personil)
        db.session.commit()
        for filename in old_files:
            _delete_uploaded_file(filename)
        flash(f"{relation_config['label']} berhasil dihapus.", "success")
        return redirect(url_for("edit_personil", personil_id=personil.id, tab=relation_key))

    @app.route("/personil/<int:personil_id>/status-kesehatan", methods=["POST"])
    @role_required("super_admin", "admin")
    def manage_status_kesehatan(personil_id):
        personil = Personil.query.get_or_404(personil_id)
        _ensure_personil_access(personil)
        _ensure_admin_permission("manage_relations")
        form_data = _get_status_kesehatan_form_data()
        errors = _validate_status_kesehatan_form(form_data)

        if errors:
            for error in errors:
                flash(error, "warning")
            return _render_personil_workspace(
                personil,
                title="Edit Personil",
                active_tab="status_kesehatan",
                status_kesehatan_form=form_data,
            )

        current_status = personil.status_kesehatan or StatusKesehatan(personil_id=personil.id)
        old_file = current_status.hasil_kesehatan_filename

        try:
            data = _build_status_kesehatan_data(form_data, current_status)
            for key, value in data.items():
                setattr(current_status, key, value)
            current_status.updated_at = datetime.utcnow()
            if current_status.id is None:
                db.session.add(current_status)
            db.session.commit()
        except OSError:
            db.session.rollback()
            flash("Upload file hasil kesehatan gagal diproses.", "danger")
            return _render_personil_workspace(
                personil,
                title="Edit Personil",
                active_tab="status_kesehatan",
                status_kesehatan_form=form_data,
            )

        new_file = current_status.hasil_kesehatan_filename
        if old_file and ((form_data.get("remove_file") == "1" and not new_file) or (new_file and new_file != old_file)):
            old_path = _uploaded_supporting_file_path(old_file)
            if old_path and old_path.exists():
                old_path.unlink()

        flash("Status kesehatan berhasil diperbarui.", "success")
        return redirect(url_for("edit_personil", personil_id=personil.id, tab="status_kesehatan"))

    @app.route("/personil/<int:personil_id>/riwayat-samapta", methods=["POST"])
    @role_required("super_admin", "admin")
    def manage_riwayat_samapta(personil_id):
        personil = Personil.query.get_or_404(personil_id)
        _ensure_personil_access(personil)
        _ensure_admin_permission("manage_relations")
        if not personil.is_militer:
            abort(404)
        form_data = _get_samapta_form_data()
        item_id = request.form.get("item_id", type=int)
        current_item = None

        if item_id:
            current_item = RiwayatSamapta.query.filter_by(id=item_id, personil_id=personil.id).first_or_404()

        errors = _validate_samapta_form(form_data)
        if errors:
            for error in errors:
                flash(error, "warning")
            return _render_personil_workspace(
                personil,
                title="Edit Personil",
                active_tab="riwayat_samapta",
                samapta_form=form_data,
                samapta_edit_item=current_item,
            )

        data = _build_samapta_data(form_data)
        if current_item:
            for key, value in data.items():
                setattr(current_item, key, value)
            flash("Riwayat samapta berhasil diperbarui.", "success")
        else:
            db.session.add(RiwayatSamapta(personil_id=personil.id, **data))
            flash("Riwayat samapta berhasil ditambahkan.", "success")

        db.session.commit()
        return redirect(url_for("edit_personil", personil_id=personil.id, tab="riwayat_samapta"))

    @app.route("/personil/<int:personil_id>/riwayat-samapta/<int:item_id>/hapus", methods=["POST"])
    @role_required("super_admin", "admin")
    def delete_riwayat_samapta(personil_id, item_id):
        personil = Personil.query.get_or_404(personil_id)
        if not personil.is_militer:
            abort(404)
        item = RiwayatSamapta.query.filter_by(id=item_id, personil_id=personil.id).first_or_404()
        db.session.delete(item)
        db.session.commit()
        flash("Riwayat samapta berhasil dihapus.", "success")
        return redirect(url_for("edit_personil", personil_id=personil.id, tab="riwayat_samapta"))

    @app.route("/profil-saya")
    @login_required
    def my_profile():
        user = _get_current_user()
        if user and user.is_user:
            if not user.personil_id:
                session.clear()
                flash("Akun user belum terhubung dengan data personil.", "warning")
                return redirect(url_for("login"))
            personil = _get_current_personil_for_user()
            if not personil:
                flash("Data personil yang terhubung ke akun Anda tidak ditemukan.", "warning")
                return redirect(url_for("dashboard_user"))
            return redirect(url_for("detail_personil", personil_id=personil.id))
        return redirect(_post_login_redirect(user))

    @app.route("/akun-user")
    @role_required("super_admin", "admin")
    def user_account_index():
        _ensure_user_account_management_access()
        user_accounts = _get_manageable_user_accounts()
        summary = {
            "total": len(user_accounts),
            "aktif": sum(1 for account in user_accounts if account.is_active),
            "nonaktif": sum(1 for account in user_accounts if not account.is_active),
        }
        return render_template(
            "user_accounts/index.html",
            title="Manajemen User",
            user_accounts=user_accounts,
            user_summary=summary,
            can_delete_permanently=_can_delete_user_permanently(),
        )

    @app.route("/akun-user/tambah", methods=["GET", "POST"])
    @role_required("super_admin", "admin")
    def user_account_create():
        _ensure_user_account_management_access()
        personil_options = _get_manageable_personil_options()
        if request.method == "POST":
            form_data = _get_user_account_form_data()
            personil = db.session.get(Personil, form_data["personil_id"]) if form_data["personil_id"] else None
            errors = _validate_automatic_user_account_personil(personil)
            if personil and _get_current_user() and _get_current_user().is_admin and not _get_current_user().is_super_admin and not _admin_can_access_satuan(personil.satuan):
                errors.append("Anda tidak memiliki akses untuk membuat akun user pada satuan tersebut.")
            if errors:
                for error in errors:
                    flash(error, "warning")
                return render_template(
                    "user_accounts/form.html",
                    title="Tambah Akun User",
                    form_data=form_data,
                    personil_options=personil_options,
                    user_account=None,
                )

            user_account, action = _create_or_activate_automatic_user_account(personil, is_active=form_data["is_active"])
            db.session.commit()
            flash(f"Akun user berhasil {'diaktifkan ulang' if action == 'reactivated' else 'dibuat'} dengan login ID {user_account.username}.", "success")
            return redirect(url_for("user_account_index"))

        return render_template(
            "user_accounts/form.html",
            title="Tambah Akun User",
            form_data={"is_active": "1", "personil_id": ""},
            personil_options=personil_options,
            user_account=None,
        )

    @app.route("/akun-user/<int:user_id>/edit", methods=["GET", "POST"])
    @role_required("super_admin", "admin")
    def user_account_edit(user_id):
        _ensure_user_account_management_access()
        user_account = User.query.get_or_404(user_id)
        _ensure_manageable_user_account(user_account)
        personil_options = _get_manageable_personil_options(include_personil_id=user_account.personil_id)
        if request.method == "POST":
            form_data = _get_user_account_form_data()
            errors = _validate_user_account_form(form_data, creating=False, current_user_account=user_account)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return render_template(
                    "user_accounts/form.html",
                    title="Edit Akun User",
                    form_data=form_data,
                    personil_options=personil_options,
                    user_account=user_account,
                )

            user_account.is_active = form_data["is_active"]
            user_account.personil_id = form_data["personil_id"]
            if user_account.personil:
                user_account.username = _personil_login_id(user_account.personil) or user_account.username
            user_account.updated_at = datetime.utcnow()
            db.session.commit()
            flash("Akun user berhasil diperbarui.", "success")
            return redirect(url_for("user_account_index"))

        return render_template(
            "user_accounts/form.html",
            title="Edit Akun User",
            form_data=_user_account_to_form_data(user_account),
            personil_options=personil_options,
            user_account=user_account,
        )

    @app.route("/akun-user/<int:user_id>/reset-password", methods=["POST"])
    @role_required("super_admin", "admin")
    def user_account_reset_password(user_id):
        _ensure_user_account_management_access()
        user_account = User.query.get_or_404(user_id)
        _ensure_manageable_user_account(user_account)
        if not user_account.personil:
            flash("Akun user belum terhubung dengan personil.", "warning")
            return redirect(url_for("user_account_index"))
        default_password = _personil_default_password(user_account.personil)
        if not default_password:
            flash("Tanggal lahir personil belum tersedia, reset password tidak dapat dilakukan.", "warning")
            return redirect(url_for("user_account_index"))
        user_account.username = _personil_login_id(user_account.personil) or user_account.username
        user_account.password_hash = generate_password_hash(default_password)
        user_account.must_change_password = True
        user_account.updated_at = datetime.utcnow()
        db.session.commit()
        flash("Password akun user berhasil direset ke tanggal lahir dan wajib diganti saat login.", "success")
        return redirect(url_for("user_account_index"))

    @app.route("/akun-user/<int:user_id>/toggle-active", methods=["POST"])
    @role_required("super_admin", "admin")
    def user_account_toggle_active(user_id):
        _ensure_user_account_management_access()
        user_account = User.query.get_or_404(user_id)
        _ensure_manageable_user_account(user_account)
        if not user_account.is_active:
            errors = _validate_automatic_user_account_personil(user_account.personil, current_user_account=user_account, allow_reactivate=False)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return redirect(url_for("user_account_index"))
            user_account.username = _personil_login_id(user_account.personil) or user_account.username
        user_account.is_active = not user_account.is_active
        user_account.updated_at = datetime.utcnow()
        db.session.commit()
        flash("Status akun user berhasil diperbarui.", "success")
        return redirect(url_for("user_account_index"))

    @app.route("/akun-user/<int:user_id>/hapus", methods=["POST"])
    @role_required("super_admin", "admin")
    def user_account_delete(user_id):
        _ensure_user_account_management_access()
        if not _can_delete_user_permanently():
            abort(403)
        user_account = User.query.get_or_404(user_id)
        _ensure_manageable_user_account(user_account)
        db.session.delete(user_account)
        db.session.commit()
        flash("Akun user berhasil dihapus permanen.", "success")
        return redirect(url_for("user_account_index"))

    @app.route("/akun")
    @role_required("super_admin")
    def user_index():
        users = User.query.order_by(User.username.asc()).all()
        admin_accounts = [user for user in users if user.role in ADMIN_MANAGED_ROLE_CHOICES]
        other_accounts = [user for user in users if user.role not in ADMIN_MANAGED_ROLE_CHOICES]
        admin_summary = {
            "total": len(admin_accounts),
            "aktif": sum(1 for user in admin_accounts if user.is_active),
            "nonaktif": sum(1 for user in admin_accounts if not user.is_active),
            "penuh": sum(1 for user in admin_accounts if user.is_full_admin),
            "terbatas": sum(1 for user in admin_accounts if not user.is_full_admin),
            "operator_pusat": sum(1 for user in admin_accounts if user.role in OPERATOR_ROLE_CHOICES),
            "admin_satker": sum(1 for user in admin_accounts if user.role == "admin"),
        }
        return render_template(
            "users/index.html",
            title="Manajemen Operator dan Admin",
            users=users,
            admin_accounts=admin_accounts,
            other_accounts=other_accounts,
            admin_summary=admin_summary,
        )

    @app.route("/akun/tambah", methods=["GET", "POST"])
    @role_required("super_admin")
    def user_create():
        personil_options = Personil.query.order_by(Personil.nama.asc()).all()
        allowed_satuan_options = _get_master_satuan_records(include_inactive=True)
        if request.method == "POST":
            form_data = _get_user_form_data()
            errors = _validate_user_form(form_data, creating=True)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return render_template(
                    "users/form.html",
                    title="Tambah Akun Operator / Admin / User",
                    form_data=form_data,
                    personil_options=personil_options,
                    user_account=None,
                    role_choices=USER_ROLE_CHOICES,
                    allowed_satuan_options=allowed_satuan_options,
                    admin_permission_choices=ADMIN_PERMISSION_CHOICES,
                )

            if form_data["role"] == "user":
                personil = db.session.get(Personil, form_data["personil_id"])
                user = User(
                    username=_personil_login_id(personil),
                    password_hash=generate_password_hash(_personil_default_password(personil)),
                    role="user",
                    is_active=form_data["is_active"],
                    personil_id=personil.id,
                    must_change_password=True,
                    is_full_admin=False,
                    admin_permissions="",
                )
            else:
                user = User(
                    username=form_data["username"],
                    password_hash=generate_password_hash(form_data["password"]),
                    role=form_data["role"],
                    is_active=form_data["is_active"],
                    personil_id=form_data["personil_id"],
                    is_full_admin=form_data["is_full_admin"] if _is_admin_managed_role_value(form_data["role"]) else False,
                    admin_permissions=",".join(form_data["admin_permissions"]) if _is_admin_managed_role_value(form_data["role"]) else "",
                )
            db.session.add(user)
            db.session.flush()
            if _is_admin_managed_role_value(user.role):
                _sync_user_allowed_satuan_links(user, form_data["allowed_satuan_ids"])
            db.session.commit()
            flash("Akun berhasil dibuat.", "success")
            return redirect(url_for("user_index"))

        return render_template(
            "users/form.html",
            title="Tambah Akun Operator / Admin / User",
            form_data={"role": "user", "is_active": "1"},
            personil_options=personil_options,
            user_account=None,
            role_choices=USER_ROLE_CHOICES,
            allowed_satuan_options=allowed_satuan_options,
            admin_permission_choices=ADMIN_PERMISSION_CHOICES,
        )

    @app.route("/akun/<int:user_id>/edit", methods=["GET", "POST"])
    @role_required("super_admin")
    def user_edit(user_id):
        user_account = User.query.get_or_404(user_id)
        personil_options = Personil.query.order_by(Personil.nama.asc()).all()
        allowed_satuan_options = _get_master_satuan_records(include_inactive=True)
        if request.method == "POST":
            form_data = _get_user_form_data()
            errors = _validate_user_form(form_data, creating=False, current_user_account=user_account)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return render_template(
                    "users/form.html",
                    title="Pengaturan Hak Akses Operator / Admin",
                    form_data=form_data,
                    personil_options=personil_options,
                    user_account=user_account,
                    role_choices=USER_ROLE_CHOICES,
                    allowed_satuan_options=allowed_satuan_options,
                    admin_permission_choices=ADMIN_PERMISSION_CHOICES,
                )

            previous_role = user_account.role
            user_account.role = form_data["role"]
            user_account.is_active = form_data["is_active"]
            user_account.personil_id = form_data["personil_id"]
            if form_data["role"] == "user":
                personil = db.session.get(Personil, form_data["personil_id"])
                user_account.username = _personil_login_id(personil)
                if previous_role != "user":
                    user_account.password_hash = generate_password_hash(_personil_default_password(personil))
                    user_account.must_change_password = True
                user_account.is_full_admin = False
                user_account.admin_permissions = ""
            else:
                user_account.username = form_data["username"]
                user_account.must_change_password = False
                user_account.is_full_admin = form_data["is_full_admin"] if _is_admin_managed_role_value(form_data["role"]) else False
                user_account.admin_permissions = ",".join(form_data["admin_permissions"]) if _is_admin_managed_role_value(form_data["role"]) else ""
            if _is_admin_managed_role_value(user_account.role):
                _sync_user_allowed_satuan_links(user_account, form_data["allowed_satuan_ids"])
            else:
                _sync_user_allowed_satuan_links(user_account, [])
            user_account.updated_at = datetime.utcnow()
            db.session.commit()
            flash("Akun berhasil diperbarui.", "success")
            return redirect(url_for("user_index"))

        return render_template(
            "users/form.html",
            title="Pengaturan Hak Akses Operator / Admin",
            form_data=_user_to_form_data(user_account),
            personil_options=personil_options,
            user_account=user_account,
            role_choices=USER_ROLE_CHOICES,
            allowed_satuan_options=allowed_satuan_options,
            admin_permission_choices=ADMIN_PERMISSION_CHOICES,
        )

    @app.route("/akun/<int:user_id>/reset-password", methods=["POST"])
    @role_required("super_admin")
    def user_reset_password(user_id):
        user_account = User.query.get_or_404(user_id)
        if user_account.role == "user":
            if not user_account.personil:
                flash("Akun user belum terhubung dengan personil.", "warning")
                return redirect(url_for("user_index"))
            default_password = _personil_default_password(user_account.personil)
            if not default_password:
                flash("Tanggal lahir personil belum tersedia, reset password tidak dapat dilakukan.", "warning")
                return redirect(url_for("user_index"))
            user_account.username = _personil_login_id(user_account.personil) or user_account.username
            user_account.password_hash = generate_password_hash(default_password)
            user_account.must_change_password = True
            user_account.updated_at = datetime.utcnow()
            db.session.commit()
            flash("Password akun user berhasil direset ke tanggal lahir dan wajib diganti saat login.", "success")
            return redirect(url_for("user_index"))

        new_password = request.form.get("new_password", "").strip()
        if len(new_password) < PASSWORD_MIN_LENGTH:
            flash(f"Password baru minimal {PASSWORD_MIN_LENGTH} karakter.", "warning")
            return redirect(url_for("user_index"))
        user_account.password_hash = generate_password_hash(new_password)
        user_account.must_change_password = False
        user_account.updated_at = datetime.utcnow()
        db.session.commit()
        flash("Password akun berhasil direset.", "success")
        return redirect(url_for("user_index"))

    @app.route("/akun/<int:user_id>/toggle-active", methods=["POST"])
    @role_required("super_admin")
    def user_toggle_active(user_id):
        user_account = User.query.get_or_404(user_id)
        if user_account.id == session.get("user_id") and user_account.is_active:
            flash("Anda tidak dapat menonaktifkan akun yang sedang dipakai login.", "warning")
            return redirect(url_for("user_index"))
        if user_account.role == "user" and not user_account.is_active:
            errors = _validate_automatic_user_account_personil(user_account.personil, current_user_account=user_account, allow_reactivate=False)
            if errors:
                for error in errors:
                    flash(error, "warning")
                return redirect(url_for("user_index"))
            user_account.username = _personil_login_id(user_account.personil) or user_account.username
        user_account.is_active = not user_account.is_active
        user_account.updated_at = datetime.utcnow()
        db.session.commit()
        flash("Status akun berhasil diperbarui.", "success")
        return redirect(url_for("user_index"))

    @app.route("/akun/<int:user_id>/hapus", methods=["POST"])
    @role_required("super_admin")
    def user_delete(user_id):
        user_account = User.query.get_or_404(user_id)
        can_delete, reason = _can_delete_super_admin_managed_account(user_account)
        if not can_delete:
            flash(reason, "warning")
            return redirect(url_for("user_index"))

        for link in list(user_account.allowed_satuan_links):
            db.session.delete(link)

        username = user_account.username
        db.session.delete(user_account)
        db.session.commit()
        flash(f"Akun {username} berhasil dihapus.", "success")
        return redirect(url_for("user_index"))


def login_required(view_func):
    @wraps(view_func)
    def wrapped_view(*args, **kwargs):
        if not _get_current_user():
            flash("Silakan login terlebih dahulu.", "warning")
            return redirect(url_for("login", next=request.url))
        return view_func(*args, **kwargs)

    return wrapped_view


def role_required(*roles):
    def decorator(view_func):
        @wraps(view_func)
        def wrapped_view(*args, **kwargs):
            if not _get_current_user():
                flash("Silakan login terlebih dahulu.", "warning")
                return redirect(url_for("login", next=request.url))
            if not _has_any_role(*roles):
                abort(403)
            return view_func(*args, **kwargs)

        return wrapped_view

    return decorator


def public_or_login_required(view_func):
    @wraps(view_func)
    def wrapped_view(*args, **kwargs):
        if current_app.config["PUBLIC_PERSONIL_PAGES"] or _get_current_user():
            return view_func(*args, **kwargs)
        flash("Silakan login terlebih dahulu untuk melihat data personil.", "info")
        return redirect(url_for("login", next=request.url))

    return wrapped_view


def detail_pdf_required(view_func):
    @wraps(view_func)
    def wrapped_view(*args, **kwargs):
        user = _get_current_user()
        if current_app.config["DETAIL_PDF_REQUIRES_LOGIN"] and not user:
            flash("Silakan login untuk export PDF detail personil.", "warning")
            return redirect(url_for("login", next=request.url))
        if user and user.is_user and not current_app.config["USER_CAN_EXPORT_OWN_PDF"]:
            abort(403)
        return view_func(*args, **kwargs)

    return wrapped_view


def _get_current_user():
    return getattr(g, "current_user", None)


def _has_role(role):
    user = _get_current_user()
    return bool(user and _role_matches(user.role, role))


def _has_any_role(*roles):
    user = _get_current_user()
    return bool(user and any(_role_matches(user.role, role) for role in roles))


def _role_matches(actual_role, expected_role):
    if expected_role == "admin":
        return actual_role in ADMIN_MANAGED_ROLE_CHOICES
    return actual_role == expected_role


def _is_admin_managed_role_value(role_value):
    return role_value in ADMIN_MANAGED_ROLE_CHOICES


def _role_label(role_value):
    return USER_ROLE_LABELS.get(role_value, (role_value or "-").replace("_", " ").title())


def _allowed_admin_permission_keys():
    return {key for key, _label in ADMIN_PERMISSION_CHOICES}


def _normalize_admin_permissions(raw_value):
    if isinstance(raw_value, str):
        values = [item.strip() for item in raw_value.split(",")]
    else:
        values = [str(item).strip() for item in (raw_value or [])]
    return [item for item in values if item in _allowed_admin_permission_keys()]


def _current_admin_permission_set(user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin:
        return set()
    if active_user.is_super_admin or active_user.is_full_admin:
        return _allowed_admin_permission_keys()
    return active_user.permission_set


def _has_admin_permission(permission_key, user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin:
        return False
    if active_user.is_super_admin or active_user.is_full_admin:
        return True
    return permission_key in _current_admin_permission_set(active_user)


def _has_any_admin_permission(*permission_keys, user=None):
    active_user = user or _get_current_user()
    return any(_has_admin_permission(permission_key, user=active_user) for permission_key in permission_keys)


def _ensure_admin_permission(permission_key):
    if not _has_admin_permission(permission_key):
        abort(403)


def _ensure_any_admin_permission(*permission_keys):
    if not _has_any_admin_permission(*permission_keys):
        abort(403)


def _can_manage_status_kehadiran(user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin:
        return False
    if active_user.is_super_admin:
        return True
    return getattr(active_user, "is_operator_disminpers", False)


def _can_manage_status_khusus_personel(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and getattr(active_user, "is_operator_disminpers", False))


def _ensure_status_khusus_personel_access(user=None):
    if not _can_manage_status_khusus_personel(user):
        abort(403)


def _can_manage_backup_data(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and (active_user.is_super_admin or getattr(active_user, "is_operator_disminpers", False)))


def _ensure_backup_data_access(user=None):
    if not _can_manage_backup_data(user):
        abort(403)


def _current_allowed_satuan_names(user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin:
        return set()
    if active_user.is_super_admin or active_user.is_full_admin:
        return {entry["value"] for entry in _get_satuan_option_entries()}
    return {
        link.satuan.nama_satuan
        for link in active_user.allowed_satuan_links
        if link.satuan and link.satuan.nama_satuan
    }


def _admin_can_access_satuan(satuan_name, user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin:
        return False
    if active_user.is_super_admin or active_user.is_full_admin:
        return True
    if not satuan_name:
        return False
    return satuan_name in _current_allowed_satuan_names(active_user)


def _is_admin_logged_in():
    return _has_any_role("super_admin", "admin")


def _is_user_self_only():
    return _has_role("user")


def _get_current_personil_for_user():
    user = _get_current_user()
    if not user or not user.is_user:
        return None
    if not user.personil_id:
        return None
    if user.personil and user.personil.id == user.personil_id:
        return user.personil
    return db.session.get(Personil, user.personil_id)


def _ensure_personil_access(personil):
    user = _get_current_user()
    if not user:
        abort(403)
    if user.is_super_admin:
        return
    if getattr(user, "is_pimpinan", False):
        return
    if user.is_admin:
        if not _has_admin_permission("view_personil", user=user):
            abort(403)
        if not _admin_can_access_satuan(personil.satuan, user=user):
            abort(403)
        return
    if not user.personil_id or user.personil_id != personil.id:
        abort(403)


def _get_sij_pending_count():
    user = _get_current_user()
    if not user or not user.is_admin:
        return 0
    if not _has_any_admin_permission("view_sij", "process_sij", "approve_sij", user=user):
        return 0
    return PengajuanSuratIzinJalan.query.filter(PengajuanSuratIzinJalan.status.in_(tuple(SIJ_PENDING_STATUSES))).count()


def _get_sij_my_pending_count(user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_user:
        return 0
    return (
        PengajuanSuratIzinJalan.query.filter_by(user_id=active_user.id)
        .filter(PengajuanSuratIzinJalan.status.in_(("Diajukan", "Diproses")))
        .count()
    )


def _sij_status_badge_class(status):
    return {
        "Diajukan": "warning",
        "Diproses": "info",
        "Disetujui": "success",
        "Ditolak": "danger",
        "Menunggu Upload SIJ Final": "secondary",
        "Selesai": "primary",
    }.get(status, "secondary")


def _ensure_sij_access(record):
    user = _get_current_user()
    if not user:
        abort(403)
    if user.is_super_admin:
        return
    if user.is_admin:
        _ensure_any_admin_permission(*SIJ_ADMIN_PERMISSION_KEYS)
        return
    if not user.is_user or record.user_id != user.id:
        abort(403)


def _can_download_sij_document(record, current_user=None):
    user = current_user or _get_current_user()
    if record.status not in {"Disetujui", "Menunggu Upload SIJ Final", "Selesai"}:
        return False
    if user and user.is_super_admin:
        return True
    if user and user.is_admin:
        return _has_admin_permission("generate_sij_document", user=user)
    return False


def _can_download_sij_final(record, current_user=None):
    user = current_user or _get_current_user()
    if user and user.is_super_admin:
        return True
    if user and user.is_admin:
        return _has_any_admin_permission(*SIJ_ADMIN_PERMISSION_KEYS, user=user)
    if user and user.is_user and record.user_id == user.id:
        return bool(record.sij_final_filename and record.status == "Selesai")
    return False


def _ensure_sij_admin_module_access():
    _ensure_any_admin_permission(*SIJ_ADMIN_PERMISSION_KEYS)


def _ensure_sij_review_access(target_status=None):
    _ensure_any_admin_permission("process_sij", "approve_sij")
    if target_status in {"Disetujui", "Ditolak", "Menunggu Upload SIJ Final", "Selesai"}:
        _ensure_admin_permission("approve_sij")
    elif target_status in {"Diajukan", "Diproses", ""}:
        _ensure_any_admin_permission("process_sij", "approve_sij")


def _can_admin_access_sij_module(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and active_user.is_admin and _has_any_admin_permission(*SIJ_ADMIN_PERMISSION_KEYS, user=active_user))


def _can_admin_review_sij(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and active_user.is_admin and _has_any_admin_permission("process_sij", "approve_sij", user=active_user))


def _can_admin_approve_sij(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and active_user.is_admin and _has_admin_permission("approve_sij", user=active_user))


def _can_admin_generate_sij(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and active_user.is_admin and _has_admin_permission("generate_sij_document", user=active_user))


def _can_delete_sij(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and active_user.is_super_admin)


def _can_user_create_sij(user=None):
    active_user = user or _get_current_user()
    if not active_user:
        return False
    if active_user.is_user:
        return True
    return False


def _sij_detail_redirect(record):
    user = _get_current_user()
    if user and user.is_admin:
        return url_for("sij_admin_detail", pengajuan_id=record.id)
    return url_for("sij_my_detail", pengajuan_id=record.id)


def _compose_sij_pangkat_nrp(personil):
    if not personil:
        return ""
    pangkat = personil.pangkat_aktif if personil.pangkat_aktif != "-" else ""
    identifier = personil.primary_identifier if personil.primary_identifier != "-" else ""
    return " / ".join(part for part in [pangkat, identifier] if part) or "-"


def _compose_sij_jabatan_kesatuan(personil):
    if not personil:
        return ""
    return " / ".join(part for part in [personil.jabatan_aktif, personil.satuan or "-"] if part and part != "-") or "-"


def _get_initial_sij_form_data(user, personil):
    return {
        "nama": personil.nama if personil else user.username,
        "pangkat_nrp": _compose_sij_pangkat_nrp(personil),
        "jabatan_kesatuan": _compose_sij_jabatan_kesatuan(personil),
        "pengikut": "",
        "pergi_dari": "Sorong",
        "tempat_tujuan": "",
        "keperluan": "",
        "kendaraan": "",
        "berangkat_tanggal": "",
        "kembali_tanggal": "",
        "catatan": "",
        "jabatan_penandatangan": "Panglima Koarmada III",
        "nama_penandatangan": "",
        "nomor_surat": "",
        "status": "Diajukan",
        "alasan_penolakan": "",
        "buku_permohonan": None,
        "sij_final_file": None,
    }


def _get_sij_form_data(record=None):
    if request.method == "GET" and record:
        return {
            "nama": record.nama or "",
            "pangkat_nrp": record.pangkat_nrp or "",
            "jabatan_kesatuan": record.jabatan_kesatuan or "",
            "pengikut": record.pengikut or "",
            "pergi_dari": record.pergi_dari or "Sorong",
            "tempat_tujuan": record.tempat_tujuan or "",
            "keperluan": record.keperluan or "",
            "kendaraan": record.kendaraan or "",
            "berangkat_tanggal": _format_date_input(record.berangkat_tanggal),
            "kembali_tanggal": _format_date_input(record.kembali_tanggal),
            "catatan": record.catatan or "",
            "jabatan_penandatangan": record.jabatan_penandatangan or "Panglima Koarmada III",
            "nama_penandatangan": record.nama_penandatangan or "",
            "nomor_surat": record.nomor_surat or "",
            "status": record.status or "Diajukan",
            "alasan_penolakan": record.alasan_penolakan or "",
            "buku_permohonan": None,
            "sij_final_file": None,
        }
    return {
        "nama": request.form.get("nama", "").strip(),
        "pangkat_nrp": request.form.get("pangkat_nrp", "").strip(),
        "jabatan_kesatuan": request.form.get("jabatan_kesatuan", "").strip(),
        "pengikut": request.form.get("pengikut", "").strip(),
        "pergi_dari": request.form.get("pergi_dari", "Sorong").strip() or "Sorong",
        "tempat_tujuan": request.form.get("tempat_tujuan", "").strip(),
        "keperluan": request.form.get("keperluan", "").strip(),
        "kendaraan": request.form.get("kendaraan", "").strip(),
        "berangkat_tanggal": request.form.get("berangkat_tanggal", "").strip(),
        "kembali_tanggal": request.form.get("kembali_tanggal", "").strip(),
        "catatan": request.form.get("catatan", "").strip(),
        "jabatan_penandatangan": request.form.get("jabatan_penandatangan", "").strip(),
        "nama_penandatangan": request.form.get("nama_penandatangan", "").strip(),
        "nomor_surat": request.form.get("nomor_surat", "").strip(),
        "status": request.form.get("status", "Diajukan").strip(),
        "alasan_penolakan": request.form.get("alasan_penolakan", "").strip(),
        "buku_permohonan": request.files.get("buku_permohonan"),
        "sij_final_file": request.files.get("sij_final_file"),
    }


def _validate_sij_form(form_data, is_admin=False, current_record=None):
    errors = []
    for field_name, label in [
        ("nama", "Nama"),
        ("pangkat_nrp", "Pangkat / NRP"),
        ("jabatan_kesatuan", "Jabatan / Kesatuan"),
        ("pergi_dari", "Pergi Dari"),
        ("tempat_tujuan", "Tempat Tujuan"),
        ("keperluan", "Keperluan"),
        ("berangkat_tanggal", "Berangkat Tanggal"),
        ("kembali_tanggal", "Kembali Tanggal"),
        ("jabatan_penandatangan", "Pejabat Penandatangan"),
        ("nama_penandatangan", "Nama Penandatangan"),
    ]:
        if not form_data.get(field_name):
            errors.append(f"{label} wajib diisi.")

    for field_name, label in [
        ("berangkat_tanggal", "Berangkat Tanggal"),
        ("kembali_tanggal", "Kembali Tanggal"),
    ]:
        if form_data.get(field_name):
            try:
                datetime.strptime(form_data[field_name], "%Y-%m-%d")
            except ValueError:
                errors.append(f"Format {label} tidak valid.")

    if form_data.get("berangkat_tanggal") and form_data.get("kembali_tanggal"):
        start_date = _parse_optional_date(form_data["berangkat_tanggal"])
        end_date = _parse_optional_date(form_data["kembali_tanggal"])
        if start_date and end_date and end_date < start_date:
            errors.append("Tanggal kembali tidak boleh lebih awal dari tanggal berangkat.")

    if form_data.get("jabatan_penandatangan") and form_data["jabatan_penandatangan"] not in SIJ_SIGNATORY_CHOICES:
        errors.append("Pilihan pejabat penandatangan tidak valid.")

    if is_admin:
        if form_data.get("status") and form_data["status"] not in SIJ_STATUS_CHOICES:
            errors.append("Status pengajuan tidak valid.")
        if form_data.get("status") == "Ditolak" and not form_data.get("alasan_penolakan"):
            errors.append("Alasan penolakan wajib diisi saat pengajuan ditolak.")
        if (
            form_data.get("status") == "Selesai"
            and not form_data.get("sij_final_file")
            and not (current_record and current_record.sij_final_filename)
        ):
            errors.append("Upload SIJ final bertandatangan wajib diisi saat status disimpan sebagai Selesai.")
    elif form_data.get("status") and form_data["status"] not in {"", "Diajukan"}:
        errors.append("User tidak dapat menentukan status pengajuan.")

    file_storage = form_data.get("buku_permohonan")
    if file_storage and file_storage.filename and not _allowed_supporting_file(file_storage.filename):
        errors.append("File buku permohonan harus berupa PDF, JPG, JPEG, PNG, atau WEBP.")

    final_file = form_data.get("sij_final_file")
    if final_file and final_file.filename and not _allowed_sij_final_file(final_file.filename):
        errors.append("File SIJ final harus berupa PDF, DOC, DOCX, JPG, JPEG, PNG, atau WEBP.")

    return errors


def _build_sij_data(form_data, user=None, personil=None, current_record=None, is_admin=False):
    filename = current_record.buku_permohonan_filename if current_record else None
    file_storage = form_data.get("buku_permohonan")
    if file_storage and file_storage.filename:
        filename = _save_sij_file(file_storage)

    final_filename = current_record.sij_final_filename if current_record else None
    final_file_storage = form_data.get("sij_final_file")
    if final_file_storage and final_file_storage.filename:
        final_filename = _save_sij_final_file(final_file_storage)

    status = form_data.get("status") or (current_record.status if current_record else "Diajukan")
    if not is_admin:
        status = "Diajukan"
    elif final_filename and status not in {"Ditolak", "Selesai"}:
        status = "Selesai"
    if status == "Ditolak":
        final_filename = None

    alasan_penolakan = form_data.get("alasan_penolakan") or ""
    if status != "Ditolak":
        alasan_penolakan = ""

    return {
        "nama": form_data.get("nama") or (personil.nama if personil else user.username),
        "pangkat_nrp": form_data.get("pangkat_nrp") or _compose_sij_pangkat_nrp(personil),
        "jabatan_kesatuan": form_data.get("jabatan_kesatuan") or _compose_sij_jabatan_kesatuan(personil),
        "pengikut": form_data.get("pengikut") or "",
        "pergi_dari": form_data.get("pergi_dari") or "Sorong",
        "tempat_tujuan": form_data.get("tempat_tujuan") or "",
        "keperluan": form_data.get("keperluan") or "",
        "kendaraan": form_data.get("kendaraan") or "",
        "berangkat_tanggal": _parse_optional_date(form_data.get("berangkat_tanggal")),
        "kembali_tanggal": _parse_optional_date(form_data.get("kembali_tanggal")),
        "catatan": form_data.get("catatan") or "",
        "jabatan_penandatangan": form_data.get("jabatan_penandatangan") or "Panglima Koarmada III",
        "nama_penandatangan": form_data.get("nama_penandatangan") or "",
        "buku_permohonan_filename": filename,
        "sij_final_filename": final_filename,
        "alasan_penolakan": alasan_penolakan,
        "nomor_surat": form_data.get("nomor_surat") or (current_record.nomor_surat if current_record else ""),
        "status": status,
        "personil_id": personil.id if personil else (current_record.personil_id if current_record else None),
        "user_id": user.id if user else (current_record.user_id if current_record else None),
    }


def _to_roman_month(month_number):
    roman_map = {
        1: "I",
        2: "II",
        3: "III",
        4: "IV",
        5: "V",
        6: "VI",
        7: "VII",
        8: "VIII",
        9: "IX",
        10: "X",
        11: "XI",
        12: "XII",
    }
    return roman_map.get(month_number, "")


def _generate_default_sij_number(record):
    return f"{record.id:03d}"


def _format_sij_document_number(record, generated_at=None):
    manual_number = (record.nomor_surat or "").strip()
    if not manual_number and record.status in {"Disetujui", "Selesai"}:
        manual_number = _generate_default_sij_number(record)
    if not manual_number:
        return "-"
    if manual_number.upper().startswith("SIJ/"):
        return manual_number
    reference_date = generated_at or datetime.now()
    return f"SIJ/{manual_number}/{_to_roman_month(reference_date.month)}/{reference_date.year}"


def _get_next_url(default_url=None):
    next_url = request.form.get("next") or request.args.get("next")
    if next_url and _is_safe_url(next_url):
        return next_url
    return default_url or url_for("index")


def _post_login_redirect(user):
    if user.is_super_admin:
        return url_for("dashboard_super_admin")
    if getattr(user, "is_pimpinan", False):
        return url_for("dashboard_pimpinan")
    if _is_admin_managed_role_value(user.role):
        if _has_admin_permission("view_dashboard", user):
            return url_for("dashboard_admin")
        if _can_manage_status_kehadiran(user):
            return url_for("status_kehadiran_index")
        if _has_admin_permission("view_personil", user):
            return url_for("index")
        if _has_any_admin_permission(*SIJ_ADMIN_PERMISSION_KEYS, user=user):
            return url_for("sij_admin_index")
        if _has_admin_permission("manage_master_jabatan", user):
            return url_for("master_jabatan_index")
        return url_for("admin_access_info")
    if user.is_user:
        return url_for("dashboard_user")
    return url_for("index")


def _dashboard_url_for_user(user=None):
    active_user = user or _get_current_user()
    if not active_user:
        return url_for("index")
    return _post_login_redirect(active_user)


def _special_operator_dashboard_title(user=None):
    active_user = user or _get_current_user()
    if not active_user:
        return "Dashboard Operator"
    if getattr(active_user, "is_operator_disminpers", False):
        return "Dashboard Operator Disminpers"
    return "Dashboard Operator"


def _is_safe_url(target):
    host_url = request.host_url
    redirect_url = urlparse(urljoin(host_url, target))
    return redirect_url.scheme in {"http", "https"} and redirect_url.netloc == urlparse(host_url).netloc


def _get_filter_values():
    return request.args.get("q", "").strip(), request.args.get("satuan", "").strip()


def _filtered_personil_query(query, satuan):
    personil_query = Personil.query
    current_user = _get_current_user()

    if current_user and current_user.is_admin and not current_user.is_super_admin and not current_user.is_full_admin:
        allowed_satuan = sorted(_current_allowed_satuan_names(current_user))
        if not allowed_satuan:
            return personil_query.filter(text("1 = 0"))
        personil_query = personil_query.filter(Personil.satuan.in_(allowed_satuan))

    if query:
        search_term = f"%{query}%"
        personil_query = personil_query.filter(
            or_(
                Personil.nama.ilike(search_term),
                Personil.nrp.ilike(search_term),
                Personil.nip.ilike(search_term),
                Personil.jabatan.ilike(search_term),
            )
        )

    if satuan:
        personil_query = personil_query.filter(Personil.satuan == satuan)

    return personil_query


def _get_satuan_options():
    active_master = [entry["value"] for entry in _get_satuan_option_entries(restrict_for_user=True)]
    legacy_rows = (
        db.session.query(Personil.satuan)
        .filter(Personil.satuan.is_not(None), Personil.satuan != "")
        .distinct()
        .order_by(Personil.satuan.asc())
        .all()
    )
    legacy_values = [row[0] for row in legacy_rows if row[0] not in active_master]
    options = active_master + legacy_values
    current_user = _get_current_user()
    if current_user and current_user.is_admin and not current_user.is_super_admin and not current_user.is_full_admin:
        allowed_satuan = _current_allowed_satuan_names(current_user)
        return [item for item in options if item in allowed_satuan]
    return options


def _build_distribution_stats(personil_rows, value_getter, preferred_order=None):
    counter = Counter()
    for personil in personil_rows:
        value = value_getter(personil)
        if value in (None, ""):
            continue
        counter[value] += 1

    total = sum(counter.values())
    items = []
    labels = list(preferred_order or [])
    if preferred_order:
        labels.extend(label for label in counter.keys() if label not in preferred_order)
    else:
        labels = sorted(counter.keys(), key=lambda item: str(item).lower())

    for label in labels:
        count = counter.get(label, 0)
        if count <= 0:
            continue
        percentage = round((count / total) * 100, 1) if total else 0
        items.append({"label": label, "count": count, "percentage": percentage})

    return {"total": total, "items": items}


def _build_satuan_admin_map(allowed_satuan_names=None):
    allowed_names = set(allowed_satuan_names or [])
    admin_map = defaultdict(list)
    admin_users = (
        User.query.filter_by(role="admin", is_active=True)
        .order_by(User.username.asc())
        .all()
    )

    for user in admin_users:
        if user.is_full_admin:
            continue
        for link in user.allowed_satuan_links:
            satuan_name = link.satuan.nama_satuan if link.satuan else None
            if not satuan_name:
                continue
            if allowed_names and satuan_name not in allowed_names:
                continue
            admin_map[satuan_name].append(user.username)

    return {
        satuan_name: sorted(set(usernames), key=lambda item: item.lower())
        for satuan_name, usernames in admin_map.items()
    }


def _build_satuan_progress_snapshot(personil_rows, allowed_satuan_names=None):
    allowed_names = set(allowed_satuan_names or [])
    master_records = _get_master_satuan_records(include_inactive=False)
    if allowed_names:
        master_records = [record for record in master_records if record.nama_satuan in allowed_names]

    counter = Counter()
    master_names = {record.nama_satuan for record in master_records}
    legacy_names = set()

    for personil in personil_rows:
        satuan_name = (personil.satuan or "").strip()
        if not satuan_name:
            continue
        if allowed_names and satuan_name not in allowed_names:
            continue
        counter[satuan_name] += 1
        if satuan_name not in master_names:
            legacy_names.add(satuan_name)

    ordered_names = [record.nama_satuan for record in master_records]
    ordered_names.extend(sorted(legacy_names, key=lambda item: item.lower()))
    admin_map = _build_satuan_admin_map(allowed_satuan_names=allowed_names if allowed_names else None)
    max_count = max(counter.values()) if counter else 0
    rows = []

    for satuan_name in ordered_names:
        personil_count = counter.get(satuan_name, 0)
        status_label = "Belum Mulai" if personil_count == 0 else "Sedang Berjalan"
        status_variant = "secondary" if personil_count == 0 else "success"
        relative_percentage = round((personil_count / max_count) * 100) if max_count else 0
        admin_usernames = admin_map.get(satuan_name, [])
        rows.append(
            {
                "nama_satuan": satuan_name,
                "personil_count": personil_count,
                "status_label": status_label,
                "status_variant": status_variant,
                "relative_percentage": relative_percentage,
                "admin_penanggung_jawab": ", ".join(admin_usernames) if admin_usernames else "-",
                "has_admin_penanggung_jawab": bool(admin_usernames),
                "is_legacy": satuan_name in legacy_names,
            }
        )

    rows.sort(key=lambda item: (-item["personil_count"], item["nama_satuan"].lower()))

    total_satuan = len(rows)
    satuan_sudah_mulai = sum(1 for item in rows if item["personil_count"] > 0)
    satuan_belum_mulai = total_satuan - satuan_sudah_mulai

    return {
        "summary": {
            "total_satuan": total_satuan,
            "satuan_sudah_mulai": satuan_sudah_mulai,
            "satuan_belum_mulai": satuan_belum_mulai,
            "total_personil": sum(counter.values()),
        },
        "rows": rows,
    }


def _is_special_operator_admin(user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin or active_user.is_super_admin:
        return False
    return getattr(active_user, "is_operator_disminpers", False)


def _format_dashboard_date(value):
    if not value:
        return "-"
    return value.strftime("%d-%m-%Y")


def _build_formasi_strata_reference(personil_rows):
    by_satuan_and_jabatan = defaultdict(Counter)
    by_jabatan = defaultdict(Counter)

    for personil in personil_rows:
        strata_group = _normalize_korps_group(personil.strata_militer)
        jabatan_name = (personil.jabatan or "").strip().lower()
        satuan_name = (personil.satuan or "").strip().lower()
        if not strata_group or not jabatan_name:
            continue
        by_jabatan[jabatan_name][strata_group] += 1
        if satuan_name:
            by_satuan_and_jabatan[(satuan_name, jabatan_name)][strata_group] += 1

    return by_satuan_and_jabatan, by_jabatan


def _infer_formasi_strata_group(formasi_record, by_satuan_and_jabatan=None, by_jabatan=None):
    if formasi_record.personil_pengisi:
        inferred_group = _normalize_korps_group(formasi_record.personil_pengisi.strata_militer)
        if inferred_group:
            return inferred_group

    satuan_name = (formasi_record.satuan.nama_satuan if formasi_record.satuan else "").strip().lower()
    jabatan_name = (formasi_record.nama_jabatan or "").strip().lower()
    if not jabatan_name:
        return None

    if by_satuan_and_jabatan:
        local_counter = by_satuan_and_jabatan.get((satuan_name, jabatan_name))
        if local_counter:
            return local_counter.most_common(1)[0][0]

    if by_jabatan:
        global_counter = by_jabatan.get(jabatan_name)
        if global_counter:
            return global_counter.most_common(1)[0][0]

    return None


def _build_personnel_dashboard_formasi_stats(personil_rows):
    grouped_stats = {
        strata_label: {
            "strata_label": strata_label,
            "total": 0,
            "terisi": 0,
            "kosong": 0,
            "persen_terisi": 0,
            "persen_kosong": 0,
            "has_data": False,
        }
        for strata_label in ("Perwira", "Bintara", "Tamtama")
    }
    formasi_records = _get_master_jabatan_records(include_inactive=False, restrict_for_user=True)
    by_satuan_and_jabatan, by_jabatan = _build_formasi_strata_reference(personil_rows)
    unclassified_total = 0
    military_formasi_total = 0

    for record in formasi_records:
        if record.jenis_formasi == "PNS":
            continue
        military_formasi_total += 1
        strata_group = _normalize_korps_group(record.strata_jabatan) or _infer_formasi_strata_group(
            record,
            by_satuan_and_jabatan=by_satuan_and_jabatan,
            by_jabatan=by_jabatan,
        )
        if strata_group not in grouped_stats:
            unclassified_total += 1
            continue
        grouped_stats[strata_group]["total"] += 1
        if record.is_terisi:
            grouped_stats[strata_group]["terisi"] += 1

    for item in grouped_stats.values():
        item["kosong"] = max(item["total"] - item["terisi"], 0)
        item["persen_terisi"] = round((item["terisi"] / item["total"]) * 100, 1) if item["total"] else 0
        item["persen_kosong"] = round((item["kosong"] / item["total"]) * 100, 1) if item["total"] else 0
        item["has_data"] = item["total"] > 0

    return {
        "items": [grouped_stats["Perwira"], grouped_stats["Bintara"], grouped_stats["Tamtama"]],
        "total_formasi": military_formasi_total,
        "classified_total": sum(item["total"] for item in grouped_stats.values()),
        "unclassified_total": unclassified_total,
    }


def _build_personnel_dashboard_satuan_distribution(personil_rows, allowed_satuan_names=None):
    grouped_rows = {}
    allowed_names = set(allowed_satuan_names or [])
    active_master_records = _get_master_satuan_records(include_inactive=False)
    if allowed_names:
        active_master_records = [record for record in active_master_records if record.nama_satuan in allowed_names]

    for record in active_master_records:
        grouped_rows[record.nama_satuan] = {
            "nama_satuan": record.nama_satuan,
            "perwira": 0,
            "bintara": 0,
            "tamtama": 0,
            "total": 0,
            "is_legacy": False,
        }

    for personil in personil_rows:
        if not personil.is_militer:
            continue
        strata_group = _normalize_korps_group(personil.strata_militer)
        if strata_group not in {"Perwira", "Bintara", "Tamtama"}:
            continue
        satuan_name = (personil.satuan or "").strip()
        if not satuan_name:
            continue
        if allowed_names and satuan_name not in allowed_names:
            continue
        if satuan_name not in grouped_rows:
            grouped_rows[satuan_name] = {
                "nama_satuan": satuan_name,
                "perwira": 0,
                "bintara": 0,
                "tamtama": 0,
                "total": 0,
                "is_legacy": True,
            }
        bucket_key = strata_group.lower()
        grouped_rows[satuan_name][bucket_key] += 1
        grouped_rows[satuan_name]["total"] += 1

    rows = sorted(grouped_rows.values(), key=lambda item: (-item["total"], item["nama_satuan"].lower()))
    return {
        "rows": rows,
        "has_data": bool(rows),
    }


def _summarize_scope_names(scope_names):
    cleaned_names = [name for name in sorted(set(scope_names), key=lambda item: item.lower()) if name]
    if not cleaned_names:
        return "-"
    if len(cleaned_names) <= 3:
        return ", ".join(cleaned_names)
    remaining = len(cleaned_names) - 3
    return f"{', '.join(cleaned_names[:3])} +{remaining} satuan"


def _count_personil_by_scope(personil_rows, scope_names):
    summary = {"Perwira": 0, "Bintara": 0, "Tamtama": 0, "total": 0}
    scope_set = set(scope_names or [])
    for personil in personil_rows:
        if not personil.is_militer:
            continue
        if scope_set and (personil.satuan or "").strip() not in scope_set:
            continue
        if not scope_set:
            continue
        strata_group = _normalize_korps_group(personil.strata_militer)
        if strata_group not in {"Perwira", "Bintara", "Tamtama"}:
            continue
        summary[strata_group] += 1
        summary["total"] += 1
    return summary


def _build_admin_group_distribution(personil_rows):
    admin_users = (
        User.query.filter(User.role.in_(ADMIN_MANAGED_ROLE_CHOICES), User.is_active.is_(True))
        .order_by(User.username.asc())
        .all()
    )
    grouped_rows = []
    all_scope_names = {
        name
        for name in ((personil.satuan or "").strip() for personil in personil_rows)
        if name
    }

    for group_label, keywords in SPECIAL_DASHBOARD_ADMIN_GROUPS:
        matched_users = []
        for user in admin_users:
            normalized_username = (user.username or "").strip().lower()
            if user.role != "operator_disminpers" and "aspers" in normalized_username:
                continue
            if (
                (group_label == "Operator Disminpers" and user.role == "operator_disminpers")
                or any(keyword in normalized_username for keyword in keywords)
            ):
                matched_users.append(user)

        has_full_admin = any(user.is_full_admin for user in matched_users)
        scope_names = set()
        for user in matched_users:
            if user.is_full_admin:
                scope_names.update(all_scope_names)
                continue
            for link in user.allowed_satuan_links:
                satuan_name = link.satuan.nama_satuan if link.satuan else None
                if satuan_name:
                    scope_names.add(satuan_name)

        if has_full_admin:
            summary = _build_personnel_strength_summary(personil_rows)
            total_value = sum(summary.values())
            scope_label = "Seluruh satuan"
        else:
            summary = _count_personil_by_scope(personil_rows, scope_names)
            total_value = summary["total"]
            scope_label = _summarize_scope_names(scope_names)

        grouped_rows.append(
            {
                "label": group_label,
                "cakupan_satuan": scope_label,
                "perwira": summary["Perwira"],
                "bintara": summary["Bintara"],
                "tamtama": summary["Tamtama"],
                "total": total_value,
                "has_account": bool(matched_users),
            }
        )

    return {
        "rows": grouped_rows,
        "has_data": bool(grouped_rows),
    }


def _build_personnel_dashboard_kehadiran_summary(personil_rows, reference_date=None):
    today = reference_date or date.today()
    allowed_personil_ids = {personil.id for personil in personil_rows}
    summary = {"Sakit": 0, "Izin": 0, "Cuti": 0}
    if not allowed_personil_ids:
        return {"summary": summary, "items": []}

    active_records = (
        StatusKehadiran.query.filter(
            StatusKehadiran.tanggal_mulai <= today,
            StatusKehadiran.tanggal_selesai >= today,
        )
        .order_by(StatusKehadiran.tanggal_selesai.asc(), StatusKehadiran.created_at.desc())
        .all()
    )

    items = []
    for record in active_records:
        if record.personil_id not in allowed_personil_ids or not record.personil:
            continue
        if record.jenis_status in summary:
            summary[record.jenis_status] += 1
        items.append(
            {
                "nama": record.personil.nama or "-",
                "satuan": (record.personil.satuan or "-").strip() or "-",
                "jenis": record.jenis_status or "-",
                "sampai_tanggal": _format_dashboard_date(record.tanggal_selesai),
            }
        )

    return {"summary": summary, "items": items[:8]}


def _build_personnel_dashboard_penugasan_summary(personil_rows, reference_date=None):
    today = reference_date or date.today()
    allowed_personil_ids = {personil.id for personil in personil_rows}
    summary = {
        "BKO Keluar": 0,
        "BKO Masuk": 0,
        "Tugas Operasi Luar Pangkalan": 0,
        "Pendidikan": 0,
    }
    items = []

    if allowed_personil_ids:
        active_records = (
            PenugasanKhusus.query.filter(
                PenugasanKhusus.tanggal_mulai <= today,
                PenugasanKhusus.tanggal_selesai >= today,
            )
            .order_by(PenugasanKhusus.tanggal_selesai.asc(), PenugasanKhusus.created_at.desc())
            .all()
        )
        for record in active_records:
            if record.personil_id not in allowed_personil_ids or not record.personil:
                continue
            if record.jenis_penugasan in summary:
                summary[record.jenis_penugasan] += 1
            items.append(
                {
                    "nama": record.personil.nama or "-",
                    "satuan": (record.personil.satuan or "-").strip() or "-",
                    "jenis": record.jenis_penugasan or "-",
                    "sampai_tanggal": _format_dashboard_date(record.tanggal_selesai),
                    "_sort_date": record.tanggal_selesai,
                }
            )

    for personil in personil_rows:
        if personil.kedudukan_dinas != "BKO":
            continue
        if not personil.bko_tanggal_mulai or not personil.bko_tanggal_selesai:
            continue
        if not (personil.bko_tanggal_mulai <= today <= personil.bko_tanggal_selesai):
            continue
        summary["BKO Masuk"] += 1
        items.append(
            {
                "nama": personil.nama or "-",
                "satuan": (personil.satuan or "-").strip() or "-",
                "jenis": "BKO Masuk",
                "sampai_tanggal": _format_dashboard_date(personil.bko_tanggal_selesai),
                "_sort_date": personil.bko_tanggal_selesai,
            }
        )

    items.sort(key=lambda item: (item.get("_sort_date") or date.max, item["nama"].lower()))
    return {
        "summary": summary,
        "items": [
            {key: value for key, value in item.items() if key != "_sort_date"}
            for item in items[:8]
        ],
    }


def _build_personnel_control_dashboard_data(personil_rows, allowed_satuan_names=None, reference_date=None):
    return {
        "formasi": _build_personnel_dashboard_formasi_stats(personil_rows),
        "distribusi_admin": _build_admin_group_distribution(personil_rows),
        "status_kehadiran": _build_personnel_dashboard_kehadiran_summary(
            personil_rows,
            reference_date=reference_date,
        ),
        "status_penugasan": _build_personnel_dashboard_penugasan_summary(
            personil_rows,
            reference_date=reference_date,
        ),
    }


def _build_personnel_strength_summary(personil_rows):
    summary = {
        "Perwira": 0,
        "Bintara": 0,
        "Tamtama": 0,
    }
    for personil in personil_rows:
        if not personil.is_militer:
            continue
        strata_group = _normalize_korps_group(personil.strata_militer)
        if strata_group in summary:
            summary[strata_group] += 1
    return summary


def _build_admin_operational_dashboard_data(personil_rows, allowed_satuan_names=None, reference_date=None):
    personnel_dashboard = _build_personnel_control_dashboard_data(
        personil_rows,
        allowed_satuan_names=allowed_satuan_names,
        reference_date=reference_date,
    )
    return {
        "formasi": personnel_dashboard["formasi"],
        "kekuatan_personel": _build_personnel_strength_summary(personil_rows),
        "status_kehadiran": personnel_dashboard["status_kehadiran"]["summary"],
        "status_penugasan": {
            "BKO Keluar": personnel_dashboard["status_penugasan"]["summary"]["BKO Keluar"],
            "Pendidikan": personnel_dashboard["status_penugasan"]["summary"]["Pendidikan"],
            "Tugas Operasi Luar Pangkalan": personnel_dashboard["status_penugasan"]["summary"]["Tugas Operasi Luar Pangkalan"],
        },
    }


def _safe_int(value):
    if value in (None, ""):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, str) and value.strip().isdigit():
        return int(value.strip())
    return None


def _current_penempatan_start_date(personil):
    current_jabatan = personil.current_riwayat_jabatan
    if current_jabatan and current_jabatan.tanggal_mulai_jabatan:
        return current_jabatan.tanggal_mulai_jabatan
    return None


def _get_lama_penempatan_years(personil, reference_date=None):
    start_date = _current_penempatan_start_date(personil)
    if not start_date:
        return None
    today = reference_date or date.today()
    if start_date > today:
        return 0
    return round((today - start_date).days / 365.25, 1)


def _matches_lama_penempatan(personil, mode="", min_years=None, max_years=None, reference_date=None):
    if not mode:
        return True
    current_years = _get_lama_penempatan_years(personil, reference_date=reference_date)
    if current_years is None:
        return False
    if mode == "gt":
        threshold = min_years if min_years is not None else max_years
        return current_years > threshold if threshold is not None else True
    if mode == "lt":
        threshold = max_years if max_years is not None else min_years
        return current_years < threshold if threshold is not None else True
    if mode == "between" and min_years is not None and max_years is not None:
        return min_years <= current_years <= max_years
    return True


def _get_active_kehadiran_record(personil, reference_date=None):
    today = reference_date or date.today()
    active_records = [
        record
        for record in personil.status_kehadiran_records
        if record.tanggal_mulai and record.tanggal_selesai and record.tanggal_mulai <= today <= record.tanggal_selesai
    ]
    if not active_records:
        return None
    return sorted(
        active_records,
        key=lambda item: (item.tanggal_selesai or date.max, item.created_at or datetime.min),
    )[0]


def _get_active_penugasan_records(personil, reference_date=None):
    today = reference_date or date.today()
    records = [
        record
        for record in personil.penugasan_khusus_records
        if record.tanggal_mulai and record.tanggal_selesai and record.tanggal_mulai <= today <= record.tanggal_selesai
    ]
    if personil.kedudukan_dinas == "BKO" and personil.bko_tanggal_mulai and personil.bko_tanggal_selesai:
        if personil.bko_tanggal_mulai <= today <= personil.bko_tanggal_selesai:
            records.append(
                {
                    "jenis_penugasan": "BKO Masuk",
                    "tanggal_selesai": personil.bko_tanggal_selesai,
                }
            )
    return records


def _get_active_penugasan_labels(personil, reference_date=None):
    labels = []
    for record in _get_active_penugasan_records(personil, reference_date=reference_date):
        if isinstance(record, dict):
            label = record.get("jenis_penugasan")
        else:
            label = record.jenis_penugasan
        if label:
            labels.append(label)
    return sorted(set(labels))


def _build_pimpinan_dashboard_data(personil_rows, reference_date=None):
    today = reference_date or date.today()
    formasi_stats = _build_personnel_dashboard_formasi_stats(personil_rows)
    all_formasi_rows = _get_master_jabatan_records(include_inactive=False, restrict_for_user=False)
    formasi_kosong = _filter_formasi_records(is_kosong=True, restrict_for_user=False)
    military_kosong = [record for record in formasi_kosong if record.jenis_formasi != "PNS"]
    total_formasi = len(all_formasi_rows)
    total_terisi = sum(1 for record in all_formasi_rows if record.is_terisi)
    total_kosong = max(total_formasi - total_terisi, 0)
    total_personel = len(personil_rows)
    total_militer = sum(1 for personil in personil_rows if personil.is_militer)
    total_pns = sum(1 for personil in personil_rows if personil.is_pns)
    kekuatan = _build_personnel_strength_summary(personil_rows)

    jabatan_kosong_by_strata = []
    for label in ("Perwira", "Bintara", "Tamtama"):
        value = sum(1 for record in military_kosong if (_normalize_korps_group(record.strata_jabatan) or "-") == label)
        jabatan_kosong_by_strata.append({"label": label, "jumlah": value})

    korps_counter = Counter()
    for record in military_kosong:
        for korps_label in _iter_formasi_korps_summary_labels(record):
            korps_counter[korps_label] += 1
    pangkat_counter = Counter(
        (record.pangkat_target or "-")
        for record in military_kosong
        if (record.pangkat_target or "").strip()
    )
    kelas_counter = Counter(str(record.kelas_jabatan) for record in formasi_kosong if record.kelas_jabatan is not None)

    return {
        "kekuatan_personel": {
            "total_personel": total_personel,
            "total_militer": total_militer,
            "total_pns": total_pns,
            "total_perwira": kekuatan["Perwira"],
            "total_bintara": kekuatan["Bintara"],
            "total_tamtama": kekuatan["Tamtama"],
        },
        "formasi": {
            "items": formasi_stats["items"],
            "total_formasi": total_formasi,
            "total_terisi": total_terisi,
            "total_kosong": total_kosong,
            "persen_terisi": round((total_terisi / total_formasi) * 100, 1) if total_formasi else 0,
            "persen_kosong": round((total_kosong / total_formasi) * 100, 1) if total_formasi else 0,
        },
        "jabatan_kosong": {
            "berdasarkan_strata": jabatan_kosong_by_strata,
            "berdasarkan_korps": [
                {"label": label, "jumlah": jumlah}
                for label, jumlah in korps_counter.most_common(8)
            ],
            "berdasarkan_pangkat": [
                {"label": label, "jumlah": jumlah}
                for label, jumlah in pangkat_counter.most_common(8)
            ],
            "berdasarkan_kelas_jabatan": [
                {"label": f"KJ {label}", "jumlah": jumlah}
                for label, jumlah in kelas_counter.most_common(8)
            ],
        },
        "status_kehadiran": _build_personnel_dashboard_kehadiran_summary(
            personil_rows,
            reference_date=today,
        )["summary"],
        "status_penugasan": _build_personnel_dashboard_penugasan_summary(
            personil_rows,
            reference_date=today,
        )["summary"],
    }


def _get_pimpinan_formasi_filter_data():
    return {
        "jenis_formasi": request.args.get("jenis_formasi", "").strip(),
        "strata_jabatan": request.args.get("strata_jabatan", "").strip(),
        "korps_target": request.args.get("korps_target", "").strip(),
        "pangkat_target": request.args.get("pangkat_target", "").strip(),
        "golongan_target": request.args.get("golongan_target", "").strip(),
        "kelas_jabatan": request.args.get("kelas_jabatan", "").strip(),
        "satuan": request.args.get("satuan", "").strip(),
        "is_kosong": request.args.get("status", "kosong").strip().lower() != "terisi",
    }


def _build_pimpinan_formasi_filter_params(filter_data):
    return {
        key: value
        for key, value in {
            "jenis_formasi": filter_data.get("jenis_formasi") or None,
            "strata_jabatan": filter_data.get("strata_jabatan") or None,
            "korps_target": filter_data.get("korps_target") or None,
            "pangkat_target": filter_data.get("pangkat_target") or None,
            "golongan_target": filter_data.get("golongan_target") or None,
            "kelas_jabatan": filter_data.get("kelas_jabatan") or None,
            "satuan": filter_data.get("satuan") or None,
            "status": "kosong" if filter_data.get("is_kosong", True) else "terisi",
        }.items()
        if value not in (None, "")
    }


def _get_pimpinan_jabatan_kosong_rows(filter_data=None):
    filter_data = filter_data or _get_pimpinan_formasi_filter_data()
    kelas_jabatan = _safe_int(filter_data.get("kelas_jabatan"))
    rows = _filter_formasi_records(
        jenis_formasi=filter_data.get("jenis_formasi") or None,
        is_kosong=filter_data.get("is_kosong", True),
        strata_jabatan=filter_data.get("strata_jabatan") or None,
        korps_target=filter_data.get("korps_target") or None,
        pangkat_target=filter_data.get("pangkat_target") or None,
        golongan_target=filter_data.get("golongan_target") or None,
        kelas_jabatan=kelas_jabatan,
        satuan_name=filter_data.get("satuan") or None,
        restrict_for_user=False,
    )
    return sorted(
        rows,
        key=lambda item: (
            (item.satuan.nama_satuan if item.satuan else "").lower(),
            (item.nama_jabatan or "").lower(),
        ),
    )


def _get_pimpinan_personil_filter_data():
    return {
        "q": request.args.get("q", "").strip(),
        "jenis_personil": request.args.get("jenis_personil", "").strip(),
        "satuan": request.args.get("satuan", "").strip(),
        "strata": request.args.get("strata", "").strip(),
        "pangkat": request.args.get("pangkat", "").strip(),
        "korps": request.args.get("korps", "").strip(),
        "jabatan": request.args.get("jabatan", "").strip(),
        "kedudukan_dinas": request.args.get("kedudukan_dinas", "").strip(),
        "status_kehadiran": request.args.get("status_kehadiran", "").strip(),
        "status_penugasan": request.args.get("status_penugasan", "").strip(),
        "lama_penempatan_mode": request.args.get("lama_penempatan_mode", "").strip(),
        "lama_penempatan_min": request.args.get("lama_penempatan_min", "").strip(),
        "lama_penempatan_max": request.args.get("lama_penempatan_max", "").strip(),
    }


def _build_pimpinan_personil_filter_params(filter_data):
    return {key: value for key, value in filter_data.items() if value not in (None, "")}


def _get_pimpinan_personil_rows(filter_data=None, reference_date=None):
    filter_data = filter_data or _get_pimpinan_personil_filter_data()
    today = reference_date or date.today()
    query = Personil.query.order_by(Personil.nama.asc())
    if filter_data.get("q"):
        search_term = f"%{filter_data['q']}%"
        query = query.filter(
            or_(
                Personil.nama.ilike(search_term),
                Personil.nrp.ilike(search_term),
                Personil.nip.ilike(search_term),
                Personil.jabatan.ilike(search_term),
                Personil.satuan.ilike(search_term),
            )
        )
    if filter_data.get("jenis_personil"):
        query = query.filter(Personil.jenis_personil == filter_data["jenis_personil"])
    if filter_data.get("satuan"):
        query = query.filter(Personil.satuan == filter_data["satuan"])
    if filter_data.get("kedudukan_dinas"):
        query = query.filter(Personil.kedudukan_dinas == filter_data["kedudukan_dinas"])

    rows = query.all()
    filtered_rows = []
    min_years = _safe_int(filter_data.get("lama_penempatan_min"))
    max_years = _safe_int(filter_data.get("lama_penempatan_max"))

    for personil in rows:
        strata_group = _normalize_korps_group(personil.strata_militer)
        if filter_data.get("strata") and strata_group != filter_data["strata"]:
            continue
        if filter_data.get("pangkat") and personil.pangkat_aktif != filter_data["pangkat"]:
            continue
        if filter_data.get("korps") and (personil.korps or "") != filter_data["korps"]:
            continue
        if filter_data.get("jabatan") and filter_data["jabatan"].lower() not in (personil.jabatan_aktif or "").lower():
            continue
        active_kehadiran = _get_active_kehadiran_record(personil, reference_date=today)
        if filter_data.get("status_kehadiran") and (
            not active_kehadiran or active_kehadiran.jenis_status != filter_data["status_kehadiran"]
        ):
            continue
        active_penugasan_labels = _get_active_penugasan_labels(personil, reference_date=today)
        if filter_data.get("status_penugasan") and filter_data["status_penugasan"] not in active_penugasan_labels:
            continue
        if not _matches_lama_penempatan(
            personil,
            mode=filter_data.get("lama_penempatan_mode") or "",
            min_years=min_years,
            max_years=max_years,
            reference_date=today,
        ):
            continue
        active_penugasan_labels = _get_active_penugasan_labels(personil, reference_date=today)
        if active_kehadiran:
            personil.pimpinan_status_label = active_kehadiran.jenis_status
            personil.pimpinan_status_variant = "warning"
        elif active_penugasan_labels:
            personil.pimpinan_status_label = ", ".join(active_penugasan_labels)
            personil.pimpinan_status_variant = "info"
        else:
            personil.pimpinan_status_label = "Normal"
            personil.pimpinan_status_variant = "success"
        filtered_rows.append(personil)

    return filtered_rows


def _candidate_matches_formasi(personil, formasi_record):
    if not formasi_record:
        return False
    if formasi_record.jenis_formasi == "PNS":
        if not personil.is_pns:
            return False
        if formasi_record.golongan_target and personil.golongan_pns_aktif != formasi_record.golongan_target:
            return False
        return True

    if not personil.is_militer:
        return False
    strata_group = _normalize_formasi_strata(personil.strata_militer)
    if formasi_record.strata_jabatan and strata_group != formasi_record.strata_jabatan:
        return False
    if not _formasi_allows_korps(formasi_record, personil.korps or ""):
        return False
    if formasi_record.pangkat_target and personil.pangkat_aktif != formasi_record.pangkat_target:
        return False
    return True


def _get_pimpinan_candidate_rows(formasi_record, only_available=True, reference_date=None):
    if not formasi_record:
        return []
    today = reference_date or date.today()
    rows = []
    for personil in Personil.query.order_by(Personil.nama.asc()).all():
        if not _candidate_matches_formasi(personil, formasi_record):
            continue
        active_kehadiran = _get_active_kehadiran_record(personil, reference_date=today)
        active_penugasan_labels = _get_active_penugasan_labels(personil, reference_date=today)
        unavailable = bool(active_kehadiran) or bool(active_penugasan_labels)
        if only_available and unavailable:
            continue
        rows.append(
            {
                "personil": personil,
                "lama_penempatan_tahun": _get_lama_penempatan_years(personil, reference_date=today),
                "status_kehadiran": active_kehadiran.jenis_status if active_kehadiran else "-",
                "status_penugasan": ", ".join(active_penugasan_labels) if active_penugasan_labels else "-",
                "tersedia": not unavailable,
            }
        )
    rows.sort(
        key=lambda item: (
            0 if item["tersedia"] else 1,
            -(item["lama_penempatan_tahun"] or 0),
            (item["personil"].nama or "").lower(),
        )
    )
    return rows[:100]


def _normalize_formasi_personil_type(jenis_formasi):
    if jenis_formasi == "Militer":
        return "militer"
    if jenis_formasi == "PNS":
        return "pns"
    return None


def _suggested_kj_for_formasi(jenis_formasi, pangkat_target=None, golongan_target=None):
    if jenis_formasi == "Militer":
        return MILITARY_KJ_SUGGESTIONS.get(pangkat_target or "", [])
    if jenis_formasi == "PNS":
        return PNS_KJ_SUGGESTIONS.get(golongan_target or "", [])
    return []


def _normalize_jenis_kelamin(value):
    if not value:
        return None
    normalized = value.strip().lower()
    if normalized in {"l", "lk", "laki-laki", "laki laki", "pria"}:
        return "Laki-laki"
    if normalized in {"p", "pr", "perempuan", "wanita"}:
        return "Perempuan"
    return value.strip()


def _calculate_age_years(tanggal_lahir, reference_date=None):
    if not tanggal_lahir:
        return None
    today = reference_date or date.today()
    years = today.year - tanggal_lahir.year
    if (today.month, today.day) < (tanggal_lahir.month, tanggal_lahir.day):
        years -= 1
    return max(years, 0)


def _categorize_age(tanggal_lahir):
    age_years = _calculate_age_years(tanggal_lahir)
    if age_years is None:
        return None
    if age_years < 30:
        return "< 30 tahun"
    if age_years < 40:
        return "30-39 tahun"
    if age_years < 50:
        return "40-49 tahun"
    return "50 tahun ke atas"


def _calculate_position_months(start_date, reference_date=None):
    if not start_date:
        return None
    today = reference_date or date.today()
    total_months = (today.year - start_date.year) * 12 + (today.month - start_date.month)
    if today.day < start_date.day:
        total_months -= 1
    return max(total_months, 0)


def _build_admin_monitoring_sections(personil_rows, reference_date=None):
    today = reference_date or date.today()
    sections = [
        {
            "key": "perwira_over_2_years",
            "title": "Perwira dengan Lama Jabatan > 2 Tahun",
            "description": "Personil militer strata Perwira yang sudah menempati jabatan aktif lebih dari 2 tahun.",
            "empty_message": "Tidak ada data",
            "items": [],
        },
        {
            "key": "kodiklatal_over_5_years",
            "title": "Bintara/Tamtama Lulusan Kodiklatal dengan Lama Jabatan Minimal 5 Tahun",
            "description": "Monitoring personil militer strata Bintara atau Tamtama lulusan Kodiklatal dengan masa jabatan aktif minimal 5 tahun.",
            "empty_message": "Tidak ada data",
            "items": [],
        },
        {
            "key": "satdik_over_10_years",
            "title": "Bintara/Tamtama Lulusan Satdik III dengan Lama Jabatan Minimal 10 Tahun",
            "description": "Monitoring personil militer strata Bintara atau Tamtama lulusan Satdik III dengan masa jabatan aktif minimal 10 tahun.",
            "empty_message": "Tidak ada data",
            "items": [],
        },
    ]

    for personil in personil_rows:
        if not personil.is_militer:
            continue

        current_position = personil.current_riwayat_jabatan
        start_date = current_position.tanggal_mulai_jabatan if current_position else None
        if not start_date:
            continue

        total_months = _calculate_position_months(start_date, today)
        if total_months is None:
            continue

        item = {
            "id": personil.id,
            "nama": personil.nama,
            "nrp": personil.nrp or "-",
            "strata_militer": personil.strata_militer or "-",
            "pangkat_aktif": personil.pangkat_aktif,
            "jabatan_aktif": personil.jabatan_aktif,
            "unit_kerja": _get_active_unit(personil),
            "lama_jabatan": personil.get_lama_jabatan(today),
            "asal_lulusan": personil.asal_lulusan or "-",
            "tanggal_mulai_jabatan": start_date,
        }

        if personil.strata_militer == "Perwira" and total_months > 24:
            sections[0]["items"].append(item)
            continue

        if personil.strata_militer not in {"Bintara", "Tamtama"}:
            continue

        if personil.asal_lulusan == "Kodiklatal" and total_months >= 60:
            sections[1]["items"].append(item)
        elif personil.asal_lulusan == "Satdik III" and total_months >= 120:
            sections[2]["items"].append(item)

    for section in sections:
        section["items"] = sorted(
            section["items"],
            key=lambda item: (item["tanggal_mulai_jabatan"], item["nama"].lower()),
        )
    return sections


def _get_active_unit(personil):
    current_position = personil.current_riwayat_jabatan
    if current_position:
        for value in [current_position.sub_satker, current_position.satker, current_position.kewasgiatan, current_position.kotama]:
            if value:
                return value
    return personil.satuan or "-"


def _current_filter_params():
    query, satuan = _get_filter_values()
    params = {}
    if query:
        params["q"] = query
    if satuan:
        params["satuan"] = satuan
    return params


def _build_query_params(**updates):
    params = dict(request.args)
    for key, value in updates.items():
        if value in (None, "", 1):
            params.pop(key, None)
        else:
            params[key] = value
    return params


def _get_form_data():
    return {
        "jenis_personil": request.form.get("jenis_personil", "militer").strip(),
        "nama": request.form.get("nama", "").strip(),
        "nrp": request.form.get("nrp", "").strip(),
        "nip": request.form.get("nip", "").strip(),
        "korps": request.form.get("korps", "").strip(),
        "kelompok_militer": request.form.get("kelompok_militer", "").strip(),
        "pangkat_militer": request.form.get("pangkat_militer", "").strip(),
        "asal_lulusan": request.form.get("asal_lulusan", "").strip(),
        "tmt_tni": request.form.get("tmt_tni", "").strip(),
        "tmt_fiktif": request.form.get("tmt_fiktif", "").strip(),
        "golongan_pns": request.form.get("golongan_pns", "").strip(),
        "ruang_pns": request.form.get("ruang_pns", "").strip(),
        "tmt_pns": request.form.get("tmt_pns", "").strip(),
        "tempat_lahir": request.form.get("tempat_lahir", "").strip(),
        "tanggal_lahir": request.form.get("tanggal_lahir", "").strip(),
        "jenis_kelamin": request.form.get("jenis_kelamin", "").strip(),
        "suku": request.form.get("suku", "").strip(),
        "agama": request.form.get("agama", "").strip(),
        "status_pernikahan": request.form.get("status_pernikahan", "").strip(),
        "akomodasi": request.form.get("akomodasi", "").strip(),
        "alamat": request.form.get("alamat", "").strip(),
        "no_hp": request.form.get("no_hp", "").strip(),
        "email": request.form.get("email", "").strip(),
        "profesi": request.form.get("profesi", "").strip(),
        "formasi_jabatan_id": request.form.get("formasi_jabatan_id", "").strip(),
        "jabatan": request.form.get("jabatan", "").strip(),
        "satuan": request.form.get("satuan", "").strip(),
        "tanggal_masuk": request.form.get("tanggal_masuk", "").strip(),
        "kedudukan_dinas": request.form.get("kedudukan_dinas", "Definitif").strip() or "Definitif",
        "bko_satuan_asal": request.form.get("bko_satuan_asal", "").strip(),
        "bko_tanggal_mulai": request.form.get("bko_tanggal_mulai", "").strip(),
        "bko_tanggal_selesai": request.form.get("bko_tanggal_selesai", "").strip(),
        "bko_dasar_nomor_surat": request.form.get("bko_dasar_nomor_surat", "").strip(),
        "bko_keterangan": request.form.get("bko_keterangan", "").strip(),
        "keterangan": request.form.get("keterangan", "").strip(),
        "foto": request.files.get("foto"),
    }


def _validate_form(form_data, personil_id=None):
    errors = []
    jenis_personil = _normalize_personil_type(form_data.get("jenis_personil"))
    valid_personil_types = {value for value, _label in PERSONIL_TYPE_CHOICES}
    current_personil = db.session.get(Personil, personil_id) if personil_id else None

    if form_data.get("jenis_personil") not in valid_personil_types:
        errors.append("Jenis personil tidak valid.")

    if not form_data["nama"]:
        errors.append("Nama wajib diisi.")
    elif len(form_data["nama"]) < 3:
        errors.append("Nama minimal 3 karakter.")

    if not form_data["satuan"]:
        errors.append("Satuan wajib dipilih.")
    elif not _is_satuan_allowed(
        form_data["satuan"],
        include_value=current_personil.satuan if current_personil else None,
    ):
        errors.append("Satuan tidak ada dalam master satuan aktif.")
    elif _get_current_user() and _get_current_user().is_admin and not _admin_can_access_satuan(form_data["satuan"]):
        errors.append("Anda tidak memiliki akses ke satuan tersebut.")

    if not form_data["formasi_jabatan_id"]:
        errors.append("Formasi jabatan wajib dipilih.")
    else:
        formasi_record = _get_formasi_record(form_data["formasi_jabatan_id"])
        if not _is_formasi_allowed_for_personil(formasi_record, form_data, current_personil=current_personil):
            errors.append("Formasi jabatan tidak sesuai dengan satuan, jenis personil, atau target formasi yang dipilih.")

    if jenis_personil == "militer":
        if not form_data["nrp"]:
            errors.append("NRP wajib diisi untuk personil militer.")
        elif len(form_data["nrp"]) < 4:
            errors.append("NRP minimal 4 karakter.")
        else:
            existing = Personil.query.filter_by(nrp=form_data["nrp"]).first()
            if existing and existing.id != personil_id:
                errors.append("NRP sudah digunakan.")

        valid_military_groups = {value for value, _label in MILITARY_GROUP_CHOICES}
        if form_data["kelompok_militer"] not in valid_military_groups:
            errors.append("Strata militer wajib dipilih.")

        if not form_data["korps"]:
            errors.append("Korps wajib dipilih untuk personil militer.")
        elif not _is_korps_allowed_for_group(
            form_data["korps"],
            form_data["kelompok_militer"],
            include_value=(
                current_personil.korps
                if current_personil and _normalize_military_group_for_display(
                    current_personil.kelompok_militer,
                    current_personil.pangkat_militer,
                ) == form_data["kelompok_militer"]
                else None
            ),
        ):
            errors.append("Korps tidak sesuai dengan strata militer yang dipilih.")

        if not form_data["pangkat_militer"]:
            errors.append("Pangkat militer wajib dipilih.")
        elif not _is_rank_allowed_for_group(form_data["pangkat_militer"], form_data["kelompok_militer"]):
            errors.append("Pangkat militer tidak sesuai dengan strata militer yang dipilih.")

        if form_data["kelompok_militer"] in {"Bintara", "Tamtama"}:
            valid_asal_lulusan = {value for value, _label in ASAL_LULUSAN_CHOICES}
            if form_data["asal_lulusan"] not in valid_asal_lulusan:
                errors.append("Asal lulusan wajib dipilih untuk strata militer Bintara atau Tamtama.")
        elif form_data["asal_lulusan"]:
            errors.append("Asal lulusan hanya digunakan untuk strata militer Bintara atau Tamtama.")
    else:
        if not form_data["nip"]:
            errors.append("NIP wajib diisi untuk personil PNS.")
        elif len(form_data["nip"]) < 8:
            errors.append("NIP minimal 8 karakter.")
        else:
            existing = Personil.query.filter_by(nip=form_data["nip"]).first()
            if existing and existing.id != personil_id:
                errors.append("NIP sudah digunakan.")

    if not form_data["satuan"]:
        errors.append("Satuan wajib diisi.")

    if not form_data["tanggal_masuk"]:
        errors.append("Tanggal masuk wajib diisi.")
    else:
        try:
            tanggal_masuk = datetime.strptime(form_data["tanggal_masuk"], "%Y-%m-%d").date()
            if tanggal_masuk > datetime.today().date():
                errors.append("Tanggal masuk tidak boleh melebihi hari ini.")
        except ValueError:
            errors.append("Format tanggal masuk tidak valid.")

    for field_name, field_label in [
        ("tmt_tni", "TMT TNI"),
        ("tmt_fiktif", "TMT Fiktif"),
        ("tmt_pns", "TMT PNS"),
        ("tanggal_lahir", "Tanggal lahir"),
    ]:
        if form_data.get(field_name):
            try:
                datetime.strptime(form_data[field_name], "%Y-%m-%d")
            except ValueError:
                errors.append(f"Format {field_label} tidak valid.")

    if form_data.get("kedudukan_dinas") not in KEDUDUKAN_DINAS_CHOICES:
        errors.append("Pilihan definitif / BKO tidak valid.")
    elif form_data.get("kedudukan_dinas") == "BKO":
        if not form_data.get("bko_satuan_asal"):
            errors.append("Satuan asal wajib diisi untuk personil BKO masuk.")
        for field_name, field_label in [
            ("bko_tanggal_mulai", "Tanggal mulai BKO"),
            ("bko_tanggal_selesai", "Tanggal selesai BKO"),
        ]:
            if not form_data.get(field_name):
                errors.append(f"{field_label} wajib diisi untuk personil BKO masuk.")
            else:
                try:
                    datetime.strptime(form_data[field_name], "%Y-%m-%d")
                except ValueError:
                    errors.append(f"Format {field_label} tidak valid.")
        if form_data.get("bko_tanggal_mulai") and form_data.get("bko_tanggal_selesai"):
            bko_start = _parse_optional_date(form_data["bko_tanggal_mulai"])
            bko_end = _parse_optional_date(form_data["bko_tanggal_selesai"])
            if bko_start and bko_end and bko_end < bko_start:
                errors.append("Tanggal selesai BKO tidak boleh lebih awal dari tanggal mulai BKO.")

    if form_data["email"] and "@" not in form_data["email"]:
        errors.append("Format email tidak valid.")

    legacy_agama = (current_personil.agama or "") if current_personil else ""
    if form_data.get("agama") and form_data["agama"] not in AGAMA_CHOICES and form_data["agama"] != legacy_agama:
        errors.append("Agama wajib dipilih dari pilihan yang tersedia.")

    if form_data.get("status_pernikahan") and form_data["status_pernikahan"] not in STATUS_PERNIKAHAN_CHOICES:
        errors.append("Status pernikahan tidak valid.")

    errors.extend(_validate_photo(form_data.get("foto")))
    return errors


def _validate_photo(file_storage):
    if not file_storage or not file_storage.filename:
        return []

    filename = file_storage.filename
    if "." not in filename:
        return ["Upload gagal. File foto harus memiliki ekstensi yang valid."]

    extension = filename.rsplit(".", 1)[1].lower()
    if extension not in current_app.config["ALLOWED_EXTENSIONS"]:
        return ["Upload gagal. Format foto hanya boleh JPG, JPEG, PNG, atau WEBP."]

    return []


def _build_personil_data(form_data, current_personil=None):
    jenis_personil = _normalize_personil_type(form_data.get("jenis_personil"))
    foto_filename = current_personil.foto_filename if current_personil else None
    old_photo_path = _uploaded_photo_path(foto_filename)
    foto = form_data.get("foto")

    if foto and foto.filename:
        foto_filename = _save_photo(foto)
        if old_photo_path and old_photo_path.exists():
            old_photo_path.unlink()

    compatibility_nrp = form_data["nrp"] or (current_personil.nrp if current_personil else None)
    if jenis_personil == "pns" and not compatibility_nrp:
        compatibility_nrp = f"PNS-{form_data['nip']}"

    formasi_record = _get_formasi_record(form_data.get("formasi_jabatan_id"))
    jabatan_value = formasi_record.nama_jabatan if formasi_record else form_data.get("jabatan", "")

    return {
        "jenis_personil": jenis_personil,
        "nama": form_data["nama"],
        "nrp": compatibility_nrp,
        "nip": form_data["nip"] or (current_personil.nip if current_personil else None),
        "korps": (
            form_data["korps"] or None
            if jenis_personil == "militer"
            else (current_personil.korps if current_personil else None)
        ),
        "kelompok_militer": (
            form_data["kelompok_militer"] or None
            if jenis_personil == "militer"
            else None
        ),
        "pangkat_militer": (
            form_data["pangkat_militer"] or None
            if jenis_personil == "militer"
            else None
        ),
        "asal_lulusan": (
            form_data["asal_lulusan"] or None
            if jenis_personil == "militer" and form_data["kelompok_militer"] in {"Bintara", "Tamtama"}
            else None
        ),
        "tmt_tni": (
            _parse_optional_date(form_data["tmt_tni"]) or (
                current_personil.tmt_tni
                if current_personil and current_personil.tmt_tni
                else datetime.strptime(form_data["tanggal_masuk"], "%Y-%m-%d").date()
            )
            if jenis_personil == "militer"
            else (current_personil.tmt_tni if current_personil else None)
        ),
        "tmt_fiktif": (
            _parse_optional_date(form_data["tmt_fiktif"])
            if jenis_personil == "militer"
            else (current_personil.tmt_fiktif if current_personil else None)
        ),
        "golongan_pns": (
            form_data["golongan_pns"] or None
            if jenis_personil == "pns"
            else (current_personil.golongan_pns if current_personil else None)
        ),
        "ruang_pns": (
            form_data["ruang_pns"] or None
            if jenis_personil == "pns"
            else (current_personil.ruang_pns if current_personil else None)
        ),
        "tmt_pns": (
            _parse_optional_date(form_data["tmt_pns"])
            if jenis_personil == "pns"
            else (current_personil.tmt_pns if current_personil else None)
        ),
        "tempat_lahir": form_data["tempat_lahir"] or None,
        "tanggal_lahir": _parse_optional_date(form_data["tanggal_lahir"]),
        "jenis_kelamin": form_data["jenis_kelamin"] or None,
        "suku": form_data["suku"] or None,
        "agama": form_data["agama"] or None,
        "status_pernikahan": form_data["status_pernikahan"] or None,
        "akomodasi": form_data["akomodasi"] or None,
        "alamat": form_data["alamat"] or None,
        "no_hp": form_data["no_hp"] or None,
        "email": form_data["email"] or None,
        "profesi": form_data["profesi"] or None,
        "jabatan": jabatan_value,
        "satuan": form_data["satuan"],
        "tanggal_masuk": datetime.strptime(form_data["tanggal_masuk"], "%Y-%m-%d").date(),
        "kedudukan_dinas": form_data.get("kedudukan_dinas") or "Definitif",
        "bko_satuan_asal": (form_data["bko_satuan_asal"] or None) if form_data.get("kedudukan_dinas") == "BKO" else None,
        "bko_tanggal_mulai": _parse_optional_date(form_data["bko_tanggal_mulai"]) if form_data.get("kedudukan_dinas") == "BKO" else None,
        "bko_tanggal_selesai": _parse_optional_date(form_data["bko_tanggal_selesai"]) if form_data.get("kedudukan_dinas") == "BKO" else None,
        "bko_dasar_nomor_surat": (form_data["bko_dasar_nomor_surat"] or None) if form_data.get("kedudukan_dinas") == "BKO" else None,
        "bko_keterangan": (form_data["bko_keterangan"] or None) if form_data.get("kedudukan_dinas") == "BKO" else None,
        "keterangan": form_data["keterangan"],
        "foto_filename": foto_filename,
    }


def _empty_personil_form_data():
    return {
        "jenis_personil": "militer",
        "nama": "",
        "nrp": "",
        "nip": "",
        "korps": "",
        "kelompok_militer": "",
        "pangkat_militer": "",
        "asal_lulusan": "",
        "tmt_tni": "",
        "tmt_fiktif": "",
        "golongan_pns": "",
        "ruang_pns": "",
        "tmt_pns": "",
        "tempat_lahir": "",
        "tanggal_lahir": "",
        "jenis_kelamin": "",
        "suku": "",
        "agama": "",
        "status_pernikahan": "",
        "akomodasi": "",
        "alamat": "",
        "no_hp": "",
        "email": "",
        "profesi": "",
        "formasi_jabatan_id": "",
        "jabatan": "",
        "satuan": "",
        "tanggal_masuk": "",
        "kedudukan_dinas": "Definitif",
        "bko_satuan_asal": "",
        "bko_tanggal_mulai": "",
        "bko_tanggal_selesai": "",
        "bko_dasar_nomor_surat": "",
        "bko_keterangan": "",
        "keterangan": "",
    }


def _ensure_user_account_management_access(user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin:
        abort(403)


def _can_manage_penugasan_khusus(user=None):
    active_user = user or _get_current_user()
    return bool(active_user and (active_user.is_super_admin or getattr(active_user, "is_operator_disminpers", False)))


def _ensure_penugasan_khusus_access(user=None):
    if not _can_manage_penugasan_khusus(user):
        abort(403)


def _manageable_personil_query(user=None):
    active_user = user or _get_current_user()
    query = Personil.query
    if active_user and active_user.is_admin and not active_user.is_super_admin and not active_user.is_full_admin:
        allowed_satuan = sorted(_current_allowed_satuan_names(active_user))
        if not allowed_satuan:
            return query.filter(text("1 = 0"))
        query = query.filter(Personil.satuan.in_(allowed_satuan))
    return query


def _get_manageable_user_accounts(user=None):
    active_user = user or _get_current_user()
    query = User.query.filter_by(role="user")
    if active_user and active_user.is_admin and not active_user.is_super_admin and not active_user.is_full_admin:
        allowed_satuan = sorted(_current_allowed_satuan_names(active_user))
        if not allowed_satuan:
            return []
        query = query.join(Personil, User.personil_id == Personil.id).filter(Personil.satuan.in_(allowed_satuan))
    return query.order_by(User.username.asc()).all()


def _get_manageable_personil_options(user=None, include_personil_id=None):
    query = _manageable_personil_query(user)
    personil_rows = query.order_by(Personil.nama.asc()).all()
    used_personil_ids = {
        account.personil_id
        for account in User.query.filter_by(role="user", is_active=True).all()
        if account.personil_id and account.personil_id != include_personil_id
    }
    return [personil for personil in personil_rows if personil.id not in used_personil_ids or personil.id == include_personil_id]


def _can_delete_user_permanently(user=None):
    active_user = user or _get_current_user()
    if not active_user or not active_user.is_admin:
        return False
    if active_user.is_super_admin:
        return True
    return getattr(active_user, "is_operator_disminpers", False)


def _ensure_manageable_user_account(user_account, user=None):
    active_user = user or _get_current_user()
    _ensure_user_account_management_access(active_user)
    if user_account.role != "user":
        abort(403)
    if active_user.is_super_admin:
        return
    if not user_account.personil or not _admin_can_access_satuan(user_account.personil.satuan, user=active_user):
        abort(403)


def _get_user_account_form_data():
    return {
        "username": request.form.get("username", "").strip(),
        "password": request.form.get("password", ""),
        "is_active": request.form.get("is_active", "0") == "1",
        "personil_id": request.form.get("personil_id", type=int),
    }


def _personil_login_id(personil):
    if not personil:
        return ""
    if getattr(personil, "is_pns", False):
        return (personil.nip or "").strip()
    return (personil.nrp or "").strip()


def _personil_login_label(personil):
    if not personil:
        return "NRP / NIP"
    return "NIP" if getattr(personil, "is_pns", False) else "NRP"


def _personil_default_password(personil):
    if not personil or not personil.tanggal_lahir:
        return ""
    return personil.tanggal_lahir.strftime("%d%m%Y")


def _validate_automatic_user_account_personil(personil, current_user_account=None, allow_reactivate=True):
    errors = []
    if not personil:
        return ["Personil terkait wajib dipilih."]

    login_id = _personil_login_id(personil)
    login_label = _personil_login_label(personil)
    if not login_id:
        errors.append(f"{login_label} personil wajib tersedia sebelum akun user dibuat.")

    if not personil.tanggal_lahir:
        errors.append("Tanggal lahir personil wajib tersedia untuk password awal.")

    if login_id:
        existing_username = User.query.filter_by(username=login_id).first()
        if existing_username and (not current_user_account or existing_username.id != current_user_account.id):
            can_reuse_inactive_personil_account = (
                allow_reactivate
                and existing_username.role == "user"
                and existing_username.personil_id == personil.id
                and not existing_username.is_active
            )
            if not can_reuse_inactive_personil_account:
                errors.append(f"Login ID {login_id} sudah digunakan oleh akun lain.")

    existing_personil_users = User.query.filter_by(personil_id=personil.id, role="user").all()
    for existing_user in existing_personil_users:
        if current_user_account and existing_user.id == current_user_account.id:
            continue
        if existing_user.is_active:
            errors.append("Personil tersebut sudah memiliki akun user aktif. Gunakan reset password atau nonaktifkan akun lama bila diperlukan.")
            break
        if not allow_reactivate:
            errors.append("Personil tersebut sudah memiliki akun user nonaktif. Aktifkan ulang atau edit akun yang sudah ada.")
            break

    return errors


def _create_or_activate_automatic_user_account(personil, is_active=True):
    login_id = _personil_login_id(personil)
    default_password = _personil_default_password(personil)
    existing_user = User.query.filter_by(personil_id=personil.id, role="user").order_by(User.id.asc()).first()

    if existing_user:
        existing_user.username = login_id
        existing_user.password_hash = generate_password_hash(default_password)
        existing_user.is_active = is_active
        existing_user.must_change_password = True
        existing_user.updated_at = datetime.utcnow()
        return existing_user, "reactivated"

    user_account = User(
        username=login_id,
        password_hash=generate_password_hash(default_password),
        role="user",
        is_active=is_active,
        personil_id=personil.id,
        must_change_password=True,
        is_full_admin=False,
        admin_permissions="",
    )
    db.session.add(user_account)
    return user_account, "created"


def _validate_self_password_change(user, new_password, confirm_password):
    errors = []
    new_password = new_password or ""
    confirm_password = confirm_password or ""

    if len(new_password) < PASSWORD_MIN_LENGTH:
        errors.append(f"Password baru minimal {PASSWORD_MIN_LENGTH} karakter.")
    if new_password != confirm_password:
        errors.append("Konfirmasi password tidak sama.")
    if user and new_password and check_password_hash(user.password_hash, new_password):
        errors.append("Password baru tidak boleh sama dengan password saat ini.")
    if user and user.personil:
        default_password = _personil_default_password(user.personil)
        if default_password and new_password == default_password:
            errors.append("Password baru tidak boleh sama dengan password awal tanggal lahir.")

    return errors


def _validate_user_account_form(form_data, creating=False, current_user_account=None):
    errors = []
    current_user = _get_current_user()

    personil = db.session.get(Personil, form_data["personil_id"]) if form_data["personil_id"] else None
    errors.extend(_validate_automatic_user_account_personil(personil, current_user_account=current_user_account, allow_reactivate=False))
    if personil:
        if current_user and current_user.is_admin and not current_user.is_super_admin and not _admin_can_access_satuan(personil.satuan, user=current_user):
            errors.append("Anda tidak memiliki akses untuk membuat atau mengelola user pada satuan tersebut.")

    return errors


def _user_account_to_form_data(user_account):
    return {
        "username": user_account.username,
        "is_active": "1" if user_account.is_active else "0",
        "personil_id": user_account.personil_id or "",
    }


def _get_user_form_data():
    allowed_satuan_ids = []
    seen_satuan_ids = set()
    for value in request.form.getlist("allowed_satuan_ids"):
        if not value.isdigit() or value in seen_satuan_ids:
            continue
        seen_satuan_ids.add(value)
        allowed_satuan_ids.append(value)

    return {
        "username": request.form.get("username", "").strip(),
        "password": request.form.get("password", ""),
        "role": request.form.get("role", "").strip(),
        "is_active": request.form.get("is_active", "0") == "1",
        "personil_id": request.form.get("personil_id", type=int),
        "is_full_admin": request.form.get("is_full_admin", "0") == "1",
        "admin_permissions": _normalize_admin_permissions(request.form.getlist("admin_permissions")),
        "allowed_satuan_ids": allowed_satuan_ids,
    }


def _validate_user_form(form_data, creating=False, current_user_account=None):
    errors = []

    if form_data["role"] not in USER_ROLE_CHOICES:
        errors.append("Role tidak valid.")

    if form_data["role"] == "user":
        personil = db.session.get(Personil, form_data["personil_id"]) if form_data["personil_id"] else None
        errors.extend(_validate_automatic_user_account_personil(personil, current_user_account=current_user_account, allow_reactivate=False))
    else:
        if not form_data["username"]:
            errors.append("Username wajib diisi.")
        else:
            existing = User.query.filter_by(username=form_data["username"]).first()
            if existing and (not current_user_account or existing.id != current_user_account.id):
                errors.append("Username sudah digunakan.")

        if creating and len(form_data["password"]) < PASSWORD_MIN_LENGTH:
            errors.append(f"Password minimal {PASSWORD_MIN_LENGTH} karakter.")

    if form_data["role"] != "user" and form_data["personil_id"]:
        if not db.session.get(Personil, form_data["personil_id"]):
            errors.append("Personil terkait tidak ditemukan.")

    if _is_admin_managed_role_value(form_data["role"]):
        if not form_data["admin_permissions"] and not form_data["is_full_admin"]:
            errors.append("Admin terbatas wajib memiliki minimal satu permission operasional.")
        if form_data["allowed_satuan_ids"]:
            valid_satuan_ids = {
                str(item.id)
                for item in MasterSatuan.query.filter(MasterSatuan.id.in_(form_data["allowed_satuan_ids"])).all()
            }
            if set(form_data["allowed_satuan_ids"]) != valid_satuan_ids:
                errors.append("Ada satuan akses admin yang tidak valid.")
        if not form_data["is_full_admin"] and not form_data["allowed_satuan_ids"]:
            errors.append("Admin terbatas wajib memiliki minimal satu satuan tanggung jawab.")
    else:
        if form_data["is_full_admin"]:
            errors.append("Admin penuh hanya berlaku untuk role admin atau operator.")
        if form_data["admin_permissions"]:
            errors.append("Permission admin hanya berlaku untuk role admin atau operator.")
        if form_data["allowed_satuan_ids"]:
            errors.append("Daftar satuan akses hanya berlaku untuk role admin atau operator.")

    return errors


def _user_to_form_data(user_account):
    allowed_satuan_ids = []
    seen_satuan_ids = set()
    for link in user_account.allowed_satuan_links:
        satuan_id = str(link.satuan_id)
        if satuan_id in seen_satuan_ids:
            continue
        seen_satuan_ids.add(satuan_id)
        allowed_satuan_ids.append(satuan_id)

    return {
        "username": user_account.username,
        "role": user_account.role,
        "is_active": "1" if user_account.is_active else "0",
        "personil_id": user_account.personil_id or "",
        "is_full_admin": "1" if user_account.is_full_admin else "0",
        "admin_permissions": sorted(user_account.permission_set),
        "allowed_satuan_ids": allowed_satuan_ids,
    }


def _sync_user_allowed_satuan_links(user_account, allowed_satuan_ids):
    normalized_ids = []
    seen_ids = set()
    for value in allowed_satuan_ids or []:
        satuan_id = int(value)
        if satuan_id in seen_ids:
            continue
        seen_ids.add(satuan_id)
        normalized_ids.append(satuan_id)

    existing_links_by_satuan = {}
    duplicate_links = []
    for link in list(user_account.allowed_satuan_links):
        if link.satuan_id in existing_links_by_satuan:
            duplicate_links.append(link)
            continue
        existing_links_by_satuan[link.satuan_id] = link

    for duplicate_link in duplicate_links:
        db.session.delete(duplicate_link)

    selected_ids = set(normalized_ids)
    existing_ids = set(existing_links_by_satuan.keys())

    for satuan_id in existing_ids - selected_ids:
        db.session.delete(existing_links_by_satuan[satuan_id])

    for satuan_id in normalized_ids:
        if satuan_id not in existing_links_by_satuan:
            user_account.allowed_satuan_links.append(AdminAllowedSatuan(satuan_id=satuan_id))


def _parse_optional_date(value):
    if not value:
        return None
    return datetime.strptime(value, "%Y-%m-%d").date()


def _parse_optional_date_safe(value):
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError:
        return None


def _clean_reference_value(value):
    if value is None:
        return ""
    cleaned = str(value).strip()
    if cleaned.lower() in {"none", "null", "nan"}:
        return ""
    return cleaned


def _record_login_history(username, user=None, status="gagal"):
    try:
        user_agent = (request.headers.get("User-Agent") or "")[:255]
        db.session.add(
            LoginHistory(
                user_id=user.id if user else None,
                username=(username or (user.username if user else "") or "").strip() or None,
                role=user.role if user else None,
                status=status,
                ip_address=(request.headers.get("X-Forwarded-For") or request.remote_addr or "")[:80] or None,
                user_agent=user_agent or None,
                login_at=datetime.utcnow(),
            )
        )
        db.session.commit()
    except Exception:
        db.session.rollback()


def _get_csrf_token():
    token = session.get("csrf_token")
    if not token:
        token = secrets.token_urlsafe(32)
        session["csrf_token"] = token
    return token


def _validate_csrf_token():
    if request.endpoint == "static":
        return
    expected = session.get("csrf_token")
    provided = request.form.get("csrf_token") or request.headers.get("X-CSRFToken")
    if not expected or not provided or not secrets.compare_digest(str(expected), str(provided)):
        abort(400)


def _configure_logging(app):
    log_path = Path(app.config["LOG_FILE"])
    level = getattr(logging, app.config["LOG_LEVEL"].upper(), logging.INFO)
    app.logger.setLevel(level)
    formatter = logging.Formatter("%(asctime)s %(levelname)s %(name)s %(message)s")

    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        handler = logging.FileHandler(log_path, encoding="utf-8")
    except OSError as exc:
        handler = logging.StreamHandler()
        handler.setFormatter(formatter)
        handler.setLevel(level)
        app.logger.addHandler(handler)
        app.logger.warning("Gagal membuka log file %s (%s). Fallback ke stderr.", log_path, exc)
        return

    handler.setFormatter(formatter)
    handler.setLevel(level)
    app.logger.addHandler(handler)


def _audit_action_from_request(response):
    endpoint = request.endpoint or ""
    if "export" in endpoint or request.path.endswith((".csv", ".xlsx", ".pdf", ".docx")):
        return "export"
    if request.method == "POST":
        if any(keyword in endpoint for keyword in ("delete", "hapus")):
            return "delete"
        if request.form.get("item_id") or request.args.get("edit_id"):
            return "update"
        return "create"
    if request.method in {"PUT", "PATCH"}:
        return "update"
    if request.method == "DELETE":
        return "delete"
    if endpoint == "login" and request.method == "POST":
        return "login"
    return None


def _record_audit_after_request(response):
    if request.endpoint == "static" or response.status_code >= 400:
        return
    action = _audit_action_from_request(response)
    if not action:
        return
    try:
        user = _get_current_user()
        db.session.add(
            AuditLog(
                user_id=user.id if user else None,
                username=user.username if user else request.form.get("username"),
                role=user.role if user else None,
                action=action,
                endpoint=request.endpoint,
                method=request.method,
                path=request.path[:500],
                ip_address=(request.headers.get("X-Forwarded-For") or request.remote_addr or "")[:80] or None,
                status_code=response.status_code,
                detail=f"query={dict(request.args)}",
                created_at=datetime.utcnow(),
            )
        )
        db.session.commit()
    except Exception:
        db.session.rollback()


def _get_backup_setting():
    setting = BackupSetting.query.order_by(BackupSetting.id.asc()).first()
    if setting:
        return setting
    setting = BackupSetting(automatic_enabled=False, created_at=datetime.utcnow(), updated_at=datetime.utcnow())
    db.session.add(setting)
    db.session.commit()
    return setting


def _record_backup_log(jenis, status, user=None, filename=None, lokasi=None, keterangan=None, error_message=None):
    record = BackupLog(
        jenis=jenis,
        status=status,
        filename=filename,
        lokasi=lokasi,
        keterangan=keterangan,
        error_message=error_message,
        user_id=user.id if user else None,
        created_at=datetime.utcnow(),
    )
    db.session.add(record)
    db.session.commit()
    return record


def _database_backup_source_path():
    database_path = db.engine.url.database
    if not database_path:
        raise RuntimeError("Lokasi database tidak ditemukan.")
    path = Path(database_path)
    if not path.exists() and str(path).startswith("/") and len(str(path)) > 3 and str(path)[2] == ":":
        path = Path(str(path)[1:])
    if not path.is_absolute():
        path = (BASE_DIR / path).resolve()
    if not path.exists():
        raise RuntimeError(f"File database tidak ditemukan: {path}")
    return path


def _backup_filename(jenis, created_at=None):
    timestamp = (created_at or datetime.utcnow()).strftime("%Y%m%d_%H%M%S")
    return f"database_personil_{jenis}_{timestamp}.zip"


def _write_backup_archive(destination_path, jenis, user=None):
    destination_path = Path(destination_path)
    database_path = _database_backup_source_path() if not db.engine.url.drivername.startswith("postgresql") else None
    metadata = {
        "aplikasi": "Database Personil Koarmada III",
        "jenis_backup": jenis,
        "dibuat_pada_utc": datetime.utcnow().isoformat(timespec="seconds"),
        "dibuat_oleh": user.username if user else None,
        "role": user.role if user else None,
        "database": "postgresql" if db.engine.url.drivername.startswith("postgresql") else database_path.name,
    }
    upload_dir = Path(current_app.config["UPLOAD_FOLDER"])

    with ZipFile(destination_path, "w", compression=ZIP_DEFLATED) as archive:
        if db.engine.url.drivername.startswith("postgresql"):
            dump_data = _create_postgres_dump_bytes()
            archive.writestr("database_personil.pg_dump", dump_data)
        else:
            archive.write(database_path, arcname=database_path.name)
        archive.writestr("metadata_backup.json", json.dumps(metadata, ensure_ascii=False, indent=2))
        if upload_dir.exists() and upload_dir.is_dir():
            for upload_file in upload_dir.rglob("*"):
                if upload_file.is_file():
                    archive.write(upload_file, arcname=str(Path("uploads") / upload_file.relative_to(upload_dir)))


def _create_postgres_dump_bytes():
    database_url = db.engine.url
    env = os.environ.copy()
    if database_url.password:
        env["PGPASSWORD"] = database_url.password
    command = [
        "pg_dump",
        "--format=custom",
        "--no-owner",
        "--no-privileges",
    ]
    if database_url.host:
        command.extend(["--host", database_url.host])
    if database_url.port:
        command.extend(["--port", str(database_url.port)])
    if database_url.username:
        command.extend(["--username", database_url.username])
    if database_url.database:
        command.extend(["--dbname", database_url.database])
    result = subprocess.run(
        command,
        check=False,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        env=env,
    )
    if result.returncode != 0:
        raise RuntimeError(result.stderr.decode("utf-8", errors="ignore") or "pg_dump gagal dijalankan.")
    return result.stdout


def _create_backup_archive_stream(jenis, user=None):
    filename = _backup_filename(jenis)
    with TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir) / filename
        _write_backup_archive(temp_path, jenis, user=user)
        stream = BytesIO(temp_path.read_bytes())
    stream.seek(0)
    return filename, stream


def _validate_server_backup_path(raw_path):
    path_text = (raw_path or "").strip()
    if not path_text:
        return {"valid": False, "message": "Folder backup server belum diisi."}
    try:
        path = Path(path_text).expanduser()
    except (OSError, RuntimeError, ValueError) as exc:
        return {"valid": False, "message": f"Path folder backup server tidak valid: {exc}"}
    if not path.exists():
        return {"valid": False, "message": "Folder backup server tidak ditemukan."}
    if not path.is_dir():
        return {"valid": False, "message": "Path backup server bukan folder."}
    try:
        test_file = path / f".backup_write_test_{uuid4().hex}.tmp"
        test_file.write_text("ok", encoding="utf-8")
        test_file.unlink(missing_ok=True)
    except OSError as exc:
        return {"valid": False, "message": f"Folder backup server tidak bisa ditulis: {exc}"}
    return {"valid": True, "message": "Folder backup server valid dan bisa ditulis."}


def _first_workday_in_first_week(year, month):
    for day in range(1, 8):
        candidate = date(year, month, day)
        if candidate.weekday() < 5:
            return candidate
    return date(year, month, 1)


def _is_automatic_backup_due(now=None):
    now = now or datetime.now()
    scheduled_date = _first_workday_in_first_week(now.year, now.month)
    return now.date() == scheduled_date and now.time() >= time(13, 0)


def _automatic_backup_already_logged_today(now=None):
    now = now or datetime.now()
    start_at = datetime.combine(now.date(), datetime.min.time())
    end_at = datetime.combine(now.date(), datetime.max.time())
    return BackupLog.query.filter(
        BackupLog.jenis == "otomatis",
        BackupLog.created_at >= start_at,
        BackupLog.created_at <= end_at,
    ).first() is not None


def _run_automatic_backup_if_due(user=None):
    setting = _get_backup_setting()
    if not setting.automatic_enabled or not _is_automatic_backup_due() or _automatic_backup_already_logged_today():
        return

    path_status = _validate_server_backup_path(setting.server_backup_path)
    if not path_status["valid"]:
        _record_backup_log(
            jenis="otomatis",
            status="gagal",
            user=user,
            lokasi=setting.server_backup_path,
            error_message=path_status["message"],
            keterangan="Backup otomatis gagal karena folder server tidak valid.",
        )
        return

    filename = _backup_filename("otomatis")
    target_path = Path(setting.server_backup_path) / filename
    try:
        _write_backup_archive(target_path, "otomatis", user=user)
    except Exception as exc:
        _record_backup_log(
            jenis="otomatis",
            status="gagal",
            user=user,
            filename=filename,
            lokasi=str(target_path),
            error_message=str(exc),
            keterangan="Backup otomatis gagal dibuat.",
        )
    else:
        _record_backup_log(
            jenis="otomatis",
            status="berhasil",
            user=user,
            filename=filename,
            lokasi=str(target_path),
            keterangan="Backup otomatis berhasil disimpan di folder server.",
        )


def _maybe_run_due_automatic_backup():
    user = _get_current_user()
    if not _can_manage_backup_data(user):
        return
    try:
        _run_automatic_backup_if_due(user=user)
    except Exception:
        db.session.rollback()


def _last_successful_manual_backup():
    return (
        BackupLog.query.filter_by(jenis="manual", status="berhasil")
        .order_by(BackupLog.created_at.desc(), BackupLog.id.desc())
        .first()
    )


def _get_manual_backup_notice(reference_date=None):
    last_backup = _last_successful_manual_backup()
    if not last_backup:
        return {
            "show": True,
            "message": "Sudah dua minggu belum backup manual",
            "days": None,
            "detail": "Belum ada backup manual berhasil yang tercatat.",
        }
    today = reference_date or date.today()
    days = (today - last_backup.created_at.date()).days
    if days <= 14:
        return {"show": False, "message": "", "days": days, "detail": ""}
    return {
        "show": True,
        "message": "Sudah dua minggu belum backup manual",
        "days": days,
        "detail": f"Backup manual berhasil terakhir tercatat {days} hari lalu.",
    }


def _maybe_flash_manual_backup_notice():
    user = _get_current_user()
    if not user or not getattr(user, "is_operator_disminpers", False):
        return
    if session.get("manual_backup_notice_shown"):
        return
    notice = _get_manual_backup_notice()
    if not notice["show"]:
        return
    detail = f" ({notice['days']} hari)" if notice.get("days") is not None else ""
    flash(f"{notice['message']}{detail}.", "warning")
    session["manual_backup_notice_shown"] = True


def _format_date_input(value):
    if not value:
        return ""
    return value.strftime("%Y-%m-%d")


def _format_display_value(value):
    if value in (None, ""):
        return "-"
    if hasattr(value, "strftime"):
        return value.strftime("%d-%m-%Y")
    return value


def _normalize_personil_type(value):
    return "pns" if value == "pns" else "militer"


def _get_workspace_tab_rows(jenis_personil):
    return EDIT_TAB_ROWS_BY_TYPE[_normalize_personil_type(jenis_personil)]


def _get_allowed_workspace_tabs(jenis_personil):
    return [item for row in _get_workspace_tab_rows(jenis_personil) for item in row]


def _get_workspace_tab_sections(jenis_personil):
    return WORKSPACE_TAB_SECTIONS_BY_TYPE[_normalize_personil_type(jenis_personil)]


def _normalize_edit_tab(value, jenis_personil="militer"):
    allowed_tabs = _get_allowed_workspace_tabs(jenis_personil)
    if value in allowed_tabs:
        return value

    for tab_key, section_keys in _get_workspace_tab_sections(jenis_personil).items():
        if value in section_keys:
            return tab_key

    return "identitas"


def _relation_available_for_personil_type(relation_key, jenis_personil):
    relation_config = RELATION_CONFIG.get(relation_key)
    if not relation_config:
        return False
    return _normalize_personil_type(jenis_personil) in relation_config.get("personil_types", {"militer", "pns"})


def _get_workspace_personil_type(personil=None, form_data=None):
    if personil:
        return _normalize_personil_type(personil.jenis_personil)
    if form_data:
        return _normalize_personil_type(form_data.get("jenis_personil"))
    return "militer"


def _rank_choices_for_group(kelompok_militer):
    return MILITARY_RANK_CHOICES_BY_GROUP.get(kelompok_militer, ALL_MILITARY_RANK_CHOICES)


def _get_rank_group(pangkat):
    for group_name, choices in MILITARY_RANK_CHOICES_BY_GROUP.items():
        if any(choice_value == pangkat for choice_value, _choice_label in choices):
            return group_name
    return None


def _is_rank_allowed_for_group(pangkat, kelompok_militer):
    if not pangkat or not kelompok_militer:
        return False
    return any(choice_value == pangkat for choice_value, _choice_label in _rank_choices_for_group(kelompok_militer))


def _normalize_military_group_for_display(kelompok_militer, pangkat=None):
    inferred_group = _get_rank_group(pangkat)
    if inferred_group:
        return inferred_group
    return kelompok_militer or ""


def _get_pangkat_choices(include_value=None):
    choices = []
    seen = set()
    for value, _label in ALL_MILITARY_RANK_CHOICES:
        if value in seen:
            continue
        seen.add(value)
        choices.append(value)

    legacy_values = set()
    for value in db.session.query(Personil.pangkat_militer).filter(Personil.pangkat_militer.is_not(None), Personil.pangkat_militer != "").all():
        if value[0]:
            legacy_values.add(value[0].strip())
    for value in db.session.query(RiwayatPangkat.pangkat).filter(RiwayatPangkat.pangkat.is_not(None), RiwayatPangkat.pangkat != "").all():
        if value[0]:
            legacy_values.add(value[0].strip())
    for value in db.session.query(MasterJabatanAktif.pangkat_target).filter(
        MasterJabatanAktif.pangkat_target.is_not(None),
        MasterJabatanAktif.pangkat_target != "",
    ).all():
        if value[0]:
            legacy_values.add(value[0].strip())

    if include_value:
        include_value = include_value.strip()
        if include_value:
            legacy_values.add(include_value)

    for value in sorted(legacy_values, key=lambda item: item.lower()):
        if value in seen:
            continue
        seen.add(value)
        choices.append(value)

    return choices


def _to_choice_pairs(raw_choices):
    pairs = []
    for item in raw_choices or []:
        if isinstance(item, dict):
            value = item.get("value")
            label = item.get("label", value)
        elif isinstance(item, (list, tuple)):
            if not item:
                continue
            value = item[0]
            label = item[1] if len(item) > 1 else item[0]
        else:
            value = item
            label = item
        if value in (None, ""):
            continue
        pairs.append((value, label))
    return pairs


def _normalize_korps_group(strata_militer):
    if strata_militer in {"PATI", "Perwira"}:
        return "Perwira"
    if strata_militer in {"Bintara", "Tamtama"}:
        return strata_militer
    return None


def _normalize_formasi_strata(strata_value):
    return strata_value if strata_value in FORMASI_STRATA_CHOICES else None


def _parse_korps_target_values(raw_values):
    if raw_values is None:
        return []
    if isinstance(raw_values, str):
        values = raw_values.split(",")
    elif isinstance(raw_values, (list, tuple, set)):
        values = []
        for item in raw_values:
            if isinstance(item, str):
                values.extend(item.split(","))
            elif item is not None:
                values.append(str(item))
    else:
        values = [str(raw_values)]
    return [item.strip() for item in values if str(item).strip()]


def _normalize_korps_target_values(raw_values, strata_jabatan=None):
    parsed_values = _parse_korps_target_values(raw_values)
    seen = []
    for value in parsed_values:
        if value not in seen:
            seen.append(value)

    if FORMASI_ALL_KORPS_VALUE in seen:
        return [FORMASI_ALL_KORPS_VALUE]

    if strata_jabatan and strata_jabatan in FORMASI_KORPS_CHOICES_BY_STRATA:
        valid_values = {value for value, _label in FORMASI_KORPS_CHOICES_BY_STRATA[strata_jabatan]}
        seen = [value for value in seen if value in valid_values]

    return seen


def _serialize_korps_target_values(raw_values, strata_jabatan=None):
    values = _normalize_korps_target_values(raw_values, strata_jabatan=strata_jabatan)
    return ",".join(values) if values else None


def _sync_master_formasi_korps_targets(formasi_record, raw_values, strata_jabatan=None):
    values = _normalize_korps_target_values(raw_values, strata_jabatan=strata_jabatan)
    if FORMASI_ALL_KORPS_VALUE in values:
        values = [FORMASI_ALL_KORPS_VALUE]
    changed = False

    existing_by_value = {
        (link.korps_value or "").strip(): link
        for link in list(formasi_record.korps_target_links or [])
        if (link.korps_value or "").strip()
    }
    desired_values = set(values)

    for value, link in list(existing_by_value.items()):
        if value not in desired_values:
            db.session.delete(link)
            changed = True

    for value in values:
        if value not in existing_by_value:
            formasi_record.korps_target_links.append(MasterJabatanKorpsTarget(korps_value=value))
            changed = True

    # Legacy mirror fields are intentionally kept in sync for older queries/templates.
    serialized_values = ",".join(values) if values else None
    primary_value = values[0] if values else None
    if formasi_record.korps_target_multi != serialized_values:
        formasi_record.korps_target_multi = serialized_values
        changed = True
    if formasi_record.korps_target != primary_value:
        formasi_record.korps_target = primary_value
        changed = True
    return changed


def _clear_master_formasi_korps_targets(formasi_record):
    changed = False
    for link in list(formasi_record.korps_target_links or []):
        db.session.delete(link)
        changed = True
    if formasi_record.korps_target_multi:
        formasi_record.korps_target_multi = None
        changed = True
    if formasi_record.korps_target:
        formasi_record.korps_target = None
        changed = True
    return changed


def _format_korps_target_display(raw_values):
    values = _normalize_korps_target_values(raw_values)
    if not values:
        return "-"
    if values == [FORMASI_ALL_KORPS_VALUE]:
        return "BS (Bisa semua Korps)"
    return ", ".join(values)


def _get_formasi_korps_values(formasi_record):
    if not formasi_record:
        return []
    if hasattr(formasi_record, "korps_target_values"):
        return list(formasi_record.korps_target_values)
    return _normalize_korps_target_values(getattr(formasi_record, "korps_target_multi", None) or getattr(formasi_record, "korps_target", None))


def _get_formasi_korps_display(formasi_record):
    if not formasi_record:
        return "-"
    if hasattr(formasi_record, "korps_target_display"):
        return formasi_record.korps_target_display
    return _format_korps_target_display(_get_formasi_korps_values(formasi_record))


def _formasi_allows_korps(formasi_record, korps_name):
    korps_values = _get_formasi_korps_values(formasi_record)
    if not korps_values:
        return True
    if FORMASI_ALL_KORPS_VALUE in korps_values:
        return True
    if not korps_name:
        return False
    return korps_name in korps_values


def _formasi_matches_korps_filter(formasi_record, korps_name):
    korps_values = _get_formasi_korps_values(formasi_record)
    if not korps_name:
        return True
    if not korps_values:
        return False
    if FORMASI_ALL_KORPS_VALUE in korps_values:
        return True
    return korps_name in korps_values


def _iter_formasi_korps_summary_labels(formasi_record):
    korps_values = _get_formasi_korps_values(formasi_record)
    if not korps_values:
        return []
    if FORMASI_ALL_KORPS_VALUE in korps_values:
        return ["BS"]
    return korps_values


def _get_formasi_korps_warning_message(personil, formasi_record=None):
    if not personil or not personil.is_militer:
        return ""
    selected_formasi = formasi_record or personil.formasi_jabatan
    if not selected_formasi or selected_formasi.jenis_formasi != "Militer":
        return ""
    personil_korps = (personil.korps or "").strip()
    korps_values = _get_formasi_korps_values(selected_formasi)
    if not personil_korps or not korps_values or FORMASI_ALL_KORPS_VALUE in korps_values:
        return ""
    if personil_korps in korps_values:
        return ""
    return (
        "Korps personil tidak sesuai dengan Korps Target formasi jabatan "
        f"({_get_formasi_korps_display(selected_formasi)}). "
        "Silakan periksa kembali. Data tetap disimpan karena validasi ini bersifat warning."
    )


def _get_master_korps_records(include_inactive=False):
    query = MasterKorps.query
    if not include_inactive:
        query = query.filter_by(is_active=True)
    return query.order_by(
        MasterKorps.strata_militer.asc(),
        MasterKorps.urutan.asc(),
        MasterKorps.nama_korps.asc(),
    ).all()


def _get_master_satuan_records(include_inactive=False):
    query = MasterSatuan.query
    if not include_inactive:
        query = query.filter_by(is_active=True)
    return query.order_by(
        MasterSatuan.urutan.asc(),
        MasterSatuan.nama_satuan.asc(),
    ).all()


def _get_korps_option_entries(include_value=None):
    entries = []
    seen = set()
    for record in _get_master_korps_records(include_inactive=False):
        key = (record.nama_korps, record.strata_militer)
        if key in seen:
            continue
        seen.add(key)
        entries.append(
            {
                "value": record.nama_korps,
                "label": record.nama_korps,
                "group": record.strata_militer,
                "is_legacy": False,
                "is_active": record.is_active,
            }
        )

    if include_value:
        include_value = include_value.strip()
        normalized_groups = {entry["group"] for entry in entries if entry["value"] == include_value}
        if not normalized_groups:
            entries.append(
                {
                    "value": include_value,
                    "label": f"{include_value} (data lama)",
                    "group": "",
                    "is_legacy": True,
                    "is_active": False,
                }
            )
    return entries


def _get_satuan_option_entries(include_value=None, restrict_for_user=False):
    entries = []
    seen = set()
    records = _get_master_satuan_records(include_inactive=False)
    if restrict_for_user:
        current_user = _get_current_user()
        if current_user and current_user.is_admin and not current_user.is_super_admin and not current_user.is_full_admin:
            allowed_satuan = _current_allowed_satuan_names(current_user)
            records = [record for record in records if record.nama_satuan in allowed_satuan]
    for record in records:
        if record.nama_satuan in seen:
            continue
        seen.add(record.nama_satuan)
        entries.append(
            {
                "value": record.nama_satuan,
                "label": record.nama_satuan,
                "is_legacy": False,
            }
        )

    if include_value:
        include_value = include_value.strip()
        if include_value and include_value not in seen:
            entries.append(
                {
                    "value": include_value,
                    "label": f"{include_value} (data lama)",
                    "is_legacy": True,
                }
            )
    return entries


def _get_master_jabatan_records(include_inactive=False, satuan_name=None, restrict_for_user=False):
    query = MasterJabatanAktif.query.join(MasterSatuan, MasterJabatanAktif.satuan_id == MasterSatuan.id)
    if not include_inactive:
        query = query.filter(MasterJabatanAktif.is_active.is_(True), MasterSatuan.is_active.is_(True))
    if satuan_name:
        query = query.filter(MasterSatuan.nama_satuan == satuan_name)
    if restrict_for_user:
        current_user = _get_current_user()
        if current_user and current_user.is_admin and not current_user.is_super_admin and not current_user.is_full_admin:
            allowed_satuan = sorted(_current_allowed_satuan_names(current_user))
            if not allowed_satuan:
                return []
            query = query.filter(MasterSatuan.nama_satuan.in_(allowed_satuan))
    return sorted(
        query.all(),
        key=_master_formasi_display_sort_key,
    )


def _master_formasi_display_sort_key(record):
    satuan = record.satuan
    satuan_order = satuan.urutan if satuan and satuan.urutan is not None else 9999
    satuan_name = (satuan.nama_satuan if satuan else "").lower()
    jenis_order = 0 if record.jenis_formasi == "Militer" else 1
    rank_order = FORMASI_RANK_ORDER_INDEX.get(_clean_reference_value(record.pangkat_target), 999)
    strata_order = FORMASI_STRATA_ORDER_INDEX.get(_clean_reference_value(record.strata_jabatan), 999)
    pns_order = _clean_reference_value(record.golongan_target)
    jabatan_name = (record.nama_jabatan or "").lower()
    return (satuan_order, satuan_name, jenis_order, rank_order, strata_order, pns_order, jabatan_name)


def _get_formasi_option_entries(satuan_name=None, current_personil=None):
    entries = []
    seen = set()
    for record in _get_master_jabatan_records(include_inactive=False, satuan_name=satuan_name, restrict_for_user=True):
        key = record.id
        if key in seen:
            continue
        if record.personil_id and (not current_personil or record.personil_id != current_personil.id):
            continue
        seen.add(key)
        entries.append(
            {
                "value": str(record.id),
                "label": record.nama_jabatan,
                "satuan": record.satuan.nama_satuan if record.satuan else "",
                "pengisi": record.personil_pengisi.nama if record.personil_pengisi else "",
                "status": record.status_formasi,
                "jenis_formasi": record.jenis_formasi or "",
                "strata_jabatan": record.strata_jabatan or "",
                "pangkat_target": _clean_reference_value(record.pangkat_target),
                "korps_target_values": _get_formasi_korps_values(record),
                "korps_target_display": _get_formasi_korps_display(record),
                "korps_target_has_bs": FORMASI_ALL_KORPS_VALUE in _get_formasi_korps_values(record),
                "golongan_target": _clean_reference_value(record.golongan_target),
                "kelas_jabatan": record.kelas_jabatan or "",
                "target_syardik": _clean_reference_value(record.target_syardik),
                "is_legacy": False,
            }
        )

    if current_personil and current_personil.formasi_jabatan and current_personil.formasi_jabatan.id not in seen:
        record = current_personil.formasi_jabatan
        entries.append(
            {
                "value": str(record.id),
                "label": f"{record.nama_jabatan} (terpasang saat ini)",
                "satuan": record.satuan.nama_satuan if record.satuan else "",
                "pengisi": current_personil.nama,
                "status": record.status_formasi,
                "jenis_formasi": record.jenis_formasi or "",
                "strata_jabatan": record.strata_jabatan or "",
                "pangkat_target": _clean_reference_value(record.pangkat_target),
                "korps_target_values": _get_formasi_korps_values(record),
                "korps_target_display": _get_formasi_korps_display(record),
                "korps_target_has_bs": FORMASI_ALL_KORPS_VALUE in _get_formasi_korps_values(record),
                "golongan_target": _clean_reference_value(record.golongan_target),
                "kelas_jabatan": record.kelas_jabatan or "",
                "target_syardik": _clean_reference_value(record.target_syardik),
                "is_legacy": False,
            }
        )
    return entries


def _get_jabatan_option_entries(satuan_name=None, include_value=None):
    entries = []
    seen = set()
    for record in _get_master_jabatan_records(include_inactive=False, satuan_name=satuan_name, restrict_for_user=True):
        key = (record.nama_jabatan, record.satuan.nama_satuan if record.satuan else "")
        if key in seen:
            continue
        seen.add(key)
        entries.append(
            {
                "value": record.nama_jabatan,
                "label": record.nama_jabatan,
                "satuan": record.satuan.nama_satuan if record.satuan else "",
                "is_legacy": False,
            }
        )

    if include_value:
        include_value = include_value.strip()
        if include_value and not any(entry["value"] == include_value for entry in entries):
            entries.append(
                {
                    "value": include_value,
                    "label": f"{include_value} (data lama)",
                    "satuan": satuan_name or "",
                    "is_legacy": True,
                }
            )
    return entries


def _get_formasi_record(formasi_id):
    if not formasi_id:
        return None
    try:
        parsed_id = int(formasi_id)
    except (TypeError, ValueError):
        return None
    return db.session.get(MasterJabatanAktif, parsed_id)


def _is_formasi_allowed_for_satuan(formasi_id, satuan_name, current_personil=None):
    formasi_record = _get_formasi_record(formasi_id)
    if not formasi_record or not satuan_name:
        return False
    if not formasi_record.is_active:
        if not current_personil or formasi_record.personil_id != current_personil.id:
            return False
    if not formasi_record.satuan or formasi_record.satuan.nama_satuan != satuan_name:
        return False
    if formasi_record.personil_id and (not current_personil or formasi_record.personil_id != current_personil.id):
        return False
    if not _admin_can_access_satuan(satuan_name):
        return False
    return True


def _is_formasi_allowed_for_personil(formasi_record, form_data, current_personil=None):
    if not formasi_record:
        return False
    jenis_personil = _normalize_personil_type(form_data.get("jenis_personil"))
    expected_personil_type = _normalize_formasi_personil_type(formasi_record.jenis_formasi)
    if expected_personil_type and jenis_personil != expected_personil_type:
        return False

    if formasi_record.jenis_formasi == "Militer":
        selected_group = _normalize_formasi_strata(form_data.get("kelompok_militer"))
        target_group = _normalize_formasi_strata(formasi_record.strata_jabatan)
        if target_group and selected_group and target_group != selected_group:
            return False

    return _is_formasi_allowed_for_satuan(formasi_record.id, form_data.get("satuan"), current_personil=current_personil)


def _build_formasi_summary(formasi_records):
    total_formasi = len(formasi_records)
    total_terisi = sum(1 for item in formasi_records if item.is_terisi)
    total_kosong = max(total_formasi - total_terisi, 0)
    persen_keterisian = round((total_terisi / total_formasi) * 100, 1) if total_formasi else 0
    persen_kekosongan = round((total_kosong / total_formasi) * 100, 1) if total_formasi else 0
    return {
        "total_formasi": total_formasi,
        "total_terisi": total_terisi,
        "total_kosong": total_kosong,
        "persen_keterisian": persen_keterisian,
        "persen_kekosongan": persen_kekosongan,
    }


def _is_korps_allowed_for_group(korps_name, strata_militer, include_value=None):
    normalized_group = _normalize_korps_group(strata_militer)
    if not korps_name or not normalized_group:
        return False

    allowed_names = {
        record.nama_korps
        for record in _get_master_korps_records(include_inactive=False)
        if record.strata_militer == normalized_group
    }
    if korps_name in allowed_names:
        return True
    if include_value and korps_name == include_value:
        return True
    return False


def _is_satuan_allowed(satuan_name, include_value=None):
    if not satuan_name:
        return False
    allowed_names = {record.nama_satuan for record in _get_master_satuan_records(include_inactive=False)}
    if satuan_name in allowed_names:
        return True
    if include_value and satuan_name == include_value:
        return True
    return False


def _build_korps_stats(personil_rows):
    military_rows = [personil for personil in personil_rows if personil.is_militer and personil.korps]
    return _build_distribution_stats(military_rows, lambda personil: personil.korps)


def _validate_master_korps_form(form_data, korps_id=None):
    errors = []
    valid_groups = {value for value, _label in KORPS_MASTER_GROUP_CHOICES}
    nama_korps = form_data.get("nama_korps", "").strip()
    strata_militer = form_data.get("strata_militer", "").strip()
    urutan = form_data.get("urutan", "").strip()

    if not nama_korps:
        errors.append("Nama korps wajib diisi.")
    if strata_militer not in valid_groups:
        errors.append("Strata militer korps tidak valid.")
    if urutan:
        try:
            int(urutan)
        except ValueError:
            errors.append("Urutan harus berupa angka.")

    existing = (
        MasterKorps.query.filter(
            MasterKorps.nama_korps.ilike(nama_korps),
            MasterKorps.strata_militer == strata_militer,
        ).first()
        if nama_korps and strata_militer in valid_groups
        else None
    )
    if existing and existing.id != korps_id:
        errors.append("Korps dengan strata tersebut sudah ada.")

    return errors


def _validate_master_satuan_form(form_data, satuan_id=None):
    errors = []
    nama_satuan = form_data.get("nama_satuan", "").strip()
    urutan = form_data.get("urutan", "").strip()

    if not nama_satuan:
        errors.append("Nama satuan wajib diisi.")
    if urutan:
        try:
            int(urutan)
        except ValueError:
            errors.append("Urutan harus berupa angka.")

    existing = MasterSatuan.query.filter(MasterSatuan.nama_satuan.ilike(nama_satuan)).first() if nama_satuan else None
    if existing and existing.id != satuan_id:
        errors.append("Satuan sudah ada dalam master.")

    return errors


def _validate_master_jabatan_form(form_data, jabatan_id=None):
    errors = []
    jenis_formasi = form_data.get("jenis_formasi", "").strip()
    nama_jabatan = form_data.get("nama_jabatan", "").strip()
    satuan_id = form_data.get("satuan_id", "").strip()
    strata_jabatan = form_data.get("strata_jabatan", "").strip()
    pangkat_target = form_data.get("pangkat_target", "").strip()
    raw_korps_target_values = _parse_korps_target_values(form_data.get("korps_target", []))
    korps_target_values = _normalize_korps_target_values(raw_korps_target_values)
    target_syardik = form_data.get("target_syardik", "").strip()
    golongan_target = form_data.get("golongan_target", "").strip()
    kelas_jabatan = form_data.get("kelas_jabatan", "").strip()
    valid_korps_by_strata = {
        strata_key: {value for value, _label in choices}
        for strata_key, choices in FORMASI_KORPS_CHOICES_BY_STRATA.items()
    }

    if jenis_formasi not in FORMASI_JENIS_CHOICES:
        errors.append("Jenis formasi wajib dipilih.")
    if not nama_jabatan:
        errors.append("Nama formasi jabatan wajib diisi.")
    if not satuan_id or not satuan_id.isdigit() or not db.session.get(MasterSatuan, int(satuan_id)):
        errors.append("Satuan formasi jabatan tidak valid.")
    if jenis_formasi == "Militer":
        if strata_jabatan not in FORMASI_STRATA_CHOICES:
            errors.append("Strata jabatan untuk formasi militer wajib dipilih.")
        elif pangkat_target:
            target_rank_group = _get_rank_group(pangkat_target)
            if target_rank_group and strata_jabatan and target_rank_group != strata_jabatan:
                errors.append("Pangkat target tidak sesuai dengan strata jabatan militer.")
        if target_syardik and target_syardik not in FORMASI_SYARDIK_CHOICES:
            errors.append("Target Syardik tidak valid.")
    if jenis_formasi == "Militer":
        unique_raw_korps = []
        for value in raw_korps_target_values:
            if value not in unique_raw_korps:
                unique_raw_korps.append(value)
        if FORMASI_ALL_KORPS_VALUE in unique_raw_korps and len(unique_raw_korps) > 1:
            errors.append("BS tidak boleh digabung dengan korps target spesifik.")
    if jenis_formasi == "Militer" and strata_jabatan in valid_korps_by_strata and korps_target_values:
        invalid_values = [value for value in raw_korps_target_values if value not in valid_korps_by_strata[strata_jabatan]]
        if invalid_values:
            errors.append(f"Korps target untuk strata {strata_jabatan} tidak valid.")
    if kelas_jabatan:
        try:
            parsed_kj = int(kelas_jabatan)
            if parsed_kj <= 0:
                errors.append("Kelas jabatan harus lebih besar dari 0.")
        except ValueError:
            errors.append("Kelas jabatan harus berupa angka.")
    if satuan_id and satuan_id.isdigit():
        satuan_record = db.session.get(MasterSatuan, int(satuan_id))
        if satuan_record and not _admin_can_access_satuan(satuan_record.nama_satuan):
            errors.append("Anda tidak memiliki akses untuk mengelola formasi jabatan pada satuan tersebut.")

    existing = (
        MasterJabatanAktif.query.filter_by(
            nama_jabatan=nama_jabatan,
            satuan_id=int(satuan_id),
        ).first()
        if nama_jabatan and satuan_id.isdigit()
        else None
    )
    if existing and existing.id != jabatan_id:
        errors.append("Formasi jabatan untuk satuan tersebut sudah ada.")

    return errors


def _can_delete_master_korps(korps_item):
    in_use_personil = any(
        (personil.korps or "").strip() == korps_item.nama_korps
        and _normalize_korps_group(personil.kelompok_militer) == korps_item.strata_militer
        for personil in Personil.query.filter(Personil.korps.isnot(None)).all()
    )
    if in_use_personil:
        return False, "Master korps masih dipakai oleh data personil, sehingga tidak aman untuk dihapus."

    in_use_formasi = next(
        (
            formasi
            for formasi in MasterJabatanAktif.query.filter_by(jenis_formasi="Militer").all()
            if korps_item.nama_korps in _get_formasi_korps_values(formasi)
            and _normalize_korps_group(formasi.strata_jabatan) == korps_item.strata_militer
        ),
        None,
    )
    if in_use_formasi:
        return False, "Master korps masih dipakai oleh Master Formasi Jabatan, sehingga tidak aman untuk dihapus."

    return True, ""


def _can_delete_master_formasi(jabatan_item):
    if jabatan_item.personil_id or jabatan_item.personil_pengisi:
        return False, "Formasi jabatan ini masih memiliki personil pengisi. Lepaskan pengisi terlebih dahulu sebelum menghapus master formasi."
    return True, ""


def _can_delete_master_satuan(satuan_item):
    has_personil = Personil.query.filter(Personil.satuan == satuan_item.nama_satuan).first()
    if has_personil:
        return False, "Master satuan masih dipakai oleh data personil, sehingga tidak aman untuk dihapus."

    has_formasi = MasterJabatanAktif.query.filter_by(satuan_id=satuan_item.id).first()
    if has_formasi:
        return False, "Master satuan masih dipakai oleh Master Formasi Jabatan, sehingga tidak aman untuk dihapus."

    has_admin_scope = AdminAllowedSatuan.query.filter_by(satuan_id=satuan_item.id).first()
    if has_admin_scope:
        return False, "Master satuan masih dipakai pada pengaturan cakupan admin, sehingga tidak aman untuk dihapus."

    return True, ""


def _can_delete_super_admin_managed_account(user_account):
    current_user_id = session.get("user_id")
    if user_account.id == current_user_id:
        return False, "Anda tidak dapat menghapus akun yang sedang dipakai login."

    if user_account.role == "super_admin":
        total_super_admin = User.query.filter_by(role="super_admin").count()
        if total_super_admin <= 1:
            return False, "Tidak aman menghapus satu-satunya akun Super Admin."

    if StatusKehadiran.query.filter_by(input_by_user_id=user_account.id).first():
        return False, "Akun ini masih tercatat sebagai penginput Status Sakit/Izin/Cuti."
    if PenugasanKhusus.query.filter_by(input_by_user_id=user_account.id).first():
        return False, "Akun ini masih tercatat sebagai penginput Penugasan Khusus."
    if PengajuanSuratIzinJalan.query.filter_by(user_id=user_account.id).first():
        return False, "Akun ini masih memiliki data Pengajuan Surat Izin Jalan."

    return True, ""


def _filter_formasi_records(
    *,
    jenis_formasi=None,
    is_kosong=None,
    strata_jabatan=None,
    korps_target=None,
    pangkat_target=None,
    golongan_target=None,
    kelas_jabatan=None,
    satuan_name=None,
    restrict_for_user=False,
):
    if isinstance(kelas_jabatan, str):
        kelas_jabatan = kelas_jabatan.strip()
        kelas_jabatan = int(kelas_jabatan) if kelas_jabatan.isdigit() else None
    records = _get_master_jabatan_records(
        include_inactive=False,
        satuan_name=satuan_name,
        restrict_for_user=restrict_for_user,
    )
    filtered = []
    for record in records:
        if jenis_formasi and record.jenis_formasi != jenis_formasi:
            continue
        if is_kosong is True and record.is_terisi:
            continue
        if is_kosong is False and not record.is_terisi:
            continue
        if strata_jabatan and record.strata_jabatan != strata_jabatan:
            continue
        if korps_target and not _formasi_matches_korps_filter(record, korps_target):
            continue
        if pangkat_target and record.pangkat_target != pangkat_target:
            continue
        if golongan_target and record.golongan_target != golongan_target:
            continue
        if kelas_jabatan is not None and record.kelas_jabatan != kelas_jabatan:
            continue
        filtered.append(record)
    return filtered


def _personil_to_form_data(personil):
    return {
        "jenis_personil": personil.jenis_personil or "militer",
        "nama": personil.nama,
        "nrp": personil.nrp or "",
        "nip": personil.nip or "",
        "korps": personil.korps or "",
        "kelompok_militer": _normalize_military_group_for_display(
            personil.kelompok_militer,
            personil.pangkat_militer or (personil.current_riwayat_pangkat.pangkat if personil.current_riwayat_pangkat else None),
        ),
        "pangkat_militer": personil.pangkat_militer or (personil.current_riwayat_pangkat.pangkat if personil.current_riwayat_pangkat else ""),
        "asal_lulusan": personil.asal_lulusan or "",
        "tmt_tni": _format_date_input(personil.tmt_tni),
        "tmt_fiktif": _format_date_input(personil.tmt_fiktif),
        "golongan_pns": personil.golongan_pns or "",
        "ruang_pns": personil.ruang_pns or "",
        "tmt_pns": _format_date_input(personil.tmt_pns),
        "tempat_lahir": personil.tempat_lahir or "",
        "tanggal_lahir": _format_date_input(personil.tanggal_lahir),
        "jenis_kelamin": personil.jenis_kelamin or "",
        "suku": personil.suku or "",
        "agama": personil.agama or "",
        "status_pernikahan": personil.status_pernikahan or "",
        "akomodasi": personil.akomodasi or "",
        "alamat": personil.alamat or "",
        "no_hp": personil.no_hp or "",
        "email": personil.email or "",
        "profesi": personil.profesi or "",
        "formasi_jabatan_id": str(personil.formasi_jabatan.id) if personil.formasi_jabatan else "",
        "jabatan": personil.jabatan,
        "satuan": personil.satuan or "",
        "tanggal_masuk": personil.tanggal_masuk.strftime("%Y-%m-%d"),
        "kedudukan_dinas": personil.kedudukan_dinas or "Definitif",
        "bko_satuan_asal": personil.bko_satuan_asal or "",
        "bko_tanggal_mulai": _format_date_input(personil.bko_tanggal_mulai),
        "bko_tanggal_selesai": _format_date_input(personil.bko_tanggal_selesai),
        "bko_dasar_nomor_surat": personil.bko_dasar_nomor_surat or "",
        "bko_keterangan": personil.bko_keterangan or "",
        "keterangan": personil.keterangan or "",
    }


def _build_relation_tab_context(personil, relation_key, form_data=None, edit_item=None):
    relation_config = _get_relation_config(relation_key, personil)
    records = _get_sorted_relation_records(personil, relation_key)
    return {
        "key": relation_key,
        "label": relation_config["label"],
        "records": records,
        "form_action": url_for("manage_personil_relation", personil_id=personil.id, relation_key=relation_key),
        "form_data": form_data if form_data is not None else (_relation_item_to_form_data(edit_item, relation_config) if edit_item else {}),
        "edit_item": edit_item,
        "config": relation_config,
        "count": len(records),
    }


def _status_kesehatan_to_form_data(status_kesehatan):
    if not status_kesehatan:
        return {}
    return {
        "status_kesehatan": status_kesehatan.status_kesehatan or "",
        "keterangan": status_kesehatan.keterangan or "",
        "remove_file": "",
    }


def _status_kehadiran_badge_class(jenis_status):
    return {
        "Sakit": "danger",
        "Izin": "warning",
        "Cuti": "info",
    }.get(jenis_status, "secondary")


def _status_kehadiran_to_form_data(item=None):
    if not item:
        return {
            "personil_id": "",
            "jenis_status": "",
            "tanggal_mulai": "",
            "tanggal_selesai": "",
            "keterangan": "",
        }
    return {
        "personil_id": "" if item.personil_id is None else str(item.personil_id),
        "jenis_status": item.jenis_status or "",
        "tanggal_mulai": _format_date_input(item.tanggal_mulai),
        "tanggal_selesai": _format_date_input(item.tanggal_selesai),
        "keterangan": item.keterangan or "",
    }


def _penugasan_khusus_badge_class(jenis_penugasan):
    return {
        "BKO Keluar": "warning",
        "Pendidikan": "info",
        "Tugas Operasi Luar Pangkalan": "primary",
    }.get(jenis_penugasan, "secondary")


def _penugasan_khusus_to_form_data(item=None):
    if not item:
        return {
            "personil_id": "",
            "jenis_penugasan": "",
            "tanggal_mulai": "",
            "tanggal_selesai": "",
            "keterangan": "",
        }
    return {
        "personil_id": "" if item.personil_id is None else str(item.personil_id),
        "jenis_penugasan": item.jenis_penugasan or "",
        "tanggal_mulai": _format_date_input(item.tanggal_mulai),
        "tanggal_selesai": _format_date_input(item.tanggal_selesai),
        "keterangan": item.keterangan or "",
    }


def _status_khusus_personel_badge_class(jenis_status):
    return {
        "Penyelesaian Masalah": "warning",
    }.get(jenis_status, "secondary")


def _status_khusus_personel_to_form_data(item=None):
    if not item:
        return {
            "personil_id": "",
            "jenis_status": "",
            "tanggal_mulai": "",
            "tanggal_selesai": "",
            "keterangan": "",
        }
    return {
        "personil_id": "" if item.personil_id is None else str(item.personil_id),
        "jenis_status": item.jenis_status or "",
        "tanggal_mulai": _format_date_input(item.tanggal_mulai),
        "tanggal_selesai": _format_date_input(item.tanggal_selesai),
        "keterangan": item.keterangan or "",
    }


def _get_manageable_personil_select_options(include_personil_id=None):
    query = _manageable_personil_query()
    personil_rows = query.order_by(Personil.nama.asc()).all()
    if include_personil_id:
        included_personil = db.session.get(Personil, include_personil_id)
        if included_personil and all(item.id != included_personil.id for item in personil_rows):
            personil_rows.append(included_personil)
            personil_rows = sorted(personil_rows, key=lambda item: item.nama.lower())
    return [
        {
            "value": str(item.id),
            "label": f"{item.nama} - {item.primary_identifier} - {item.satuan or '-'}",
        }
        for item in personil_rows
    ]


def _validate_penugasan_khusus_form(form_data, current_item=None):
    errors = []
    current_user = _get_current_user()
    personil = db.session.get(Personil, int(form_data["personil_id"])) if form_data.get("personil_id") else None
    if not personil:
        errors.append("Personil wajib dipilih.")
    elif current_user and current_user.is_admin and not current_user.is_super_admin and not _admin_can_access_satuan(personil.satuan, user=current_user):
        errors.append("Anda tidak memiliki akses ke personil pada satuan tersebut.")

    if form_data.get("jenis_penugasan") not in JENIS_PENUGASAN_KHUSUS_CHOICES:
        errors.append("Jenis penugasan khusus tidak valid.")

    start_date = None
    end_date = None
    for field_name, field_label in [("tanggal_mulai", "Tanggal mulai"), ("tanggal_selesai", "Tanggal selesai")]:
        if not form_data.get(field_name):
            errors.append(f"{field_label} wajib diisi.")
        else:
            try:
                parsed_value = datetime.strptime(form_data[field_name], "%Y-%m-%d").date()
                if field_name == "tanggal_mulai":
                    start_date = parsed_value
                else:
                    end_date = parsed_value
            except ValueError:
                errors.append(f"Format {field_label} tidak valid.")

    if start_date and end_date and end_date < start_date:
        errors.append("Tanggal selesai penugasan tidak boleh lebih awal dari tanggal mulai.")

    lampiran = form_data.get("lampiran")
    if lampiran and getattr(lampiran, "filename", "") and not _allowed_supporting_file(lampiran.filename):
        errors.append("Format lampiran penugasan khusus tidak didukung.")

    return errors


def _build_penugasan_khusus_data(form_data, current_item=None):
    lampiran_filename = current_item.lampiran_filename if current_item else None
    if form_data.get("lampiran") and getattr(form_data["lampiran"], "filename", ""):
        lampiran_filename = _save_supporting_file(form_data["lampiran"])

    return {
        "personil_id": int(form_data["personil_id"]),
        "jenis_penugasan": form_data["jenis_penugasan"],
        "tanggal_mulai": datetime.strptime(form_data["tanggal_mulai"], "%Y-%m-%d").date(),
        "tanggal_selesai": datetime.strptime(form_data["tanggal_selesai"], "%Y-%m-%d").date(),
        "keterangan": form_data.get("keterangan", "").strip(),
        "lampiran_filename": lampiran_filename,
        "input_by_user_id": _get_current_user().id,
        "updated_at": datetime.utcnow(),
    }


def _get_penugasan_khusus_records():
    query = PenugasanKhusus.query.join(Personil, PenugasanKhusus.personil_id == Personil.id)
    current_user = _get_current_user()
    if current_user and current_user.is_admin and not current_user.is_super_admin and not current_user.is_full_admin:
        allowed_satuan = sorted(_current_allowed_satuan_names(current_user))
        if not allowed_satuan:
            return []
        query = query.filter(Personil.satuan.in_(allowed_satuan))
    return query.order_by(
        PenugasanKhusus.tanggal_mulai.desc(),
        PenugasanKhusus.created_at.desc(),
        PenugasanKhusus.id.desc(),
    ).all()


def _validate_status_khusus_personel_form(form_data, current_item=None):
    errors = []
    current_user = _get_current_user()
    personil = db.session.get(Personil, int(form_data["personil_id"])) if form_data.get("personil_id") else None
    if not personil:
        errors.append("Personil wajib dipilih.")
    elif current_user and current_user.is_admin and not current_user.is_super_admin and not current_user.is_full_admin and not _admin_can_access_satuan(personil.satuan, user=current_user):
        errors.append("Anda tidak memiliki akses ke personil pada satuan tersebut.")

    if form_data.get("jenis_status") not in STATUS_KHUSUS_PERSONEL_CHOICES:
        errors.append("Jenis status khusus tidak valid.")

    start_date = None
    end_date = None
    for field_name, field_label in [("tanggal_mulai", "Tanggal mulai"), ("tanggal_selesai", "Tanggal selesai")]:
        if not form_data.get(field_name):
            errors.append(f"{field_label} wajib diisi.")
        else:
            try:
                parsed_value = datetime.strptime(form_data[field_name], "%Y-%m-%d").date()
                if field_name == "tanggal_mulai":
                    start_date = parsed_value
                else:
                    end_date = parsed_value
            except ValueError:
                errors.append(f"Format {field_label} tidak valid.")

    if start_date and end_date and end_date < start_date:
        errors.append("Tanggal selesai status khusus tidak boleh lebih awal dari tanggal mulai.")

    lampiran = form_data.get("lampiran")
    if lampiran and getattr(lampiran, "filename", "") and not _allowed_supporting_file(lampiran.filename):
        errors.append("Format lampiran status khusus tidak didukung.")

    return errors


def _build_status_khusus_personel_data(form_data, current_item=None):
    lampiran_filename = current_item.lampiran_filename if current_item else None
    if form_data.get("lampiran") and getattr(form_data["lampiran"], "filename", ""):
        lampiran_filename = _save_supporting_file(form_data["lampiran"])

    return {
        "personil_id": int(form_data["personil_id"]),
        "jenis_status": form_data["jenis_status"],
        "tanggal_mulai": datetime.strptime(form_data["tanggal_mulai"], "%Y-%m-%d").date(),
        "tanggal_selesai": datetime.strptime(form_data["tanggal_selesai"], "%Y-%m-%d").date(),
        "keterangan": form_data.get("keterangan", "").strip(),
        "lampiran_filename": lampiran_filename,
        "input_by_user_id": _get_current_user().id,
        "updated_at": datetime.utcnow(),
    }


def _get_status_khusus_personel_records():
    query = StatusKhususPersonel.query.join(Personil, StatusKhususPersonel.personil_id == Personil.id)
    current_user = _get_current_user()
    if current_user and current_user.is_admin and not current_user.is_super_admin and not current_user.is_full_admin:
        allowed_satuan = sorted(_current_allowed_satuan_names(current_user))
        if not allowed_satuan:
            return []
        query = query.filter(Personil.satuan.in_(allowed_satuan))
    return query.order_by(
        StatusKhususPersonel.tanggal_mulai.desc(),
        StatusKhususPersonel.created_at.desc(),
        StatusKhususPersonel.id.desc(),
    ).all()


def _get_status_kehadiran_personil_options():
    records = Personil.query.order_by(Personil.nama.asc()).all()
    return [
        {
            "value": str(item.id),
            "label": f"{item.nama} - {item.primary_identifier} - {item.satuan or '-'}",
        }
        for item in records
    ]


def _validate_status_kehadiran_form(form_data, current_item=None):
    errors = []
    personil = db.session.get(Personil, int(form_data["personil_id"])) if form_data.get("personil_id") else None
    if not personil:
        errors.append("Personil wajib dipilih.")

    if form_data.get("jenis_status") not in STATUS_KEHADIRAN_CHOICES:
        errors.append("Jenis status kehadiran tidak valid.")

    start_date = None
    end_date = None
    if not form_data.get("tanggal_mulai"):
        errors.append("Tanggal mulai wajib diisi.")
    else:
        try:
            start_date = datetime.strptime(form_data["tanggal_mulai"], "%Y-%m-%d").date()
        except ValueError:
            errors.append("Format tanggal mulai tidak valid.")

    if not form_data.get("tanggal_selesai"):
        errors.append("Tanggal selesai wajib diisi.")
    else:
        try:
            end_date = datetime.strptime(form_data["tanggal_selesai"], "%Y-%m-%d").date()
        except ValueError:
            errors.append("Format tanggal selesai tidak valid.")

    if start_date and end_date and end_date < start_date:
        errors.append("Tanggal selesai tidak boleh lebih awal dari tanggal mulai.")

    lampiran = form_data.get("lampiran")
    if lampiran and getattr(lampiran, "filename", "") and not _allowed_supporting_file(lampiran.filename):
        errors.append("Format lampiran status kehadiran tidak didukung.")

    if personil and start_date and end_date:
        existing_query = StatusKehadiran.query.filter(
            StatusKehadiran.personil_id == personil.id,
            StatusKehadiran.tanggal_mulai <= end_date,
            StatusKehadiran.tanggal_selesai >= start_date,
        )
        if current_item:
            existing_query = existing_query.filter(StatusKehadiran.id != current_item.id)
        if existing_query.first():
            errors.append("Personil tersebut sudah memiliki status kehadiran aktif pada rentang tanggal yang sama.")

    return errors


def _build_status_kehadiran_data(form_data, current_item=None):
    lampiran_filename = current_item.lampiran_filename if current_item else None
    if form_data.get("lampiran") and getattr(form_data["lampiran"], "filename", ""):
        lampiran_filename = _save_supporting_file(form_data["lampiran"])

    return {
        "personil_id": int(form_data["personil_id"]),
        "jenis_status": form_data["jenis_status"],
        "tanggal_mulai": datetime.strptime(form_data["tanggal_mulai"], "%Y-%m-%d").date(),
        "tanggal_selesai": datetime.strptime(form_data["tanggal_selesai"], "%Y-%m-%d").date(),
        "keterangan": form_data.get("keterangan", "").strip(),
        "lampiran_filename": lampiran_filename,
        "input_by_user_id": _get_current_user().id,
        "updated_at": datetime.utcnow(),
    }


def _get_status_kehadiran_records():
    return StatusKehadiran.query.order_by(
        StatusKehadiran.tanggal_mulai.desc(),
        StatusKehadiran.created_at.desc(),
        StatusKehadiran.id.desc(),
    ).all()


def _samapta_to_form_data(item):
    if not item:
        return {}
    return {
        "tanggal_tes": _format_date_input(item.tanggal_tes),
        "tahun_tes": "" if item.tahun_tes is None else str(item.tahun_tes),
        "semester": item.semester or "",
        "periode_tes": item.periode_tes or "",
        "baterai_a_lari": item.baterai_a_lari or "",
        "baterai_b_pull_up": item.baterai_b_pull_up or "",
        "baterai_b_push_up": item.baterai_b_push_up or "",
        "baterai_b_sit_up": item.baterai_b_sit_up or "",
        "baterai_b_shuttle_run": item.baterai_b_shuttle_run or "",
        "baterai_c_renang": item.baterai_c_renang or "",
        "nilai_baterai_a": item.nilai_baterai_a or "",
        "nilai_pull_up": item.nilai_pull_up or "",
        "nilai_push_up": item.nilai_push_up or "",
        "nilai_sit_up": item.nilai_sit_up or "",
        "nilai_shuttle_run": item.nilai_shuttle_run or "",
        "nilai_baterai_c": item.nilai_baterai_c or "",
        "nilai_baterai_b": item.nilai_baterai_b or "",
        "nilai_total_samapta": item.nilai_total_samapta or "",
        "keterangan": item.keterangan or "",
    }


def _render_personil_workspace(
    personil,
    title,
    form_data=None,
    active_tab="identitas",
    relation_forms=None,
    relation_edits=None,
    status_kesehatan_form=None,
    samapta_form=None,
    samapta_edit_item=None,
    is_create_mode=False,
):
    relation_forms = relation_forms or {}
    relation_edits = relation_edits or {}
    jenis_personil = _get_workspace_personil_type(personil, form_data)
    active_tab = "identitas" if is_create_mode else _normalize_edit_tab(active_tab, jenis_personil)
    recent_samapta_records = _get_recent_samapta_records(personil) if personil else []
    hidden_samapta_count = _get_hidden_samapta_count(personil, recent_samapta_records) if personil else 0

    relation_tabs = [
        _build_relation_tab_context(
            personil,
            relation_key,
            form_data=relation_forms.get(relation_key),
            edit_item=relation_edits.get(relation_key),
        )
        for relation_key in [
            "riwayat_jabatan",
            "riwayat_pangkat",
            "riwayat_golongan_pns",
            "riwayat_pendidikan",
            "riwayat_tanda_jasa",
            "pendidikan_umum",
            "pendidikan_militer",
            "bahasa_asing",
            "bahasa_daerah",
        ]
        if personil and _relation_available_for_personil_type(relation_key, jenis_personil)
    ] if personil else []
    relation_tab_map = {item["key"]: item for item in relation_tabs}
    edit_tab_rows = _get_workspace_tab_rows(jenis_personil)
    workspace_tab_sections = _get_workspace_tab_sections(jenis_personil)
    active_form_data = form_data or (_personil_to_form_data(personil) if personil else _empty_personil_form_data())

    return render_template(
        "form.html",
        title=title,
        personil=personil,
        form_data=active_form_data,
        active_tab=active_tab,
        edit_tab_rows=edit_tab_rows,
        edit_tab_order=_get_allowed_workspace_tabs(jenis_personil),
        workspace_tab_labels=WORKSPACE_TAB_LABELS,
        workspace_tab_sections=workspace_tab_sections,
        relation_tab_map=relation_tab_map,
        status_kesehatan=personil.status_kesehatan if personil else None,
        status_kesehatan_form=status_kesehatan_form if status_kesehatan_form is not None else _status_kesehatan_to_form_data(personil.status_kesehatan if personil else None),
        status_kesehatan_choices=STATUS_KESEHATAN_CHOICES,
        samapta_form=samapta_form if samapta_form is not None else _samapta_to_form_data(samapta_edit_item),
        samapta_edit_item=samapta_edit_item,
        recent_samapta_records=recent_samapta_records,
        hidden_samapta_count=hidden_samapta_count,
        semester_choices=SEMESTER_CHOICES,
        samapta_unit_labels=SAMAPTA_UNIT_LABELS,
        supporting_file_url=_supporting_file_url(personil.status_kesehatan.hasil_kesehatan_filename if personil and personil.status_kesehatan else None),
        is_create_mode=is_create_mode,
        jenis_personil=jenis_personil,
        personil_type_choices=PERSONIL_TYPE_CHOICES,
        kedudukan_dinas_choices=KEDUDUKAN_DINAS_CHOICES,
        agama_choices=AGAMA_CHOICES,
        status_pernikahan_choices=STATUS_PERNIKAHAN_CHOICES,
        military_group_choices=MILITARY_GROUP_CHOICES,
        military_rank_choices=ALL_MILITARY_RANK_CHOICES,
        korps_option_entries=_get_korps_option_entries(include_value=active_form_data.get("korps")),
        satuan_option_entries=_get_satuan_option_entries(
            include_value=active_form_data.get("satuan"),
            restrict_for_user=True,
        ),
        formasi_option_entries=_get_formasi_option_entries(
            satuan_name=active_form_data.get("satuan"),
            current_personil=personil,
        ),
        jabatan_option_entries=_get_jabatan_option_entries(
            satuan_name=active_form_data.get("satuan"),
            include_value=active_form_data.get("jabatan"),
        ),
        asal_lulusan_choices=ASAL_LULUSAN_CHOICES,
        show_samapta_tab=jenis_personil == "militer",
    )


def _get_relation_config(relation_key, personil=None):
    config = RELATION_CONFIG.get(relation_key)
    if not config:
        abort(404)
    if relation_key != "riwayat_pangkat" or not personil:
        return config

    adjusted_fields = []
    for field in config["fields"]:
        if field["name"] == "pangkat":
            adjusted_field = dict(field)
            adjusted_field["choices"] = _rank_choices_for_group(personil.kelompok_militer)
            adjusted_fields.append(adjusted_field)
        else:
            adjusted_fields.append(field)

    adjusted_config = dict(config)
    adjusted_config["fields"] = adjusted_fields
    return adjusted_config


def _get_sorted_relation_records(personil, relation_key):
    records = list(getattr(personil, relation_key))
    if relation_key == "riwayat_jabatan":
        records = [
            item for item in records
            if (item.jenis_riwayat or "Jabatan Organik") == "Jabatan Organik"
        ]
    return sorted(records, key=RELATION_CONFIG[relation_key]["default_sort"], reverse=True)


def _get_relation_form_data(relation_config):
    data = {}
    for field in relation_config["fields"]:
        if field["type"] == "file":
            data[field["name"]] = request.files.get(field["name"])
        else:
            data[field["name"]] = request.form.get(field["name"], "").strip()
    return data


def _relation_item_to_form_data(item, relation_config):
    data = {}
    for field in relation_config["fields"]:
        if field["type"] == "file":
            data[field["name"]] = ""
            continue
        if field["name"] == "jabatan_lengkap" and relation_config.get("model") is RiwayatJabatan:
            value = item.jabatan_lengkap
        elif field["name"] == "jenis_riwayat" and relation_config.get("model") is RiwayatJabatan:
            value = item.jenis_riwayat or "Jabatan Organik"
        else:
            value = getattr(item, field["name"], "")
        if field["type"] == "date" and value:
            data[field["name"]] = value.strftime("%Y-%m-%d")
        else:
            data[field["name"]] = "" if value is None else str(value)
    return data


def _validate_relation_form(relation_config, form_data, relation_key=None, personil=None):
    errors = []
    for field in relation_config["fields"]:
        value = form_data.get(field["name"], "")
        if field.get("required") and not value:
            errors.append(f"{field['label']} wajib diisi.")
            continue

        if not value:
            continue

        if field["type"] == "date":
            try:
                datetime.strptime(value, "%Y-%m-%d")
            except ValueError:
                errors.append(f"Format {field['label']} tidak valid.")
        elif field["type"] == "file":
            filename = getattr(value, "filename", "")
            if filename and not _allowed_supporting_file(filename):
                errors.append(f"Format file untuk {field['label']} tidak didukung.")
        elif field["type"] == "number":
            try:
                parsed = int(value)
                if parsed < 1900 or parsed > 2100:
                    errors.append(f"{field['label']} harus berada di rentang yang masuk akal.")
            except ValueError:
                errors.append(f"{field['label']} harus berupa angka.")
        elif field["type"] == "select":
            valid_choices = {choice[0] for choice in field.get("choices", [])}
            if value not in valid_choices:
                errors.append(f"Pilihan {field['label']} tidak valid.")

    if relation_key == "riwayat_pangkat" and personil:
        pangkat = form_data.get("pangkat", "")
        if personil.is_pns:
            errors.append("Riwayat pangkat militer tidak berlaku untuk personil PNS.")
        else:
            inferred_group = _get_rank_group(pangkat)
            if pangkat and not inferred_group:
                errors.append("Pangkat militer tidak dikenali.")
            elif pangkat and personil.kelompok_militer and inferred_group != personil.kelompok_militer:
                errors.append("Pangkat militer harus sesuai dengan strata militer yang tersimpan pada identitas utama.")

    return errors


def _coerce_relation_form_data(relation_config, form_data, current_item=None):
    if relation_config.get("model") is RiwayatJabatan:
        return {
            "jenis_riwayat": "Jabatan Organik",
            "tanggal_mulai_jabatan": (
                datetime.strptime(form_data["tanggal_mulai_jabatan"], "%Y-%m-%d").date()
                if form_data.get("tanggal_mulai_jabatan")
                else None
            ),
            "jabatan": form_data.get("jabatan_lengkap", "").strip(),
            "kotama": "",
            "kewasgiatan": "",
            "satker": "",
            "sub_satker": "",
        }

    data = {}
    for field in relation_config["fields"]:
        value = form_data.get(field["name"], "")
        if field["type"] == "file":
            current_filename = getattr(current_item, field["name"], None) if current_item else None
            if value and getattr(value, "filename", ""):
                data[field["name"]] = _save_supporting_file(value)
            else:
                data[field["name"]] = current_filename
            continue
        if not value:
            data[field["name"]] = None if field["type"] in {"date", "number"} else ""
            continue

        if field["type"] == "date":
            data[field["name"]] = datetime.strptime(value, "%Y-%m-%d").date()
        elif field["type"] == "number":
            data[field["name"]] = int(value)
        else:
            data[field["name"]] = value
    return data


def _sync_personil_position_fields(personil):
    latest_position = personil.current_riwayat_jabatan
    if latest_position:
        if not personil.formasi_jabatan:
            personil.jabatan = latest_position.jabatan_lengkap or personil.jabatan
        if latest_position.satker or latest_position.sub_satker:
            personil.satuan = latest_position.satker or latest_position.sub_satker or personil.satuan


def _sync_personil_formasi_assignment(personil, formasi_id):
    current_formasi = personil.formasi_jabatan
    selected_formasi = _get_formasi_record(formasi_id)

    if current_formasi and (not selected_formasi or current_formasi.id != selected_formasi.id):
        current_formasi.personil_id = None
        current_formasi.updated_at = datetime.utcnow()

    if not selected_formasi:
        return

    if selected_formasi.personil_id and selected_formasi.personil_id != personil.id:
        raise ValueError("Formasi jabatan tersebut sudah diisi personil lain.")

    if not selected_formasi.satuan or selected_formasi.satuan.nama_satuan != personil.satuan:
        raise ValueError("Formasi jabatan tidak sesuai dengan satuan yang dipilih.")

    selected_formasi.personil_id = personil.id
    selected_formasi.updated_at = datetime.utcnow()
    personil.jabatan = selected_formasi.nama_jabatan


def _sync_personil_rank_fields(personil):
    latest_rank = personil.current_riwayat_pangkat
    if latest_rank and latest_rank.pangkat:
        personil.pangkat_militer = latest_rank.pangkat
        inferred_group = _get_rank_group(latest_rank.pangkat)
        if inferred_group:
            personil.kelompok_militer = inferred_group
    elif personil.is_militer and personil.pangkat_militer:
        inferred_group = _get_rank_group(personil.pangkat_militer)
        if inferred_group:
            personil.kelompok_militer = inferred_group


def _build_relation_sections(personil):
    return [
        {"key": key, "label": config["label"], "records": _get_sorted_relation_records(personil, key), "columns": config["display_columns"]}
        for key, config in RELATION_CONFIG.items()
        if _relation_available_for_personil_type(key, personil.jenis_personil)
    ]


def _get_status_kesehatan_form_data():
    return {
        "status_kesehatan": request.form.get("status_kesehatan", "").strip(),
        "keterangan": request.form.get("keterangan", "").strip(),
        "file_hasil_kesehatan": request.files.get("file_hasil_kesehatan"),
        "remove_file": request.form.get("remove_file", "0"),
    }


def _validate_status_kesehatan_form(form_data):
    errors = []
    status_value = form_data.get("status_kesehatan", "")
    file_storage = form_data.get("file_hasil_kesehatan")

    if status_value and status_value not in STATUS_KESEHATAN_CHOICES:
        errors.append("Pilihan status kesehatan tidak valid.")

    if file_storage and file_storage.filename and not _allowed_supporting_file(file_storage.filename):
        errors.append("File hasil kesehatan harus berupa PDF, JPG, JPEG, PNG, atau WEBP.")

    return errors


def _build_status_kesehatan_data(form_data, current_status=None):
    filename = current_status.hasil_kesehatan_filename if current_status else None
    file_storage = form_data.get("file_hasil_kesehatan")
    remove_file = form_data.get("remove_file") == "1"

    if remove_file:
        filename = None

    if file_storage and file_storage.filename:
        filename = _save_supporting_file(file_storage)

    return {
        "status_kesehatan": form_data.get("status_kesehatan") or "",
        "keterangan": form_data.get("keterangan") or "",
        "hasil_kesehatan_filename": filename,
    }


def _get_samapta_form_data():
    return {
        "tanggal_tes": request.form.get("tanggal_tes", "").strip(),
        "tahun_tes": request.form.get("tahun_tes", "").strip(),
        "semester": request.form.get("semester", "").strip(),
        "periode_tes": request.form.get("periode_tes", "").strip(),
        "baterai_a_lari": request.form.get("baterai_a_lari", "").strip(),
        "baterai_b_pull_up": request.form.get("baterai_b_pull_up", "").strip(),
        "baterai_b_push_up": request.form.get("baterai_b_push_up", "").strip(),
        "baterai_b_sit_up": request.form.get("baterai_b_sit_up", "").strip(),
        "baterai_b_shuttle_run": request.form.get("baterai_b_shuttle_run", "").strip(),
        "baterai_c_renang": request.form.get("baterai_c_renang", "").strip(),
        "nilai_baterai_a": request.form.get("nilai_baterai_a", "").strip(),
        "nilai_pull_up": request.form.get("nilai_pull_up", "").strip(),
        "nilai_push_up": request.form.get("nilai_push_up", "").strip(),
        "nilai_sit_up": request.form.get("nilai_sit_up", "").strip(),
        "nilai_shuttle_run": request.form.get("nilai_shuttle_run", "").strip(),
        "nilai_baterai_c": request.form.get("nilai_baterai_c", "").strip(),
        "nilai_baterai_b": request.form.get("nilai_baterai_b", "").strip(),
        "nilai_total_samapta": request.form.get("nilai_total_samapta", "").strip(),
        "keterangan": request.form.get("keterangan", "").strip(),
    }


def _validate_samapta_form(form_data):
    errors = []
    if not form_data["tanggal_tes"] and not form_data["periode_tes"]:
        errors.append("Tanggal tes atau periode tes wajib diisi.")
    if form_data["tanggal_tes"]:
        try:
            datetime.strptime(form_data["tanggal_tes"], "%Y-%m-%d")
        except ValueError:
            errors.append("Format tanggal tes tidak valid.")
    if form_data["tahun_tes"]:
        try:
            tahun_tes = int(form_data["tahun_tes"])
            if tahun_tes < 1900 or tahun_tes > 2100:
                errors.append("Tahun tes harus berada pada rentang yang wajar.")
        except ValueError:
            errors.append("Tahun tes harus berupa angka.")
    if form_data["semester"] and form_data["semester"] not in SEMESTER_CHOICES:
        errors.append("Pilihan semester tidak valid.")
    return errors


def _build_samapta_data(form_data):
    return {
        "tanggal_tes": _parse_optional_date(form_data.get("tanggal_tes")),
        "tahun_tes": int(form_data["tahun_tes"]) if form_data.get("tahun_tes") else None,
        "semester": form_data.get("semester") or "",
        "periode_tes": form_data.get("periode_tes") or "",
        "baterai_a_lari": form_data.get("baterai_a_lari") or "",
        "baterai_b_pull_up": form_data.get("baterai_b_pull_up") or "",
        "baterai_b_push_up": form_data.get("baterai_b_push_up") or "",
        "baterai_b_sit_up": form_data.get("baterai_b_sit_up") or "",
        "baterai_b_shuttle_run": form_data.get("baterai_b_shuttle_run") or "",
        "baterai_c_renang": form_data.get("baterai_c_renang") or "",
        "nilai_baterai_a": form_data.get("nilai_baterai_a") or "",
        "nilai_pull_up": form_data.get("nilai_pull_up") or "",
        "nilai_push_up": form_data.get("nilai_push_up") or "",
        "nilai_sit_up": form_data.get("nilai_sit_up") or "",
        "nilai_shuttle_run": form_data.get("nilai_shuttle_run") or "",
        "nilai_baterai_c": form_data.get("nilai_baterai_c") or "",
        "nilai_baterai_b": form_data.get("nilai_baterai_b") or "",
        "nilai_total_samapta": form_data.get("nilai_total_samapta") or "",
        "keterangan": form_data.get("keterangan") or "",
    }


def _subtract_years_safe(reference_date, years):
    try:
        return reference_date.replace(year=reference_date.year - years)
    except ValueError:
        return reference_date.replace(month=2, day=28, year=reference_date.year - years)


def _get_recent_samapta_records(personil, reference_date=None):
    if not personil or personil.is_pns:
        return []
    records = sorted(
        list(personil.riwayat_samapta),
        key=lambda item: (item.tanggal_tes or date.min, item.id or 0),
        reverse=True,
    )
    today = reference_date or date.today()
    cutoff = _subtract_years_safe(today, 2)
    visible = []
    for record in records:
        if record.tanggal_tes:
            if record.tanggal_tes >= cutoff:
                visible.append(record)
        else:
            visible.append(record)
    return visible


def _get_hidden_samapta_count(personil, visible_records=None):
    if not personil or personil.is_pns:
        return 0
    visible_records = visible_records if visible_records is not None else _get_recent_samapta_records(personil)
    return max(len(personil.riwayat_samapta) - len(visible_records), 0)


def _save_photo(file_storage):
    extension = _validate_upload_file(file_storage, current_app.config["ALLOWED_EXTENSIONS"])
    filename = f"{uuid4().hex}.{extension}"
    destination = Path(current_app.config["UPLOAD_FOLDER"]) / filename
    file_storage.save(destination)
    return filename


def _save_uploaded_file(file_storage, prefix):
    extension = _validate_upload_file(file_storage, SUPPORTING_FILE_EXTENSIONS | SIJ_FINAL_FILE_EXTENSIONS)
    filename = f"{prefix}_{uuid4().hex}.{extension}"
    destination = Path(current_app.config["UPLOAD_FOLDER"]) / filename
    file_storage.save(destination)
    return filename


def _validate_upload_file(file_storage, allowed_extensions):
    if not file_storage or not getattr(file_storage, "filename", ""):
        raise OSError("File upload tidak ditemukan.")
    original_name = secure_filename(file_storage.filename)
    if "." not in original_name:
        raise OSError("File upload harus memiliki ekstensi.")
    extension = original_name.rsplit(".", 1)[1].lower()
    if extension not in allowed_extensions:
        raise OSError("Ekstensi file upload tidak diizinkan.")
    guessed_mime = mimetypes.guess_type(original_name)[0]
    actual_mime = (getattr(file_storage, "mimetype", "") or "").lower()
    allowed_mimes = current_app.config["ALLOWED_UPLOAD_MIME_TYPES"]
    if actual_mime and actual_mime not in allowed_mimes:
        raise OSError("Tipe MIME file upload tidak diizinkan.")
    if guessed_mime and guessed_mime not in allowed_mimes:
        raise OSError("Tipe file upload tidak sesuai.")
    if not _file_signature_allowed(file_storage, extension):
        raise OSError("Isi file upload tidak sesuai dengan ekstensi.")
    return extension


def _file_signature_allowed(file_storage, extension):
    stream = file_storage.stream
    position = stream.tell()
    header = stream.read(16)
    stream.seek(position)
    if extension in {"jpg", "jpeg"}:
        return header.startswith(b"\xff\xd8\xff")
    if extension == "png":
        return header.startswith(b"\x89PNG\r\n\x1a\n")
    if extension == "webp":
        return header.startswith(b"RIFF") and header[8:12] == b"WEBP"
    if extension == "pdf":
        return header.startswith(b"%PDF-")
    if extension == "docx":
        return header.startswith(b"PK\x03\x04")
    if extension == "doc":
        return header.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")
    return False


def _save_supporting_file(file_storage):
    return _save_uploaded_file(file_storage, "supporting")


def _save_sij_file(file_storage):
    return _save_uploaded_file(file_storage, "sij")


def _save_sij_final_file(file_storage):
    return _save_uploaded_file(file_storage, "sij_final")


def _uploaded_photo_path(filename):
    if not filename:
        return None
    return _uploaded_file_path(filename)


def _uploaded_supporting_file_path(filename):
    if not filename:
        return None
    return _uploaded_file_path(filename)


def _uploaded_sij_file_path(filename):
    if not filename:
        return None
    return _uploaded_file_path(filename)


def _uploaded_sij_final_file_path(filename):
    if not filename:
        return None
    return _uploaded_file_path(filename)


def _uploaded_file_path(filename):
    if not filename:
        return None
    safe_filename = secure_filename(filename)
    if safe_filename != filename:
        return None
    private_path = Path(current_app.config["UPLOAD_FOLDER"]) / safe_filename
    if private_path.exists():
        return private_path
    legacy_path = Path(current_app.config["LEGACY_PUBLIC_UPLOAD_FOLDER"]) / safe_filename
    if legacy_path.exists():
        return legacy_path
    return private_path


def _delete_uploaded_file(filename):
    safe_filename = secure_filename(filename or "")
    if not safe_filename:
        return
    for folder_key in ("UPLOAD_FOLDER", "LEGACY_PUBLIC_UPLOAD_FOLDER"):
        file_path = Path(current_app.config[folder_key]) / safe_filename
        if file_path.is_file():
            file_path.unlink()


def _photo_url(personil):
    default_url = url_for("static", filename=current_app.config["DEFAULT_PHOTO"])

    if not personil:
        return default_url

    photo_path = _uploaded_photo_path(personil.foto_filename)
    if personil.foto_filename and photo_path and photo_path.exists():
        return url_for("uploaded_file", filename=personil.foto_filename)

    return default_url


def _supporting_file_url(filename):
    if not filename:
        return None
    file_path = _uploaded_supporting_file_path(filename)
    if file_path and file_path.exists():
        return url_for("uploaded_file", filename=filename)
    return None


def _can_access_personil_file(personil, user=None):
    active_user = user or _get_current_user()
    if not personil or not active_user:
        return False
    if active_user.is_super_admin or active_user.is_pimpinan:
        return True
    if active_user.is_admin:
        return _admin_can_access_satuan(personil.satuan, user=active_user)
    return bool(active_user.is_user and active_user.personil_id == personil.id)


def _can_access_uploaded_filename(filename):
    active_user = _get_current_user()
    if not active_user:
        return False

    personil = Personil.query.filter_by(foto_filename=filename).first()
    if personil:
        return _can_access_personil_file(personil, active_user)

    status_kesehatan = StatusKesehatan.query.filter_by(hasil_kesehatan_filename=filename).first()
    if status_kesehatan:
        return _can_access_personil_file(status_kesehatan.personil, active_user)

    status_kehadiran = StatusKehadiran.query.filter_by(lampiran_filename=filename).first()
    if status_kehadiran:
        return _can_access_personil_file(status_kehadiran.personil, active_user)

    penugasan = PenugasanKhusus.query.filter_by(lampiran_filename=filename).first()
    if penugasan:
        return _can_access_personil_file(penugasan.personil, active_user)

    status_khusus = StatusKhususPersonel.query.filter_by(lampiran_filename=filename).first()
    if status_khusus:
        return _can_access_personil_file(status_khusus.personil, active_user)

    sij_record = PengajuanSuratIzinJalan.query.filter(
        or_(
            PengajuanSuratIzinJalan.buku_permohonan_filename == filename,
            PengajuanSuratIzinJalan.sij_final_filename == filename,
        )
    ).first()
    if sij_record:
        if sij_record.buku_permohonan_filename == filename:
            try:
                _ensure_sij_access(sij_record)
                return True
            except Exception:
                return False
        return _can_download_sij_final(sij_record, active_user)

    for config in RELATION_CONFIG.values():
        model = config.get("model")
        if not model:
            continue
        for field in config.get("fields", []):
            if field.get("type") != "file":
                continue
            record = model.query.filter(getattr(model, field["name"]) == filename).first()
            if record:
                return _can_access_personil_file(record.personil, active_user)

    return False


def _photo_file_path(personil):
    if personil and personil.foto_filename:
        photo_path = _uploaded_photo_path(personil.foto_filename)
        if photo_path and photo_path.exists():
            return photo_path

    default_path = BASE_DIR / "static" / current_app.config["DEFAULT_PHOTO_PDF"]
    if default_path.exists():
        return default_path

    return None


def _allowed_supporting_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in SUPPORTING_FILE_EXTENSIONS


def _allowed_sij_final_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in SIJ_FINAL_FILE_EXTENSIONS


def _export_csv(rows):
    output = StringIO()
    writer = csv.writer(output)
    writer.writerow(["Nama", "Jenis Personil", "NRP / NIP", "Jabatan", "Satuan", "Tanggal Masuk", "Keterangan"])

    for item in rows:
        writer.writerow(
            [
                item.nama,
                item.jenis_personil.title(),
                item.primary_identifier,
                item.jabatan,
                item.satuan or "-",
                item.tanggal_masuk.strftime("%d-%m-%Y"),
                item.keterangan or "",
            ]
        )

    csv_content = "\ufeff" + output.getvalue()
    return Response(
        csv_content,
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": "attachment; filename=personil_export.csv"},
    )


def _export_formasi_csv(rows, filename="formasi_export.csv"):
    output = StringIO()
    writer = csv.writer(output)
    writer.writerow(
        [
            "Satuan",
            "Formasi Jabatan",
            "Jenis Formasi",
            "Strata",
            "Korps Target",
            "Pangkat Target",
            "Golongan Target",
            "Kelas Jabatan",
            "Target Syardik",
            "Pengisi",
            "Status",
        ]
    )

    for item in rows:
        writer.writerow(
            [
                item.satuan.nama_satuan if item.satuan else "-",
                item.nama_jabatan or "-",
                item.jenis_formasi or "-",
                item.strata_jabatan or "-",
                _get_formasi_korps_display(item),
                item.pangkat_target or "-",
                item.golongan_target or "-",
                item.kelas_jabatan or "-",
                item.target_syardik or "-",
                item.personil_pengisi.nama if item.personil_pengisi else "-",
                item.status_formasi,
            ]
        )

    csv_content = "\ufeff" + output.getvalue()
    return Response(
        csv_content,
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def _export_excel(rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Personil"
    sheet.append(["Nama", "Jenis Personil", "NRP / NIP", "Jabatan", "Satuan", "Tanggal Masuk", "Keterangan"])

    for item in rows:
        sheet.append(
            [
                item.nama,
                item.jenis_personil.title(),
                item.primary_identifier,
                item.jabatan,
                item.satuan or "-",
                item.tanggal_masuk.strftime("%d-%m-%Y"),
                item.keterangan or "",
            ]
        )

    stream = BytesIO()
    workbook.save(stream)
    stream.seek(0)
    return send_file(
        stream,
        as_attachment=True,
        download_name="personil_export.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _export_formasi_excel(rows, filename="formasi_export.xlsx"):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Formasi"
    sheet.append(
        [
            "Satuan",
            "Formasi Jabatan",
            "Jenis Formasi",
            "Strata",
            "Korps Target",
            "Pangkat Target",
            "Golongan Target",
            "Kelas Jabatan",
            "Target Syardik",
            "Pengisi",
            "Status",
        ]
    )

    for item in rows:
        sheet.append(
            [
                item.satuan.nama_satuan if item.satuan else "-",
                item.nama_jabatan or "-",
                item.jenis_formasi or "-",
                item.strata_jabatan or "-",
                _get_formasi_korps_display(item),
                item.pangkat_target or "-",
                item.golongan_target or "-",
                item.kelas_jabatan or "-",
                item.target_syardik or "-",
                item.personil_pengisi.nama if item.personil_pengisi else "-",
                item.status_formasi,
            ]
        )

    stream = BytesIO()
    workbook.save(stream)
    stream.seek(0)
    return send_file(
        stream,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def _export_pdf(rows):
    stream = BytesIO()
    pdf = canvas.Canvas(stream, pagesize=landscape(A4))
    width, height = landscape(A4)
    y = height - 40

    pdf.setTitle("Database Personil Export")
    pdf.setFont("Helvetica-Bold", 14)
    pdf.drawString(40, y, "Database Personil")
    y -= 24

    pdf.setFont("Helvetica", 9)
    pdf.drawString(40, y, "Nama | Jenis | NRP/NIP | Jabatan | Satuan | Tanggal Masuk")
    y -= 14
    pdf.line(40, y, width - 40, y)
    y -= 18

    for index, item in enumerate(rows, start=1):
        row_text = (
            f"{index}. {item.nama} | {item.jenis_personil.title()} | {item.primary_identifier} | {item.jabatan} | "
            f"{item.satuan or '-'} | {item.tanggal_masuk.strftime('%d-%m-%Y')}"
        )
        pdf.drawString(40, y, row_text[:150])
        y -= 16

        if item.keterangan:
            pdf.drawString(60, y, f"Keterangan: {item.keterangan[:120]}")
            y -= 16

        if y < 50:
            pdf.showPage()
            y = height - 40
            pdf.setFont("Helvetica", 9)

    pdf.save()
    stream.seek(0)
    return send_file(stream, as_attachment=True, download_name="personil_export.pdf", mimetype="application/pdf")


def _export_detail_personil_pdf(personil):
    stream = BytesIO()
    pdf = canvas.Canvas(stream, pagesize=A4)
    width, height = A4

    left_margin = 36
    right_margin = 40
    top_y = height - 38
    label_font = 7.1
    value_font = 7.1
    section_font = 7.8
    row_gap = 10.5
    leading = 8.4
    label_col_width = 116
    colon_x = left_margin + label_col_width
    value_x = colon_x + 8
    photo_width = 66
    photo_height = 84
    photo_x = width - right_margin - photo_width
    photo_y = top_y - 106
    right_label_x = left_margin + 258
    right_colon_x = right_label_x + 72
    right_value_x = right_colon_x + 8
    content_right = width - right_margin
    left_value_max = right_label_x - value_x - 12
    right_value_max = photo_x - right_value_x - 10

    def safe_value(value, formatter=None):
        if value in (None, ""):
            return "-"
        if formatter:
            return formatter(value)
        return str(value)

    def draw_wrapped_text(x_pos, y_pos, text, max_width, font_name="Helvetica", font_size=7.5, leading=9):
        words = (text or "-").split()
        if not words:
            words = ["-"]
        lines = []
        current_line = words[0]
        for word in words[1:]:
            trial = f"{current_line} {word}"
            if pdf.stringWidth(trial, font_name, font_size) <= max_width:
                current_line = trial
            else:
                lines.append(current_line)
                current_line = word
        lines.append(current_line)

        pdf.setFont(font_name, font_size)
        current_y = y_pos
        for line in lines:
            pdf.drawString(x_pos, current_y, line)
            current_y -= leading
        return current_y

    def draw_label_row(y_pos, label, value, max_width=None):
        pdf.setFont("Helvetica-Bold", label_font)
        pdf.drawString(left_margin, y_pos, label)
        pdf.setFont("Helvetica", value_font)
        pdf.drawString(colon_x, y_pos, ":")
        return draw_wrapped_text(value_x, y_pos, value, max_width or left_value_max, font_size=value_font, leading=leading)

    def draw_double_row(y_pos, left_label, left_value, right_label, right_value):
        pdf.setFont("Helvetica-Bold", label_font)
        pdf.drawString(left_margin, y_pos, left_label)
        pdf.setFont("Helvetica", value_font)
        pdf.drawString(colon_x, y_pos, ":")
        left_end = draw_wrapped_text(value_x, y_pos, left_value, left_value_max, font_size=value_font, leading=leading)

        pdf.setFont("Helvetica-Bold", label_font)
        pdf.drawString(right_label_x, y_pos, right_label)
        pdf.setFont("Helvetica", value_font)
        pdf.drawString(right_colon_x, y_pos, ":")
        right_end = draw_wrapped_text(right_value_x, y_pos, right_value, right_value_max, font_size=value_font, leading=leading)
        return min(left_end, right_end)

    def draw_section_title(x_pos, y_pos, title):
        pdf.setFont("Helvetica-Bold", section_font)
        pdf.drawString(x_pos, y_pos, title)

    def draw_section_block(y_pos, title, lines, font_size=6.5, section_leading=8.0):
        draw_section_title(left_margin, y_pos, title)
        current_y = y_pos - 9
        pdf.setFont("Helvetica", font_size)
        if not lines:
            pdf.drawString(left_margin, current_y, "-")
            return current_y - section_leading - 4

        for line in lines:
            current_y = draw_wrapped_text(
                left_margin,
                current_y,
                line,
                content_right - left_margin,
                font_name="Helvetica",
                font_size=font_size,
                leading=section_leading,
            )
        return current_y - 4

    def draw_list_column(x_pos, start_y, width_limit, lines, font_size=6.6, leading=8.2):
        current_y = start_y
        pdf.setFont("Helvetica", font_size)
        if not lines:
            pdf.drawString(x_pos, current_y, "-")
            return current_y - leading

        for line in lines:
            current_y = draw_wrapped_text(
                x_pos,
                current_y,
                line,
                width_limit,
                font_name="Helvetica",
                font_size=font_size,
                leading=leading,
            )
        return current_y

    def split_columns(lines):
        if not lines:
            return ["-"], []
        midpoint = (len(lines) + 1) // 2
        return lines[:midpoint], lines[midpoint:]

    def format_date(value):
        return safe_value(value, lambda item: item.strftime("%d-%m-%Y"))

    def build_education_umum_lines():
        items = sorted(personil.pendidikan_umum, key=lambda item: (item.urutan or 0, item.tahun_tamat or 0, item.id or 0))
        return [f"{safe_value(item.tahun_tamat)}  {safe_value(item.jenjang_pendidikan)}" for item in items]

    def build_education_militer_lines():
        items = sorted(personil.pendidikan_militer, key=lambda item: (item.tanggal_lulus or datetime.min.date(), item.id or 0))
        return [f"{format_date(item.tanggal_lulus)}  {safe_value(item.nama_pendidikan_militer)}" for item in items]

    def build_language_lines(records):
        ordered = sorted(records, key=lambda item: ((item.nama_bahasa or "").lower(), item.id or 0))
        return [f"{safe_value(item.nama_bahasa)}    {safe_value(item.tingkat_kemampuan)}" for item in ordered]

    def build_rank_lines():
        items = sorted(personil.riwayat_pangkat, key=lambda item: (item.tanggal_naik_pangkat or datetime.min.date(), item.id or 0))
        return [f"{format_date(item.tanggal_naik_pangkat)}    {safe_value(item.pangkat)}" for item in items]

    def build_golongan_lines():
        items = sorted(
            personil.riwayat_golongan_pns,
            key=lambda item: (item.tanggal_mulai_golongan or datetime.min.date(), item.id or 0),
        )
        return [f"{format_date(item.tanggal_mulai_golongan)}    {safe_value(item.golongan_lengkap)}" for item in items]

    def build_position_lines():
        items = sorted(personil.riwayat_jabatan, key=lambda item: (item.tanggal_mulai_jabatan or datetime.min.date(), item.id or 0))
        return [f"{format_date(item.tanggal_mulai_jabatan)}    {safe_value(item.jabatan_lengkap)}" for item in items]

    y = top_y
    pdf.setTitle(f"{current_app.config['DETAIL_PDF_TITLE']} {personil.primary_identifier}")

    pdf.setFont("Helvetica", 7.0)
    pdf.drawString(left_margin, y, current_app.config["DETAIL_PDF_HEADER_LINE_1"])
    y -= 8
    header_line_2 = current_app.config["DETAIL_PDF_HEADER_LINE_2"]
    pdf.drawString(left_margin, y, header_line_2)
    header_line_2_width = pdf.stringWidth(header_line_2, "Helvetica", 7.0)
    pdf.setLineWidth(0.5)
    pdf.line(left_margin, y - 1.5, left_margin + header_line_2_width, y - 1.5)
    y -= 16
    pdf.setFont("Helvetica-Bold", 9.0)
    detail_pdf_title = current_app.config["DETAIL_PDF_TITLE"]
    pdf.drawCentredString(width / 2, y, detail_pdf_title)
    detail_pdf_title_width = pdf.stringWidth(detail_pdf_title, "Helvetica-Bold", 9.0)
    title_start_x = (width / 2) - (detail_pdf_title_width / 2)
    pdf.setLineWidth(0.6)
    pdf.line(title_start_x, y - 1.8, title_start_x + detail_pdf_title_width, y - 1.8)
    y -= 16

    pdf.setLineWidth(0.6)
    pdf.rect(photo_x, photo_y, photo_width, photo_height, stroke=1, fill=0)
    photo_path = _photo_file_path(personil)
    if photo_path:
        try:
            pdf.drawImage(
                ImageReader(str(photo_path)),
                photo_x + 2,
                photo_y + 2,
                width=photo_width - 4,
                height=photo_height - 4,
                preserveAspectRatio=True,
                anchor="c",
                mask="auto",
            )
        except Exception:
            pdf.setFont("Helvetica", 7)
            pdf.drawCentredString(photo_x + (photo_width / 2), photo_y + (photo_height / 2), "FOTO")

    birth_text = "-"
    if personil.tempat_lahir or personil.tanggal_lahir:
        left_birth = safe_value(personil.tempat_lahir)
        right_birth = format_date(personil.tanggal_lahir)
        birth_text = f"{left_birth}, {right_birth}" if right_birth != "-" else left_birth

    y = draw_label_row(y, personil.identifier_label, safe_value(personil.primary_identifier)) - 2
    y = draw_label_row(y, "NAMA", safe_value(personil.nama)) - 2
    if personil.is_pns:
        current_golongan = personil.current_riwayat_golongan_pns
        ruang_value = current_golongan.ruang if current_golongan and current_golongan.ruang else personil.ruang_pns
        y = draw_double_row(y, "GOLONGAN", safe_value(personil.pangkat_aktif), "PANGKAT", safe_value(ruang_value)) - 2
        y = draw_label_row(y, "MASA KERJA PNS", safe_value(personil.masa_dinas_prajurit), content_right - value_x - 8) - 2
        y = draw_double_row(y, "TMT PNS", format_date(personil.tmt_pns), "SATUAN", safe_value(personil.satuan)) - 2
    else:
        y = draw_double_row(y, "PANGKAT", safe_value(personil.pangkat_aktif), "STRATA", safe_value(personil.strata_militer)) - 2
        y = draw_label_row(y, "KORPS", safe_value(personil.korps), content_right - value_x - 8) - 2
        y = draw_label_row(y, "MASA DINAS DLM PANGKAT", safe_value(personil.masa_dinas_dalam_pangkat), content_right - value_x - 8) - 2
        y = draw_double_row(y, "TMT TNI", format_date(personil.tmt_tni), "TMT FIKTIF", format_date(personil.tmt_fiktif)) - 2
        y = draw_label_row(y, "MASA DINAS PRAJURIT", safe_value(personil.masa_dinas_prajurit), content_right - value_x - 8) - 2
    y = draw_double_row(y, "TEMPAT / TGL LAHIR", birth_text, "JENIS KELAMIN", safe_value(personil.jenis_kelamin)) - 2
    y = draw_label_row(y, "USIA", safe_value(personil.usia)) - 2
    y = draw_double_row(y, "SUKU", safe_value(personil.suku), "AGAMA", safe_value(personil.agama)) - 2
    y = draw_label_row(y, "JABATAN", safe_value(personil.jabatan_lengkap), content_right - value_x - 8) - 2
    y = draw_label_row(y, "LAMA JABATAN", safe_value(personil.lama_jabatan), content_right - value_x - 8) - 2

    pdf.setFont("Helvetica-Bold", label_font)
    pdf.drawString(left_margin, y, "ALAMAT")
    pdf.setFont("Helvetica", value_font)
    pdf.drawString(colon_x, y, ":")
    y = draw_wrapped_text(value_x, y, safe_value(personil.alamat), content_right - value_x - 8, font_size=value_font, leading=leading) - 4

    y = draw_section_block(y, "I PENDIDIKAN UMUM", build_education_umum_lines(), font_size=6.4, section_leading=7.8)
    if personil.is_militer:
        y = draw_section_block(y, "II PENDIDIKAN MILITER", build_education_militer_lines(), font_size=6.4, section_leading=7.8)
        y = draw_section_block(y, "III BAHASA ASING", build_language_lines(personil.bahasa_asing), font_size=6.4, section_leading=7.8)
        y = draw_section_block(y, "IV BAHASA DAERAH", build_language_lines(personil.bahasa_daerah), font_size=6.4, section_leading=7.8)
        y = draw_section_block(y, "V PROFESI", ["-"], font_size=6.4, section_leading=7.8)
        y = draw_section_block(y, "VI RIWAYAT PANGKAT", build_rank_lines(), font_size=6.2, section_leading=7.5)
        y = draw_section_block(y, "VII RIWAYAT JABATAN", build_position_lines(), font_size=5.8, section_leading=7.0)
        y = draw_section_block(y, "VIII TANDA JASA", ["-"], font_size=6.2, section_leading=7.5)
    else:
        y = draw_section_block(y, "II BAHASA ASING", build_language_lines(personil.bahasa_asing), font_size=6.4, section_leading=7.8)
        y = draw_section_block(y, "III BAHASA DAERAH", build_language_lines(personil.bahasa_daerah), font_size=6.4, section_leading=7.8)
        y = draw_section_block(y, "IV PROFESI", ["-"], font_size=6.4, section_leading=7.8)
        y = draw_section_block(y, "V RIWAYAT GOLONGAN PNS", build_golongan_lines(), font_size=6.2, section_leading=7.5)
        y = draw_section_block(y, "VI RIWAYAT JABATAN", build_position_lines(), font_size=5.8, section_leading=7.0)
        y = draw_section_block(y, "VII TANDA JASA", ["-"], font_size=6.2, section_leading=7.5)

    pdf.setFont("Helvetica", 6.8)
    pdf.drawString(left_margin, 18, datetime.now().strftime("%d %B %Y"))

    pdf.save()
    stream.seek(0)
    safe_nrp = secure_filename(personil.primary_identifier or f"personil_{personil.id}")
    return send_file(
        stream,
        as_attachment=True,
        download_name=f"detail_personil_{safe_nrp}.pdf",
        mimetype="application/pdf",
    )


def _export_sij_docx(record):
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.9)
    section.right_margin = Inches(0.75)

    style = document.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(12)

    def _apply_run_font(run, bold=False, underline=False):
        run.font.name = "Arial"
        run.font.size = Pt(12)
        run.bold = bold
        run.underline = underline
        run_properties = run._element.get_or_add_rPr()
        run_fonts = run_properties.rFonts
        if run_fonts is None:
            run_fonts = OxmlElement("w:rFonts")
            run_properties.append(run_fonts)
        run_fonts.set(qn("w:eastAsia"), "Arial")

    def _set_paragraph_font(paragraph, bold=False, underline=False, align=None, space_after=0, space_before=0):
        if align is not None:
            paragraph.alignment = align
        paragraph.paragraph_format.space_after = Pt(space_after)
        paragraph.paragraph_format.space_before = Pt(space_before)
        for run in paragraph.runs:
            _apply_run_font(run, bold=bold, underline=underline)

    def _set_cell_text(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
        paragraph = cell.paragraphs[0]
        paragraph.alignment = align
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run(text)
        _apply_run_font(run, bold=bold)

    def _clear_table_borders(table):
        table_element = table._element
        table_properties = table_element.tblPr
        borders = table_properties.first_child_found_in("w:tblBorders")
        if borders is None:
            borders = OxmlElement("w:tblBorders")
            table_properties.append(borders)
        for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
            border = borders.find(qn(f"w:{border_name}"))
            if border is None:
                border = OxmlElement(f"w:{border_name}")
                borders.append(border)
            border.set(qn("w:val"), "nil")

    generated_at = datetime.now()
    issue_date = record.updated_at.date() if record.updated_at else generated_at.date()
    nomor_surat = _format_sij_document_number(record, generated_at=generated_at)

    for header_text in ("KOMANDO ARMADA REPUBLIK INDONESIA", "KOMANDO ARMADA III"):
        paragraph = document.add_paragraph()
        run = paragraph.add_run(header_text)
        run.bold = True
        run.underline = True
        _set_paragraph_font(paragraph, bold=True, underline=True, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=0)

    document.add_paragraph("")

    title = document.add_paragraph()
    title.add_run("SURAT IZIN JALAN")
    _set_paragraph_font(title, bold=True, underline=False, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)

    number_paragraph = document.add_paragraph()
    number_paragraph.add_run(f"Nomor {nomor_surat}")
    _set_paragraph_font(number_paragraph, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)

    opening_paragraph = document.add_paragraph()
    opening_paragraph.add_run("Diberikan izin jalan kepada:")
    _set_paragraph_font(opening_paragraph, space_after=8)

    field_table = document.add_table(rows=0, cols=3)
    field_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    field_table.autofit = False
    _clear_table_borders(field_table)

    field_rows = [
        ("Nama", record.nama),
        ("Pangkat / NRP", record.pangkat_nrp),
        ("Jabatan / Kesatuan", record.jabatan_kesatuan),
        ("Pengikut", record.pengikut or "-"),
        ("Pergi Dari", record.pergi_dari),
        ("Tempat Tujuan", record.tempat_tujuan),
        ("Keperluan", record.keperluan),
        ("Berkendaraan", record.kendaraan or "-"),
        ("Berangkat tanggal", _format_display_value(record.berangkat_tanggal)),
        ("Kembali tanggal", _format_display_value(record.kembali_tanggal)),
        ("Catatan", record.catatan or "-"),
    ]

    for label, value in field_rows:
        row_cells = field_table.add_row().cells
        row_cells[0].width = Inches(2.2)
        row_cells[1].width = Inches(0.25)
        row_cells[2].width = Inches(3.8)
        _set_cell_text(row_cells[0], label)
        _set_cell_text(row_cells[1], ":")
        _set_cell_text(row_cells[2], value or "-")

    closing_paragraph = document.add_paragraph()
    closing_paragraph.add_run("Demikian surat izin jalan ini diberikan untuk dipergunakan sebagaimana mestinya.")
    _set_paragraph_font(closing_paragraph, space_before=8, space_after=16)

    footer_table = document.add_table(rows=1, cols=2)
    footer_table.alignment = WD_TABLE_ALIGNMENT.LEFT
    footer_table.autofit = False
    _clear_table_borders(footer_table)
    left_cell = footer_table.rows[0].cells[0]
    right_cell = footer_table.rows[0].cells[1]
    left_cell.width = Inches(3.5)
    right_cell.width = Inches(2.8)

    sign_lines = [
        "Dikeluarkan di Sorong",
        f"Pada tanggal {issue_date.strftime('%d-%m-%Y')}",
        "",
    ]
    if record.uses_an_panglima:
        sign_lines.extend(["a.n. Panglima Koarmada III", record.jabatan_penandatangan])
    else:
        sign_lines.append(record.jabatan_penandatangan)
    sign_lines.extend(["", "", record.nama_penandatangan, record.pangkat_penandatangan])

    for index, line in enumerate(sign_lines):
        paragraph = left_cell.paragraphs[0] if index == 0 else left_cell.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run(line)
        _apply_run_font(run, bold=line == record.nama_penandatangan)

    tembusan_title = left_cell.add_paragraph()
    tembusan_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    tembusan_title.paragraph_format.space_before = Pt(12)
    tembusan_title.paragraph_format.space_after = Pt(0)
    title_run = tembusan_title.add_run("Tembusan:")
    _apply_run_font(title_run)

    for text_line in ("1. Pangkoarmada III", "2. Aspers Pangkoarmada III", "3. Kadisminpers Koarmada III"):
        paragraph = left_cell.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        paragraph.paragraph_format.space_after = Pt(0)
        run = paragraph.add_run(text_line)
        _apply_run_font(run)

    right_cell.text = ""

    stream = BytesIO()
    document.save(stream)
    stream.seek(0)
    safe_name = secure_filename(record.nama or f"sij_{record.id}")
    return send_file(
        stream,
        as_attachment=True,
        download_name=f"sij_{safe_name}_{record.id}.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


def _ensure_schema_updates():
    inspector = inspect(db.engine)
    if inspector.has_table("admin"):
        admin_columns = {column["name"] for column in inspector.get_columns("admin")}
        datetime_type = "TIMESTAMP" if db.engine.url.drivername.startswith("postgresql") else "DATETIME"
        admin_column_definitions = {
            "role": "VARCHAR(20)",
            "is_active": "BOOLEAN",
            "personil_id": "INTEGER",
            "must_change_password": "BOOLEAN",
            "is_full_admin": "BOOLEAN",
            "admin_permissions": "TEXT",
            "created_at": datetime_type,
            "updated_at": datetime_type,
        }

        for column_name, sql_definition in admin_column_definitions.items():
            if column_name not in admin_columns:
                db.session.execute(text(f"ALTER TABLE admin ADD COLUMN {column_name} {sql_definition}"))

        if "role" in admin_column_definitions:
            db.session.execute(text("UPDATE admin SET role = COALESCE(role, 'super_admin') WHERE role IS NULL OR role = ''"))
        db.session.execute(text("UPDATE admin SET is_active = COALESCE(is_active, TRUE) WHERE is_active IS NULL"))
        db.session.execute(text("UPDATE admin SET must_change_password = COALESCE(must_change_password, FALSE) WHERE must_change_password IS NULL"))
        db.session.execute(text("UPDATE admin SET is_full_admin = COALESCE(is_full_admin, FALSE) WHERE is_full_admin IS NULL"))
        db.session.execute(text("UPDATE admin SET admin_permissions = COALESCE(admin_permissions, '') WHERE admin_permissions IS NULL"))
        db.session.execute(text("UPDATE admin SET created_at = COALESCE(created_at, CURRENT_TIMESTAMP) WHERE created_at IS NULL"))
        db.session.execute(text("UPDATE admin SET updated_at = COALESCE(updated_at, CURRENT_TIMESTAMP) WHERE updated_at IS NULL"))
        db.session.commit()

    if inspector.has_table("personil"):
        existing_columns = {column["name"] for column in inspector.get_columns("personil")}
        column_definitions = {
            "jenis_personil": "VARCHAR(20)",
            "satuan": "VARCHAR(120)",
            "nip": "VARCHAR(50)",
            "korps": "VARCHAR(50)",
            "kelompok_militer": "VARCHAR(20)",
            "pangkat_militer": "VARCHAR(80)",
            "asal_lulusan": "VARCHAR(50)",
            "tmt_tni": "DATE",
            "tmt_fiktif": "DATE",
            "golongan_pns": "VARCHAR(50)",
            "ruang_pns": "VARCHAR(20)",
            "tmt_pns": "DATE",
            "tempat_lahir": "VARCHAR(120)",
            "tanggal_lahir": "DATE",
            "jenis_kelamin": "VARCHAR(20)",
            "suku": "VARCHAR(120)",
            "agama": "VARCHAR(50)",
            "status_pernikahan": "VARCHAR(10)",
            "akomodasi": "VARCHAR(120)",
            "alamat": "TEXT",
              "no_hp": "VARCHAR(30)",
              "email": "VARCHAR(120)",
              "profesi": "VARCHAR(160)",
              "kedudukan_dinas": "VARCHAR(20)",
              "bko_satuan_asal": "VARCHAR(160)",
              "bko_tanggal_mulai": "DATE",
              "bko_tanggal_selesai": "DATE",
              "bko_dasar_nomor_surat": "VARCHAR(200)",
              "bko_keterangan": "TEXT",
          }

        for column_name, sql_definition in column_definitions.items():
            if column_name not in existing_columns:
                db.session.execute(text(f"ALTER TABLE personil ADD COLUMN {column_name} {sql_definition}"))

        db.session.execute(
            text("UPDATE personil SET jenis_personil = COALESCE(NULLIF(jenis_personil, ''), 'militer')")
        )
        db.session.commit()

    if inspector.has_table("riwayat_samapta"):
        existing_columns = {column["name"] for column in inspector.get_columns("riwayat_samapta")}
        column_definitions = {
            "tahun_tes": "INTEGER",
            "semester": "VARCHAR(20)",
            "nilai_baterai_a": "VARCHAR(20)",
            "nilai_pull_up": "VARCHAR(20)",
            "nilai_push_up": "VARCHAR(20)",
            "nilai_sit_up": "VARCHAR(20)",
            "nilai_shuttle_run": "VARCHAR(20)",
            "nilai_baterai_c": "VARCHAR(20)",
            "nilai_baterai_b": "VARCHAR(20)",
            "nilai_total_samapta": "VARCHAR(20)",
        }

        for column_name, sql_definition in column_definitions.items():
            if column_name not in existing_columns:
                db.session.execute(text(f"ALTER TABLE riwayat_samapta ADD COLUMN {column_name} {sql_definition}"))

        db.session.commit()

    if inspector.has_table("riwayat_jabatan"):
        existing_columns = {column["name"] for column in inspector.get_columns("riwayat_jabatan")}
        column_definitions = {
            "jenis_riwayat": "VARCHAR(60)",
            "tanggal_selesai": "DATE",
            "keterangan": "TEXT",
            "dasar_nomor_surat": "VARCHAR(200)",
            "lampiran_filename": "VARCHAR(255)",
        }

        for column_name, sql_definition in column_definitions.items():
            if column_name not in existing_columns:
                db.session.execute(text(f"ALTER TABLE riwayat_jabatan ADD COLUMN {column_name} {sql_definition}"))

        db.session.execute(
            text(
                "UPDATE riwayat_jabatan SET jenis_riwayat = COALESCE(NULLIF(jenis_riwayat, ''), 'Jabatan Organik')"
            )
        )
        db.session.commit()

    if inspector.has_table("penugasan_khusus"):
        fallback_input_user = User.query.filter(User.role.in_(("super_admin", "admin"))).order_by(User.id.asc()).first()
        legacy_penugasan_rows = RiwayatJabatan.query.filter(
            RiwayatJabatan.jenis_riwayat.in_(JENIS_PENUGASAN_KHUSUS_CHOICES)
        ).all()
        changed = False
        for item in legacy_penugasan_rows:
            if not item.tanggal_mulai_jabatan or not item.tanggal_selesai or not fallback_input_user:
                continue
            existing = PenugasanKhusus.query.filter_by(
                personil_id=item.personil_id,
                jenis_penugasan=item.jenis_riwayat,
                tanggal_mulai=item.tanggal_mulai_jabatan,
                tanggal_selesai=item.tanggal_selesai,
            ).first()
            if existing:
                continue
            db.session.add(
                PenugasanKhusus(
                    personil_id=item.personil_id,
                    jenis_penugasan=item.jenis_riwayat,
                    tanggal_mulai=item.tanggal_mulai_jabatan,
                    tanggal_selesai=item.tanggal_selesai,
                    keterangan=item.keterangan or item.jabatan_lengkap,
                    lampiran_filename=item.lampiran_filename,
                    input_by_user_id=fallback_input_user.id,
                    created_at=datetime.utcnow(),
                    updated_at=datetime.utcnow(),
                )
            )
            changed = True

        legacy_bko_masuk_rows = RiwayatJabatan.query.filter_by(jenis_riwayat="BKO Masuk").all()
        for item in legacy_bko_masuk_rows:
            personil = item.personil
            if not personil or personil.kedudukan_dinas:
                continue
            personil.kedudukan_dinas = "BKO"
            personil.bko_satuan_asal = " / ".join(
                part for part in [item.kotama, item.kewasgiatan, item.satker, item.sub_satker] if part
            ) or None
            personil.bko_tanggal_mulai = item.tanggal_mulai_jabatan
            personil.bko_tanggal_selesai = item.tanggal_selesai
            personil.bko_dasar_nomor_surat = item.dasar_nomor_surat
            personil.bko_keterangan = item.keterangan or item.jabatan_lengkap
            changed = True

        if changed:
            db.session.commit()

    if inspector.has_table("master_jabatan_aktif"):
        existing_columns = {column["name"] for column in inspector.get_columns("master_jabatan_aktif")}
        column_definitions = {
            "jenis_formasi": "VARCHAR(20)",
            "personil_id": "INTEGER",
                "strata_jabatan": "VARCHAR(20)",
                "pangkat_target": "VARCHAR(80)",
                "korps_target": "VARCHAR(80)",
                "korps_target_multi": "TEXT",
                "target_syardik": "VARCHAR(80)",
                "golongan_target": "VARCHAR(50)",
                "kelas_jabatan": "INTEGER",
                "keterangan": "TEXT",
        }

        for column_name, sql_definition in column_definitions.items():
            if column_name not in existing_columns:
                db.session.execute(text(f"ALTER TABLE master_jabatan_aktif ADD COLUMN {column_name} {sql_definition}"))

        for column_name in ["strata_jabatan", "pangkat_target", "korps_target", "korps_target_multi", "target_syardik", "golongan_target"]:
            if column_name in existing_columns or column_name in column_definitions:
                db.session.execute(
                    text(
                        f"UPDATE master_jabatan_aktif SET {column_name} = NULL "
                        f"WHERE lower(trim(COALESCE({column_name}, ''))) IN ('none', 'null', 'nan')"
                    )
                )

        db.session.commit()

    if inspector.has_table("pengajuan_surat_izin_jalan"):
        existing_columns = {column["name"] for column in inspector.get_columns("pengajuan_surat_izin_jalan")}
        column_definitions = {
            "sij_final_filename": "VARCHAR(255)",
            "alasan_penolakan": "TEXT",
        }

        for column_name, sql_definition in column_definitions.items():
            if column_name not in existing_columns:
                db.session.execute(text(f"ALTER TABLE pengajuan_surat_izin_jalan ADD COLUMN {column_name} {sql_definition}"))

        db.session.commit()


def _ensure_default_master_korps():
    for strata_militer, korps_names in DEFAULT_MASTER_KORPS.items():
        for index, nama_korps in enumerate(korps_names, start=1):
            existing = MasterKorps.query.filter_by(
                nama_korps=nama_korps,
                strata_militer=strata_militer,
            ).first()
            if existing:
                updated = False
                if existing.urutan in (None, 0):
                    existing.urutan = index
                    updated = True
                if existing.is_active is None:
                    existing.is_active = True
                    updated = True
                if updated:
                    existing.updated_at = datetime.utcnow()
                continue

            db.session.add(
                MasterKorps(
                    nama_korps=nama_korps,
                    strata_militer=strata_militer,
                    is_active=True,
                    urutan=index,
                    created_at=datetime.utcnow(),
                    updated_at=datetime.utcnow(),
                )
            )
    db.session.commit()


def _ensure_default_master_satuan():
    for index, nama_satuan in enumerate(DEFAULT_MASTER_SATUAN, start=1):
        existing = MasterSatuan.query.filter_by(nama_satuan=nama_satuan).first()
        if existing:
            updated = False
            if existing.urutan in (None, 0):
                existing.urutan = index
                updated = True
            if existing.is_active is None:
                existing.is_active = True
                updated = True
            if updated:
                existing.updated_at = datetime.utcnow()
            continue

        db.session.add(
            MasterSatuan(
                nama_satuan=nama_satuan,
                is_active=True,
                urutan=index,
                created_at=datetime.utcnow(),
                updated_at=datetime.utcnow(),
            )
        )
    db.session.commit()


def _ensure_master_formasi_consistency():
    for formasi in MasterJabatanAktif.query.all():
        updated = False
        existing_korps_values = _get_formasi_korps_values(formasi)
        if existing_korps_values:
            if _sync_master_formasi_korps_targets(
                formasi,
                existing_korps_values,
                strata_jabatan=formasi.strata_jabatan,
            ):
                updated = True
        if formasi.personil_id:
            personil = db.session.get(Personil, formasi.personil_id)
            if not personil:
                formasi.personil_id = None
                updated = True
            else:
                if formasi.nama_jabatan and personil.jabatan != formasi.nama_jabatan:
                    personil.jabatan = formasi.nama_jabatan
                    updated = True
                inferred_personil_type = "Militer" if personil.is_militer else "PNS"
                if not formasi.jenis_formasi:
                    formasi.jenis_formasi = inferred_personil_type
                    updated = True
                if (formasi.jenis_formasi or "").strip() == "Militer":
                    inferred_strata = _normalize_formasi_strata(personil.strata_militer)
                    if inferred_strata and not formasi.strata_jabatan:
                        formasi.strata_jabatan = inferred_strata
                        updated = True
                    if personil.pangkat_militer and not formasi.pangkat_target:
                        formasi.pangkat_target = personil.pangkat_militer
                        updated = True
                    if personil.korps and not _get_formasi_korps_values(formasi):
                        if _sync_master_formasi_korps_targets(formasi, [personil.korps], strata_jabatan=inferred_strata):
                            updated = True
                    if formasi.golongan_target:
                        formasi.golongan_target = None
                        updated = True
                elif (formasi.jenis_formasi or "").strip() == "PNS":
                    if personil.golongan_pns and not formasi.golongan_target:
                        formasi.golongan_target = personil.golongan_pns
                        updated = True
                    if _get_formasi_korps_values(formasi):
                        if _clear_master_formasi_korps_targets(formasi):
                            updated = True
                    if formasi.strata_jabatan:
                        formasi.strata_jabatan = None
                        updated = True
                    if formasi.pangkat_target:
                        formasi.pangkat_target = None
                        updated = True
        elif not formasi.jenis_formasi:
            if formasi.golongan_target:
                formasi.jenis_formasi = "PNS"
            else:
                formasi.jenis_formasi = "Militer"
            updated = True
        elif (formasi.jenis_formasi or "").strip() != "Militer":
            if _get_formasi_korps_values(formasi):
                if _clear_master_formasi_korps_targets(formasi):
                    updated = True
        if updated:
            formasi.updated_at = datetime.utcnow()
    db.session.commit()


def _ensure_default_admin_scope_assignments():
    default_permissions = [
        "view_personil",
        "add_personil",
        "edit_personil",
        "delete_personil",
        "manage_relations",
        "export_documents",
        "view_dashboard",
        "manage_master_jabatan",
    ]
    default_scope_map = {
        "disminpers": {"full_admin": True, "allowed_satuan": []},
        "spers": {"full_admin": False, "allowed_satuan": ["Spers"]},
        "sintel": {"full_admin": False, "allowed_satuan": ["Sintel", "Denintel"]},
        "skomlek": {"full_admin": False, "allowed_satuan": ["Skomlek", "Disinfolahta", "Dissenlek", "Diskomlek"]},
        "slog": {"full_admin": False, "allowed_satuan": ["Slog", "Dismatbek", "Disharkap"]},
        "sops": {"full_admin": False, "allowed_satuan": ["Sops", "Satkopaska", "Satkopeba"]},
        "srena": {"full_admin": False, "allowed_satuan": ["Srena", "Akun", "Kuwil", "Setum"]},
        "ster": {"full_admin": False, "allowed_satuan": ["Ster", "Dister"]},
        "satban": {"full_admin": False, "allowed_satuan": ["Satban"]},
        "satkat": {"full_admin": False, "allowed_satuan": ["Satkat"]},
        "satkor": {"full_admin": False, "allowed_satuan": ["Satkor"]},
        "satran": {"full_admin": False, "allowed_satuan": ["Satran"]},
    }
    satuan_by_name = {item.nama_satuan.lower(): item for item in MasterSatuan.query.all()}

    for user_account in User.query.filter(User.role.in_(ADMIN_MANAGED_ROLE_CHOICES)).all():
        has_existing_scope = bool(user_account.is_full_admin or user_account.allowed_satuan_links or user_account.permission_set)
        if has_existing_scope:
            continue

        normalized_username = (user_account.username or "").strip().lower()
        if "aspers" in normalized_username:
            continue
        matched_scope = None
        for key, config in default_scope_map.items():
            if key in normalized_username:
                matched_scope = config
                break
        if not matched_scope:
            continue

        user_account.is_full_admin = matched_scope["full_admin"]
        user_account.admin_permissions = ",".join(default_permissions)
        if not matched_scope["full_admin"]:
            selected_ids = []
            for satuan_name in matched_scope["allowed_satuan"]:
                satuan_record = satuan_by_name.get(satuan_name.lower())
                if not satuan_record:
                    continue
                selected_ids.append(str(satuan_record.id))
            _sync_user_allowed_satuan_links(user_account, selected_ids)
        user_account.updated_at = datetime.utcnow()

    db.session.commit()


def _migrate_operator_roles():
    changed = False
    for user_account in User.query.filter(User.role == "admin").all():
        normalized_username = (user_account.username or "").strip().lower()
        if "disminpers" in normalized_username:
            user_account.role = "operator_disminpers"
            user_account.updated_at = datetime.utcnow()
            changed = True

    if changed:
        db.session.commit()


def _ensure_default_super_admin():
    if not current_app.config["ENABLE_BOOTSTRAP_SUPER_ADMIN"]:
        return
    username = current_app.config["DEFAULT_SUPER_ADMIN_USERNAME"]
    password = current_app.config["DEFAULT_SUPER_ADMIN_PASSWORD"]
    if not username or not password or len(password) < max(16, PASSWORD_MIN_LENGTH):
        current_app.logger.warning("Bootstrap super admin dilewati: username/password tidak aman atau kosong.")
        return
    existing_admin = User.query.filter_by(username=username).first()

    if existing_admin:
        if not existing_admin.role:
            existing_admin.role = "super_admin"
        if existing_admin.is_active is None:
            existing_admin.is_active = True
        if not existing_admin.created_at:
            existing_admin.created_at = datetime.utcnow()
        existing_admin.updated_at = datetime.utcnow()
        db.session.commit()
        return

    admin = User(
        username=username,
        password_hash=generate_password_hash(password),
        role="super_admin",
        is_active=True,
        created_at=datetime.utcnow(),
        updated_at=datetime.utcnow(),
    )
    db.session.add(admin)
    db.session.commit()


if __name__ == "__main__":
    app = create_app()
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")), debug=False)

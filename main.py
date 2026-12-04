import hashlib
import io
import os
import re
from datetime import datetime
from typing import Any, Dict, List, Optional

import openpyxl
import pandas as pd
from fastapi import Body, FastAPI, File, Form, Query, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from sqlalchemy import Column, DateTime, Integer, String, create_engine
from sqlalchemy.orm import declarative_base, sessionmaker
from starlette.middleware.sessions import SessionMiddleware

DATABASE_URL = os.getenv("DATABASE_URL", "sqlite:///./pcgd_phuong.db")
if DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql://", 1)

SECRET_KEY = os.getenv("SECRET_KEY", "pcgd-phuong2-baoloc-secret-2026")

connect_args = {"check_same_thread": False} if DATABASE_URL.startswith("sqlite") else {}
engine = create_engine(DATABASE_URL, pool_pre_ping=True, connect_args=connect_args)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()


class SchoolUnit(Base):
    __tablename__ = "schools"
    id = Column(Integer, primary_key=True, index=True)
    code = Column(String(40), unique=True, nullable=False, index=True)
    name = Column(String(200), nullable=False)
    level_type = Column(String(50), default="PHỔ CẬP")
    assigned_to = Column(String(120), default="")
    created_at = Column(DateTime, default=datetime.utcnow)


class OrganizationUnit(Base):
    __tablename__ = "organizations"
    id = Column(Integer, primary_key=True, index=True)
    name = Column(String(150), unique=True, nullable=False, index=True)
    code = Column(String(50), default="")
    school_code = Column(String(40), default="")
    description = Column(String(255), default="")
    created_at = Column(DateTime, default=datetime.utcnow)


class UserAccount(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    unit_name = Column(String(200), nullable=False)
    email = Column(String(200), unique=True, nullable=False, index=True)
    password_hash = Column(String(128), nullable=False)
    role = Column(String(50), nullable=False, default="TRUONG")
    scope = Column(String(150), default="")
    assigned_to = Column(String(150), default="")
    school_code = Column(String(40), default="")
    created_at = Column(DateTime, default=datetime.utcnow)


class Resident(Base):
    __tablename__ = "residents"
    id = Column(Integer, primary_key=True, index=True)
    nam_hoc = Column(String(20), default="2026-2027", index=True)
    ma_nhan_khau = Column(String(50), default="")
    so_phieu = Column(String(50), default="", index=True)
    to_dan_pho = Column(String(100), default="", index=True)
    school_code = Column(String(40), default="", index=True)
    school_name = Column(String(200), default="")
    dia_chi = Column(String(255), default="")
    chu_ho = Column(String(150), default="", index=True)
    dien_thoai = Column(String(50), default="")
    dien_cu_tru = Column(String(50), default="Thường trú")
    ho_ten = Column(String(150), nullable=False, index=True)
    ngay_sinh = Column(String(30), default="")
    nam_sinh = Column(Integer, nullable=False, index=True)
    gioi_tinh = Column(String(20), default="Nam")
    dan_toc = Column(String(80), default="Kinh")
    ton_giao = Column(String(80), default="Không")
    dan_toc_ton_giao = Column(String(120), default="Kinh / Không")
    trinh_do_vh = Column(String(50), default="")
    ten_lop = Column(String(80), default="")
    ten_truong = Column(String(200), default="")
    trinh_do_tn = Column(String(50), default="Chưa")
    nam_tot_nghiep = Column(String(20), default="")
    trang_thai_hoc = Column(String(50), default="Đang học")
    tinh_trang_mu_chu = Column(String(50), default="Không")
    mu_chu_muc = Column(Integer, default=0)  # 0: Biết chữ/Không, 1: Mức 1 (< lớp 3), 2: Mức 2 (< lớp 5)
    ghi_chu = Column(String(300), default="")
    is_deleted = Column(Integer, default=0, index=True)
    deleted_at = Column(String(50), default="")


def hash_password(raw: str) -> str:
    return hashlib.sha256((raw + ":" + SECRET_KEY).encode("utf-8")).hexdigest()


def clean_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in {"nan", "none", "nat", "<na>"} else s


def parse_int_safe(val: Any, default: int = 0) -> int:
    s = clean_text(val)
    if not s:
        return default
    m = re.search(r"-?\d+", s)
    if not m:
        return default
    try:
        return int(m.group(0))
    except ValueError:
        return default


def extract_birth_year(val: Any, default: int = 2000) -> int:
    if isinstance(val, (int, float)) and not pd.isna(val):
        iv = int(val)
        if 1900 <= iv <= 2030:
            return iv
    s = clean_text(val)
    if not s:
        return default
    m4 = re.search(r"\b(19\d{2}|20\d{2})\b", s)
    if m4:
        return int(m4.group(1))
    return parse_int_safe(s, default)


def normalize_to_name(raw_to: Any) -> str:
    s = clean_text(raw_to)
    if not s:
        return "Chưa phân tổ"
    m = re.match(r"^(?:tổ(?:\s*dân\s*phố)?|tdp)\s*0*(\d+)$", s, flags=re.IGNORECASE)
    if m:
        return f"Tổ {int(m.group(1))}"
    return s


def infer_illiteracy_level(tinh_trang: str, trinh_do_vh: str = "", muc_explicit: int = 0) -> int:
    if muc_explicit in (1, 2):
        return muc_explicit
    st = clean_text(tinh_trang).lower()
    vh = clean_text(trinh_do_vh)
    if "mức 2" in st or "m2" in st:
        return 2
    if "mức 1" in st or "m1" in st or "mù chữ" in st or "tái mù chữ" in st:
        return 1
    if vh in {"0/12", "1/12", "2/12"}:
        return 1
    if vh in {"3/12", "4/12"}:
        return 2
    return 0


def ensure_organization_exists(db, raw_to: Any, school_code: str = "") -> str:
    norm = normalize_to_name(raw_to)
    if not norm or norm == "Chưa phân tổ":
        return "Chưa phân tổ"
    existing = db.query(OrganizationUnit).filter(OrganizationUnit.name == norm).first()
    if not existing:
        m = re.search(r"(\d+)", norm)
        code = f"T{int(m.group(1)):02d}" if m else re.sub(r"\W+", "_", norm.upper())[:20]
        db.add(
            OrganizationUnit(
                name=norm,
                code=code,
                school_code=clean_text(school_code),
                description=f"{norm} - Tự động bổ sung từ dữ liệu",
            )
        )
        db.flush()
    return norm


def ensure_school_exists(db, school_code: Any, school_name: Any = "", assigned_to: str = "") -> tuple[str, str]:
    sc = clean_text(school_code).upper()
    sn = clean_text(school_name)
    if not sc and not sn:
        return "", ""
    if not sc and sn:
        sc = re.sub(r"[^A-Z0-9]+", "_", sn.upper()).strip("_")[:24]
    existing = db.query(SchoolUnit).filter(SchoolUnit.code == sc).first()
    if not existing:
        db.add(
            SchoolUnit(
                code=sc,
                name=sn or f"Trường {sc}",
                level_type="PHỔ CẬP",
                assigned_to=clean_text(assigned_to),
            )
        )
        db.flush()
    elif sn and existing.name != sn:
        existing.name = sn
        db.flush()
    return sc, (sn or existing.name)


def resident_to_dict(r: Resident, idx: int = 0) -> Dict[str, Any]:
    return {
        "stt": idx,
        "id": r.id,
        "nam_hoc": r.nam_hoc,
        "ma_nhan_khau": r.ma_nhan_khau,
        "so_phieu": r.so_phieu,
        "to_dan_pho": normalize_to_name(r.to_dan_pho),
        "school_code": r.school_code or "",
        "school_name": r.school_name or r.ten_truong or "",
        "dia_chi": r.dia_chi,
        "chu_ho": r.chu_ho,
        "dien_thoai": r.dien_thoai,
        "dien_cu_tru": r.dien_cu_tru,
        "ho_ten": r.ho_ten,
        "ngay_sinh": r.ngay_sinh,
        "nam_sinh": r.nam_sinh,
        "gioi_tinh": r.gioi_tinh,
        "dan_toc": r.dan_toc,
        "ton_giao": r.ton_giao,
        "dan_toc_ton_giao": r.dan_toc_ton_giao or f"{r.dan_toc or 'Kinh'} / {r.ton_giao or 'Không'}",
        "trinh_do_vh": r.trinh_do_vh,
        "ten_lop": r.ten_lop,
        "ten_truong": r.ten_truong or r.school_name or "",
        "trinh_do_tn": r.trinh_do_tn,
        "nam_tot_nghiep": r.nam_tot_nghiep,
        "trang_thai_hoc": r.trang_thai_hoc,
        "tinh_trang_mu_chu": r.tinh_trang_mu_chu,
        "mu_chu_muc": r.mu_chu_muc or 0,
        "ghi_chu": r.ghi_chu,
        "is_deleted": r.is_deleted or 0,
    }


def init_db():
    Base.metadata.create_all(bind=engine)
    db = SessionLocal()
    try:
        # 1. Tạo trước 20 Tổ
        if db.query(OrganizationUnit).count() == 0:
            for i in range(1, 21):
                db.add(
                    OrganizationUnit(
                        name=f"Tổ {i}",
                        code=f"T{i:02d}",
                        school_code=f"TR{((i - 1) // 2) + 1:02d}",
                        description=f"Tổ {i} - Phường 2 Bảo Lộc, Lâm Đồng",
                    )
                )

        # 2. Tạo mã và danh sách 10 trường học (tên trường có thể cập nhật/bổ sung sau)
        if db.query(SchoolUnit).count() == 0:
            for idx in range(1, 11):
                sc = f"P2BL-TR{idx:02d}"
                db.add(
                    SchoolUnit(
                        code=sc,
                        name=f"Trường học số {idx} (Chờ cập nhật tên)",
                        level_type="PCGD - XMC",
                        assigned_to=f"Tổ {(idx * 2) - 1} - Tổ {idx * 2}",
                    )
                )

        # 3. Tài khoản Quản trị cấp Phường + 10 tài khoản cho 10 trường học
        if db.query(UserAccount).count() == 0:
            db.add(
                UserAccount(
                    unit_name="Quản trị PCGD-XMC Cấp Phường (Phường 2 Bảo Lộc)",
                    email="admin@phuong2baoloc.edu.vn",
                    password_hash=hash_password("123456"),
                    role="ADMIN",
                    scope="ALL",
                    assigned_to="",
                    school_code="PHUONG2",
                )
            )
            for idx in range(1, 11):
                sc = f"P2BL-TR{idx:02d}"
                to_phu_trach = f"Tổ {(idx * 2) - 1}"
                db.add(
                    UserAccount(
                        unit_name=f"Trường học số {idx} (Mã: {sc})",
                        email=f"truong{idx:02d}@phuong2baoloc.edu.vn",
                        password_hash=hash_password("123456"),
                        role="TRUONG",
                        scope=sc,
                        assigned_to=to_phu_trach,
                        school_code=sc,
                    )
                )
        db.commit()
    finally:
        db.close()


app = FastAPI(title="Hệ thống PCGD - XMC Cấp Phường (Phường 2 Bảo Lộc)")
app.add_middleware(SessionMiddleware, secret_key=SECRET_KEY, same_site="lax")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
templates = Jinja2Templates(directory=os.path.join(BASE_DIR, "templates"))


@app.on_event("startup")
def on_startup():
    init_db()


def get_current_user(request: Request) -> Optional[dict]:
    return request.session.get("user")


def is_admin(user: Optional[dict]) -> bool:
    return bool(user) and str(user.get("role", "")).upper() in {"ADMIN", "PHUONG", "BAN_CHI_DAO"}


@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    user = get_current_user(request)
    return templates.TemplateResponse(request=request, name="index.html", context={"user": user})


@app.post("/api/login")
def login(request: Request, email: str = Form(...), password: str = Form(...)):
    db = SessionLocal()
    try:
        u = db.query(UserAccount).filter(UserAccount.email == email.strip().lower()).first()
        if not u or u.password_hash != hash_password(password):
            return JSONResponse({"ok": False, "message": "Email hoặc mật khẩu không đúng."}, status_code=401)
        request.session["user"] = {
            "id": u.id,
            "unit_name": u.unit_name,
            "email": u.email,
            "role": u.role,
            "scope": u.scope,
            "assigned_to": normalize_to_name(u.assigned_to) if u.assigned_to else "",
            "school_code": u.school_code or "",
        }
        return {"ok": True, "user": request.session["user"]}
    finally:
        db.close()


@app.post("/api/logout")
def logout(request: Request):
    request.session.clear()
    return {"ok": True}


# --- QUẢN TRỊ TỔ, TRƯỜNG & TÀI KHOẢN ---
@app.get("/api/organizations")
def list_organizations():
    db = SessionLocal()
    try:
        orgs = db.query(OrganizationUnit).order_by(OrganizationUnit.id.asc()).all()
        items = [
            {
                "id": o.id,
                "name": normalize_to_name(o.name),
                "code": o.code,
                "school_code": o.school_code or "",
                "description": o.description or "",
            }
            for o in orgs
        ]
        return {"ok": True, "items": items}
    finally:
        db.close()


@app.post("/api/organizations")
def create_organization(
    request: Request,
    name: str = Form(...),
    code: str = Form(""),
    school_code: str = Form(""),
    description: str = Form(""),
):
    user = get_current_user(request)
    if user and not is_admin(user):
        return JSONResponse({"ok": False, "message": "Chỉ tài khoản Quản trị cấp Phường mới được tạo tổ mới."}, status_code=403)
    norm_name = normalize_to_name(name)
    if not norm_name or norm_name == "Chưa phân tổ":
        return JSONResponse({"ok": False, "message": "Tên tổ không hợp lệ."}, status_code=400)
    db = SessionLocal()
    try:
        if db.query(OrganizationUnit).filter(OrganizationUnit.name == norm_name).first():
            return JSONResponse({"ok": False, "message": f"'{norm_name}' đã tồn tại."}, status_code=400)
        org = OrganizationUnit(
            name=norm_name,
            code=clean_text(code) or norm_name.upper().replace(" ", "_"),
            school_code=clean_text(school_code).upper(),
            description=clean_text(description),
        )
        db.add(org)
        db.commit()
        db.refresh(org)
        return {"ok": True, "item": {"id": org.id, "name": org.name, "code": org.code, "school_code": org.school_code, "description": org.description}}
    finally:
        db.close()


@app.get("/api/schools")
def list_schools():
    db = SessionLocal()
    try:
        rows = db.query(SchoolUnit).order_by(SchoolUnit.id.asc()).all()
        items = [
            {
                "id": s.id,
                "code": s.code,
                "name": s.name,
                "level_type": s.level_type,
                "assigned_to": s.assigned_to,
            }
            for s in rows
        ]
        return {"ok": True, "items": items}
    finally:
        db.close()


@app.post("/api/schools")
def upsert_school(
    request: Request,
    code: str = Form(...),
    name: str = Form(...),
    level_type: str = Form("PCGD - XMC"),
    assigned_to: str = Form(""),
):
    user = get_current_user(request)
    if user and not is_admin(user):
        return JSONResponse({"ok": False, "message": "Chỉ Quản trị cấp Phường mới được cập nhật mã/tên trường."}, status_code=403)
    sc = clean_text(code).upper()
    sn = clean_text(name)
    if not sc or not sn:
        return JSONResponse({"ok": False, "message": "Vui lòng nhập đầy đủ Mã trường và Tên trường."}, status_code=400)
    db = SessionLocal()
    try:
        sc_norm, sn_norm = ensure_school_exists(db, sc, sn, assigned_to)
        db.commit()
        s = db.query(SchoolUnit).filter(SchoolUnit.code == sc_norm).first()
        if s:
            s.level_type = clean_text(level_type) or s.level_type
            if clean_text(assigned_to):
                s.assigned_to = clean_text(assigned_to)
            db.commit()
        return {"ok": True, "item": {"code": sc_norm, "name": sn_norm, "assigned_to": assigned_to}}
    finally:
        db.close()


@app.get("/api/users")
def list_users(request: Request):
    user = get_current_user(request)
    if not user or not is_admin(user):
        return JSONResponse({"ok": False, "message": "Yêu cầu quyền Quản trị cấp Phường."}, status_code=403)
    db = SessionLocal()
    try:
        users = db.query(UserAccount).order_by(UserAccount.id.asc()).all()
        return {
            "ok": True,
            "items": [
                {
                    "id": u.id,
                    "unit_name": u.unit_name,
                    "email": u.email,
                    "role": u.role,
                    "scope": u.scope,
                    "assigned_to": u.assigned_to,
                    "school_code": u.school_code,
                }
                for u in users
            ],
        }
    finally:
        db.close()


@app.post("/api/users")
def create_user(
    request: Request,
    unit_name: str = Form(...),
    email: str = Form(...),
    password: str = Form("123456"),
    role: str = Form("TRUONG"),
    school_code: str = Form(""),
    assigned_to: str = Form(""),
):
    user = get_current_user(request)
    if user and not is_admin(user):
        return JSONResponse({"ok": False, "message": "Chỉ Quản trị cấp Phường mới được tạo tài khoản."}, status_code=403)
    em = clean_text(email).lower()
    un = clean_text(unit_name)
    if not em or not un:
        return JSONResponse({"ok": False, "message": "Vui lòng nhập Tên đơn vị/trường và Email."}, status_code=400)
    db = SessionLocal()
    try:
        if db.query(UserAccount).filter(UserAccount.email == em).first():
            return JSONResponse({"ok": False, "message": "Email tài khoản đã tồn tại."}, status_code=400)
        sc = clean_text(school_code).upper()
        if sc:
            ensure_school_exists(db, sc, un, assigned_to)
        to_norm = ensure_organization_exists(db, assigned_to, sc) if clean_text(assigned_to) else ""
        acc = UserAccount(
            unit_name=un,
            email=em,
            password_hash=hash_password(password or "123456"),
            role=clean_text(role).upper() or "TRUONG",
            scope=sc or to_norm,
            assigned_to=to_norm,
            school_code=sc,
        )
        db.add(acc)
        db.commit()
        return {"ok": True, "message": f"Đã tạo tài khoản {em} ({sc or 'Tổ'})"}
    finally:
        db.close()


@app.post("/api/rollover")
def rollover_year(
    request: Request,
    from_nam_hoc: str = Form("2026-2027"),
    to_nam_hoc: str = Form("2027-2028"),
):
    user = get_current_user(request)
    if user and not is_admin(user):
        return JSONResponse({"ok": False, "message": "Chỉ Quản trị cấp Phường mới được chuyển năm học."}, status_code=403)
    src_y = clean_text(from_nam_hoc)
    dst_y = clean_text(to_nam_hoc)
    if not src_y or not dst_y or src_y == dst_y:
        return JSONResponse({"ok": False, "message": "Năm học nguồn và năm học đích không hợp lệ."}, status_code=400)
    db = SessionLocal()
    try:
        src_rows = db.query(Resident).filter(Resident.nam_hoc == src_y, (Resident.is_deleted == 0) | (Resident.is_deleted.is_(None))).all()
        copied = 0
        for r in src_rows:
            db.add(
                Resident(
                    nam_hoc=dst_y,
                    ma_nhan_khau=r.ma_nhan_khau,
                    so_phieu=r.so_phieu,
                    to_dan_pho=r.to_dan_pho,
                    school_code=r.school_code,
                    school_name=r.school_name,
                    dia_chi=r.dia_chi,
                    chu_ho=r.chu_ho,
                    dien_thoai=r.dien_thoai,
                    dien_cu_tru=r.dien_cu_tru,
                    ho_ten=r.ho_ten,
                    ngay_sinh=r.ngay_sinh,
                    nam_sinh=r.nam_sinh,
                    gioi_tinh=r.gioi_tinh,
                    dan_toc=r.dan_toc,
                    ton_giao=r.ton_giao,
                    dan_toc_ton_giao=r.dan_toc_ton_giao,
                    trinh_do_vh=r.trinh_do_vh,
                    ten_lop=r.ten_lop,
                    ten_truong=r.ten_truong,
                    trinh_do_tn=r.trinh_do_tn,
                    nam_tot_nghiep=r.nam_tot_nghiep,
                    trang_thai_hoc=r.trang_thai_hoc,
                    tinh_trang_mu_chu=r.tinh_trang_mu_chu,
                    mu_chu_muc=r.mu_chu_muc,
                    ghi_chu=r.ghi_chu,
                    is_deleted=0,
                )
            )
            copied += 1
        db.commit()
        return {"ok": True, "copied": copied, "message": f"Đã sao chép {copied} nhân khẩu từ {src_y} sang {dst_y}."}
    finally:
        db.close()


# --- QUẢN LÝ NHÂN KHẨU & NHẬP EXCEL (TỰ BỔ SUNG TỔ & MÃ/TÊN TRƯỜNG) ---
@app.get("/api/residents")
def list_residents(
    request: Request,
    nam_hoc: str = "2026-2027",
    to_dan_pho: str = "",
    school_code: str = "",
    q: str = "",
    include_deleted: bool = False,
):
    user = get_current_user(request)
    db = SessionLocal()
    try:
        query = db.query(Resident).filter(Resident.nam_hoc == nam_hoc)
        if not include_deleted:
            query = query.filter((Resident.is_deleted == 0) | (Resident.is_deleted.is_(None)))
        if user and not is_admin(user):
            if user.get("school_code"):
                query = query.filter(Resident.school_code == user["school_code"])
            elif user.get("assigned_to"):
                query = query.filter(Resident.to_dan_pho == user["assigned_to"])
        else:
            if clean_text(to_dan_pho) and clean_text(to_dan_pho).upper() != "ALL":
                query = query.filter(Resident.to_dan_pho == normalize_to_name(to_dan_pho))
            if clean_text(school_code) and clean_text(school_code).upper() != "ALL":
                query = query.filter(Resident.school_code == clean_text(school_code).upper())

        rows = query.order_by(Resident.id.asc()).all()
        kw = clean_text(q).lower()
        if kw:
            rows = [
                r
                for r in rows
                if kw in (r.ho_ten or "").lower()
                or kw in (r.chu_ho or "").lower()
                or kw in (r.so_phieu or "").lower()
                or kw in (r.dia_chi or "").lower()
                or kw in (r.to_dan_pho or "").lower()
                or kw in (r.school_code or "").lower()
                or kw in (r.school_name or "").lower()
            ]
        items = [resident_to_dict(r, idx=i + 1) for i, r in enumerate(rows)]
        return {"ok": True, "total": len(items), "items": items}
    finally:
        db.close()


@app.post("/api/residents")
def add_resident(request: Request, payload: Optional[Dict[str, Any]] = Body(default=None)):
    user = get_current_user(request)
    data = payload or {}
    ho_ten = clean_text(data.get("ho_ten"))
    if not ho_ten:
        return JSONResponse({"ok": False, "message": "Vui lòng nhập Họ và tên."}, status_code=400)

    nam_sinh = extract_birth_year(data.get("nam_sinh"), default=2000)
    gioi_tinh = clean_text(data.get("gioi_tinh")) or "Nam"
    dan_toc = clean_text(data.get("dan_toc")) or "Kinh"
    ton_giao = clean_text(data.get("ton_giao")) or "Không"
    trinh_do_vh = clean_text(data.get("trinh_do_vh"))
    tinh_trang_mu_chu = clean_text(data.get("tinh_trang_mu_chu")) or "Không"
    muc_explicit = parse_int_safe(data.get("mu_chu_muc"), 0)
    mu_chu_muc = infer_illiteracy_level(tinh_trang_mu_chu, trinh_do_vh, muc_explicit)

    sc_raw = clean_text(data.get("school_code")) or (user.get("school_code", "") if user and not is_admin(user) else "")
    sn_raw = clean_text(data.get("school_name")) or clean_text(data.get("ten_truong"))

    db = SessionLocal()
    try:
        sc_norm, sn_norm = ensure_school_exists(db, sc_raw, sn_raw, clean_text(data.get("to_dan_pho")))
        to_norm = ensure_organization_exists(db, data.get("to_dan_pho") or (user.get("assigned_to", "") if user and not is_admin(user) else ""), sc_norm)

        r = Resident(
            nam_hoc=clean_text(data.get("nam_hoc")) or "2026-2027",
            ma_nhan_khau=clean_text(data.get("ma_nhan_khau")),
            so_phieu=clean_text(data.get("so_phieu")),
            to_dan_pho=to_norm,
            school_code=sc_norm,
            school_name=sn_norm,
            ten_truong=sn_norm,
            dia_chi=clean_text(data.get("dia_chi")),
            chu_ho=clean_text(data.get("chu_ho")),
            dien_thoai=clean_text(data.get("dien_thoai")),
            dien_cu_tru=clean_text(data.get("dien_cu_tru")) or "Thường trú",
            ho_ten=ho_ten,
            ngay_sinh=clean_text(data.get("ngay_sinh")),
            nam_sinh=nam_sinh,
            gioi_tinh=gioi_tinh,
            dan_toc=dan_toc,
            ton_giao=ton_giao,
            dan_toc_ton_giao=f"{dan_toc} / {ton_giao}",
            trinh_do_vh=trinh_do_vh,
            ten_lop=clean_text(data.get("ten_lop")),
            trinh_do_tn=clean_text(data.get("trinh_do_tn")) or "Chưa",
            nam_tot_nghiep=clean_text(data.get("nam_tot_nghiep")),
            trang_thai_hoc=clean_text(data.get("trang_thai_hoc")) or "Đang học",
            tinh_trang_mu_chu=tinh_trang_mu_chu,
            mu_chu_muc=mu_chu_muc,
            ghi_chu=clean_text(data.get("ghi_chu")),
            is_deleted=0,
        )
        db.add(r)
        db.commit()
        db.refresh(r)
        return {"ok": True, "item": resident_to_dict(r)}
    finally:
        db.close()


@app.delete("/api/residents/{resident_id}")
def delete_resident(resident_id: int, permanent: bool = Query(False)):
    db = SessionLocal()
    try:
        r = db.query(Resident).filter(Resident.id == resident_id).first()
        if not r:
            return JSONResponse({"ok": False, "message": "Không tìm thấy bản ghi."}, status_code=404)
        if permanent:
            db.delete(r)
        else:
            r.is_deleted = 1
            r.deleted_at = datetime.utcnow().isoformat()
        db.commit()
        return {"ok": True}
    finally:
        db.close()


@app.post("/api/residents/bulk-soft-delete")
def bulk_soft_delete(payload: Dict[str, Any] = Body(...)):
    ids = [int(x) for x in (payload.get("ids") or []) if str(x).isdigit()]
    if not ids:
        return JSONResponse({"ok": False, "message": "Chưa chọn bản ghi nào."}, status_code=400)
    db = SessionLocal()
    try:
        cnt = (
            db.query(Resident)
            .filter(Resident.id.in_(ids))
            .update({Resident.is_deleted: 1, Resident.deleted_at: datetime.utcnow().isoformat()}, synchronize_session=False)
        )
        db.commit()
        return {"ok": True, "deleted": cnt}
    finally:
        db.close()


def parse_dataframe_to_residents(
    db,
    df: pd.DataFrame,
    default_nam_hoc: str,
    default_to: str = "",
    default_school_code: str = "",
    default_school_name: str = "",
) -> tuple[List[Resident], int]:
    col_map = {str(c).strip().lower(): c for c in df.columns}

    def pick(cands: List[str]) -> Optional[Any]:
        for k in cands:
            if k.lower() in col_map:
                return col_map[k.lower()]
        for col_low, orig in col_map.items():
            for k in cands:
                if k.lower() in col_low:
                    return orig
        return None

    c_ho_ten = pick(["họ và tên", "họ tên", "ho ten"])
    c_ho_dem = pick(["họ đệm", "ho dem"])
    c_ten = pick(["tên", "ten"])
    c_nam_sinh = pick(["năm sinh", "nam sinh", "ngày sinh", "ngay sinh"])
    c_ngay_sinh = pick(["ngày sinh", "ngay sinh"])
    c_gioi_tinh = pick(["giới tính", "gioi tinh", "nữ", "nu"])
    c_dan_toc = pick(["dân tộc", "dan toc"])
    c_ton_giao = pick(["tôn giáo", "ton giao"])
    c_dt_tg = pick(["dân tộc / tôn giáo", "dân tộc/tôn giáo"])
    c_to = pick(["kp/thôn/ấp/tổ", "tổ dân phố", "to dan pho", "tổ", "thôn/xóm", "đơn vị"])
    c_school_code = pick(["mã trường", "ma truong", "school_code"])
    c_school_name = pick(["tên trường", "ten truong", "trường"])
    c_dia_chi = pick(["địa chỉ", "dia chi", "nơi cư trú"])
    c_chu_ho = pick(["chủ hộ", "chu ho", "họ tên chủ hộ"])
    c_so_phieu = pick(["số phiếu", "so phieu"])
    c_trinh_do_vh = pick(["trình độ văn hóa", "trinh do van hoa"])
    c_ten_lop = pick(["tên lớp", "lớp"])
    c_trinh_do_tn = pick(["bậc tốt nghiệp", "trình độ tn", "tốt nghiệp"])
    c_trang_thai_hoc = pick(["trạng thái học", "trang thai hoc"])
    c_mu_chu = pick(["tình trạng mù chữ", "mù chữ", "mu chu"])

    added_orgs = set()
    out: List[Resident] = []

    for _, row in df.iterrows():
        ho_ten = clean_text(row[c_ho_ten]) if c_ho_ten else ""
        if not ho_ten:
            hd = clean_text(row[c_ho_dem]) if c_ho_dem else ""
            tn = clean_text(row[c_ten]) if c_ten else ""
            ho_ten = f"{hd} {tn}".strip()
        if not ho_ten or ho_ten.lower() in {"họ và tên", "tổng cộng", "cộng"}:
            continue

        nam_sinh = extract_birth_year(row[c_nam_sinh] if c_nam_sinh else None, default=2000)
        ngay_sinh = clean_text(row[c_ngay_sinh]) if c_ngay_sinh else ""

        gioi_tinh = "Nam"
        if c_gioi_tinh:
            gv = clean_text(row[c_gioi_tinh]).lower()
            if gv in {"nữ", "nu", "x", "female", "f"}:
                gioi_tinh = "Nữ"

        dan_toc = clean_text(row[c_dan_toc]) if c_dan_toc else ""
        ton_giao = clean_text(row[c_ton_giao]) if c_ton_giao else ""
        if not dan_toc and c_dt_tg:
            parts = [p.strip() for p in re.split(r"[/|]", clean_text(row[c_dt_tg])) if p.strip()]
            dan_toc = parts[0] if len(parts) >= 1 else "Kinh"
            ton_giao = parts[1] if len(parts) >= 2 else "Không"
        dan_toc = dan_toc or "Kinh"
        ton_giao = ton_giao or "Không"

        row_sc = clean_text(row[c_school_code]) if c_school_code else default_school_code
        row_sn = clean_text(row[c_school_name]) if c_school_name else default_school_name
        sc_norm, sn_norm = ensure_school_exists(db, row_sc, row_sn, clean_text(row[c_to]) if c_to else default_to)

        raw_to = clean_text(row[c_to]) if c_to else default_to
        before_cnt = db.query(OrganizationUnit).count()
        to_norm = ensure_organization_exists(db, raw_to, sc_norm)
        after_cnt = db.query(OrganizationUnit).count()
        if after_cnt > before_cnt and to_norm != "Chưa phân tổ":
            added_orgs.add(to_norm)

        tinh_trang_mu_chu = clean_text(row[c_mu_chu]) if c_mu_chu else "Không"
        trinh_do_vh = clean_text(row[c_trinh_do_vh]) if c_trinh_do_vh else ""
        mu_chu_muc = infer_illiteracy_level(tinh_trang_mu_chu, trinh_do_vh, 0)

        out.append(
            Resident(
                nam_hoc=default_nam_hoc,
                so_phieu=clean_text(row[c_so_phieu]) if c_so_phieu else "",
                to_dan_pho=to_norm,
                school_code=sc_norm,
                school_name=sn_norm,
                ten_truong=sn_norm,
                dia_chi=clean_text(row[c_dia_chi]) if c_dia_chi else "",
                chu_ho=clean_text(row[c_chu_ho]) if c_chu_ho else "",
                ho_ten=ho_ten,
                ngay_sinh=ngay_sinh,
                nam_sinh=nam_sinh,
                gioi_tinh=gioi_tinh,
                dan_toc=dan_toc,
                ton_giao=ton_giao,
                dan_toc_ton_giao=f"{dan_toc} / {ton_giao}",
                trinh_do_vh=trinh_do_vh,
                ten_lop=clean_text(row[c_ten_lop]) if c_ten_lop else "",
                trinh_do_tn=(clean_text(row[c_trinh_do_tn]) if c_trinh_do_tn else "") or "Chưa",
                trang_thai_hoc=(clean_text(row[c_trang_thai_hoc]) if c_trang_thai_hoc else "") or "Đang học",
                tinh_trang_mu_chu=tinh_trang_mu_chu or "Không",
                mu_chu_muc=mu_chu_muc,
                is_deleted=0,
            )
        )
    return out, len(added_orgs)


@app.post("/api/import-excel")
async def import_excel(
    request: Request,
    file: UploadFile = File(...),
    nam_hoc: str = Form("2026-2027"),
    sheet_name: str = Form(""),
    to_dan_pho: str = Form(""),
    school_code: str = Form(""),
    school_name: str = Form(""),
):
    user = get_current_user(request)
    content = await file.read()
    buf = io.BytesIO(content)
    try:
        if file.filename and file.filename.lower().endswith(".csv"):
            df = pd.read_csv(buf)
        else:
            xl = pd.ExcelFile(buf)
            target_sheet = sheet_name.strip() if sheet_name.strip() in xl.sheet_names else xl.sheet_names[0]
            df = pd.read_excel(xl, sheet_name=target_sheet)
            if df.columns.astype(str).str.contains("Unnamed").mean() > 0.5 and len(df) > 2:
                buf.seek(0)
                df = pd.read_excel(buf, sheet_name=target_sheet, header=1)
    except Exception as exc:
        return JSONResponse({"ok": False, "message": f"Không đọc được file: {exc}"}, status_code=400)

    eff_sc = clean_text(school_code) or (user.get("school_code", "") if user and not is_admin(user) else "")
    db = SessionLocal()
    try:
        records, new_orgs_cnt = parse_dataframe_to_residents(
            db,
            df,
            default_nam_hoc=nam_hoc,
            default_to=to_dan_pho,
            default_school_code=eff_sc,
            default_school_name=school_name,
        )
        if not records:
            return JSONResponse({"ok": False, "message": "Không tìm thấy dòng hợp lệ trong file."}, status_code=400)
        db.add_all(records)
        db.commit()
        return {
            "ok": True,
            "imported": len(records),
            "new_organizations": new_orgs_cnt,
            "message": f"Đã nhập {len(records)} bản ghi (tự bổ sung {new_orgs_cnt} tổ mới).",
        }
    finally:
        db.close()


# --- BỘ THỐNG KÊ 5.1 ĐẾN 5.11 (CÓ 5.11A) ---
def build_tables_5_1_to_5_11(rows: List[Resident], year: int = 2026) -> Dict[str, Any]:
    active = [r for r in rows if (r.is_deleted or 0) == 0]

    def is_female(r: Resident) -> bool:
        return clean_text(r.gioi_tinh).lower() in {"nữ", "nu", "x", "female"}

    def is_dtts(r: Resident) -> bool:
        dt = clean_text(r.dan_toc).lower()
        if not dt and r.dan_toc_ton_giao:
            dt = clean_text(r.dan_toc_ton_giao.split("/")[0]).lower()
        return bool(dt) and dt != "kinh"

    def age_of(r: Resident) -> int:
        return year - int(r.nam_sinh or year)

    def to_sort_key(name: str):
        m = re.search(r"(\d+)", name)
        return (0, int(m.group(1))) if m else (1, name)

    to_names = sorted({normalize_to_name(r.to_dan_pho) for r in active}, key=to_sort_key)

    # 5.1: Tình hình số liệu chống mù chữ 15-60 tuổi theo Tổ
    t5_1 = []
    for idx, t in enumerate(to_names, 1):
        grp = [r for r in active if normalize_to_name(r.to_dan_pho) == t]
        g15_25 = [r for r in grp if 15 <= age_of(r) <= 25]
        g15_35 = [r for r in grp if 15 <= age_of(r) <= 35]
        g15_60 = [r for r in grp if 15 <= age_of(r) <= 60]
        t5_1.append({
            "stt": idx, "don_vi": t,
            "ds_all": len(grp), "nu_all": sum(1 for r in grp if is_female(r)), "dtts_all": sum(1 for r in grp if is_dtts(r)),
            "ds_15_25": len(g15_25), "m1_15_25": sum(1 for r in g15_25 if (r.mu_chu_muc or 0) == 1), "m2_15_25": sum(1 for r in g15_25 if (r.mu_chu_muc or 0) == 2),
            "ds_15_35": len(g15_35), "m1_15_35": sum(1 for r in g15_35 if (r.mu_chu_muc or 0) == 1), "m2_15_35": sum(1 for r in g15_35 if (r.mu_chu_muc or 0) == 2),
            "ds_15_60": len(g15_60), "m1_15_60": sum(1 for r in g15_60 if (r.mu_chu_muc or 0) == 1), "m2_15_60": sum(1 for r in g15_60 if (r.mu_chu_muc or 0) == 2),
        })

    # 5.2: Kết quả xóa mù chữ theo từng độ tuổi 15 - 60 (Mẫu XMC-03)
    t5_2 = []
    for age in range(15, 61):
        grp = [r for r in active if age_of(r) == age]
        tot = len(grp)
        m1 = sum(1 for r in grp if (r.mu_chu_muc or 0) == 1)
        m2 = sum(1 for r in grp if (r.mu_chu_muc or 0) == 2)
        biet_chu = sum(1 for r in grp if (r.mu_chu_muc or 0) == 0)
        t5_2.append({
            "do_tuoi": f"{age} tuổi",
            "nam_sinh": year - age,
            "tong_so": tot,
            "nu": sum(1 for r in grp if is_female(r)),
            "dtts": sum(1 for r in grp if is_dtts(r)),
            "mu_chu_m1": m1,
            "mu_chu_m2": m2,
            "biet_chu": biet_chu,
            "ty_le_biet_chu": round((biet_chu / tot) * 100, 2) if tot else 100.0,
        })

    # 5.3: Thống kê số người mù chữ theo nhóm tuổi (15-25, 26-35, 36-60, Cộng 15-60)
    nhom_defs = [
        ("15 - 25 tuổi", lambda a: 15 <= a <= 25),
        ("26 - 35 tuổi", lambda a: 26 <= a <= 35),
        ("36 - 60 tuổi", lambda a: 36 <= a <= 60),
        ("Cộng (15 - 60 tuổi)", lambda a: 15 <= a <= 60),
    ]
    t5_3 = []
    for label, pred in nhom_defs:
        grp = [r for r in active if pred(age_of(r))]
        tot = len(grp)
        m1 = sum(1 for r in grp if (r.mu_chu_muc or 0) == 1)
        m2 = sum(1 for r in grp if (r.mu_chu_muc or 0) == 2)
        t5_3.append({
            "nhom_tuoi": label,
            "tong_so": tot,
            "nu": sum(1 for r in grp if is_female(r)),
            "dtts": sum(1 for r in grp if is_dtts(r)),
            "m1_tong": m1,
            "m1_nu": sum(1 for r in grp if (r.mu_chu_muc or 0) == 1 and is_female(r)),
            "m1_dtts": sum(1 for r in grp if (r.mu_chu_muc or 0) == 1 and is_dtts(r)),
            "m2_tong": m2,
            "m2_nu": sum(1 for r in grp if (r.mu_chu_muc or 0) == 2 and is_female(r)),
            "m2_dtts": sum(1 for r in grp if (r.mu_chu_muc or 0) == 2 and is_dtts(r)),
            "ty_le_mu_chu": round(((m1 + m2) / tot) * 100, 2) if tot else 0.0,
        })

    # 5.4: Danh sách người mù chữ (Mẫu 3. PCCMC)
    t5_4 = [
        {
            "stt": i + 1,
            "ho_ten": r.ho_ten,
            "nam_sinh": r.nam_sinh,
            "gioi_tinh": r.gioi_tinh,
            "dan_toc": r.dan_toc,
            "trinh_do_vh": r.trinh_do_vh,
            "tinh_trang_mu_chu": r.tinh_trang_mu_chu,
            "to_dan_pho": normalize_to_name(r.to_dan_pho),
            "dia_chi": r.dia_chi,
            "chu_ho": r.chu_ho,
            "so_phieu": r.so_phieu,
        }
        for i, r in enumerate([x for x in active if 15 <= age_of(x) <= 60 and (x.mu_chu_muc or 0) in (1, 2)])
    ]

    # 5.5 & 5.6: Hiện trạng mù chữ Mức 1 & Mức 2 theo Tổ (Mẫu 1. PCCMC)
    def build_muc_table(level: int):
        res = []
        for idx, t in enumerate(to_names, 1):
            grp = [r for r in active if normalize_to_name(r.to_dan_pho) == t]
            for rng_key, lo, hi in [("15_25", 15, 25), ("15_35", 15, 35), ("15_60", 15, 60)]:
                pass
            g15_25 = [r for r in grp if 15 <= age_of(r) <= 25]
            g15_35 = [r for r in grp if 15 <= age_of(r) <= 35]
            g15_60 = [r for r in grp if 15 <= age_of(r) <= 60]
            res.append({
                "stt": idx, "don_vi": t,
                "ds_15_25": len(g15_25), "mc_15_25": sum(1 for r in g15_25 if (r.mu_chu_muc or 0) == level),
                "ds_15_35": len(g15_35), "mc_15_35": sum(1 for r in g15_35 if (r.mu_chu_muc or 0) == level),
                "ds_15_60": len(g15_60), "mc_15_60": sum(1 for r in g15_60 if (r.mu_chu_muc or 0) == level),
                "nu_mc_15_60": sum(1 for r in g15_60 if (r.mu_chu_muc or 0) == level and is_female(r)),
                "dtts_mc_15_60": sum(1 for r in g15_60 if (r.mu_chu_muc or 0) == level and is_dtts(r)),
            })
        return res

    t5_5 = build_muc_table(1)
    t5_6 = build_muc_table(2)

    # 5.7 & 5.8: Kết quả học XMC & công nhận Mức 1 / Mức 2 theo Tổ (Mẫu 2. PCCMC)
    def build_kq_table(mode: str):
        res = []
        for idx, t in enumerate(to_names, 1):
            grp = [r for r in active if normalize_to_name(r.to_dan_pho) == t and 15 <= age_of(r) <= 60]
            if mode == "M1":
                cnt = sum(1 for r in grp if "học xmc" in clean_text(r.tinh_trang_mu_chu).lower())
            else:
                cnt = sum(1 for r in grp if "cn bc" in clean_text(r.tinh_trang_mu_chu).lower() or "công nhận" in clean_text(r.tinh_trang_mu_chu).lower())
            res.append({
                "stt": idx, "don_vi": t,
                "ds_15_60": len(grp),
                "so_luong": cnt,
                "nu": sum(1 for r in grp if is_female(r) and (("học xmc" in clean_text(r.tinh_trang_mu_chu).lower()) if mode == "M1" else ("cn bc" in clean_text(r.tinh_trang_mu_chu).lower() or "công nhận" in clean_text(r.tinh_trang_mu_chu).lower()))),
            })
        return res

    t5_7 = build_kq_table("M1")
    t5_8 = build_kq_table("M2")

    # 5.11 & 5.11A (Mẫu XMC-5): Thống kê đạt chuẩn xóa mù chữ theo Tổ
    t5_11 = []
    for idx, t in enumerate(to_names, 1):
        grp = [r for r in active if normalize_to_name(r.to_dan_pho) == t]
        g15_25 = [r for r in grp if 15 <= age_of(r) <= 25]
        g15_35 = [r for r in grp if 15 <= age_of(r) <= 35]
        g15_60 = [r for r in grp if 15 <= age_of(r) <= 60]
        bc_m1_60 = sum(1 for r in g15_60 if (r.mu_chu_muc or 0) != 1)
        bc_m2_60 = sum(1 for r in g15_60 if (r.mu_chu_muc or 0) == 0)
        pct_m2_60 = round((bc_m2_60 / len(g15_60)) * 100, 2) if g15_60 else 100.0
        t5_11.append({
            "stt": idx, "don_vi": t,
            "ds_15_25": len(g15_25), "bc_m1_15_25": sum(1 for r in g15_25 if (r.mu_chu_muc or 0) != 1), "bc_m2_15_25": sum(1 for r in g15_25 if (r.mu_chu_muc or 0) == 0),
            "ds_15_35": len(g15_35), "bc_m1_15_35": sum(1 for r in g15_35 if (r.mu_chu_muc or 0) != 1), "bc_m2_15_35": sum(1 for r in g15_35 if (r.mu_chu_muc or 0) == 0),
            "ds_15_60": len(g15_60), "bc_m1_15_60": bc_m1_60, "bc_m2_15_60": bc_m2_60,
            "ty_le_m2_15_60": pct_m2_60,
            "dat_chuan_muc": 2 if pct_m2_60 >= 90 else (1 if len(g15_60) == 0 or round((bc_m1_60 / len(g15_60)) * 100, 2) >= 90 else 0),
        })

    return {
        "5.1": {"title": "Biểu 5.1 — Tổng hợp tình hình số liệu công tác chống mù chữ (15–60 tuổi)", "rows": t5_1},
        "5.2": {"title": "Biểu 5.2 (XMC-03) — Tổng hợp kết quả xóa mù chữ theo từng độ tuổi (15–60)", "rows": t5_2},
        "5.3": {"title": "Biểu 5.3 — Thống kê số người mù chữ theo nhóm tuổi", "rows": t5_3},
        "5.4": {"title": "Biểu 5.4 (Mẫu 3. PCCMC) — Danh sách người mù chữ", "rows": t5_4},
        "5.5": {"title": "Biểu 5.5 (Mẫu 1. PCCMC) — Thống kê hiện trạng mù chữ Mức 1 (< lớp 3)", "rows": t5_5},
        "5.6": {"title": "Biểu 5.6 (Mẫu 1. PCCMC) — Thống kê hiện trạng mù chữ Mức 2 (< lớp 5)", "rows": t5_6},
        "5.7": {"title": "Biểu 5.7 (Mẫu 2. PCCMC) — Kết quả học xóa mù chữ Mức 1", "rows": t5_7},
        "5.8": {"title": "Biểu 5.8 (Mẫu 2. PCCMC) — Kết quả công nhận xóa mù chữ Mức 2", "rows": t5_8},
        "5.11": {"title": "Biểu 5.11 / 5.11A (Mẫu XMC-5) — Thống kê đạt chuẩn xóa mù chữ", "rows": t5_11},
    }


@app.get("/api/stats/tables-5")
def api_tables_5(
    year: int = 2026,
    nam_hoc: str = "2026-2027",
    to_dan_pho: str = "",
    school_code: str = "",
):
    db = SessionLocal()
    try:
        rows = db.query(Resident).filter(Resident.nam_hoc == nam_hoc).all()
        if clean_text(to_dan_pho) and clean_text(to_dan_pho).upper() != "ALL":
            t_norm = normalize_to_name(to_dan_pho).lower()
            rows = [r for r in rows if normalize_to_name(r.to_dan_pho).lower() == t_norm]
        if clean_text(school_code) and clean_text(school_code).upper() != "ALL":
            sc_norm = clean_text(school_code).upper()
            rows = [r for r in rows if (r.school_code or "").upper() == sc_norm]
        return {"ok": True, "year": year, "nam_hoc": nam_hoc, "tables": build_tables_5_1_to_5_11(rows, year=year)}
    finally:
        db.close()


@app.get("/api/export/tables-5.xlsx")
def export_tables_5_excel(
    year: int = 2026,
    nam_hoc: str = "2026-2027",
    to_dan_pho: str = "",
    school_code: str = "",
):
    db = SessionLocal()
    try:
        rows = db.query(Resident).filter(Resident.nam_hoc == nam_hoc).all()
        if clean_text(to_dan_pho) and clean_text(to_dan_pho).upper() != "ALL":
            t_norm = normalize_to_name(to_dan_pho).lower()
            rows = [r for r in rows if normalize_to_name(r.to_dan_pho).lower() == t_norm]
        if clean_text(school_code) and clean_text(school_code).upper() != "ALL":
            sc_norm = clean_text(school_code).upper()
            rows = [r for r in rows if (r.school_code or "").upper() == sc_norm]
    finally:
        db.close()

    tables = build_tables_5_1_to_5_11(rows, year=year)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    hdr_font = Font(name="Times New Roman", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="BFBFBF")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    for code_key, obj in tables.items():
        ws = wb.create_sheet(title=f"Bieu_{code_key}"[:31])
        ws["A1"] = obj["title"]
        ws["A1"].font = Font(name="Times New Roman", size=12, bold=True)
        ws["A2"] = f"Phường 2 Bảo Lộc, Lâm Đồng | Năm học: {nam_hoc} | Năm tính tuổi: {year}"
        ws.append([])
        t_rows = obj["rows"]
        if not t_rows:
            ws.append(["Không có dữ liệu"])
            continue
        headers = list(t_rows[0].keys())
        ws.append(headers)
        for c_i in range(1, len(headers) + 1):
            cell = ws.cell(row=4, column=c_i)
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.border = bdr
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r_idx, item in enumerate(t_rows, start=5):
            for c_i, k in enumerate(headers, start=1):
                c = ws.cell(row=r_idx, column=c_i, value=item[k])
                c.font = Font(name="Times New Roman", size=10)
                c.border = bdr
        for col in ws.columns:
            letter = openpyxl.utils.get_column_letter(col[0].column)
            max_w = max([len(str(c.value or "")) for c in col] + [10])
            ws.column_dimensions[letter].width = min(max_w + 3, 42)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="Bieu_5_1_den_5_11_{nam_hoc}_{year}.xlsx"'},
    )

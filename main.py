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


class OrganizationUnit(Base):
    __tablename__ = "organizations"
    id = Column(Integer, primary_key=True, index=True)
    name = Column(String(150), unique=True, nullable=False, index=True)
    code = Column(String(50), default="")
    description = Column(String(255), default="")
    created_at = Column(DateTime, default=datetime.utcnow)


class UserAccount(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    unit_name = Column(String(200), nullable=False)
    email = Column(String(200), unique=True, nullable=False, index=True)
    password_hash = Column(String(128), nullable=False)
    role = Column(String(50), nullable=False, default="TO_TRUONG")
    scope = Column(String(150), default="")
    assigned_to = Column(String(150), default="")
    created_at = Column(DateTime, default=datetime.utcnow)


class Resident(Base):
    __tablename__ = "residents"
    id = Column(Integer, primary_key=True, index=True)
    nam_hoc = Column(String(20), default="2026-2027", index=True)
    ma_nhan_khau = Column(String(50), default="")
    so_phieu = Column(String(50), default="", index=True)
    to_dan_pho = Column(String(100), default="", index=True)
    dia_chi = Column(String(255), default="")
    chu_ho = Column(String(150), default="", index=True)
    dien_thoai = Column(String(50), default="")
    dien_cu_tru = Column(String(50), default="Thường trú")
    ho_ten = Column(String(150), nullable=False, index=True)
    quan_he = Column(String(80), default="")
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


def resident_to_dict(r: Resident, idx: int = 0) -> Dict[str, Any]:
    return {
        "stt": idx,
        "id": r.id,
        "nam_hoc": r.nam_hoc,
        "ma_nhan_khau": r.ma_nhan_khau,
        "so_phieu": r.so_phieu,
        "to_dan_pho": normalize_to_name(r.to_dan_pho),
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
        "ten_truong": r.ten_truong,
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
        if db.query(OrganizationUnit).count() == 0:
            for i in range(1, 23):
                db.add(
                    OrganizationUnit(
                        name=f"Tổ {i}",
                        code=f"T{i:02d}",
                        description=f"Tổ dân phố {i} - Phường 2 Bảo Lộc, Lâm Đồng",
                    )
                )
        if db.query(UserAccount).count() == 0:
            db.add_all(
                [
                    UserAccount(
                        unit_name="Ban Chỉ đạo PCGD-XMC Phường 2 Bảo Lộc",
                        email="admin@phuong2baoloc.edu.vn",
                        password_hash=hash_password("123456"),
                        role="ADMIN",
                        scope="ALL",
                        assigned_to="",
                    ),
                    UserAccount(
                        unit_name="Tổ trưởng / Cán bộ địa bàn",
                        email="to1@phuong2baoloc.edu.vn",
                        password_hash=hash_password("123456"),
                        role="TO_TRUONG",
                        scope="TO",
                        assigned_to="Tổ 1",
                    ),
                ]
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
    return bool(user) and str(user.get("role", "")).upper() in {"ADMIN", "BAN_CHI_DAO"}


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
        }
        return {"ok": True, "user": request.session["user"]}
    finally:
        db.close()


@app.post("/api/logout")
def logout(request: Request):
    request.session.clear()
    return {"ok": True}


@app.get("/api/organizations")
def list_organizations():
    db = SessionLocal()
    try:
        orgs = db.query(OrganizationUnit).order_by(OrganizationUnit.id.asc()).all()
        items = [{"id": o.id, "name": normalize_to_name(o.name), "code": o.code, "description": o.description} for o in orgs]
        return {"ok": True, "items": items}
    finally:
        db.close()


@app.post("/api/organizations")
def create_organization(
    request: Request,
    name: str = Form(...),
    code: str = Form(""),
    description: str = Form(""),
):
    user = get_current_user(request)
    if not is_admin(user):
        return JSONResponse({"ok": False, "message": "Chỉ tài khoản Ban Chỉ đạo mới được thêm đơn vị/tổ."}, status_code=403)
    norm_name = normalize_to_name(name)
    if not norm_name:
        return JSONResponse({"ok": False, "message": "Tên đơn vị không được để trống."}, status_code=400)
    db = SessionLocal()
    try:
        exists = db.query(OrganizationUnit).filter(OrganizationUnit.name == norm_name).first()
        if exists:
            return JSONResponse({"ok": False, "message": f"Đơn vị '{norm_name}' đã tồn tại."}, status_code=400)
        org = OrganizationUnit(name=norm_name, code=clean_text(code), description=clean_text(description))
        db.add(org)
        db.commit()
        db.refresh(org)
        return {"ok": True, "item": {"id": org.id, "name": org.name, "code": org.code, "description": org.description}}
    finally:
        db.close()


@app.get("/api/residents")
def list_residents(
    request: Request,
    nam_hoc: str = "2026-2027",
    to_dan_pho: str = "",
    q: str = "",
    include_deleted: bool = False,
):
    user = get_current_user(request)
    db = SessionLocal()
    try:
        query = db.query(Resident).filter(Resident.nam_hoc == nam_hoc)
        if not include_deleted:
            query = query.filter((Resident.is_deleted == 0) | (Resident.is_deleted.is_(None)))
        if user and not is_admin(user) and user.get("assigned_to"):
            query = query.filter(Resident.to_dan_pho == user["assigned_to"])
        elif clean_text(to_dan_pho) and clean_text(to_dan_pho).upper() != "ALL":
            query = query.filter(Resident.to_dan_pho == normalize_to_name(to_dan_pho))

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
                or kw in (r.tinh_trang_mu_chu or "").lower()
            ]
        items = [resident_to_dict(r, idx=i + 1) for i, r in enumerate(rows)]
        return {"ok": True, "total": len(items), "items": items}
    finally:
        db.close()


@app.post("/api/residents")
def add_resident(request: Request, payload: Optional[Dict[str, Any]] = Body(default=None)):
    _ = get_current_user(request)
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

    db = SessionLocal()
    try:
        r = Resident(
            nam_hoc=clean_text(data.get("nam_hoc")) or "2026-2027",
            ma_nhan_khau=clean_text(data.get("ma_nhan_khau")),
            so_phieu=clean_text(data.get("so_phieu")),
            to_dan_pho=normalize_to_name(data.get("to_dan_pho")),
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
            ten_truong=clean_text(data.get("ten_truong")),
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


@app.put("/api/residents/{resident_id}")
def update_resident(resident_id: int, payload: Dict[str, Any] = Body(...)):
    db = SessionLocal()
    try:
        r = db.query(Resident).filter(Resident.id == resident_id).first()
        if not r:
            return JSONResponse({"ok": False, "message": "Không tìm thấy bản ghi."}, status_code=404)

        editable_fields = [
            "nam_hoc", "ma_nhan_khau", "so_phieu", "to_dan_pho", "dia_chi", "chu_ho",
            "dien_thoai", "dien_cu_tru", "ho_ten", "ngay_sinh", "gioi_tinh", "dan_toc",
            "ton_giao", "trinh_do_vh", "ten_lop", "ten_truong", "trinh_do_tn",
            "nam_tot_nghiep", "trang_thai_hoc", "tinh_trang_mu_chu", "ghi_chu",
        ]
        for f in editable_fields:
            if f in payload:
                val = clean_text(payload[f])
                if f == "to_dan_pho":
                    val = normalize_to_name(val)
                setattr(r, f, val)

        if "nam_sinh" in payload:
            r.nam_sinh = extract_birth_year(payload["nam_sinh"], default=r.nam_sinh or 2000)

        r.dan_toc_ton_giao = f"{r.dan_toc or 'Kinh'} / {r.ton_giao or 'Không'}"
        muc_explicit = parse_int_safe(payload.get("mu_chu_muc"), 0) if "mu_chu_muc" in payload else 0
        r.mu_chu_muc = infer_illiteracy_level(r.tinh_trang_mu_chu, r.trinh_do_vh, muc_explicit)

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
        now_str = datetime.utcnow().isoformat()
        cnt = (
            db.query(Resident)
            .filter(Resident.id.in_(ids))
            .update({Resident.is_deleted: 1, Resident.deleted_at: now_str}, synchronize_session=False)
        )
        db.commit()
        return {"ok": True, "deleted": cnt}
    finally:
        db.close()


@app.post("/api/residents/restore")
def restore_residents(payload: Dict[str, Any] = Body(...)):
    ids = [int(x) for x in (payload.get("ids") or []) if str(x).isdigit()]
    if not ids:
        return JSONResponse({"ok": False, "message": "Chưa chọn bản ghi khôi phục."}, status_code=400)
    db = SessionLocal()
    try:
        cnt = (
            db.query(Resident)
            .filter(Resident.id.in_(ids))
            .update({Resident.is_deleted: 0, Resident.deleted_at: ""}, synchronize_session=False)
        )
        db.commit()
        return {"ok": True, "restored": cnt}
    finally:
        db.close()


@app.post("/api/residents/permanent-delete")
def permanent_delete_residents(payload: Dict[str, Any] = Body(...)):
    ids = [int(x) for x in (payload.get("ids") or []) if str(x).isdigit()]
    if not ids:
        return JSONResponse({"ok": False, "message": "Chưa chọn bản ghi xóa vĩnh viễn."}, status_code=400)
    db = SessionLocal()
    try:
        cnt = db.query(Resident).filter(Resident.id.in_(ids)).delete(synchronize_session=False)
        db.commit()
        return {"ok": True, "removed": cnt}
    finally:
        db.close()


def parse_dataframe_to_residents(df: pd.DataFrame, default_nam_hoc: str, default_to: str = "") -> List[Resident]:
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
    c_dia_chi = pick(["địa chỉ", "dia chi", "nơi cư trú"])
    c_chu_ho = pick(["chủ hộ", "chu ho", "họ tên chủ hộ"])
    c_so_phieu = pick(["số phiếu", "so phieu"])
    c_dien_thoai = pick(["điện thoại", "dien thoai"])
    c_dien_cu_tru = pick(["diện cư trú", "dien cu tru"])
    c_trinh_do_vh = pick(["trình độ văn hóa", "trinh do van hoa"])
    c_ten_lop = pick(["tên lớp", "lớp"])
    c_ten_truong = pick(["tên trường", "trường"])
    c_trinh_do_tn = pick(["bậc tốt nghiệp", "trình độ tn", "tốt nghiệp"])
    c_nam_tn = pick(["năm tốt nghiệp", "nam tot nghiep"])
    c_trang_thai_hoc = pick(["trạng thái học", "trang thai hoc"])
    c_mu_chu = pick(["tình trạng mù chữ", "mù chữ", "mu chu"])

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
            raw_dt_tg = clean_text(row[c_dt_tg])
            parts = [p.strip() for p in re.split(r"[/|]", raw_dt_tg) if p.strip()]
            dan_toc = parts[0] if len(parts) >= 1 else "Kinh"
            ton_giao = parts[1] if len(parts) >= 2 else "Không"
        dan_toc = dan_toc or "Kinh"
        ton_giao = ton_giao or "Không"

        to_val = clean_text(row[c_to]) if c_to else default_to
        tinh_trang_mu_chu = clean_text(row[c_mu_chu]) if c_mu_chu else "Không"
        trinh_do_vh = clean_text(row[c_trinh_do_vh]) if c_trinh_do_vh else ""
        mu_chu_muc = infer_illiteracy_level(tinh_trang_mu_chu, trinh_do_vh, 0)

        out.append(
            Resident(
                nam_hoc=default_nam_hoc,
                so_phieu=clean_text(row[c_so_phieu]) if c_so_phieu else "",
                to_dan_pho=normalize_to_name(to_val),
                dia_chi=clean_text(row[c_dia_chi]) if c_dia_chi else "",
                chu_ho=clean_text(row[c_chu_ho]) if c_chu_ho else "",
                dien_thoai=clean_text(row[c_dien_thoai]) if c_dien_thoai else "",
                dien_cu_tru=(clean_text(row[c_dien_cu_tru]) if c_dien_cu_tru else "") or "Thường trú",
                ho_ten=ho_ten,
                ngay_sinh=ngay_sinh,
                nam_sinh=nam_sinh,
                gioi_tinh=gioi_tinh,
                dan_toc=dan_toc,
                ton_giao=ton_giao,
                dan_toc_ton_giao=f"{dan_toc} / {ton_giao}",
                trinh_do_vh=trinh_do_vh,
                ten_lop=clean_text(row[c_ten_lop]) if c_ten_lop else "",
                ten_truong=clean_text(row[c_ten_truong]) if c_ten_truong else "",
                trinh_do_tn=(clean_text(row[c_trinh_do_tn]) if c_trinh_do_tn else "") or "Chưa",
                nam_tot_nghiep=clean_text(row[c_nam_tn]) if c_nam_tn else "",
                trang_thai_hoc=(clean_text(row[c_trang_thai_hoc]) if c_trang_thai_hoc else "") or "Đang học",
                tinh_trang_mu_chu=tinh_trang_mu_chu or "Không",
                mu_chu_muc=mu_chu_muc,
                is_deleted=0,
            )
        )
    return out


@app.post("/api/import-excel")
async def import_excel(
    file: UploadFile = File(...),
    nam_hoc: str = Form("2026-2027"),
    sheet_name: str = Form(""),
    to_dan_pho: str = Form(""),
):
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

    records = parse_dataframe_to_residents(df, default_nam_hoc=nam_hoc, default_to=to_dan_pho)
    if not records:
        return JSONResponse({"ok": False, "message": "Không tìm thấy dòng dữ liệu hợp lệ trong file."}, status_code=400)

    db = SessionLocal()
    try:
        db.add_all(records)
        db.commit()
        return {"ok": True, "imported": len(records)}
    finally:
        db.close()


def compute_xmc_and_nd20_stats(rows: List[Resident], year: int = 2026, nam_hoc: str = "2026-2027") -> Dict[str, Any]:
    active_rows = [r for r in rows if (r.is_deleted or 0) == 0]

    def is_female(r: Resident) -> bool:
        return clean_text(r.gioi_tinh).lower() in {"nữ", "nu", "x", "female"}

    def is_dtts(r: Resident) -> bool:
        dt = clean_text(r.dan_toc).lower()
        if not dt and r.dan_toc_ton_giao:
            dt = clean_text(r.dan_toc_ton_giao.split("/")[0]).lower()
        return bool(dt) and dt != "kinh"

    def age_of(r: Resident) -> int:
        return year - int(r.nam_sinh or year)

    def xmc_group_summary(grp: List[Resident]) -> Dict[str, Any]:
        tot = len(grp)
        female = sum(1 for x in grp if is_female(x))
        dtts = sum(1 for x in grp if is_dtts(x))
        female_dtts = sum(1 for x in grp if is_female(x) and is_dtts(x))

        m1_rows = [x for x in grp if (x.mu_chu_muc or 0) == 1]
        m2_rows = [x for x in grp if (x.mu_chu_muc or 0) == 2]
        m1_tot = len(m1_rows)
        m2_tot = len(m2_rows)

        # Biết chữ mức 1: không mù chữ mức 1 (tức có thể biết chữ hoặc chỉ mù chữ mức 2)
        lit_m1 = sum(1 for x in grp if (x.mu_chu_muc or 0) != 1)
        # Biết chữ mức 2: không mù chữ mức 1 và mức 2
        lit_m2 = sum(1 for x in grp if (x.mu_chu_muc or 0) == 0)

        pct_m1 = round((lit_m1 / tot) * 100, 2) if tot else 100.0
        pct_m2 = round((lit_m2 / tot) * 100, 2) if tot else 100.0
        illit_rate = round(((m1_tot + m2_tot) / tot) * 100, 2) if tot else 0.0

        return {
            "total": tot,
            "female": female,
            "dtts": dtts,
            "female_dtts": female_dtts,
            "m1_total": m1_tot,
            "m1_female": sum(1 for x in m1_rows if is_female(x)),
            "m1_dtts": sum(1 for x in m1_rows if is_dtts(x)),
            "m2_total": m2_tot,
            "m2_female": sum(1 for x in m2_rows if is_female(x)),
            "m2_dtts": sum(1 for x in m2_rows if is_dtts(x)),
            "lit_m1": lit_m1,
            "pct_lit_m1": pct_m1,
            "lit_m2": lit_m2,
            "pct_lit_m2": pct_m2,
            "illiteracy_rate": illit_rate,
        }

    g15_25 = [r for r in active_rows if 15 <= age_of(r) <= 25]
    g26_35 = [r for r in active_rows if 26 <= age_of(r) <= 35]
    g15_35 = [r for r in active_rows if 15 <= age_of(r) <= 35]
    g36_60 = [r for r in active_rows if 36 <= age_of(r) <= 60]
    g15_60 = [r for r in active_rows if 15 <= age_of(r) <= 60]

    s15_25 = xmc_group_summary(g15_25)
    s26_35 = xmc_group_summary(g26_35)
    s15_35 = xmc_group_summary(g15_35)
    s36_60 = xmc_group_summary(g36_60)
    s15_60 = xmc_group_summary(g15_60)

    # Nhóm theo Tổ dân phố
    to_buckets: Dict[str, List[Resident]] = {}
    for r in active_rows:
        t_name = normalize_to_name(r.to_dan_pho)
        to_buckets.setdefault(t_name, []).append(r)

    def to_sort_key(name: str):
        m = re.search(r"(\d+)", name)
        return (0, int(m.group(1))) if m else (1, name)

    by_to = []
    for t_name in sorted(to_buckets.keys(), key=to_sort_key):
        grp = to_buckets[t_name]
        hh = len({clean_text(x.so_phieu) or f"{clean_text(x.chu_ho)}|{clean_text(x.dia_chi)}" for x in grp if clean_text(x.so_phieu) or clean_text(x.chu_ho) or clean_text(x.dia_chi)})
        t_15_25 = xmc_group_summary([x for x in grp if 15 <= age_of(x) <= 25])
        t_15_35 = xmc_group_summary([x for x in grp if 15 <= age_of(x) <= 35])
        t_15_60 = xmc_group_summary([x for x in grp if 15 <= age_of(x) <= 60])
        hoc_xmc = sum(1 for x in grp if 15 <= age_of(x) <= 60 and "học xmc" in clean_text(x.tinh_trang_mu_chu).lower())
        cn_m2 = sum(1 for x in grp if 15 <= age_of(x) <= 60 and ("cn bc" in clean_text(x.tinh_trang_mu_chu).lower() or "công nhận" in clean_text(x.tinh_trang_mu_chu).lower()))
        by_to.append(
            {
                "to_dan_pho": t_name,
                "households": hh,
                "people_all": len(grp),
                "ds_15_25": t_15_25["total"],
                "ds_15_35": t_15_35["total"],
                "ds_15_60": t_15_60["total"],
                "nu_15_60": t_15_60["female"],
                "dtts_15_60": t_15_60["dtts"],
                "m1_15_60": t_15_60["m1_total"],
                "m1_nu": t_15_60["m1_female"],
                "m1_dtts": t_15_60["m1_dtts"],
                "m2_15_60": t_15_60["m2_total"],
                "m2_nu": t_15_60["m2_female"],
                "m2_dtts": t_15_60["m2_dtts"],
                "pct_lit_m1_15_60": t_15_60["pct_lit_m1"],
                "pct_lit_m2_15_60": t_15_60["pct_lit_m2"],
                "hoc_xmc": hoc_xmc,
                "cn_m2": cn_m2,
            }
        )

    # Chỉ tiêu tiêu biểu NĐ 20/2014/NĐ-CP & XMC
    c5_tot = sum(1 for r in active_rows if age_of(r) == 5)
    c5_att = sum(1 for r in active_rows if age_of(r) == 5 and clean_text(r.trang_thai_hoc) == "Đang học")

    c6_14_tot = sum(1 for r in active_rows if 6 <= age_of(r) <= 14)
    c6_14_att = sum(1 for r in active_rows if 6 <= age_of(r) <= 14 and clean_text(r.trang_thai_hoc) == "Đang học")

    c15_18_tot = sum(1 for r in active_rows if 15 <= age_of(r) <= 18)
    c15_18_tn_thcs = sum(
        1
        for r in active_rows
        if 15 <= age_of(r) <= 18 and clean_text(r.trinh_do_tn) in {"THCS", "THPT", "Nghề"}
    )

    def pct(a: int, b: int) -> float:
        return round((a / b) * 100, 2) if b else 100.0

    total_households = len(
        {
            clean_text(r.so_phieu) or f"{clean_text(r.chu_ho)}|{clean_text(r.dia_chi)}"
            for r in active_rows
            if clean_text(r.so_phieu) or clean_text(r.chu_ho) or clean_text(r.dia_chi)
        }
    )

    return {
        "nam_hoc": nam_hoc,
        "year": year,
        "ward_totals": {
            "households": total_households,
            "people": len(active_rows),
            "female": sum(1 for r in active_rows if is_female(r)),
            "dtts": sum(1 for r in active_rows if is_dtts(r)),
            "female_dtts": sum(1 for r in active_rows if is_female(r) and is_dtts(r)),
        },
        "xmc": {
            "g15_25": s15_25,
            "g26_35": s26_35,
            "g15_35": s15_35,
            "g36_60": s36_60,
            "g15_60": s15_60,
        },
        "by_to": by_to,
        "items": [
            {"code": "Đ12", "name": "Trẻ 5 tuổi ra lớp mẫu giáo (PCGDMN)", "total": c5_tot, "reached": c5_att, "rate": pct(c5_att, c5_tot), "target": ">= 95%"},
            {"code": "Đ15", "name": "Trẻ 6–14 tuổi đang đi học (PCGDTH)", "total": c6_14_tot, "reached": c6_14_att, "rate": pct(c6_14_att, c6_14_tot), "target": ">= 98%"},
            {"code": "Đ18", "name": "Thanh thiếu niên 15–18 tuổi tốt nghiệp THCS", "total": c15_18_tot, "reached": c15_18_tn_thcs, "rate": pct(c15_18_tn_thcs, c15_18_tot), "target": ">= 90%"},
            {"code": "XMC-M1", "name": "Độ tuổi 15–60 đạt chuẩn biết chữ Mức 1", "total": s15_60["total"], "reached": s15_60["lit_m1"], "rate": s15_60["pct_lit_m1"], "target": ">= 90%"},
            {"code": "XMC-M2", "name": "Độ tuổi 15–60 đạt chuẩn biết chữ Mức 2", "total": s15_60["total"], "reached": s15_60["lit_m2"], "rate": s15_60["pct_lit_m2"], "target": ">= 90%"},
        ],
    }


@app.get("/api/stats/nd20")
def get_stats_nd20(year: int = 2026, nam_hoc: str = "2026-2027", to_dan_pho: str = ""):
    db = SessionLocal()
    try:
        all_rows = db.query(Resident).filter(Resident.nam_hoc == nam_hoc).all()
        full_stats = compute_xmc_and_nd20_stats(all_rows, year=year, nam_hoc=nam_hoc)
        t_filter = normalize_to_name(to_dan_pho) if clean_text(to_dan_pho) and clean_text(to_dan_pho).upper() != "ALL" else "ALL"
        if t_filter != "ALL":
            filtered_rows = [r for r in all_rows if normalize_to_name(r.to_dan_pho).lower() == t_filter.lower()]
            sub_stats = compute_xmc_and_nd20_stats(filtered_rows, year=year, nam_hoc=nam_hoc)
            sub_stats["selected_to"] = t_filter
            sub_stats["selected_households"] = sub_stats["ward_totals"]["households"]
            sub_stats["selected_people"] = sub_stats["ward_totals"]["people"]
            sub_stats["ward_totals"] = full_stats["ward_totals"]
            sub_stats["by_to"] = full_stats["by_to"]
            return sub_stats

        full_stats["selected_to"] = "ALL"
        full_stats["selected_households"] = full_stats["ward_totals"]["households"]
        full_stats["selected_people"] = full_stats["ward_totals"]["people"]
        return full_stats
    finally:
        db.close()


@app.get("/api/export/nd20.xlsx")
def export_nd20_excel(year: int = 2026, nam_hoc: str = "2026-2027", to_dan_pho: str = ""):
    db = SessionLocal()
    try:
        rows = db.query(Resident).filter(Resident.nam_hoc == nam_hoc).all()
        if clean_text(to_dan_pho) and clean_text(to_dan_pho).upper() != "ALL":
            t_norm = normalize_to_name(to_dan_pho).lower()
            rows = [r for r in rows if normalize_to_name(r.to_dan_pho).lower() == t_norm]
    finally:
        db.close()

    stats = compute_xmc_and_nd20_stats(rows, year=year, nam_hoc=nam_hoc)
    wb = openpyxl.Workbook()

    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    hdr_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="BFBFBF")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Sheet 1: Chỉ tiêu NĐ 20 & XMC
    ws1 = wb.active
    ws1.title = "BaoCao_ND20_XMC"
    ws1["A1"] = "BẢNG TỔNG HỢP CHỈ TIÊU PCGD - XMC (PHƯỜNG 2 BẢO LỘC, LÂM ĐỒNG)"
    ws1["A1"].font = Font(name="Times New Roman", size=13, bold=True)
    ws1["A2"] = f"Năm học: {nam_hoc} | Năm tính tuổi: {year} | Tổng nhân khẩu hiệu lực: {stats['ward_totals']['people']}"
    ws1["A2"].font = Font(name="Times New Roman", size=10, italic=True)

    cols1 = ["Mã chỉ tiêu", "Nội dung chỉ tiêu", "Tổng số", "Số đạt", "Tỷ lệ (%)", "Mức chuẩn"]
    ws1.append([])
    ws1.append(cols1)
    for c_i in range(1, len(cols1) + 1):
        cell = ws1.cell(row=4, column=c_i)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.border = bdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx, it in enumerate(stats["items"], start=5):
        vals = [it["code"], it["name"], it["total"], it["reached"], it["rate"], it["target"]]
        for c_i, v in enumerate(vals, start=1):
            c = ws1.cell(row=r_idx, column=c_i, value=v)
            c.font = Font(name="Times New Roman", size=11, bold=(c_i in (1, 5)))
            c.border = bdr
            if c_i in (3, 4, 5):
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")

    # Sheet 2: Tổng hợp XMC 15-60 theo từng Tổ
    ws2 = wb.create_sheet(title="XMC_15_60_TheoTo")
    ws2["A1"] = "THỐNG KÊ DÂN SỐ & TÌNH TRẠNG MÙ CHỮ ĐỘ TUỔI 15–60 THEO TỔ"
    ws2["A2"] = f"Phường 2 Bảo Lộc, Lâm Đồng | Năm học: {nam_hoc} | Năm tính tuổi: {year}"
    headers2 = [
        "STT", "Đơn vị (Tổ)", "Số hộ", "DS 15–25", "DS 15–35", "DS 15–60",
        "Nữ 15–60", "DTTS 15–60", "Mù chữ M1 (< lớp 3)", "Mù chữ M2 (< lớp 5)",
        "Tỷ lệ biết chữ M1 (%)", "Tỷ lệ biết chữ M2 (%)", "Học XMC", "Công nhận M2"
    ]
    ws2.append([])
    ws2.append(headers2)
    for c_i in range(1, len(headers2) + 1):
        cell = ws2.cell(row=4, column=c_i)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.border = bdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, t in enumerate(stats["by_to"], start=1):
        row_vals = [
            idx, t["to_dan_pho"], t["households"], t["ds_15_25"], t["ds_15_35"], t["ds_15_60"],
            t["nu_15_60"], t["dtts_15_60"], t["m1_15_60"], t["m2_15_60"],
            t["pct_lit_m1_15_60"], t["pct_lit_m2_15_60"], t["hoc_xmc"], t["cn_m2"],
        ]
        ws2.append(row_vals)
        for c_i in range(1, len(row_vals) + 1):
            c = ws2.cell(row=4 + idx, column=c_i)
            c.font = Font(name="Times New Roman", size=10)
            c.border = bdr
            if c_i >= 3:
                c.alignment = Alignment(horizontal="right", vertical="center")

    for sh in [ws1, ws2]:
        for col in sh.columns:
            letter = openpyxl.utils.get_column_letter(col[0].column)
            max_w = max([len(str(c.value or "")) for c in col] + [12])
            sh.column_dimensions[letter].width = min(max_w + 4, 46)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"BaoCao_PCGD_XMC_{nam_hoc}_{year}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

import hashlib
import io
import os
import random
import re
import smtplib
from datetime import datetime
from email.message import EmailMessage
from typing import Any, Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from fastapi import Body, FastAPI, File, Form, HTTPException, Query, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from pydantic import EmailStr
from sqlalchemy import Column, DateTime, Integer, String, create_engine
from sqlalchemy.orm import declarative_base, sessionmaker
from starlette.middleware.sessions import SessionMiddleware

DATABASE_URL = os.getenv("DATABASE_URL", "sqlite:///./pcgd_phuong.db")
if DATABASE_URL.startswith("postgres://"):
    DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql://", 1)

SECRET_KEY = os.getenv("SECRET_KEY", "pcgd-phuong-secret-change-in-prod-2026")

connect_args = {"check_same_thread": False} if DATABASE_URL.startswith("sqlite") else {}
engine = create_engine(DATABASE_URL, pool_pre_ping=True, connect_args=connect_args)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()


class UserAccount(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    unit_name = Column(String(200), nullable=False)
    email = Column(String(200), unique=True, nullable=False, index=True)
    password_hash = Column(String(128), nullable=False)
    role = Column(String(50), nullable=False, default="TRUONG_THCS")
    scope = Column(String(150), default="")
    otp_code = Column(String(10), nullable=True)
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
    dan_toc_ton_giao = Column(String(100), default="Kinh / Không")
    cccd = Column(String(30), default="", index=True)
    nguoi_do_dau = Column(String(150), default="")
    ten_lop = Column(String(80), default="")
    ten_truong = Column(String(200), default="")
    trinh_do_tn = Column(String(50), default="Chưa")
    trang_thai_hoc = Column(String(50), default="Đang học")
    tinh_trang_mu_chu = Column(String(50), default="Không")
    khuyet_tat = Column(String(150), default="")
    bien_dong = Column(String(80), default="")
    signed_by_email = Column(String(200), default="")
    signature_hash = Column(String(128), default="")
    signed_at = Column(String(50), default="")
    ghi_chu = Column(String(300), default="")


def hash_password(raw: str) -> str:
    return hashlib.sha256((raw + ":" + SECRET_KEY).encode("utf-8")).hexdigest()


def clean_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.lower() in {"nan", "none", "null"}:
        return ""
    return " ".join(s.split())


def parse_int_safe(val: Any, default: int = 0) -> int:
    s = clean_text(val)
    if not s:
        return default
    try:
        return int(float(s))
    except Exception:
        digits = re.findall(r"-?\d+", s)
        return int(digits[0]) if digits else default


def split_ethnic_religion(dt_tg: str) -> tuple[str, str]:
    s = clean_text(dt_tg)
    if "/" in s:
        parts = [p.strip() for p in s.split("/", 1)]
        return parts[0] or "Kinh", parts[1] or "Không"
    return (s or "Kinh"), "Không"


def split_ho_ten(ho_ten: str) -> tuple[str, str]:
    parts = clean_text(ho_ten).split(" ")
    if len(parts) <= 1:
        return "", clean_text(ho_ten)
    return " ".join(parts[:-1]), parts[-1]


def resident_to_dict(r: Resident, idx: int = 0) -> Dict[str, Any]:
    ho_dem, ten = split_ho_ten(r.ho_ten)
    dan_toc, ton_giao = split_ethnic_religion(r.dan_toc_ton_giao)
    ngay, thang = "", ""
    ns_str = clean_text(r.ngay_sinh)
    m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", ns_str)
    if m:
        ngay, thang = m.group(1).zfill(2), m.group(2).zfill(2)
    return {
        "id": r.id,
        "tt": idx if idx > 0 else r.id,
        "nam_hoc": clean_text(r.nam_hoc) or "2026-2027",
        "ma_nhan_khau": clean_text(r.ma_nhan_khau),
        "so_phieu": clean_text(r.so_phieu),
        "to_dan_pho": clean_text(r.to_dan_pho),
        "dia_chi": clean_text(r.dia_chi),
        "chu_ho": clean_text(r.chu_ho),
        "dien_thoai": clean_text(r.dien_thoai),
        "dien_cu_tru": clean_text(r.dien_cu_tru) or "Thường trú",
        "ho_dem": ho_dem,
        "ten": ten,
        "ho_ten": clean_text(r.ho_ten),
        "quan_he": clean_text(r.quan_he),
        "ngay": ngay,
        "thang": thang,
        "ngay_sinh": ns_str,
        "nam_sinh": int(r.nam_sinh),
        "gioi_tinh": clean_text(r.gioi_tinh) or "Nam",
        "nu_flag": "X" if clean_text(r.gioi_tinh).lower() == "nữ" else "",
        "dan_toc": dan_toc,
        "ton_giao": ton_giao,
        "dan_toc_ton_giao": clean_text(r.dan_toc_ton_giao) or "Kinh / Không",
        "cccd": clean_text(r.cccd),
        "nguoi_do_dau": clean_text(r.nguoi_do_dau),
        "ten_lop": clean_text(r.ten_lop),
        "ten_truong": clean_text(r.ten_truong),
        "trinh_do_tn": clean_text(r.trinh_do_tn) or "Chưa",
        "trang_thai_hoc": clean_text(r.trang_thai_hoc) or "Đang học",
        "tinh_trang_mu_chu": clean_text(r.tinh_trang_mu_chu) or "Không",
        "khuyet_tat": clean_text(r.khuyet_tat),
        "bien_dong": clean_text(r.bien_dong),
        "signed_by_email": clean_text(r.signed_by_email),
        "signature_hash": clean_text(r.signature_hash),
        "signed_at": clean_text(r.signed_at),
        "ghi_chu": clean_text(r.ghi_chu),
    }


def init_db():
    try:
        Base.metadata.create_all(bind=engine)
        db = SessionLocal()
        try:
            admin_email = os.getenv("ADMIN_EMAIL", "admin.phuong@lamdong.edu.vn")
            admin_pass = os.getenv("ADMIN_PASSWORD", "Admin@2026")
            existing = db.query(UserAccount).filter(UserAccount.email == admin_email).first()
            if not existing:
                db.add(
                    UserAccount(
                        unit_name="UBND Phường / Ban Chỉ Đạo PCGD",
                        email=admin_email,
                        password_hash=hash_password(admin_pass),
                        role="ADMIN",
                        scope="Toàn Phường",
                    )
                )
                db.commit()
        finally:
            db.close()
    except Exception as e:
        print(f"Warning: Database initialization failed at startup: {e}")


app = FastAPI(title="Hệ thống Quản lý PCGD-XMC Cấp Phường (Cloud)")
app.add_middleware(SessionMiddleware, secret_key=SECRET_KEY, same_site="lax")
templates = Jinja2Templates(directory="templates")


@app.on_event("startup")
def on_startup():
    init_db()


def get_current_user(request: Request) -> Optional[dict]:
    return request.session.get("user")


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
        }
        return {"ok": True, "user": request.session["user"]}
    finally:
        db.close()


@app.post("/api/logout")
def logout(request: Request):
    request.session.clear()
    return {"ok": True}


@app.get("/api/users")
def list_users(request: Request):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    db = SessionLocal()
    try:
        users = db.query(UserAccount).order_by(UserAccount.id.asc()).all()
        return [
            {
                "id": u.id,
                "unit_name": u.unit_name,
                "email": u.email,
                "role": u.role,
                "scope": u.scope,
            }
            for u in users
        ]
    finally:
        db.close()


@app.post("/api/users")
def create_user(
    request: Request,
    unit_name: str = Form(...),
    email: EmailStr = Form(...),
    password: str = Form("123456"),
    role: str = Form("TRUONG_THCS"),
    scope: str = Form(""),
):
    user = get_current_user(request)
    if not user or user.get("role") != "ADMIN":
        raise HTTPException(status_code=403, detail="Chỉ tài khoản ADMIN mới được cấp tài khoản mới")
    db = SessionLocal()
    try:
        clean_email = str(email).strip().lower()
        if db.query(UserAccount).filter(UserAccount.email == clean_email).first():
            raise HTTPException(status_code=400, detail="Email đã tồn tại trong hệ thống")
        new_u = UserAccount(
            unit_name=unit_name.strip(),
            email=clean_email,
            password_hash=hash_password(password),
            role=role.strip(),
            scope=scope.strip(),
        )
        db.add(new_u)
        db.commit()
        return {"ok": True, "message": f"Đã tạo tài khoản cho {clean_email}"}
    finally:
        db.close()


@app.get("/api/residents")
def list_residents(
    request: Request,
    nam_hoc: str = Query("2026-2027"),
    q: str = Query(""),
    so_phieu: str = Query(""),
    to_dan_pho: str = Query(""),
    chu_ho: str = Query(""),
    ten_lop: str = Query(""),
):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    db = SessionLocal()
    try:
        query = db.query(Resident)
        if nam_hoc and nam_hoc.strip() != "ALL":
            query = query.filter(Resident.nam_hoc == nam_hoc.strip())
        rows = query.order_by(Resident.so_phieu.asc(), Resident.id.asc()).all()
        result = []
        for idx, r in enumerate(rows, start=1):
            d = resident_to_dict(r, idx)
            if so_phieu and so_phieu.strip().lower() not in d["so_phieu"].lower():
                continue
            if to_dan_pho and to_dan_pho.strip().lower() not in d["to_dan_pho"].lower():
                continue
            if chu_ho and chu_ho.strip().lower() not in d["chu_ho"].lower():
                continue
            if ten_lop and ten_lop.strip().lower() not in d["ten_lop"].lower():
                continue
            if q:
                needle = q.strip().lower()
                blob = " ".join(
                    [
                        d["ho_ten"],
                        d["so_phieu"],
                        d["to_dan_pho"],
                        d["dia_chi"],
                        d["chu_ho"],
                        d["ten_lop"],
                        d["ten_truong"],
                        d["cccd"],
                        str(d["nam_sinh"]),
                    ]
                ).lower()
                if needle not in blob:
                    continue
            result.append(d)
        return {"ok": True, "count": len(result), "items": result}
    finally:
        db.close()


@app.post("/api/residents")
def add_resident(
    request: Request,
    nam_hoc: str = Form("2026-2027"),
    ma_nhan_khau: str = Form(""),
    so_phieu: str = Form(""),
    to_dan_pho: str = Form(""),
    dia_chi: str = Form(""),
    chu_ho: str = Form(""),
    dien_thoai: str = Form(""),
    dien_cu_tru: str = Form("Thường trú"),
    ho_ten: str = Form(""),
    ho_dem: str = Form(""),
    ten: str = Form(""),
    quan_he: str = Form(""),
    ngay_sinh: str = Form(""),
    nam_sinh: int = Form(...),
    gioi_tinh: str = Form("Nam"),
    dan_toc_ton_giao: str = Form("Kinh / Không"),
    cccd: str = Form(""),
    nguoi_do_dau: str = Form(""),
    ten_lop: str = Form(""),
    ten_truong: str = Form(""),
    trinh_do_tn: str = Form("Chưa"),
    trang_thai_hoc: str = Form("Đang học"),
    tinh_trang_mu_chu: str = Form("Không"),
    khuyet_tat: str = Form(""),
    bien_dong: str = Form(""),
    ghi_chu: str = Form(""),
):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    full_name = clean_text(ho_ten) or clean_text(f"{ho_dem} {ten}")
    if not full_name:
        raise HTTPException(status_code=400, detail="Họ và tên đối tượng không được để trống")

    db = SessionLocal()
    try:
        r = Resident(
            nam_hoc=clean_text(nam_hoc) or "2026-2027",
            ma_nhan_khau=clean_text(ma_nhan_khau),
            so_phieu=clean_text(so_phieu),
            to_dan_pho=clean_text(to_dan_pho),
            dia_chi=clean_text(dia_chi),
            chu_ho=clean_text(chu_ho),
            dien_thoai=clean_text(dien_thoai),
            dien_cu_tru=clean_text(dien_cu_tru) or "Thường trú",
            ho_ten=full_name,
            quan_he=clean_text(quan_he),
            ngay_sinh=clean_text(ngay_sinh),
            nam_sinh=int(nam_sinh),
            gioi_tinh=clean_text(gioi_tinh) or "Nam",
            dan_toc_ton_giao=clean_text(dan_toc_ton_giao) or "Kinh / Không",
            cccd=clean_text(cccd),
            nguoi_do_dau=clean_text(nguoi_do_dau),
            ten_lop=clean_text(ten_lop),
            ten_truong=clean_text(ten_truong),
            trinh_do_tn=clean_text(trinh_do_tn) or "Chưa",
            trang_thai_hoc=clean_text(trang_thai_hoc) or "Đang học",
            tinh_trang_mu_chu=clean_text(tinh_trang_mu_chu) or "Không",
            khuyet_tat=clean_text(khuyet_tat),
            bien_dong=clean_text(bien_dong),
            ghi_chu=clean_text(ghi_chu),
        )
        db.add(r)
        db.commit()
        db.refresh(r)
        return {"ok": True, "id": r.id, "item": resident_to_dict(r), "message": f"Đã lưu nhân khẩu #{r.id} - {r.ho_ten}"}
    finally:
        db.close()


@app.put("/api/residents/{resident_id}")
def update_resident(resident_id: int, request: Request, payload: Dict[str, Any] = Body(...)):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    db = SessionLocal()
    try:
        r = db.query(Resident).filter(Resident.id == resident_id).first()
        if not r:
            raise HTTPException(status_code=404, detail="Không tìm thấy nhân khẩu")

        if "ho_dem" in payload or "ten" in payload:
            hd = clean_text(payload.get("ho_dem"))
            t = clean_text(payload.get("ten"))
            combined = clean_text(f"{hd} {t}")
            if combined:
                r.ho_ten = combined

        for field in [
            "nam_hoc",
            "ma_nhan_khau",
            "so_phieu",
            "to_dan_pho",
            "dia_chi",
            "chu_ho",
            "dien_thoai",
            "dien_cu_tru",
            "ho_ten",
            "quan_he",
            "ngay_sinh",
            "gioi_tinh",
            "dan_toc_ton_giao",
            "cccd",
            "nguoi_do_dau",
            "ten_lop",
            "ten_truong",
            "trinh_do_tn",
            "trang_thai_hoc",
            "tinh_trang_mu_chu",
            "khuyet_tat",
            "bien_dong",
            "ghi_chu",
        ]:
            if field in payload:
                setattr(r, field, clean_text(payload[field]))

        if "nam_sinh" in payload and clean_text(payload["nam_sinh"]):
            r.nam_sinh = parse_int_safe(payload["nam_sinh"], r.nam_sinh)

        db.commit()
        db.refresh(r)
        return {"ok": True, "item": resident_to_dict(r), "message": f"Đã cập nhật nhân khẩu #{r.id} - {r.ho_ten}"}
    finally:
        db.close()


@app.delete("/api/residents/{resident_id}")
def delete_resident(resident_id: int, request: Request):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    db = SessionLocal()
    try:
        r = db.query(Resident).filter(Resident.id == resident_id).first()
        if not r:
            raise HTTPException(status_code=404, detail="Không tìm thấy nhân khẩu")
        db.delete(r)
        db.commit()
        return {"ok": True, "message": f"Đã xóa nhân khẩu #{resident_id}"}
    finally:
        db.close()


def parse_dataframe_to_residents(df: pd.DataFrame, default_nam_hoc: str) -> tuple[List[Resident], List[str]]:
    df = df.fillna("")
    warnings: List[str] = []
    records: List[Resident] = []

    cols_map = {clean_text(c).lower(): c for c in df.columns}

    def find_col(candidates: List[str]) -> Optional[str]:
        for cand in candidates:
            c_low = clean_text(cand).lower()
            if c_low in cols_map:
                return cols_map[c_low]
        for cand in candidates:
            c_low = clean_text(cand).lower()
            for k_low, orig in cols_map.items():
                if c_low and c_low in k_low:
                    return orig
        return None

    col_ho_ten = find_col(["Họ và tên đối tượng", "Họ và tên", "Họ tên"])
    col_ho_dem = find_col(["Họ đệm"])
    col_ten = find_col(["Tên"])
    col_ns = find_col(["Năm sinh", "Nam sinh"])
    col_ngay = find_col(["Ngày"])
    col_thang = find_col(["Tháng"])
    col_ngay_sinh = find_col(["Ngày sinh"])
    col_nu = find_col(["Nữ"])
    col_gioi_tinh = find_col(["Giới tính"])
    col_dan_toc = find_col(["Dân tộc", "Dân\ntộc"])
    col_ton_giao = find_col(["Tôn giáo", "Tôn\ngiáo"])
    col_dt_tg = find_col(["Dân tộc / Tôn giáo"])
    col_chu_ho = find_col(["Chủ hộ", "Họ và tên chủ hộ"])
    col_dia_chi = find_col(["Địa chỉ: Số nhà, tên đường, tổ (nếu có)", "Địa chỉ"])
    col_to = find_col(["KP/Thôn/Ấp/Tổ", "Tổ dân phố", "Tổ"])
    col_so_phieu = find_col(["Số phiếu", "Số\nphiếu"])
    col_dien_cu_tru = find_col(["Diện cư trú"])
    col_dien_thoai = find_col(["Điện thoại"])
    col_quan_he = find_col(["Quan hệ với chủ hộ", "QH chủ hộ"])
    col_nguoi_do_dau = find_col(["Họ tên\nCha hoặc Mẹ", "Họ tên Cha hoặc Mẹ", "Cha, mẹ, người đỡ đầu"])
    col_lop = find_col(["Lớp học", "Tên lớp đang học", "Lớp đang học"])
    col_truong = find_col(["Tên trường\nđang học", "Tên trường đang học", "Tên trường - Huyện", "Tên trường"])
    col_bac_tn = find_col(["Bậc tốt nghiệp", "Trình độ tốt nghiệp", "Tốt nghiệp"])
    col_ghi_chu = find_col(["Ghi chú"])
    col_nam_hoc = find_col(["Năm học"])
    col_ma_nk = find_col(["Mã nhân khẩu", "Mã định danh"])
    col_cccd = find_col(["CCCD", "Mã định danh (CCCD)"])

    kt_cols = [c for c in df.columns if "khuyết tật" in clean_text(c).lower() or "tự kỷ" in clean_text(c).lower()]

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        rd = row._asdict()

        def val(col_name: Optional[str]) -> str:
            if not col_name or col_name not in rd:
                return ""
            return clean_text(rd[col_name])

        if col_ho_ten and val(col_ho_ten):
            full_name = val(col_ho_ten)
        else:
            full_name = clean_text(f"{val(col_ho_dem)} {val(col_ten)}")

        ns_raw = val(col_ns)
        nam_sinh = parse_int_safe(ns_raw, 0)

        if not full_name and not ns_raw:
            continue
        if not full_name:
            warnings.append(f"Dòng {row_idx}: thiếu Họ tên -> bỏ qua")
            continue
        if nam_sinh < 1900 or nam_sinh > 2100:
            warnings.append(f"Dòng {row_idx} ({full_name}): năm sinh '{ns_raw}' không hợp lệ -> bỏ qua")
            continue

        ngay_sinh_str = val(col_ngay_sinh)
        if not ngay_sinh_str:
            ng = val(col_ngay)
            th = val(col_thang)
            if ng and th:
                ngay_sinh_str = f"{ng.zfill(2)}/{th.zfill(2)}/{nam_sinh}"
            elif th:
                ngay_sinh_str = f"01/{th.zfill(2)}/{nam_sinh}"
            else:
                ngay_sinh_str = f"01/01/{nam_sinh}"

        gt = val(col_gioi_tinh)
        if not gt:
            gt = "Nữ" if val(col_nu).upper() == "X" else "Nam"

        dt_tg = val(col_dt_tg)
        if not dt_tg:
            dt = val(col_dan_toc) or "Kinh"
            tg = val(col_ton_giao) or "Không"
            dt_tg = f"{dt} / {tg}"

        dia_chi = val(col_dia_chi)
        to_dp = val(col_to)
        if not to_dp and dia_chi:
            m_to = re.search(r"(Tổ\s*[^,-]+)", dia_chi, flags=re.IGNORECASE)
            if m_to:
                to_dp = clean_text(m_to.group(1))

        bac_tn = val(col_bac_tn)
        if bac_tn.upper() == "TH":
            trinh_do_tn = "Tiểu học"
        elif bac_tn.upper() == "MN":
            trinh_do_tn = "Mầm non"
        else:
            trinh_do_tn = bac_tn or "Chưa"

        lop_val = val(col_lop)
        trang_thai_hoc = "Đang học" if lop_val else "Hoàn thành"

        kts = []
        for kc in kt_cols:
            v = clean_text(rd.get(kc))
            if v and v.upper() != "NAN":
                kts.append(f"{clean_text(kc)}: {v}" if v.upper() != "X" else clean_text(kc))

        records.append(
            Resident(
                nam_hoc=val(col_nam_hoc) or default_nam_hoc or "2026-2027",
                ma_nhan_khau=val(col_ma_nk),
                so_phieu=val(col_so_phieu),
                to_dan_pho=to_dp,
                dia_chi=dia_chi,
                chu_ho=val(col_chu_ho),
                dien_thoai=val(col_dien_thoai),
                dien_cu_tru=val(col_dien_cu_tru) or "Thường trú",
                ho_ten=full_name,
                quan_he=val(col_quan_he),
                ngay_sinh=ngay_sinh_str,
                nam_sinh=nam_sinh,
                gioi_tinh=gt,
                dan_toc_ton_giao=dt_tg,
                cccd=val(col_cccd),
                nguoi_do_dau=val(col_nguoi_do_dau),
                ten_lop=lop_val,
                ten_truong=val(col_truong),
                trinh_do_tn=trinh_do_tn,
                trang_thai_hoc=trang_thai_hoc,
                tinh_trang_mu_chu="Không",
                khuyet_tat=", ".join(kts),
                bien_dong="",
                ghi_chu=val(col_ghi_chu),
            )
        )

    return records, warnings


@app.post("/api/import-excel")
async def import_excel(
    request: Request,
    file: UploadFile = File(...),
    nam_hoc: str = Form("2026-2027"),
    sheet_name: str = Form(""),
):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")

    raw = await file.read()
    fname = (file.filename or "").lower()
    sheets_found: List[str] = []
    chosen_sheet = ""

    if fname.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(raw), dtype=str)
        chosen_sheet = "CSV"
    elif fname.endswith(".xlsx"):
        xls = pd.ExcelFile(io.BytesIO(raw), engine="openpyxl")
        sheets_found = list(xls.sheet_names)
        if sheet_name and sheet_name in sheets_found:
            chosen_sheet = sheet_name
        elif "NhanKhau" in sheets_found:
            chosen_sheet = "NhanKhau"
        else:
            chosen_sheet = sheets_found[0]
        df = pd.read_excel(io.BytesIO(raw), sheet_name=chosen_sheet, engine="openpyxl", dtype=str)
    elif fname.endswith(".xls"):
        xls = pd.ExcelFile(io.BytesIO(raw), engine="xlrd")
        sheets_found = list(xls.sheet_names)
        if sheet_name and sheet_name in sheets_found:
            chosen_sheet = sheet_name
        elif "NhanKhau" in sheets_found:
            chosen_sheet = "NhanKhau"
        else:
            chosen_sheet = sheets_found[0]
        df = pd.read_excel(io.BytesIO(raw), sheet_name=chosen_sheet, engine="xlrd", dtype=str)
    else:
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file .xlsx, .xls hoặc .csv")

    records, warnings = parse_dataframe_to_residents(df, nam_hoc)
    if not records:
        raise HTTPException(
            status_code=400,
            detail="Không tìm thấy dòng hợp lệ (cần có cột Họ tên / Họ đệm + Tên và Năm sinh hợp lệ).",
        )

    db = SessionLocal()
    try:
        db.bulk_save_objects(records)
        db.commit()
        preview = [
            {
                "ho_ten": r.ho_ten,
                "nam_sinh": r.nam_sinh,
                "gioi_tinh": r.gioi_tinh,
                "so_phieu": r.so_phieu,
                "chu_ho": r.chu_ho,
                "ten_lop": r.ten_lop,
                "to_dan_pho": r.to_dan_pho,
            }
            for r in records[:10]
        ]
        return {
            "ok": True,
            "filename": file.filename,
            "sheet": chosen_sheet,
            "sheets_available": sheets_found,
            "total_rows_read": len(df),
            "imported": len(records),
            "skipped": len(warnings),
            "warnings": warnings[:20],
            "preview": preview,
            "message": f"Đã nhập thành công {len(records)}/{len(df)} dòng từ '{file.filename}' (sheet: {chosen_sheet}).",
        }
    finally:
        db.close()


@app.post("/api/import-phieu-2mat")
async def import_phieu_2mat(
    request: Request,
    file: UploadFile = File(...),
    nam_hoc: str = Form("2026-2027"),
):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    raw = await file.read()
    fname = (file.filename or "").lower()
    if not fname.endswith((".xls", ".xlsx")):
        raise HTTPException(status_code=400, detail="Vui lòng chọn file Phiếu điều tra 2 mặt (.xls hoặc .xlsx)")

    engine_name = "xlrd" if fname.endswith(".xls") else "openpyxl"
    xls = pd.ExcelFile(io.BytesIO(raw), engine=engine_name)
    target_sheet = "Phiếu điều tra 2 mặt" if "Phiếu điều tra 2 mặt" in xls.sheet_names else xls.sheet_names[0]
    raw_df = pd.read_excel(io.BytesIO(raw), sheet_name=target_sheet, engine=engine_name, header=None, dtype=str).fillna("")

    # Extract household header fields if filled
    all_text = " ".join(clean_text(v) for row in raw_df.values for v in row if clean_text(v))
    m_phieu = re.search(r"Số phiếu[^:]*:\s*([A-Za-z0-9_-]+)", all_text)
    m_chuho = re.search(r"Họ và tên chủ hộ[^:]*:\s*([A-ZÀ-Ỹa-zà-ỹ\s]{2,50})", all_text)
    m_diachi = re.search(r"Địa chỉ[^:]*:\s*([A-ZÀ-Ỹa-zà-ỹ0-9,\-\s/]{4,120})", all_text)

    so_phieu = clean_text(m_phieu.group(1)) if m_phieu else ""
    chu_ho = clean_text(m_chuho.group(1)) if m_chuho else ""
    dia_chi = clean_text(m_diachi.group(1)) if m_diachi else ""

    records: List[Resident] = []
    # Scan member blocks (TT 1..11)
    for r_idx in range(len(raw_df)):
        row_vals = [clean_text(x) for x in raw_df.iloc[r_idx].tolist()]
        first_col = row_vals[0] if row_vals else ""
        if first_col.isdigit() and 1 <= int(first_col) <= 20:
            # Candidate name is on same row (col 1) or next row
            cand_name = row_vals[1] if len(row_vals) > 1 else ""
            if cand_name.startswith("QH với chủ hộ"):
                cand_name = ""
            # Look ahead 6 rows for QH, Ngày sinh, Nữ, DT/TG, CCCD, Cha/Mẹ
            quan_he = ""
            ngay_sinh = ""
            gioi_tinh = "Nam"
            dt, tg = "Kinh", "Không"
            cccd = ""
            nguoi_do_dau = ""
            ten_lop = ""
            ten_truong = ""

            for k in range(r_idx, min(r_idx + 7, len(raw_df))):
                sub = [clean_text(x) for x in raw_df.iloc[k].tolist()]
                joined = " ".join(x for x in sub if x)
                if "QH với chủ hộ" in joined:
                    m_qh = re.search(r"QH với chủ hộ\s*:\s*([^_]+)", joined)
                    if m_qh:
                        quan_he = clean_text(m_qh.group(1))
                if "Ngày sinh" in joined:
                    m_ns = re.search(r"(\d{1,2}[/-]\d{1,2}[/-]\d{4}|\d{4})", joined)
                    if m_ns:
                        ngay_sinh = m_ns.group(1)
                if "Nữ" in joined and ("X" in sub or "x" in sub or "✓" in sub):
                    gioi_tinh = "Nữ"
                if "DT:" in joined:
                    m_dt = re.search(r"DT\s*:\s*([^_TG]+)", joined)
                    if m_dt and clean_text(m_dt.group(1)):
                        dt = clean_text(m_dt.group(1))
                if "TG:" in joined:
                    m_tg = re.search(r"TG\s*:\s*([^_]+)", joined)
                    if m_tg and clean_text(m_tg.group(1)):
                        tg = clean_text(m_tg.group(1))
                if "CCCD" in joined:
                    m_cc = re.search(r"(\d{9,12})", joined)
                    if m_cc:
                        cccd = m_cc.group(1)
                if "Cha, mẹ" in joined:
                    m_cm = re.search(r"Cha, mẹ, Ng đỡ đầu\s*:\s*([^_]+)", joined)
                    if m_cm:
                        nguoi_do_dau = clean_text(m_cm.group(1))
                if not ten_lop and len(sub) > 6 and sub[6] and not sub[6].startswith("20"):
                    ten_lop = sub[6]
                if not ten_truong and len(sub) > 10 and sub[10] and "20" not in sub[10]:
                    ten_truong = sub[10]

            # If name is valid (not placeholder)
            if cand_name and not cand_name.startswith("_") and len(cand_name) >= 2:
                ns_yr = parse_int_safe(ngay_sinh[-4:] if len(ngay_sinh) >= 4 else "", 0)
                if 1900 <= ns_yr <= 2100:
                    records.append(
                        Resident(
                            nam_hoc=clean_text(nam_hoc) or "2026-2027",
                            so_phieu=so_phieu,
                            to_dan_pho="",
                            dia_chi=dia_chi,
                            chu_ho=chu_ho,
                            dien_cu_tru="Thường trú",
                            ho_ten=cand_name,
                            quan_he=quan_he,
                            ngay_sinh=ngay_sinh,
                            nam_sinh=ns_yr,
                            gioi_tinh=gioi_tinh,
                            dan_toc_ton_giao=f"{dt} / {tg}",
                            cccd=cccd,
                            nguoi_do_dau=nguoi_do_dau,
                            ten_lop=ten_lop,
                            ten_truong=ten_truong,
                            trinh_do_tn="Chưa",
                            trang_thai_hoc="Đang học" if ten_lop else "Hoàn thành",
                            tinh_trang_mu_chu="Không",
                            ghi_chu="Nhập từ Phiếu điều tra 2 mặt",
                        )
                    )

    if not records:
        return {
            "ok": False,
            "imported": 0,
            "message": "Phiếu điều tra 2 mặt đang trống hoặc chưa điền thông tin thành viên hợp lệ. Bạn có thể xuất mẫu Phiếu 2 mặt, điền thông tin và tải lên lại.",
        }

    db = SessionLocal()
    try:
        db.bulk_save_objects(records)
        db.commit()
        return {"ok": True, "imported": len(records), "message": f"Đã nhập {len(records)} đối tượng từ Phiếu điều tra 2 mặt."}
    finally:
        db.close()


@app.get("/api/export/phieu-2mat.xlsx")
def export_phieu_2mat(
    request: Request,
    so_phieu: str = Query(""),
    nam_hoc: str = Query("2026-2027"),
):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")

    db = SessionLocal()
    try:
        q = db.query(Resident).filter(Resident.nam_hoc == nam_hoc)
        if so_phieu:
            q = q.filter(Resident.so_phieu == so_phieu.strip())
        rows = q.order_by(Resident.id.asc()).limit(11).all()
    finally:
        db.close()

    first = rows[0] if rows else None
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Phiếu điều tra 2 mặt"

    thin = Side(border_style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold_font = Font(name="Times New Roman", size=11, bold=True)
    reg_font = Font(name="Times New Roman", size=10)
    title_font = Font(name="Times New Roman", size=13, bold=True)

    ws["A1"] = f"Phường/Xã: {first.to_dan_pho if first and first.to_dan_pho else '2 Bảo Lộc'}"
    ws["A1"].font = bold_font
    ws["G1"] = f"Số phiếu: {first.so_phieu if first else so_phieu or '____________'}"
    ws["G1"].font = bold_font
    ws["A2"] = f"Địa chỉ: {first.dia_chi if first else '________________________________________'}"
    ws["A2"].font = reg_font
    ws["D2"] = "PHIẾU ĐIỀU TRA PHỔ CẬP GIÁO DỤC - CHỐNG MÙ CHỮ"
    ws["D2"].font = title_font
    ws["G2"] = f"Họ và tên chủ hộ: {first.chu_ho if first else '____________________________'}"
    ws["G2"].font = bold_font

    headers = [
        "TT",
        "Họ và tên đối tượng / Thông tin cá nhân",
        "Tên lớp đang học",
        "Tên trường - Huyện",
        "Bậc TN / Trình độ",
        "Trạng thái học",
        "Tình trạng MC",
        "Khuyết tật",
        "Biến động",
        "Ghi chú",
    ]
    ws.append([])
    ws.append(headers)
    hdr_row = 4
    for col_i in range(1, len(headers) + 1):
        cell = ws.cell(row=hdr_row, column=col_i)
        cell.font = bold_font
        cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    cur_row = 5
    for idx in range(1, 12):
        r = rows[idx - 1] if idx - 1 < len(rows) else None
        dt, tg = split_ethnic_religion(r.dan_toc_ton_giao if r else "")
        block_lines = [
            (str(idx), r.ho_ten if r else "", r.ten_lop if r else "", r.ten_truong if r else "", r.trinh_do_tn if r else "", r.trang_thai_hoc if r else "", r.tinh_trang_mu_chu if r else "", r.khuyet_tat if r else "", r.bien_dong if r else "", r.ghi_chu if r else ""),
            ("", f"QH với chủ hộ: {r.quan_he if r else '___________'}", "", "", "", "", "", "", "", ""),
            ("", f"Ngày sinh: {r.ngay_sinh if r else '____/____/______'}", "", "", "", "", "", "", "", ""),
            ("", f"Giới tính: {r.gioi_tinh if r else 'Nam/Nữ'} | DT: {dt} | TG: {tg}", "", "", "", "", "", "", "", ""),
            ("", f"Mã định danh / CCCD: {r.cccd if r else '____________________'}", "", "", "", "", "", "", "", ""),
            ("", f"Cha, mẹ, Ng đỡ đầu: {r.nguoi_do_dau if r else '____________________'}", "", "", "", "", "", "", "", ""),
        ]
        for line_vals in block_lines:
            for c_i, val in enumerate(line_vals, start=1):
                c = ws.cell(row=cur_row, column=c_i, value=val)
                c.font = bold_font if line_vals[0] and c_i in (1, 2) else reg_font
                c.border = border
                c.alignment = Alignment(vertical="center", wrap_text=True)
            cur_row += 1

    ws.freeze_panes = "A5"
    widths = [6, 36, 16, 26, 16, 15, 15, 18, 16, 22]
    for i, w in enumerate(widths, start=1):
        col_letter = openpyxl.utils.get_column_letter(i)
        ws.column_dimensions[col_letter].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    out_name = f"PhieuDieuTra_2Mat_{so_phieu or 'Mau'}_{nam_hoc}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{out_name}"'},
    )


def compute_nd20_stats_from_rows(rows: List[Resident], year: int, nam_hoc: str) -> Dict[str, Any]:
    c5_tot = c5_class = c5_done = 0
    c6_tot = c6_g1 = 0
    c11_tot = c11_done = 0
    c14_tot = c14_done = 0
    c15_18_tot = c15_18_thcs = c15_18_upper = 0
    c15_35_tot = c15_35_m1 = 0
    c15_60_tot = c15_60_m2 = 0

    for r in rows:
        age = year - int(r.nam_sinh)
        lop = (r.ten_lop or "").lower().strip()
        tn = (r.trinh_do_tn or "").strip()
        st = (r.trang_thai_hoc or "").strip()
        mc = (r.tinh_trang_mu_chu or "").strip()

        if age == 5:
            c5_tot += 1
            if st == "Đang học" or "mẫu giáo" in lop or "lá" in lop:
                c5_class += 1
            if tn in {"Mầm non", "MN"} or st == "Hoàn thành":
                c5_done += 1

        if age == 6:
            c6_tot += 1
            cls_match = re.search(r"\b1\b", lop) or re.search(r"lớp\s*1\b", lop)
            if st == "Đang học" and cls_match:
                c6_g1 += 1

        if age == 11:
            c11_tot += 1
            if tn in {"Tiểu học", "THCS", "THPT", "Nghề"} or st == "Hoàn thành":
                c11_done += 1

        if age == 14:
            c14_tot += 1
            if tn in {"Tiểu học", "THCS", "THPT", "Nghề"} or st == "Hoàn thành":
                c14_done += 1

        if 15 <= age <= 18:
            c15_18_tot += 1
            if tn in {"THCS", "THPT", "Nghề"}:
                c15_18_thcs += 1
            if any(k in lop for k in ["10", "11", "12", "nghề", "gdtx"]):
                c15_18_upper += 1

        if 15 <= age <= 35:
            c15_35_tot += 1
            if mc not in {"Mù chữ", "Tái mù chữ"}:
                c15_35_m1 += 1

        if 15 <= age <= 60:
            c15_60_tot += 1
            if tn in {"Tiểu học", "THCS", "THPT", "Nghề"} or mc == "CN BC":
                c15_60_m2 += 1

    def pct(a: int, b: int) -> float:
        return round((a / b) * 100, 2) if b else 0.0

    return {
        "total_records": len(rows),
        "year": year,
        "nam_hoc": nam_hoc,
        "items": [
            {"code": "Đ6.a", "name": "Trẻ 5 tuổi đến lớp mẫu giáo (NĐ 20 Đ6)", "total": c5_tot, "reached": c5_class, "rate": pct(c5_class, c5_tot), "target": ">= 95%"},
            {"code": "Đ6.b", "name": "Trẻ 5 tuổi hoàn thành chương trình MN (NĐ 20 Đ6)", "total": c5_tot, "reached": c5_done, "rate": pct(c5_done, c5_tot), "target": ">= 85%"},
            {"code": "Đ9-11.a", "name": "Trẻ 6 tuổi vào lớp 1 (NĐ 20 Đ9-11)", "total": c6_tot, "reached": c6_g1, "rate": pct(c6_g1, c6_tot), "target": "M1>=90%, M2>=95%, M3>=98%"},
            {"code": "Đ10-11.c", "name": "Trẻ 11 tuổi hoàn thành Tiểu học (NĐ 20 Đ10-11)", "total": c11_tot, "reached": c11_done, "rate": pct(c11_done, c11_tot), "target": "M2>=80%, M3>=90%"},
            {"code": "Đ9.b", "name": "Trẻ 14 tuổi hoàn thành Tiểu học (NĐ 20 Đ9)", "total": c14_tot, "reached": c14_done, "rate": pct(c14_done, c14_tot), "target": "M1>=80%"},
            {"code": "Đ14-16.b", "name": "15-18 tuổi tốt nghiệp THCS (NĐ 20 Đ14-16)", "total": c15_18_tot, "reached": c15_18_thcs, "rate": pct(c15_18_thcs, c15_18_tot), "target": "M1>=80%, M2>=90%, M3>=95%"},
            {"code": "Đ16.c", "name": "15-18 tuổi đang học THPT/GDTX/Nghề (NĐ 20 Đ16)", "total": c15_18_tot, "reached": c15_18_upper, "rate": pct(c15_18_upper, c15_18_tot), "target": "M3>=80%"},
            {"code": "Đ20", "name": "15-35 tuổi đạt chuẩn biết chữ Mức 1 (NĐ 20 Đ20)", "total": c15_35_tot, "reached": c15_35_m1, "rate": pct(c15_35_m1, c15_35_tot), "target": ">= 90%"},
            {"code": "Đ21", "name": "15-60 tuổi đạt chuẩn biết chữ Mức 2 (NĐ 20 Đ21)", "total": c15_60_tot, "reached": c15_60_m2, "rate": pct(c15_60_m2, c15_60_tot), "target": ">= 90%"},
        ],
    }


@app.get("/api/stats/nd20")
def get_stats_nd20(year: int = 2026, nam_hoc: str = "2026-2027"):
    db = SessionLocal()
    try:
        rows = db.query(Resident).filter(Resident.nam_hoc == nam_hoc).all()
        return compute_nd20_stats_from_rows(rows, year=year, nam_hoc=nam_hoc)
    finally:
        db.close()


@app.get("/api/export/nd20.xlsx")
def export_nd20_excel(year: int = 2026, nam_hoc: str = "2026-2027"):
    db = SessionLocal()
    try:
        rows = db.query(Resident).filter(Resident.nam_hoc == nam_hoc).all()
    finally:
        db.close()

    stats = compute_nd20_stats_from_rows(rows, year=year, nam_hoc=nam_hoc)
    wb = openpyxl.Workbook()

    # Sheet 1: Tổng hợp Nghị định 20/2014/NĐ-CP
    ws1 = wb.active
    ws1.title = "BaoCao_ND20"
    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    hdr_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="BFBFBF")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws1["A1"] = "BẢNG TỔNG HỢP CHỈ TIÊU PHỔ CẬP GIÁO DỤC - XMC (NGHỊ ĐỊNH 20/2014/NĐ-CP)"
    ws1["A1"].font = Font(name="Times New Roman", size=13, bold=True)
    ws1["A2"] = f"Đơn vị: Phường 2 Bảo Lộc, Lâm Đồng | Năm học: {nam_hoc} | Năm tính tuổi: {year} | Tổng nhân khẩu: {len(rows)}"
    ws1["A2"].font = Font(name="Times New Roman", size=10, italic=True)

    cols1 = ["Mã điều", "Chỉ tiêu thống kê (NĐ 20/2014/NĐ-CP)", "Tổng số", "Số đạt", "Tỷ lệ (%)", "Mức chuẩn tham chiếu"]
    ws1.append([])
    ws1.append(cols1)
    for c_i in range(1, len(cols1) + 1):
        c = ws1.cell(row=4, column=c_i)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = bdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_offset, it in enumerate(stats["items"], start=5):
        vals = [it["code"], it["name"], it["total"], it["reached"], it["rate"], it["target"]]
        for c_i, v in enumerate(vals, start=1):
            c = ws1.cell(row=r_offset, column=c_i, value=v)
            c.font = Font(name="Times New Roman", size=11, bold=(c_i in (1, 5)))
            c.border = bdr
            if c_i in (3, 4, 5):
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif c_i == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")

    # Sheet 2: Mẫu MN-01-TE (0-5 tuổi)
    ws_mn = wb.create_sheet(title="MN-01-TE_0_5Tuoi")
    ws_mn["A1"] = "Tỉnh/Thành: Lâm Đồng | Phường/Xã: 2 Bảo Lộc | Mẫu: MN-01-TE"
    ws_mn["A2"] = f"THỐNG KÊ TRẺ EM 0 ĐẾN 5 TUỔI PCGDMN — Năm học {nam_hoc}"
    mn_headers = ["Chỉ tiêu / Nhóm tuổi", "0 tuổi", "1 tuổi", "2 tuổi", "3 tuổi", "4 tuổi", "5 tuổi", "6 tuổi", "Tổng 0-5 tuổi"]
    ws_mn.append([])
    ws_mn.append(mn_headers)
    ages_mn = [0, 1, 2, 3, 4, 5, 6]
    tot_by_age = {a: 0 for a in ages_mn}
    girl_by_age = {a: 0 for a in ages_mn}
    eth_by_age = {a: 0 for a in ages_mn}
    att_by_age = {a: 0 for a in ages_mn}
    for r in rows:
        a = year - int(r.nam_sinh)
        if a in ages_mn:
            tot_by_age[a] += 1
            if clean_text(r.gioi_tinh).lower() == "nữ":
                girl_by_age[a] += 1
            dt, _ = split_ethnic_religion(r.dan_toc_ton_giao)
            if dt.lower() != "kinh":
                eth_by_age[a] += 1
            if clean_text(r.trang_thai_hoc) == "Đang học":
                att_by_age[a] += 1

    mn_rows_data = [
        ["Tổng số trẻ trong độ tuổi"] + [tot_by_age[a] for a in ages_mn] + [sum(tot_by_age[a] for a in range(0, 6))],
        ["Trẻ em gái"] + [girl_by_age[a] for a in ages_mn] + [sum(girl_by_age[a] for a in range(0, 6))],
        ["Trẻ dân tộc thiểu số"] + [eth_by_age[a] for a in ages_mn] + [sum(eth_by_age[a] for a in range(0, 6))],
        ["Số trẻ đến trường, nhóm, lớp"] + [att_by_age[a] for a in ages_mn] + [sum(att_by_age[a] for a in range(0, 6))],
    ]
    for mr in mn_rows_data:
        ws_mn.append(mr)

    # Sheet 3: Mẫu TH-01-TE (6-14 tuổi)
    ws_th = wb.create_sheet(title="TH-01-TE_6_14Tuoi")
    ws_th["A1"] = "Tỉnh/Thành: Lâm Đồng | Phường/Xã: 2 Bảo Lộc | Mẫu: TH-01-TE"
    ws_th["A2"] = f"THỐNG KÊ TRẺ EM 6 ĐẾN 14 TUỔI PHỔ CẬP GIÁO DỤC TIỂU HỌC — Năm học {nam_hoc}"
    ages_th = list(range(6, 15))
    ws_th.append([])
    ws_th.append(["Chỉ tiêu"] + [f"{a} tuổi" for a in ages_th] + ["Tổng 6-14"])
    th_tot = {a: 0 for a in ages_th}
    th_girl = {a: 0 for a in ages_th}
    th_eth = {a: 0 for a in ages_th}
    for r in rows:
        a = year - int(r.nam_sinh)
        if a in ages_th:
            th_tot[a] += 1
            if clean_text(r.gioi_tinh).lower() == "nữ":
                th_girl[a] += 1
            dt, _ = split_ethnic_religion(r.dan_toc_ton_giao)
            if dt.lower() != "kinh":
                th_eth[a] += 1
    ws_th.append(["Tổng số"] + [th_tot[a] for a in ages_th] + [sum(th_tot.values())])
    ws_th.append(["Nữ"] + [th_girl[a] for a in ages_th] + [sum(th_girl.values())])
    ws_th.append(["Dân tộc thiểu số"] + [th_eth[a] for a in ages_th] + [sum(th_eth.values())])

    # Sheet 4: Mẫu THCS-01-TTN & Tổng hợp kết quả huy động (Mẫu 2 PCGDTHCS)
    ws_thcs = wb.create_sheet(title="THCS-01-TTN_TongHop")
    ws_thcs["A1"] = "Tỉnh/Thành: Lâm Đồng | Phường/Xã: 2 Bảo Lộc | Mẫu: THCS-01-TTN & Mẫu 2 PCGDTHCS"
    ws_thcs["A2"] = f"THỐNG KÊ THANH THIẾU NIÊN & KẾT QUẢ HUY ĐỘNG PCGD — Năm học {nam_hoc}"
    ws_thcs.append([])
    ws_thcs.append(["Đơn vị (Tổ dân phố)", "Tổng nhân khẩu", "Trẻ 6 tuổi", "HS 11-14 tuổi", "TTN 15-18 tuổi", "TN THCS (15-18)"])

    by_to: Dict[str, List[Resident]] = {}
    for r in rows:
        key = clean_text(r.to_dan_pho) or "Chưa phân tổ"
        by_to.setdefault(key, []).append(r)

    for to_name, grp in sorted(by_to.items(), key=lambda x: x[0]):
        c6 = sum(1 for x in grp if (year - int(x.nam_sinh)) == 6)
        c11_14 = sum(1 for x in grp if 11 <= (year - int(x.nam_sinh)) <= 14)
        c15_18 = sum(1 for x in grp if 15 <= (year - int(x.nam_sinh)) <= 18)
        tn15_18 = sum(
            1
            for x in grp
            if 15 <= (year - int(x.nam_sinh)) <= 18 and clean_text(x.trinh_do_tn) in {"THCS", "THPT", "Nghề"}
        )
        ws_thcs.append([to_name, len(grp), c6, c11_14, c15_18, tn15_18])

    for sheet in [ws1, ws_mn, ws_th, ws_thcs]:
        for col in sheet.columns:
            letter = openpyxl.utils.get_column_letter(col[0].column)
            max_w = max([len(str(c.value or "")) for c in col] + [12])
            sheet.column_dimensions[letter].width = min(max_w + 4, 48)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"ThongKe_PCGD_ND20_{nam_hoc}_{year}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

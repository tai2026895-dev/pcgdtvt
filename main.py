import hashlib
import io
import os
import random
import re
import smtplib
from datetime import datetime
from email.message import EmailMessage
from typing import Optional

import pandas as pd
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from pydantic import EmailStr
from sqlalchemy import Column, DateTime, Integer, String, create_engine, text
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
    role = Column(String(50), nullable=False, default="TRUONG_THCS")  # ADMIN, TRUONG_MN, TRUONG_TH, TRUONG_THCS, DIEU_TRA_VIEN
    scope = Column(String(150), default="")
    otp_code = Column(String(10), nullable=True)
    created_at = Column(DateTime, default=datetime.utcnow)


class Resident(Base):
    __tablename__ = "residents"
    id = Column(Integer, primary_key=True, index=True)
    nam_hoc = Column(String(20), default="2026-2027", index=True)
    ma_nhan_khau = Column(String(50), default="")
    so_phieu = Column(String(50), default="")
    to_dan_pho = Column(String(100), default="", index=True)
    dia_chi = Column(String(255), default="")
    chu_ho = Column(String(150), default="")
    dien_thoai = Column(String(50), default="")
    dien_cu_tru = Column(String(50), default="Thường trú")
    ho_ten = Column(String(150), nullable=False, index=True)
    quan_he = Column(String(80), default="")
    ngay_sinh = Column(String(30), default="")
    nam_sinh = Column(Integer, nullable=False, index=True)
    gioi_tinh = Column(String(20), default="")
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
    ho_ten: str = Form(...),
    quan_he: str = Form(""),
    ngay_sinh: str = Form(""),
    nam_sinh: int = Form(...),
    gioi_tinh: str = Form(""),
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
    db = SessionLocal()
    try:
        r = Resident(
            nam_hoc=nam_hoc.strip() or "2026-2027",
            ma_nhan_khau=ma_nhan_khau.strip(),
            so_phieu=so_phieu.strip(),
            to_dan_pho=to_dan_pho.strip(),
            dia_chi=dia_chi.strip(),
            chu_ho=chu_ho.strip(),
            dien_thoai=dien_thoai.strip(),
            dien_cu_tru=dien_cu_tru.strip(),
            ho_ten=ho_ten.strip(),
            quan_he=quan_he.strip(),
            ngay_sinh=ngay_sinh.strip(),
            nam_sinh=int(nam_sinh),
            gioi_tinh=gioi_tinh.strip(),
            dan_toc_ton_giao=dan_toc_ton_giao.strip(),
            cccd=cccd.strip(),
            nguoi_do_dau=nguoi_do_dau.strip(),
            ten_lop=ten_lop.strip(),
            ten_truong=ten_truong.strip(),
            trinh_do_tn=trinh_do_tn.strip(),
            trang_thai_hoc=trang_thai_hoc.strip(),
            tinh_trang_mu_chu=tinh_trang_mu_chu.strip(),
            khuyet_tat=khuyet_tat.strip(),
            bien_dong=bien_dong.strip(),
            ghi_chu=ghi_chu.strip(),
        )
        db.add(r)
        db.commit()
        db.refresh(r)
        return {"ok": True, "id": r.id, "message": f"Đã lưu nhân khẩu #{r.id} - {r.ho_ten}"}
    finally:
        db.close()


@app.post("/api/import-excel")
async def import_excel(
    request: Request,
    file: UploadFile = File(...),
    nam_hoc: str = Form("2026-2027"),
):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")

    raw = await file.read()
    fname = (file.filename or "").lower()
    if fname.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(raw), dtype=str)
    elif fname.endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(raw), dtype=str)
    else:
        raise HTTPException(status_code=400, detail="Chỉ hỗ trợ file .xlsx, .xls hoặc .csv")

    df = df.fillna("")

    def pick(row, keys, default=""):
        for k in keys:
            val = getattr(row, k, None) if hasattr(row, '_fields') else row.get(k)
            if val is not None and str(val).strip() != "":
                return str(val).strip()
        return default

    records = []
    for row in df.itertuples(index=False):
        row_dict = row._asdict()
        ho_ten = pick(row_dict, ["Họ và tên đối tượng", "Họ và tên", "Họ tên"])
        ns_raw = pick(row_dict, ["Năm sinh", "Nam sinh"])
        if not ho_ten or not ns_raw:
            continue
        try:
            nam_sinh = int(float(ns_raw))
        except ValueError:
            continue
        if nam_sinh < 1900 or nam_sinh > 2100:
            continue

        records.append(
            Resident(
                nam_hoc=pick(row_dict, ["Năm học"], nam_hoc or "2026-2027"),
                ma_nhan_khau=pick(row_dict, ["Mã nhân khẩu", "Mã định danh"]),
                so_phieu=pick(row_dict, ["Số phiếu"]),
                to_dan_pho=pick(row_dict, ["KP/Thôn/Ấp/Tổ", "Tổ dân phố", "Tổ"]),
                dia_chi=pick(row_dict, ["Địa chỉ"]),
                chu_ho=pick(row_dict, ["Chủ hộ", "Họ và tên chủ hộ"]),
                dien_thoai=pick(row_dict, ["Điện thoại"]),
                dien_cu_tru=pick(row_dict, ["Diện cư trú"], "Thường trú"),
                ho_ten=ho_ten,
                quan_he=pick(row_dict, ["Quan hệ với chủ hộ", "QH chủ hộ"]),
                ngay_sinh=pick(row_dict, ["Ngày sinh"]),
                nam_sinh=nam_sinh,
                gioi_tinh=pick(row_dict, ["Giới tính"]),
                dan_toc_ton_giao=pick(row_dict, ["Dân tộc / Tôn giáo", "Dân tộc"], "Kinh / Không"),
                cccd=pick(row_dict, ["CCCD", "Mã định danh (CCCD)"]),
                nguoi_do_dau=pick(row_dict, ["Cha, mẹ, người đỡ đầu"]),
                ten_lop=pick(row_dict, ["Tên lớp đang học", "Lớp đang học"]),
                ten_truong=pick(row_dict, ["Tên trường - Huyện", "Tên trường"]),
                trinh_do_tn=pick(row_dict, ["Trình độ tốt nghiệp", "Tốt nghiệp"], "Chưa"),
                trang_thai_hoc=pick(row_dict, ["Trạng thái học tập", "Trạng thái"], "Đang học"),
                tinh_trang_mu_chu=pick(row_dict, ["Tình trạng mù chữ", "Mù chữ"], "Không"),
                khuyet_tat=pick(row_dict, ["Khuyết tật"]),
                bien_dong=pick(row_dict, ["Biến động", "Chuyển đến/đi/chết"]),
                ghi_chu=pick(row_dict, ["Ghi chú"]),
            )
        )

    if not records:
        raise HTTPException(status_code=400, detail="Không tìm thấy dòng hợp lệ (cần cột Họ tên và Năm sinh)")

    db = SessionLocal()
    try:
        db.bulk_save_objects(records)
        db.commit()
        return {"ok": True, "imported": len(records), "message": f"Đã nhập thành công {len(records)} nhân khẩu."}
    finally:
        db.close()


@app.post("/api/otp/send")
def send_otp(request: Request, email: EmailStr = Form(...)):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    clean_email = str(email).strip().lower()
    otp = f"{random.randint(100000, 999999)}"
    db = SessionLocal()
    try:
        acc = db.query(UserAccount).filter(UserAccount.email == clean_email).first()
        if not acc:
            raise HTTPException(status_code=404, detail="Email chưa được cấp tài khoản trong hệ thống")
        acc.otp_code = otp
        db.commit()

        smtp_host = os.getenv("SMTP_HOST", "")
        smtp_user = os.getenv("SMTP_USER", "")
        smtp_pass = os.getenv("SMTP_PASS", "")
        if smtp_host and smtp_user and smtp_pass:
            msg = EmailMessage()
            msg["Subject"] = "[PCGD-XMC] Mã OTP ký xác thực dữ liệu"
            msg["From"] = smtp_user
            msg["To"] = clean_email
            msg.set_content(f"Mã OTP xác thực ký điện tử của bạn là: {otp}")
            with smtplib.SMTP_SSL(smtp_host, int(os.getenv("SMTP_PORT", "465"))) as server:
                server.login(smtp_user, smtp_pass)
                server.send_message(msg)
            return {"ok": True, "message": f"Đã gửi mã OTP tới {clean_email}"}

        return {"ok": True, "message": "Chưa cấu hình SMTP trên Cloud; dùng mã OTP thử nghiệm bên dưới.", "dev_otp": otp}
    finally:
        db.close()


@app.post("/api/otp/sign")
def sign_resident(
    request: Request,
    resident_id: int = Form(...),
    email: EmailStr = Form(...),
    otp_code: str = Form(...),
):
    user = get_current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Chưa đăng nhập")
    clean_email = str(email).strip().lower()
    db = SessionLocal()
    try:
        acc = db.query(UserAccount).filter(UserAccount.email == clean_email).first()
        if not acc or acc.otp_code != otp_code.strip():
            raise HTTPException(status_code=400, detail="Mã OTP không hợp lệ")
        r = db.query(Resident).filter(Resident.id == resident_id).first()
        if not r:
            raise HTTPException(status_code=404, detail="Không tìm thấy nhân khẩu")

        now_str = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S UTC")
        sig_hash = hashlib.sha256(f"{resident_id}|{clean_email}|{now_str}|{SECRET_KEY}".encode()).hexdigest()
        r.signed_by_email = clean_email
        r.signature_hash = sig_hash
        r.signed_at = now_str
        acc.otp_code = None
        db.commit()
        return {"ok": True, "message": f"Đã ký xác thực nhân khẩu #{resident_id}", "signature_hash": sig_hash}
    finally:
        db.close()


@app.post("/api/rollover")
def rollover_year(
    request: Request,
    from_year_label: str = Form("2026-2027"),
    to_year_label: str = Form("2027-2028"),
    to_year_num: int = Form(2027),
):
    user = get_current_user(request)
    if not user or user.get("role") != "ADMIN":
        raise HTTPException(status_code=403, detail="Chỉ tài khoản ADMIN mới được kế thừa & chuyển lớp năm học mới")

    db = SessionLocal()
    try:
        source_rows = db.query(Resident).filter(Resident.nam_hoc == from_year_label).all()
        if not source_rows:
            return {"ok": False, "message": f"Không có dữ liệu năm học {from_year_label} để kế thừa."}

        new_records = []
        for r in source_rows:
            lop = (r.ten_lop or "").strip()
            tn = (r.trinh_do_tn or "Chưa").strip()
            status = (r.trang_thai_hoc or "").strip()
            next_lop = lop
            next_tn = tn
            next_status = status

            # Sử dụng Regex để nhận diện chính xác số lớp
            match = re.search(r"\b(\d{1,2})\b", lop) or re.search(r"(\d{1,2})", lop)
            if match and status in {"Đang học", "Hoàn thành"}:
                cls_num = int(match.group(1))
                if 1 <= cls_num < 12:
                    next_lop = re.sub(r"\b" + str(cls_num) + r"\b", str(cls_num + 1), lop, count=1)
                    if next_lop == lop:
                        next_lop = lop.replace(str(cls_num), str(cls_num + 1), 1)
                    if cls_num == 5 and next_tn == "Chưa":
                        next_tn = "Tiểu học"
                    elif cls_num == 9 and next_tn in {"Chưa", "Tiểu học"}:
                        next_tn = "THCS"
                elif cls_num == 12:
                    next_status = "Hoàn thành"
                    if next_tn in {"Chưa", "Tiểu học", "THCS"}:
                        next_tn = "THPT"

            new_records.append(
                Resident(
                    nam_hoc=to_year_label,
                    ma_nhan_khau=r.ma_nhan_khau,
                    so_phieu=r.so_phieu,
                    to_dan_pho=r.to_dan_pho,
                    dia_chi=r.dia_chi,
                    chu_ho=r.chu_ho,
                    dien_thoai=r.dien_thoai,
                    dien_cu_tru=r.dien_cu_tru,
                    ho_ten=r.ho_ten,
                    quan_he=r.quan_he,
                    ngay_sinh=r.ngay_sinh,
                    nam_sinh=r.nam_sinh,
                    gioi_tinh=r.gioi_tinh,
                    dan_toc_ton_giao=r.dan_toc_ton_giao,
                    cccd=r.cccd,
                    nguoi_do_dau=r.nguoi_do_dau,
                    ten_lop=next_lop,
                    ten_truong=r.ten_truong,
                    trinh_do_tn=next_tn,
                    trang_thai_hoc=next_status,
                    tinh_trang_mu_chu=r.tinh_trang_mu_chu,
                    khuyet_tat=r.khuyet_tat,
                    bien_dong="",
                    ghi_chu=f"Kế thừa từ {from_year_label} (tuổi dự kiến {to_year_num - r.nam_sinh})",
                )
            )

        db.bulk_save_objects(new_records)
        db.commit()
        return {"ok": True, "created": len(new_records), "message": f"Đã kế thừa {len(new_records)} nhân khẩu sang {to_year_label}."}
    finally:
        db.close()


@app.get("/api/stats/nd20")
def get_stats_nd20(year: int = 2026, nam_hoc: str = "2026-2027"):
    db = SessionLocal()
    try:
        rows = db.query(Resident).filter(Resident.nam_hoc == nam_hoc).all()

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
                # Kiểm tra chính xác Lớp 1 (tránh đếm nhầm 10, 11, 12)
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

        def pct(a, b):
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
    finally:
        db.close()


@app.get("/api/export/nd20.xlsx")
def export_nd20_excel(year: int = 2026, nam_hoc: str = "2026-2027"):
    stats = get_stats_nd20(year=year, nam_hoc=nam_hoc)
    df = pd.DataFrame(stats["items"])
    df.columns = ["Mã điều", "Chỉ tiêu thống kê (NĐ 20/2014/NĐ-CP)", "Tổng số", "Số đạt", "Tỷ lệ (%)", "Mức chuẩn tham chiếu"]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="BaoCao_ND20")
    buf.seek(0)
    filename = f"BaoCao_ND20_{nam_hoc}_{year}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

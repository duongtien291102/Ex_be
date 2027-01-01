from fastapi import APIRouter, Depends, HTTPException, Query, status
from sqlalchemy.orm import Session

from app.database import get_db
from app.models import AuditLog, User
from app.schemas import (
    AuditLogOut,
    ChangePasswordRequest,
    LoginRequest,
    LoginResponse,
    UserCreateRequest,
    UserOut,
    UserUpdateRequest,
)
from app.services.auth_service import (
    create_access_token,
    get_current_user,
    hash_password,
    log_audit,
    require_admin,
    verify_password,
)

router = APIRouter(prefix="/api/auth", tags=["Auth & Admin Control"])


@router.post("/login", response_model=LoginResponse)
def login(payload: LoginRequest, db: Session = Depends(get_db)):
    username = payload.username.strip()
    user = db.query(User).filter(User.username == username).first()
    if not user or not verify_password(payload.password, user.password_hash):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Sai tên đăng nhập hoặc mật khẩu.",
        )
    if not user.is_active:
        raise HTTPException(
            status_code=status.HTTP_403_FORBIDDEN,
            detail="Tài khoản đã bị khóa. Liên hệ Admin tổng để mở lại.",
        )

    token = create_access_token(user)
    return LoginResponse(access_token=token, user=UserOut.model_validate(user))


@router.get("/me", response_model=UserOut)
def get_me(current_user: User = Depends(get_current_user)):
    return current_user


@router.post("/change-password")
def change_own_password(
    payload: ChangePasswordRequest,
    current_user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    if not verify_password(payload.current_password, current_user.password_hash):
        raise HTTPException(status_code=400, detail="Mật khẩu hiện tại không đúng.")
    current_user.password_hash = hash_password(payload.new_password)
    log_audit(db, current_user, "change_password", f"Tài khoản '{current_user.username}' tự đổi mật khẩu")
    db.commit()
    return {"updated": True}


@router.delete("/me")
def delete_own_account(
    current_user: User = Depends(get_current_user),
    db: Session = Depends(get_db),
):
    """Xóa/vô hiệu hóa tài khoản cá nhân theo quy định Apple App Store (Guideline 5.1.1(v)) và Google Play."""
    if current_user.role == "admin":
        active_admins = db.query(User).filter(User.role == "admin", User.is_active.is_(True)).count()
        if active_admins <= 1:
            raise HTTPException(
                status_code=400,
                detail="Không thể xóa tài khoản Admin tổng duy nhất của hệ thống.",
            )
    username = current_user.username
    log_audit(db, current_user, "delete_account", f"Người dùng '{username}' yêu cầu xóa tài khoản cá nhân")
    db.delete(current_user)
    db.commit()
    return {"deleted": True, "username": username}


@router.get("/users", response_model=list[UserOut])
def list_users(_admin: User = Depends(require_admin), db: Session = Depends(get_db)):
    return db.query(User).order_by(User.role.asc(), User.created_at.asc()).all()


@router.post("/users", response_model=UserOut, status_code=201)
def create_user(
    payload: UserCreateRequest,
    admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
    username = payload.username.strip()
    if db.query(User).filter(User.username == username).first():
        raise HTTPException(status_code=409, detail=f"Tên đăng nhập '{username}' đã tồn tại.")

    user = User(
        username=username,
        full_name=payload.full_name.strip(),
        role=payload.role,
        password_hash=hash_password(payload.password),
        is_active=True,
    )
    db.add(user)
    log_audit(db, admin, "create_user", f"Tạo tài khoản '{username}' (quyền: {payload.role})")
    db.commit()
    db.refresh(user)
    return user


@router.put("/users/{user_id}", response_model=UserOut)
def update_user(
    user_id: int,
    payload: UserUpdateRequest,
    admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
    user = db.query(User).filter(User.id == user_id).first()
    if not user:
        raise HTTPException(status_code=404, detail="Không tìm thấy tài khoản.")

    if user.id == admin.id and payload.is_active is False:
        raise HTTPException(status_code=400, detail="Không thể tự khóa tài khoản Admin đang đăng nhập.")
    if user.id == admin.id and payload.role == "staff":
        raise HTTPException(status_code=400, detail="Không thể tự hạ quyền tài khoản Admin đang đăng nhập.")

    changes: list[str] = []
    if payload.full_name is not None:
        user.full_name = payload.full_name.strip()
        changes.append(f"tên={user.full_name}")
    if payload.role is not None:
        user.role = payload.role
        changes.append(f"quyền={user.role}")
    if payload.is_active is not None:
        user.is_active = payload.is_active
        changes.append(f"hoạt động={user.is_active}")
    if payload.new_password:
        user.password_hash = hash_password(payload.new_password)
        changes.append("đổi mật khẩu")

    log_audit(db, admin, "update_user", f"Cập nhật tài khoản '{user.username}': {', '.join(changes)}")
    db.commit()
    db.refresh(user)
    return user


@router.get("/audit-logs", response_model=list[AuditLogOut])
def list_audit_logs(
    limit: int = Query(default=60, ge=1, le=200),
    _admin: User = Depends(require_admin),
    db: Session = Depends(get_db),
):
    return db.query(AuditLog).order_by(AuditLog.created_at.desc()).limit(limit).all()

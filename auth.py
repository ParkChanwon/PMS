import json
import os
import hashlib

BASE_PATH = r"U:\전산팀\PMS"
USERS_FILE = os.path.join(BASE_PATH, "users.json")
DATA_DIR = os.path.join(BASE_PATH, "data")
SIGN_DIR = os.path.join(BASE_PATH, "signatures")


def ensure_base_paths():
    if not os.path.exists(BASE_PATH):
        raise FileNotFoundError(f"NAS 경로를 찾을 수 없습니다: {BASE_PATH}")

    if not os.path.exists(USERS_FILE):
        raise FileNotFoundError(f"users.json 파일이 없습니다: {USERS_FILE}")

    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(SIGN_DIR, exist_ok=True)


def load_users():
    ensure_base_paths()
    with open(USERS_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_users(users: dict):
    ensure_base_paths()
    with open(USERS_FILE, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=2)


def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def authenticate_user(login_id: str, password: str):
    users = load_users()

    user = users.get(login_id)
    if not user:
        return None

    if user.get("password") != hash_password(password):
        return None

    return {
        "login_id": login_id,
        "name": user.get("name", ""),
        "role": user.get("role", ""),
        "sign_path": user.get("sign_path", ""),
        "must_change_password": user.get("must_change_password", False)
    }


def update_user_password(login_id: str, current_password: str, new_password: str):
    users = load_users()

    user = users.get(login_id)
    if not user:
        raise ValueError("사용자 정보를 찾을 수 없습니다.")

    if user.get("password") != hash_password(current_password):
        raise ValueError("현재 비밀번호가 틀립니다.")

    users[login_id]["password"] = hash_password(new_password)
    users[login_id]["must_change_password"] = False
    save_users(users)


def force_reset_user_password(target_login_id: str, new_temp_password: str = "1"):
    users = load_users()

    user = users.get(target_login_id)
    if not user:
        raise ValueError("초기화할 사용자 정보를 찾을 수 없습니다.")

    users[target_login_id]["password"] = hash_password(new_temp_password)
    users[target_login_id]["must_change_password"] = True
    save_users(users)


def update_user_sign_path(login_id: str, sign_path: str):
    users = load_users()

    user = users.get(login_id)
    if not user:
        raise ValueError("사용자 정보를 찾을 수 없습니다.")

    users[login_id]["sign_path"] = sign_path.strip()
    save_users(users)


def admin_update_user_sign_path(target_login_id: str, sign_path: str):
    users = load_users()

    user = users.get(target_login_id)
    if not user:
        raise ValueError("사용자 정보를 찾을 수 없습니다.")

    users[target_login_id]["sign_path"] = sign_path.strip()
    save_users(users)


def list_user_ids():
    users = load_users()
    return list(users.keys())
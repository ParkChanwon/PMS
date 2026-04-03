#json_store.py
import json
import os
from datetime import datetime
import time

BASE_PATH = r"U:\공유 폴더\PMS"
DATA_DIR = os.path.join(BASE_PATH, "data")


def ensure_data_dir():
    os.makedirs(DATA_DIR, exist_ok=True)


def get_document_path(document_id: str) -> str:
    ensure_data_dir()
    return os.path.join(DATA_DIR, f"{document_id}.json")


def get_now_str():

    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def get_today_str():
    return datetime.now().strftime("%Y-%m-%d")


def build_file_signature(file_path: str) -> dict:
    if not file_path or not os.path.exists(file_path):
        return {}

    stat = os.stat(file_path)
    return {
        "path": os.path.abspath(file_path),
        "size": stat.st_size,
        "mtime": int(stat.st_mtime),
    }

def save_document(data: dict):
    data["last_updated"] = get_now_str()
    data["status"] = get_status_from_signatures(data.get("signatures", {}))

    path = get_document_path(data["document_id"])
    tmp_path = path + ".tmp"
    lock_path = path + ".lock"

    wait_seconds = 5
    start = time.time()

    while os.path.exists(lock_path):
        if time.time() - start > wait_seconds:
            raise TimeoutError("다른 사용자가 문서를 저장 중입니다. 잠시 후 다시 시도하세요.")
        time.sleep(0.2)

    try:
        with open(lock_path, "w", encoding="utf-8") as lock_file:
            lock_file.write(get_now_str())

        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=4)

        os.replace(tmp_path, path)

    finally:
        if os.path.exists(lock_path):
            try:
                os.remove(lock_path)
            except Exception:
                pass

def is_same_file_signature(old_sig: dict, new_sig: dict) -> bool:
    if not old_sig or not new_sig:
        return False

    return (
        old_sig.get("path") == new_sig.get("path")
        and old_sig.get("size") == new_sig.get("size")
        and old_sig.get("mtime") == new_sig.get("mtime")
    )


def get_status_from_signatures(signatures: dict) -> str:
    if signatures.get("writer") and signatures.get("reviewer") and signatures.get("approver"):
        return "completed"
    if signatures.get("writer") and signatures.get("reviewer"):
        return "approval_pending"
    if signatures.get("writer"):
        return "review_pending"
    return "draft"


def get_completed_step(signatures: dict) -> int:
    step = 0
    if signatures.get("writer"):
        step = 1
    if signatures.get("reviewer"):
        step = 2
    if signatures.get("approver"):
        step = 3
    return step


def _default_document(document_id: str) -> dict:
    return {
        "document_id": document_id,
        "title_checked": False,
        "title_text": "",
        "pms_content": "",
        "pms_file_path": "",
        "pms_file_signature": {},
        "created_at": get_now_str(),
        "last_updated": None,
        "status": "draft",
        "revision": 1,
        "signatures": {
            "writer": None,
            "reviewer": None,
            "approver": None
        },
        "history": []
    }


def create_document_if_not_exists(document_id: str):
    path = get_document_path(document_id)
    if os.path.exists(path):
        return

    save_document(_default_document(document_id))


def load_document(document_id: str) -> dict:
    create_document_if_not_exists(document_id)
    path = get_document_path(document_id)

    if not os.path.exists(path):
        raise FileNotFoundError(f"문서 JSON이 없습니다: {path}")

    with open(path, "r", encoding="utf-8") as f:
        content = f.read().strip()

    if not content:
        return _default_document(document_id)

    data = json.loads(content)

    if "document_id" not in data:
        data["document_id"] = document_id
    if "title_checked" not in data:
        data["title_checked"] = False
    if "title_text" not in data:
        data["title_text"] = ""
    if "pms_content" not in data:
        data["pms_content"] = ""
    if "pms_file_path" not in data:
        data["pms_file_path"] = ""
    if "pms_file_signature" not in data:
        data["pms_file_signature"] = {}
    if "created_at" not in data:
        data["created_at"] = get_now_str()
    if "last_updated" not in data:
        data["last_updated"] = None
    if "revision" not in data:
        data["revision"] = 1
    if "history" not in data or not isinstance(data["history"], list):
        data["history"] = []
    if "signatures" not in data or not isinstance(data["signatures"], dict):
        data["signatures"] = {
            "writer": None,
            "reviewer": None,
            "approver": None
        }

    for role in ("writer", "reviewer", "approver"):
        if role not in data["signatures"]:
            data["signatures"][role] = None

    # 조회 시에는 저장하지 않고 상태만 메모리상에서 계산
    data["status"] = get_status_from_signatures(data.get("signatures", {}))
    return data


def set_title_checked(document_id: str, checked: bool, title_text: str = ""):
    doc = load_document(document_id)
    doc["title_checked"] = checked
    doc["title_text"] = title_text
    save_document(doc)
    return doc


def set_pms_content(document_id: str, pms_content: str):
    doc = load_document(document_id)
    doc["pms_content"] = pms_content
    save_document(doc)
    return doc


def set_pms_file_path(document_id: str, file_path: str):
    doc = load_document(document_id)
    doc["pms_file_path"] = file_path or ""
    doc["pms_file_signature"] = build_file_signature(file_path) if file_path else {}
    save_document(doc)
    return doc


def invalidate_signatures_for_content_change(document_id: str, reason: str = "본문 파일 변경"):
    doc = load_document(document_id)

    old_signatures = doc.get("signatures", {})
    had_any_signature = any(old_signatures.get(role) for role in ("writer", "reviewer", "approver"))

    if not had_any_signature:
        return doc

    doc["history"].append({
        "action": "invalidate_signatures",
        "reason": reason,
        "old_signatures": old_signatures,
        "saved_at": get_now_str()
    })

    doc["signatures"] = {
        "writer": None,
        "reviewer": None,
        "approver": None
    }
    doc["revision"] = doc.get("revision", 1) + 1
    save_document(doc)
    return doc

#서명 유지 + 파일 갱신
def update_pms_file_keep_signatures(document_id: str, file_path: str, reason: str = "본문 파일 변경(서명 유지)"):
    doc = load_document(document_id)

    old_path = doc.get("pms_file_path", "") or ""
    old_sig = doc.get("pms_file_signature", {}) or {}
    new_sig = build_file_signature(file_path) if file_path else {}

    changed = (
        os.path.abspath(file_path or "") != os.path.abspath(old_path or "")
        or not is_same_file_signature(old_sig, new_sig)
    )

    doc["pms_file_path"] = file_path or ""
    doc["pms_file_signature"] = new_sig

    if changed:
        doc["revision"] = doc.get("revision", 1) + 1

        if "history" not in doc or not isinstance(doc["history"], list):
            doc["history"] = []

        doc["history"].append({
            "action": "content_updated_keep_signatures",
            "reason": reason,
            "old_file_path": old_path,
            "new_file_path": file_path or "",
            "saved_at": get_now_str()
        })

    save_document(doc)
    return doc, changed

def add_signature(document_id: str, role: str, name: str, sign_path: str, signed_date: str = None):
    if role not in ("writer", "reviewer", "approver"):
        raise ValueError("role은 writer / reviewer / approver 중 하나여야 합니다.")

    now = datetime.now()

    if not signed_date:
        signed_date = now.strftime("%Y-%m-%d")

    doc = load_document(document_id)

    if role == "reviewer" and not doc["signatures"].get("writer"):
        raise ValueError("writer 서명이 먼저 있어야 reviewer 서명이 가능합니다.")

    if role == "approver" and not doc["signatures"].get("reviewer"):
        raise ValueError("reviewer 서명이 먼저 있어야 approver 서명이 가능합니다.")

    doc["signatures"][role] = {
        "name": name,
        "sign_path": sign_path,
        "date": signed_date,
        "datetime": now.strftime("%Y-%m-%d %H:%M:%S")
    }

    save_document(doc)
    return doc

def remove_signature(document_id: str, role: str):
    if role not in ("writer", "reviewer", "approver"):
        raise ValueError("role은 writer / reviewer / approver 중 하나여야 합니다.")

    doc = load_document(document_id)
    doc["signatures"][role] = None

    if role == "writer":
        doc["signatures"]["reviewer"] = None
        doc["signatures"]["approver"] = None
    elif role == "reviewer":
        doc["signatures"]["approver"] = None

    save_document(doc)
    return doc


def add_history(document_id: str, role: str, output_path: str):
    doc = load_document(document_id)
    step = get_completed_step(doc.get("signatures", {}))

    if "history" not in doc or not isinstance(doc["history"], list):
        doc["history"] = []

    doc["history"].append({
        "step": step,
        "role": role,
        "output_path": output_path,
        "saved_at": get_now_str()
    })
    save_document(doc)
    return doc



def list_documents():
    ensure_data_dir()
    result = []

    for filename in os.listdir(DATA_DIR):
        if not filename.lower().endswith(".json"):
            continue

        path = os.path.join(DATA_DIR, filename)
        try:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read().strip()
                if not content:
                    continue
                doc = json.loads(content)
                doc["status"] = get_status_from_signatures(doc.get("signatures", {}))
                result.append(doc)
        except Exception:
            continue

    result.sort(key=lambda x: x.get("last_updated") or "", reverse=True)
    return result

def list_all_history():
    ensure_data_dir()
    rows = []

    for filename in os.listdir(DATA_DIR):
        if not filename.lower().endswith(".json"):
            continue

        path = os.path.join(DATA_DIR, filename)
        try:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read().strip()
                if not content:
                    continue
                doc = json.loads(content)
        except Exception:
            continue

        document_id = doc.get("document_id", "")
        title_text = doc.get("title_text", "")
        history = doc.get("history", [])

        for item in history:
            rows.append({
                "document_id": document_id,
                "title_text": title_text,
                "saved_at": item.get("saved_at", ""),
                "step": item.get("step", ""),
                "role": item.get("role", ""),
                "action": item.get("action", ""),
                "reason": item.get("reason", ""),
                "output_path": item.get("output_path", "")
            })

    rows.sort(key=lambda x: x.get("saved_at", ""), reverse=True)
    return rows

def delete_document(document_id: str):
    path = get_document_path(document_id)

    if not os.path.exists(path):
        raise FileNotFoundError(f"삭제할 문서 JSON이 없습니다: {path}")

    os.remove(path)

import shutil

TRASH_DIR = os.path.join(BASE_PATH, "trash")
TRASH_DATA_DIR = os.path.join(TRASH_DIR, "data")
TRASH_OUTPUT_DIR = os.path.join(TRASH_DIR, "output")
DELETE_LOG_FILE = os.path.join(BASE_PATH, "delete_log.json")


def ensure_trash_dir():
    os.makedirs(TRASH_DATA_DIR, exist_ok=True)
    os.makedirs(TRASH_OUTPUT_DIR, exist_ok=True)


def _load_delete_logs():
    if not os.path.exists(DELETE_LOG_FILE):
        return []

    try:
        with open(DELETE_LOG_FILE, "r", encoding="utf-8") as f:
            content = f.read().strip()
            if not content:
                return []
            return json.loads(content)
    except Exception:
        return []


def _save_delete_logs(rows):
    with open(DELETE_LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False, indent=4)


def add_delete_log(document_id: str, title_text: str, deleted_by: str, json_trash_path: str, output_trash_path: str):
    rows = _load_delete_logs()
    rows.append({
        "document_id": document_id,
        "title_text": title_text,
        "deleted_by": deleted_by,
        "deleted_at": get_now_str(),
        "json_trash_path": json_trash_path,
        "output_trash_path": output_trash_path
    })
    _save_delete_logs(rows)


def move_document_json_to_trash(document_id: str) -> str:
    ensure_trash_dir()

    src_path = get_document_path(document_id)
    if not os.path.exists(src_path):
        raise FileNotFoundError(f"이동할 문서 JSON이 없습니다: {src_path}")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst_path = os.path.join(TRASH_DATA_DIR, f"{document_id}_{timestamp}.json")

    shutil.move(src_path, dst_path)
    return dst_path
import sys
import os
import json
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime
import shutil
from auth import force_reset_user_password, update_user_sign_path, list_user_ids, update_user_password
# from login_dialog import LoginDialog
from pypdf import PageObject, Transformation
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtWidgets import (
    QApplication, QWidget, QLabel, QLineEdit, QPushButton, QVBoxLayout,
    QHBoxLayout, QMessageBox, QFileDialog, QTextEdit, QCheckBox, QComboBox,
    QTableWidget, QTableWidgetItem, QHeaderView, QDialog, QFormLayout,QInputDialog
)
from pypdf import PdfReader, PdfWriter
from json_store import (
    create_document_if_not_exists,
    set_title_checked,
    set_pms_content,
    set_pms_file_path,
    add_signature,
    load_document,
    list_documents,
    add_history,
    build_file_signature,
    is_same_file_signature,
    #invalidate_signatures_for_content_change, 이거하면 서명 초기화 됨
    update_pms_file_keep_signatures, #이거하면 파일 초기화 안됨
    list_all_history,
    save_document,
    delete_document,
    move_document_json_to_trash,
    add_delete_log
)
BASE_PATH = r"U:\공유 폴더\PMS"
OUTPUT_DIR = os.path.join(BASE_PATH, "output")
if not os.path.exists(BASE_PATH):
    raise Exception(f"클라우드 연결 안됨: {BASE_PATH}")

os.makedirs(OUTPUT_DIR, exist_ok=True)
from word_writer import generate_cover_from_json
#관리자 비밀번호인데 일단 나중에 수정할 예정이고, 이름도 나중에 승인자 상무들로 바꿀거임
#name 필드랑 sign_path 바꾸면 이름 및 사인 자동 서명 가능
ADMIN_SELECT_PASSWORD = "choi990#123"
ROLE_USER_MAP = {
    "writer": {
        "login_id": "w",
        "name": "석미경",
        "role": "writer",
        "sign_path": r"U:\공유 폴더\PMS\signatures\writer.png",
        "must_change_password": False
    },
    "reviewer": {
        "login_id": "r",
        "name": "김성중",
        "role": "reviewer",
        "sign_path": r"U:\공유 폴더\PMS\signatures\writer.png",
        "must_change_password": False
    },
    "approver": {
        "login_id": "a",
        "name": "김영민",
        "role": "approver",
        "sign_path": r"U:\공유 폴더\PMS\signatures\writer.png",
        "must_change_password": False
    },
    "admin": {
        "login_id": "admin",
        "name": "관리자",
        "role": "admin",
        "sign_path": "",
        "must_change_password": False
    }


}
class RoleSelectDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("사용자 선택")
        self.resize(350, 220)

        self.selected_user = None
        # self.admin_password = "1234"   # 나중에 별도 설정값/파일로 분리 가능

        layout = QVBoxLayout()
        layout.addWidget(QLabel("사용할 역할을 선택하세요."))

        for role in ["writer", "reviewer", "approver", "admin"]:
            btn = QPushButton(role)
            btn.setMinimumHeight(40)
            btn.clicked.connect(lambda _, r=role: self.select_role(r))
            layout.addWidget(btn)

        self.setLayout(layout)

    def select_role(self, role):
        if role == "admin":
            password, ok = QInputDialog.getText(
                self,
                "관리자 인증",
                "관리자 비밀번호 입력:",
                QLineEdit.Password
            )

            if not ok:
                return

            if password != ADMIN_SELECT_PASSWORD:
                QMessageBox.critical(self, "실패", "관리자 비밀번호가 올바르지 않습니다.")
                return

        self.selected_user = ROLE_USER_MAP.get(role)
        self.accept()
#공유폴더가 안보여서 해보는거임
def get_company_share_base():
    """
    회사 공용 드라이브 시작 경로 반환
    우선순위:
    1) U: 드라이브
    2) Z: 드라이브
    3) 실제 UNC 경로
    4) 내 문서
    """
    candidates = [
        r"U:\\",
        r"Z:\\",
        r"\\\\192.168.2.10\\경영기획본부",
    ]

    for path in candidates:
        try:
            if os.path.exists(path):
                return path
        except Exception:
            pass

    return os.path.expanduser("~/Documents")


def get_safe_start_dir(*subfolders):
    """
    base/subfolders 경로가 존재하면 그 경로 반환
    없으면 base 반환
    그것도 없으면 내 문서 반환
    """
    base = get_company_share_base()

    if subfolders:
        candidate = os.path.join(base, *subfolders)
        try:
            if os.path.exists(candidate):
                return candidate
        except Exception:
            pass

    try:
        if os.path.exists(base):
            return base
    except Exception:
        pass

    return os.path.expanduser("~/Documents")
#############공유폴더가 안보여서 해보는거임



class NewPMSDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("새 PMS 작성")
        self.resize(650, 500)

        layout = QVBoxLayout()
        form = QFormLayout()

        self.doc_id_edit = QLineEdit()
        self.doc_id_edit.setText("PSUR_001")
        form.addRow("문서번호", self.doc_id_edit)

        self.title_check = QCheckBox("표지 제목 체크")
        self.title_check.setChecked(True)
        form.addRow("", self.title_check)

        self.title_edit = QLineEdit()
        self.title_edit.setText("PSUR 정기보고서")
        form.addRow("제목", self.title_edit)

        self.pms_edit = QTextEdit()
        self.pms_edit.setPlaceholderText("필요 시 참고용 메모를 입력하세요.")
        form.addRow("PMS 메모(선택)", self.pms_edit)

        layout.addLayout(form)

        file_layout = QHBoxLayout()
        file_layout.addWidget(QLabel("PMS 파일"))

        self.pms_file_edit = QLineEdit()
        self.pms_file_edit.setPlaceholderText("PMS 파일(.docx 또는 .pdf) 경로")
        file_layout.addWidget(self.pms_file_edit)

        parent_layout = QHBoxLayout()
        parent_layout.addWidget(QLabel("상위 폴더"))

        self.parent_folder_input = QLineEdit()
        self.parent_folder_input.setPlaceholderText("상위 폴더를 선택하거나 새로 만드세요")
        parent_layout.addWidget(self.parent_folder_input)

        self.btn_select_parent = QPushButton("기존 폴더 선택")
        self.btn_select_parent.clicked.connect(self.select_parent_folder)
        parent_layout.addWidget(self.btn_select_parent)

        self.btn_create_parent = QPushButton("새 폴더 만들기")
        self.btn_create_parent.clicked.connect(self.create_parent_folder)
        parent_layout.addWidget(self.btn_create_parent)

        layout.addLayout(parent_layout)

        self.btn_browse_pms = QPushButton("PMS 파일 선택")
        self.btn_browse_pms.clicked.connect(self.browse_pms_file)
        file_layout.addWidget(self.btn_browse_pms)

        layout.addLayout(file_layout)

        btn_layout = QHBoxLayout()
        self.btn_ok = QPushButton("저장")
        self.btn_cancel = QPushButton("취소")

        self.btn_ok.clicked.connect(self.accept)
        self.btn_cancel.clicked.connect(self.reject)

        btn_layout.addWidget(self.btn_ok)
        btn_layout.addWidget(self.btn_cancel)
        layout.addLayout(btn_layout)

        self.setLayout(layout)
    # 공유폴더가 안보여서 해보는거임
    # def browse_pms_file(self):
    #     file_path, _ = QFileDialog.getOpenFileName(
    #         self,
    #         "PMS 파일 선택",
    #         "",
    #         "Document Files (*.docx *.pdf)"
    #     )
    #     if file_path:
    #         self.pms_file_edit.setText(file_path)

    #기존 폴더 선택 함수
    def select_parent_folder(self):
        base_output = OUTPUT_DIR
        os.makedirs(base_output, exist_ok=True)

        folder = QFileDialog.getExistingDirectory(
            self,
            "상위 폴더 선택",
            base_output
        )

        if folder:
            self.parent_folder_input.setText(folder)

    #새 폴더 만들기
    def create_parent_folder(self):
        base_output = OUTPUT_DIR
        os.makedirs(base_output, exist_ok=True)
        folder_name, ok = QInputDialog.getText(
            self,
            "새 상위 폴더 만들기",
            "새 폴더명 입력:"
        )

        if not ok or not folder_name.strip():
            return

        folder_name = folder_name.strip()
        parent_folder = os.path.join(base_output, folder_name)

        try:
            os.makedirs(parent_folder, exist_ok=True)
            self.parent_folder_input.setText(parent_folder)
            QMessageBox.information(self, "완료", f"폴더가 준비되었습니다.\n{parent_folder}")
        except Exception as e:
            QMessageBox.warning(self, "오류", f"폴더 생성 실패:\n{e}")

    #문서번호 폴더 생성
    def get_document_folder(self, doc_no: str, parent_folder: str) -> str:
        doc_no = doc_no.strip()
        parent_folder = parent_folder.strip()

        if not doc_no:
            raise ValueError("문서번호가 비어 있습니다.")

        if not parent_folder:
            raise ValueError("상위 폴더가 선택되지 않았습니다.")

        month_folder = datetime.now().strftime("%Y-%m")

        month_path = os.path.join(parent_folder, month_folder)
        os.makedirs(month_path, exist_ok=True)

        doc_folder = os.path.join(month_path, doc_no)
        os.makedirs(doc_folder, exist_ok=True)

        return doc_folder



    def browse_pms_file(self):
        current_path = self.pms_file_edit.text().strip()

        if current_path and os.path.exists(current_path):
            start_dir = os.path.dirname(current_path)
        else:
            start_dir = get_safe_start_dir()

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "PMS 파일 선택",
            start_dir,
            "Document Files (*.docx *.pdf);;All Files (*.*)"
        )
        if file_path:
            self.pms_file_edit.setText(os.path.normpath(file_path))

    def get_data(self):
        document_id = self.doc_id_edit.text().strip()
        parent_folder = self.parent_folder_input.text().strip()

        if not document_id:
            raise ValueError("문서번호를 입력하세요.")

        if not parent_folder:
            raise ValueError("상위 폴더를 선택하거나 생성하세요.")

        doc_folder = self.get_document_folder(document_id, parent_folder)

        return {
            "document_id": document_id,
            "title_checked": self.title_check.isChecked(),
            "title_text": self.title_edit.text().strip(),
            "pms_content": self.pms_edit.toPlainText().strip(),
            "pms_file_path": self.pms_file_edit.text().strip(),
            "parent_folder": parent_folder,
            "doc_folder": doc_folder
        }
class AdminHistoryDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("관리자 전체 로그 / 이력")
        self.resize(1100, 650)

        layout = QVBoxLayout()

        self.table = QTableWidget()
        self.table.setColumnCount(8)
        self.table.setHorizontalHeaderLabels([
            "저장시각", "문서번호", "제목", "구분", "단계", "역할", "사유", "출력파일"
        ])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)

        layout.addWidget(self.table)

        btn_layout = QHBoxLayout()
        self.btn_refresh = QPushButton("새로고침")
        self.btn_refresh.clicked.connect(self.load_history)
        btn_layout.addWidget(self.btn_refresh)

        self.btn_close = QPushButton("닫기")
        self.btn_close.clicked.connect(self.close)
        btn_layout.addWidget(self.btn_close)

        layout.addLayout(btn_layout)
        self.setLayout(layout)

        self.load_history()

    def load_history(self):
        rows = list_all_history()
        self.table.setRowCount(len(rows))

        for row_idx, item in enumerate(rows):
            action = item.get("action", "")
            role = item.get("role", "")
            step = str(item.get("step", "") or "")
            reason = item.get("reason", "")
            output_path = item.get("output_path", "")

            if action == "invalidate_signatures":
                category = "서명초기화"
            elif output_path:
                category = "합본생성"
            else:
                category = "기타"

            self.table.setItem(row_idx, 0, QTableWidgetItem(item.get("saved_at", "")))
            self.table.setItem(row_idx, 1, QTableWidgetItem(item.get("document_id", "")))
            self.table.setItem(row_idx, 2, QTableWidgetItem(item.get("title_text", "")))
            self.table.setItem(row_idx, 3, QTableWidgetItem(category))
            self.table.setItem(row_idx, 4, QTableWidgetItem(step))
            self.table.setItem(row_idx, 5, QTableWidgetItem(role))
            self.table.setItem(row_idx, 6, QTableWidgetItem(reason))
            self.table.setItem(row_idx, 7, QTableWidgetItem(output_path))

class PMSViewDialog(QDialog):
    def __init__(self, document_data: dict, parent=None):
        super().__init__(parent)
        self.parent_app = parent
        self.document_data = document_data
        self.document_id = document_data.get("document_id", "")

        self.setWindowTitle(f"PMS 보기 - {self.document_id}")
        self.resize(850, 600)

        layout = QVBoxLayout()

        layout.addWidget(QLabel(f"문서번호: {self.document_id}"))
        layout.addWidget(QLabel(f"제목: {document_data.get('title_text', '')}"))
        layout.addWidget(QLabel(f"상태: {document_data.get('status', '')}"))

        layout.addWidget(QLabel("PMS 파일"))

        file_layout = QHBoxLayout()

        self.file_edit = QLineEdit()
        self.file_edit.setText(document_data.get("pms_file_path", ""))
        file_layout.addWidget(self.file_edit)

        self.btn_browse = QPushButton("파일 선택")
        self.btn_browse.clicked.connect(self.browse_word_file)
        file_layout.addWidget(self.btn_browse)

        self.btn_save = QPushButton("경로 저장")
        self.btn_save.clicked.connect(self.save_word_file_path)
        file_layout.addWidget(self.btn_save)

        self.btn_open = QPushButton("열기")
        self.btn_open.clicked.connect(self.open_word_file)
        file_layout.addWidget(self.btn_open)

        layout.addLayout(file_layout)

        layout.addWidget(QLabel("PMS 메모"))
        self.pms_text = QTextEdit()
        self.pms_text.setReadOnly(True)
        self.pms_text.setPlainText(document_data.get("pms_content", ""))
        layout.addWidget(self.pms_text)

        signs = document_data.get("signatures", {})
        sign_summary = QTextEdit()
        sign_summary.setReadOnly(True)

        lines = []
        for role in ["writer", "reviewer", "approver"]:
            info = signs.get(role)
            if info:
                lines.append(f"{role}: {info.get('name', '')} / {info.get('date', '')}")
            else:
                lines.append(f"{role}: 미서명")

        sign_summary.setPlainText("\n".join(lines))
        layout.addWidget(QLabel("서명 상태"))
        layout.addWidget(sign_summary)

        self.setLayout(layout)

        #지금은 완료 상태 문서는 수정이 안됨, 변경 불가임
        # is_completed = document_data.get("status") == "completed"
        # self.btn_save.setEnabled(not is_completed)
        # self.btn_browse.setEnabled(not is_completed)
        # 완료 문서도 본문 파일 수정 가능하게
        self.btn_save.setEnabled(True)
        self.btn_browse.setEnabled(True)

    # 공유폴더가 안보여서 해보는거임
    # def browse_word_file(self):
    #     file_path, _ = QFileDialog.getOpenFileName(
    #         self,
    #         "PMS 파일 선택",
    #         "",
    #         "Document Files (*.docx *.pdf)"
    #     )
    #     if file_path:
    #         self.file_edit.setText(file_path)
    def browse_word_file(self):
        current_path = self.file_edit.text().strip()

        if current_path and os.path.exists(current_path):
            start_dir = os.path.dirname(current_path)
        else:
            start_dir = get_safe_start_dir()

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "PMS 파일 선택",
            start_dir,
            "Document Files (*.docx *.pdf);;All Files (*.*)"
        )
        if file_path:
            self.file_edit.setText(os.path.normpath(file_path))
    #파일 수정 시 서명 초기화 버전
    # def save_word_file_path(self):
    #     file_path = self.file_edit.text().strip()
    #
    #     if not self.document_id:
    #         QMessageBox.critical(self, "오류", "문서번호가 없습니다.")
    #         return
    #
    #     doc = load_document(self.document_id)
    #     if doc.get("status") == "completed":
    #         QMessageBox.warning(self, "안내", "완료 상태의 문서는 수정할 수 없습니다.")
    #         return
    #
    #     if not file_path:
    #         QMessageBox.warning(self, "안내", "저장할 파일 경로가 비어 있습니다.")
    #         return
    #
    #     if not os.path.exists(file_path):
    #         QMessageBox.critical(self, "오류", f"파일이 존재하지 않습니다.\n{file_path}")
    #         return
    #
    #     try:
    #         old_doc = load_document(self.document_id)
    #         old_sig = old_doc.get("pms_file_signature", {})
    #         new_sig = build_file_signature(file_path)
    #
    #         changed = (
    #             os.path.abspath(file_path) != os.path.abspath(old_doc.get("pms_file_path", "") or "")
    #             or not is_same_file_signature(old_sig, new_sig)
    #         )
    #
    #         set_pms_file_path(self.document_id, file_path)
    #
    #         if changed and any(old_doc.get("signatures", {}).get(r) for r in ("writer", "reviewer", "approver")):
    #             invalidate_signatures_for_content_change(self.document_id, "본문 파일 변경")
    #             if self.parent_app:
    #                 self.parent_app.cleanup_generated_outputs(self.document_id)
    #             QMessageBox.information(
    #                 self,
    #                 "완료",
    #                 "PMS 파일이 변경되어 기존 서명이 초기화되었습니다.\nwriter부터 다시 진행해주세요."
    #             )
    #         else:
    #             QMessageBox.information(self, "완료", "PMS 파일 경로가 저장되었습니다.")
    #
    #         if self.parent_app:
    #             self.parent_app.refresh_table()
    #             if self.parent_app.selected_document_id == self.document_id:
    #                 self.parent_app.load_detail(self.document_id)
    #
    #         self.document_data = load_document(self.document_id)
    #
    #     except Exception as e:
    #         QMessageBox.critical(self, "오류", str(e))

    #파일 바뀌어도 서명 유지, 산출물만 삭제 + 최신 본문 기준으로 생성
    def save_word_file_path(self):
        file_path = self.file_edit.text().strip()

        if self.parent_app and self.parent_app.current_user.get("role") != "writer":
            QMessageBox.warning(self, "권한 없음", "본문 파일 수정은 writer만 가능합니다.")
            return

        if not self.document_id:
            QMessageBox.critical(self, "오류", "문서번호가 없습니다.")
            return

        if not file_path:
            QMessageBox.warning(self, "안내", "저장할 파일 경로가 비어 있습니다.")
            return

        if not os.path.exists(file_path):
            QMessageBox.critical(self, "오류", f"파일이 존재하지 않습니다.\n{file_path}")
            return

        try:
            doc_before = load_document(self.document_id)
            old_sig = doc_before.get("pms_file_signature", {})
            new_sig = build_file_signature(file_path)

            changed = (
                    os.path.abspath(file_path) != os.path.abspath(doc_before.get("pms_file_path", "") or "")
                    or not is_same_file_signature(old_sig, new_sig)
            )

            updated_doc, changed = update_pms_file_keep_signatures(
                self.document_id,
                file_path,
                reason="본문 파일 변경(서명 유지)"
            )
            # 기존 생성 산출물 제거 → 다음 열기 시 최신 원본 기준으로 재생성
            if changed:
                if self.parent_app:
                    self.parent_app.cleanup_generated_outputs(self.document_id)

                QMessageBox.information(
                    self,
                    "완료",
                    "PMS 파일이 변경되었습니다.\n"
                    "기존 서명은 유지되며, 1차/2차/최종 PDF는 다음 생성 시 최신 본문으로 다시 만들어집니다."
                )
            else:
                QMessageBox.information(self, "완료", "PMS 파일 경로가 저장되었습니다.")

            if self.parent_app:
                QTimer.singleShot(0, lambda: self.parent_app.refresh_table(force=False))
                if self.parent_app.selected_document_id == self.document_id:
                    QTimer.singleShot(0, lambda: self.parent_app.load_detail(self.document_id))

            self.document_data = updated_doc

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))



    def open_word_file(self):
        file_path = self.file_edit.text().strip()

        if not file_path:
            QMessageBox.warning(self, "안내", "등록된 PMS 파일이 없습니다.")
            return

        if not os.path.exists(file_path):
            QMessageBox.critical(self, "오류", f"파일이 존재하지 않습니다.\n{file_path}")
            return

        try:
            os.startfile(file_path)
        except Exception as e:
            QMessageBox.critical(self, "오류", f"파일 열기 실패:\n{e}")


class PMSSignListApp(QWidget):
    def __init__(self, current_user):
        super().__init__()
        QTimer.singleShot(100, self.init_word)
        self.current_user = current_user
        self.word_app = None
        self.setWindowTitle("PMS 서명 관리 시스템")
        self.resize(1250, 800)

        self.template_path = os.path.join("templates", "PSUR_표지.docx")
        self.output_dir = OUTPUT_DIR
        self.base_path = BASE_PATH

        self.selected_document_id = None
        self.selected_sign_path = current_user.get("sign_path", "")

        # 스마트 refresh용 캐시
        self.doc_cache = {}
        self.last_search_keyword = ""
        self.last_status_value = "전체"

        self.search_debounce_timer = QTimer(self)
        self.search_debounce_timer.setSingleShot(True)
        self.search_debounce_timer.timeout.connect(lambda: self.refresh_table(force=True))

        self.init_ui()
        self.apply_user_session()
        self.refresh_table(force=True)

    def admin_delete_document(self):
        try:
            if self.current_user.get("role") != "admin":
                raise ValueError("관리자만 문서를 삭제할 수 있습니다.")

            if not self.selected_document_id:
                raise ValueError("먼저 삭제할 문서를 선택하세요.")

            # 관리자 비밀번호 재확인
            password, ok = QInputDialog.getText(
                self,
                "관리자 확인",
                "관리자 비밀번호를 다시 입력하세요:",
                QLineEdit.Password
            )
            if not ok:
                return

            if password != ADMIN_SELECT_PASSWORD:
                raise ValueError("관리자 비밀번호가 올바르지 않습니다.")

            document_id = self.selected_document_id
            doc = load_document(document_id)

            title_text = doc.get("title_text", "")
            doc_folder = (doc.get("doc_folder") or "").strip()

            reply = QMessageBox.question(
                self,
                "문서 삭제 확인",
                f"정말 삭제하시겠습니까?\n\n"
                f"문서번호: {document_id}\n"
                f"제목: {title_text}\n\n"
                f"삭제하지 않고 trash 폴더로 이동합니다.",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No
            )

            if reply != QMessageBox.Yes:
                return

            # 1) JSON -> trash 이동
            json_trash_path = move_document_json_to_trash(document_id)

            # 2) output 산출물 폴더 -> trash 이동
            output_trash_path = ""
            trash_output_root = os.path.join(self.base_path, "trash", "output")
            os.makedirs(trash_output_root, exist_ok=True)

            target_output_folder = ""
            if doc_folder and os.path.exists(doc_folder):
                target_output_folder = doc_folder
            else:
                fallback_folder = os.path.join(self.output_dir, document_id)
                if os.path.exists(fallback_folder):
                    target_output_folder = fallback_folder

            if target_output_folder:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                folder_name = f"{document_id}_{timestamp}"
                output_trash_path = os.path.join(trash_output_root, folder_name)

                os.makedirs(trash_output_root, exist_ok=True)
                shutil.move(target_output_folder, output_trash_path)

            # 3) 삭제 로그 남기기
            admin_name = self.current_user.get("name", "admin")
            add_delete_log(
                document_id=document_id,
                title_text=title_text,
                deleted_by=admin_name,
                json_trash_path=json_trash_path,
                output_trash_path=output_trash_path
            )

            self.selected_document_id = None
            self.detail_text.clear()
            self.update_action_buttons(None)
            self.refresh_table(force=True)

            QMessageBox.information(
                self,
                "완료",
                f"{document_id} 문서를 trash로 이동했습니다.\n"
                f"삭제 로그도 기록되었습니다."
            )

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))

    def open_admin_history(self):
        if self.current_user.get("role") != "admin":
            QMessageBox.warning(self, "권한 없음", "관리자만 전체 로그를 볼 수 있습니다.")
            return

        dlg = AdminHistoryDialog(self)
        dlg.exec_()

    def init_word(self): #word 초기화 함수
        if self.word_app is None:
            import win32com.client
            self.word_app = win32com.client.Dispatch("Word.Application")
            self.word_app.Visible = False
            self.word_app.DisplayAlerts = 0

    def get_doc_folder(self, document_id):
        doc = load_document(document_id)
        folder = (doc.get("doc_folder") or "").strip()

        if folder:
            os.makedirs(folder, exist_ok=True)
            return folder

        # 예전 문서 호환용 fallback
        fallback = os.path.join(self.output_dir, document_id)
        os.makedirs(fallback, exist_ok=True)
        return fallback

    def on_search_edited(self):
        # 검색 중에는 자동 새로고침 잠시 멈춤
        if self.refresh_timer.isActive():
            self.refresh_timer.stop()

        # 기존 예약 취소 후 300ms 뒤에만 검색 반영
        self.search_debounce_timer.stop()
        self.search_debounce_timer.start(300)

        # 자동 새로고침은 2초 뒤 재개
        QTimer.singleShot(2000, self.resume_auto_refresh)

    def on_filter_changed(self):
        self.refresh_table(force=True)

    def resume_auto_refresh(self):
        if not self.refresh_timer.isActive():
            self.refresh_timer.start(5000)

    def auto_refresh_table(self):
        if self.search_edit.hasFocus():
            return

        self.refresh_table(force=False)

    def build_doc_fingerprint(self, doc):
        return (
            doc.get("document_id", ""),
            doc.get("title_text", ""),
            doc.get("status", ""),
            doc.get("last_updated", ""),
            json.dumps(doc.get("signatures", {}), ensure_ascii=False, sort_keys=True)
        )

    def get_stage_docx_path(self, document_id, stage_role):
        base_dir = self.get_doc_folder(document_id)

        stage_map = {
            "writer": "1차",
            "reviewer": "2차",
            "approver": "최종",
        }
        stage_name = stage_map.get(stage_role, "draft")
        return os.path.join(base_dir, f"{document_id}_{stage_name}.docx")

    def get_stage_pdf_path(self, document_id, stage_role):
        base_dir = self.get_doc_folder(document_id)

        stage_map = {
            "writer": "1차",
            "reviewer": "2차",
            "approver": "최종",
        }
        stage_name = stage_map.get(stage_role, "draft")
        return os.path.join(base_dir, f"{document_id}_{stage_name}.pdf")

    def copy_source_to_stage_docx(self, source_path, stage_docx_path):
        if not os.path.exists(source_path):
            raise FileNotFoundError(f"원본 PMS 파일이 없습니다.\n{source_path}")

        ext = os.path.splitext(source_path)[1].lower()
        if ext != ".docx":
            raise ValueError("기존 표지에 서명 삽입 방식은 현재 .docx 파일만 지원합니다.")

        os.makedirs(os.path.dirname(stage_docx_path), exist_ok=True)
        shutil.copy2(source_path, stage_docx_path)

    def fill_sign_cell(self, table, row_name, row_sign, row_date, col, name, sign_path, date_text):
        # 이름
        name_cell = table.cell(row_name, col)
        name_cell.text = ""
        p = name_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run(name)

        # 서명
        sign_cell = table.cell(row_sign, col)
        sign_cell.text = ""
        p = sign_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(sign_path, width=Inches(1.0))

        # 날짜 일단 주석처리해놓고 나중에 바꾸자
        date_cell = table.cell(row_date, col)
        date_cell.text = ""
        p = date_cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run(date_text)

    def apply_signatures_to_existing_cover(self, source_docx_path, output_docx_path, document_data, stage_role):

        self.copy_source_to_stage_docx(source_docx_path, output_docx_path)

        doc = Document(output_docx_path)

        if not doc.tables:
            raise ValueError("표 없음")

        table = doc.tables[0]
        signs = document_data.get("signatures", {})

        stage_order = {
            "writer": ["writer"],
            "reviewer": ["writer", "reviewer"],
            "approver": ["writer", "reviewer", "approver"],
        }

        allowed_roles = stage_order.get(stage_role, [])

        sign_layout = {
            "writer": {"col": 1, "row_name": 2, "row_sign": 3, "row_date": 4},
            "reviewer": {"col": 2, "row_name": 2, "row_sign": 3, "row_date": 4},
            "approver": {"col": 3, "row_name": 2, "row_sign": 3, "row_date": 4},
        }

        for role in allowed_roles:
            info = signs.get(role)
            if not info:
                continue

            sign_path = os.path.normpath((info.get("sign_path") or "").strip())

            if not os.path.exists(sign_path):
                raise FileNotFoundError(f"{role} 서명 없음")

            layout = sign_layout[role]

            self.fill_sign_cell(
                table,
                layout["row_name"],
                layout["row_sign"],
                layout["row_date"],
                layout["col"],
                info.get("name", ""),
                sign_path,
                info.get("date", datetime.now().strftime("%Y-%m-%d"))
            )

        doc.save(output_docx_path)

    def generate_stage_signed_document(self, document_id, stage_role):
        document_data = load_document(document_id)
        signs = document_data.get("signatures", {})

        if stage_role == "writer" and not signs.get("writer"):
            raise ValueError("1차 문서는 writer 서명 후 생성할 수 있습니다.")

        if stage_role == "reviewer" and not (signs.get("writer") and signs.get("reviewer")):
            raise ValueError("2차 문서는 reviewer 서명까지 완료되어야 생성할 수 있습니다.")

        if stage_role == "approver" and not (
            signs.get("writer") and signs.get("reviewer") and signs.get("approver")
        ):
            raise ValueError("최종 문서는 approver 서명까지 완료되어야 생성할 수 있습니다.")

        source_path = document_data.get("pms_file_path", "")
        if not source_path:
            raise ValueError("등록된 PMS 원본 파일이 없습니다.")

        ext = os.path.splitext(source_path)[1].lower()
        if ext != ".docx":
            raise ValueError("현재 방식은 .docx PMS 파일만 지원합니다. PDF는 기존 표지에 직접 서명 삽입이 어렵습니다.")

        stage_docx_path = self.get_stage_docx_path(document_id, stage_role)
        stage_pdf_path = self.get_stage_pdf_path(document_id, stage_role)

        if os.path.exists(stage_pdf_path):
            return stage_docx_path, stage_pdf_path

        self.apply_signatures_to_existing_cover(
            source_docx_path=source_path,
            output_docx_path=stage_docx_path,
            document_data=document_data,
            stage_role=stage_role
        )

        self.convert_docx_to_pdf_without_markup(stage_docx_path, stage_pdf_path)

        if not os.path.exists(stage_pdf_path):
            raise RuntimeError("단계별 PDF 생성 실패")

        add_history(document_id, stage_role, stage_pdf_path)

        return stage_docx_path, stage_pdf_path

    def is_my_visible_document(self, doc):
        role = self.current_user.get("role", "")
        signs = doc.get("signatures", {})
        status = doc.get("status", "")
        status_filter = self.status_filter.currentText()

        # 관리자 = 모든 문서 조회 가능
        if role == "admin":
            if status_filter == "전체":
                return True
            return status == status_filter

        # writer → 모든 문서 보되 필터 적용
        if role == "writer":
            if status_filter == "완료 문서":
                return status == "completed" and bool(signs.get("writer"))
            return True

        # reviewer
        if role == "reviewer":
            if status_filter == "완료 문서":
                return status == "completed" and bool(signs.get("reviewer"))

            # 처리할 문서
            return bool(signs.get("writer")) and not signs.get("reviewer")

        # approver
        if role == "approver":
            if status_filter == "완료 문서":
                return status == "completed" and bool(signs.get("approver"))

            return (
                    bool(signs.get("writer")) and
                    bool(signs.get("reviewer")) and
                    not signs.get("approver")
            )

        return False

    def apply_user_session(self):
        role = self.current_user.get("role", "")
        name = self.current_user.get("name", "")
        sign_path = self.current_user.get("sign_path", "")

        self.user_label.setText(
            f"현재 사용자: {self.current_user.get('name', '')} ({role})"
        )

        # 관리자만 JSON 보기 가능
        self.btn_json.setVisible(role == "admin")
        self.btn_json.setEnabled(role == "admin")
        self.btn_delete_doc.setVisible(role == "admin")
        self.btn_delete_doc.setEnabled(role == "admin")
        #관리자만 로그 이력 보기
        self.btn_admin_history.setVisible(role == "admin")
        self.btn_admin_history.setEnabled(role == "admin")
        #관리자만 비밀번호, 서명 경로 관리 가능
        self.btn_reset_pw.setVisible(role == "admin")
        self.btn_reset_pw.setEnabled(role == "admin")

        self.btn_manage_sign.setVisible(role == "admin")
        self.btn_manage_sign.setEnabled(role == "admin")
        # writer만 새 PMS 작성 가능
        self.btn_new.setEnabled(role == "writer")

        # 관리자면 서명 기능 비활성화
        if role == "admin":
            self.role_combo.setCurrentText("writer")
            self.role_combo.setEnabled(False)

            self.name_edit.setText(name)
            self.name_edit.setReadOnly(True)

            self.sign_path_edit.setText("")
            self.sign_path_edit.setReadOnly(True)

            self.status_filter.setCurrentText("전체")
            self.btn_browse.setEnabled(False)
            self.btn_sign.setEnabled(False)

            return

        # 일반 사용자(writer/reviewer/approver)
        self.role_combo.setCurrentText(role)
        self.role_combo.setEnabled(False)

        self.name_edit.setText(name)
        self.name_edit.setReadOnly(True)

        self.sign_path_edit.setText(sign_path)
        self.sign_path_edit.setReadOnly(True)

        self.btn_browse.setEnabled(True)
    # 공유폴더가 안되서 해보는거임
    # def admin_manage_sign_path(self):
    #     try:
    #         if self.current_user.get("role") != "admin":
    #             raise ValueError("관리자만 사용할 수 있습니다.")
    #
    #         users = list_user_ids()
    #         users = [u for u in users if u != "admin"]
    #
    #         target_id, ok = QInputDialog.getItem(
    #             self,
    #             "서명 경로 관리",
    #             "서명 경로를 변경할 사용자 선택:",
    #             users,
    #             0,
    #             False
    #         )
    #         if not ok or not target_id:
    #             return
    #
    #         start_dir = r"U:\공유 폴더\팀즈배경화면"
    #         file_path, _ = QFileDialog.getOpenFileName(
    #             self,
    #             "서명 이미지 선택",
    #             start_dir,
    #             "Images (*.png *.jpg *.jpeg *.bmp)"
    #         )
    #         if not file_path:
    #             return
    #
    #         file_path = os.path.normpath(file_path.strip())
    #         update_user_sign_path(target_id, file_path)
    #
    #         QMessageBox.information(
    #             self,
    #             "완료",
    #             f"{target_id} 사용자의 서명 이미지 경로가 저장되었습니다."
    #         )
    #
    #     except Exception as e:
    #         QMessageBox.critical(self, "오류", str(e))
    def admin_manage_sign_path(self):
        try:
            if self.current_user.get("role") != "admin":
                raise ValueError("관리자만 사용할 수 있습니다.")

            users = list_user_ids()
            users = [u for u in users if u != "admin"]

            target_id, ok = QInputDialog.getItem(
                self,
                "서명 경로 관리",
                "서명 경로를 변경할 사용자 선택:",
                users,
                0,
                False
            )
            if not ok or not target_id:
                return

            start_dir = get_safe_start_dir("signatures")

            file_path, _ = QFileDialog.getOpenFileName(
                self,
                "서명 이미지 선택",
                start_dir,
                "Images (*.png *.jpg *.jpeg *.bmp);;All Files (*.*)"
            )
            if not file_path:
                return

            file_path = os.path.normpath(file_path.strip())
            update_user_sign_path(target_id, file_path)

            QMessageBox.information(
                self,
                "완료",
                f"{target_id} 사용자의 서명 이미지 경로가 저장되었습니다."
            )

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))


    def init_ui(self):
        main_layout = QVBoxLayout()

        top_layout = QHBoxLayout()
        self.user_label = QLabel("")
        top_layout.addWidget(self.user_label)
        top_layout.addWidget(QLabel("제목 검색"))
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("제목 또는 문서번호 검색")
        self.search_edit.textEdited.connect(self.on_search_edited)
        top_layout.addWidget(self.search_edit)

        top_layout.addWidget(QLabel("상태"))
        self.status_filter = QComboBox()

        role = self.current_user.get("role", "")

        if role == "admin":
            self.status_filter.addItems([
                "전체",
                "draft",
                "review_pending",
                "approval_pending",
                "completed"
            ])
        else:
            self.status_filter.addItems([
                "처리할 문서",
                "완료 문서"
            ])
        self.status_filter.currentIndexChanged.connect(self.on_filter_changed)
        top_layout.addWidget(self.status_filter)

        self.btn_refresh = QPushButton("새로고침")
        self.btn_refresh.clicked.connect(lambda: self.refresh_table(force=True))
        top_layout.addWidget(self.btn_refresh)

        self.btn_new = QPushButton("새 PMS 작성")
        self.btn_new.clicked.connect(self.create_new_document)
        top_layout.addWidget(self.btn_new)

        self.btn_change_pw = QPushButton("비밀번호 변경")
        self.btn_change_pw.clicked.connect(self.change_password)
        top_layout.addWidget(self.btn_change_pw)

        self.btn_reset_pw = QPushButton("사용자 비밀번호 초기화")
        self.btn_reset_pw.clicked.connect(self.admin_reset_password)
        top_layout.addWidget(self.btn_reset_pw)

        self.btn_manage_sign = QPushButton("서명 경로 관리")
        self.btn_manage_sign.clicked.connect(self.admin_manage_sign_path)
        top_layout.addWidget(self.btn_manage_sign)

        self.btn_admin_history = QPushButton("전체 로그 / 이력")
        self.btn_admin_history.clicked.connect(self.open_admin_history)
        top_layout.addWidget(self.btn_admin_history)
        self.btn_delete_doc = QPushButton("선택 문서 삭제")
        self.btn_delete_doc.clicked.connect(self.admin_delete_document)
        top_layout.addWidget(self.btn_delete_doc)
        main_layout.addLayout(top_layout)

        self.table = QTableWidget()
        self.table.setColumnCount(9)
        self.table.setHorizontalHeaderLabels([
            "문서번호", "제목", "PMS", "writer", "reviewer",
            "approver", "상태", "최종수정일", "선택"
        ])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.cellClicked.connect(self.on_table_row_clicked)
        main_layout.addWidget(self.table)

        detail_layout = QVBoxLayout()
        detail_layout.addWidget(QLabel("선택 문서 상세"))

        self.detail_text = QTextEdit()
        self.detail_text.setReadOnly(True)
        detail_layout.addWidget(self.detail_text)

        sign_input_layout = QHBoxLayout()

        sign_input_layout.addWidget(QLabel("역할"))
        self.role_combo = QComboBox()
        self.role_combo.addItems(["writer", "reviewer", "approver"])
        sign_input_layout.addWidget(self.role_combo)

        sign_input_layout.addWidget(QLabel("이름"))
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("예: 박찬원")
        sign_input_layout.addWidget(self.name_edit)

        sign_input_layout.addWidget(QLabel("서명 이미지"))
        self.sign_path_edit = QLineEdit()
        self.sign_path_edit.setReadOnly(True)
        sign_input_layout.addWidget(self.sign_path_edit)

        self.btn_browse = QPushButton("찾아보기")
        self.btn_browse.clicked.connect(self.browse_sign_image)
        sign_input_layout.addWidget(self.btn_browse)

        detail_layout.addLayout(sign_input_layout)

        action_layout = QHBoxLayout()

        self.btn_sign = QPushButton("선택 문서 서명하기")
        self.btn_sign.clicked.connect(self.sign_selected_document)

        # 일반 사용자용 강조
        self.btn_sign.setMinimumHeight(52)
        self.btn_sign.setStyleSheet("""
            QPushButton {
                font-size: 16px;
                font-weight: bold;
                padding: 10px 18px;
            }
        """)

        action_layout.addWidget(self.btn_sign)

        self.btn_json = QPushButton("선택 문서 JSON 보기")
        self.btn_json.clicked.connect(self.show_selected_json)
        action_layout.addWidget(self.btn_json)

        detail_layout.addLayout(action_layout)

        open_layout = QHBoxLayout()

        self.btn_open_1st = QPushButton("1차 PDF 열기")
        self.btn_open_1st.clicked.connect(lambda: self.generate_and_open_stage_merged("writer"))
        open_layout.addWidget(self.btn_open_1st)

        self.btn_open_2nd = QPushButton("2차 PDF 열기")
        self.btn_open_2nd.clicked.connect(lambda: self.generate_and_open_stage_merged("reviewer"))
        open_layout.addWidget(self.btn_open_2nd)

        self.btn_open_final = QPushButton("최종 PDF 열기")
        self.btn_open_final.clicked.connect(lambda: self.generate_and_open_stage_merged("approver"))
        open_layout.addWidget(self.btn_open_final)

        detail_layout.addLayout(open_layout)

        main_layout.addLayout(detail_layout)
        self.setLayout(main_layout)

        self.role_combo.setEnabled(False)
        self.update_action_buttons(None)

        self.refresh_timer = QTimer(self)
        self.refresh_timer.timeout.connect(self.auto_refresh_table)
        self.refresh_timer.start(6000)  # 5초마다

    def create_status_text(self, doc: dict) -> str:
        status = doc.get("status", "")
        mapping = {
            "draft": "작성중",
            "review_pending": "reviewer 대기",
            "approval_pending": "approver 대기",
            "completed": "완료"
        }
        return mapping.get(status, status)

    def create_sign_display(self, sign_info):
        if not sign_info:
            return "미서명"
        return f"✔ {sign_info.get('name', '')}"

    def _is_completed_document(self, document_id):
        if not document_id:
            return False
        doc = load_document(document_id)
        return doc.get("status") == "completed"

    def update_action_buttons(self, doc=None):
        role = self.current_user.get("role", "")

        if doc is None and self.selected_document_id:
            doc = load_document(self.selected_document_id)

        has_doc = bool(doc)
        is_completed = False

        if has_doc:
            is_completed = doc.get("status") == "completed"

        # 관리자면 서명 불가
        if role == "admin":
            self.btn_sign.setEnabled(False)
            self.name_edit.setEnabled(False)
            self.btn_browse.setEnabled(False)
            if hasattr(self, "btn_delete_doc"):
                self.btn_delete_doc.setEnabled(has_doc)
        else:
            self.btn_sign.setEnabled(has_doc and not is_completed)
            self.name_edit.setEnabled(False)
            self.btn_browse.setEnabled(True)
            if hasattr(self, "btn_delete_doc"):
                self.btn_delete_doc.setEnabled(False)

        if not has_doc:
            self.btn_open_1st.setEnabled(False)
            self.btn_open_2nd.setEnabled(False)
            self.btn_open_final.setEnabled(False)
            return

        signs = doc.get("signatures", {})
        self.btn_open_1st.setEnabled(bool(signs.get("writer")))
        self.btn_open_2nd.setEnabled(bool(signs.get("writer") and signs.get("reviewer")))
        self.btn_open_final.setEnabled(bool(signs.get("writer") and signs.get("reviewer") and signs.get("approver")))

    def set_recommended_role(self, doc):
        role = self.current_user.get("role", "")
        self.role_combo.setCurrentText(role)
        self.role_combo.setEnabled(False)

    def is_my_pending_document(self, doc):
        role = self.current_user.get("role", "")
        signs = doc.get("signatures", {})

        if role == "admin":
            return True

        if role == "writer":
            return True

        if role == "reviewer":
            return bool(signs.get("writer")) and not signs.get("reviewer")

        if role == "approver":
            return bool(signs.get("writer")) and bool(signs.get("reviewer")) and not signs.get("approver")

        return False

    def refresh_table(self, force=False):
        docs = list_documents()
        keyword = self.search_edit.text().strip().lower()
        status_value = self.status_filter.currentText()

        filtered = []
        for doc in docs:
            doc_id = doc.get("document_id", "")
            title = doc.get("title_text", "")

            if not doc_id:
                continue

            if keyword:
                if keyword not in doc_id.lower() and keyword not in title.lower():
                    continue

            if self.is_my_visible_document(doc):
                filtered.append(doc)

        filter_changed = (
                force
                or keyword != self.last_search_keyword
                or status_value != self.last_status_value
        )

        new_cache = {
            doc.get("document_id", ""): self.build_doc_fingerprint(doc)
            for doc in filtered
        }

        if filter_changed:
            self.table.setRowCount(len(filtered))
            for row, doc in enumerate(filtered):
                self.render_table_row(row, doc)

            self.doc_cache = new_cache
            self.last_search_keyword = keyword
            self.last_status_value = status_value
            return

        if self.table.rowCount() != len(filtered):
            self.table.setRowCount(len(filtered))
            for row, doc in enumerate(filtered):
                self.render_table_row(row, doc)

            self.doc_cache = new_cache
            return

        for row, doc in enumerate(filtered):
            doc_id = doc.get("document_id", "")
            old_fp = self.doc_cache.get(doc_id)
            new_fp = new_cache.get(doc_id)

            if old_fp != new_fp:
                self.render_table_row(row, doc)

        self.doc_cache = new_cache

    def render_table_row(self, row, doc):
        doc_id = doc.get("document_id", "")
        title = doc.get("title_text", "")
        signs = doc.get("signatures", {})
        last_updated = doc.get("last_updated", "")
        status_text = self.create_status_text(doc)

        self.table.setItem(row, 0, QTableWidgetItem(doc_id))
        self.table.setItem(row, 1, QTableWidgetItem(title))

        btn_view = QPushButton("보기")
        btn_view.clicked.connect(lambda _, d=doc: self.open_pms_view(d))
        self.table.setCellWidget(row, 2, btn_view)

        self.table.setItem(row, 3, QTableWidgetItem(self.create_sign_display(signs.get("writer"))))
        self.table.setItem(row, 4, QTableWidgetItem(self.create_sign_display(signs.get("reviewer"))))
        self.table.setItem(row, 5, QTableWidgetItem(self.create_sign_display(signs.get("approver"))))
        self.table.setItem(row, 6, QTableWidgetItem(status_text))
        self.table.setItem(row, 7, QTableWidgetItem(last_updated))

        btn_sign = QPushButton("선택")
        btn_sign.clicked.connect(lambda _, d=doc_id: self.sign_from_row(d))
        self.table.setCellWidget(row, 8, btn_sign)

        for col in range(9):
            item = self.table.item(row, col)
            if item:
                if doc.get("status") == "completed":
                    item.setBackground(Qt.lightGray)
                elif doc.get("status") == "approval_pending":
                    item.setBackground(Qt.yellow)
                elif doc.get("status") == "review_pending":
                    item.setBackground(Qt.cyan)
                else:
                    item.setBackground(Qt.white)


    def on_table_row_clicked(self, row, col):
        item = self.table.item(row, 0)
        if not item:
            return

        doc_id = item.text()
        self.selected_document_id = doc_id
        self.load_detail(doc_id)

    def load_detail(self, document_id):
        try:
            doc = load_document(document_id)
            self.selected_document_id = document_id

            signs = doc.get("signatures", {})
            lines = [
                f"문서번호: {doc.get('document_id', '')}",
                f"제목: {doc.get('title_text', '')}",
                f"상태: {self.create_status_text(doc)}",
                f"최종수정일: {doc.get('last_updated', '')}",
                f"PMS 파일: {doc.get('pms_file_path', '')}",
                f"Revision: {doc.get('revision', 1)}",
                "",
                "[서명 상태]"
            ]

            for role in ["writer", "reviewer", "approver"]:
                info = signs.get(role)
                if info:
                    lines.append(f"- {role}: {info.get('name', '')} / {info.get('date', '')}")
                else:
                    lines.append(f"- {role}: 미서명")

            lines.append("")
            lines.append("[PMS 메모]")
            lines.append(doc.get("pms_content", ""))

            self.detail_text.setPlainText("\n".join(lines))
            self.update_action_buttons(doc)
            self.set_recommended_role(doc)

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))

    def create_new_document(self):
        if self.current_user.get("role") != "writer":
            QMessageBox.warning(self, "권한 없음", "writer 계정만 새 PMS를 작성할 수 있습니다.")
            return

        dialog = NewPMSDialog(self)
        if dialog.exec_() != QDialog.Accepted:
            return

        try:
            data = dialog.get_data()
            document_id = data["document_id"]

            if not document_id:
                raise ValueError("문서번호를 입력하세요.")

            create_document_if_not_exists(document_id)
            set_title_checked(document_id, data["title_checked"], data["title_text"])
            set_pms_content(document_id, data["pms_content"])
            set_pms_file_path(document_id, data["pms_file_path"])

            doc = load_document(document_id)
            doc["parent_folder"] = data["parent_folder"]
            doc["doc_folder"] = data["doc_folder"]

            save_document(doc)

            QMessageBox.information(
                self,
                "완료",
                f"문서 생성 완료: {document_id}\n저장 위치:\n{data['doc_folder']}"
            )
            self.refresh_table(force=True)
            self.load_detail(document_id)

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))

    def open_pms_view(self, document_data: dict):
        dlg = PMSViewDialog(document_data, self)
        dlg.exec_()

    def admin_reset_password(self):
        try:
            if self.current_user.get("role") != "admin":
                raise ValueError("관리자만 사용할 수 있습니다.")

            users = list_user_ids()
            users = [u for u in users if u != "admin"]

            target_id, ok = QInputDialog.getItem(
                self,
                "비밀번호 초기화",
                "초기화할 사용자 선택:",
                users,
                0,
                False
            )
            if not ok or not target_id:
                return

            # 비밀번호 초기화 시 1로
            force_reset_user_password(target_id, "1")

            QMessageBox.information(
                self,
                "완료",
                f"{target_id} 계정 비밀번호가 '1'로 초기화되었습니다.\n"
                f"다음 로그인 시 비밀번호 변경 안내가 표시됩니다."
            )

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))
    # 공유폴더가 안보여서 해보는거임
    # def browse_sign_image(self):
    #     start_dir = r"U:\공유 폴더\팀즈배경화면"
    #
    #     file_path, _ = QFileDialog.getOpenFileName(
    #         self,
    #         "서명 이미지 선택",
    #         start_dir,
    #         "Images (*.png *.jpg *.jpeg *.bmp)"
    #     )
    #     if file_path:
    #         file_path = os.path.normpath(file_path.strip())
    #
    #         login_id = self.current_user.get("login_id", "")
    #         if not login_id:
    #             QMessageBox.critical(self, "오류", "현재 로그인 사용자 ID 정보가 없습니다.")
    #             return
    #
    #         try:
    #             update_user_sign_path(login_id, file_path)
    #
    #             self.current_user["sign_path"] = file_path
    #             self.selected_sign_path = file_path
    #             self.sign_path_edit.setText(file_path)
    #
    #             QMessageBox.information(self, "완료", "서명 이미지 경로가 저장되었습니다.")
    #         except Exception as e:
    #             QMessageBox.critical(self, "오류", str(e))
    def browse_sign_image(self):
        start_dir = get_safe_start_dir("signatures")

        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "서명 이미지 선택",
            start_dir,
            "Images (*.png *.jpg *.jpeg *.bmp);;All Files (*.*)"
        )
        if file_path:
            file_path = os.path.normpath(file_path.strip())

            login_id = self.current_user.get("login_id", "")
            if not login_id:
                QMessageBox.critical(self, "오류", "현재 로그인 사용자 ID 정보가 없습니다.")
                return

            try:
                update_user_sign_path(login_id, file_path)

                self.current_user["sign_path"] = file_path
                self.selected_sign_path = file_path
                self.sign_path_edit.setText(file_path)

                QMessageBox.information(self, "완료", "서명 이미지 경로가 저장되었습니다.")
            except Exception as e:
                QMessageBox.critical(self, "오류", str(e))

    def change_password(self):
        try:
            login_id = self.current_user.get("login_id", "")
            if not login_id:
                raise ValueError("현재 로그인 사용자 ID 정보가 없습니다.")

            current_pw, ok1 = QInputDialog.getText(
                self, "현재 비밀번호", "현재 비밀번호 입력:", QLineEdit.Password
            )
            if not ok1:
                return

            new_pw, ok2 = QInputDialog.getText(
                self, "새 비밀번호", "새 비밀번호 입력:", QLineEdit.Password
            )
            if not ok2:
                return

            confirm_pw, ok3 = QInputDialog.getText(
                self, "비밀번호 확인", "새 비밀번호 다시 입력:", QLineEdit.Password
            )
            if not ok3:
                return

            if not new_pw.strip():
                QMessageBox.warning(self, "오류", "새 비밀번호를 입력하세요.")
                return

            if new_pw != confirm_pw:
                QMessageBox.warning(self, "오류", "새 비밀번호와 확인 값이 일치하지 않습니다.")
                return

            update_user_password(login_id, current_pw, new_pw)

            QMessageBox.information(self, "완료", "비밀번호가 변경되었습니다.")

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))

    def sign_from_row(self, document_id):
        self.selected_document_id = document_id
        self.load_detail(document_id)
        QMessageBox.information(
            self,
            "안내",
            f"{document_id} 문서를 선택했습니다.\n내용 확인 후 '선택 문서 서명하기'를 누르세요."
        )

    def convert_docx_to_pdf_without_markup(self, input_path, output_path): #PDF 변환 함수
        doc = None

        try:
            input_path = os.path.abspath(input_path)
            output_path = os.path.abspath(output_path)

            if not os.path.exists(input_path):
                raise FileNotFoundError(f"DOCX 파일 없음:\n{input_path}")

            # 기존 PDF 삭제
            if os.path.exists(output_path):
                try:
                    os.remove(output_path)
                except Exception:
                    raise RuntimeError("PDF 파일이 열려있습니다. 닫고 다시 시도하세요.")

            # Word 재사용
            self.init_word()
            self.word_app.ScreenUpdating = False
            doc = self.word_app.Documents.Open(
                input_path,
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
                ConfirmConversions=False,
                NoEncodingDialog=True
            )

            # 변경 내용 숨김
            try:
                if self.word_app.Windows.Count > 0:
                    self.word_app.ActiveWindow.View.ShowRevisionsAndComments = False
            except:
                pass

            try:
                doc.PrintRevisions = False
            except:
                pass

            doc.ExportAsFixedFormat(
                OutputFileName=output_path,
                ExportFormat=17
            )

            if not os.path.exists(output_path):
                raise RuntimeError("PDF 생성 실패")

        finally:
            if doc:
                try:
                    doc.Close(False)
                except:
                    pass

    def ensure_pdf(self, file_path):
        ext = os.path.splitext(file_path)[1].lower()

        if ext == ".pdf":
            return file_path

        if ext == ".docx":
            pdf_path = os.path.splitext(file_path)[0] + ".pdf"
            self.convert_docx_to_pdf_without_markup(file_path, pdf_path)

            if not os.path.exists(pdf_path):
                raise RuntimeError("PMS docx PDF 변환 실패")

            return pdf_path

        raise ValueError("PMS 파일은 .docx 또는 .pdf만 가능합니다.")


    def merge_pdfs(self, cover_pdf_path, content_pdf_path, output_pdf_path):
        os.makedirs(os.path.dirname(output_pdf_path), exist_ok=True)

        writer = PdfWriter()

        # A4 size in points
        A4_WIDTH = 595.28
        A4_HEIGHT = 841.89

        for path in [cover_pdf_path, content_pdf_path]:
            reader = PdfReader(path)

            for src_page in reader.pages:
                src_width = float(src_page.mediabox.width)
                src_height = float(src_page.mediabox.height)

                # A4 새 페이지 생성
                new_page = PageObject.create_blank_page(
                    width=A4_WIDTH,
                    height=A4_HEIGHT
                )

                # 비율 유지 축소/확대
                scale = min(A4_WIDTH / src_width, A4_HEIGHT / src_height)

                new_width = src_width * scale
                new_height = src_height * scale

                tx = (A4_WIDTH - new_width) / 2
                ty = (A4_HEIGHT - new_height) / 2

                src_page.add_transformation(
                    Transformation().scale(scale, scale).translate(tx, ty)
                )

                new_page.merge_page(src_page)
                writer.add_page(new_page)

        with open(output_pdf_path, "wb") as f:
            writer.write(f)

    def cleanup_generated_outputs(self, document_id):
        folder = self.get_doc_folder(document_id)
        if not os.path.exists(folder):
            return

        prefixes = [
            f"{document_id}_1차",
            f"{document_id}_2차",
            f"{document_id}_최종",
        ]

        for filename in os.listdir(folder):
            full_path = os.path.join(folder, filename)
            if not os.path.isfile(full_path):
                continue

            if any(filename.startswith(prefix) for prefix in prefixes):
                try:
                    os.remove(full_path)
                except Exception:
                    pass

    def get_stage_cover_file_path(self, document_id, stage_role, ext):
        base_dir = self.get_doc_folder(document_id)

        stage_map = {
            "writer": "1차",
            "reviewer": "2차",
            "approver": "최종",
        }
        stage_name = stage_map.get(stage_role, "draft")
        return os.path.join(base_dir, f"{document_id}_cover_{stage_name}.{ext}")

    def get_merged_filename_by_role(self, document_id, stage_role):
        base_dir = self.get_doc_folder(document_id)

        stage_map = {
            "writer": "1차",
            "reviewer": "2차",
            "approver": "최종",
        }
        stage_name = stage_map.get(stage_role, "draft")
        return os.path.join(base_dir, f"{document_id}_{stage_name}_합본.pdf")

    def build_stage_document_data(self, document_data, stage_role):
        copied = json.loads(json.dumps(document_data))
        signs = copied.get("signatures", {})

        stage_order = {
            "writer": ["writer"],
            "reviewer": ["writer", "reviewer"],
            "approver": ["writer", "reviewer", "approver"],
        }

        allowed = stage_order.get(stage_role, [])

        for role in ["writer", "reviewer", "approver"]:
            if role not in allowed:
                signs[role] = None

        copied["signatures"] = signs
        return copied

    def sign_selected_document(self):
        try:
            if self.current_user.get("role") == "admin":
                raise ValueError("관리자 계정은 서명할 수 없습니다.")
            if not self.selected_document_id:
                raise ValueError("먼저 테이블에서 문서를 선택하세요.")

            if self._is_completed_document(self.selected_document_id):
                raise ValueError("완료 상태의 문서는 더 이상 서명할 수 없습니다.")

            role = self.current_user.get("role", "")
            name = self.current_user.get("name", "")
            sign_path = self.current_user.get("sign_path", "")

            sign_path = sign_path.strip()
            sign_path = sign_path.replace("￦", "\\")
            sign_path = os.path.normpath(sign_path)

            if not os.path.exists(sign_path):
                raise FileNotFoundError(f"서명 이미지 파일이 없습니다.\n{sign_path}")

            if not role:
                raise ValueError("현재 사용자 역할 정보가 없습니다.")

            if not name:
                raise ValueError("현재 사용자 이름 정보가 없습니다.")

            if not sign_path:
                raise ValueError("현재 사용자 서명 이미지 경로가 없습니다.")

            current_doc = load_document(self.selected_document_id)
            signs = current_doc.get("signatures", {})

            if signs.get(role):
                raise ValueError(f"{role}는 이미 서명 완료되었습니다.")

            if role == "reviewer" and not signs.get("writer"):
                raise ValueError("writer 서명이 먼저 완료되어야 합니다.")

            if role == "approver" and not signs.get("reviewer"):
                raise ValueError("reviewer 서명이 먼저 완료되어야 합니다.")

            add_signature(
                document_id=self.selected_document_id,
                role=role,
                name=name,
                sign_path=sign_path
            )

            QMessageBox.information(self, "완료", f"{role} 서명이 저장되었습니다.")
            self.refresh_table(force=True)
            self.load_detail(self.selected_document_id)

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))

    def show_selected_json(self):
        try:
            if not self.selected_document_id:
                raise ValueError("먼저 문서를 선택하세요.")

            doc = load_document(self.selected_document_id)
            pretty = json.dumps(doc, ensure_ascii=False, indent=4)

            dlg = QDialog(self)
            dlg.setWindowTitle(f"JSON 보기 - {self.selected_document_id}")
            dlg.resize(700, 500)

            layout = QVBoxLayout()
            text = QTextEdit()
            text.setReadOnly(True)
            text.setPlainText(pretty)
            layout.addWidget(text)
            dlg.setLayout(layout)
            dlg.exec_()

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))

    def generate_and_open_stage_merged(self, stage_role):
        try:
            if not self.selected_document_id:
                raise ValueError("먼저 문서를 선택하세요.")

            stage_docx_path, stage_pdf_path = self.generate_stage_signed_document(
                self.selected_document_id,
                stage_role
            )

            os.startfile(stage_pdf_path)
            QMessageBox.information(
                self,
                "완료",
                f"{os.path.basename(stage_pdf_path)} 생성 완료"
            )

            self.refresh_table(force=True)
            self.load_detail(self.selected_document_id)

        except Exception as e:
            QMessageBox.critical(self, "오류", str(e))

    def closeEvent(self, event):
        if self.word_app:
            try:
                self.word_app.quit()
            except:
                pass
        event.accept()
# if __name__ == "__main__":
#     try:
#         app = QApplication(sys.argv)
#
#         print("1. QApplication 생성 완료")
#
#         login = LoginDialog()
#         print("2. 로그인창 생성 완료")
#
#         if login.exec_() != QDialog.Accepted:
#             print("3. 로그인 취소")
#             sys.exit(0)
#
#         print("4. 로그인 성공")
#
#         user_info = login.user_info
#         print("5. user_info:", user_info)
#
#         window = PMSSignListApp(user_info)
#         print("6. 메인윈도우 생성 완료")
#
#         window.show()
#         print("7. 메인윈도우 show 완료")
#
#         if user_info.get("must_change_password", False):
#             QMessageBox.warning(
#                 window,
#                 "비밀번호 변경 필요",
#                 "관리자에 의해 비밀번호가 초기화되었습니다.\n보안을 위해 새 비밀번호로 변경해주세요."
#             )
#             window.change_password()
#
#         sys.exit(app.exec_())
#
#     except Exception:
#         import traceback
#         traceback.print_exc()
#         input("엔터 누르면 종료")

if __name__ == "__main__":
    try:
        app = QApplication(sys.argv)

        print("1. QApplication 생성 완료")

        role_dialog = RoleSelectDialog()
        print("2. 역할 선택창 생성 완료")

        if role_dialog.exec_() != QDialog.Accepted:
            print("3. 사용자 선택 취소")
            sys.exit(0)

        user_info = role_dialog.selected_user
        print("4. 사용자 선택 완료")
        print("5. user_info:", user_info)

        window = PMSSignListApp(user_info)
        print("6. 메인윈도우 생성 완료")

        window.show()
        print("7. 메인윈도우 show 완료")

        sys.exit(app.exec_())

    except Exception:
        import traceback
        traceback.print_exc()
        input("엔터 누르면 종료")
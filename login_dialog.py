#login_dialog 로그인창
"""
from PyQt5.QtWidgets import (
    QDialog, QVBoxLayout, QFormLayout, QLineEdit,
    QPushButton, QMessageBox, QHBoxLayout
)
from auth import authenticate_user


class LoginDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("로그인")
        self.resize(300, 140)

        self.user_info = None

        layout = QVBoxLayout()
        form = QFormLayout()

        self.id_edit = QLineEdit()
        form.addRow("아이디", self.id_edit)

        self.pw_edit = QLineEdit()
        self.pw_edit.setEchoMode(QLineEdit.Password)
        form.addRow("비밀번호", self.pw_edit)

        layout.addLayout(form)

        btn_layout = QHBoxLayout()

        self.btn_login = QPushButton("로그인")
        self.btn_cancel = QPushButton("취소")

        self.btn_login.clicked.connect(self.handle_login)
        self.btn_cancel.clicked.connect(self.reject)

        btn_layout.addWidget(self.btn_login)
        btn_layout.addWidget(self.btn_cancel)

        layout.addLayout(btn_layout)
        self.setLayout(layout)

    def handle_login(self):
        login_id = self.id_edit.text().strip()
        password = self.pw_edit.text().strip()

        if not login_id or not password:
            QMessageBox.warning(self, "안내", "아이디/비밀번호 입력")
            return

        user = authenticate_user(login_id, password)

        if not user:
            QMessageBox.critical(self, "실패", "로그인 실패")
            return

        self.user_info = user
        self.accept()

"""
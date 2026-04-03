import sys
from PyQt5.QtWidgets import QApplication, QDialog, QVBoxLayout, QLabel, QPushButton

app = QApplication(sys.argv)

dlg = QDialog()
dlg.setWindowTitle("테스트")
layout = QVBoxLayout()
layout.addWidget(QLabel("PyQt5 테스트"))
layout.addWidget(QPushButton("확인"))
dlg.setLayout(layout)

print("다이얼로그 생성 완료")
dlg.show()
print("show 완료")

sys.exit(app.exec_())
import sys
import time
from PyQt5.QtWidgets import QApplication, QWidget, QPushButton, QLabel, QVBoxLayout
from PyQt5.QtCore import QThread, pyqtSignal

class Worker(QThread):
    finished = pyqtSignal()

    def run(self):
        # 模拟耗时任务
        time.sleep(3)
        self.finished.emit()

class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.initUI()
        self.worker = None

    def initUI(self):
        self.btn = QPushButton('提交')
        self.label = QLabel('准备就绪')
        self.btn.clicked.connect(self.on_submit)
        layout = QVBoxLayout()
        layout.addWidget(self.label)
        layout.addWidget(self.btn)
        self.setLayout(layout)
        self.setWindowTitle('提交示例')

    def on_submit(self):
        # 禁用按钮，提示正在处理
        self.btn.setEnabled(False)
        self.label.setText('正在处理，请稍后...')
        QApplication.processEvents()  # 立即刷新界面

        # 启动后台任务
        self.worker = Worker()
        self.worker.finished.connect(self.on_finished)
        self.worker.start()

    def on_finished(self):
        self.label.setText('处理完成')
        self.btn.setEnabled(True)

if __name__ == '__main__':
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec_())
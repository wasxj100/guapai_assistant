# Import necessary libraries and modules
import sys  # System-specific parameters and functions
import os  # Miscellaneous operating system interfaces
import re  # Regular expression operations
import json  # JSON encoder and decoder
import requests  # HTTP library for Python
from datetime import datetime,timedelta  # Date and time manipulation
import xlwings as xw  # Excel integration library
from PyQt5.QtWidgets import QApplication, QWidget, QVBoxLayout,QTextEdit, QLineEdit, QPushButton, QMessageBox, QLabel, QDialog, QFormLayout, QHBoxLayout
from PyQt5.QtCore import Qt
from datetime import datetime


import sqlite3
import logging.config
import time
import configparser
logging.config.fileConfig('logging.ini')
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


LOGIN_URL= 'https://4640as.chng.com.cn/prod-api/tpridmp/process/signon'
DATA_URL_2 = 'https://4640as.chng.com.cn/prod-api/yxgl/process/aqsc_yxgl_gzp?m=getlist'
DATA_URL_3 = 'https://4640as.chng.com.cn/prod-api/yxgl/process/aqsc_yxgl_gzp?m=getdetail'
flag = 0
PATTERNS1 = {
    "dianqi": r"在(.+?)((电源|小车|抽屉|操作电源)?(开关|刀闸)).*(操作把手)?.*禁止合闸.*有人工作.*标示牌.*",
    "shoudongmen": r"在(.+)((手动|总|阀|二次|截|气|药|水|口)门)(.*)(操作手柄)?.*轮?.+挂.*标示牌.+",
    "zaici": r"在.*挂.*在此工作.*标示牌.*",
    "diandongmen": r"在(.+电动门)(.*电源开关).*(操作把手)?.*禁止合闸.*有人工作.*标示牌.*",
    "zhibugaoya":r"在.*悬挂.*止步.*高压危险.*标示牌.*",
    "DQ":r"在已拉开的(.*?)(.*开关|刀闸).*(操作把手)?.*禁止合闸.*有人工作.*标示牌.*"    ,
}
PATTERNS = {
    "dianqi": r"在(.+?)(([\(\（]).+([\)\）]))?((电源|小车|抽屉|操作电源)?(开关|刀闸))(([\(\（]).+([\)\）]))?.*(操作把手)?.*禁止合闸.*有人工作.*标示牌.*",
    "shoudongmen": r"在(.+)((手动|总|阀|二次|截|气|药|水|口)门)((\(|\（).+(\)|\）))?(.*)(操作手柄)?.*轮?.+挂.*标示牌.+",
    "zaici": r"在.*挂.*在此工作.*标示牌.*",
    "diandongmen": r"在(.+电动门)(([\(,\（]).+([\),\）]))?(.*电源开关)((\(|\（).+(\)|\）))?.*(操作把手)?.*禁止合闸.*有人工作.*标示牌.*",
    "zhibugaoya":r"在.*悬挂.*止步.*高压危险.*标示牌.*",
    "DQ":r"在已拉开的(.*?)(([\(\（]).+([\)\）]))?(.*开关|刀闸)(([\(\（]).+([\)\）]))?.*(操作把手)?.*禁止合闸.*有人工作.*标示牌.*"    ,
}
PATTERNS_2 = {
    "biaoshipai": r".*标示牌.*"
}


import sqlite3
import threading
from datetime import datetime

# 全局数据库工具类（全程只连一次，不卡顿）
class DBHelper:
    _lock = threading.Lock()
    _conn = None

    @classmethod
    def get_conn(cls):
        with cls._lock:
            if cls._conn is None:
                cls._conn = sqlite3.connect("work.db", check_same_thread=False)
            return cls._conn

    @classmethod
    def init_table(cls):
        conn = cls.get_conn()
        cur = conn.cursor()
        cur.execute('''CREATE TABLE IF NOT EXISTS work_record(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            work_id TEXT,
            work_text TEXT,
            created_at TEXT
        )''')
        conn.commit()

    @classmethod
    def insert_record(cls, work_id, work_text):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = cls.get_conn()
        cur = conn.cursor()
        cur.execute('''INSERT INTO work_record(work_id, work_text, created_at)
                       VALUES (?,?,?)''', (work_id, work_text, now))
        conn.commit()

    @classmethod
    def query_records(cls, work_id):
        conn = cls.get_conn()
        cur = conn.cursor()
        cur.execute('''SELECT work_text, created_at
                       FROM work_record
                       WHERE work_id = ?
                       ORDER BY created_at DESC''', (work_id,))
        return cur.fetchall()

# ===================== 新增：账号设置对话框 =====================
class SettingsDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("账号设置")
        self.setFixedSize(350, 180)
        self.init_ui()

    def init_ui(self):
        layout = QFormLayout(self)

        # 账号输入
        self.username_input = QLineEdit()
        self.username_input.setPlaceholderText("请输入登录账号")
        self.username_input.setStyleSheet("padding:8px; font-size:14px;")

        # 密码输入
        self.password_input = QLineEdit()
        self.password_input.setPlaceholderText("请输入登录密码")
        self.password_input.setEchoMode(QLineEdit.Password)
        self.password_input.setStyleSheet("padding:8px; font-size:14px;")

        # 按钮布局
        btn_layout = QHBoxLayout()
        self.save_btn = QPushButton("保存")
        self.cancel_btn = QPushButton("取消")
        self.save_btn.clicked.connect(self.save_config)
        self.cancel_btn.clicked.connect(self.close)

        btn_layout.addWidget(self.save_btn)
        btn_layout.addWidget(self.cancel_btn)

        # 添加到表单
        layout.addRow("登录账号：", self.username_input)
        layout.addRow("登录密码：", self.password_input)
        layout.addRow("", btn_layout)
        layout.setSpacing(15)

    def save_config(self):
        username = self.username_input.text().strip()
        password = self.password_input.text().strip()

        if not username or not password:
            QMessageBox.warning(self, "警告", "账号和密码不能为空！")
            return

        # 写入 settings.ini
        config = configparser.ConfigParser()
        config.read('settings.ini', encoding='utf-8')

        if not config.has_section('account'):
            config.add_section('account')

        config.set('account', username, password)

        with open('settings.ini', 'w', encoding='utf-8') as f:
            config.write(f)

        QMessageBox.information(self, "成功", "账号密码已保存到 settings.ini")
        self.close()

class QueryDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("工单历史查询")
        self.resize(420,320)
        self.init_ui()

    def init_ui(self):
        lay = QFormLayout()
        self.query_edit = QLineEdit()
        self.query_edit.setPlaceholderText("输入需要查询的工作票号")
        self.result_text = QTextEdit()
        self.result_text.setReadOnly(True)

        btn_lay = QHBoxLayout()
        self.confirm_btn = QPushButton("确认查询")
        self.cancel_btn = QPushButton("关闭")
        self.confirm_btn.clicked.connect(self.do_query)
        self.cancel_btn.clicked.connect(self.close)
        btn_lay.addWidget(self.confirm_btn)
        btn_lay.addWidget(self.cancel_btn)

        lay.addRow("工作票号：",self.query_edit)
        lay.addRow("查询结果：",self.result_text)
        lay.addRow("",btn_lay)
        self.setLayout(lay)

    def do_query(self):
        wid = self.query_edit.text().strip()
        if not wid:
            QMessageBox.warning(self,"提示","请输入票号！")
            return

        rows = DBHelper.query_records(wid)

        if not rows:
            self.result_text.setText("未查询到该工单记录")
            return

            # 拼接多条结果
        result = ""
        for idx, (text, create_time) in enumerate(rows, 1):
            result += f"===== 第{idx}条记录 ({create_time}) =====\n"
            result += text + "\n\n"

        self.result_text.setText(result.strip())

class MessageBoxHelper:
    @staticmethod
    def show_warning(message: str) -> None:
        msg = QMessageBox()
        msg.setIcon(QMessageBox.Warning)
        msg.setText("警告")
        msg.setInformativeText(message)
        msg.setWindowTitle("警告")
        msg.setStandardButtons(QMessageBox.Ok)
        msg.exec_()


class MyApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setup_ui()

    # def setup_ui(self) -> None:
    #     self.setWindowTitle('标识牌助手')
    #     self.setGeometry(100, 100, 400, 280)
    #     self.center()
    #
    #     self.layout = QVBoxLayout()
    #     self.layout.setAlignment(Qt.AlignCenter)
    #     self.layout.setSpacing(20)
    #
    #     # ===================== 新增：右上角设置按钮 =====================
    #
    #     self.top_layout = QHBoxLayout()
    #     self.top_layout.addStretch()  # 推到右边
    #
    #     self.setting_btn = QPushButton("⚙ 设置")
    #     self.setting_btn.setFixedSize(80, 30)
    #     self.setting_btn.setStyleSheet("""
    #         QPushButton{
    #             background:#f0f0f0;
    #             border:none;
    #             border-radius:4px;
    #             font-size:14px;
    #         }
    #         QPushButton:hover{
    #             background:#dcdcdc;
    #         }
    #     """)
    #
    #
    #
    #     self.query_btn = QPushButton("🔍查询")
    #     self.query_btn.setFixedSize(80, 30)
    #     self.query_btn.setStyleSheet("""
    #                 QPushButton{
    #                     background:#f0f0f0;
    #                     border:none;
    #                     border-radius:4px;
    #                     font-size:14px;
    #                 }
    #                 QPushButton:hover{
    #                     background:#dcdcdc;
    #                 }
    #             """)
    #
    #     # 说明按钮
    #     self.note_btn = QPushButton("📕 说明")
    #     self.note_btn.setFixedSize(80, 30)
    #     self.note_btn.setStyleSheet("""
    #         QPushButton{
    #             background:#f0f0f0;
    #             border:none;
    #             border-radius:4px;
    #             font-size:14px;
    #             margin-left:5px;
    #         }
    #         QPushButton:hover{
    #             background:#dcdcdc;
    #         }
    #     """)
    #
    #     self.note_btn.clicked.connect(self.show_note)
    #     self.query_btn.clicked.connect(self.open_query)
    #     self.setting_btn.clicked.connect(self.open_settings)
    #     self.top_layout.addWidget(self.note_btn)
    #     self.top_layout.addWidget(self.query_btn)
    #     self.top_layout.addWidget(self.setting_btn)
    #
    #     self.layout.addLayout(self.top_layout)
    #
    #
    #
    #     self.ticket_number_input = self.create_input('输入工作票号')
    #     self.executor_input = self.create_input('输入措施执行人')
    #
    #     self.submit_button = QPushButton('提交')
    #     self.submit_button.setStyleSheet(self.button_style())
    #     self.submit_button.clicked.connect(self.submit)
    #     self.layout.addWidget(self.submit_button)
    #     self.setLayout(self.layout)
    def setup_ui(self) -> None:
        self.setWindowTitle('标识牌助手')
        self.setGeometry(100, 100, 400, 280)
        self.center()

        self.layout = QVBoxLayout()
        self.layout.setAlignment(Qt.AlignCenter)
        self.layout.setSpacing(20)

        # ===================== 顶部：说明 + 查询 + 设置 =====================
        self.top_layout = QHBoxLayout()
        self.top_layout.addStretch()  # 推到右边

        self.setting_btn = QPushButton("⚙ 设置")
        self.setting_btn.setFixedSize(80, 30)
        self.setting_btn.setStyleSheet("""
            QPushButton{
                background:#f0f0f0;
                border:none;
                border-radius:4px;
                font-size:14px;
            }
            QPushButton:hover{
                background:#dcdcdc;
            }
        """)

        self.query_btn = QPushButton("🔍查询")
        self.query_btn.setFixedSize(80, 30)
        self.query_btn.setStyleSheet("""
            QPushButton{
                background:#f0f0f0;
                border:none;
                border-radius:4px;
                font-size:14px;
            }
            QPushButton:hover{
                background:#dcdcdc;
            }
        """)

        # 说明按钮
        self.note_btn = QPushButton("📕 说明")
        self.note_btn.setFixedSize(80, 30)
        self.note_btn.setStyleSheet("""
            QPushButton{
                background:#f0f0f0;
                border:none;
                border-radius:4px;
                font-size:14px;
                margin-left:5px;
            }
            QPushButton:hover{
                background:#dcdcdc;
            }
        """)

        self.note_btn.clicked.connect(self.show_note)
        self.query_btn.clicked.connect(self.open_query)
        self.setting_btn.clicked.connect(self.open_settings)
        self.top_layout.addWidget(self.note_btn)
        self.top_layout.addWidget(self.query_btn)
        self.top_layout.addWidget(self.setting_btn)

        self.layout.addLayout(self.top_layout)

        # 输入框
        self.ticket_number_input = self.create_input('输入工作票号')
        self.executor_input = self.create_input('输入措施执行人')

        # ===================== 提交 + 紧急提交 同一行 =====================
        self.submit_layout = QHBoxLayout()
        self.submit_layout.setSpacing(10)

        self.submit_button = QPushButton('提交')
        self.submit_button.setStyleSheet(self.button_style())
        self.submit_button.clicked.connect(self.submit)

        # 紧急按钮（红色）
        self.emergency_btn = QPushButton("紧急提交")
        self.emergency_btn.setStyleSheet("""
            QPushButton {
                background-color: #e53935;
                color: white;
                padding: 10px 20px;
                border: none;
                border-radius: 5px;
                font-size: 16px;
            }
            QPushButton:hover {
                background-color: #c62828;
            }
        """)
        self.emergency_btn.clicked.connect(self.emergency_submit)

        self.submit_layout.addWidget(self.submit_button)
        self.submit_layout.addWidget(self.emergency_btn)
        self.layout.addLayout(self.submit_layout)

        self.setLayout(self.layout)





    # ===================== 新增：打开设置窗口 =====================
    def open_settings(self):
        dialog = SettingsDialog(self)
        dialog.exec_()

    def open_query(self):
        dlg = QueryDialog(self)
        dlg.exec_()

    def show_note(self):
        try:
            config = configparser.ConfigParser()
            config.read('settings.ini', encoding='utf-8')
            content = config.get('note', 'content', fallback='暂无说明内容')
            content = content.strip().strip('"""')
        except:
            content = "未找到 settings.ini 或 [note] 配置"

            # 弹窗说明（修复版，无报错）
        msg_box = QMessageBox(self)
        msg_box.setWindowTitle('使用说明')
        msg_box.setText(content)
        msg_box.setStyleSheet("QLabel{min-width:500px; font-size:14px;}")
        msg_box.exec_()


    def create_input(self, placeholder: str) -> QLineEdit:
        input_field = QLineEdit(self)
        input_field.setPlaceholderText(placeholder)
        input_field.setStyleSheet(self.input_style())
        self.layout.addWidget(input_field)
        return input_field

    def center(self) -> None:
        screen = QApplication.primaryScreen().size()
        self.move((screen.width() - self.width()) // 2, (screen.height() - self.height()) // 2)

    def submit(self) -> None:
        ticket_number = self.ticket_number_input.text().strip()
        executor = self.executor_input.text().strip()
        if not self.validate_inputs(ticket_number, executor):
            return

        # 立即禁用按钮，防止重复点击
        self.submit_button.setEnabled(False)
        self.emergency_btn.setEnabled(False)
        self.submit_button.setStyleSheet(self.button_style_click())
        self.submit_button.setText('执行中,请稍后...')
        QApplication.processEvents()  # 强制刷新界面

        try:
            # 执行业务逻辑
            worker = Controler(ticket_number, executor,status=200).write_to_excel()
            if worker:
                MessageBoxHelper.show_warning('标识牌已导出excel，请设置设置窄面、横版打印')
        except Exception as e:
            MessageBoxHelper.show_warning('执行异常')
        finally:
            # 无论成功失败，最终一定恢复按钮
            self.submit_button.setEnabled(True)
            self.emergency_btn.setEnabled(True)
            self.submit_button.setStyleSheet(self.button_style())
            self.submit_button.setText('提交')
            self.ticket_number_input.clear()  # 清空票号
            self.executor_input.clear()  # 清空执行人

    def emergency_submit(self):
        
        confirm = QMessageBox.question(self,'确认','值长未批票时使用，时间区间不准',QMessageBox.Yes|QMessageBox.No,QMessageBox.No)
        if confirm != QMessageBox.Yes:
            return
        ticket_number = self.ticket_number_input.text().strip()
        executor = self.executor_input.text().strip()
        if not self.validate_inputs(ticket_number, executor):
            return

        # 立即禁用按钮，防止重复点击
        self.submit_button.setEnabled(False)
        self.emergency_btn.setEnabled(False)
        self.emergency_btn.setStyleSheet(self.button_style_click())
        self.emergency_btn.setText('执行中,请稍后...')
        QApplication.processEvents()  # 强制刷新界面

        try:
            # 执行业务逻辑
            worker = Controler(ticket_number, executor,status=500).write_to_excel()
            if worker:
                MessageBoxHelper.show_warning('标识牌已导出excel，请设置设置窄面、横版打印')
        except Exception as e:
            MessageBoxHelper.show_warning('执行异常')
        finally:
            # 无论成功失败，最终一定恢复按钮
            self.submit_button.setEnabled(True)
            self.emergency_btn.setEnabled(True)
            self.emergency_btn.setStyleSheet(self.red_button_style())
            self.emergency_btn.setText('紧急提交')
            self.ticket_number_input.clear()  # 清空票号
            self.executor_input.clear()  # 清空执行人

    def validate_inputs(self, ticket_number: str, executor: str) -> bool:
        if not ticket_number or not executor or not re.match(r"^W\d{3}[A-Z]{2}\d{10}$", ticket_number):
            MessageBoxHelper.show_warning("工作票编号或姓名错误")
            return False
        return True

    def input_style(self) -> str:
        return """
            QLineEdit {
                padding: 10px;
                border: 2px solid #0078D7;
                border-radius: 5px;
                font-size: 14px;
            }
            QLineEdit:focus {
                border: 2px solid #0056A6;
            }
        """

    def button_style(self) -> str:
        return """
            QPushButton {
                background-color: #0078D7;
                color: white;
                padding: 10px;
                border: none;
                border-radius: 5px;
                font-size: 16px;
            }
            QPushButton:hover {
                background-color: #0056A6;
            }
        """

    def button_style_click(self) -> str:
        return """
            QPushButton {
                background-color: #4f4f4e;
                color: white;
                padding: 10px;
                border: none;
                border-radius: 5px;
                font-size: 16px;
            }
            QPushButton:hover {
                background-color: #4f4f4e;
            }
        """
    def red_button_style(self) -> str:
        return """
            QPushButton {
                background-color: #e53935;
                color: white;
                padding: 10px 20px;
                border: none;
                border-radius: 5px;
                font-size: 16px;
            }
            QPushButton:hover {
                background-color: #c62828;
            }
        """


class GetData:
    @classmethod
    def get_account(cls):
        config = configparser.ConfigParser()
        # 增加编码，防止中文乱码
        config.read('settings.ini', encoding='utf-8')
        return config

    def __init__(self, gongzuopiao_id: str,status:int):
        self.form_data = {'GZPNO': gongzuopiao_id}
        self.start_time = None
        self.end_time = None
        self.status = status
        self.config = GetData.get_account()
        self.account_dic = dict(self.config['account'])
        self.headers = self.create_headers()
        self.gongzuopiao_id = gongzuopiao_id
        self.work_content = None

    def create_headers(self) -> dict:
        return {
            'User-Agent': 'Mozilla/5.0 (Linux; Android 6.0; Nexus 5 Build/MRA58N) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/138.0.0.0 Mobile Safari/537.36',
            'Referer': 'https://4640as.chng.com.cn/',
        }

    def data_with_reptile(self) -> list:
        session = requests.session()
        if not self.login(session):
            return []

        if not self.get_ticket_details(session):
            return []

        return self.get_measures(session)

    def login(self, session: requests.Session) -> bool:
        print(f"zhanghu:{self.account_dic}")
        if not self.account_dic:
           MessageBoxHelper.show_warning('没有可用的账户密码,请在settings.ini中添加')
           logger.error(f"没有可用的账户密码")
           return False
        for username, password in self.account_dic.items():
            login_data = {'userid': username, 'pwd': password,'method':'loginJWT','astoken':'',}
            try:
                resp = session.post(LOGIN_URL, params=login_data, headers=self.headers, timeout=10)
                logger.info(f'resp:{resp}')
                if resp.ok:
                    resp_data = resp.json()
                    logger.info(f'resp_data:{resp_data}')
                    if resp_data.get('success'):
                        logger.info(f'账号: {username} 登录成功...')
                        self.headers['authorization'] = 'Bearer ' + resp_data['id_token']
                        return True
                    else:
                        logger.info(f'账号: {username} 登录失败...')
                        self.config.remove_option('account',f'{username}')
                        logger.info(f"移除账户:{username}")
                        with open('settings.ini','w', encoding='utf-8') as f:
                            self.config.write(f)
                        time.sleep(1)
                        continue
                else:
                    MessageBoxHelper.show_warning(f'post请求未成功,错误{resp.status_code}')
                    logger.error(f'post请求未成功,错误{resp.status_code}')
                    return False
            except Exception as e:
                logger.error(f"登录异常: {e}")
        MessageBoxHelper.show_warning('所有账户均失效，请检查账户信息')
        logger.info(f'所有密码均失效.....')
        return False

    def get_ticket_details(self, session: requests.Session) -> bool:
        resp = session.post(DATA_URL_2, headers=self.headers, params=self.form_data)
        resp_data = json.loads(resp.text)
        print(f"状态码：{self.status}")
        if resp_data.get('success') and self.status == 200:
            _data = resp_data['dataset']['datas'][0]
            self.form_data['DBID'] = _data['DBID']
            if _data['gzplx_desc'] == '事故紧急抢修单':
                self.start_time = _data.get('ERTIM')[:-2]
                logger.info(f"事故抢修单开始时间:{str(self.start_time)}")
                self.end_time = self.format_time_qx(_data.get('ERTIM')[:-2])
                logger.info(f"事故抢修单结束时间:{str(self.start_time)}")
                return True
            else:
                if _data.get('PZKS_TIME') and _data.get('PZSJ_TIME'):
                    self.start_time = self.format_time(_data.get('PZKS_TIME'))
                    self.end_time = self.format_time(_data.get('PZSJ_TIME'))
                    logger.info(f"工作票开始时间:{str(self.start_time)}")
                    logger.info(f"工作票结束时间:{str(self.end_time)}")
                    return True
                else:
                    MessageBoxHelper.show_warning('请在工作票审批之后使用')
                    return False
                
        elif resp_data.get('success') and self.status == 500:
            _data = resp_data['dataset']['datas'][0]
            self.form_data['DBID'] = _data['DBID']

            if _data.get('CZSJ') and _data.get('JHJSD'):                
                self.start_time = self.format_time(_data.get('CZSJ'))
                self.end_time = self.format_time(_data.get('JHJSD')[:11]+"15:30:00")

                logger.info(f"工作票开始时间:{str(self.start_time)}")
                logger.info(f"工作票结束时间:{str(self.end_time)}")
                return True
            else:
                MessageBoxHelper.show_warning('为获取到开始和结束时间')
                return False
        else:
            logger.error(f'获取工作票失败')
            return False

    def format_time_qx(self,time_str):
        if time_str:
            return (datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S") + timedelta(hours=9)).strftime("%Y-%m-%d %H:%M:%S")
        return None

    def format_time(self, time_str: str) -> str:
        if time_str:
            return datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S").strftime("%Y年%m月%d日 %H时")
        return False

    def get_measures(self, session: requests.Session) -> list:
        resp = session.post(DATA_URL_3, headers=self.headers, params=self.form_data)
        resp_data = json.loads(resp.text)

        if resp_data.get('success'):
            if re.match(r"^W\d{3}R[WJ]\d{10}$",self.gongzuopiao_id):
                self.work_content = resp_data['dataset']['datas'][0].get('lXMDataGznr_print','')
                return [i['ZAQCS'] for i in resp_data['dataset']['datas'][0]['l_t_004']]

            elif re.match(r"^W\d{3}D[WJ]\d{10}$",self.gongzuopiao_id):
                global flag
                flag = 1
                self.work_content = resp_data['dataset']['datas'][0].get('lXMDataGznr_print','')
                if resp_data['dataset']['datas'][0]['l_t_208']:
                    return [i['ZAQCS'] for i in resp_data['dataset']['datas'][0]['l_t_pm184']]+[i['ZGLCS'] for i in resp_data['dataset']['datas'][0]['l_t_208']]
                return [i['ZAQCS'] for i in resp_data['dataset']['datas'][0]['l_t_pm184']]

            elif re.match(r"^W\d{3}QX\d{10}$",self.gongzuopiao_id):
                self.work_content = resp_data['dataset']['datas'][0].get('lXMDataGznr_print','')
                return [i['ZAQCS'] for i in resp_data['dataset']['datas'][0]['l_t_004']]
            else:
                MessageBoxHelper.show_warning('获取数据错误')
                return []

        MessageBoxHelper.show_warning('最终数据请求没有成功')
        return []


class Controler():
    def __init__(self, gongzuopiao_id: str, cuoshi_name: str,status:int):
        self.gongzuopiao_id = gongzuopiao_id
        self.status = status
        self.cuoshi_name = cuoshi_name
        self.get_data = GetData(self.gongzuopiao_id,self.status)
        self.pai_zi_list = []
        self.get_work_content = ""

    @staticmethod
    def remove_bracket_content(text):
        pattern = r'[(（].*?[)）]'
        res = re.sub(pattern,'',text)
        res = re.sub(r'\s+','',res).strip()
        return res

    @staticmethod
    def remove_bracket_get_list(text_list):
        return [Controler.remove_bracket_content(i) for i in text_list]

    def clean_first(self,data) -> list:
        data_list = []
        for i in data:
            _data = re.search(PATTERNS_2.get('biaoshipai'),i)
            if _data:
                data_list.append(_data.group(0))
        return data_list

    def clean_data(self) -> list:
        data_first = self.get_data.data_with_reptile()
        # data_first = Controler.remove_bracket_get_list(data_first)
        self.get_work_content = Controler.remove_bracket_content(self.get_data.work_content)
        if not data_first:
            return []
        data_second = self.clean_first(data_first)
        len_second = len(data_second)
        for i in data_second:
            match_dianqi = re.search(PATTERNS.get('dianqi'), i)
            match_shoudongmen = re.search(PATTERNS.get('shoudongmen'), i)
            match_zai_ci_work = re.search(PATTERNS.get('zaici'), i)
            match_DQ = re.search(PATTERNS.get('DQ'), i)
            match_zhibu_gao_ya = re.search(PATTERNS.get('zhibugaoya'), i)
            if match_dianqi and not flag:
                try:
                    self.pai_zi_list.append(match_dianqi.group(1) + match_dianqi.group(5))
                except Exception as e:
                    MessageBoxHelper.show_warning('有错误出现,请对执行结果进行检查')
                    logger.error(f"error：{i}--{str(e)}")
                finally:
                    continue
            elif match_shoudongmen and not flag:
                try:
                    self.pai_zi_list.append(match_shoudongmen.group(1)+match_shoudongmen.group(2))
                except Exception as e:
                    MessageBoxHelper.show_warning('有错误出现,请对执行结果进行检查')
                    logger.error(f"error：{i}---{str(e)}")
                finally:
                    continue
            elif match_DQ and flag:
                try:
                    if match_DQ.group(6):
                        self.pai_zi_list.append(match_DQ.group(1)+match_DQ.group(5)+match_DQ.group(6))
                    else:
                        self.pai_zi_list.append(match_DQ.group(1)+match_DQ.group(5))
                except Exception as e:
                    MessageBoxHelper.show_warning('有错误出现,请对执行结果进行检查')
                    logger.error(f"error：{i}---{str(e)}")
                finally:
                    continue

            elif match_zhibu_gao_ya:
                try:
                    self.pai_zi_list.append("止步 高压危险")
                except Exception as e:
                    MessageBoxHelper.show_warning('出现错误')
                    logger.error(f"error：{i}---{str(e)}")
                finally:
                    continue
            elif match_zai_ci_work:
                try:
                    self.pai_zi_list.append('在此工作')
                except Exception as e:
                    MessageBoxHelper.show_warning('有错误出现,请对执行结果进行检查')
                    logger.error(f"error：{i}---{str(e)}")
                finally:
                    continue
            else:
                logger.warning(f"warning:{i}")
                DBHelper.insert_record(self.gongzuopiao_id, i)
                continue

        len_result = len(self.pai_zi_list)
        if len_second != len_result:
            MessageBoxHelper.show_warning(f'共{len_second}个,匹配到{len_result}个,请手动补全')
            logger.warning(f'id:{self.gongzuopiao_id},total:{len_second},current:{len_result}')
        return self.format_results()

    def format_results(self) -> list:
        format_list = []
        for item in self.pai_zi_list:
            if item == '在此工作':
                format_list.append('在此工作')
            elif item == '止步 高压危险':
                format_list.append('止步 高压危险')
            else:
                format_list.append(f'工作票号:{self.gongzuopiao_id}\n工作内容:{self.get_work_content}\n设备名称：{item}\n安全措施布设人：{self.cuoshi_name}\n工作日期：自{self.get_data.start_time}\n         至{self.get_data.end_time}')
        return format_list

    def write_to_excel(self) -> True:
        data = self.clean_data()
        if not data:
            logger.error('self.clean_data()函数未获取到数据')
            return False
        num_rows = (len(data) + 3) // 4
        app = xw.App(visible=False)
        wb = app.books.add()
        sheet = wb.sheets[0]

        self.setup_excel(sheet, num_rows)

        for i, value in enumerate(data):
            row = i // 4
            col = i % 4
            cell = sheet.cells(row + 1, col + 1)
            self.write_cell(cell, value)

        path = os.path.join(os.path.expanduser("~"), "Desktop")
        wb.save(os.path.join(path, f"{self.cuoshi_name}-{self.gongzuopiao_id}.xlsx"))
        wb.close()
        app.quit()
        return True

    def setup_excel(self, sheet, num_rows: int) -> None:
        for col in range(1, 5):
            sheet.range(sheet.cells(1, col), sheet.cells(num_rows, col)).column_width = 34
        for row in range(1, num_rows + 1):
            sheet.range(sheet.cells(row, 1), sheet.cells(row, 4)).row_height = 130

    def write_cell(self, cell, value: str) -> None:
        cell.value = value
        cell.api.VerticalAlignment = -4108
        if value == '在此工作' or value == '止步 高压危险':
            cell.api.HorizontalAlignment = -4108
            cell.api.Font.Size = 28
        cell.api.Borders.LineStyle = 1
        cell.api.Borders.Weight = 2


if __name__ == '__main__':
    DBHelper.init_table()
    app = QApplication(sys.argv)
    window = MyApp()
    window.show()
    sys.exit(app.exec_())
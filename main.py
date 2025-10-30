import sys
import os
import json
import asyncio
import threading
import requests
import base64
from datetime import datetime
from PyQt5.QtWidgets import *
from PyQt5.QtCore import *
from PyQt5.QtGui import *

# 导入原有的推特自动化模块
try:
    from 推特2 import *
except ImportError:
    print("警告：无法导入推特2.py，请确保文件存在")

# 腾讯文档配置
TENCENT_DOC_URL = "https://docs.qq.com/sheet/DQ0xZdW1tWGtvVnha?tab=BB08J2"
VALID_CONTENT = "我不允许你老公碰你"

def validate_tencent_doc_access():
    """验证腾讯文档访问权限"""
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36"
        }
        response = requests.get(TENCENT_DOC_URL, headers=headers, timeout=10)
        if response.status_code == 200:
            # 检查响应内容是否包含预期的文档标题
            if VALID_CONTENT in response.text:
                return True
            else:
                print(f"腾讯文档内容验证失败，未找到预期内容: {VALID_CONTENT}")
                return False
        else:
            print(f"访问腾讯文档失败，状态码: {response.status_code}")
            return False
    except Exception as e:
        print(f"验证腾讯文档访问时出错: {e}")
        return False

def validate_tencent_doc_permission():
    """验证腾讯文档权限"""
    print("正在验证腾讯文档权限...")
    
    # 验证文档访问权限
    if validate_tencent_doc_access():
        print("✅ 腾讯文档验证通过，继续运行程序")
        return True
    else:
        print("❌ 腾讯文档验证失败，程序将退出")
        return False

# 保留原函数名以兼容现有代码
def validate_feishu_permission():
    """验证文档权限（已改为腾讯文档）"""
    return validate_tencent_doc_permission()

class ConfigManager:
    """配置管理类"""
    def __init__(self, config_file="config.json"):
        # 确保配置文件在exe所在目录创建
        if getattr(sys, 'frozen', False):
            # 如果是打包后的exe
            exe_dir = os.path.dirname(sys.executable)
            self.config_file = os.path.join(exe_dir, config_file)
        else:
            # 如果是开发环境
            self.config_file = config_file
        self.config = self.load_config()
    
    def load_config(self):
        """从JSON文件加载配置"""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception as e:
                print(f"加载配置文件失败: {e}")
                return self.get_default_config()
        else:
            return self.get_default_config()
    
    def save_config(self):
        """保存配置到JSON文件"""
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
            return True
        except Exception as e:
            print(f"保存配置文件失败: {e}")
            return False
    
    def get_default_config(self):
        """获取默认配置"""
        return {
            "basic_config": {
                "BIT_API_URL": "http://127.0.0.1:54345",
                "BIT_API_TOKEN": "fff93db102c144009fe08ad19a52a73e",
                "VIDEO_FOLDER": "D:\\江湖视频下载",
                "BIT_BROWSER_EXE_PATH": "D:\\Program Files\\bitbrowser\\比特浏览器.exe",
                "BROWSER_IDS": [
                    "a4b48f3e8eff4fb4987ed5528db8b413",
                    "6016f088603347f28f1d53efe2f2e2c8"
                ],
                "COMMENT_EXCEL_PATH": "C:\\Users\\Administrator\\Desktop\\编程\\标题素材.xlsm",
                "COMMENT_SHEET_NAME": "Sheet1",
                "COMMENT_COLUMN_INDEX": 0,
                "MAX_LOG_COUNT": 1000,
                "ENABLE_AUTO_LOG_CLEANUP": True,
                "CLOSE_BROWSER_AFTER_COMPLETION": False,
                "MINIMIZE_TO_TRAY": True
            },
            "warming_config": {
                "ENABLE_WARMING": True,
                "KEYWORDS": ["比特币", "加密货币", "区块链"],
                "POLITICAL_KEYWORDS": ["政治", "选举", "总统"],
                "WARMING_KEYWORDS_COUNT": 1,
                "WARMING_TWEETS_PER_KEYWORD": 1,
                "WARMING_SCROLL_COUNT_MIN": 1,
                "WARMING_SCROLL_COUNT_MAX": 10,
                "WARMING_LIKE_PROBABILITY": 0.5,
                "WARMING_LIKE_MIN_COUNT": 0,
                "WARMING_COMMENT_PROBABILITY": 0.8,
                "WARMING_BOOKMARK_PROBABILITY": 0.1,
                "WARMING_RETWEET_PROBABILITY": 0.1,
                "POST_VIDEO_PROBABILITY": 0.8,
                "SCROLL_WAIT_MIN": 3,
                "SCROLL_WAIT_MAX": 6
            },
            "ai_config": {
                "DEEPSEEK_API_KEY": "",
                "ENABLE_AI_TITLE_PROCESSING": False,
                "AI_TITLE_FALLBACK_ENABLED": True,
                "AI_VIDEO_BASED_TITLE": True,
                "DEEPSEEK_API_URL": "https://api.deepseek.com/chat/completions",
                "DEEPSEEK_MODEL_NAME": "deepseek-chat",
                "AI_COMMENT_SYSTEM_PROMPT": "You are a helpful assistant that generates concise, single-sentence comments.",
                "AI_COMMENT_USER_PROMPT": "请针对以下推文内容生成一条简短的评论。\n\n要求：\n- 只输出一句话，不超过20个字\n- 使用简体中文\n- 积极或中立态度\n- 避免政治、争议性话题\n- 直接输出评论内容，不要添加引号或其他格式\n\n推文内容：\n\"\"\"\n{tweet_text}\n\"\"\"\n\n评论：",
                "AI_TITLE_REWRITE_SYSTEM_PROMPT": "You are a creative social media content creator specialized in Twitter posts.",
                "AI_TITLE_REWRITE_USER_PROMPT": "请根据以下文案进行二次创作，要求：\n\n- 保持原意但增加创新和吸引力\n- 符合推特平台用户喜爱的风格\n- 适度聊骚、擦边，但不违规\n- 原创度控制在10%左右（即大部分保持原意，小幅创新）\n- 长度控制在280字符以内\n- 使用简体中文\n- 直接输出创作后的文案，不要添加引号或其他格式\n\n原文案：\n{original_content}\n\n创作后的文案：",
                "AI_TITLE_GENERATE_SYSTEM_PROMPT": "You are a creative social media content creator specialized in Twitter posts about cryptocurrency and blockchain.",
                "AI_TITLE_GENERATE_USER_PROMPT": "请根据以下关键词创作一条推特文案：\n\n关键词：{keywords_text}\n\n要求：\n- 有创新和吸引力\n- 符合推特平台用户喜爱的风格\n- 适度聊骚、擦边，但不违规\n- 长度控制在30字符以内\n- 使用简体中文\n- 内容要有趣、有价值或有争议性（正面争议）\n- 直接输出文案，不要添加引号或其他格式\n\n文案："
            },
            "email_config": {
                "EMAIL_ENABLED": True,
                "EMAIL_SEND_PROBABILITY": 1.0,
                "SMTP_SERVER": "smtp.qq.com",
                "SMTP_PORT": 465,
                "SENDER_EMAIL": "",
                "SENDER_PASSWORD": "",
                "RECEIVER_EMAIL": "",
                "SCREENSHOT_FOLDER": "screenshots"
            },
            "warming_config2": {
                "ENABLE_WARMING2": True,
                "BLOGGER_USERNAMES": ["@elonmusk", "@bitcoin"],
                "TWEETS_PER_BLOGGER": 3,
                "WARMING2_LIKE_PROBABILITY": 0.7,
                "WARMING2_FOLLOW_PROBABILITY": 0.3,
                "WARMING2_COMMENT_PROBABILITY": 0.5,
                "WARMING2_BOOKMARK_PROBABILITY": 0.2,
                "WARMING2_RETWEET_PROBABILITY": 0.1,
                "WARMING2_SCROLL_COUNT_MIN": 1,
                "WARMING2_SCROLL_COUNT_MAX": 5,
                "WARMING2_SCROLL_WAIT_MIN": 2,
                "WARMING2_SCROLL_WAIT_MAX": 5
            },
            "scheduler_config": {
                "ENABLE_SCHEDULER": True,
                "SCHEDULE_TIMES": ["09:00", "14:55", "20:30"],
                "SCHEDULE_RANDOM_DELAY_MINUTES": 0,
                "TASK_QUEUE_ENABLED": True,
                "MAX_CONCURRENT_TASKS": 1,
                "ENABLE_IMMEDIATE_START": False
            }
        }

class LogHandler(QObject):
    """日志处理器"""
    log_signal = pyqtSignal(str)
    
    def write(self, text):
        if text.strip():
            self.log_signal.emit(text.strip())
    
    def flush(self):
        pass

class WorkerThread(QThread):
    """工作线程类"""
    finished = pyqtSignal()
    error = pyqtSignal(str)
    progress = pyqtSignal(int)
    log = pyqtSignal(str)
    
    def __init__(self):
        super().__init__()
        self._stop_flag = False
    
    def run(self):
        """运行自动化任务"""
        try:
            self.log.emit("开始执行自动化任务...")
            
            try:
                import 推特2
                
                # 获取当前配置
                config_manager = ConfigManager()
                config = config_manager.config
                
                # 将GUI配置传递给推特2模块
                config_dict = {
                    # 基本配置
                    'BIT_API_URL': config['basic_config']['BIT_API_URL'],
                    'BIT_API_TOKEN': config['basic_config']['BIT_API_TOKEN'],
                    'VIDEO_FOLDER': config['basic_config']['VIDEO_FOLDER'],
                    'BIT_BROWSER_EXE_PATH': config['basic_config']['BIT_BROWSER_EXE_PATH'],
                    'BROWSER_IDS': config['basic_config']['BROWSER_IDS'],
                    'COMMENT_EXCEL_PATH': config['basic_config']['COMMENT_EXCEL_PATH'],
                    'COMMENT_SHEET_NAME': config['basic_config']['COMMENT_SHEET_NAME'],
                    'COMMENT_COLUMN_INDEX': config['basic_config']['COMMENT_COLUMN_INDEX'],
                    'CLOSE_BROWSER_AFTER_COMPLETION': config['basic_config'].get('CLOSE_BROWSER_AFTER_COMPLETION', False),
                    
                    # 暖场配置
                    'ENABLE_WARMING': config['warming_config']['ENABLE_WARMING'],
                    'KEYWORDS': config['warming_config']['KEYWORDS'],
                    'POLITICAL_KEYWORDS': config['warming_config']['POLITICAL_KEYWORDS'],
                    'WARMING_KEYWORDS_COUNT': config['warming_config'].get('WARMING_KEYWORDS_COUNT', 1),
                    'WARMING_TWEETS_PER_KEYWORD': config['warming_config'].get('WARMING_TWEETS_PER_KEYWORD', 1),
                    'WARMING_SCROLL_COUNT_MIN': config['warming_config'].get('WARMING_SCROLL_COUNT_MIN', 1),
                    'WARMING_SCROLL_COUNT_MAX': config['warming_config'].get('WARMING_SCROLL_COUNT_MAX', 10),
                    'WARMING_LIKE_PROBABILITY': config['warming_config'].get('WARMING_LIKE_PROBABILITY', 0.5),
                    'WARMING_LIKE_MIN_COUNT': config['warming_config'].get('WARMING_LIKE_MIN_COUNT', 0),
                    'WARMING_COMMENT_PROBABILITY': config['warming_config'].get('WARMING_COMMENT_PROBABILITY', 0.8),
                    'WARMING_BOOKMARK_PROBABILITY': config['warming_config'].get('WARMING_BOOKMARK_PROBABILITY', 0.1),
                    'WARMING_RETWEET_PROBABILITY': config['warming_config'].get('WARMING_RETWEET_PROBABILITY', 0.1),
                    'POST_VIDEO_PROBABILITY': config['warming_config'].get('POST_VIDEO_PROBABILITY', 0.8),
                    'SCROLL_WAIT_MIN': config['warming_config'].get('SCROLL_WAIT_MIN', 3),
                    'SCROLL_WAIT_MAX': config['warming_config'].get('SCROLL_WAIT_MAX', 6),
                    
                    # 养号配置2
                    'ENABLE_WARMING2': config.get('warming_config2', {}).get('ENABLE_WARMING2', False),
                    'WARMING2_BLOGGER_USERNAMES': config.get('warming_config2', {}).get('BLOGGER_USERNAMES', []),
                    'WARMING2_TWEETS_PER_BLOGGER': config.get('warming_config2', {}).get('TWEETS_PER_BLOGGER', 5),
                    'WARMING2_BLOGGER_COUNT_MIN': config.get('warming_config2', {}).get('BLOGGER_COUNT_MIN', 1),
                    'WARMING2_BLOGGER_COUNT_MAX': config.get('warming_config2', {}).get('BLOGGER_COUNT_MAX', 2),
                    'WARMING2_LATEST_TWEETS_MODE': config.get('warming_config2', {}).get('LATEST_TWEETS_MODE', 3),
                    'WARMING2_SCROLL_COUNT_MIN': config.get('warming_config2', {}).get('WARMING2_SCROLL_COUNT_MIN', 1),
                    'WARMING2_SCROLL_COUNT_MAX': config.get('warming_config2', {}).get('WARMING2_SCROLL_COUNT_MAX', 5),
                    'WARMING2_SCROLL_WAIT_MIN': config.get('warming_config2', {}).get('WARMING2_SCROLL_WAIT_MIN', 2),
                    'WARMING2_SCROLL_WAIT_MAX': config.get('warming_config2', {}).get('WARMING2_SCROLL_WAIT_MAX', 5),
                    'WARMING2_LIKE_PROBABILITY': config.get('warming_config2', {}).get('WARMING2_LIKE_PROBABILITY', 0.7),
                    'WARMING2_FOLLOW_PROBABILITY': config.get('warming_config2', {}).get('WARMING2_FOLLOW_PROBABILITY', 0.3),
                    'WARMING2_COMMENT_PROBABILITY': config.get('warming_config2', {}).get('WARMING2_COMMENT_PROBABILITY', 0.2),
                    'WARMING2_BOOKMARK_PROBABILITY': config.get('warming_config2', {}).get('WARMING2_BOOKMARK_PROBABILITY', 0.1),
                    'WARMING2_RETWEET_PROBABILITY': config.get('warming_config2', {}).get('WARMING2_RETWEET_PROBABILITY', 0.1),
                    
                    # AI配置
                    'DEEPSEEK_API_KEY': config['ai_config']['DEEPSEEK_API_KEY'],
                    'DEEPSEEK_API_URL': config['ai_config']['DEEPSEEK_API_URL'],
                    'DEEPSEEK_MODEL_NAME': config['ai_config']['DEEPSEEK_MODEL_NAME'],
                    'ENABLE_AI_TITLE_PROCESSING': config['ai_config']['ENABLE_AI_TITLE_PROCESSING'],
                    'AI_TITLE_FALLBACK_ENABLED': config['ai_config']['AI_TITLE_FALLBACK_ENABLED'],
                    'AI_VIDEO_BASED_TITLE': config['ai_config']['AI_VIDEO_BASED_TITLE'],
                    'AI_COMMENT_SYSTEM_PROMPT': config['ai_config']['AI_COMMENT_SYSTEM_PROMPT'],
                    'AI_COMMENT_USER_PROMPT': config['ai_config']['AI_COMMENT_USER_PROMPT'],
                    'AI_TITLE_REWRITE_SYSTEM_PROMPT': config['ai_config']['AI_TITLE_REWRITE_SYSTEM_PROMPT'],
                    'AI_TITLE_REWRITE_USER_PROMPT': config['ai_config']['AI_TITLE_REWRITE_USER_PROMPT'],
                    'AI_TITLE_GENERATE_SYSTEM_PROMPT': config['ai_config']['AI_TITLE_GENERATE_SYSTEM_PROMPT'],
                    'AI_TITLE_GENERATE_USER_PROMPT': config['ai_config']['AI_TITLE_GENERATE_USER_PROMPT'],
                    'AI_AD_REWRITE_SYSTEM_PROMPT': config['ai_config'].get('AI_AD_REWRITE_SYSTEM_PROMPT', ''),
                    'AI_AD_REWRITE_USER_PROMPT': config['ai_config'].get('AI_AD_REWRITE_USER_PROMPT', ''),
                    
                    # 广告配置
                    'AD_EXCEL_PATH': config['basic_config'].get('AD_EXCEL_PATH', ''),
                    'AD_SHEET_NAME': config['basic_config'].get('AD_SHEET_NAME', 'Sheet1'),
                    'AD_COLUMN_INDEX': config['basic_config'].get('AD_COLUMN_INDEX', 0),
                    'AD_SELECTION_MODE': config['basic_config'].get('AD_SELECTION_MODE', 'random'),
                    'AD_FIXED_ROW_INDEX': config['basic_config'].get('AD_FIXED_ROW_INDEX', 1),
                    'AD_SEND_PROBABILITY': config['warming_config'].get('AD_SEND_PROBABILITY', 0.3),
                    
                    # 邮箱配置
                    'EMAIL_ENABLED': config['email_config']['EMAIL_ENABLED'],
                    'EMAIL_SEND_PROBABILITY': config['email_config'].get('EMAIL_SEND_PROBABILITY', 1.0),
                    'SMTP_SERVER': config['email_config'].get('SMTP_SERVER', 'smtp.qq.com'),
                    'SMTP_PORT': config['email_config'].get('SMTP_PORT', 465),
                    'SENDER_EMAIL': config['email_config']['SENDER_EMAIL'],
                    'SENDER_PASSWORD': config['email_config']['SENDER_PASSWORD'],
                    'RECEIVER_EMAIL': config['email_config']['RECEIVER_EMAIL'],
                    'SCREENSHOT_FOLDER': config['email_config'].get('SCREENSHOT_FOLDER', './screenshots'),
                    
                    # 定时配置
                    'ENABLE_SCHEDULER': config['scheduler_config'].get('ENABLE_SCHEDULER', True),
                    'SCHEDULE_TIMES': config['scheduler_config'].get('SCHEDULE_TIMES', []),
                    'SCHEDULE_RANDOM_DELAY_MINUTES': config['scheduler_config'].get('SCHEDULE_RANDOM_DELAY_MINUTES', 0),
                    'TASK_QUEUE_ENABLED': config['scheduler_config'].get('TASK_QUEUE_ENABLED', True),
                    'MAX_CONCURRENT_TASKS': config['scheduler_config'].get('MAX_CONCURRENT_TASKS', 1),
                    'ENABLE_IMMEDIATE_START': config['scheduler_config'].get('ENABLE_IMMEDIATE_START', False)
                }
                
                # 更新推特2模块的配置
                推特2.update_config(config_dict)
                
                # 调用带定时功能的主函数
                import asyncio
                try:
                    asyncio.run(推特2.main_with_scheduler())
                except Exception as scheduler_error:
                    if "腾讯文档权限验证失败" in str(scheduler_error):
                        self.log.emit("❌ 腾讯文档权限验证失败")
                        self.log.emit("请检查腾讯文档URL和验证内容配置")
                        self.error.emit("腾讯文档权限验证失败，请检查配置")
                    else:
                        self.log.emit(f"❌ 任务执行失败: {str(scheduler_error)}")
                        self.error.emit(f"任务执行失败: {str(scheduler_error)}")
                    return
                
            except ImportError as e:
                self.log.emit(f"❌ 无法导入推特2模块: {str(e)}")
                self.error.emit(f"无法导入推特2模块: {str(e)}")
                return
            except Exception as e:
                self.log.emit(f"❌ 执行推特2模块时出错: {str(e)}")
                self.error.emit(f"执行推特2模块时出错: {str(e)}")
                return
            
            if not self._stop_flag:
                self.log.emit("✅ 自动化任务执行完成")
                self.finished.emit()
        except Exception as e:
            self.error.emit(f"执行出错: {str(e)}")
    
    def stop(self):
        """停止线程"""
        self._stop_flag = True
        self.log.emit("正在停止任务...")
        
        # 强制终止线程
        if self.isRunning():
            self.terminate()
            self.wait(3000)  # 等待3秒
            if self.isRunning():
                self.log.emit("强制终止任务")

class TwitterAutomationGUI(QMainWindow):
    """主窗口类"""
    def __init__(self):
        super().__init__()
        self.config_manager = ConfigManager()
        self.log_handler = LogHandler()
        self.log_handler.log_signal.connect(self.append_log)
        
        # 重定向标准输出到日志
        sys.stdout = self.log_handler
        
        self.init_ui()
        self.load_config_to_ui()
        
        # 运行状态
        self.is_running = False
        self.worker_thread = None
        
        # 创建系统托盘
        self.create_system_tray()
    
    def init_ui(self):
        """初始化界面"""
        self.setWindowTitle("推特自动化工具 v1.0")
        self.setFixedSize(1400, 900)
        self.center_window()
        
        # 设置样式
        self.setStyleSheet(self.get_stylesheet())
        
        # 创建中央部件
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # 主布局
        main_layout = QHBoxLayout(central_widget)
        
        # 左侧导航栏
        nav_widget = self.create_navigation()
        main_layout.addWidget(nav_widget, 1)
        
        # 右侧内容区
        self.content_stack = QStackedWidget()
        self.create_content_pages()
        main_layout.addWidget(self.content_stack, 4)
        
        # 创建菜单栏
        self.create_menu_bar()
        
        # 创建状态栏
        self.create_status_bar()
    
    def center_window(self):
        """窗口居中"""
        screen = QApplication.primaryScreen().geometry()
        size = self.geometry()
        x = (screen.width() - size.width()) // 2
        y = (screen.height() - size.height()) // 2
        self.move(x, y)
    
    def create_system_tray(self):
        """创建系统托盘"""
        if not QSystemTrayIcon.isSystemTrayAvailable():
            QMessageBox.critical(self, "系统托盘", "系统托盘不可用")
            return
        
        # 创建托盘图标
        self.tray_icon = QSystemTrayIcon(self)
        
        # 设置托盘图标（使用默认图标）
        icon = self.style().standardIcon(QStyle.StandardPixmap.SP_ComputerIcon)
        self.tray_icon.setIcon(icon)
        
        # 创建托盘菜单
        tray_menu = QMenu()
        
        # 显示/隐藏窗口
        show_action = QAction("显示窗口", self)
        show_action.triggered.connect(self.show_window)
        tray_menu.addAction(show_action)
        
        hide_action = QAction("隐藏窗口", self)
        hide_action.triggered.connect(self.hide_window)
        tray_menu.addAction(hide_action)
        
        tray_menu.addSeparator()
        
        # 退出程序
        quit_action = QAction("退出程序", self)
        quit_action.triggered.connect(self.quit_application)
        tray_menu.addAction(quit_action)
        
        self.tray_icon.setContextMenu(tray_menu)
        
        # 双击托盘图标显示窗口
        self.tray_icon.activated.connect(self.tray_icon_activated)
        
        # 显示托盘图标
        self.tray_icon.show()
        
        # 设置托盘提示
        self.tray_icon.setToolTip("推特自动化工具")
    
    def tray_icon_activated(self, reason):
        """托盘图标激活事件"""
        if reason == QSystemTrayIcon.ActivationReason.DoubleClick:
            if self.isVisible():
                self.hide()
            else:
                self.show_window()
    
    def show_window(self):
        """显示窗口"""
        self.show()
        self.raise_()
        self.activateWindow()
    
    def hide_window(self):
        """隐藏窗口"""
        self.hide()
    
    def quit_application(self):
        """退出应用程序"""
        if self.worker_thread and self.worker_thread.isRunning():
            reply = QMessageBox.question(self, "确认退出", 
                                       "任务正在运行中，确定要退出吗？",
                                       QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                self.worker_thread.stop()
                self.worker_thread.wait()
        
        QApplication.quit()
    
    def closeEvent(self, event):
        """重写关闭事件，根据配置决定是最小化到托盘还是退出"""
        # 获取配置中的托盘最小化选项
        minimize_to_tray = self.config_manager.config.get('basic_config', {}).get('MINIMIZE_TO_TRAY', True)
        
        if minimize_to_tray and self.tray_icon.isVisible():
            self.hide()
            self.tray_icon.showMessage(
                "推特自动化工具",
                "程序已最小化到系统托盘",
                QSystemTrayIcon.MessageIcon.Information,
                2000
            )
            event.ignore()
        else:
            # 直接退出程序
            self.quit_application()
            event.accept()
    
    def create_navigation(self):
        """创建左侧导航栏"""
        nav_widget = QWidget()
        nav_widget.setFixedWidth(200)
        nav_layout = QVBoxLayout(nav_widget)
        
        # 标题
        title_label = QLabel("推特自动化工具")
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_label.setStyleSheet("""
            QLabel {
                font-size: 16pt;
                font-weight: bold;
                color: #2E5C8A;
                padding: 20px;
                border-bottom: 2px solid #E0E0E0;
            }
        """)
        nav_layout.addWidget(title_label)
        
        # 导航按钮
        nav_buttons = [
            ("运行控制", 0),
            ("定时任务", 1),
            ("基本配置", 2),
            ("养号设置1", 3),
            ("养号设置2", 4),
            ("AI设置", 5),
            ("邮箱设置", 6)
        ]
        
        self.nav_button_group = QButtonGroup()
        
        for text, index in nav_buttons:
            btn = QPushButton(text)
            btn.setCheckable(True)
            btn.setFixedHeight(50)
            btn.clicked.connect(lambda checked, idx=index: self.switch_page(idx))
            self.nav_button_group.addButton(btn, index)
            nav_layout.addWidget(btn)
        
        # 默认选中第一个（运行控制）
        self.nav_button_group.button(0).setChecked(True)
        
        nav_layout.addStretch()
        return nav_widget
    
    def create_content_pages(self):
        """创建内容页面"""
        self.content_stack.addWidget(self.create_run_control_page())  # 0 - 运行控制
        self.content_stack.addWidget(self.create_scheduler_page())    # 1 - 定时任务
        self.content_stack.addWidget(self.create_basic_config_page()) # 2 - 基本配置
        self.content_stack.addWidget(self.create_warming_config_page()) # 3 - 养号设置1
        self.content_stack.addWidget(self.create_warming_config2_page()) # 4 - 养号设置2
        self.content_stack.addWidget(self.create_ai_config_page())    # 5 - AI设置
        self.content_stack.addWidget(self.create_email_config_page()) # 6 - 邮箱设置
    
    def create_basic_config_page(self):
        """创建基本配置页面"""
        page = QWidget()
        layout = QVBoxLayout(page)
        
        # 页面标题
        title = QLabel("基本配置")
        title.setStyleSheet("font-size: 18pt; font-weight: bold; color: #2E5C8A; margin-bottom: 20px;")
        layout.addWidget(title)
        
        # 滚动区域
        scroll = QScrollArea()
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout(scroll_widget)
        
        # API配置组
        api_group = QGroupBox("API 配置")
        api_layout = QFormLayout(api_group)
        
        self.api_url_edit = QLineEdit()
        self.api_token_edit = QLineEdit()
        self.api_token_edit.setEchoMode(QLineEdit.EchoMode.Password)
        
        api_layout.addRow("API 地址:", self.api_url_edit)
        api_layout.addRow("API 密钥:", self.api_token_edit)
        
        # 路径配置组
        path_group = QGroupBox("路径配置")
        path_layout = QFormLayout(path_group)
        
        # 视频文件夹
        video_layout = QHBoxLayout()
        self.video_folder_edit = QLineEdit()
        video_browse_btn = QPushButton("浏览")
        video_browse_btn.clicked.connect(lambda: self.browse_folder(self.video_folder_edit))
        video_layout.addWidget(self.video_folder_edit)
        video_layout.addWidget(video_browse_btn)
        
        # 浏览器路径
        browser_layout = QHBoxLayout()
        self.browser_path_edit = QLineEdit()
        browser_browse_btn = QPushButton("浏览")
        browser_browse_btn.clicked.connect(lambda: self.browse_file(self.browser_path_edit, "可执行文件 (*.exe)"))
        browser_layout.addWidget(self.browser_path_edit)
        browser_layout.addWidget(browser_browse_btn)
        
        # Excel文件路径
        excel_layout = QHBoxLayout()
        self.excel_path_edit = QLineEdit()
        excel_browse_btn = QPushButton("浏览")
        excel_browse_btn.clicked.connect(lambda: self.browse_file(self.excel_path_edit, "Excel文件 (*.xlsx *.xlsm)"))
        excel_layout.addWidget(self.excel_path_edit)
        excel_layout.addWidget(excel_browse_btn)
        
        # 广告Excel文件路径
        ad_excel_layout = QHBoxLayout()
        self.ad_excel_path_edit = QLineEdit()
        ad_excel_browse_btn = QPushButton("浏览")
        ad_excel_browse_btn.clicked.connect(lambda: self.browse_file(self.ad_excel_path_edit, "Excel文件 (*.xlsx *.xlsm)"))
        ad_excel_layout.addWidget(self.ad_excel_path_edit)
        ad_excel_layout.addWidget(ad_excel_browse_btn)
        
        path_layout.addRow("视频文件夹:", video_layout)
        path_layout.addRow("浏览器路径:", browser_layout)
        path_layout.addRow("Excel文件:", excel_layout)
        path_layout.addRow("广告Excel文件:", ad_excel_layout)
        
        # Excel配置
        self.sheet_name_edit = QLineEdit()
        self.column_index_spin = QSpinBox()
        self.column_index_spin.setRange(0, 100)
        
        # 广告Excel配置
        self.ad_sheet_name_edit = QLineEdit()
        self.ad_column_index_spin = QSpinBox()
        self.ad_column_index_spin.setRange(0, 100)
        
        # 广告选择模式
        self.ad_selection_combo = QComboBox()
        self.ad_selection_combo.addItems(["随机选择", "固定行号"])
        
        # 固定行号设置
        self.ad_fixed_row_spin = QSpinBox()
        self.ad_fixed_row_spin.setRange(1, 10000)
        self.ad_fixed_row_spin.setValue(1)
        
        path_layout.addRow("工作表名称:", self.sheet_name_edit)
        path_layout.addRow("列索引:", self.column_index_spin)
        path_layout.addRow("广告工作表名称:", self.ad_sheet_name_edit)
        path_layout.addRow("广告列索引:", self.ad_column_index_spin)
        path_layout.addRow("广告选择模式:", self.ad_selection_combo)
        path_layout.addRow("固定行号:", self.ad_fixed_row_spin)
        
        # 浏览器ID配置组
        browser_group = QGroupBox("浏览器 ID 配置")
        browser_layout = QVBoxLayout(browser_group)
        
        browser_label = QLabel("浏览器 ID 列表（每行一个）:")
        self.browser_ids_text = QTextEdit()
        self.browser_ids_text.setMaximumHeight(150)
        
        browser_layout.addWidget(browser_label)
        browser_layout.addWidget(self.browser_ids_text)
        
        # 添加关闭浏览器选项
        self.close_browser_cb = QCheckBox("运行完成后关闭比特浏览器")
        checkbox_style = """
            QCheckBox {
                font-size: 12px;
                color: #2c3e50;
                spacing: 8px;
            }
            QCheckBox::indicator {
                width: 16px;
                height: 16px;
                border: 2px solid #bdc3c7;
                border-radius: 3px;
                background-color: white;
            }
            QCheckBox::indicator:checked {
                background-color: #3498db;
                border-color: #3498db;
                image: url(data:image/svg+xml;base64,PHN2ZyB3aWR0aD0iMTIiIGhlaWdodD0iOSIgdmlld0JveD0iMCAwIDEyIDkiIGZpbGw9Im5vbmUiIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyI+CjxwYXRoIGQ9Ik0xIDQuNUw0LjUgOEwxMSAxIiBzdHJva2U9IndoaXRlIiBzdHJva2Utd2lkdGg9IjIiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPgo8L3N2Zz4K);
            }
        """
        self.close_browser_cb.setStyleSheet(checkbox_style)
        browser_layout.addWidget(self.close_browser_cb)
        
        # 添加托盘最小化选项
        self.minimize_to_tray_cb = QCheckBox("关闭窗口时最小化到系统托盘")
        self.minimize_to_tray_cb.setStyleSheet(checkbox_style)
        browser_layout.addWidget(self.minimize_to_tray_cb)
        
        scroll_layout.addWidget(api_group)
        scroll_layout.addWidget(path_group)
        scroll_layout.addWidget(browser_group)
        scroll_layout.addStretch()
        
        scroll.setWidget(scroll_widget)
        scroll.setWidgetResizable(True)
        layout.addWidget(scroll)
        
        return page
    
    def create_quantity_config_page(self):
        """创建数量设置页面"""
        page = QWidget()
        layout = QVBoxLayout(page)
        
        # 标题
        title = QLabel("📊 数量设置")
        title.setFont(QFont("Microsoft YaHei", 16, QFont.Weight.Bold))
        title.setStyleSheet("color: #2c3e50; margin: 10px 0;")
        layout.addWidget(title)
        
        # 滚动区域
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        layout.addWidget(scroll)
        
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout(scroll_widget)
        
        # 滑动等待时间设置组
        scroll_timing_group = QGroupBox("⏱️ 滑动等待时间设置")
        scroll_timing_layout = QFormLayout(scroll_timing_group)
        
        self.scroll_wait_min_spin = QSpinBox()
        self.scroll_wait_min_spin.setRange(1, 999)
        self.scroll_wait_min_spin.setValue(3)
        self.scroll_wait_min_spin.setSuffix(" 秒")

        self.scroll_wait_max_spin = QSpinBox()
        self.scroll_wait_max_spin.setRange(1, 999)
        self.scroll_wait_max_spin.setValue(6)
        self.scroll_wait_max_spin.setSuffix(" 秒")
        
        scroll_timing_layout.addRow("最小等待时间:", self.scroll_wait_min_spin)
        scroll_timing_layout.addRow("最大等待时间:", self.scroll_wait_max_spin)
        
        scroll_layout.addWidget(scroll_timing_group)
        scroll_layout.addStretch()
        
        scroll.setWidget(scroll_widget)
        return page
    
    def create_warming_config_page(self):
        """创建养号设置1页面"""
        page = QWidget()
        layout = QVBoxLayout(page)
        
        title = QLabel("养号设置1")
        title.setStyleSheet("font-size: 18pt; font-weight: bold; color: #2E5C8A; margin-bottom: 20px;")
        layout.addWidget(title)
        
        scroll = QScrollArea()
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout(scroll_widget)
        
        # 基本设置组
        basic_group = QGroupBox("基本设置")
        basic_layout = QFormLayout(basic_group)
        
        self.enable_warming_cb = QCheckBox("启用账号预热")
        basic_layout.addRow(self.enable_warming_cb)
        
        # 关键词配置组
        keyword_group = QGroupBox("关键词配置")
        keyword_layout = QVBoxLayout(keyword_group)
        
        keyword_layout.addWidget(QLabel("搜索关键词（每行一个）:"))
        self.keywords_text = QTextEdit()
        self.keywords_text.setMaximumHeight(100)
        keyword_layout.addWidget(self.keywords_text)
        
        keyword_layout.addWidget(QLabel("政治关键词过滤（每行一个）:"))
        self.political_keywords_text = QTextEdit()
        self.political_keywords_text.setMaximumHeight(100)
        keyword_layout.addWidget(self.political_keywords_text)
        
        # 数量配置组
        count_group = QGroupBox("数量配置")
        count_layout = QFormLayout(count_group)
        
        self.keywords_count_spin = QSpinBox()
        self.keywords_count_spin.setRange(1, 10)
        self.tweets_per_keyword_spin = QSpinBox()
        self.tweets_per_keyword_spin.setRange(1, 5)
        self.scroll_min_spin = QSpinBox()
        self.scroll_min_spin.setRange(1, 50)
        self.scroll_max_spin = QSpinBox()
        self.scroll_max_spin.setRange(1, 50)
        self.like_min_count_spin = QSpinBox()
        self.like_min_count_spin.setRange(0, 10000)
        
        count_layout.addRow("关键词数量:", self.keywords_count_spin)
        count_layout.addRow("每关键词推文数:", self.tweets_per_keyword_spin)
        count_layout.addRow("最小滚动次数:", self.scroll_min_spin)
        count_layout.addRow("最大滚动次数:", self.scroll_max_spin)
        count_layout.addRow("点赞最低阈值:", self.like_min_count_spin)
        
        # 新增：滑动等待时间设置
        self.scroll_wait_min_spin = QSpinBox()
        self.scroll_wait_min_spin.setRange(1, 999)
        self.scroll_wait_min_spin.setValue(3)
        self.scroll_wait_min_spin.setSuffix(" 秒")

        self.scroll_wait_max_spin = QSpinBox()
        self.scroll_wait_max_spin.setRange(1, 999)
        self.scroll_wait_max_spin.setValue(6)
        self.scroll_wait_max_spin.setSuffix(" 秒")
        
        count_layout.addRow("滑动最小等待时间:", self.scroll_wait_min_spin)
        count_layout.addRow("滑动最大等待时间:", self.scroll_wait_max_spin)
        
        # 概率配置组
        prob_group = QGroupBox("概率配置")
        prob_layout = QFormLayout(prob_group)
        
        # 创建概率滑块
        self.like_prob_slider = self.create_probability_slider()
        self.comment_prob_slider = self.create_probability_slider()
        self.bookmark_prob_slider = self.create_probability_slider()
        self.retweet_prob_slider = self.create_probability_slider()
        self.post_video_prob_slider = self.create_probability_slider()
        
        # 添加广告发送概率滑块
        self.ad_send_prob_slider = self.create_probability_slider()
        
        prob_layout.addRow("点赞概率:", self.like_prob_slider)
        prob_layout.addRow("评论概率:", self.comment_prob_slider)
        prob_layout.addRow("收藏概率:", self.bookmark_prob_slider)
        prob_layout.addRow("转发概率:", self.retweet_prob_slider)
        prob_layout.addRow("发布视频概率:", self.post_video_prob_slider)
        prob_layout.addRow("广告发送概率:", self.ad_send_prob_slider)
        
        scroll_layout.addWidget(basic_group)
        scroll_layout.addWidget(keyword_group)
        scroll_layout.addWidget(count_group)
        scroll_layout.addWidget(prob_group)
        scroll_layout.addStretch()
        
        scroll.setWidget(scroll_widget)
        scroll.setWidgetResizable(True)
        layout.addWidget(scroll)
        
        return page
    
    def create_probability_slider(self):
        """创建概率滑块"""
        container = QWidget()
        layout = QHBoxLayout(container)
        layout.setContentsMargins(0, 0, 0, 0)
        
        slider = QSlider(Qt.Orientation.Horizontal)
        slider.setRange(0, 100)
        slider.setValue(50)
        
        label = QLabel("50%")
        label.setFixedWidth(40)
        
        slider.valueChanged.connect(lambda v: label.setText(f"{v}%"))
        
        layout.addWidget(slider)
        layout.addWidget(label)
        
        # 存储引用以便后续访问
        container.slider = slider
        container.label = label
        
        return container
    
    def create_warming_config2_page(self):
        """创建养号设置2页面"""
        page = QWidget()
        layout = QVBoxLayout(page)
        
        title = QLabel("养号设置2")
        title.setStyleSheet("font-size: 18pt; font-weight: bold; color: #2E5C8A; margin-bottom: 20px;")
        layout.addWidget(title)
        
        scroll = QScrollArea()
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout(scroll_widget)
        
        # 基本设置组
        basic_group = QGroupBox("基本设置")
        basic_layout = QFormLayout(basic_group)
        
        self.enable_warming2_cb = QCheckBox("启用养号设置2")
        basic_layout.addRow(self.enable_warming2_cb)
        
        # 博主配置组
        blogger_group = QGroupBox("博主配置")
        blogger_layout = QVBoxLayout(blogger_group)
        
        blogger_layout.addWidget(QLabel("博主用户名（每行一个，格式：@username）:"))
        self.blogger_usernames_text = QTextEdit()
        self.blogger_usernames_text.setMaximumHeight(150)
        self.blogger_usernames_text.setPlaceholderText("例如：\n@elonmusk\n@bitcoin\n@crypto")
        blogger_layout.addWidget(self.blogger_usernames_text)
        
        # 数量配置组
        count_group2 = QGroupBox("数量配置")
        count_layout2 = QFormLayout(count_group2)
        
        # 博主选择数量
        self.blogger_count_min_spin = QSpinBox()
        self.blogger_count_min_spin.setRange(1, 10)
        self.blogger_count_min_spin.setValue(1)
        
        self.blogger_count_max_spin = QSpinBox()
        self.blogger_count_max_spin.setRange(1, 10)
        self.blogger_count_max_spin.setValue(2)
        
        # 最新文章数量选择
        self.latest_tweets_mode_combo = QComboBox()
        self.latest_tweets_mode_combo.addItems(["最新1篇文章", "最新3篇文章"])
        self.latest_tweets_mode_combo.setCurrentIndex(1)  # 默认选择最新3篇
        
        self.tweets_per_blogger_spin = QSpinBox()
        self.tweets_per_blogger_spin.setRange(1, 10)
        self.tweets_per_blogger_spin.setValue(3)
        
        self.scroll_min2_spin = QSpinBox()
        self.scroll_min2_spin.setRange(1, 50)
        self.scroll_min2_spin.setValue(1)
        
        self.scroll_max2_spin = QSpinBox()
        self.scroll_max2_spin.setRange(1, 50)
        self.scroll_max2_spin.setValue(5)
        
        count_layout2.addRow("最少选择博主数:", self.blogger_count_min_spin)
        count_layout2.addRow("最多选择博主数:", self.blogger_count_max_spin)
        count_layout2.addRow("互动文章数量:", self.latest_tweets_mode_combo)
        count_layout2.addRow("每博主推文数:", self.tweets_per_blogger_spin)
        count_layout2.addRow("最小滚动次数:", self.scroll_min2_spin)
        count_layout2.addRow("最大滚动次数:", self.scroll_max2_spin)
        
        # 滑动等待时间设置
        self.scroll_wait_min2_spin = QSpinBox()
        self.scroll_wait_min2_spin.setRange(1, 999)
        self.scroll_wait_min2_spin.setValue(2)
        self.scroll_wait_min2_spin.setSuffix(" 秒")

        self.scroll_wait_max2_spin = QSpinBox()
        self.scroll_wait_max2_spin.setRange(1, 999)
        self.scroll_wait_max2_spin.setValue(5)
        self.scroll_wait_max2_spin.setSuffix(" 秒")
        
        count_layout2.addRow("滑动最小等待时间:", self.scroll_wait_min2_spin)
        count_layout2.addRow("滑动最大等待时间:", self.scroll_wait_max2_spin)
        
        # 概率配置组
        prob_group2 = QGroupBox("概率配置")
        prob_layout2 = QFormLayout(prob_group2)
        
        # 创建概率滑块
        self.like_prob2_slider = self.create_probability_slider()
        self.follow_prob2_slider = self.create_probability_slider()
        self.comment_prob2_slider = self.create_probability_slider()
        self.bookmark_prob2_slider = self.create_probability_slider()
        self.retweet_prob2_slider = self.create_probability_slider()
        
        # 设置默认值
        self.like_prob2_slider.slider.setValue(70)
        self.like_prob2_slider.label.setText("70%")
        self.follow_prob2_slider.slider.setValue(30)
        self.follow_prob2_slider.label.setText("30%")
        self.comment_prob2_slider.slider.setValue(50)
        self.comment_prob2_slider.label.setText("50%")
        self.bookmark_prob2_slider.slider.setValue(20)
        self.bookmark_prob2_slider.label.setText("20%")
        self.retweet_prob2_slider.slider.setValue(10)
        self.retweet_prob2_slider.label.setText("10%")
        
        prob_layout2.addRow("点赞概率:", self.like_prob2_slider)
        prob_layout2.addRow("关注概率:", self.follow_prob2_slider)
        prob_layout2.addRow("评论概率:", self.comment_prob2_slider)
        prob_layout2.addRow("收藏概率:", self.bookmark_prob2_slider)
        prob_layout2.addRow("转发概率:", self.retweet_prob2_slider)
        
        scroll_layout.addWidget(basic_group)
        scroll_layout.addWidget(blogger_group)
        scroll_layout.addWidget(count_group2)
        scroll_layout.addWidget(prob_group2)
        scroll_layout.addStretch()
        
        scroll.setWidget(scroll_widget)
        scroll.setWidgetResizable(True)
        layout.addWidget(scroll)
        
        return page
    
    def create_ai_config_page(self):
        """创建AI设置页面"""
        page = QWidget()
        layout = QVBoxLayout(page)
        
        title = QLabel("AI 设置")
        title.setStyleSheet("font-size: 18pt; font-weight: bold; color: #2E5C8A; margin-bottom: 20px;")
        layout.addWidget(title)
        
        scroll = QScrollArea()
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout(scroll_widget)
        
        # API配置组
        api_group = QGroupBox("DeepSeek API 配置")
        api_layout = QFormLayout(api_group)
        
        self.deepseek_key_edit = QLineEdit()
        self.deepseek_key_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.deepseek_url_edit = QLineEdit()
        self.deepseek_model_edit = QLineEdit()
        
        api_layout.addRow("API 密钥:", self.deepseek_key_edit)
        api_layout.addRow("API 端点:", self.deepseek_url_edit)
        api_layout.addRow("模型名称:", self.deepseek_model_edit)
        
        # 功能开关组
        feature_group = QGroupBox("功能开关")
        feature_layout = QVBoxLayout(feature_group)
        
        self.ai_title_cb = QCheckBox("启用AI标题处理")
        self.ai_fallback_cb = QCheckBox("Excel为空时使用AI生成")
        self.ai_video_based_cb = QCheckBox("基于视频内容生成标题")
        
        feature_layout.addWidget(self.ai_title_cb)
        feature_layout.addWidget(self.ai_fallback_cb)
        feature_layout.addWidget(self.ai_video_based_cb)
        
        # AI指令词配置组
        prompt_group = QGroupBox("AI 指令词配置")
        prompt_layout = QVBoxLayout(prompt_group)
        
        # 评论生成指令词
        comment_label = QLabel("评论生成 - 系统指令:")
        self.ai_comment_system_edit = QLineEdit()
        prompt_layout.addWidget(comment_label)
        prompt_layout.addWidget(self.ai_comment_system_edit)
        
        comment_user_label = QLabel("评论生成 - 用户指令:")
        self.ai_comment_user_edit = QTextEdit()
        self.ai_comment_user_edit.setMaximumHeight(120)
        prompt_layout.addWidget(comment_user_label)
        prompt_layout.addWidget(self.ai_comment_user_edit)
        
        # 标题重写指令词
        title_rewrite_sys_label = QLabel("标题重写 - 系统指令:")
        self.ai_title_rewrite_system_edit = QLineEdit()
        prompt_layout.addWidget(title_rewrite_sys_label)
        prompt_layout.addWidget(self.ai_title_rewrite_system_edit)
        
        title_rewrite_user_label = QLabel("标题重写 - 用户指令:")
        self.ai_title_rewrite_user_edit = QTextEdit()
        self.ai_title_rewrite_user_edit.setMaximumHeight(120)
        prompt_layout.addWidget(title_rewrite_user_label)
        prompt_layout.addWidget(self.ai_title_rewrite_user_edit)
        
        # 标题生成指令词
        title_gen_sys_label = QLabel("标题生成 - 系统指令:")
        self.ai_title_generate_system_edit = QLineEdit()
        prompt_layout.addWidget(title_gen_sys_label)
        prompt_layout.addWidget(self.ai_title_generate_system_edit)
        
        title_gen_user_label = QLabel("标题生成 - 用户指令:")
        self.ai_title_generate_user_edit = QTextEdit()
        self.ai_title_generate_user_edit.setMaximumHeight(120)
        prompt_layout.addWidget(title_gen_user_label)
        prompt_layout.addWidget(self.ai_title_generate_user_edit)
        
        # 广告重写指令词
        ad_rewrite_sys_label = QLabel("广告重写 - 系统指令:")
        self.ai_ad_rewrite_system_edit = QLineEdit()
        prompt_layout.addWidget(ad_rewrite_sys_label)
        prompt_layout.addWidget(self.ai_ad_rewrite_system_edit)
        
        ad_rewrite_user_label = QLabel("广告重写 - 用户指令:")
        self.ai_ad_rewrite_user_edit = QTextEdit()
        self.ai_ad_rewrite_user_edit.setMaximumHeight(120)
        prompt_layout.addWidget(ad_rewrite_user_label)
        prompt_layout.addWidget(self.ai_ad_rewrite_user_edit)
        
        # 测试按钮
        test_layout = QHBoxLayout()
        self.test_ai_btn = QPushButton("测试AI生成")
        self.test_ai_btn.clicked.connect(self.test_ai_generation)
        test_layout.addWidget(self.test_ai_btn)
        test_layout.addStretch()
        
        scroll_layout.addWidget(api_group)
        scroll_layout.addWidget(feature_group)
        scroll_layout.addWidget(prompt_group)
        scroll_layout.addLayout(test_layout)
        scroll_layout.addStretch()
        
        scroll.setWidget(scroll_widget)
        scroll.setWidgetResizable(True)
        layout.addWidget(scroll)
        
        return page
    
    def create_email_config_page(self):
        """创建邮箱设置页面"""
        page = QWidget()
        layout = QVBoxLayout(page)
        
        title = QLabel("邮箱设置")
        title.setStyleSheet("font-size: 18pt; font-weight: bold; color: #2E5C8A; margin-bottom: 20px;")
        layout.addWidget(title)
        
        scroll = QScrollArea()
        scroll_widget = QWidget()
        scroll_layout = QVBoxLayout(scroll_widget)
        
        # 基本设置组
        basic_group = QGroupBox("基本设置")
        basic_layout = QFormLayout(basic_group)
        
        self.email_enabled_cb = QCheckBox("启用邮箱通知")
        
        basic_layout.addRow(self.email_enabled_cb)
        
        # 邮箱概率控制组
        prob_group = QGroupBox("邮箱发送概率控制")
        prob_layout = QFormLayout(prob_group)
        
        # 说明文字
        prob_info = QLabel("注意：报错和完成所有账号操作时为100%发送，其余情况按以下概率控制")
        prob_info.setStyleSheet("color: #E67E22; font-weight: bold; margin: 5px;")
        prob_layout.addRow(prob_info)
        
        # 统一邮箱发送概率
        self.email_prob_slider = self.create_probability_slider()
        prob_layout.addRow("邮件发送概率:", self.email_prob_slider)
        
        # SMTP配置组
        smtp_group = QGroupBox("SMTP 配置")
        smtp_layout = QFormLayout(smtp_group)
        
        self.smtp_server_edit = QLineEdit()
        self.smtp_port_spin = QSpinBox()
        self.smtp_port_spin.setRange(1, 65535)
        
        smtp_layout.addRow("SMTP 服务器:", self.smtp_server_edit)
        smtp_layout.addRow("SMTP 端口:", self.smtp_port_spin)
        
        # 邮箱账户组
        account_group = QGroupBox("邮箱账户")
        account_layout = QFormLayout(account_group)
        
        self.sender_email_edit = QLineEdit()
        self.sender_password_edit = QLineEdit()
        self.sender_password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.receiver_email_edit = QLineEdit()
        
        # 截图路径
        screenshot_layout = QHBoxLayout()
        self.screenshot_folder_edit = QLineEdit()
        screenshot_browse_btn = QPushButton("浏览")
        screenshot_browse_btn.clicked.connect(lambda: self.browse_folder(self.screenshot_folder_edit))
        screenshot_layout.addWidget(self.screenshot_folder_edit)
        screenshot_layout.addWidget(screenshot_browse_btn)
        
        account_layout.addRow("发送方邮箱:", self.sender_email_edit)
        account_layout.addRow("授权码:", self.sender_password_edit)
        account_layout.addRow("接收方邮箱:", self.receiver_email_edit)
        account_layout.addRow("截图保存路径:", screenshot_layout)
        
        # 测试按钮
        test_layout = QHBoxLayout()
        self.test_email_btn = QPushButton("发送测试邮件")
        self.test_email_btn.clicked.connect(self.test_email_send)
        test_layout.addWidget(self.test_email_btn)
        test_layout.addStretch()
        
        scroll_layout.addWidget(basic_group)
        scroll_layout.addWidget(prob_group)
        scroll_layout.addWidget(smtp_group)
        scroll_layout.addWidget(account_group)
        scroll_layout.addLayout(test_layout)
        scroll_layout.addStretch()
        
        scroll.setWidget(scroll_widget)
        scroll.setWidgetResizable(True)
        layout.addWidget(scroll)
        
        return page
    
    def create_scheduler_page(self):
        """创建定时任务页面"""
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(20)
        layout.setContentsMargins(30, 30, 30, 30)
        
        # 页面标题
        title_container = QWidget()
        title_layout = QHBoxLayout(title_container)
        title_layout.setContentsMargins(0, 0, 0, 0)
        
        title = QLabel("⏰ 定时任务管理")
        title.setStyleSheet("""
            QLabel {
                font-size: 24pt;
                font-weight: bold;
                color: #2E5C8A;
                padding: 10px 0;
            }
        """)
        
        title_layout.addWidget(title)
        title_layout.addStretch()
        layout.addWidget(title_container)
        
        # 主要内容区域
        content_container = QWidget()
        content_layout = QHBoxLayout(content_container)
        content_layout.setSpacing(30)
        
        # 左侧配置面板
        config_panel = self.create_scheduler_config_panel()
        config_panel.setFixedWidth(400)
        
        # 右侧时间表面板
        schedule_panel = self.create_schedule_table_panel()
        
        content_layout.addWidget(config_panel)
        content_layout.addWidget(schedule_panel)
        
        layout.addWidget(content_container)
        
        return page
    
    def create_scheduler_config_panel(self):
        """创建定时任务配置面板"""
        panel = QWidget()
        panel.setStyleSheet("""
            QWidget {
                background-color: #F8F9FA;
                border-radius: 12px;
                border: 1px solid #E9ECEF;
            }
        """)
        layout = QVBoxLayout(panel)
        layout.setSpacing(20)
        layout.setContentsMargins(25, 25, 25, 25)
        
        # 基本设置卡片
        basic_card = QGroupBox("🔧 基本设置")
        basic_card.setStyleSheet("""
            QGroupBox {
                font-size: 16pt;
                font-weight: bold;
                color: #2C3E50;
                border: 2px solid #3498DB;
                border-radius: 10px;
                margin-top: 15px;
                padding-top: 15px;
                background-color: white;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 15px;
                padding: 0 10px 0 10px;
                background-color: white;
            }
        """)
        basic_layout = QVBoxLayout(basic_card)
        basic_layout.setSpacing(15)
        
        # 开关控制
        self.enable_scheduler_cb = QCheckBox("启用定时任务")
        self.enable_scheduler_cb.setStyleSheet("""
            QCheckBox {
                font-size: 13pt;
                font-weight: bold;
                color: #2C3E50;
                spacing: 8px;
            }
            QCheckBox::indicator {
                width: 20px;
                height: 20px;
            }
            QCheckBox::indicator:unchecked {
                border: 2px solid #BDC3C7;
                border-radius: 4px;
                background-color: white;
            }
            QCheckBox::indicator:checked {
                border: 2px solid #3498DB;
                border-radius: 4px;
                background-color: #3498DB;
                image: url(data:image/svg+xml;base64,PHN2ZyB3aWR0aD0iMTIiIGhlaWdodD0iOSIgdmlld0JveD0iMCAwIDEyIDkiIGZpbGw9Im5vbmUiIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyI+CjxwYXRoIGQ9Ik0xIDQuNUw0LjUgOEwxMSAxIiBzdHJva2U9IndoaXRlIiBzdHJva2Utd2lkdGg9IjIiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPgo8L3N2Zz4K);
            }
        """)
        
        self.immediate_start_cb = QCheckBox("立即开始执行")
        self.immediate_start_cb.setStyleSheet(self.enable_scheduler_cb.styleSheet())
        
        basic_layout.addWidget(self.enable_scheduler_cb)
        basic_layout.addWidget(self.immediate_start_cb)
        
        # 高级设置卡片
        advanced_card = QGroupBox("⚙️ 高级设置")
        advanced_card.setStyleSheet(basic_card.styleSheet())
        advanced_layout = QFormLayout(advanced_card)
        advanced_layout.setSpacing(15)
        
        self.random_delay_spin = QSpinBox()
        self.random_delay_spin.setRange(0, 120)
        self.random_delay_spin.setSuffix(" 分钟")
        self.random_delay_spin.setStyleSheet("""
            QSpinBox {
                padding: 8px;
                border: 2px solid #E9ECEF;
                border-radius: 6px;
                font-size: 12pt;
                background-color: white;
                min-width: 120px;
            }
            QSpinBox:focus {
                border-color: #3498DB;
            }
        """)
        
        self.max_concurrent_spin = QSpinBox()
        self.max_concurrent_spin.setRange(1, 10)
        self.max_concurrent_spin.setStyleSheet(self.random_delay_spin.styleSheet())
        
        advanced_layout.addRow("随机延迟:", self.random_delay_spin)
        advanced_layout.addRow("最大并发:", self.max_concurrent_spin)
        
        layout.addWidget(basic_card)
        layout.addWidget(advanced_card)
        layout.addStretch()
        
        return panel
    
    def create_schedule_table_panel(self):
        """创建时间表面板"""
        panel = QWidget()
        panel.setStyleSheet("""
            QWidget {
                background-color: #FEFEFE;
                border-radius: 12px;
                border: 1px solid #E9ECEF;
            }
        """)
        layout = QVBoxLayout(panel)
        layout.setSpacing(20)
        layout.setContentsMargins(25, 25, 25, 25)
        
        # 标题区域
        title_container = QWidget()
        title_layout = QHBoxLayout(title_container)
        title_layout.setContentsMargins(0, 0, 0, 0)
        
        table_title = QLabel("📅 执行时间表")
        table_title.setStyleSheet("""
            QLabel {
                font-size: 18pt;
                font-weight: bold;
                color: #2C3E50;
                margin-bottom: 5px;
            }
        """)
        
        # 时间统计标签
        self.time_count_label = QLabel("共 0 个时间点")
        self.time_count_label.setStyleSheet("""
            QLabel {
                font-size: 11pt;
                color: #7F8C8D;
                background-color: #F8F9FA;
                padding: 4px 12px;
                border-radius: 12px;
                border: 1px solid #E9ECEF;
            }
        """)
        
        title_layout.addWidget(table_title)
        title_layout.addStretch()
        title_layout.addWidget(self.time_count_label)
        
        # 时间表容器
        table_container = QWidget()
        table_container.setStyleSheet("""
            QWidget {
                background-color: white;
                border-radius: 10px;
                border: 2px solid #E9ECEF;
            }
        """)
        table_layout = QVBoxLayout(table_container)
        table_layout.setContentsMargins(0, 0, 0, 0)
        table_layout.setSpacing(0)
        
        # 时间表
        self.schedule_table = QTableWidget()
        self.schedule_table.setColumnCount(2)
        self.schedule_table.setHorizontalHeaderLabels(["⏰ 执行时间", "📊 状态"])
        self.schedule_table.setMinimumHeight(350)
        self.schedule_table.setAlternatingRowColors(True)
        self.schedule_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.schedule_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.schedule_table.verticalHeader().setVisible(False)
        self.schedule_table.setShowGrid(False)
        
        # 设置列宽
        self.schedule_table.horizontalHeader().setStretchLastSection(True)
        self.schedule_table.setColumnWidth(0, 150)
        
        self.schedule_table.setStyleSheet("""
            QTableWidget {
                border: none;
                background-color: white;
                font-size: 12pt;
                selection-background-color: #E3F2FD;
                alternate-background-color: #F8F9FA;
            }
            QTableWidget::item {
                padding: 15px 12px;
                border-bottom: 1px solid #F1F3F4;
                color: #2C3E50;
            }
            QTableWidget::item:selected {
                background-color: #E3F2FD;
                color: #1976D2;
                font-weight: bold;
            }
            QTableWidget::item:hover {
                background-color: #F0F8FF;
            }
            QHeaderView::section {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #F8F9FA, stop:1 #E9ECEF);
                padding: 12px;
                border: none;
                border-bottom: 2px solid #DEE2E6;
                border-right: 1px solid #DEE2E6;
                font-weight: bold;
                color: #495057;
                font-size: 13pt;
            }
            QHeaderView::section:last {
                border-right: none;
            }
        """)
        
        table_layout.addWidget(self.schedule_table)
        
        # 操作按钮区域
        button_container = QWidget()
        button_container.setStyleSheet("""
            QWidget {
                background-color: #F8F9FA;
                border-top: 1px solid #E9ECEF;
                border-radius: 0 0 8px 8px;
            }
        """)
        button_layout = QHBoxLayout(button_container)
        button_layout.setSpacing(12)
        button_layout.setContentsMargins(15, 12, 15, 12)
        
        # 添加时间按钮
        add_time_btn = QPushButton("➕ 添加时间")
        add_time_btn.setFixedHeight(36)
        add_time_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #28A745, stop:1 #218838);
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 11pt;
                font-weight: bold;
                padding: 6px 16px;
                min-width: 80px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #34CE57, stop:1 #28A745);
            }
            QPushButton:pressed {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #218838, stop:1 #1E7E34);
            }
        """)
        add_time_btn.clicked.connect(self.add_schedule_time)
        
        # 删除选中按钮
        remove_time_btn = QPushButton("🗑️ 删除选中")
        remove_time_btn.setFixedHeight(36)
        remove_time_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #DC3545, stop:1 #C82333);
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 11pt;
                font-weight: bold;
                padding: 6px 16px;
                min-width: 80px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #E85D75, stop:1 #DC3545);
            }
            QPushButton:pressed {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #C82333, stop:1 #BD2130);
            }
        """)
        remove_time_btn.clicked.connect(self.remove_schedule_time)
        
        # 清空全部按钮
        clear_all_btn = QPushButton("🧹 清空全部")
        clear_all_btn.setFixedHeight(36)
        clear_all_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #6C757D, stop:1 #5A6268);
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 11pt;
                font-weight: bold;
                padding: 6px 16px;
                min-width: 80px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #7D8A96, stop:1 #6C757D);
            }
            QPushButton:pressed {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #5A6268, stop:1 #495057);
            }
        """)
        clear_all_btn.clicked.connect(self.clear_all_schedule_times)
        
        # 导入/导出按钮
        import_btn = QPushButton("📥 导入")
        import_btn.setFixedHeight(36)
        import_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #17A2B8, stop:1 #138496);
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 11pt;
                font-weight: bold;
                padding: 6px 16px;
                min-width: 60px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #20C0DB, stop:1 #17A2B8);
            }
        """)
        
        export_btn = QPushButton("📤 导出")
        export_btn.setFixedHeight(36)
        export_btn.setStyleSheet(import_btn.styleSheet())
        
        button_layout.addWidget(add_time_btn)
        button_layout.addWidget(remove_time_btn)
        button_layout.addWidget(clear_all_btn)
        button_layout.addStretch()
        button_layout.addWidget(import_btn)
        button_layout.addWidget(export_btn)
        
        table_layout.addWidget(button_container)
        
        layout.addWidget(title_container)
        layout.addWidget(table_container)
        
        return panel
    
    def clear_all_schedule_times(self):
        """清空所有定时任务"""
        reply = QMessageBox.question(self, '确认清空', 
                                   '确定要清空所有定时任务吗？',
                                   QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                                   QMessageBox.StandardButton.No)
        
        if reply == QMessageBox.StandardButton.Yes:
            self.schedule_table.setRowCount(0)
            self.update_time_count()
    
    def update_time_count(self):
        """更新时间计数显示"""
        count = self.schedule_table.rowCount()
        self.time_count_label.setText(f"共 {count} 个时间点")
        
        if count == 0:
            self.time_count_label.setStyleSheet("""
                QLabel {
                    font-size: 11pt;
                    color: #7F8C8D;
                    background-color: #F8F9FA;
                    padding: 4px 12px;
                    border-radius: 12px;
                    border: 1px solid #E9ECEF;
                }
            """)
        else:
            self.time_count_label.setStyleSheet("""
                QLabel {
                    font-size: 11pt;
                    color: white;
                    background-color: #28A745;
                    padding: 4px 12px;
                    border-radius: 12px;
                    border: 1px solid #28A745;
                }
            """)

    def create_run_control_page(self):
        """创建运行控制页面（优化版本）"""
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        # 页面标题
        title_container = QWidget()
        title_layout = QHBoxLayout(title_container)
        title_layout.setContentsMargins(0, 0, 0, 0)
        
        title = QLabel("🚀 运行控制中心")
        title.setStyleSheet("""
            QLabel {
                font-size: 24pt;
                font-weight: bold;
                color: #2E5C8A;
                padding: 10px 0;
            }
        """)
        
        # 状态指示器
        self.status_indicator = QLabel("●")
        self.status_indicator.setStyleSheet("""
            QLabel {
                font-size: 20pt;
                color: #95A5A6;
                margin-left: 10px;
            }
        """)
        
        title_layout.addWidget(title)
        title_layout.addWidget(self.status_indicator)
        title_layout.addStretch()
        
        layout.addWidget(title_container)
        
        # 主要内容区域
        main_container = QWidget()
        main_layout = QHBoxLayout(main_container)
        main_layout.setSpacing(20)
        
        # 左侧控制面板
        left_panel = self.create_control_panel()
        left_panel.setFixedWidth(420)
        
        # 右侧日志面板
        right_panel = self.create_log_panel()
        
        main_layout.addWidget(left_panel)
        main_layout.addWidget(right_panel)
        
        layout.addWidget(main_container)
        
        return page
    
    def create_control_panel(self):
        """创建左侧控制面板"""
        panel = QWidget()
        panel.setStyleSheet("""
            QWidget {
                background-color: #F8F9FA;
                border-radius: 12px;
                border: 1px solid #E9ECEF;
            }
        """)
        layout = QVBoxLayout(panel)
        layout.setSpacing(20)
        layout.setContentsMargins(20, 20, 20, 20)
        
        # 任务控制卡片
        control_card = QGroupBox("🎮 任务控制")
        control_card.setStyleSheet("""
            QGroupBox {
                font-size: 14pt;
                font-weight: bold;
                color: #2C3E50;
                border: 2px solid #E74C3C;
                border-radius: 10px;
                margin-top: 10px;
                padding-top: 10px;
                background-color: white;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 15px;
                padding: 0 8px 0 8px;
                background-color: white;
            }
        """)
        control_layout = QVBoxLayout(control_card)
        control_layout.setSpacing(15)
        
        # 大按钮区域
        button_container = QWidget()
        button_layout = QVBoxLayout(button_container)
        button_layout.setSpacing(10)
        
        # 开始按钮
        self.start_btn = QPushButton("🚀 开始执行")
        self.start_btn.setFixedHeight(50)
        self.start_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #27AE60, stop:1 #229954);
                color: white;
                font-size: 14pt;
                font-weight: bold;
                border: none;
                border-radius: 8px;
            }
            QPushButton:hover {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #2ECC71, stop:1 #27AE60);
            }
            QPushButton:pressed {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #229954, stop:1 #1E8449);
            }
        """)
        self.start_btn.clicked.connect(self.start_automation)
        
        # 停止按钮
        self.stop_btn = QPushButton("⏹️ 停止执行")
        self.stop_btn.setFixedHeight(50)
        self.stop_btn.setEnabled(False)
        self.stop_btn.setStyleSheet("""
            QPushButton {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #E74C3C, stop:1 #C0392B);
                color: white;
                font-size: 14pt;
                font-weight: bold;
                border: none;
                border-radius: 8px;
            }
            QPushButton:hover:enabled {
                background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                    stop:0 #EC7063, stop:1 #E74C3C);
            }
            QPushButton:disabled {
                background-color: #BDC3C7;
                color: #7F8C8D;
            }
        """)
        self.stop_btn.clicked.connect(self.stop_automation)
        
        button_layout.addWidget(self.start_btn)
        button_layout.addWidget(self.stop_btn)
        
        # 状态显示
        status_container = QWidget()
        status_layout = QFormLayout(status_container)
        status_layout.setSpacing(8)
        
        self.status_label = QLabel("待机中")
        self.status_label.setStyleSheet("""
            QLabel {
                font-size: 12pt;
                font-weight: bold;
                color: #7F8C8D;
                padding: 8px;
                background-color: #F8F9FA;
                border-radius: 5px;
                border: 1px solid #E9ECEF;
            }
        """)
        
        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 2px solid #E9ECEF;
                border-radius: 8px;
                text-align: center;
                font-weight: bold;
                background-color: #F8F9FA;
            }
            QProgressBar::chunk {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                    stop:0 #3498DB, stop:1 #2980B9);
                border-radius: 6px;
            }
        """)
        
        status_layout.addRow("状态:", self.status_label)
        status_layout.addRow("进度:", self.progress_bar)
        
        control_layout.addWidget(button_container)
        control_layout.addWidget(status_container)
        
        layout.addWidget(control_card)
        layout.addStretch()
        
        return panel
    
    def create_log_panel(self):
        """创建右侧日志面板"""
        panel = QWidget()
        panel.setStyleSheet("""
            QWidget {
                background-color: #FEFEFE;
                border-radius: 12px;
                border: 1px solid #E9ECEF;
            }
        """)
        layout = QVBoxLayout(panel)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        # 日志标题栏
        header_container = QWidget()
        header_layout = QHBoxLayout(header_container)
        header_layout.setContentsMargins(0, 0, 0, 0)
        
        log_title = QLabel("📋 运行日志")
        log_title.setStyleSheet("""
            QLabel {
                font-size: 16pt;
                font-weight: bold;
                color: #2C3E50;
                padding: 5px 0;
            }
        """)
        
        # 日志统计
        self.log_count_label = QLabel("共 0 条")
        self.log_count_label.setStyleSheet("""
            QLabel {
                font-size: 10pt;
                color: #6C757D;
                background-color: #F8F9FA;
                padding: 4px 8px;
                border-radius: 12px;
                border: 1px solid #DEE2E6;
            }
        """)
        
        header_layout.addWidget(log_title)
        header_layout.addStretch()
        header_layout.addWidget(self.log_count_label)
        
        # 日志显示区域
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setStyleSheet("""
            QTextEdit {
                background-color: #FAFBFC;
                color: #2C3E50;
                font-family: 'Microsoft YaHei', 'Segoe UI', Arial, sans-serif;
                font-size: 10pt;
                border: 2px solid #E9ECEF;
                border-radius: 10px;
                padding: 15px;
                line-height: 1.5;
            }
            QScrollBar:vertical {
                background-color: #F8F9FA;
                width: 12px;
                border-radius: 6px;
            }
            QScrollBar::handle:vertical {
                background-color: #CED4DA;
                border-radius: 6px;
                min-height: 20px;
            }
            QScrollBar::handle:vertical:hover {
                background-color: #ADB5BD;
            }
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
                border: none;
                background: none;
            }
        """)
        
        # 日志操作按钮栏
        button_container = QWidget()
        button_layout = QHBoxLayout(button_container)
        button_layout.setContentsMargins(0, 0, 0, 0)
        button_layout.setSpacing(10)
        
        clear_log_btn = QPushButton("🗑️ 清空日志")
        clear_log_btn.setFixedHeight(36)
        clear_log_btn.setStyleSheet("""
            QPushButton {
                background-color: #FFC107;
                color: #212529;
                border: none;
                border-radius: 6px;
                font-size: 10pt;
                font-weight: bold;
                padding: 8px 16px;
            }
            QPushButton:hover {
                background-color: #E0A800;
            }
        """)
        clear_log_btn.clicked.connect(self.clear_log)
        
        save_log_btn = QPushButton("💾 保存日志")
        save_log_btn.setFixedHeight(36)
        save_log_btn.setStyleSheet("""
            QPushButton {
                background-color: #17A2B8;
                color: white;
                border: none;
                border-radius: 6px;
                font-size: 10pt;
                font-weight: bold;
                padding: 8px 16px;
            }
            QPushButton:hover {
                background-color: #138496;
            }
        """)
        save_log_btn.clicked.connect(self.save_log)
        
        auto_scroll_cb = QCheckBox("自动滚动")
        auto_scroll_cb.setChecked(True)
        auto_scroll_cb.setStyleSheet("""
            QCheckBox {
                font-size: 10pt;
                color: #6C757D;
            }
            QCheckBox::indicator {
                width: 16px;
                height: 16px;
            }
            QCheckBox::indicator:unchecked {
                border: 2px solid #CED4DA;
                border-radius: 3px;
                background-color: white;
            }
            QCheckBox::indicator:checked {
                border: 2px solid #28A745;
                border-radius: 3px;
                background-color: #28A745;
            }
        """)
        
        button_layout.addWidget(clear_log_btn)
        button_layout.addWidget(save_log_btn)
        button_layout.addStretch()
        button_layout.addWidget(auto_scroll_cb)
        
        layout.addWidget(header_container)
        layout.addWidget(self.log_text)
        layout.addWidget(button_container)
        
        return panel
    

    
    def create_menu_bar(self):
        """创建菜单栏"""
        menubar = self.menuBar()
        
        # 文件菜单
        file_menu = menubar.addMenu('文件')
        
        save_action = QAction('保存配置', self)
        save_action.setShortcut('Ctrl+S')
        save_action.triggered.connect(self.save_config)
        file_menu.addAction(save_action)
        
        load_action = QAction('加载配置', self)
        load_action.setShortcut('Ctrl+O')
        load_action.triggered.connect(self.load_config)
        file_menu.addAction(load_action)
        
        file_menu.addSeparator()
        
        exit_action = QAction('退出', self)
        exit_action.setShortcut('Ctrl+Q')
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        
        # 帮助菜单
        help_menu = menubar.addMenu('帮助')
        
        about_action = QAction('关于', self)
        about_action.triggered.connect(self.show_about)
        help_menu.addAction(about_action)
    
    def create_status_bar(self):
        """创建状态栏"""
        self.statusBar().showMessage('就绪')
    
    def switch_page(self, index):
        """切换页面"""
        self.content_stack.setCurrentIndex(index)
    
    def browse_folder(self, line_edit):
        """浏览文件夹"""
        folder = QFileDialog.getExistingDirectory(self, "选择文件夹")
        if folder:
            line_edit.setText(folder)
    
    def browse_file(self, line_edit, file_filter):
        """浏览文件"""
        file_path, _ = QFileDialog.getOpenFileName(self, "选择文件", "", file_filter)
        if file_path:
            line_edit.setText(file_path)
    
    def add_schedule_time(self):
        """添加定时任务时间（增强版）"""
        dialog = QDialog(self)
        dialog.setWindowTitle("添加执行时间")
        dialog.setFixedSize(300, 200)
        dialog.setStyleSheet("""
            QDialog {
                background-color: white;
                border-radius: 10px;
            }
        """)
        
        layout = QVBoxLayout(dialog)
        layout.setSpacing(15)
        layout.setContentsMargins(20, 20, 20, 20)
        
        # 标题
        title = QLabel("⏰ 设置执行时间")
        title.setStyleSheet("""
            QLabel {
                font-size: 14pt;
                font-weight: bold;
                color: #2C3E50;
                margin-bottom: 10px;
            }
        """)
        
        # 时间选择器
        time_edit = QTimeEdit()
        time_edit.setTime(QTime.currentTime())
        time_edit.setDisplayFormat("HH:mm")
        time_edit.setStyleSheet("""
            QTimeEdit {
                padding: 10px;
                border: 2px solid #E9ECEF;
                border-radius: 6px;
                font-size: 14pt;
                background-color: white;
            }
            QTimeEdit:focus {
                border-color: #3498DB;
            }
        """)
        
        # 按钮
        button_layout = QHBoxLayout()
        
        ok_btn = QPushButton("确定")
        ok_btn.setStyleSheet("""
            QPushButton {
                background-color: #28A745;
                color: white;
                border: none;
                border-radius: 5px;
                font-size: 11pt;
                font-weight: bold;
                padding: 8px 20px;
            }
            QPushButton:hover {
                background-color: #218838;
            }
        """)
        
        cancel_btn = QPushButton("取消")
        cancel_btn.setStyleSheet("""
            QPushButton {
                background-color: #6C757D;
                color: white;
                border: none;
                border-radius: 5px;
                font-size: 11pt;
                font-weight: bold;
                padding: 8px 20px;
            }
            QPushButton:hover {
                background-color: #5A6268;
            }
        """)
        
        ok_btn.clicked.connect(dialog.accept)
        cancel_btn.clicked.connect(dialog.reject)
        
        button_layout.addWidget(cancel_btn)
        button_layout.addWidget(ok_btn)
        
        layout.addWidget(title)
        layout.addWidget(QLabel("请选择执行时间:"))
        layout.addWidget(time_edit)
        layout.addLayout(button_layout)
        
        if dialog.exec() == QDialog.DialogCode.Accepted:
            time_str = time_edit.time().toString("HH:mm")
            
            # 检查是否已存在
            for row in range(self.schedule_table.rowCount()):
                if self.schedule_table.item(row, 0).text() == time_str:
                    QMessageBox.warning(self, "警告", f"时间 {time_str} 已存在！")
                    return
            
            # 添加到表格
            row = self.schedule_table.rowCount()
            self.schedule_table.insertRow(row)
            
            # 时间项
            time_item = QTableWidgetItem(time_str)
            time_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            time_item.setFont(QFont("Arial", 11, QFont.Weight.Bold))
            
            # 状态项
            status_item = QTableWidgetItem("⏳ 等待中")
            status_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            status_item.setForeground(QColor("#F39C12"))
            
            self.schedule_table.setItem(row, 0, time_item)
            self.schedule_table.setItem(row, 1, status_item)
            
            # 更新计数
            self.update_time_count()
            
            # 自动排序
            self.schedule_table.sortItems(0)
    
    def remove_schedule_time(self):
        """删除选中的时间"""
        current_row = self.schedule_table.currentRow()
        if current_row >= 0:
            reply = QMessageBox.question(self, "确认删除", 
                                       f"确定要删除选中的时间吗？",
                                       QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            if reply == QMessageBox.StandardButton.Yes:
                self.schedule_table.removeRow(current_row)
                self.update_time_count()
        else:
            QMessageBox.information(self, "提示", "请先选择要删除的时间")
    
    def delete_schedule_row(self, row):
        """删除指定行"""
        self.schedule_table.removeRow(row)
    
    def test_ai_generation(self):
        """测试AI生成"""
        api_key = self.deepseek_key_edit.text().strip()
        if not api_key:
            QMessageBox.warning(self, "警告", "请先设置 DeepSeek API 密钥")
            return
        
        try:
            # 先保存当前配置以确保API密钥生效
            self.save_config_from_ui()
            
            # 导入推特2模块并调用AI生成函数
            import 推特2
            # 更新推特2模块的配置
            config = self.config_manager.config
            config_dict = {
                'DEEPSEEK_API_KEY': config['ai_config']['DEEPSEEK_API_KEY'],
                'DEEPSEEK_API_URL': config['ai_config']['DEEPSEEK_API_URL'],
                'DEEPSEEK_MODEL_NAME': config['ai_config']['DEEPSEEK_MODEL_NAME']
            }
            推特2.update_config(config_dict)
            
            # 测试AI生成
            test_comment = 推特2.generate_ai_comment("测试推文内容")
            if test_comment:
                QMessageBox.information(self, "AI生成测试", f"生成的评论：\n{test_comment}")
            else:
                QMessageBox.warning(self, "测试失败", "AI生成返回空结果，请检查API配置")
        except Exception as e:
            QMessageBox.critical(self, "错误", f"AI生成测试失败：{str(e)}")
    
    def test_email_send(self):
        """测试邮件发送"""
        if not self.sender_email_edit.text().strip():
            QMessageBox.warning(self, "警告", "请先设置发送方邮箱")
            return
        
        try:
            # 调用推特2.py中的邮件发送函数
            if hasattr(globals(), 'send_email'):
                send_email("测试邮件", "这是一封测试邮件，用于验证邮箱配置是否正确。")
                QMessageBox.information(self, "成功", "测试邮件发送成功")
            else:
                QMessageBox.information(self, "测试", "邮箱配置正常，但需要实际发送进行测试")
        except Exception as e:
            QMessageBox.critical(self, "错误", f"邮件发送测试失败：{str(e)}")
    
    def start_automation(self):
        """开始自动化任务"""
        if not self.is_running:
            self.is_running = True
            self.start_btn.setEnabled(False)
            self.stop_btn.setEnabled(True)
            
            # 更新状态指示器
            self.status_indicator.setStyleSheet("""
                QLabel {
                    font-size: 20pt;
                    color: #27AE60;
                    margin-left: 10px;
                }
            """)
            
            self.status_label.setText("🚀 状态: 正在运行...")
            self.status_label.setStyleSheet("""
                QLabel {
                    font-size: 12pt;
                    font-weight: bold;
                    color: #27AE60;
                    background: transparent;
                    border: none;
                }
            """)
            
            self.progress_bar.setVisible(True)
            self.progress_bar.setRange(0, 0)  # 无限进度条
            
            # 启动工作线程
            self.worker_thread = WorkerThread()
            self.worker_thread.finished.connect(self.on_automation_finished)
            self.worker_thread.error.connect(self.on_automation_error)
            self.worker_thread.log.connect(self.append_log)
            self.worker_thread.start()
            
            self.append_log("✅ 自动化任务已启动")
    
    def stop_automation(self):
        """停止自动化任务"""
        if self.is_running and self.worker_thread:
            self.worker_thread.stop()
            self.worker_thread.wait()
            self.on_automation_finished()
            self.append_log("⏹️ 自动化任务已停止")
    
    def on_automation_finished(self):
        """任务完成处理"""
        self.is_running = False
        self.start_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        
        # 重置状态指示器
        self.status_indicator.setStyleSheet("""
            QLabel {
                font-size: 20pt;
                color: #95A5A6;
                margin-left: 10px;
            }
        """)
        
        self.status_label.setText("📊 状态: 待机中")
        self.status_label.setStyleSheet("""
            QLabel {
                font-size: 12pt;
                font-weight: bold;
                color: #6C757D;
                background: transparent;
                border: none;
            }
        """)
        
        self.progress_bar.setVisible(False)
    
    def on_automation_error(self, error_msg):
        """错误处理"""
        self.status_indicator.setStyleSheet("""
            QLabel {
                font-size: 20pt;
                color: #E74C3C;
                margin-left: 10px;
            }
        """)
        
        self.status_label.setText(f"❌ 状态: 错误 - {error_msg}")
        self.status_label.setStyleSheet("""
            QLabel {
                font-size: 12pt;
                font-weight: bold;
                color: #E74C3C;
                background: transparent;
                border: none;
            }
        """)
        
        self.append_log(f"❌ 错误: {error_msg}")
        self.on_automation_finished()
    
    def append_log(self, message):
        """添加日志（优化版本）"""
        from datetime import datetime as dt
        timestamp = dt.now().strftime("%H:%M:%S")
        
        # 根据消息类型添加不同的图标和颜色
        if "错误" in message or "❌" in message:
            formatted_msg = f'<span style="color: #E74C3C;"><b>[{timestamp}]</b> {message}</span>'
        elif "警告" in message or "⚠️" in message:
            formatted_msg = f'<span style="color: #F39C12;"><b>[{timestamp}]</b> {message}</span>'
        elif "成功" in message or "✅" in message:
            formatted_msg = f'<span style="color: #27AE60;"><b>[{timestamp}]</b> {message}</span>'
        elif "开始" in message or "🚀" in message:
            formatted_msg = f'<span style="color: #3498DB;"><b>[{timestamp}]</b> {message}</span>'
        else:
            formatted_msg = f'<span style="color: #2C3E50;"><b>[{timestamp}]</b> {message}</span>'
        
        self.log_text.append(formatted_msg)
        
        # 更新日志计数
        current_count = self.log_text.document().blockCount()
        self.log_count_label.setText(f"共 {current_count} 条")
        
        # 日志数量限制：从配置文件读取设置
        config = self.config_manager.config
        max_log_count = config.get('basic_config', {}).get('MAX_LOG_COUNT', 1000)
        enable_auto_cleanup = config.get('basic_config', {}).get('ENABLE_AUTO_LOG_CLEANUP', True)
        
        if enable_auto_cleanup and current_count >= max_log_count:
            # 达到1000条时完全清空所有日志
            self.log_text.clear()
            self.log_count_label.setText("共 0 条")
            
            # 添加清理提示
            cleanup_msg = f'<span style="color: #8E44AD;"><b>[{timestamp}]</b> 📋 日志已自动清空，共清理了 {current_count} 条日志</span>'
            self.log_text.append(cleanup_msg)
            
            # 更新计数
            self.log_count_label.setText("共 1 条")
        
        # 自动滚动到底部
        scrollbar = self.log_text.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())
    
    def clear_log(self):
        """清空日志"""
        self.log_text.clear()
        self.log_count_label.setText("共 0 条")
    
    def save_log(self):
        """保存日志"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"log_{timestamp}.txt"
        
        file_path, _ = QFileDialog.getSaveFileName(
            self, "保存日志", filename, "文本文件 (*.txt)"
        )
        
        if file_path:
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(self.log_text.toPlainText())
                QMessageBox.information(self, "成功", f"日志已保存到: {file_path}")
            except Exception as e:
                QMessageBox.critical(self, "错误", f"保存日志失败: {e}")
    
    def load_config_to_ui(self):
        """从配置管理器加载配置到UI"""
        config = self.config_manager.config
        
        # 基本配置
        basic = config.get('basic_config', {})
        self.api_url_edit.setText(basic.get('BIT_API_URL', ''))
        self.api_token_edit.setText(basic.get('BIT_API_TOKEN', ''))
        self.video_folder_edit.setText(basic.get('VIDEO_FOLDER', ''))
        self.browser_path_edit.setText(basic.get('BIT_BROWSER_EXE_PATH', ''))
        self.excel_path_edit.setText(basic.get('COMMENT_EXCEL_PATH', ''))
        self.sheet_name_edit.setText(basic.get('COMMENT_SHEET_NAME', ''))
        self.column_index_spin.setValue(basic.get('COMMENT_COLUMN_INDEX', 0))
        
        # 广告配置
        self.ad_excel_path_edit.setText(basic.get('AD_EXCEL_PATH', ''))
        self.ad_sheet_name_edit.setText(basic.get('AD_SHEET_NAME', 'Sheet1'))
        self.ad_column_index_spin.setValue(basic.get('AD_COLUMN_INDEX', 0))
        
        # 广告选择模式
        ad_mode = basic.get('AD_SELECTION_MODE', 'random')
        if ad_mode == 'random':
            self.ad_selection_combo.setCurrentIndex(0)
        else:
            self.ad_selection_combo.setCurrentIndex(1)
        self.ad_fixed_row_spin.setValue(basic.get('AD_FIXED_ROW_INDEX', 1))
        
        # 浏览器ID
        browser_ids = basic.get('BROWSER_IDS', [])
        self.browser_ids_text.setPlainText('\n'.join(browser_ids))
        
        # 关闭浏览器选项
        if hasattr(self, 'close_browser_cb'):
            self.close_browser_cb.setChecked(basic.get('CLOSE_BROWSER_AFTER_COMPLETION', False))
        
        # 托盘最小化选项
        if hasattr(self, 'minimize_to_tray_cb'):
            self.minimize_to_tray_cb.setChecked(basic.get('MINIMIZE_TO_TRAY', True))
        
        # 养号配置
        warming = config.get('warming_config', {})
        self.enable_warming_cb.setChecked(warming.get('ENABLE_WARMING', True))
        
        keywords = warming.get('KEYWORDS', [])
        self.keywords_text.setPlainText('\n'.join(keywords))
        
        political_keywords = warming.get('POLITICAL_KEYWORDS', [])
        self.political_keywords_text.setPlainText('\n'.join(political_keywords))
        
        self.keywords_count_spin.setValue(warming.get('WARMING_KEYWORDS_COUNT', 1))
        self.tweets_per_keyword_spin.setValue(warming.get('WARMING_TWEETS_PER_KEYWORD', 1))
        self.scroll_min_spin.setValue(warming.get('WARMING_SCROLL_COUNT_MIN', 1))
        self.scroll_max_spin.setValue(warming.get('WARMING_SCROLL_COUNT_MAX', 10))
        self.like_min_count_spin.setValue(warming.get('WARMING_LIKE_MIN_COUNT', 0))
        
        # 概率设置
        self.like_prob_slider.slider.setValue(int(warming.get('WARMING_LIKE_PROBABILITY', 0.5) * 100))
        self.comment_prob_slider.slider.setValue(int(warming.get('WARMING_COMMENT_PROBABILITY', 0.8) * 100))
        self.bookmark_prob_slider.slider.setValue(int(warming.get('WARMING_BOOKMARK_PROBABILITY', 0.1) * 100))
        self.retweet_prob_slider.slider.setValue(int(warming.get('WARMING_RETWEET_PROBABILITY', 0.1) * 100))
        self.post_video_prob_slider.slider.setValue(int(warming.get('POST_VIDEO_PROBABILITY', 0.8) * 100))
        self.ad_send_prob_slider.slider.setValue(int(warming.get('AD_SEND_PROBABILITY', 0.3) * 100))
        
        # AI配置
        ai = config.get('ai_config', {})
        self.deepseek_key_edit.setText(ai.get('DEEPSEEK_API_KEY', ''))
        self.deepseek_url_edit.setText(ai.get('DEEPSEEK_API_URL', ''))
        self.deepseek_model_edit.setText(ai.get('DEEPSEEK_MODEL_NAME', ''))
        self.ai_title_cb.setChecked(ai.get('ENABLE_AI_TITLE_PROCESSING', False))
        self.ai_fallback_cb.setChecked(ai.get('AI_TITLE_FALLBACK_ENABLED', True))
        self.ai_video_based_cb.setChecked(ai.get('AI_VIDEO_BASED_TITLE', True))
        
        # AI指令词配置
        self.ai_comment_system_edit.setText(ai.get('AI_COMMENT_SYSTEM_PROMPT', ''))
        self.ai_comment_user_edit.setPlainText(ai.get('AI_COMMENT_USER_PROMPT', ''))
        self.ai_title_rewrite_system_edit.setText(ai.get('AI_TITLE_REWRITE_SYSTEM_PROMPT', ''))
        self.ai_title_rewrite_user_edit.setPlainText(ai.get('AI_TITLE_REWRITE_USER_PROMPT', ''))
        self.ai_title_generate_system_edit.setText(ai.get('AI_TITLE_GENERATE_SYSTEM_PROMPT', ''))
        self.ai_title_generate_user_edit.setPlainText(ai.get('AI_TITLE_GENERATE_USER_PROMPT', ''))
        
        # 广告AI指令词配置
        self.ai_ad_rewrite_system_edit.setText(ai.get('AI_AD_REWRITE_SYSTEM_PROMPT', ''))
        self.ai_ad_rewrite_user_edit.setPlainText(ai.get('AI_AD_REWRITE_USER_PROMPT', ''))
        
        # 邮箱配置
        email = config.get('email_config', {})
        self.email_enabled_cb.setChecked(email.get('EMAIL_ENABLED', True))
        self.email_prob_slider.slider.setValue(int(email.get('EMAIL_SEND_PROBABILITY', 1.0) * 100))
        
        self.smtp_server_edit.setText(email.get('SMTP_SERVER', ''))
        self.smtp_port_spin.setValue(email.get('SMTP_PORT', 465))
        self.sender_email_edit.setText(email.get('SENDER_EMAIL', ''))
        self.sender_password_edit.setText(email.get('SENDER_PASSWORD', ''))
        self.receiver_email_edit.setText(email.get('RECEIVER_EMAIL', ''))
        self.screenshot_folder_edit.setText(email.get('SCREENSHOT_FOLDER', ''))
        
        # 定时任务配置
        scheduler = config.get('scheduler_config', {})
        self.enable_scheduler_cb.setChecked(scheduler.get('ENABLE_SCHEDULER', True))
        self.immediate_start_cb.setChecked(scheduler.get('ENABLE_IMMEDIATE_START', False))
        self.random_delay_spin.setValue(scheduler.get('SCHEDULE_RANDOM_DELAY_MINUTES', 0))
        self.max_concurrent_spin.setValue(scheduler.get('MAX_CONCURRENT_TASKS', 1))
        
        # 任务队列设置（如果存在的话）
        if hasattr(self, 'task_queue_cb'):
            self.task_queue_cb.setChecked(scheduler.get('TASK_QUEUE_ENABLED', True))
        
        # 滑动等待时间配置（从warming_config中获取）
        self.scroll_wait_min_spin.setValue(warming.get('SCROLL_WAIT_MIN', 3))
        self.scroll_wait_max_spin.setValue(warming.get('SCROLL_WAIT_MAX', 6))
        
        # 养号配置2
        warming2 = config.get('warming_config2', {})
        self.enable_warming2_cb.setChecked(warming2.get('ENABLE_WARMING2', False))
        
        blogger_usernames = warming2.get('BLOGGER_USERNAMES', [])
        self.blogger_usernames_text.setPlainText('\n'.join(blogger_usernames))
        
        # 新增的配置项
        self.blogger_count_min_spin.setValue(warming2.get('BLOGGER_COUNT_MIN', 1))
        self.blogger_count_max_spin.setValue(warming2.get('BLOGGER_COUNT_MAX', 2))
        
        # 最新文章数量模式
        latest_tweets_mode = warming2.get('LATEST_TWEETS_MODE', 3)
        if latest_tweets_mode == 1:
            self.latest_tweets_mode_combo.setCurrentIndex(0)  # 最新1篇
        else:
            self.latest_tweets_mode_combo.setCurrentIndex(1)  # 最新3篇
        
        self.tweets_per_blogger_spin.setValue(warming2.get('TWEETS_PER_BLOGGER', 5))
        self.scroll_min2_spin.setValue(warming2.get('WARMING2_SCROLL_COUNT_MIN', 1))
        self.scroll_max2_spin.setValue(warming2.get('WARMING2_SCROLL_COUNT_MAX', 5))
        self.scroll_wait_min2_spin.setValue(warming2.get('WARMING2_SCROLL_WAIT_MIN', 2))
        self.scroll_wait_max2_spin.setValue(warming2.get('WARMING2_SCROLL_WAIT_MAX', 5))
        
        # 养号设置2概率设置
        self.like_prob2_slider.slider.setValue(int(warming2.get('WARMING2_LIKE_PROBABILITY', 0.7) * 100))
        self.follow_prob2_slider.slider.setValue(int(warming2.get('WARMING2_FOLLOW_PROBABILITY', 0.3) * 100))
        self.comment_prob2_slider.slider.setValue(int(warming2.get('WARMING2_COMMENT_PROBABILITY', 0.2) * 100))
        self.bookmark_prob2_slider.slider.setValue(int(warming2.get('WARMING2_BOOKMARK_PROBABILITY', 0.1) * 100))
        self.retweet_prob2_slider.slider.setValue(int(warming2.get('WARMING2_RETWEET_PROBABILITY', 0.1) * 100))
        
        # 加载时间表
        schedule_times = scheduler.get('SCHEDULE_TIMES', [])
        self.schedule_table.setRowCount(len(schedule_times))
        for i, time_str in enumerate(schedule_times):
            self.schedule_table.setItem(i, 0, QTableWidgetItem(time_str))
            self.schedule_table.setItem(i, 1, QTableWidgetItem("⏳ 等待中"))
        
        # 更新时间统计
        if hasattr(self, 'time_count_label'):
            self.update_time_count()
    
    def save_config_from_ui(self):
        """从界面保存配置"""
        config = self.config_manager.config
        
        # 基本配置
        config['basic_config'] = {
            'BIT_API_URL': self.api_url_edit.text(),
            'BIT_API_TOKEN': self.api_token_edit.text(),
            'VIDEO_FOLDER': self.video_folder_edit.text(),
            'BIT_BROWSER_EXE_PATH': self.browser_path_edit.text(),
            'COMMENT_EXCEL_PATH': self.excel_path_edit.text(),
            'COMMENT_SHEET_NAME': self.sheet_name_edit.text(),
            'COMMENT_COLUMN_INDEX': self.column_index_spin.value(),
            'AD_EXCEL_PATH': self.ad_excel_path_edit.text(),
            'AD_SHEET_NAME': self.ad_sheet_name_edit.text(),
            'AD_COLUMN_INDEX': self.ad_column_index_spin.value(),
            'AD_SELECTION_MODE': 'random' if self.ad_selection_combo.currentIndex() == 0 else 'fixed',
            'AD_FIXED_ROW_INDEX': self.ad_fixed_row_spin.value(),
            'BROWSER_IDS': [line.strip() for line in self.browser_ids_text.toPlainText().split('\n') if line.strip()],
            'CLOSE_BROWSER_AFTER_COMPLETION': self.close_browser_cb.isChecked() if hasattr(self, 'close_browser_cb') else False,
            'MINIMIZE_TO_TRAY': self.minimize_to_tray_cb.isChecked() if hasattr(self, 'minimize_to_tray_cb') else True
        }
        
        # 养号配置（包含滑动等待时间）
        config['warming_config'] = {
            'ENABLE_WARMING': self.enable_warming_cb.isChecked(),
            'KEYWORDS': [line.strip() for line in self.keywords_text.toPlainText().split('\n') if line.strip()],
            'POLITICAL_KEYWORDS': [line.strip() for line in self.political_keywords_text.toPlainText().split('\n') if line.strip()],
            'WARMING_KEYWORDS_COUNT': self.keywords_count_spin.value(),
            'WARMING_TWEETS_PER_KEYWORD': self.tweets_per_keyword_spin.value(),
            'WARMING_SCROLL_COUNT_MIN': self.scroll_min_spin.value(),
            'WARMING_SCROLL_COUNT_MAX': self.scroll_max_spin.value(),
            'WARMING_LIKE_MIN_COUNT': self.like_min_count_spin.value(),
            'WARMING_LIKE_PROBABILITY': self.like_prob_slider.slider.value() / 100.0,
            'WARMING_COMMENT_PROBABILITY': self.comment_prob_slider.slider.value() / 100.0,
            'WARMING_BOOKMARK_PROBABILITY': self.bookmark_prob_slider.slider.value() / 100.0,
            'WARMING_RETWEET_PROBABILITY': self.retweet_prob_slider.slider.value() / 100.0,
            'POST_VIDEO_PROBABILITY': self.post_video_prob_slider.slider.value() / 100.0,
            'AD_SEND_PROBABILITY': self.ad_send_prob_slider.slider.value() / 100.0,
            'SCROLL_WAIT_MIN': self.scroll_wait_min_spin.value(),
            'SCROLL_WAIT_MAX': self.scroll_wait_max_spin.value()
        }
        
        # 养号配置2
        config['warming_config2'] = {
            'ENABLE_WARMING2': self.enable_warming2_cb.isChecked(),
            'BLOGGER_USERNAMES': [line.strip() for line in self.blogger_usernames_text.toPlainText().split('\n') if line.strip()],
            'BLOGGER_COUNT_MIN': self.blogger_count_min_spin.value(),
            'BLOGGER_COUNT_MAX': self.blogger_count_max_spin.value(),
            'LATEST_TWEETS_MODE': 1 if self.latest_tweets_mode_combo.currentIndex() == 0 else 3,
            'TWEETS_PER_BLOGGER': self.tweets_per_blogger_spin.value(),
            'WARMING2_SCROLL_COUNT_MIN': self.scroll_min2_spin.value(),
            'WARMING2_SCROLL_COUNT_MAX': self.scroll_max2_spin.value(),
            'WARMING2_SCROLL_WAIT_MIN': self.scroll_wait_min2_spin.value(),
            'WARMING2_SCROLL_WAIT_MAX': self.scroll_wait_max2_spin.value(),
            'WARMING2_LIKE_PROBABILITY': self.like_prob2_slider.slider.value() / 100.0,
            'WARMING2_FOLLOW_PROBABILITY': self.follow_prob2_slider.slider.value() / 100.0,
            'WARMING2_COMMENT_PROBABILITY': self.comment_prob2_slider.slider.value() / 100.0,
            'WARMING2_BOOKMARK_PROBABILITY': self.bookmark_prob2_slider.slider.value() / 100.0,
            'WARMING2_RETWEET_PROBABILITY': self.retweet_prob2_slider.slider.value() / 100.0
        }
        
        # AI配置
        config['ai_config'] = {
            'DEEPSEEK_API_KEY': self.deepseek_key_edit.text(),
            'DEEPSEEK_API_URL': self.deepseek_url_edit.text(),
            'DEEPSEEK_MODEL_NAME': self.deepseek_model_edit.text(),
            'ENABLE_AI_TITLE_PROCESSING': self.ai_title_cb.isChecked(),
            'AI_TITLE_FALLBACK_ENABLED': self.ai_fallback_cb.isChecked(),
            'AI_VIDEO_BASED_TITLE': self.ai_video_based_cb.isChecked(),
            'AI_COMMENT_SYSTEM_PROMPT': self.ai_comment_system_edit.text(),
            'AI_COMMENT_USER_PROMPT': self.ai_comment_user_edit.toPlainText(),
            'AI_TITLE_REWRITE_SYSTEM_PROMPT': self.ai_title_rewrite_system_edit.text(),
            'AI_TITLE_REWRITE_USER_PROMPT': self.ai_title_rewrite_user_edit.toPlainText(),
            'AI_TITLE_GENERATE_SYSTEM_PROMPT': self.ai_title_generate_system_edit.text(),
            'AI_TITLE_GENERATE_USER_PROMPT': self.ai_title_generate_user_edit.toPlainText(),
            'AI_AD_REWRITE_SYSTEM_PROMPT': self.ai_ad_rewrite_system_edit.text(),
            'AI_AD_REWRITE_USER_PROMPT': self.ai_ad_rewrite_user_edit.toPlainText()
        }
        
        # 邮箱配置
        config['email_config'] = {
            'EMAIL_ENABLED': self.email_enabled_cb.isChecked(),
            'EMAIL_SEND_PROBABILITY': self.email_prob_slider.slider.value() / 100.0,
            'SMTP_SERVER': self.smtp_server_edit.text(),
            'SMTP_PORT': self.smtp_port_spin.value(),
            'SENDER_EMAIL': self.sender_email_edit.text(),
            'SENDER_PASSWORD': self.sender_password_edit.text(),
            'RECEIVER_EMAIL': self.receiver_email_edit.text(),
            'SCREENSHOT_FOLDER': self.screenshot_folder_edit.text()
        }
        
        # 定时任务配置
        scheduler_times = []
        for i in range(self.schedule_table.rowCount()):
            item = self.schedule_table.item(i, 0)
            if item:
                scheduler_times.append(item.text())
        
        config['scheduler_config'] = {
            'ENABLE_SCHEDULER': self.enable_scheduler_cb.isChecked(),
            'SCHEDULE_TIMES': scheduler_times,
            'SCHEDULE_RANDOM_DELAY_MINUTES': self.random_delay_spin.value(),
            'MAX_CONCURRENT_TASKS': self.max_concurrent_spin.value(),
            'ENABLE_IMMEDIATE_START': self.immediate_start_cb.isChecked(),
            'TASK_QUEUE_ENABLED': getattr(self, 'task_queue_cb', type('obj', (object,), {'isChecked': lambda: True})).isChecked()
        }
        
        self.config_manager.config = config
    
    def apply_config_to_twitter_module(self):
        """将配置应用到推特模块"""
        config = self.config_manager.config
        
        # 应用基本配置
        basic = config.get('basic_config', {})
        if 'BIT_API_URL' in globals():
            globals()['BIT_API_URL'] = basic.get('BIT_API_URL')
        if 'BIT_API_TOKEN' in globals():
            globals()['BIT_API_TOKEN'] = basic.get('BIT_API_TOKEN')
        # ... 应用其他配置项
        
        # 应用养号配置
        warming = config.get('warming_config', {})
        if 'KEYWORDS' in globals():
            globals()['KEYWORDS'] = warming.get('KEYWORDS', [])
        # ... 应用其他配置项
    
    def save_config(self):
        """保存配置"""
        self.save_config_from_ui()
        if self.config_manager.save_config():
            QMessageBox.information(self, "成功", "配置已保存")
            self.statusBar().showMessage('配置已保存', 2000)
        else:
            QMessageBox.critical(self, "错误", "保存配置失败")
    
    def load_config(self):
        """加载配置"""
        file_path, _ = QFileDialog.getOpenFileName(
            self, "加载配置文件", "", "JSON文件 (*.json)"
        )
        
        if file_path:
            self.config_manager.config_file = file_path
            self.config_manager.config = self.config_manager.load_config()
            self.load_config_to_ui()
            QMessageBox.information(self, "成功", "配置已加载")
    
    def show_about(self):
        """显示关于对话框"""
        QMessageBox.about(self, "关于", 
            "推特自动化工具 v1.0\n\n"
            "一个功能强大的推特自动化管理工具\n\n"
            "功能特性：\n"
            "• 账号预热和养号\n"
            "• AI智能内容生成\n"
            "• 邮件通知系统\n"
            "• 定时任务管理\n"
            "• 可视化配置界面")
    
    def get_stylesheet(self):
        """获取样式表"""
        return """
        QMainWindow {
            background-color: #F5F5F5;
            font-family: 'Microsoft YaHei', 'Segoe UI', sans-serif;
            font-size: 12pt;
        }
        
        QPushButton {
            background-color: #4A90E2;
            color: white;
            border: none;
            border-radius: 5px;
            padding: 8px 16px;
            font-weight: bold;
            min-width: 80px;
        }
        
        QPushButton:hover {
            background-color: #357ABD;
        }
        
        QPushButton:pressed {
            background-color: #2E5C8A;
        }
        
        QPushButton:checked {
            background-color: #2E5C8A;
        }
        
        QPushButton:disabled {
            background-color: #BDC3C7;
            color: #7F8C8D;
        }
        
        QLineEdit, QTextEdit, QSpinBox {
            border: 1px solid #E0E0E0;
            border-radius: 5px;
            padding: 5px;
            background-color: white;
            selection-background-color: #4A90E2;
        }
        
        QLineEdit:focus, QTextEdit:focus, QSpinBox:focus {
            border: 2px solid #4A90E2;
        }
        
        QGroupBox {
            font-weight: bold;
            border: 2px solid #E0E0E0;
            border-radius: 8px;
            margin-top: 10px;
            padding-top: 10px;
        }
        
        QGroupBox::title {
            subcontrol-origin: margin;
            left: 10px;
            padding: 0 5px 0 5px;
            color: #2E5C8A;
        }
        
        QCheckBox {
            spacing: 5px;
        }
        
        QCheckBox::indicator {
            width: 18px;
            height: 18px;
        }
        
        QCheckBox::indicator:unchecked {
            border: 2px solid #BDC3C7;
            border-radius: 3px;
            background-color: white;
        }
        
        QCheckBox::indicator:checked {
            border: 2px solid #4A90E2;
            border-radius: 3px;
            background-color: #4A90E2;
            image: url(data:image/svg+xml;base64,PHN2ZyB3aWR0aD0iMTIiIGhlaWdodD0iOSIgdmlld0JveD0iMCAwIDEyIDkiIGZpbGw9Im5vbmUiIHhtbG5zPSJodHRwOi8vd3d3LnczLm9yZy8yMDAwL3N2ZyI+CjxwYXRoIGQ9Ik0xIDQuNUw0LjUgOEwxMSAxIiBzdHJva2U9IndoaXRlIiBzdHJva2Utd2lkdGg9IjIiIHN0cm9rZS1saW5lY2FwPSJyb3VuZCIgc3Ryb2tlLWxpbmVqb2luPSJyb3VuZCIvPgo8L3N2Zz4K);
        }
        
        QSlider::groove:horizontal {
            border: 1px solid #BDC3C7;
            height: 6px;
            background: #ECF0F1;
            border-radius: 3px;
        }
        
        QSlider::handle:horizontal {
            background: #4A90E2;
            border: 1px solid #357ABD;
            width: 18px;
            margin: -6px 0;
            border-radius: 9px;
        }
        
        QSlider::sub-page:horizontal {
            background: #4A90E2;
            border-radius: 3px;
        }
        
        QTableWidget {
            gridline-color: #E0E0E0;
            background-color: white;
            alternate-background-color: #F8F9FA;
        }
        
        QTableWidget::item {
            padding: 8px;
            border-bottom: 1px solid #E0E0E0;
        }
        
        QTableWidget::item:selected {
            background-color: #4A90E2;
            color: white;
        }
        
        QHeaderView::section {
            background-color: #ECF0F1;
            padding: 8px;
            border: none;
            border-bottom: 2px solid #BDC3C7;
            font-weight: bold;
        }
        
        QProgressBar {
            border: 1px solid #BDC3C7;
            border-radius: 5px;
            text-align: center;
            background-color: #ECF0F1;
        }
        
        QProgressBar::chunk {
            background-color: #4A90E2;
            border-radius: 3px;
        }
        
        QScrollArea {
            border: none;
            background-color: transparent;
        }
        
        QScrollBar:vertical {
            background-color: #F8F9FA;
            width: 12px;
            border-radius: 6px;
        }
        
        QScrollBar::handle:vertical {
            background-color: #BDC3C7;
            border-radius: 6px;
            min-height: 20px;
        }
        
        QScrollBar::handle:vertical:hover {
            background-color: #95A5A6;
        }
        """

def main():
    """主函数"""
    # 在启动GUI之前先验证腾讯文档权限
    try:
        if not validate_feishu_permission():
            print("腾讯文档权限验证失败，但GUI仍可启动")
            print("请检查腾讯文档配置后重试")
    except Exception as e:
        print(f"权限验证过程中出现异常: {e}")
        print("GUI仍可启动，请检查配置")
    
    app = QApplication(sys.argv)
    
    # 设置应用程序信息
    app.setApplicationName("推特自动化工具")
    app.setApplicationVersion("1.0")
    app.setOrganizationName("Twitter Automation")
    
    # 创建主窗口
    window = TwitterAutomationGUI()
    window.show()
    
    # 运行应用程序
    sys.exit(app.exec())

if __name__ == '__main__':
    main()
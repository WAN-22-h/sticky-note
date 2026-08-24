# -*- coding: utf-8 -*-
"""
============================================================
  桌面待办便利贴（Todo 清单 + 语音闹钟 + 顶部贴边）  —— Python 3 + PyQt5
============================================================
功能：
  1. 无边框窗口，淡黄色背景，右上角有关闭按钮
  2. 按住顶部栏或窗口四周留白拖动
  3. 拖到屏幕上方自动吸附隐藏，鼠标停在上边缘小条上就滑下来
  4. 输入框添加待办目标；每项可单独设置闹钟（也可不设）
  5. 闹钟到点：桌面弹出提醒窗，甜美女声反复播报，直到点击“我知道了”才停止
  6. 双击任务可编辑，右键可删除 / 清除已完成
  7. 可自定义照片背景（自动半透明化，保证文字清晰）
  8. 数据自动保存，下次启动自动恢复

运行：
    python sticky_note.py

打包成 exe 分享给朋友：
    pyinstaller --noconsole --onefile --name 便利贴 sticky_note.py
"""

import json
import math
import os
import sys
import tempfile
import threading
from datetime import datetime

from PyQt5.QtCore import (
    QDateTime,
    QEasingCurve,
    QPoint,
    QPropertyAnimation,
    QRect,
    Qt,
    QTimer,
    QUrl,
    pyqtSignal,
)
from PyQt5.QtGui import QColor, QCursor, QFontMetrics, QPainter, QPixmap
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDateTimeEdit,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QPushButton,
    QToolButton,
    QVBoxLayout,
    QWidget,
)


# ============================================================
#  全局配置（想改颜色、吸附距离、默认大小，只改这里即可）
# ============================================================

SNAP_THRESHOLD = 30             # 距屏幕边缘多少像素内触发吸附
DEFAULT_WIDTH = 300             # 默认窗口宽度
DEFAULT_HEIGHT = 400            # 默认窗口高度
ALARM_CHECK_INTERVAL = 1000     # 闹钟检查间隔（毫秒），1 秒检查一次
DATA_FILE_NAME = "todo_note_data.json"      # 数据文件（保存在程序同目录）
ALARM_FORMAT = "yyyy-MM-dd HH:mm"           # 闹钟时间的存储格式

# 顶部贴边隐藏相关
TAB_HEIGHT = 12                 # 吸附在顶部时留在屏幕上的小条高度
HIDE_DELAY_MS = 500             # 鼠标离开后延迟多久滑回去（毫秒）
DOCK_POLL_INTERVAL_MS = 120     # 检查鼠标是否停在上边缘的间隔
DOCK_ANIM_MS = 250              # 滑入 / 滑出动画时长

# 语音提醒
VOICE_NAME = "zh-CN-XiaoyiNeural"   # 微软“晓伊”：年轻甜美的中文女声
VOICE_RATE = "+15%"                 # 语速稍快
VOICE_PITCH = "+25Hz"               # 音调稍高，更“甜”
SAPI_REPEAT_MS = 4000               # 备用语音（离线）每 4 秒重复一次
BEEP_REPEAT_MS = 3000               # 实在没有语音时的提示音间隔


def data_file_path():
    """数据文件路径：脚本或 exe 所在目录（打包后也能正常读写）。"""
    if getattr(sys, "frozen", False):               # 是否被打包成 exe
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, DATA_FILE_NAME)


def resource_path(name):
    """查找随程序一起分发的资源文件（兼容源码运行和 PyInstaller 打包）。"""
    # 1) PyInstaller 解包出的临时目录（打包时用 --add-data 加入）
    if getattr(sys, "frozen", False):
        bundle_dir = getattr(sys, "_MEIPASS", None)
        if bundle_dir:
            path = os.path.join(bundle_dir, name)
            if os.path.exists(path):
                return path
        # 2) exe 旁边的文件（用户可以直接替换图片）
        path = os.path.join(os.path.dirname(sys.executable), name)
        if os.path.exists(path):
            return path
    # 3) 脚本所在目录
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), name)


# ============================================================
#  语音合成（甜美女声 + 备用方案）
# ============================================================

def _synthesize_speech(text, mp3_path):
    """用 edge-tts 合成语音（微软神经网络甜美女声，需要联网）。成功返回 True。"""
    try:
        import asyncio
        import edge_tts
    except Exception:
        return False

    async def _run():
        com = edge_tts.Communicate(
            text, voice=VOICE_NAME, rate=VOICE_RATE, pitch=VOICE_PITCH)
        # 不同版本 API 略有差别，三种写法都兼容
        if hasattr(com, "save_async"):
            await com.save_async(mp3_path)
        elif hasattr(com, "save_sync"):
            com.save_sync(mp3_path)
        else:
            await com.save(mp3_path)

    try:
        asyncio.run(_run())
        return os.path.exists(mp3_path) and os.path.getsize(mp3_path) > 0
    except Exception:
        return False


def _speak_sapi(text):
    """备用方案：Windows 自带语音（离线可用）。成功返回 True。"""
    try:
        import win32com.client
        speaker = win32com.client.Dispatch("SAPI.SpVoice")
        speaker.Speak(text, 1)     # 1 表示异步播放，不阻塞
        return True
    except Exception:
        return False


# ============================================================
#  数据模型：一条待办任务
# ============================================================

class TodoTask:
    """一条待办事项：内容 + 可选的闹钟时间 + 完成状态。"""

    def __init__(self, text, alarm=None, alarm_fired=False, done=False,
                 alarm_mode="normal", alarm_text=""):
        self.text = text                     # 任务内容
        self.alarm = alarm                   # 闹钟时间字符串，None 表示不提醒
        self.alarm_fired = alarm_fired       # 是否已提醒过（避免重复响）
        self.done = done                     # 是否已完成
        self.alarm_mode = alarm_mode         # "normal" 常规 / "custom" 自定义提醒语
        self.alarm_text = alarm_text         # 自定义提醒语的内容

    def alarm_datetime(self):
        """把闹钟字符串转成 datetime；没有闹钟时返回 None。"""
        if not self.alarm:
            return None
        return datetime.strptime(self.alarm, "%Y-%m-%d %H:%M")

    def to_dict(self):
        """转成字典，方便写入 JSON。"""
        return {
            "text": self.text,
            "alarm": self.alarm,
            "alarm_fired": self.alarm_fired,
            "done": self.done,
            "alarm_mode": self.alarm_mode,
            "alarm_text": self.alarm_text,
        }

    @classmethod
    def from_dict(cls, data):
        """从字典恢复任务。"""
        return cls(
            text=data.get("text", ""),
            alarm=data.get("alarm"),
            alarm_fired=bool(data.get("alarm_fired", False)),
            done=bool(data.get("done", False)),
            alarm_mode=data.get("alarm_mode", "normal"),
            alarm_text=data.get("alarm_text", ""),
        )


# ============================================================
#  列表行控件：勾选完成 + 内容 + 闹钟时间 + 删除按钮
# ============================================================

class ClickableLabel(QLabel):
    """支持双击信号的标签，双击任务文字即可编辑。"""

    double_clicked = pyqtSignal()

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.double_clicked.emit()
        super(ClickableLabel, self).mouseDoubleClickEvent(event)


class TaskRow(QWidget):
    """任务列表中的一行。"""

    done_toggled = pyqtSignal(bool)     # 勾选/取消完成
    edit_requested = pyqtSignal()       # 双击文字
    delete_requested = pyqtSignal()     # 点删除按钮

    def __init__(self, task, parent=None):
        super(TaskRow, self).__init__(parent)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 2, 2, 2)
        lay.setSpacing(6)

        # 完成勾选框（圆圈）
        self._check = QCheckBox()
        self._check.setChecked(task.done)
        self._check.setToolTip("标记完成 / 取消完成")
        self._check.toggled.connect(self.done_toggled)
        lay.addWidget(self._check)

        # 任务文字（双击可编辑；已完成时显示删除线）
        self._label = ClickableLabel(task.text)
        self._label.setWordWrap(True)
        self._label.setToolTip("双击编辑任务")
        self._label.double_clicked.connect(self.edit_requested)
        lay.addWidget(self._label, 1)

        # 闹钟时间（没有闹钟则留空；已提醒过显示灰色“已提醒”）
        self._alarm_label = QLabel()
        self._alarm_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        if task.alarm:
            if task.alarm_fired:
                self._alarm_label.setText("已提醒")
                self._alarm_label.setStyleSheet("color:#9E9E9E; font-size:11px;")
            else:
                # alarm 形如 "2026-08-24 18:00"，[5:] 后为 "08-24 18:00"
                suffix = " · 语音" if task.alarm_mode == "custom" else ""
                self._alarm_label.setText("⏰ " + task.alarm[5:] + suffix)
                self._alarm_label.setStyleSheet("color:#B26A00; font-size:11px;")
        lay.addWidget(self._alarm_label)

        # 删除按钮
        self._del = QToolButton()
        self._del.setText("✕")
        self._del.setToolTip("删除任务")
        self._del.clicked.connect(self.delete_requested)
        lay.addWidget(self._del)

        # 已完成：文字变灰并加删除线
        if task.done:
            self._label.setStyleSheet(
                "color:#9E9E9E; text-decoration: line-through;")


# ============================================================
#  会动的小人：弹跳 + 摇摆 + 呼吸缩放
# ============================================================

class AnimatedCharacter(QWidget):
    """把角色图片动起来：上下弹跳、左右摇摆、轻微呼吸缩放。"""

    def __init__(self, pixmap, parent=None):
        super(AnimatedCharacter, self).__init__(parent)
        self._pixmap = pixmap          # 角色图片（透明背景 PNG）
        self._phase = 0.0              # 动画相位
        self.setMinimumSize(160, 200)
        self._timer = QTimer(self)
        self._timer.timeout.connect(self._tick)
        self._timer.start(33)          # 约 30 帧/秒

    def _tick(self):
        """每帧推进动画相位并重绘。"""
        self._phase += 0.15
        self.update()

    def paintEvent(self, event):
        if self._pixmap is None or self._pixmap.isNull():
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)

        # 弹跳：上下小幅浮动
        bounce = math.sin(self._phase) * 7
        # 摇摆：轻微左右倾斜，像在打招呼
        angle = math.sin(self._phase * 0.7) * 3.0
        # 呼吸：轻微放大缩小
        scale = 1.0 + math.sin(self._phase * 0.9) * 0.025

        w, h = self.width(), self.height()
        painter.translate(w / 2, h / 2 + bounce)
        painter.rotate(angle)
        painter.scale(scale, scale)

        # 按比例缩放图片，放到控件中间
        pix_w, pix_h = self._pixmap.width(), self._pixmap.height()
        target_h = h - 16
        target_w = target_h * pix_w / pix_h
        if target_w > w - 10:
            target_w = w - 10
            target_h = target_w * pix_h / pix_w
        painter.drawPixmap(
            int(-target_w / 2), int(-target_h / 2),
            int(target_w), int(target_h),
            self._pixmap)
        painter.end()


# ============================================================
#  闹钟提醒窗口：屏幕正中央弹出，小人在动，语音反复播报，
#  直到点击“我知道了”
# ============================================================

class ReminderWindow(QWidget):
    """无边框、圆角、置顶的提醒窗口。"""

    closed = pyqtSignal(object)     # 关闭时通知主窗口，方便释放引用
    media_ready = pyqtSignal(str)   # 甜美女声 mp3 生成完毕（后台线程发出）
    fallback_voice = pyqtSignal()   # 语音合成失败，改用备用方案

    def __init__(self, text, voice_text, parent=None):
        super(ReminderWindow, self).__init__(parent)
        self._voice_text = voice_text or text   # 要朗读的内容
        self._stop_flag = False                 # 是否已点击“我知道了”
        self._player = None                     # mp3 播放器
        self._sapi_timer = None                 # 备用语音的重复定时器
        self._fallback_started = False          # 是否已进入备用方案

        self.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint)
        self.setAttribute(Qt.WA_TranslucentBackground, True)   # 圆角需要透明背景
        self.setWindowTitle("闹钟提醒")
        self.setObjectName("ReminderWindow")
        self.setMinimumWidth(320)
        self.setStyleSheet("""
            QWidget#ReminderWindow {
                background-color: #FFE082;
                border: 2px solid #F9A825;
                border-radius: 10px;
            }
            QLabel#RTitle { color: #8D5A00; font-size: 16px; font-weight: bold; }
            QLabel#RBody  { color: #4E342E; font-size: 13px; }
            QLabel#RHint  { color: #A1887F; font-size: 11px; }
            QPushButton {
                background-color: #FFB300;
                color: white;
                border: none;
                border-radius: 4px;
                padding: 6px 18px;
                font-size: 13px;
            }
            QPushButton:hover { background-color: #FFA000; }
        """)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 14, 18, 14)
        lay.setSpacing(10)

        title = QLabel("⏰ 闹钟提醒")
        title.setObjectName("RTitle")
        title.setAlignment(Qt.AlignCenter)

        # 会动的小人（图片不存在时自动隐藏，不影响提醒功能）
        char_path = resource_path("reminder_character.png")
        char_pixmap = QPixmap(char_path) if os.path.exists(char_path) else QPixmap()
        self._char = AnimatedCharacter(char_pixmap)
        self._char.setFixedHeight(230)
        if char_pixmap.isNull():
            self._char.hide()

        body = QLabel(text)
        body.setObjectName("RBody")
        body.setWordWrap(True)
        body.setAlignment(Qt.AlignCenter)
        hint = QLabel("语音会一直重复，直到你点击“我知道了”")
        hint.setObjectName("RHint")
        hint.setAlignment(Qt.AlignCenter)
        btn = QPushButton("我知道了")
        btn.clicked.connect(self._acknowledge)

        lay.addWidget(title)
        lay.addWidget(self._char)
        lay.addWidget(body)
        lay.addWidget(hint)
        lay.addWidget(btn, 0, Qt.AlignHCenter)

        # 窗口出现在屏幕正中央
        geo = QApplication.primaryScreen().availableGeometry()
        self.adjustSize()
        self.move(geo.center().x() - self.width() // 2,
                  geo.center().y() - self.height() // 2)

        # 开始朗读（后台线程合成语音，不卡界面）
        self.media_ready.connect(self._on_media_ready)
        self.fallback_voice.connect(self._on_fallback_voice)
        self._voice_thread = threading.Thread(
            target=self._synth_worker, daemon=True)
        self._voice_thread.start()

    # ---------- 语音 ----------
    def _synth_worker(self):
        """后台线程：合成语音。成功后发 media_ready，失败发 fallback_voice。"""
        if self._stop_flag:
            return
        mp3_path = os.path.join(
            tempfile.gettempdir(), "sticky_alarm_%d.mp3" % id(self))
        if _synthesize_speech(self._voice_text, mp3_path):
            if not self._stop_flag:
                self.media_ready.emit(mp3_path)
        else:
            if not self._stop_flag:
                self.fallback_voice.emit()

    def _on_media_ready(self, mp3_path):
        """用 QMediaPlayer 循环播放甜美女声 mp3。"""
        if self._stop_flag:
            return
        try:
            from PyQt5.QtMultimedia import QMediaContent, QMediaPlayer
            self._player = QMediaPlayer(self)
            self._player.mediaStatusChanged.connect(self._on_media_status)
            self._player.error.connect(self._on_media_error)
            self._player.setMedia(QMediaContent(QUrl.fromLocalFile(mp3_path)))
            self._player.play()
        except Exception:
            self._on_fallback_voice()

    def _on_media_status(self, status):
        """播完立刻从头再播：一直重复，直到点击“我知道了”。"""
        if status == self._player.InvalidMedia:
            self._on_fallback_voice()
            return
        if status == self._player.EndOfMedia and not self._stop_flag:
            self._player.setPosition(0)
            self._player.play()

    def _on_media_error(self, *args):
        """播放器出错（如系统没有音频设备）时退回备用方案。"""
        if not self._stop_flag:
            self._on_fallback_voice()

    def _on_fallback_voice(self):
        """没有甜美女声时：用 Windows 自带语音；再不行就提示音。"""
        if self._stop_flag or self._fallback_started:
            return
        self._fallback_started = True
        if _speak_sapi(self._voice_text):
            self._sapi_timer = QTimer(self)
            self._sapi_timer.timeout.connect(self._sapi_speak_once)
            self._sapi_timer.start(SAPI_REPEAT_MS)
        else:
            self._sapi_timer = QTimer(self)
            self._sapi_timer.timeout.connect(QApplication.beep)
            self._sapi_timer.start(BEEP_REPEAT_MS)

    def _sapi_speak_once(self):
        if not self._stop_flag:
            _speak_sapi(self._voice_text)

    def _stop_voice(self):
        """停止一切语音。"""
        self._stop_flag = True
        if self._player is not None:
            try:
                self._player.stop()
            except Exception:
                pass
        if self._sapi_timer is not None:
            self._sapi_timer.stop()

    def _acknowledge(self):
        """用户点击“我知道了”：停止语音并关闭窗口。"""
        self._stop_voice()
        self.close()

    def closeEvent(self, event):
        self._stop_voice()
        self.closed.emit(self)
        super(ReminderWindow, self).closeEvent(event)


# ============================================================
#  编辑任务对话框：改内容，可重新设置或取消闹钟
# ============================================================

class TaskEditDialog(QDialog):
    """双击任务时弹出的编辑窗口。"""

    def __init__(self, task, parent=None):
        super(TaskEditDialog, self).__init__(parent)
        self.setWindowTitle("编辑任务")
        self.setModal(True)
        self.setMinimumWidth(320)

        lay = QVBoxLayout(self)

        lay.addWidget(QLabel("任务内容："))
        self._text = QLineEdit(task.text)
        lay.addWidget(self._text)

        # 闹钟选项：可改时间，也可以取消
        self._alarm_check = QCheckBox("启用闹钟提醒")
        lay.addWidget(self._alarm_check)

        self._alarm_time = QDateTimeEdit()
        self._alarm_time.setDisplayFormat(ALARM_FORMAT)
        self._alarm_time.setCalendarPopup(True)
        lay.addWidget(self._alarm_time)

        # 提醒方式：常规（自动“你该做{任务}了”）/ 自定义提醒语
        self._mode = QComboBox()
        self._mode.addItems(["常规提醒", "自定义提醒语"])
        self._mode.setCurrentIndex(1 if task.alarm_mode == "custom" else 0)
        lay.addWidget(self._mode)

        # 自定义提醒语内容（例如“主人，你该写作业了”）
        self._alarm_text = QLineEdit(
            task.alarm_text if task.alarm_mode == "custom" else "")
        self._alarm_text.setPlaceholderText(
            "例：主人，你该写作业了（留空则自动生成）")
        lay.addWidget(self._alarm_text)

        if task.alarm:
            dt = QDateTime.fromString(task.alarm, ALARM_FORMAT)
            if dt.isValid():
                self._alarm_time.setDateTime(dt)
            self._alarm_check.setChecked(True)
        else:
            self._alarm_time.setDateTime(
                QDateTime.currentDateTime().addSecs(600))   # 默认 10 分钟后

        self._alarm_time.setEnabled(self._alarm_check.isChecked())
        self._mode.setEnabled(self._alarm_check.isChecked())
        self._alarm_check.toggled.connect(self._alarm_time.setEnabled)
        self._alarm_check.toggled.connect(self._mode.setEnabled)
        self._alarm_check.toggled.connect(self._update_mode_ui)
        self._mode.currentIndexChanged.connect(self._update_mode_ui)
        self._update_mode_ui()

        # 确定 / 取消
        btns = QHBoxLayout()
        btns.addStretch(1)
        ok = QPushButton("确定")
        cancel = QPushButton("取消")
        ok.clicked.connect(self.accept)
        cancel.clicked.connect(self.reject)
        btns.addWidget(ok)
        btns.addWidget(cancel)
        lay.addLayout(btns)

    def result_values(self):
        """返回 (任务内容, 闹钟时间或 None, 提醒方式, 自定义提醒语)。"""
        text = self._text.text().strip()
        if self._alarm_check.isChecked():
            alarm = self._alarm_time.dateTime().toString(ALARM_FORMAT)
            mode = "custom" if self._mode.currentIndex() == 1 else "normal"
            alarm_text = (self._alarm_text.text().strip()
                          if mode == "custom" else "")
            return text, alarm, mode, alarm_text
        return text, None, "normal", ""

    def _update_mode_ui(self):
        """只有勾选了闹钟且选择“自定义提醒语”时，才允许输入提醒语。"""
        custom = (self._alarm_check.isChecked()
                  and self._mode.currentIndex() == 1)
        self._alarm_text.setEnabled(custom)


# ============================================================
#  顶部拖拽栏：按住左键拖动整张便利贴
# ============================================================

class HeaderBar(QWidget):
    """顶部区域（按钮之外的部分都是可拖动的）。"""

    def __init__(self, note, parent=None):
        super(HeaderBar, self).__init__(parent)
        self._note = note                            # 所属主窗口（StickyNote）
        self.setCursor(Qt.OpenHandCursor)            # 悬停时显示“抓手”光标

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._note.start_drag(event.globalPos())
            event.accept()

    def mouseMoveEvent(self, event):
        if event.buttons() & Qt.LeftButton:
            self._note.drag_to(event.globalPos())
            event.accept()

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._note.end_drag()
            event.accept()


# ============================================================
#  主窗口：待办便利贴
# ============================================================

class StickyNote(QWidget):
    """无边框的待办清单 + 语音闹钟提醒窗口。"""

    def __init__(self):
        super(StickyNote, self).__init__()
        self.setObjectName("StickyNote")
        self.setWindowTitle("待办便利贴")
        self.setWindowFlags(Qt.FramelessWindowHint)   # 无边框
        self.setMinimumSize(250, 300)
        self.resize(DEFAULT_WIDTH, DEFAULT_HEIGHT)
        self.setCursor(Qt.OpenHandCursor)             # 空白区域显示抓手

        self._drag_offset = None       # 拖动时，鼠标相对窗口左上角的偏移
        self._tasks = []               # 所有待办任务
        self._reminder_windows = []    # 保持提醒窗口引用，防止被回收
        self._bg_image_path = None     # 自定义背景图片路径（None 为默认淡黄）
        self._bg_pixmap = None         # 已加载的背景图片

        # 顶部贴边隐藏相关
        self._docked_top = False       # 是否已吸附在屏幕上方（隐藏状态）
        self._revealed = False         # 吸附后是否已滑下来
        self._anim = None              # 滑入 / 滑出动画
        self._dock_timer = QTimer(self)
        self._dock_timer.timeout.connect(self._poll_dock)
        self._dock_timer.start(DOCK_POLL_INTERVAL_MS)
        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.timeout.connect(self._hide_top)

        # 自动保存定时器（防抖）：连续操作时不会频繁写盘
        self._save_timer = QTimer(self)
        self._save_timer.setSingleShot(True)
        self._save_timer.timeout.connect(self._save)

        # 闹钟检查定时器：每秒检查一次有没有任务到点
        self._alarm_timer = QTimer(self)
        self._alarm_timer.timeout.connect(self._check_alarms)
        self._alarm_timer.start(ALARM_CHECK_INTERVAL)

        self._build_ui()
        self._load()
        # 启动后稍等片刻补查一次，提醒“关闭期间”到点的任务
        QTimer.singleShot(1500, self._check_alarms)

    # ---------- 界面搭建 ----------
    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)    # 四周留白：空白处也能拖动
        layout.setSpacing(8)

        # 顶部栏：只有几个小按钮（背景 / 置顶 / 最小化 / 关闭）
        header = HeaderBar(self)
        header_layout = QHBoxLayout(header)
        header_layout.setContentsMargins(2, 0, 0, 0)
        header_layout.setSpacing(4)
        header_layout.addStretch(1)               # 按钮整体靠右

        # 背景图片按钮：点击弹出菜单（选择图片 / 恢复默认）
        self._bg_btn = QToolButton()
        self._bg_btn.setText("🖼")
        self._bg_btn.setToolTip("背景图片：更换 / 恢复默认")
        self._bg_btn.clicked.connect(self._show_bg_menu)
        header_layout.addWidget(self._bg_btn)

        # 置顶按钮（可勾选）
        self._pin_btn = QToolButton()
        self._pin_btn.setText("📌")
        self._pin_btn.setCheckable(True)
        self._pin_btn.setToolTip("置顶 / 取消置顶")
        self._pin_btn.clicked.connect(self._toggle_pin)
        header_layout.addWidget(self._pin_btn)

        # 最小化按钮
        min_btn = QToolButton()
        min_btn.setText("—")
        min_btn.setToolTip("最小化")
        min_btn.clicked.connect(self.showMinimized)
        header_layout.addWidget(min_btn)

        # 关闭按钮
        close_btn = QToolButton()
        close_btn.setText("✕")
        close_btn.setToolTip("关闭（自动保存）")
        close_btn.clicked.connect(self.close)
        header_layout.addWidget(close_btn)

        layout.addWidget(header)

        # 输入行：输入目标 + 添加按钮（回车也可以添加）
        input_row = QHBoxLayout()
        input_row.setSpacing(6)
        self._input = QLineEdit()
        self._input.setPlaceholderText("输入要完成的目标，回车添加…")
        self._input.returnPressed.connect(self._add_task)
        input_row.addWidget(self._input, 1)

        add_btn = QToolButton()
        add_btn.setText("＋ 添加")
        add_btn.setToolTip("添加任务")
        add_btn.clicked.connect(self._add_task)
        input_row.addWidget(add_btn)
        layout.addLayout(input_row)

        # 闹钟行：勾选后选择提醒时间与提醒方式（不勾选就没有闹钟）
        alarm_row = QHBoxLayout()
        alarm_row.setSpacing(6)

        self._alarm_time = QDateTimeEdit()
        self._alarm_time.setDisplayFormat("MM-dd HH:mm")
        self._alarm_time.setCalendarPopup(True)
        self._alarm_time.setDateTime(
            QDateTime.currentDateTime().addSecs(600))   # 默认 10 分钟后
        self._alarm_time.setEnabled(False)              # 未勾选时不可选

        self._alarm_check = QCheckBox("闹钟提醒")
        self._alarm_check.setToolTip(
            "勾选后为这条任务设置提醒时间；不勾选则只有清单功能")

        # 提醒方式：常规 / 自定义提醒语（语音都会一直重复到点击“我知道了”）
        self._alarm_mode = QComboBox()
        self._alarm_mode.addItems(["常规提醒", "自定义提醒语"])
        self._alarm_mode.setToolTip(
            "常规：语音播报“你该做{任务}了”；自定义：播报你写的话")
        self._alarm_mode.setEnabled(False)

        self._alarm_check.toggled.connect(self._alarm_time.setEnabled)
        self._alarm_check.toggled.connect(self._alarm_mode.setEnabled)
        self._alarm_check.toggled.connect(self._update_alarm_row)
        self._alarm_mode.currentIndexChanged.connect(self._update_alarm_row)

        alarm_row.addWidget(self._alarm_check)
        alarm_row.addWidget(self._alarm_time, 1)
        alarm_row.addWidget(self._alarm_mode)
        layout.addLayout(alarm_row)

        # 自定义提醒语输入框：只在“自定义提醒语”模式下显示
        self._alarm_text = QLineEdit()
        self._alarm_text.setPlaceholderText(
            "例：主人，你该写作业了（留空则自动生成）")
        self._alarm_text.setEnabled(False)
        self._alarm_text.setVisible(False)
        layout.addWidget(self._alarm_text)

        # 任务列表
        self._list = QListWidget()
        self._list.setSelectionMode(QAbstractItemView.NoSelection)
        self._list.setFocusPolicy(Qt.NoFocus)
        self._list.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self._list.setContextMenuPolicy(Qt.CustomContextMenu)
        self._list.customContextMenuRequested.connect(self._show_list_menu)
        layout.addWidget(self._list, 1)

        # 底部提示
        hint = QLabel("双击任务可编辑 · 右键可删除")
        hint.setStyleSheet("color:#8D6E63; font-size:11px;")
        hint.setAlignment(Qt.AlignCenter)
        layout.addWidget(hint)

        self._apply_theme()

    # ---------- 样式 ----------
    def _apply_theme(self):
        """设置淡黄色便利贴整体样式。"""
        self.setStyleSheet("""
            QWidget#StickyNote { background-color: #FFF3B0; }

            QLineEdit, QDateTimeEdit {
                background-color: #FFFFFF;
                border: 1px solid #B0A88A;
                border-radius: 4px;
                padding: 3px 6px;
            }

            QCheckBox { color: #4E342E; }

            QListWidget {
                background-color: rgba(255, 255, 255, 175);
                border: 1px solid #B0A88A;
                border-radius: 6px;
            }

            QToolButton {
                background: transparent;
                border: none;
                border-radius: 4px;
                padding: 2px 8px;
                font-size: 15px;
                color: #5D4037;
            }
            QToolButton:hover   { background: rgba(0, 0, 0, 30); }
            QToolButton:checked { background: rgba(0, 0, 0, 55); }
        """)
        # 强制立即重新计算样式并重绘（部分环境下 setStyleSheet 会延迟生效）
        self.style().unpolish(self)
        self.style().polish(self)
        self.update()

    # ---------- 任务操作 ----------
    def _add_task(self):
        """把输入框内容加入任务列表；勾选了闹钟则同时记录提醒时间。"""
        text = self._input.text().strip()
        if not text:
            return
        alarm = None
        alarm_mode = "normal"
        alarm_text = ""
        if self._alarm_check.isChecked():
            alarm = self._alarm_time.dateTime().toString(ALARM_FORMAT)
            alarm_mode = ("custom" if self._alarm_mode.currentIndex() == 1
                          else "normal")
            alarm_text = self._alarm_text.text().strip()
        self._tasks.append(
            TodoTask(text, alarm, alarm_mode=alarm_mode, alarm_text=alarm_text))
        self._input.clear()
        self._alarm_check.setChecked(False)     # 添加后复位闹钟选项
        self._refresh_list()
        self._schedule_save()

    def _update_alarm_row(self):
        """根据“是否勾选闹钟 + 提醒方式”决定自定义输入框是否显示。"""
        custom = (self._alarm_check.isChecked()
                  and self._alarm_mode.currentIndex() == 1)
        self._alarm_text.setEnabled(custom)
        self._alarm_text.setVisible(custom)

    # ---------- 背景图片 ----------
    def _show_bg_menu(self):
        """背景按钮菜单：选择图片 / 恢复默认。"""
        menu = QMenu(self)
        act_pick = menu.addAction("选择背景图片…")
        act_clear = menu.addAction("恢复默认背景")
        chosen = menu.exec_(
            self._bg_btn.mapToGlobal(self._bg_btn.rect().bottomLeft()))
        if chosen == act_pick:
            self._pick_background()
        elif chosen == act_clear:
            self._clear_background()

    def _pick_background(self):
        """弹出文件选择框，让用户挑选照片作为背景。"""
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择背景图片",
            os.path.expanduser("~"),
            "图片文件 (*.png *.jpg *.jpeg *.bmp *.gif);;所有文件 (*.*)",
        )
        if path:
            self._set_background(path)

    def _set_background(self, path):
        """加载并应用背景图片（加载失败则忽略）。"""
        pixmap = QPixmap(path)
        if pixmap.isNull():
            return
        self._bg_image_path = path
        self._bg_pixmap = pixmap
        self.update()
        self._schedule_save()

    def _clear_background(self):
        """恢复默认淡黄色背景。"""
        self._bg_image_path = None
        self._bg_pixmap = None
        self.update()
        self._schedule_save()

    def paintEvent(self, event):
        """先画默认淡黄背景；有自定义图片时再画图片 + 半透明白色遮罩。"""
        super(StickyNote, self).paintEvent(event)
        if self._bg_pixmap is not None and not self._bg_pixmap.isNull():
            painter = QPainter(self)
            # 图片拉伸铺满整个便利贴
            painter.drawPixmap(self.rect(), self._bg_pixmap)
            # 盖一层半透明白色：让图片变淡、变亮，保证文字清晰可读
            painter.fillRect(self.rect(), QColor(255, 255, 255, 120))
            painter.end()

    def _set_done(self, task, done):
        """勾选 / 取消勾选完成状态。"""
        task.done = done
        self._refresh_list()
        self._schedule_save()

    def _delete_task(self, task):
        """删除一条任务。"""
        self._tasks.remove(task)
        self._refresh_list()
        self._schedule_save()

    def _clear_done(self):
        """清空所有已完成的任务。"""
        self._tasks = [t for t in self._tasks if not t.done]
        self._refresh_list()
        self._schedule_save()

    def _edit_task(self, task):
        """弹出编辑对话框，修改内容或闹钟。"""
        dlg = TaskEditDialog(task, self)
        if dlg.exec_() == QDialog.Accepted:
            text, alarm, alarm_mode, alarm_text = dlg.result_values()
            task.text = text
            task.alarm = alarm
            task.alarm_mode = alarm_mode
            task.alarm_text = alarm_text
            if alarm:
                task.alarm_fired = False     # 重新设置闹钟后允许再次提醒
            self._refresh_list()
            self._schedule_save()

    def _refresh_list(self):
        """按当前任务列表重建界面。"""
        self._list.clear()
        for task in self._tasks:
            row = TaskRow(task)
            # 注意：用默认参数绑定 task，避免 lambda 闭包引用循环变量
            row.done_toggled.connect(
                lambda checked, t=task: self._set_done(t, checked))
            row.edit_requested.connect(
                lambda t=task: self._edit_task(t))
            row.delete_requested.connect(
                lambda t=task: self._delete_task(t))

            # 根据内容长度估算行高，支持多行文字
            avail = max(80, self._list.viewport().width() - 120)
            fm = QFontMetrics(self._list.font())
            text_height = fm.boundingRect(
                QRect(0, 0, avail, 100000),
                Qt.TextWordWrap,
                task.text,
            ).height()
            row.setFixedHeight(max(36, text_height + 14))

            item = QListWidgetItem()
            item.setSizeHint(row.sizeHint())
            self._list.addItem(item)
            self._list.setItemWidget(item, row)

    def _show_list_menu(self, pos):
        """任务列表的右键菜单：编辑 / 删除 / 清除已完成。"""
        menu = QMenu(self)
        item = self._list.itemAt(pos)
        task = None
        if item is not None:
            task = self._tasks[self._list.row(item)]
            act_edit = menu.addAction("编辑任务")
            act_delete = menu.addAction("删除任务")
            menu.addSeparator()
        act_clear = menu.addAction("清除已完成")

        chosen = menu.exec_(self._list.mapToGlobal(pos))
        if task is not None and chosen == act_edit:
            self._edit_task(task)
        elif task is not None and chosen == act_delete:
            self._delete_task(task)
        elif chosen == act_clear:
            self._clear_done()

    # ---------- 闹钟 ----------
    def _check_alarms(self):
        """检查所有任务，把到点且未完成、未提醒的任务触发提醒。"""
        now = datetime.now()
        due = []
        for task in self._tasks:
            if task.done or task.alarm_fired:
                continue
            alarm_time = task.alarm_datetime()
            if alarm_time is not None and now >= alarm_time:
                due.append(task)

        if due:
            for task in due:
                task.alarm_fired = True          # 标记已提醒，避免重复响
            self._save()
            self._refresh_list()
            self._show_reminder(due)

    def _show_reminder(self, tasks):
        """弹出提醒窗口，语音反复播报直到用户点击“我知道了”。"""
        # 如果上一个提醒还没被确认，先关掉旧的，用新的提醒接管
        for win in list(self._reminder_windows):
            win.close()

        messages = []
        for task in tasks:
            if task.alarm_mode == "custom" and task.alarm_text:
                messages.append(task.alarm_text)
            else:
                messages.append("你该做" + task.text + "了")

        display_text = "\n".join("• " + m for m in messages)
        voice_text = "，".join(messages)
        win = ReminderWindow(display_text, voice_text)
        win.closed.connect(self._on_reminder_closed)
        self._reminder_windows.append(win)
        win.show()
        win.raise_()

    def _on_reminder_closed(self, win):
        """提醒窗口关闭后释放引用。"""
        if win in self._reminder_windows:
            self._reminder_windows.remove(win)

    # ---------- 顶部贴边隐藏 ----------
    def _dock_top(self):
        """吸附到屏幕上方并隐藏，只留一个小条。"""
        self._docked_top = True
        self._revealed = False
        geo = self._current_screen().availableGeometry()
        hidden_y = geo.top() - self.height() + TAB_HEIGHT
        self._animate_to(QPoint(self.x(), hidden_y))
        self._schedule_save()

    def _reveal_top(self):
        """鼠标停在上边缘小条上：滑下来显示。"""
        if not self._docked_top:
            return
        self._revealed = True
        self._hide_timer.stop()
        geo = self._current_screen().availableGeometry()
        self._animate_to(QPoint(self.x(), geo.top()))

    def _hide_top(self):
        """鼠标离开后：滑回上方隐藏。"""
        if not self._docked_top or self._drag_offset is not None:
            return
        self._revealed = False
        geo = self._current_screen().availableGeometry()
        hidden_y = geo.top() - self.height() + TAB_HEIGHT
        self._animate_to(QPoint(self.x(), hidden_y))
        self._schedule_save()

    def _poll_dock(self):
        """定时检查鼠标位置：停在上边缘就滑出，离开就滑回。"""
        if not self._docked_top or self._drag_offset is not None:
            return
        cursor = QCursor.pos()
        inside = self.frameGeometry().contains(cursor)
        if self._revealed:
            if inside:
                self._hide_timer.stop()
            elif not self._hide_timer.isActive():
                self._hide_timer.start(HIDE_DELAY_MS)
        elif inside:
            self._reveal_top()

    def _animate_to(self, target_pos):
        """把窗口平滑移动到目标位置。"""
        if self._anim is not None:
            self._anim.stop()
        self._anim = QPropertyAnimation(self, b"pos", self)
        self._anim.setDuration(DOCK_ANIM_MS)
        self._anim.setStartValue(self.pos())
        self._anim.setEndValue(target_pos)
        self._anim.setEasingCurve(QEasingCurve.InOutCubic)
        self._anim.start()

    # ---------- 交互 ----------
    def _toggle_pin(self, checked):
        """置顶 / 取消置顶。修改窗口标志后需要重新 show 一次。"""
        self.setWindowFlag(Qt.WindowStaysOnTopHint, checked)
        self.show()

    # ---------- 拖动与吸附 ----------
    def start_drag(self, global_pos):
        """开始拖动：记录鼠标相对窗口左上角的偏移。"""
        self._hide_timer.stop()
        if self._anim is not None:
            self._anim.stop()
        self._drag_offset = global_pos - self.frameGeometry().topLeft()

    def drag_to(self, global_pos):
        """拖动过程中：移动窗口，并就近吸附到屏幕边缘。"""
        if self._drag_offset is None:
            return
        x = global_pos.x() - self._drag_offset.x()
        y = global_pos.y() - self._drag_offset.y()
        x, y = self._snap_position(x, y)
        self.move(x, y)

    def end_drag(self):
        """结束拖动：拖到屏幕上方就贴边隐藏，否则保存当前位置。"""
        self._drag_offset = None
        geo = self._current_screen().availableGeometry()
        if self.y() <= geo.top() + SNAP_THRESHOLD:
            self._dock_top()
        else:
            self._docked_top = False
            self._revealed = False
            self._save()

    def mousePressEvent(self, event):
        """窗口四周留白区域也可以按住拖动。"""
        if event.button() == Qt.LeftButton:
            self.start_drag(event.globalPos())
            event.accept()
        else:
            super(StickyNote, self).mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if event.buttons() & Qt.LeftButton and self._drag_offset is not None:
            self.drag_to(event.globalPos())
            event.accept()
        else:
            super(StickyNote, self).mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.end_drag()
            event.accept()
        else:
            super(StickyNote, self).mouseReleaseEvent(event)

    def _current_screen(self):
        """当前窗口所在的屏幕（兼容多显示器）。"""
        screen_method = getattr(self, "screen", None)
        if callable(screen_method):
            try:
                screen = screen_method()
                if screen is not None:
                    return screen
            except Exception:
                pass
        return QApplication.primaryScreen()

    def _snap_position(self, x, y):
        """把坐标 (x, y) 中靠近屏幕边缘的部分吸附到边缘，返回新坐标。"""
        geo = self._current_screen().availableGeometry()   # 已扣除任务栏
        w, h = self.width(), self.height()

        # 左右边缘
        if abs(x - geo.left()) < SNAP_THRESHOLD:
            x = geo.left()
        elif abs((x + w) - (geo.right() + 1)) < SNAP_THRESHOLD:
            x = geo.right() + 1 - w

        # 上下边缘
        if abs(y - geo.top()) < SNAP_THRESHOLD:
            y = geo.top()
        elif abs((y + h) - (geo.bottom() + 1)) < SNAP_THRESHOLD:
            y = geo.bottom() + 1 - h

        return x, y

    # ---------- 保存 / 读取 ----------
    def _schedule_save(self):
        """启动防抖定时器：停止操作片刻后才真正写盘。"""
        self._save_timer.start(800)

    def _save(self):
        """把任务、背景、位置、贴边状态写入 JSON 文件。"""
        data = {
            "tasks": [t.to_dict() for t in self._tasks],
            "bg_image": self._bg_image_path,
            "docked_top": self._docked_top,
            "x": self.x(),
            "y": self.y(),
            "width": self.width(),
            "height": self.height(),
        }
        try:
            with open(data_file_path(), "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except OSError as err:
            # 保存失败不阻塞程序，例如 exe 放在只读目录时
            print("[待办便利贴] 保存失败：", err)

    def _load(self):
        """启动时读取上次保存的数据。"""
        try:
            with open(data_file_path(), "r", encoding="utf-8") as f:
                data = json.load(f)
        except (OSError, ValueError):
            data = {}      # 首次运行或文件损坏：全部使用默认值

        self._tasks = [
            TodoTask.from_dict(d)
            for d in data.get("tasks", [])
            if isinstance(d, dict)
        ]
        self._refresh_list()

        # 恢复自定义背景图片（图片被移动/删除时自动回到默认背景）
        bg = data.get("bg_image")
        if bg and os.path.exists(bg):
            pixmap = QPixmap(bg)
            if not pixmap.isNull():
                self._bg_image_path = bg
                self._bg_pixmap = pixmap

        # 窗口大小与位置
        w = int(data.get("width", DEFAULT_WIDTH))
        h = int(data.get("height", DEFAULT_HEIGHT))
        self.resize(max(w, self.minimumWidth()), max(h, self.minimumHeight()))

        x = int(data.get("x", 0))
        y = int(data.get("y", 0))
        if self._is_on_screen(x, y):
            self.move(x, y)
        else:
            self._move_to_default()      # 位置失效（如拔掉外接屏）时归位

        # 上次如果吸附在顶部隐藏，则恢复为隐藏状态
        if data.get("docked_top"):
            self._docked_top = True
            self._revealed = False
            geo = self._current_screen().availableGeometry()
            self.move(self.x(), geo.top() - self.height() + TAB_HEIGHT)

    def _is_on_screen(self, x, y):
        """判断窗口矩形是否与任意一个屏幕有交集。"""
        rect = QRect(x, y, self.width(), self.height())
        for screen in QApplication.screens():
            if screen.availableGeometry().intersects(rect):
                return True
        return False

    def _move_to_default(self):
        """默认位置：主屏右上角附近。"""
        geo = QApplication.primaryScreen().availableGeometry()
        self.move(geo.right() - self.width() - 60, geo.top() + 100)

    def closeEvent(self, event):
        """关闭前保存一次，防止最后一次修改丢失。"""
        self._save()
        super(StickyNote, self).closeEvent(event)


# ============================================================
#  程序入口
# ============================================================

def main():
    # 高分屏适配（必须在创建 QApplication 之前设置）
    try:
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    except AttributeError:
        pass

    app = QApplication(sys.argv)
    note = StickyNote()
    note.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
